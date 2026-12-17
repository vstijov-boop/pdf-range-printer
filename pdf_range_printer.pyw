# -*- coding: utf-8 -*-
"""PDF Range Printer - print page ranges of PDF files with different settings
per range (pages per sheet, orientation, color, paper, duplex, copies).

Copyright (C) 2026 Artermo
Licensed under the GNU Affero General Public License v3.0 (see LICENSE).
"""
import json
import math
import os
import sys

import pymupdf
from PySide6.QtCore import (QRect, QRectF, QSettings, QSize,
                            QStandardPaths, Qt, QTimer)
from PySide6.QtCore import QEvent
from PySide6.QtGui import (QColor, QFont, QIcon, QImage, QKeySequence,
                           QPainter, QPen, QPixmap, QShortcut)
from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog,
    QDialogButtonBox, QFileDialog, QFormLayout, QFrame, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QListView, QListWidget, QListWidgetItem,
    QMainWindow, QMessageBox, QProgressDialog, QPushButton, QSpinBox,
    QSplitter, QStyledItemDelegate, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget)

import prp_core as core
from prp_core import (
    COLOR, DEFAULT_JOB, DUPLEX, LANGS,
    NUP, ORIENT, PAPER, QUALITY, SCALE, VECTOR_OK,
    VERSION, clean_job, close_pdf_doc, coverage_map, fingerprint,
    format_range, job_sheets, label, make_sheets, open_pdf, page_format,
    paper_sheets, parse_range, print_job_vector, set_language, sheet_landscape, system_language,
    tr, unordered)
from prp_qt import paint_sheet, print_job, printer_limits

JOB_COLORS = ["#2563eb", "#16a34a", "#d97706", "#9333ea", "#0891b2",
              "#db2777", "#65a30d", "#ea580c", "#4f46e5", "#0d9488"]
DUP_COLOR = "#dc2626"


def job_color(job):
    """Each job keeps its color when the list is sorted or reordered."""
    return JOB_COLORS[job.get("cid", 0) % len(JOB_COLORS)]



# --------------------------------------------------------------------------
# UI helpers
# --------------------------------------------------------------------------
STYLE = """
QMainWindow, QDialog, QWidget { background:#f4f5f7; color:#1f2933; font-size:10pt; }
QListWidget, QTableWidget { background:white; border:1px solid #d5d9e0; border-radius:6px; }
QListWidget#thumbs::item { border-radius:6px; padding:4px; }
QListWidget#thumbs::item:selected { background:#bfdbfe; color:#1f2933; }
QListWidget#docs::item { padding:4px; }
QListWidget#docs::item:selected { background:#dbeafe; color:#1f2933; }
QTableWidget::item:selected { background:#dbeafe; color:#1f2933; }
QHeaderView::section { background:#eceef2; border:none; padding:5px; font-weight:600; }
QLineEdit, QComboBox, QSpinBox { background:white; border:1px solid #c5cbd5; border-radius:5px; padding:4px 6px; }
QPushButton { background:white; border:1px solid #c5cbd5; border-radius:5px; padding:6px 10px; }
QPushButton:hover { border-color:#2563eb; }
QPushButton#primary { background:#2563eb; border-color:#2563eb; color:white; font-weight:600; }
QLabel#title { font-weight:700; font-size:11pt; }
QLabel#muted { color:#5b6573; }
QFrame#preview { background:#8b929c; border-radius:8px; }
QFrame#preview QLabel { background:transparent; }
"""


def combo(items):
    c = QComboBox()
    for key, data in items:
        c.addItem(label(key), data)
    return c


def button(text, slot, primary=False):
    b = QPushButton(text)
    b.clicked.connect(lambda _=False: slot())
    if primary:
        b.setObjectName("primary")
    return b


def heading(text):
    lab = QLabel(text)
    lab.setObjectName("title")
    return lab


def swatch(color, size=12):
    pm = QPixmap(size, size)
    pm.fill(QColor(color))
    return QIcon(pm)


def ask(parent, title, text):
    box = QMessageBox(QMessageBox.Question, title, text, parent=parent)
    yes = box.addButton(tr("yes"), QMessageBox.YesRole)
    box.addButton(tr("no"), QMessageBox.NoRole)
    box.exec()
    return box.clickedButton() is yes


class ThumbDelegate(QStyledItemDelegate):
    """Draws a colored bar and job numbers on thumbnails that are in jobs."""

    def __init__(self, win):
        super().__init__(win)
        self.win = win

    def paint(self, p, opt, idx):
        super().paint(p, opt, idx)
        jobs = self.win.cov.get(idx.row() + 1)
        if not jobs:
            if idx.row() + 1 in self.win.excluded.get(self.win.path, ()):
                self.badge(p, opt, "✕", QColor("#6b7280"))
            return
        color = QColor(job_color(self.win.jobs[jobs[0]]) if len(jobs) == 1 else DUP_COLOR)
        r = opt.rect.adjusted(2, 2, -2, -2)
        p.fillRect(QRect(r.x(), r.y() + 4, 5, r.height() - 8), color)
        self.badge(p, opt, ",".join(str(j + 1) for j in jobs), color)

    @staticmethod
    def badge(p, opt, text, color):
        r = opt.rect.adjusted(2, 2, -2, -2)
        p.save()
        f = QFont(opt.font)
        f.setBold(True)
        f.setPointSizeF(max(7.0, f.pointSizeF() - 1))
        p.setFont(f)
        w = p.fontMetrics().horizontalAdvance(text) + 10
        badge = QRect(r.right() - w - 2, r.y() + 2, w, p.fontMetrics().height() + 4)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        p.setBrush(color)
        p.drawRoundedRect(badge, 4, 4)
        p.setPen(Qt.white)
        p.drawText(badge, Qt.AlignCenter, text)
        p.restore()


class MissingDialog(QDialog):
    """Pages not in any job, split into runs of the same page size.
    For each run: add a job, exclude it from printing, or leave it."""

    def __init__(self, parent, doc, path, missing, rules):
        super().__init__(parent)
        self.setWindowTitle(tr("miss_title", f=os.path.basename(path)))
        self.resize(940, 420)
        runs = []
        for p in missing:
            key = page_format(doc[p - 1])
            if runs and runs[-1][1] == key and runs[-1][0][-1] == p - 1:
                runs[-1][0].append(p)
            else:
                runs.append(([p], key))
        v = QVBoxLayout(self)
        hint = QLabel(tr("miss_hint"), wordWrap=True)
        hint.setObjectName("muted")
        v.addWidget(hint)
        cols = [tr("pages"), tr("auto_format"), tr("auto_count"), tr("miss_action"),
                tr("paper"), tr("per_sheet"), tr("color"), tr("duplex")]
        self.table = QTableWidget(len(runs), len(cols))
        self.table.setHorizontalHeaderLabels(cols)
        self.table.verticalHeader().hide()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionMode(QAbstractItemView.NoSelection)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.rows = []
        for r, (pages, key) in enumerate(runs):
            rule = dict(SuggestDialog.default_rule(key[0]), **rules.get("|".join(key), {}))
            small = key[0] in ("A3", "A4", "A5")
            self.table.setItem(r, 0, QTableWidgetItem(format_range(pages)))
            self.table.setItem(r, 1, QTableWidgetItem(f"{key[0]} {tr(key[1])}"))
            self.table.setItem(r, 2, QTableWidgetItem(str(len(pages))))
            act = combo([("act_add", "add"), ("act_exclude", "exclude"), ("act_skip", "skip")])
            act.setCurrentIndex(0 if small and rule.get("include", True) else 1)
            self.table.setCellWidget(r, 3, act)
            widgets = []
            for c, (items, name) in enumerate([(PAPER, "paper"), (NUP, "nup"),
                                                (COLOR, "color"), (DUPLEX, "duplex")], 4):
                w = combo(items)
                w.setCurrentIndex(max(0, w.findData(rule[name])))
                self.table.setCellWidget(r, c, w)
                widgets.append((name, w))
            act.currentIndexChanged.connect(
                lambda _, a=act, ws=widgets: [w.setEnabled(a.currentData() == "add") for _, w in ws])
            for _, w in widgets:
                w.setEnabled(act.currentData() == "add")
            self.rows.append((pages, act, widgets))
        v.addWidget(self.table, 1)
        bb = QDialogButtonBox()
        bb.addButton(tr("apply"), QDialogButtonBox.AcceptRole)
        bb.addButton(tr("cancel"), QDialogButtonBox.RejectRole)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        v.addWidget(bb)

    def choices(self):
        return [(act.currentData(), pages, {name: w.currentData() for name, w in widgets})
                for pages, act, widgets in self.rows]


class SuggestDialog(QDialog):
    """Groups pages of one PDF by page size and lets the user set printing per size."""

    def __init__(self, parent, doc, path, rules):
        super().__init__(parent)
        self.setWindowTitle(tr("auto_title", f=os.path.basename(path)))
        self.resize(820, 420)
        self.keys = []       # per page: (format, orientation)
        self.groups = {}     # key -> [pages]
        for i in range(len(doc)):
            key = page_format(doc[i])
            self.keys.append(key)
            self.groups.setdefault(key, []).append(i + 1)
        v = QVBoxLayout(self)
        hint = QLabel(tr("auto_hint"))
        hint.setObjectName("muted")
        v.addWidget(hint)
        cols = [tr("auto_format"), tr("auto_count"), tr("paper"), tr("per_sheet"),
                tr("color"), tr("duplex"), tr("auto_include")]
        self.table = QTableWidget(len(self.groups), len(cols))
        self.table.setHorizontalHeaderLabels(cols)
        self.table.verticalHeader().hide()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionMode(QAbstractItemView.NoSelection)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.rows = []
        for r, key in enumerate(self.groups):
            rule = dict(self.default_rule(key[0]), **rules.get("|".join(key), {}))
            self.table.setItem(r, 0, QTableWidgetItem(f"{key[0]} {tr(key[1])}"))
            self.table.setItem(r, 1, QTableWidgetItem(str(len(self.groups[key]))))
            widgets = []
            for c, (items, name) in enumerate([(PAPER, "paper"), (NUP, "nup"),
                                                (COLOR, "color"), (DUPLEX, "duplex")], 2):
                w = combo(items)
                w.setCurrentIndex(max(0, w.findData(rule[name])))
                self.table.setCellWidget(r, c, w)
                widgets.append((name, w))
            inc = QCheckBox()
            inc.setChecked(rule.get("include", True))
            box = QWidget()
            h = QHBoxLayout(box)
            h.setContentsMargins(0, 0, 0, 0)
            h.setAlignment(Qt.AlignCenter)
            h.addWidget(inc)
            self.table.setCellWidget(r, 6, box)
            self.rows.append((key, widgets, inc))
        v.addWidget(self.table, 1)
        self.keep_order = QCheckBox(tr("keep_order"))
        self.replace = QCheckBox(tr("replace_jobs"))
        self.replace.setChecked(True)
        v.addWidget(self.keep_order)
        v.addWidget(self.replace)
        bb = QDialogButtonBox()
        bb.addButton(tr("create"), QDialogButtonBox.AcceptRole)
        bb.addButton(tr("cancel"), QDialogButtonBox.RejectRole)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        v.addWidget(bb)

    @staticmethod
    def default_rule(fmt):
        if fmt in ("A4", "A5"):
            return dict(paper="A4", nup=1, color="gray", duplex="none", include=True)
        return dict(paper="A3", nup=1, color="color", duplex="none", include=True)

    def result_rules(self):
        out = {}
        for key, widgets, inc in self.rows:
            rule = {name: w.currentData() for name, w in widgets}
            rule["include"] = inc.isChecked()
            out[key] = rule
        return out

    def make_jobs(self):
        rules = self.result_rules()
        jobs = []
        if self.keep_order.isChecked():
            start = 0
            for i in range(1, len(self.keys) + 1):
                if i == len(self.keys) or self.keys[i] != self.keys[start]:
                    rule = rules[self.keys[start]]
                    if rule["include"]:
                        jobs.append((list(range(start + 1, i + 1)), rule))
                    start = i
        else:
            for key, pages in self.groups.items():
                if rules[key]["include"]:
                    jobs.append((pages, rules[key]))
        return [dict(DEFAULT_JOB, range=format_range(pages),
                     **{k: v for k, v in rule.items() if k != "include"})
                for pages, rule in jobs]


# --------------------------------------------------------------------------
# Main window
# --------------------------------------------------------------------------
class Window(QMainWindow):
    def __init__(self, state=None):
        super().__init__()
        self.settings = QSettings()
        self.docs, self.files, self.thumb_cache = {}, [], {}
        self.path, self.jobs, self.sheet, self.cov = "", [], 0, {}
        self.excluded = {}   # path -> set of pages not printed here (e.g. plotter sheets)
        self.fps = {}        # path -> fingerprint (page count and sizes)
        self.mem_owned = set()  # files whose remembered list this window may change or delete
        self.checking = False
        self.memory_file = os.path.join(
            QStandardPaths.writableLocation(QStandardPaths.AppDataLocation), "remembered_jobs.json")
        try:
            with open(self.memory_file, encoding="utf-8") as f:
                self.memory = json.load(f)
        except (OSError, ValueError):
            self.memory = {}
        self.setWindowTitle(tr("app_title"))
        self.resize(1480, 900)
        self.setAcceptDrops(True)
        self.build_ui()
        if state:
            self.import_state(state)

    # ---------- layout ----------
    def build_ui(self):
        left = QWidget()
        lv = QVBoxLayout(left)
        b = button(tr("add_pdf"), self.ask_open, True)
        b.setToolTip(tr("keys_tip", k=QKeySequence(QKeySequence.Open).toString(QKeySequence.NativeText)))
        lv.addWidget(b)
        lv.addWidget(heading(tr("documents")))
        self.doc_list = QListWidget(objectName="docs")
        self.doc_list.setMaximumHeight(110)
        self.doc_list.currentRowChanged.connect(self.doc_selected)
        lv.addWidget(self.doc_list)
        h = QHBoxLayout()
        reload_btn = button(tr("reload"), lambda: self.reload_pdf(self.path))
        reload_btn.setToolTip(tr("reload_tip"))
        h.addWidget(reload_btn)
        h.addWidget(button(tr("close_pdf"), self.close_pdf))
        lv.addLayout(h)
        hint = QLabel(tr("select_hint"))
        hint.setObjectName("muted")
        lv.addWidget(hint)
        self.thumbs = QListWidget(objectName="thumbs")
        self.thumbs.setViewMode(QListView.IconMode)
        self.thumbs.setIconSize(QSize(130, 160))
        self.thumbs.setGridSize(QSize(160, 196))
        self.thumbs.setResizeMode(QListView.Adjust)
        self.thumbs.setMovement(QListView.Static)
        self.thumbs.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.thumbs.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.thumbs.setItemDelegate(ThumbDelegate(self))
        self.thumbs.itemSelectionChanged.connect(self.selection_to_range)
        lv.addWidget(self.thumbs, 1)
        self.cov_label = QLabel(wordWrap=True)
        lv.addWidget(self.cov_label)
        self.missing_btn = button(tr("add_missing"), self.add_missing)
        self.missing_btn.setToolTip(tr("add_missing_tip"))
        self.missing_btn.hide()
        self.unexclude_btn = button(tr("unexclude"), self.unexclude)
        self.unexclude_btn.hide()
        h = QHBoxLayout()
        h.addWidget(self.missing_btn)
        h.addWidget(self.unexclude_btn)
        lv.addLayout(h)

        mid = QWidget()
        mv = QVBoxLayout(mid)
        mv.addWidget(heading(tr("preview")))
        frame = QFrame(objectName="preview")
        fv = QVBoxLayout(frame)
        self.preview = QLabel(alignment=Qt.AlignCenter)
        self.preview.setMinimumSize(300, 300)
        fv.addWidget(self.preview)
        mv.addWidget(frame, 1)
        nav = QHBoxLayout()
        self.sheet_label = QLabel("-", alignment=Qt.AlignCenter)
        self.prev_btn = button(tr("prev_sheet"), lambda: self.move_sheet(-1))
        self.next_btn = button(tr("next_sheet"), lambda: self.move_sheet(1))
        for b in (self.prev_btn, self.next_btn):
            b.setToolTip(tr("nav_tip"))
            b.setMinimumWidth(150)
        self.sheet_label.setToolTip(tr("nav_tip"))
        nav.addWidget(self.prev_btn)
        nav.addWidget(self.sheet_label, 1)
        nav.addWidget(self.next_btn)
        mv.addLayout(nav)

        right = QWidget()
        rv = QVBoxLayout(right)
        lang_row = QHBoxLayout()
        lang_row.addStretch(1)
        lang_row.addWidget(QLabel(tr("language")))
        self.lang = QComboBox()
        for code, name in LANGS:
            self.lang.addItem(name, code)
        self.lang.setCurrentIndex(core.LANG)
        self.lang.currentIndexChanged.connect(self.change_language)
        lang_row.addWidget(self.lang)
        rv.addLayout(lang_row)

        rv.addWidget(heading(tr("settings")))
        form = QFormLayout()
        self.printer = QComboBox()
        self.printer.addItems(QPrinterInfo.availablePrinterNames())
        saved = self.settings.value("printer", QPrinterInfo.defaultPrinterName())
        if self.printer.findText(saved) >= 0:
            self.printer.setCurrentText(saved)
        self.rng = QLineEdit(placeholderText=tr("range_ph"))
        self.orient, self.color, self.nup = combo(ORIENT), combo(COLOR), combo(NUP)
        self.duplex, self.paper, self.scale = combo(DUPLEX), combo(PAPER), combo(SCALE)
        self.quality = combo(QUALITY)
        self.quality.setToolTip(tr("quality_tip"))
        self.copies = QSpinBox(minimum=1, maximum=99)
        for key, w in [("printer", self.printer), ("pages", self.rng), ("per_sheet", self.nup),
                       ("orientation", self.orient), ("color", self.color), ("paper", self.paper),
                       ("duplex", self.duplex), ("size", self.scale), ("copies", self.copies),
                       ("quality", self.quality)]:
            form.addRow(tr(key), w)
        rv.addLayout(form)
        self.rng.textEdited.connect(lambda _: self.range_changed())
        self.rng.editingFinished.connect(self.range_to_selection)
        for c in (self.orient, self.color, self.nup, self.paper, self.scale):
            c.currentIndexChanged.connect(lambda _: self.range_changed())
        rv.addWidget(button(tr("add_job"), self.add_job, True))
        rv.addWidget(button(tr("suggest"), self.suggest))

        rv.addWidget(heading(tr("jobs")))
        cols = ["col_file", "col_pages", "col_nup", "col_color", "col_paper", "col_copies"]
        self.table = QTableWidget(0, len(cols))
        self.table.setHorizontalHeaderLabels([tr(c) for c in cols])
        hh = self.table.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(0, QHeaderView.Interactive)
        hh.setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 130)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.itemSelectionChanged.connect(self.load_job)
        self.table.setMinimumHeight(150)
        rv.addWidget(self.table, 1)
        self.order_label = QLabel(wordWrap=True)
        self.order_label.setStyleSheet("color:#b45309")
        self.order_label.hide()
        rv.addWidget(self.order_label)
        for row in ([("update", self.update_job), ("duplicate", self.duplicate_job),
                     ("remove", self.remove_job), ("sort", self.sort_jobs)],
                    [("top", lambda: self.move_to(True)), ("▲", lambda: self.move_job(-1)),
                     ("▼", lambda: self.move_job(1)), ("bottom", lambda: self.move_to(False))],
                    [("save_profile", self.save_profile), ("load_profile", self.load_profile)]):
            h = QHBoxLayout()
            for key, slot in row:
                b = button(label(key), slot)
                if key == "sort":
                    b.setToolTip(tr("sort_tip"))
                elif key == "save_profile":
                    b.setToolTip(tr("keys_tip", k=QKeySequence(QKeySequence.Save).toString(QKeySequence.NativeText)))
                elif key == "remove":
                    b.setToolTip(tr("keys_tip", k="Delete"))
                h.addWidget(b)
            rv.addLayout(h)
        sets_row = QHBoxLayout()
        sets_row.addWidget(QLabel(tr("sets")))
        self.sets = QSpinBox(minimum=1, maximum=99)
        sets_row.addWidget(self.sets)
        sets_row.addStretch(1)
        rv.addLayout(sets_row)
        export = button(tr("export_pdf"), self.export_pdf)
        export.setToolTip(tr("export_tip"))
        rv.addWidget(export)
        b = button(tr("print_all"), self.print_all, True)
        b.setToolTip(tr("keys_tip", k=QKeySequence(QKeySequence.Print).toString(QKeySequence.NativeText)))
        rv.addWidget(b)

        split = QSplitter()
        for w in (left, mid, right):
            split.addWidget(w)
        split.setSizes([380, 580, 520])
        split.setStretchFactor(1, 1)
        self.setCentralWidget(split)

        for keys, slot in ((QKeySequence.Open, self.ask_open), (QKeySequence.Print, self.print_all),
                           (QKeySequence.Save, self.save_profile)):
            QShortcut(keys, self, slot)
        QShortcut(QKeySequence.Delete, self.table, self.remove_job, context=Qt.WidgetShortcut)

        self.thumb_timer = QTimer(self)
        self.thumb_timer.timeout.connect(self.render_thumbs)
        self.redraw_timer = QTimer(self, singleShot=True, interval=150)
        self.redraw_timer.timeout.connect(self.draw_preview)

    # ---------- language ----------
    def export_state(self):
        return dict(docs=self.docs, files=self.files, thumb_cache=self.thumb_cache,
                    path=self.path, jobs=self.jobs, sets=self.sets.value(), excluded=self.excluded, fps=self.fps,
                    mem_owned=self.mem_owned,
                    form=self.form_job(), geometry=self.saveGeometry())

    def import_state(self, st):
        self.docs, self.files, self.thumb_cache = st["docs"], st["files"], st["thumb_cache"]
        self.jobs, self.excluded, self.fps = st["jobs"], st["excluded"], st["fps"]
        self.mem_owned = st["mem_owned"]
        self.sets.setValue(st["sets"])
        self.restoreGeometry(st["geometry"])
        self.fill_doc_list()
        if st["path"]:
            self.set_current(st["path"])
            self.set_form(st["form"])
        self.refresh_table()

    def change_language(self):
        code = self.lang.currentData()
        self.settings.setValue("lang", code)
        set_language(code)
        new = Window(self.export_state())
        QApplication.instance().win = new
        if not self.isMaximized():
            new.setGeometry(self.geometry())
        new.show()
        self.thumb_timer.stop()
        self.close()

    # ---------- documents ----------
    def ask_open(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, tr("add_pdf"), self.settings.value("dir", ""), tr("pdf_filter"))
        if paths:
            self.open_pdfs(paths)

    def open_pdfs(self, paths):
        last = None
        for path in paths:
            path = os.path.abspath(path)
            if path in self.docs:
                last = path
                continue
            try:
                doc = open_pdf(path)
            except Exception as e:
                QMessageBox.warning(self, tr("error"), tr("err_open", f=path, e=e))
                continue
            self.docs[path] = doc
            self.files.append(path)
            self.thumb_cache[path] = [None] * len(doc)
            self.fps[path] = fingerprint(doc)
            self.settings.setValue("dir", os.path.dirname(path))
            self.restore_memory(path)
            last = path
        if last:
            self.fill_doc_list()
            self.set_current(last)
            self.refresh_table()

    def fill_doc_list(self):
        self.doc_list.blockSignals(True)
        self.doc_list.clear()
        for p in self.files:
            item = QListWidgetItem(f"{os.path.basename(p)}   ({len(self.docs[p])})")
            item.setToolTip(p)
            self.doc_list.addItem(item)
        if self.path in self.files:
            self.doc_list.setCurrentRow(self.files.index(self.path))
        self.doc_list.blockSignals(False)

    def doc_selected(self, row):
        if 0 <= row < len(self.files) and self.files[row] != self.path:
            self.set_current(self.files[row])

    def set_current(self, path):
        self.path, self.sheet = path, 0
        doc = self.docs[path]
        self.doc_list.blockSignals(True)
        self.doc_list.setCurrentRow(self.files.index(path))
        self.doc_list.blockSignals(False)
        self.setWindowTitle(f"{os.path.basename(path)} — {tr('app_title')}")
        blank = QPixmap(100, 140)
        blank.fill(Qt.white)
        self.thumbs.blockSignals(True)
        self.thumbs.clear()
        for i, pm in enumerate(self.thumb_cache[path]):
            item = QListWidgetItem(self.thumb_icon(pm) if pm else QIcon(blank), str(i + 1))
            item.setTextAlignment(Qt.AlignCenter)
            self.thumbs.addItem(item)
        self.thumbs.blockSignals(False)
        self.thumb_timer.start(0)
        self.rng.setText(f"1-{len(doc)}")
        self.update_coverage()
        self.range_changed()

    def close_pdf(self):
        if not self.path:
            return
        path = self.path
        n = sum(j["file"] == path for j in self.jobs)
        if n and not ask(self, tr("close_pdf"), tr("close_confirm", f=os.path.basename(path), n=n)):
            return
        self.jobs = [j for j in self.jobs if j["file"] != path]
        i = self.files.index(path)
        self.files.remove(path)
        close_pdf_doc(self.docs.pop(path))
        self.fps.pop(path, None)
        self.thumb_cache.pop(path)
        self.excluded.pop(path, None)
        self.path = ""
        self.fill_doc_list()
        if self.files:
            self.set_current(self.files[min(i, len(self.files) - 1)])
        else:
            self.thumbs.clear()
            self.preview.clear()
            self.sheet_label.setText("-")
            self.rng.clear()
            self.setWindowTitle(tr("app_title"))
        self.refresh_table()

    @staticmethod
    def thumb_icon(pm):
        icon = QIcon()
        icon.addPixmap(pm, QIcon.Normal)
        icon.addPixmap(pm, QIcon.Selected)
        return icon

    def render_thumbs(self):
        cache = self.thumb_cache.get(self.path)
        if cache is None:
            self.thumb_timer.stop()
            return
        doc, done = self.docs[self.path], 0
        for i, pm in enumerate(cache):
            if pm is not None:
                continue
            page = doc[i]
            z = min(130 / page.rect.width, 160 / page.rect.height)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            cache[i] = QPixmap.fromImage(img.copy())
            self.thumbs.item(i).setIcon(self.thumb_icon(cache[i]))
            done += 1
            if done == 4:
                return
        self.thumb_timer.stop()

    def dragEnterEvent(self, e):
        if any(u.toLocalFile().lower().endswith(".pdf") for u in e.mimeData().urls()):
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.open_pdfs([u.toLocalFile() for u in e.mimeData().urls()
                        if u.toLocalFile().lower().endswith(".pdf")])

    # ---------- new revision on disk ----------
    def reload_pdf(self, path):
        if path not in self.docs:
            return
        try:
            new = open_pdf(path)
        except Exception as e:
            QMessageBox.warning(self, tr("error"), tr("err_open", f=path, e=e))
            return
        old_fp, new_fp, n = self.fps.get(path), fingerprint(new), len(new)
        close_pdf_doc(self.docs[path])
        self.docs[path], self.fps[path] = new, new_fp
        self.thumb_cache[path] = [None] * n
        removed, keep = [], []
        for i, j in enumerate(self.jobs):
            if j["file"] == path:
                try:
                    parse_range(j["range"], n)
                except ValueError:
                    removed.append(f"{i + 1}: {j['range']}")
                    continue
            keep.append(j)
        self.jobs = keep
        if path in self.excluded:
            self.excluded[path] = {p for p in self.excluded[path] if p <= n}
        self.fill_doc_list()
        if self.path == path:
            self.set_current(path)
        self.refresh_table()
        self.statusBar().showMessage(tr("reloaded", f=os.path.basename(path)), 8000)
        if removed:
            QMessageBox.warning(self, tr("reload"), tr("reload_bad", n=n, list="\n".join(removed)))
        elif old_fp and old_fp["formats"] != new_fp["formats"]:
            QMessageBox.information(self, tr("reload"), tr("reload_formats"))

    def check_disk(self):
        """Offers to reload PDFs that were changed on disk (asks once per change)."""
        if self.checking:
            return
        self.checking = True
        try:
            for path in list(self.files):
                doc = self.docs.get(path)
                try:
                    mtime = os.path.getmtime(path)
                except OSError:
                    continue
                if doc is None or mtime == getattr(doc, "prp_mtime", mtime):
                    continue
                doc.prp_mtime = mtime
                if ask(self, tr("reload"), tr("changed_disk", f=os.path.basename(path))):
                    self.reload_pdf(path)
        finally:
            self.checking = False

    def changeEvent(self, e):
        super().changeEvent(e)
        if e.type() == QEvent.ActivationChange and self.isActiveWindow():
            QTimer.singleShot(0, self.check_disk)

    # ---------- remembered jobs per file name ----------
    def restore_memory(self, path):
        name = os.path.basename(path)
        saved = self.memory.get(name.lower())
        if not saved or any(j["file"] == path for j in self.jobs):
            return
        if isinstance(saved, list):  # older format: jobs only
            saved = dict(jobs=saved)
        if not isinstance(saved, dict):
            return
        n, jobs = len(self.docs[path]), []
        for k, j in enumerate(saved.get("jobs") or [], 1):
            try:
                jobs.append(dict(clean_job(j, k, n), file=path))
            except ValueError:
                pass
        try:
            excl = set(parse_range(saved["excluded"], n)) if saved.get("excluded") else set()
        except (ValueError, TypeError):
            excl = set()
        if not jobs and not excl:
            return
        old, now = saved.get("fp"), self.fps[path]
        if isinstance(old, dict) and old != now:  # same name, but not the same document
            diff = (tr("fp_pages", a=old.get("pages"), b=n) if old.get("pages") != n
                    else tr("fp_formats"))
            if not ask(self, tr("app_title"), tr("fp_changed", f=name, d=diff, n=len(jobs))):
                return
        self.jobs += jobs
        if excl:
            self.excluded[path] = excl
        if jobs:
            self.statusBar().showMessage(tr("restored", f=name, n=len(jobs)), 8000)

    def save_memory(self):
        for path in self.files:
            key = os.path.basename(path).lower()
            jobs = [{k: v for k, v in j.items() if k != "file"} for j in self.jobs if j["file"] == path]
            excl = format_range(sorted(self.excluded.get(path, ())))
            if jobs or excl:
                self.mem_owned.add(path)
                self.memory.pop(key, None)  # move to the end: newest last
                self.memory[key] = dict(jobs=jobs, excluded=excl, fp=self.fps.get(path))
            elif path in self.mem_owned:  # the user removed all jobs of this file
                self.memory.pop(key, None)
        while len(self.memory) > 300:
            self.memory.pop(next(iter(self.memory)))
        try:
            os.makedirs(os.path.dirname(self.memory_file), exist_ok=True)
            with open(self.memory_file, "w", encoding="utf-8") as f:
                json.dump(self.memory, f, ensure_ascii=False)
        except OSError:
            pass

    # ---------- selection, preview ----------
    def selection_to_range(self):
        pages = sorted(self.thumbs.row(i) + 1 for i in self.thumbs.selectedItems())
        if pages:
            self.rng.setText(format_range(pages))
            self.range_changed()

    def range_to_selection(self):
        if not self.path:
            return
        try:
            pages = parse_range(self.rng.text(), len(self.docs[self.path]))
        except ValueError:
            return
        self.thumbs.blockSignals(True)
        self.thumbs.clearSelection()
        for p in pages:
            self.thumbs.item(p - 1).setSelected(True)
        self.thumbs.scrollToItem(self.thumbs.item(pages[0] - 1))
        self.thumbs.blockSignals(False)
        self.thumbs.viewport().update()

    def form_job(self):
        return dict(file=self.path, range=self.rng.text().strip(),
                    orient=self.orient.currentData(), color=self.color.currentData(),
                    nup=self.nup.currentData(), paper=self.paper.currentData(),
                    duplex=self.duplex.currentData(), scale=self.scale.currentData(),
                    copies=self.copies.value(), quality=self.quality.currentData())

    def set_form(self, j):
        self.rng.setText(j["range"])
        for name in ("orient", "color", "nup", "paper", "duplex", "scale", "quality"):
            c = getattr(self, name)
            c.setCurrentIndex(max(0, c.findData(j[name])))
        self.copies.setValue(j["copies"])
        self.range_to_selection()
        self.range_changed()

    def range_changed(self):
        self.sheet = 0
        self.redraw_timer.start()

    def move_sheet(self, d):
        self.sheet += d
        self.draw_preview()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.redraw_timer.start()

    def draw_preview(self):
        if not self.path:
            return
        doc, job = self.docs[self.path], self.form_job()
        try:
            pages = parse_range(job["range"], len(doc))
        except ValueError as e:
            self.preview.clear()
            self.sheet_label.setText(str(e))
            return
        nup = job["nup"]
        total = math.ceil(len(pages) / nup)
        self.sheet = max(0, min(self.sheet, total - 1))
        w_mm, h_mm = (297, 420) if job["paper"] == "A3" else (210, 297)
        if sheet_landscape(doc, job, pages):
            w_mm, h_mm = h_mm, w_mm
        box = self.preview.size()
        ratio = self.devicePixelRatioF()
        ppm = min((box.width() - 10) / w_mm, (box.height() - 10) / h_mm) * ratio
        pm = QPixmap(max(1, int(w_mm * ppm)), max(1, int(h_mm * ppm)))
        pm.fill(Qt.white)
        painter = QPainter(pm)
        painter.setRenderHint(QPainter.SmoothPixmapTransform)
        m = 5 * ppm
        area = QRectF(m, m, pm.width() - 2 * m, pm.height() - 2 * m)
        paint_sheet(painter, area, doc, pages[self.sheet * nup:(self.sheet + 1) * nup],
                    job, ppm * 25.4)
        painter.setPen(QPen(QColor("#c5cbd5"), 1, Qt.DashLine))
        painter.drawRect(area)
        painter.end()
        pm.setDevicePixelRatio(ratio)
        self.preview.setPixmap(pm)
        self.sheet_label.setText(tr("sheet_info", i=self.sheet + 1, n=total, p=len(pages)))
        self.prev_btn.setEnabled(self.sheet > 0)
        self.next_btn.setEnabled(self.sheet < total - 1)

    # ---------- coverage ----------
    def coverage(self, path):
        return coverage_map([(i, j["range"]) for i, j in enumerate(self.jobs) if j["file"] == path],
                            len(self.docs[path]))

    def missing_pages(self, path):
        cov, excl = self.coverage(path), self.excluded.get(path, set())
        return [p for p in range(1, len(self.docs[path]) + 1) if p not in cov and p not in excl]

    def update_coverage(self):
        if not self.path:
            self.cov = {}
            self.cov_label.clear()
            self.missing_btn.hide()
            self.unexclude_btn.hide()
            return
        self.cov = self.coverage(self.path)
        n = len(self.docs[self.path])
        lines = [tr("coverage", c=len(self.cov), n=n)]
        missing = self.missing_pages(self.path)
        excl = sorted(self.excluded.get(self.path, ()))
        started = bool(self.cov or excl)
        self.missing_btn.setVisible(bool(missing and started))
        self.unexclude_btn.setVisible(bool(excl))
        if missing and started:
            lines.append(f"<span style='color:{DUP_COLOR}'>{tr('cov_missing', u=format_range(missing))}</span>")
        if excl:
            lines.append(f"<span style='color:#5b6573'>{tr('cov_excluded', x=format_range(excl))}</span>")
        dup = sorted(p for p, js in self.cov.items() if len(js) > 1)
        if dup:
            lines.append(f"<span style='color:#b45309'>{tr('cov_dup', d=format_range(dup))}</span>")
        self.cov_label.setText("<br>".join(lines))
        self.thumbs.viewport().update()

    # ---------- jobs ----------
    def valid_job(self):
        if not self.path:
            QMessageBox.information(self, tr("app_title"), tr("open_first"))
            return None
        job = self.form_job()
        try:
            parse_range(job["range"], len(self.docs[self.path]))
        except ValueError as e:
            QMessageBox.warning(self, tr("pages"), str(e))
            return None
        return job

    def refresh_table(self, select=-1):
        used = {j["cid"] for j in self.jobs if "cid" in j}
        nxt = max(used, default=-1) + 1
        for j in self.jobs:  # new jobs get the next free color
            if "cid" not in j or j["cid"] is None:
                j["cid"], nxt = nxt, nxt + 1
        self.table.blockSignals(True)
        self.table.setRowCount(len(self.jobs))
        names = {d: label(k) for items in (COLOR, ORIENT) for k, d in items}
        names.update(gray=tr("bw_short"))
        bad = self.out_of_order()
        for r, j in enumerate(self.jobs):
            values = [os.path.basename(j["file"]), j["range"], str(j["nup"]), names[j["color"]],
                      j["paper"], str(j["copies"])]
            for c, v in enumerate(values):
                item = QTableWidgetItem(v)
                item.setToolTip(f"{j['file']}\n{j['range']}  ·  {names[j['orient']]}")
                if r in bad:
                    item.setBackground(QColor("#fde68a"))
                    item.setToolTip(tr("order_row"))
                    if c == 1:
                        item.setText("⚠ " + v)
                if c == 0:
                    item.setIcon(swatch(job_color(j)))
                self.table.setItem(r, c, item)
        self.table.clearSelection()
        if 0 <= select < len(self.jobs):
            self.table.selectRow(select)
        self.table.blockSignals(False)
        self.order_label.setVisible(bool(bad))
        self.order_label.setText(tr("order_warn", list=", ".join(str(i + 1) for i in sorted(bad))))
        self.update_coverage()
        self.save_memory()

    def add_missing(self):
        missing = self.missing_pages(self.path)
        if not missing:
            return
        try:
            rules = json.loads(self.settings.value("rules", "{}"))
        except ValueError:
            rules = {}
        dlg = MissingDialog(self, self.docs[self.path], self.path, missing, rules)
        if dlg.exec() != QDialog.Accepted:
            return
        ordered = not self.out_of_order()
        base = self.form_job()
        for action, pages, settings in dlg.choices():
            if action == "add":
                self.jobs.append(dict(base, range=format_range(pages), orient="auto",
                                      scale="fit", **settings))
            elif action == "exclude":
                self.excluded.setdefault(self.path, set()).update(pages)
        if ordered:
            self.sort_jobs()
        else:
            self.refresh_table()

    def unexclude(self):
        self.excluded.pop(self.path, None)
        self.refresh_table(self.current_row())

    def first_page(self, job):
        try:
            return parse_range(job["range"], len(self.docs[job["file"]]))[0]
        except (ValueError, KeyError):
            return 0

    def out_of_order(self):
        """Jobs whose first page is lower than that of a job above them (same file)."""
        return unordered([(j["file"], self.first_page(j)) for j in self.jobs])

    def sort_jobs(self):
        r = self.current_row()
        selected = self.jobs[r] if r >= 0 else None
        files = list(dict.fromkeys(j["file"] for j in self.jobs))
        self.jobs.sort(key=lambda j: (files.index(j["file"]), self.first_page(j)))
        self.refresh_table(next((i for i, j in enumerate(self.jobs) if j is selected), -1))

    def current_row(self):
        rows = self.table.selectionModel().selectedRows()
        return rows[0].row() if rows else -1

    def add_job(self):
        job = self.valid_job()
        if job:
            self.jobs.append(job)
            self.refresh_table()

    def update_job(self):
        r, job = self.current_row(), self.valid_job()
        if r >= 0 and job:
            self.jobs[r] = dict(job, cid=self.jobs[r].get("cid"))
            self.refresh_table(r)

    def duplicate_job(self):
        r = self.current_row()
        if r >= 0:
            self.jobs.insert(r + 1, {k: v for k, v in self.jobs[r].items() if k != "cid"})
            self.refresh_table(r + 1)

    def remove_job(self):
        r = self.current_row()
        if r >= 0:
            del self.jobs[r]
            self.refresh_table(min(r, len(self.jobs) - 1))

    def move_job(self, d):
        r = self.current_row()
        if r >= 0 and 0 <= r + d < len(self.jobs):
            self.jobs[r], self.jobs[r + d] = self.jobs[r + d], self.jobs[r]
            self.refresh_table(r + d)

    def move_to(self, top):
        r = self.current_row()
        if r < 0:
            return
        job = self.jobs.pop(r)
        if top:
            self.jobs.insert(0, job)
        else:
            self.jobs.append(job)
        self.refresh_table(0 if top else len(self.jobs) - 1)

    def load_job(self):
        r = self.current_row()
        if r < 0:
            return
        j = self.jobs[r]
        if j["file"] != self.path:
            self.set_current(j["file"])
        self.set_form(j)

    def suggest(self):
        if not self.path:
            QMessageBox.information(self, tr("app_title"), tr("open_first"))
            return
        try:
            rules = json.loads(self.settings.value("rules", "{}"))
        except ValueError:
            rules = {}
        dlg = SuggestDialog(self, self.docs[self.path], self.path, rules)
        if dlg.exec() != QDialog.Accepted:
            return
        for key, rule in dlg.result_rules().items():
            rules["|".join(key)] = rule
        self.settings.setValue("rules", json.dumps(rules))
        new = [dict(j, file=self.path) for j in dlg.make_jobs()]
        if dlg.replace.isChecked():
            self.jobs = [j for j in self.jobs if j["file"] != self.path]
        self.jobs += new
        self.refresh_table()

    # ---------- profiles ----------
    def save_profile(self):
        base = self.path or (self.files[0] if self.files else "")
        start = os.path.splitext(base)[0] + "_profil.json" if base else "profil.json"
        path, _ = QFileDialog.getSaveFileName(self, tr("save_profile"), start, tr("profile_filter"))
        if not path:
            return
        data = dict(app="pdf-range-printer", version=2, sets=self.sets.value(), jobs=self.jobs,
                    excluded={p: format_range(sorted(x)) for p, x in self.excluded.items() if x})
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except OSError as e:
            QMessageBox.warning(self, tr("error"), str(e))

    def read_profile(self, path):
        return core.read_profile_file(path, self.path)

    def load_profile(self, path=None):
        if path is None:
            path, _ = QFileDialog.getOpenFileName(self, tr("load_profile"), self.settings.value("dir", ""),
                                                  tr("profile_filter"))
        if not path:
            return
        try:
            jobs, excluded, sets, missing = self.read_profile(path)
        except (OSError, ValueError) as e:
            QMessageBox.warning(self, tr("profile"), str(e) or tr("profile_bad"))
            return
        append = False
        if self.jobs:
            box = QMessageBox(QMessageBox.Question, tr("profile"), tr("load_mode", n=len(self.jobs)), parent=self)
            rep_btn = box.addButton(tr("replace"), QMessageBox.AcceptRole)
            add_btn = box.addButton(tr("append"), QMessageBox.AcceptRole)
            box.addButton(tr("cancel"), QMessageBox.RejectRole)
            box.exec()
            if box.clickedButton() not in (rep_btn, add_btn):
                return
            append = box.clickedButton() is add_btn
        self.open_pdfs(sorted({j["file"] for j in jobs} - set(self.docs)))
        missing += [j["file"] for j in jobs if j["file"] not in self.docs]
        errors = core.check_ranges(jobs, self.docs)  # ranges can be checked only with the PDFs open
        if errors:
            QMessageBox.warning(self, tr("profile"), "\n".join(errors[:10]))
            return
        jobs = [{k: v for k, v in j.items() if k != "cid"} if append else j
                for j in jobs if j["file"] in self.docs]
        if append:
            self.jobs += jobs
        else:
            self.jobs = jobs
            self.excluded = {}
            self.sets.setValue(sets)
        for f, rng in excluded.items():
            if f in self.docs:
                try:
                    self.excluded.setdefault(f, set()).update(parse_range(rng, len(self.docs[f])))
                except ValueError:
                    pass
        self.refresh_table()
        if missing:
            QMessageBox.warning(self, tr("profile"),
                                tr("profile_missing", list="\n".join(sorted(set(missing)))))

    # ---------- printing ----------
    def print_checks(self, name):
        """Warnings shown in the print confirmation: printer abilities, pages left out or doubled."""
        out = printer_limits(name, self.jobs)
        for path, rep in core.page_report(self.jobs, self.docs, self.excluded).items():
            name_ = os.path.basename(path)
            if rep["missing"]:
                out.append(tr("chk_missing", list=f"{name_}: {format_range(rep['missing'])}"))
            if rep["doubled"]:
                out.append(tr("chk_dup", list=f"{name_}: {format_range(rep['doubled'])}"))
        return out

    def print_all(self):
        if not self.jobs:
            QMessageBox.information(self, tr("print"), tr("need_jobs"))
            return
        name = self.printer.currentText()
        if not name:
            QMessageBox.warning(self, tr("print"), tr("no_printer"))
            return
        self.check_disk()
        try:
            per_job = [job_sheets(self.docs[j["file"]], j) * j["copies"] for j in self.jobs]
            paper = {}
            for j in self.jobs:
                key = f"{j['paper']}, {label('gray' if j['color'] == 'gray' else 'colour')}"
                paper[key] = paper.get(key, 0) + paper_sheets(self.docs[j["file"]], j) * j["copies"]
        except ValueError as e:
            QMessageBox.warning(self, tr("pages"), str(e))
            return
        bad = self.out_of_order()
        if bad:
            box = QMessageBox(QMessageBox.Warning, tr("print"),
                              tr("order_print", list=", ".join(str(i + 1) for i in sorted(bad))), parent=self)
            sort = box.addButton(tr("sort_print"), QMessageBox.AcceptRole)
            as_is = box.addButton(tr("print_as_is"), QMessageBox.DestructiveRole)
            box.addButton(tr("cancel"), QMessageBox.RejectRole)
            box.exec()
            if box.clickedButton() is sort:
                self.sort_jobs()
                per_job = [job_sheets(self.docs[j["file"]], j) * j["copies"] for j in self.jobs]
            elif box.clickedButton() is not as_is:
                return
        sets = self.sets.value()
        total = sum(per_job) * sets
        paper_lines = "\n".join(tr("sheet_count", fmt=k, n=v * sets) for k, v in sorted(paper.items()))
        text = tr("confirm_print", j=len(self.jobs), s=sets, p=name, paper=paper_lines)
        checks = self.print_checks(name)
        if checks:
            text = tr("check_title") + "\n" + "\n".join("•  " + c for c in checks) + "\n\n" + text
        if not ask(self, tr("print"), text):
            return
        if not VECTOR_OK and any(j["quality"] == "vector" for j in self.jobs):
            QMessageBox.information(self, tr("print"), tr("no_vector"))
        self.settings.setValue("printer", name)
        bar = QProgressDialog("", tr("cancel"), 0, total, self)
        bar.setWindowTitle(tr("print"))
        bar.setWindowModality(Qt.WindowModal)
        bar.setMinimumDuration(0)
        done = [0]

        def progress():
            bar.setValue(done[0])
            bar.setLabelText(tr("sending", i=done[0] + 1, n=total))
            QApplication.processEvents()
            done[0] += 1
            return not bar.wasCanceled()

        queue = [(s, i) for s in range(sets) for i in range(len(self.jobs))]
        k = 0
        while k < len(queue):
            i = queue[k][1]
            job, start = self.jobs[i], done[0]
            try:
                docname = f"{os.path.basename(job['file'])} [{job['range']}]"
                doc = self.docs[job["file"]]
                if job["quality"] == "vector" and VECTOR_OK:
                    ok = print_job_vector(name, doc, job, docname, progress)
                else:
                    printer = QPrinter(QPrinterInfo.printerInfo(name), QPrinter.HighResolution)
                    printer.setResolution(job["quality"] if job["quality"] != "vector" else 300)
                    printer.setDocName(docname)
                    ok = print_job(printer, doc, job, progress)
                if not ok:
                    bar.close()
                    QMessageBox.information(self, tr("print"), tr("canceled", n=i + 1))
                    return
            except Exception as e:
                box = QMessageBox(QMessageBox.Critical, tr("error"),
                                  tr("job_failed", n=i + 1, r=job["range"], e=e, done=k, total=len(queue)),
                                  parent=self)
                retry = box.addButton(tr("retry"), QMessageBox.AcceptRole)
                skip = box.addButton(tr("skip_job"), QMessageBox.AcceptRole)
                box.addButton(tr("stop"), QMessageBox.RejectRole)
                box.exec()
                if box.clickedButton() is retry:
                    done[0] = start
                    continue
                if box.clickedButton() is not skip:
                    bar.close()
                    return
                done[0] = start + per_job[i]
            k += 1
        bar.setValue(total)
        QMessageBox.information(self, tr("finished"), tr("done"))

    def export_pdf(self):
        if not self.jobs:
            QMessageBox.information(self, tr("print"), tr("need_jobs"))
            return
        self.check_disk()
        base = self.path or self.jobs[0]["file"]
        path, _ = QFileDialog.getSaveFileName(self, tr("export_pdf"), os.path.splitext(base)[0] + "_stampa.pdf",
                                              tr("pdf_filter"))
        if not path:
            return
        if os.path.abspath(path) in self.docs:
            QMessageBox.warning(self, tr("error"), os.path.basename(path))
            return
        try:
            total = sum(job_sheets(self.docs[j["file"]], j) for j in self.jobs)
        except ValueError as e:
            QMessageBox.warning(self, tr("pages"), str(e))
            return
        bar = QProgressDialog("", tr("cancel"), 0, total, self)
        bar.setWindowTitle(tr("export_pdf"))
        bar.setWindowModality(Qt.WindowModal)
        bar.setMinimumDuration(300)
        done = [0]

        def progress():
            bar.setValue(done[0])
            bar.setLabelText(tr("exporting", i=done[0] + 1, n=total))
            QApplication.processEvents()
            done[0] += 1
            return not bar.wasCanceled()

        out = pymupdf.open()
        try:
            for job in self.jobs:
                sheets = make_sheets(self.docs[job["file"]], job, progress=progress)
                if sheets is None:  # cancelled
                    return
                out.insert_pdf(sheets)
                sheets.close()
            out.save(path, garbage=3, deflate=True)
            n = len(out)
        except Exception as e:
            QMessageBox.critical(self, tr("error"), str(e))
            return
        finally:
            out.close()
            bar.close()
        QMessageBox.information(self, tr("export_pdf"), tr("exported", f=path, n=n))

def main():
    app = QApplication(sys.argv)
    app.setOrganizationName("Artermo")
    app.setApplicationName("PDFRangePrinter")
    app.setApplicationVersion(VERSION)
    app.setStyle("Fusion")
    app.setStyleSheet(STYLE)
    set_language(QSettings().value("lang", system_language()))
    app.win = Window()
    app.win.show()
    pdfs = [a for a in sys.argv[1:] if a.lower().endswith(".pdf")]
    if "--selftest" in sys.argv:  # used by the build: window, thumbnails and preview work
        sys.exit(selftest(app, pdfs))
    if pdfs:
        app.win.open_pdfs(pdfs)
    if "--profile" in sys.argv[:-1]:  # e.g. from the MCP server: show jobs for review
        app.win.load_profile(sys.argv[sys.argv.index("--profile") + 1])
    sys.exit(app.exec())


def selftest(app, pdfs):
    import time
    try:
        win = app.win
        win.open_pdfs(pdfs)
        end = time.time() + 20
        while win.thumb_timer.isActive() and time.time() < end:
            app.processEvents()
        win.draw_preview()
        app.processEvents()
        pm = win.preview.pixmap()
        ok = bool(win.path) and pm is not None and not pm.isNull() and not win.thumb_timer.isActive()
        return 0 if ok else 1
    except Exception:
        return 2


if __name__ == "__main__":
    main()
