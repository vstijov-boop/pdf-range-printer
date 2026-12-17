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
import tempfile

import pymupdf

try:  # vector printing on Windows: PDFium draws pages straight into the printer's device context
    import pypdfium2 as pdfium
    import pypdfium2.raw as pdfium_c
    import win32con
    import win32gui
    import win32print
    VECTOR_OK = hasattr(pdfium_c, "FPDF_RenderPage")
except ImportError:
    VECTOR_OK = False
from PySide6.QtCore import (QLocale, QMarginsF, QRect, QRectF, QSettings, QSize,
                            QStandardPaths, Qt, QTimer)
from PySide6.QtCore import QEvent
from PySide6.QtGui import (QColor, QFont, QIcon, QImage, QKeySequence, QPageLayout, QPageSize,
                           QPainter, QPen, QPixmap, QShortcut)
from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog,
    QDialogButtonBox, QFileDialog, QFormLayout, QFrame, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QListView, QListWidget, QListWidgetItem,
    QMainWindow, QMessageBox, QProgressDialog, QPushButton, QSpinBox,
    QSplitter, QStyledItemDelegate, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget)

APP_NAME = "PDF Range Printer"
VERSION = "1.3.0"

# --------------------------------------------------------------------------
# Languages. To add a language: add it to LANGS and a column to every entry.
# --------------------------------------------------------------------------
LANGS = [("bcs", "Bosanski / Hrvatski / Srpski"), ("en", "English")]
LANG = 1

S = {
    "app_title": ("PDF štampa po opsezima", "PDF Range Printer"),
    "language": ("Jezik", "Language"),
    "documents": ("Dokumenti", "Documents"),
    "add_pdf": ("Dodaj PDF…", "Add PDF…"),
    "close_pdf": ("Zatvori izabrani", "Close selected"),
    "select_hint": ("Klik, Shift+klik ili Ctrl+klik za izbor strana",
                    "Click, Shift+click or Ctrl+click to select pages"),
    "preview": ("Prikaz lista prije štampe", "Sheet preview"),
    "settings": ("Podešavanja opsega", "Range settings"),
    "printer": ("Štampač", "Printer"),
    "pages": ("Strane", "Pages"),
    "per_sheet": ("Strana po listu", "Pages per sheet"),
    "orientation": ("Orijentacija", "Orientation"),
    "color": ("Boja", "Color"),
    "paper": ("Papir", "Paper"),
    "duplex": ("Obostrano", "Two-sided"),
    "size": ("Veličina", "Size"),
    "copies": ("Kopija", "Copies"),
    "quality": ("Kvalitet", "Quality"),
    "range_ph": ("npr. 74-489 ili 1-5,8", "e.g. 74-489 or 1-5,8"),
    "add_job": ("＋  Dodaj u listu zadataka", "＋  Add to job list"),
    "suggest": ("Predloži zadatke po formatu strana…", "Suggest jobs by page size…"),
    "jobs": ("Lista zadataka", "Job list"),
    "col_file": ("Fajl", "File"),
    "col_pages": ("Strane", "Pages"),
    "col_nup": ("Po listu", "Per sheet"),
    "col_color": ("Boja", "Color"),
    "col_paper": ("Papir", "Paper"),
    "col_copies": ("Kop.", "Copies"),
    "update": ("Izmijeni izabrani", "Update selected"),
    "duplicate": ("Dupliraj", "Duplicate"),
    "remove": ("Ukloni", "Remove"),
    "sort": ("Sortiraj", "Sort"),
    "sort_tip": ("Poređaj zadatke po fajlu i prvoj strani opsega",
                 "Order jobs by file and by the first page of the range"),
    "order_warn": ("⚠ Zadaci {list} nisu po redu strana. „Sortiraj“ ih poređa.",
                   "⚠ Jobs {list} are not in page order. \"Sort\" puts them in order."),
    "order_row": ("Ovaj zadatak počinje stranom manjom od nekog zadatka iznad njega.",
                  "This job starts at a lower page than a job above it."),
    "order_print": ("Zadaci {list} nisu po redu strana, pa će odštampani listovi biti izmiješani.",
                    "Jobs {list} are not in page order, so the printed sheets will be out of order."),
    "sort_print": ("Sortiraj pa štampaj", "Sort, then print"),
    "print_as_is": ("Štampaj ovako", "Print as is"),
    "top": ("⤒ Na vrh", "⤒ To top"),
    "bottom": ("⤓ Na dno", "⤓ To bottom"),
    "save_profile": ("Snimi profil…", "Save profile…"),
    "load_profile": ("Učitaj profil…", "Load profile…"),
    "sets": ("Kompleta (cijela lista)", "Sets (whole list)"),
    "print_all": ("ŠTAMPAJ SVE", "PRINT ALL"),
    "orient_auto": ("Automatski", "Automatic"),
    "orient_portrait": ("Uspravno", "Portrait"),
    "orient_landscape": ("Položeno", "Landscape"),
    "gray": ("Crno-bijelo", "Black & white"),
    "colour": ("U boji", "Color"),
    "bw_short": ("C/B", "B/W"),
    "dup_none": ("Jednostrano", "One-sided"),
    "dup_long": ("Obostrano, duža ivica", "Two-sided, long edge"),
    "dup_short": ("Obostrano, kraća ivica", "Two-sided, short edge"),
    "fit": ("Uklopi u list", "Fit to sheet"),
    "actual": ("Stvarna veličina (samo 1 po listu)", "Actual size (1 per sheet only)"),
    "q300": ("300 dpi", "300 dpi"),
    "q600": ("600 dpi (sporije)", "600 dpi (slower)"),
    "q_vector": ("Vektorski (oštrije, brže)", "Vector (sharper, faster)"),
    "quality_tip": ("Vektorski: strane idu štampaču kao linije i tekst, bez pretvaranja u sliku. "
                    "Ako neki štampač ne odštampa dobro, izaberi 300 dpi.",
                    "Vector: pages go to the printer as lines and text, not as images. "
                    "If a printer has trouble, choose 300 dpi."),
    "no_vector": ("Vektorska štampa radi samo na Windowsu s paketima pypdfium2 i pywin32. "
                  "Ovi zadaci se štampaju kao slika od 300 dpi.",
                  "Vector printing needs Windows with the pypdfium2 and pywin32 packages. "
                  "These jobs are printed as 300 dpi images."),
    "export_pdf": ("Snimi listu kao PDF…", "Save list as PDF…"),
    "export_tip": ("Cijela lista u jednom PDF-u, s rasporedom kao na štampi (jedan komplet, "
                   "boja se ne mijenja). Za provjeru prije štampe.",
                   "The whole list in one PDF, laid out as printed (one set, colors unchanged). "
                   "Use it to check before printing."),
    "exported": ("Snimljeno: {f}\n{n} listova", "Saved: {f}\n{n} sheets"),
    "sheet_count": ("{fmt}: {n} listova", "{fmt}: {n} sheets"),
    "portrait": ("uspravno", "portrait"),
    "landscape": ("položeno", "landscape"),
    "prev_sheet": ("◀  Prethodni list", "◀  Previous sheet"),
    "next_sheet": ("Sljedeći list  ▶", "Next sheet  ▶"),
    "nav_tip": ("Kreće se kroz listove izabranog opsega. Za kretanje kroz cijeli dokument "
                "klikni sličicu i koristi strelice ← → na tastaturi.",
                "Moves through the sheets of the selected range. To browse the whole document, "
                "click a thumbnail and use the ← → keys."),
    "sheet_info": ("List {i} / {n}   ({p} str.)", "Sheet {i} / {n}   ({p} pages)"),
    "err_range": ("Neispravan opseg: „{part}“", "Invalid range: \"{part}\""),
    "err_outside": ("„{part}“ je izvan dokumenta (1-{n}).",
                    "\"{part}\" is outside the document (1-{n})."),
    "err_empty": ("Opseg je prazan.", "The range is empty."),
    "error": ("Greška", "Error"),
    "err_open": ("Ne mogu otvoriti PDF:\n{f}\n\n{e}", "Cannot open PDF:\n{f}\n\n{e}"),
    "err_pass": ("PDF je zaštićen lozinkom.", "The PDF is password protected."),
    "err_nopages": ("PDF nema strana.", "The PDF has no pages."),
    "err_rejected": ("Štampač nije prihvatio posao.", "The printer did not accept the job."),
    "err_aborted": ("Štampač je prekinuo posao.", "The printer aborted the job."),
    "err_state": ("Štampač je prijavio grešku.", "The printer reported an error."),
    "open_first": ("Prvo otvori PDF.", "Open a PDF first."),
    "need_jobs": ("Otvori PDF i dodaj bar jedan zadatak.", "Open a PDF and add at least one job."),
    "no_printer": ("Nema dostupnog štampača.", "No printer is available."),
    "print": ("Štampa", "Print"),
    "confirm_print": ("Zadataka: {j}\nKompleta: {s}\nŠtampač: {p}\n\nPapir:\n{paper}\n\nPoslati na štampu?",
                      "Jobs: {j}\nSets: {s}\nPrinter: {p}\n\nPaper:\n{paper}\n\nSend to the printer?"),
    "sending": ("Šaljem list {i} od {n}", "Sending sheet {i} of {n}"),
    "cancel": ("Prekini", "Cancel"),
    "canceled": ("Štampa je prekinuta kod zadatka {n}.", "Printing was cancelled at job {n}."),
    "done": ("Svi zadaci su predati u red štampača.", "All jobs were sent to the printer queue."),
    "finished": ("Gotovo", "Done"),
    "yes": ("Da", "Yes"),
    "no": ("Ne", "No"),
    "coverage": ("Pokriveno zadacima: {c} od {n} strana", "Covered by jobs: {c} of {n} pages"),
    "cov_missing": ("Bez zadatka: {u}", "Not in any job: {u}"),
    "add_missing": ("Strane bez zadatka…", "Pages not in any job…"),
    "add_missing_tip": ("Dodaj ih u zadatke ili ih isključi iz štampe (npr. veliki formati za ploter)",
                        "Add them to jobs or exclude them from printing (e.g. large sheets for a plotter)"),
    "unexclude": ("Vrati isključene strane", "Restore excluded pages"),
    "cov_excluded": ("Isključeno iz štampe: {x}", "Excluded from printing: {x}"),
    "miss_title": ("Strane bez zadatka — {f}", "Pages not in any job — {f}"),
    "miss_hint": ("Za svaki niz izaberi šta da se radi. Isključene strane se ne štampaju ovdje "
                  "i ne prijavljuju se kao izostavljene.",
                  "Choose what to do with each run. Excluded pages are not printed here "
                  "and are no longer reported as missing."),
    "miss_action": ("Akcija", "Action"),
    "act_add": ("Dodaj zadatak", "Add job"),
    "act_exclude": ("Isključi (npr. ploter)", "Exclude (e.g. plotter)"),
    "act_skip": ("Ostavi za kasnije", "Leave for later"),
    "apply": ("Primijeni", "Apply"),
    "cov_dup": ("U više zadataka: {d}", "In several jobs: {d}"),
    "restored": ("{f}: vraćena zapamćena lista ({n} zad.)", "{f}: restored remembered jobs ({n})"),
    "close_confirm": ("Zatvoriti {f} i ukloniti njegove zadatke ({n})?",
                      "Close {f} and remove its jobs ({n})?"),
    "profile": ("Profil", "Profile"),
    "profile_filter": ("Profil (*.json)", "Profile (*.json)"),
    "profile_bad": ("Fajl nije profil ovog programa.", "The file is not a profile of this program."),
    "profile_missing": ("Ovi fajlovi iz profila nisu pronađeni, njihovi zadaci su preskočeni:\n\n{list}",
                        "These files from the profile were not found, their jobs were skipped:\n\n{list}"),
    "auto_title": ("Predlog zadataka po formatu — {f}", "Suggest jobs by page size — {f}"),
    "auto_hint": ("Program je razvrstao strane po formatu. Podesi štampu za svaki format.",
                  "Pages are grouped by size. Set up printing for each size."),
    "auto_format": ("Format", "Page size"),
    "auto_count": ("Strana", "Pages"),
    "auto_include": ("Uključi", "Include"),
    "keep_order": ("Poštuj redoslijed strana (poseban zadatak za svaki niz)",
                   "Keep page order (a separate job for each run of pages)"),
    "replace_jobs": ("Zamijeni postojeće zadatke ovog fajla", "Replace existing jobs of this file"),
    "create": ("Napravi zadatke", "Create jobs"),
    "pdf_filter": ("PDF (*.pdf)", "PDF (*.pdf)"),
    "bad_value": ("Zadatak {n}: polje „{k}“ ima nedozvoljenu vrijednost {v}. Dozvoljeno: {ok}.",
                  "Job {n}: field \"{k}\" has an invalid value {v}. Allowed: {ok}."),
    "bad_field": ("Zadatak {n}: nedostaje ili je neispravno polje „{k}“.",
                  "Job {n}: field \"{k}\" is missing or invalid."),
    "bad_sets": ("Broj kompleta mora biti cijeli broj od 1 do 99, a ne {v}.",
                 "The number of sets must be a whole number from 1 to 99, not {v}."),
    "bad_range": ("Zadatak {n} ({f}): {e}", "Job {n} ({f}): {e}"),
    "load_mode": ("Lista već ima {n} zadataka. Šta da uradim sa zadacima iz profila?",
                  "The list already has {n} jobs. What should be done with the jobs from the profile?"),
    "replace": ("Zamijeni listu", "Replace the list"),
    "append": ("Dodaj na kraj", "Add to the end"),
    "fp_changed": ("{f} nije isti kao fajl za koji je lista zapamćena:\n{d}\n\nIpak vratiti zapamćenu listu ({n} zad.)?",
                   "{f} is not the same as the file the jobs were remembered for:\n{d}\n\nRestore the remembered jobs ({n}) anyway?"),
    "fp_pages": ("broj strana: bilo {a}, sada {b}", "pages: was {a}, now {b}"),
    "fp_formats": ("formati strana su drugačiji", "page sizes are different"),
    "reload": ("Učitaj ponovo", "Reload"),
    "reload_tip": ("Učitaj novu verziju izabranog PDF-a s diska", "Load the new version of the selected PDF from disk"),
    "changed_disk": ("{f} je izmijenjen na disku.\nUčitati novu verziju?",
                     "{f} has changed on disk.\nLoad the new version?"),
    "reload_bad": ("Ovi zadaci ne odgovaraju novoj verziji (ima {n} strana) i uklonjeni su:\n{list}",
                   "These jobs do not fit the new version ({n} pages) and were removed:\n{list}"),
    "reload_formats": ("Formati strana u novoj verziji su drugačiji. Provjeri zadatke.",
                       "Page sizes in the new version are different. Check the jobs."),
    "reloaded": ("{f}: učitana nova verzija", "{f}: new version loaded"),
    "check_title": ("Prije štampe provjeri:", "Check before printing:"),
    "chk_paper": ("štampač ne nudi papir {p} (zadaci {list})", "the printer does not offer {p} paper (jobs {list})"),
    "chk_duplex": ("štampač ne prijavljuje obostranu štampu (zadaci {list})",
                   "the printer does not report two-sided printing (jobs {list})"),
    "chk_color": ("štampač ne prijavljuje štampu u boji (zadaci {list})",
                  "the printer does not report color printing (jobs {list})"),
    "chk_missing": ("strane bez zadatka — {list}", "pages not in any job — {list}"),
    "chk_dup": ("strane u više zadataka — {list}", "pages in several jobs — {list}"),
    "job_failed": ("Zadatak {n} ({r}) nije poslat:\n{e}\n\nPoslato je {done} od {total} zadataka.",
                   "Job {n} ({r}) was not sent:\n{e}\n\n{done} of {total} jobs were sent."),
    "retry": ("Pokušaj ponovo", "Try again"),
    "skip_job": ("Preskoči i nastavi", "Skip and continue"),
    "stop": ("Prekini štampu", "Stop printing"),
    "exporting": ("Pravim list {i} od {n}", "Building sheet {i} of {n}"),
    "keys_tip": ("Prečica: {k}", "Shortcut: {k}"),
}


def tr(key, **kw):
    text = S[key][LANG]
    return text.format(**kw) if kw else text


def set_language(code):
    global LANG
    LANG = next((i for i, (c, _) in enumerate(LANGS) if c == code), 1)


def system_language():
    return "bcs" if QLocale.system().name()[:2] in ("bs", "hr", "sr", "sh", "cn") else "en"


ORIENT = [("orient_auto", "auto"), ("orient_portrait", "portrait"), ("orient_landscape", "landscape")]
COLOR = [("gray", "gray"), ("colour", "color")]
NUP = [("1", 1), ("2", 2), ("4", 4), ("6", 6), ("9", 9)]
DUPLEX = [("dup_none", "none"), ("dup_long", "long"), ("dup_short", "short")]
PAPER = [("A4", "A4"), ("A3", "A3")]
SCALE = [("fit", "fit"), ("actual", "actual")]
QUALITY = [("q300", 300), ("q600", 600), ("q_vector", "vector")]

DEFAULT_JOB = dict(range="", orient="auto", color="gray", nup=1, paper="A4",
                   duplex="none", scale="fit", copies=1, quality=300)
JOB_COLORS = ["#2563eb", "#16a34a", "#d97706", "#9333ea", "#0891b2",
              "#db2777", "#65a30d", "#ea580c", "#4f46e5", "#0d9488"]
DUP_COLOR = "#dc2626"
ISO = [("A0", 841, 1189), ("A1", 594, 841), ("A2", 420, 594),
       ("A3", 297, 420), ("A4", 210, 297), ("A5", 148, 210)]


def job_color(job):
    """Each job keeps its color when the list is sorted or reordered."""
    return JOB_COLORS[job.get("cid", 0) % len(JOB_COLORS)]


def label(key):
    return tr(key) if key in S else key


# --------------------------------------------------------------------------
# Pages, ranges and sheet layout
# --------------------------------------------------------------------------
def parse_range(text, n):
    """'1-5,8,20-' -> list of page numbers. Raises ValueError on bad input."""
    pages = []
    for part in text.replace(" ", "").replace(";", ",").split(","):
        if not part:
            continue
        try:
            if "-" in part:
                a, b = part.split("-", 1)
                a = int(a) if a else 1
                b = int(b) if b else n
            else:
                a = b = int(part)
        except ValueError:
            raise ValueError(tr("err_range", part=part))
        if not (1 <= a <= n and 1 <= b <= n):
            raise ValueError(tr("err_outside", part=part, n=n))
        step = 1 if a <= b else -1
        pages += range(a, b + step, step)
    if not pages:
        raise ValueError(tr("err_empty"))
    return pages


def format_range(pages):
    """[1,2,3,7] -> '1-3,7'"""
    out, i = [], 0
    while i < len(pages):
        j = i
        while j + 1 < len(pages) and pages[j + 1] == pages[j] + 1:
            j += 1
        out.append(str(pages[i]) if i == j else f"{pages[i]}-{pages[j]}")
        i = j + 1
    return ",".join(out)


def page_format(page):
    """-> ('A3', 'landscape') or ('420×891 mm', 'portrait')"""
    w, h = page.rect.width * 25.4 / 72, page.rect.height * 25.4 / 72
    s, l = sorted((w, h))
    name = next((n for n, a, b in ISO if abs(s - a) <= 6 and abs(l - b) <= 6),
                f"{s:.0f}×{l:.0f} mm")
    return name, "landscape" if w > h else "portrait"


def sheet_landscape(doc, job, pages):
    if job["orient"] != "auto":
        return job["orient"] == "landscape"
    r = doc[pages[0] - 1].rect
    wide = r.width > r.height
    # with 2 or 6 pages per sheet the sheet is turned against the pages
    return not wide if job["nup"] in (2, 6) else wide


def grid(nup, landscape):
    cols, rows = {1: (1, 1), 2: (1, 2), 4: (2, 2), 6: (2, 3), 9: (3, 3)}[nup]
    return (rows, cols) if landscape else (cols, rows)


def paint_sheet(painter, area, doc, pages, job, dpi):
    """Draws one sheet. Used for both the screen preview and the printer.
    area = printable area in device pixels, dpi = device resolution."""
    nup = job["nup"]
    cols, rows = grid(nup, area.width() > area.height())
    gap = 0 if nup == 1 else dpi * 3 / 25.4
    cw = (area.width() - gap * (cols - 1)) / cols
    ch = (area.height() - gap * (rows - 1)) / rows
    gray = job["color"] == "gray"
    painter.save()
    painter.setClipRect(area)
    for k, p in enumerate(pages):
        page = doc[p - 1]
        r = page.rect
        s = dpi / 72 if nup == 1 and job["scale"] == "actual" else min(cw / r.width, ch / r.height)
        w, h = r.width * s, r.height * s
        x = area.x() + (k % cols) * (cw + gap) + (cw - w) / 2
        y = area.y() + (k // cols) * (ch + gap) + (ch - h) / 2
        z = min(s, math.sqrt(40e6 / (r.width * r.height)))  # cap raster size
        pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False, annots=True,
                              colorspace=pymupdf.csGRAY if gray else pymupdf.csRGB)
        fmt = QImage.Format_Grayscale8 if gray else QImage.Format_RGB888
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, fmt)
        painter.drawImage(QRectF(x, y, w, h), img)
    painter.restore()


def job_sheets(doc, job):
    pages = parse_range(job["range"], len(doc))
    return math.ceil(len(pages) / job["nup"])


PAPER_PT = {"A4": (595.276, 841.89), "A3": (841.89, 1190.551)}
MARGIN_PT = 5 * 72 / 25.4
def open_pdf(path):
    """Opens a PDF from memory, so the file on disk stays free (a new revision can be
    saved over it while the program is open). Raises ValueError for unusable files."""
    with open(path, "rb") as f:
        data = f.read()
    doc = pymupdf.open(stream=data, filetype="pdf")
    if doc.needs_pass:
        raise ValueError(tr("err_pass"))
    if not len(doc):
        raise ValueError(tr("err_nopages"))
    doc.prp_bytes, doc.prp_mtime = data, os.path.getmtime(path)
    return doc


def close_pdf_doc(doc):
    copy = getattr(doc, "prp_baked", None)
    if copy is not None:
        copy.close()
    doc.close()


def baked(doc):
    """Copy of the document with annotations turned into page content (they are printed).
    Made only when a job is printed as vector or exported, then kept with the document."""
    copy = getattr(doc, "prp_baked", None)
    if copy is None:
        data = getattr(doc, "prp_bytes", None)
        copy = pymupdf.open(stream=data, filetype="pdf") if data else pymupdf.open(doc.name)
        copy.bake()
        for page in copy:  # show_pdf_page ignores /Rotate: turn the content itself
            if page.rotation:
                page.remove_rotation()
        doc.prp_baked = copy
    return copy


def make_sheets(doc, job, pages=None, progress=None):
    """Vector sheets of one job: a new PDF with one page per sheet of paper,
    the source pages placed on it as on the printout (same layout as paint_sheet).
    progress() is called before each sheet; if it returns False, None is returned."""
    pages = pages or parse_range(job["range"], len(doc))
    src = baked(doc)
    w, h = PAPER_PT[job["paper"]]
    if sheet_landscape(doc, job, pages):
        w, h = h, w
    nup, m = job["nup"], MARGIN_PT
    cols, rows = grid(nup, w > h)
    gap = 0 if nup == 1 else 3 * 72 / 25.4
    cw = (w - 2 * m - gap * (cols - 1)) / cols
    ch = (h - 2 * m - gap * (rows - 1)) / rows
    out = pymupdf.open()
    for i in range(0, len(pages), nup):
        if progress is not None and not progress():
            out.close()
            return None
        sheet = out.new_page(width=w, height=h)
        for k, p in enumerate(pages[i:i + nup]):
            r = src[p - 1].rect
            s = 1 if nup == 1 and job["scale"] == "actual" else min(cw / r.width, ch / r.height)
            pw, ph = r.width * s, r.height * s
            x = m + (k % cols) * (cw + gap) + (cw - pw) / 2
            y = m + (k // cols) * (ch + gap) + (ch - ph) / 2
            sheet.show_pdf_page(pymupdf.Rect(x, y, x + pw, y + ph), src, p - 1)
    return out


def paper_sheets(doc, job):
    """Sheets of paper for one copy of a job (two-sided: two sides per sheet)."""
    sides = job_sheets(doc, job)
    return sides if job["duplex"] == "none" else math.ceil(sides / 2)


def unordered(firsts):
    """firsts = [(file, first page)] in list order -> indexes that break page order."""
    bad, top = set(), {}
    for i, (f, p) in enumerate(firsts):
        if p < top.get(f, 0):
            bad.add(i)
        top[f] = max(top.get(f, 0), p)
    return bad


ALLOWED = {"orient": [d for _, d in ORIENT], "color": [d for _, d in COLOR],
           "nup": [d for _, d in NUP], "paper": [d for _, d in PAPER],
           "duplex": [d for _, d in DUPLEX], "scale": [d for _, d in SCALE],
           "quality": [d for _, d in QUALITY]}


def _int(v, lo, hi):
    """Whole number in [lo, hi] (also from a string such as "2"), else None."""
    if isinstance(v, bool):
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return int(f) if f == int(f) and lo <= f <= hi else None


def clean_job(j, n=None, pages=None):
    """Checks one job from a profile or memory. Returns a clean copy with only the
    known fields; raises ValueError with a readable message. n = job number for messages,
    pages = page count of its PDF (to check the range)."""
    if not isinstance(j, dict):
        raise ValueError(tr("bad_field", n=n, k="job"))
    out = dict(DEFAULT_JOB)
    for k in ("range", "file"):
        if k in j and not isinstance(j[k], str):
            raise ValueError(tr("bad_field", n=n, k=k))
    out["range"] = j.get("range", "")
    if "file" in j:
        out["file"] = j["file"]
    for k, allowed in ALLOWED.items():
        if k not in j:
            continue
        v = j[k]
        if k in ("nup", "quality") and v != "vector":
            v = _int(v, 1, 600)
        if v not in allowed:
            raise ValueError(tr("bad_value", n=n, k=k, v=json.dumps(j[k], ensure_ascii=False),
                                ok=", ".join(map(str, allowed))))
        out[k] = v
    if "copies" in j:
        out["copies"] = _int(j["copies"], 1, 99)
        if out["copies"] is None:
            raise ValueError(tr("bad_value", n=n, k="copies", v=json.dumps(j["copies"]), ok="1-99"))
    if "cid" in j and _int(j["cid"], 0, 10 ** 6) is not None:
        out["cid"] = _int(j["cid"], 0, 10 ** 6)
    if out["scale"] == "actual" and out["nup"] != 1:
        out["scale"] = "fit"
    if pages is not None:
        try:
            parse_range(out["range"], pages)
        except ValueError as e:
            raise ValueError(tr("bad_range", n=n, f=os.path.basename(out.get("file", "")), e=e))
    return out


def clean_sets(v):
    sets = _int(v, 1, 99)
    if sets is None:
        raise ValueError(tr("bad_sets", v=json.dumps(v, ensure_ascii=False)))
    return sets


def fingerprint(doc):
    """Page count and page sizes in short form, e.g. {'pages': 13, 'formats': 'A4P*8,A3L*3,A1L'}."""
    runs = []
    for page in doc:
        name, orient = page_format(page)
        key = name + ("L" if orient == "landscape" else "P")
        if runs and runs[-1][0] == key:
            runs[-1][1] += 1
        else:
            runs.append([key, 1])
    return dict(pages=len(doc), formats=",".join(k if c == 1 else f"{k}*{c}" for k, c in runs))


def coverage_map(jobs, n):
    """jobs = [(index, range)] of one file -> {page: [job indexes]}"""
    cov = {}
    for idx, rng in jobs:
        try:
            pages = parse_range(rng, n)
        except ValueError:
            continue
        for p in dict.fromkeys(pages):
            cov.setdefault(p, []).append(idx)
    return cov


def _devmode(printer_name, job, landscape):
    """Printer settings for one job: paper, orientation, color, duplex."""
    handle = win32print.OpenPrinter(printer_name)
    try:
        dm = win32print.GetPrinter(handle, 2)["pDevMode"] or win32print.GetPrinter(handle, 8)["pDevMode"]
        dm.PaperSize = win32con.DMPAPER_A3 if job["paper"] == "A3" else win32con.DMPAPER_A4
        dm.Orientation = win32con.DMORIENT_LANDSCAPE if landscape else win32con.DMORIENT_PORTRAIT
        dm.Color = win32con.DMCOLOR_MONOCHROME if job["color"] == "gray" else win32con.DMCOLOR_COLOR
        dm.Duplex = {"none": win32con.DMDUP_SIMPLEX, "long": win32con.DMDUP_VERTICAL,
                     "short": win32con.DMDUP_HORIZONTAL}[job["duplex"]]
        dm.Copies = 1
        dm.Fields |= (win32con.DM_PAPERSIZE | win32con.DM_ORIENTATION | win32con.DM_COLOR
                      | win32con.DM_DUPLEX | win32con.DM_COPIES)
        win32print.DocumentProperties(0, handle, printer_name, dm, dm,
                                      win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER)
        return dm
    finally:
        win32print.ClosePrinter(handle)


def print_job_vector(printer_name, doc, job, docname, progress=lambda: True, output=None):
    """Windows only: the job's vector sheets are drawn by PDFium into the printer DC.
    The sheets go through a temporary file, so they are not kept twice in memory."""
    sheets_pdf = make_sheets(doc, job)
    landscape = sheets_pdf[0].rect.width > sheets_pdf[0].rect.height
    fd, tmp = tempfile.mkstemp(suffix=".pdf")
    os.close(fd)
    pdf = hdc = None
    try:
        sheets_pdf.save(tmp)
        sheets_pdf.close()
        pdf = pdfium.PdfDocument(tmp)
        hdc = win32gui.CreateDC("WINSPOOL", printer_name, _devmode(printer_name, job, landscape))
        if not hdc:
            raise RuntimeError(tr("err_rejected"))
        flags = pdfium_c.FPDF_PRINTING | pdfium_c.FPDF_ANNOT
        if job["color"] == "gray":
            flags |= pdfium_c.FPDF_GRAYSCALE
        win32print.StartDoc(hdc, (docname, output, None, 0))
        n = len(pdf)
        try:
            for copy in range(job["copies"]):
                if copy and job["duplex"] != "none" and n % 2:
                    win32print.StartPage(hdc)  # each two-sided copy starts on a new sheet
                    win32print.EndPage(hdc)
                for i in range(n):
                    if not progress():
                        win32print.AbortDoc(hdc)
                        return False
                    win32print.StartPage(hdc)
                    # draw the whole sheet onto the physical paper; the printable area starts at the offset
                    w = win32print.GetDeviceCaps(hdc, win32con.PHYSICALWIDTH)
                    h = win32print.GetDeviceCaps(hdc, win32con.PHYSICALHEIGHT)
                    x = win32print.GetDeviceCaps(hdc, win32con.PHYSICALOFFSETX)
                    y = win32print.GetDeviceCaps(hdc, win32con.PHYSICALOFFSETY)
                    page = pdf[i]
                    pdfium_c.FPDF_RenderPage(hdc, page.raw, -x, -y, w, h, 0, flags)
                    page.close()
                    win32print.EndPage(hdc)
        except Exception:
            win32print.AbortDoc(hdc)
            raise
        win32print.EndDoc(hdc)
    finally:
        if not sheets_pdf.is_closed:
            sheets_pdf.close()
        if hdc:
            win32gui.DeleteDC(hdc)
        if pdf is not None:
            pdf.close()
        try:
            os.remove(tmp)
        except OSError:
            pass
    return True


def print_job(printer, doc, job, progress=lambda: True):
    """Prints one job. Returns False if cancelled."""
    pages = parse_range(job["range"], len(doc))
    printer.setPageSize(QPageSize(QPageSize.A3 if job["paper"] == "A3" else QPageSize.A4))
    printer.setPageOrientation(QPageLayout.Landscape if sheet_landscape(doc, job, pages)
                               else QPageLayout.Portrait)
    printer.setPageMargins(QMarginsF(5, 5, 5, 5), QPageLayout.Millimeter)
    printer.setColorMode(QPrinter.GrayScale if job["color"] == "gray" else QPrinter.Color)
    printer.setDuplex({"none": QPrinter.DuplexNone, "long": QPrinter.DuplexLongSide,
                       "short": QPrinter.DuplexShortSide}[job["duplex"]])
    nup = job["nup"]
    sheets = [pages[i:i + nup] for i in range(0, len(pages), nup)]
    printer.setCopyCount(1)  # copies are sent collated, some drivers ignore copy count
    painter = QPainter()
    if not painter.begin(printer):
        raise RuntimeError(tr("err_rejected"))
    try:
        first = True
        for copy in range(job["copies"]):
            if copy and job["duplex"] != "none" and len(sheets) % 2:
                printer.newPage()  # each two-sided copy starts on a new sheet
            for sheet in sheets:
                if not progress():
                    printer.abort()
                    return False
                if not first and not printer.newPage():
                    raise RuntimeError(tr("err_aborted"))
                first = False
                area = QRectF(printer.pageLayout().paintRectPixels(printer.resolution()))
                area.moveTo(0, 0)
                paint_sheet(painter, area, doc, sheet, job, printer.resolution())
    finally:
        painter.end()
    if printer.printerState() == QPrinter.Error:
        raise RuntimeError(tr("err_state"))
    return True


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
        self.lang.setCurrentIndex(LANG)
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
        """Reads and checks a whole profile before anything is changed.
        Returns (jobs, excluded, sets, missing files)."""
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):  # version 1: jobs for the current PDF
            if not self.path:
                raise ValueError(tr("open_first"))
            data = dict(sets=1, jobs=[dict(j, file=self.path) if isinstance(j, dict) else j for j in data])
        if not isinstance(data, dict) or not isinstance(data.get("jobs"), list):
            raise ValueError(tr("profile_bad"))
        sets = clean_sets(data.get("sets", 1))
        jobs = [clean_job(j, k) for k, j in enumerate(data["jobs"], 1)]
        for k, j in enumerate(jobs, 1):
            if not j.get("file"):
                raise ValueError(tr("bad_field", n=k, k="file"))
        excluded = data.get("excluded") or {}
        if not isinstance(excluded, dict) or not all(isinstance(v, str) for v in excluded.values()):
            raise ValueError(tr("bad_field", n="-", k="excluded"))
        here = os.path.dirname(path)

        def locate(f):
            if os.path.exists(f):
                return os.path.abspath(f)
            alt = os.path.join(here, os.path.basename(f))  # project moved: look next to the profile
            return os.path.abspath(alt) if os.path.exists(alt) else None

        missing = sorted({j["file"] for j in jobs if locate(j["file"]) is None})
        jobs = [dict(j, file=locate(j["file"])) for j in jobs if locate(j["file"])]
        excluded = {locate(f): rng for f, rng in excluded.items() if locate(f)}
        return jobs, excluded, sets, missing

    def load_profile(self):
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
        errors = []
        for k, j in enumerate(jobs, 1):  # ranges can be checked only with the PDFs open
            if j["file"] not in self.docs:
                missing.append(j["file"])
                continue
            try:
                clean_job(j, k, len(self.docs[j["file"]]))
            except ValueError as e:
                errors.append(str(e))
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
        out = []
        info = QPrinterInfo.printerInfo(name)
        sizes = {ps.id() for ps in info.supportedPageSizes()}
        for paper, sid in (("A4", QPageSize.A4), ("A3", QPageSize.A3)):
            idx = [str(i + 1) for i, j in enumerate(self.jobs) if j["paper"] == paper]
            if idx and sizes and sid not in sizes:
                out.append(tr("chk_paper", p=paper, list=", ".join(idx)))
        modes = info.supportedDuplexModes()
        idx = [str(i + 1) for i, j in enumerate(self.jobs) if j["duplex"] != "none"]
        if idx and modes and not any(m in (QPrinter.DuplexLongSide, QPrinter.DuplexShortSide,
                                          QPrinter.DuplexAuto) for m in modes):
            out.append(tr("chk_duplex", list=", ".join(idx)))
        colors = info.supportedColorModes()
        idx = [str(i + 1) for i, j in enumerate(self.jobs) if j["color"] == "color"]
        if idx and colors and QPrinter.Color not in colors:
            out.append(tr("chk_color", list=", ".join(idx)))
        for path in self.files:
            if not any(j["file"] == path for j in self.jobs):
                continue
            name_ = os.path.basename(path)
            m = self.missing_pages(path)
            if m:
                out.append(tr("chk_missing", list=f"{name_}: {format_range(m)}"))
            dup = sorted(p for p, js in self.coverage(path).items() if len(js) > 1)
            if dup:
                out.append(tr("chk_dup", list=f"{name_}: {format_range(dup)}"))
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
    if pdfs:
        app.win.open_pdfs(pdfs)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
