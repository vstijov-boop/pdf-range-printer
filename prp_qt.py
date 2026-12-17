# -*- coding: utf-8 -*-
"""PDF Range Printer - printing through Qt as images (300/600 dpi) and the sheet
drawing used by the preview.

Copyright (C) 2026 Artermo
Licensed under the GNU Affero General Public License v3.0 (see LICENSE).
"""
import math

import pymupdf
from PySide6.QtCore import QMarginsF, QRectF
from PySide6.QtGui import QImage, QPageLayout, QPageSize, QPainter
from PySide6.QtPrintSupport import QPrinter, QPrinterInfo

from prp_core import grid, parse_range, sheet_landscape, tr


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


def printer_limits(name, jobs):
    """Paper sizes, two-sided and color printing that the printer does not report,
    as messages naming the jobs (1-based). Unknown abilities are not reported."""
    out = []
    info = QPrinterInfo.printerInfo(name)
    sizes = {ps.id() for ps in info.supportedPageSizes()}
    for paper, sid in (("A4", QPageSize.A4), ("A3", QPageSize.A3)):
        idx = [str(i + 1) for i, j in enumerate(jobs) if j["paper"] == paper]
        if idx and sizes and sid not in sizes:
            out.append(tr("chk_paper", p=paper, list=", ".join(idx)))
    modes = info.supportedDuplexModes()
    idx = [str(i + 1) for i, j in enumerate(jobs) if j["duplex"] != "none"]
    if idx and modes and not any(m in (QPrinter.DuplexLongSide, QPrinter.DuplexShortSide,
                                      QPrinter.DuplexAuto) for m in modes):
        out.append(tr("chk_duplex", list=", ".join(idx)))
    colors = info.supportedColorModes()
    idx = [str(i + 1) for i, j in enumerate(jobs) if j["color"] == "color"]
    if idx and colors and QPrinter.Color not in colors:
        out.append(tr("chk_color", list=", ".join(idx)))
    return out
