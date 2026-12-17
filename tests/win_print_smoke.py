"""Windows only: prints test jobs to "Microsoft Print to PDF" with the vector path and
with the 300 dpi path, and checks the results. Used by the GitHub build:
python tests/win_print_smoke.py"""
import importlib.machinery
import importlib.util
import os
import sys
import tempfile

import pymupdf
from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
from PySide6.QtWidgets import QApplication

HERE = os.path.dirname(os.path.abspath(__file__))
loader = importlib.machinery.SourceFileLoader("prp", os.path.join(HERE, "..", "pdf_range_printer.pyw"))
prp = importlib.util.module_from_spec(importlib.util.spec_from_loader("prp", loader))
loader.exec_module(prp)
assert prp.VECTOR_OK, "vector printing is not available"
PRINTER = "Microsoft Print to PDF"

tmp = tempfile.mkdtemp()
src = os.path.join(tmp, "src.pdf")
d = pymupdf.open()
for i in range(6):
    page = d.new_page()
    page.insert_text((72, 100), f"Smoke page {i + 1}", fontsize=24)
    page.draw_rect(pymupdf.Rect(50, 150, 545, 790), color=(1, 0, 0), width=0.3)
d.save(src)
doc = prp.open_pdf(src)


def check(name, out, pages, landscape):
    result = pymupdf.open(out)
    sizes = [tuple(round(v) for v in p.rect[2:]) for p in result]
    print(f"{name}: pages {len(result)}, sizes {sizes[:3]}")
    assert len(result) == pages, (name, len(result), pages)
    assert (result[0].rect.width > result[0].rect.height) == landscape, name


# vector: 6 pages 2-up = 3 sheets; 2 copies two-sided -> blank sheet between copies = 7
out = os.path.join(tmp, "vector.pdf")
job = dict(prp.DEFAULT_JOB, range="1-6", nup=2, quality="vector", copies=2, duplex="long")
assert prp.print_job_vector(PRINTER, doc, job, "smoke vector", output=out)
check("vector", out, 7, True)

# raster 300 dpi through Qt: 4 pages 4-up = 1 sheet, portrait
app = QApplication.instance() or QApplication(sys.argv)
info = QPrinterInfo.printerInfo(PRINTER)
assert not info.isNull(), "Qt does not see the printer"
printer = QPrinter(info, QPrinter.HighResolution)
out = os.path.join(tmp, "raster.pdf")
printer.setOutputFileName(out)
printer.setResolution(300)
assert prp.print_job(printer, doc, dict(prp.DEFAULT_JOB, range="1-4", nup=4))
check("raster", out, 1, False)
print("OK")
