"""Windows only: prints a test PDF with the vector path to "Microsoft Print to PDF"
and checks the result. Used by the GitHub build; run: python tests/win_print_smoke.py"""
import importlib.machinery
import importlib.util
import os
import sys
import tempfile

import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
loader = importlib.machinery.SourceFileLoader("prp", os.path.join(HERE, "..", "pdf_range_printer.pyw"))
prp = importlib.util.module_from_spec(importlib.util.spec_from_loader("prp", loader))
loader.exec_module(prp)
assert prp.VECTOR_OK, "vector printing is not available"

tmp = tempfile.mkdtemp()
src = os.path.join(tmp, "src.pdf")
d = pymupdf.open()
for i in range(4):
    page = d.new_page()
    page.insert_text((72, 100), f"Smoke page {i + 1}", fontsize=24)
    page.draw_rect(pymupdf.Rect(50, 150, 545, 790), color=(1, 0, 0), width=0.3)
d.save(src)
doc = pymupdf.open(src)
out = os.path.join(tmp, "out.pdf")
job = dict(prp.DEFAULT_JOB, range="1-4", nup=2, quality="vector")
ok = prp.print_job_vector("Microsoft Print to PDF", doc, job, "smoke", output=out)
assert ok
result = pymupdf.open(out)
print("pages:", len(result), "size:", [tuple(round(v) for v in p.rect[2:]) for p in result])
print("text:", result[0].get_text()[:80].replace("\n", " | "))
assert len(result) == 2, len(result)
assert result[0].rect.width > result[0].rect.height  # 2-up -> landscape sheet
sys.exit(0)
