"""Tests for page ranges, layout and vector sheets. Run: python -m pytest"""
import importlib.machinery
import importlib.util
import os

import pymupdf
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
_loader = importlib.machinery.SourceFileLoader(
    "prp", os.path.join(HERE, "..", "pdf_range_printer.pyw"))
prp = importlib.util.module_from_spec(importlib.util.spec_from_loader("prp", _loader))
_loader.exec_module(prp)
prp.set_language("en")


@pytest.fixture(scope="module")
def doc(tmp_path_factory):
    """8 x A4 portrait, 3 x A3 landscape, 1 x A1 landscape, 1 x A4 with /Rotate 90."""
    d = pymupdf.open()
    for w, h, n in ((595, 842, 8), (1191, 842, 3), (2384, 1684, 1), (595, 842, 1)):
        for _ in range(n):
            page = d.new_page(width=w, height=h)
            page.draw_rect(pymupdf.Rect(20, 20, w - 20, h - 20), color=(0, 0, 1), width=0.2)
            page.insert_text((40, 60), f"Page {len(d)}", fontsize=20)
    d[-1].set_rotation(90)
    d[0].add_text_annot((100, 100), "note")
    path = tmp_path_factory.mktemp("pdf") / "project.pdf"
    d.save(path)
    return pymupdf.open(path)


@pytest.mark.parametrize("text,expected", [
    ("1-3", [1, 2, 3]),
    ("1-3, 8,11-", [1, 2, 3, 8, 11, 12, 13]),
    ("-2", [1, 2]),
    ("5-3", [5, 4, 3]),
    ("2;4", [2, 4]),
])
def test_parse_range(text, expected):
    assert prp.parse_range(text, 13) == expected


@pytest.mark.parametrize("text", ["", "0", "14", "a-3", "1-20", ","])
def test_parse_range_errors(text):
    with pytest.raises(ValueError):
        prp.parse_range(text, 13)


def test_format_range_roundtrip():
    pages = [1, 2, 3, 7, 9, 10]
    assert prp.format_range(pages) == "1-3,7,9-10"
    assert prp.parse_range(prp.format_range(pages), 13) == pages


def test_page_format(doc):
    assert prp.page_format(doc[0]) == ("A4", "portrait")
    assert prp.page_format(doc[8]) == ("A3", "landscape")
    assert prp.page_format(doc[11]) == ("A1", "landscape")
    assert prp.page_format(doc[12]) == ("A4", "landscape")  # rotated page


def test_sheet_orientation(doc):
    job = dict(prp.DEFAULT_JOB, range="1-4")
    assert not prp.sheet_landscape(doc, job, [1])
    assert prp.sheet_landscape(doc, dict(job, nup=2), [1])        # 2-up turns the sheet
    assert not prp.sheet_landscape(doc, dict(job, nup=4), [1])
    assert prp.sheet_landscape(doc, dict(job, orient="landscape"), [1])


def test_unordered():
    firsts = [("a", 1), ("a", 50), ("a", 20), ("b", 1), ("a", 60), ("b", 0)]
    assert prp.unordered(firsts) == {2, 5}


@pytest.mark.parametrize("nup,count", [(1, 8), (2, 4), (4, 2), (6, 2), (9, 1)])
def test_make_sheets_count(doc, nup, count):
    job = dict(prp.DEFAULT_JOB, range="1-8", nup=nup)
    sheets = prp.make_sheets(doc, job)
    assert len(sheets) == count
    assert prp.job_sheets(doc, job) == count


def test_make_sheets_vector_and_paper(doc):
    job = dict(prp.DEFAULT_JOB, range="9-11", paper="A3")
    sheets = prp.make_sheets(doc, job)
    w, h = sheets[0].rect.width, sheets[0].rect.height
    assert (round(w), round(h)) == (1191, 842)           # A3 landscape
    assert sheets[0].get_drawings()                       # vector content kept
    assert not sheets[0].get_images()                     # nothing rasterized
    assert "Page 9" in sheets[0].get_text()


def test_make_sheets_annotations_and_rotation(doc):
    sheets = prp.make_sheets(doc, dict(prp.DEFAULT_JOB, range="1"))
    assert len(sheets[0].get_drawings()) > 1              # baked note icon is drawn
    rotated = prp.make_sheets(doc, dict(prp.DEFAULT_JOB, range="13"))
    assert rotated[0].rect.width > rotated[0].rect.height  # follows the displayed orientation


def test_paper_sheets_duplex(doc):
    job = dict(prp.DEFAULT_JOB, range="1-5")
    assert prp.paper_sheets(doc, job) == 5
    assert prp.paper_sheets(doc, dict(job, duplex="long")) == 3


def test_every_string_translated():
    for key, values in prp.S.items():
        assert len(values) == len(prp.LANGS), key
        assert all(values), key


# ---------- profiles and job checks ----------
@pytest.mark.parametrize("bad", [
    dict(nup=0), dict(nup=3), dict(copies="x"), dict(copies=0), dict(copies=100),
    dict(paper="A0"), dict(color="red"), dict(duplex="yes"), dict(quality=150),
    dict(orient=1), dict(range=5), dict(file=None), dict(copies=True),
])
def test_clean_job_rejects(bad):
    with pytest.raises(ValueError):
        prp.clean_job(dict(dict(range="1-2", file="a.pdf"), **bad), 1)


def test_clean_job_accepts_and_cleans():
    j = prp.clean_job(dict(range="1-4", file="a.pdf", nup="2", copies="3", quality="vector",
                           unknown="x", cid=7), 1, pages=10)
    assert j["nup"] == 2 and j["copies"] == 3 and j["quality"] == "vector" and j["cid"] == 7
    assert "unknown" not in j
    assert prp.clean_job(dict(range="1"), 1)["paper"] == "A4"            # defaults filled in
    assert prp.clean_job(dict(range="1", nup=2, scale="actual"), 1)["scale"] == "fit"
    with pytest.raises(ValueError):
        prp.clean_job(dict(range="1-20"), 1, pages=10)                    # range checked


@pytest.mark.parametrize("v,ok", [(1, 1), ("3", 3), (99, 99), (0, None), ("x", None), (2.5, None), (None, None)])
def test_clean_sets(v, ok):
    if ok is None:
        with pytest.raises(ValueError):
            prp.clean_sets(v)
    else:
        assert prp.clean_sets(v) == ok


def test_fingerprint(doc):
    fp = prp.fingerprint(doc)
    assert fp == {"pages": 13, "formats": "A4P*8,A3L*3,A1L,A4L"}


def test_coverage_map():
    cov = prp.coverage_map([(0, "1-3"), (1, "3-4"), (2, "bad"), (3, "2,2")], 5)
    assert cov == {1: [0], 2: [0, 3], 3: [0, 1], 4: [1]}


def test_unordered_edges():
    assert prp.unordered([]) == set()
    assert prp.unordered([("a", 5), ("a", 5)]) == set()       # same start is not out of order
    assert prp.unordered([("a", 20), ("a", 21)]) == set()     # "20-1" (reverse) then "21-30"


# ---------- documents ----------
def test_open_pdf_keeps_file_free(doc, tmp_path):
    path = tmp_path / "rev.pdf"
    pymupdf.open(doc.name).save(path)
    d = prp.open_pdf(str(path))
    assert len(d) == 13 and d.prp_bytes and d.prp_mtime
    d2 = pymupdf.open()
    d2.new_page()
    d2.save(tmp_path / "new.pdf")
    os.replace(tmp_path / "new.pdf", path)                    # a new revision saved over it
    assert len(d) == 13                                        # the open copy is unchanged
    assert prp.make_sheets(d, dict(prp.DEFAULT_JOB, range="1-2"))  # baked copy from memory
    prp.close_pdf_doc(d)


def test_make_sheets_cancel(doc):
    calls = []
    out = prp.make_sheets(doc, dict(prp.DEFAULT_JOB, range="1-8"), progress=lambda: calls.append(1) or len(calls) < 3)
    assert out is None and len(calls) == 3


# ---------- raster printing to PDF: copies and two-sided ----------
@pytest.fixture(scope="module")
def qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication([])


@pytest.mark.parametrize("copies,duplex,nup,expected", [
    (1, "none", 1, 3), (2, "none", 1, 6), (2, "long", 1, 7), (2, "long", 2, 4), (3, "short", 4, 5),
])
def test_raster_print_pages(qapp, doc, tmp_path, copies, duplex, nup, expected):
    from PySide6.QtPrintSupport import QPrinter
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    out = str(tmp_path / "out.pdf")
    printer.setOutputFileName(out)
    printer.setResolution(72)
    job = dict(prp.DEFAULT_JOB, range="1-3", copies=copies, duplex=duplex, nup=nup)
    assert prp.print_job(printer, doc, job)
    assert len(pymupdf.open(out)) == expected
