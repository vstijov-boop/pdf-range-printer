"""Tests for the command line (prp_cli.run)."""
import io
import json
import os
import sys

import pymupdf
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import prp_cli  # noqa: E402


@pytest.fixture()
def pdf(tmp_path):
    d = pymupdf.open()
    for w, h, n in ((595, 842, 8), (1191, 842, 4), (595, 842, 4)):
        for _ in range(n):
            d.new_page(width=w, height=h).insert_text((40, 60), f"Page {len(d)}")
    path = tmp_path / "Project.pdf"
    d.save(path)
    return str(path)


def cli(*args):
    out = io.StringIO()
    code = prp_cli.run(list(args) + ["--json", "--lang", "en"], stdout=out)
    return code, json.loads(out.getvalue())


def test_info(pdf):
    code, r = cli(pdf, "--info")
    assert code == 0
    assert r["files"][0]["pages"] == 16
    assert [(s["pages"], s["size"], s["orientation"]) for s in r["files"][0]["sizes"]] == [
        ("1-8", "A4", "portrait"), ("9-12", "A3", "landscape"), ("13-16", "A4", "portrait")]


def test_check_jobs_and_warnings(pdf):
    code, r = cli(pdf, "--job", "1-8:2up,gray", "--job", "9-12:a3,color,x2", "--skip", "13-14",
                  "--sets", "2", "--check")
    assert code == 0
    assert [(j["range"], j["nup"], j["copies"], j["paper_sheets"]) for j in r["jobs"]] == [
        ("1-8", 2, 1, 8), ("9-12", 1, 2, 16)]
    assert r["paper"] == {"A4 gray": 8, "A3 color": 16}
    assert [(w["kind"], w.get("pages")) for w in r["warnings"]] == [("missing", "15-16")]


def test_order_and_doubled_warnings(pdf):
    code, r = cli(pdf, "--job", "5-10", "--job", "1-6", "--job", "11-16", "--check")
    kinds = {w["kind"]: w for w in r["warnings"]}
    assert code == 0 and kinds["order"]["jobs"] == [2] and kinds["doubled"]["pages"] == "5-6"


@pytest.mark.parametrize("spec", ["1-8:blue", "1-8:nup=3", "1-99", "1-8:copies=0", "1-8:foo=1", "x"])
def test_bad_job(pdf, spec):
    code, r = cli(pdf, "--job", spec, "--check")
    assert code == 1 and r["error"]


def test_save_pdf_and_profile_roundtrip(pdf, tmp_path):
    out, prof = str(tmp_path / "out.pdf"), str(tmp_path / "jobs.json")
    code, r = cli(pdf, "--job", "1-8:2up", "--job", "9-12", "--save", out, "--save-profile", prof)
    assert code == 0 and r["saved"]["sheets"] == 8 and len(pymupdf.open(out)) == 8
    data = json.load(open(prof, encoding="utf-8"))
    for j in data["jobs"]:
        j["file"] = "Project.pdf"            # relative to the profile, as an AI would write it
    json.dump(data, open(prof, "w", encoding="utf-8"))
    code, r = cli("--profile", prof, "--check")
    assert code == 0 and [j["range"] for j in r["jobs"]] == ["1-8", "9-12"]


def test_save_refuses_input_file(pdf):
    code, r = cli(pdf, "--job", "1-2", "--save", pdf)
    assert code == 1


def test_bad_profile(tmp_path, pdf):
    prof = tmp_path / "bad.json"
    prof.write_text(json.dumps({"jobs": [{"file": pdf, "range": "1-2", "nup": 0}]}), encoding="utf-8")
    code, r = cli("--profile", str(prof), "--check")
    assert code == 1 and "nup" in r["error"]


def test_print_needs_existing_printer_and_yes(pdf):
    code, r = cli(pdf, "--job", "1-2", "--print", "No Such Printer")
    assert code == 1 and "No Such Printer" in r["error"]


def test_no_jobs(pdf):
    code, r = cli(pdf, "--check")
    assert code == 1
