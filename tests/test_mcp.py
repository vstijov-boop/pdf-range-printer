"""Tests for the MCP server: protocol, tools, and the confirmation before printing."""
import io
import json
import os
import sys

import pymupdf
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))
import prp_mcp  # noqa: E402


@pytest.fixture()
def pdf(tmp_path):
    d = pymupdf.open()
    for w, h, n in ((595, 842, 8), (1191, 842, 4)):
        for _ in range(n):
            d.new_page(width=w, height=h).insert_text((40, 60), f"Page {len(d)}")
    path = tmp_path / "Project.pdf"
    d.save(path)
    return str(path)


def rpc(method, params=None, mid=1):
    return prp_mcp.handle(dict(jsonrpc="2.0", id=mid, method=method, params=params or {}))


def tool(name, **args):
    r = rpc("tools/call", dict(name=name, arguments=args))["result"]
    return r["isError"], r.get("structuredContent"), r["content"][0]["text"]


def test_protocol_basics():
    init = rpc("initialize", dict(protocolVersion="2025-06-18", capabilities={},
                                  clientInfo=dict(name="t", version="1")))["result"]
    assert init["serverInfo"]["name"] == "pdf-range-printer" and "tools" in init["capabilities"]
    assert prp_mcp.handle(dict(jsonrpc="2.0", method="notifications/initialized")) is None
    assert rpc("ping")["result"] == {}
    assert {t["name"] for t in rpc("tools/list")["result"]["tools"]} >= {
        "pdf_info", "check_jobs", "save_pdf", "print_jobs", "list_printers", "save_profile", "open_in_app"}
    assert rpc("nope")["error"]["code"] == -32601


def test_serve_lines():
    inp = io.StringIO('{"jsonrpc":"2.0","id":7,"method":"ping"}\nnot json\n'
                      '{"jsonrpc":"2.0","method":"notifications/initialized"}\n')
    out = io.StringIO()
    prp_mcp.serve(inp, out)
    lines = [json.loads(x) for x in out.getvalue().splitlines()]
    assert lines[0] == {"jsonrpc": "2.0", "id": 7, "result": {}}
    assert lines[1]["error"]["code"] == -32700 and len(lines) == 2


def test_info_check_save(pdf, tmp_path):
    err, r, _ = tool("pdf_info", files=[pdf])
    assert not err and r["files"][0]["pages"] == 12
    jobs = [dict(file=pdf, range="1-8", nup=2), dict(file=pdf, range="9-10", paper="A3", color="color")]
    err, r, _ = tool("check_jobs", jobs=jobs, excluded={pdf: "11"})
    assert not err and r["paper"] == {"A4 gray": 4, "A3 color": 2}
    assert [(w["kind"], w["pages"]) for w in r["warnings"]] == [("missing", "12")]
    out = str(tmp_path / "out.pdf")
    err, r, _ = tool("save_pdf", jobs=jobs, output=out)
    assert not err and r["saved"]["sheets"] == 6 and len(pymupdf.open(out)) == 6
    prof = str(tmp_path / "p.json")
    err, r, _ = tool("save_profile", jobs=jobs, output=prof, sets=2)
    assert not err and json.load(open(prof, encoding="utf-8"))["sets"] == 2


@pytest.mark.parametrize("args", [
    dict(jobs=[dict(file="relative.pdf", range="1")]),
    dict(jobs=[dict(file="/no/such/file.pdf", range="1")]),
    dict(jobs=[]),
])
def test_errors_are_results(args):
    err, _, text = tool("check_jobs", **args)
    assert err and text.startswith("Error")


def test_bad_values(pdf):
    for bad in (dict(nup=3), dict(range="1-99"), dict(paper="A0")):
        err, _, text = tool("check_jobs", jobs=[dict(dict(file=pdf, range="1-2"), **bad)])
        assert err, bad


def test_print_needs_confirmation(pdf, monkeypatch):
    sent = []
    import prp_cli
    import prp_qt
    monkeypatch.setattr(prp_mcp, "printers", lambda: (["Office"], "Office"))
    monkeypatch.setattr(prp_qt, "printer_limits", lambda name, jobs: [])
    monkeypatch.setattr(prp_cli, "print_jobs", lambda *a, **k: sent.append(a) or len(a[1]))
    jobs = [dict(file=pdf, range="1-4", nup=2)]
    err, r, _ = tool("print_jobs", jobs=jobs, printer="Office")
    assert not err and r["printed"] is False and r["confirmation"] and not sent
    code = r["confirmation"]
    err, r, _ = tool("print_jobs", jobs=[dict(file=pdf, range="1-6", nup=2)], printer="Office", confirmation=code)
    assert r["printed"] is False and "does not match" in r["note"] and not sent   # jobs changed
    err, r, _ = tool("print_jobs", jobs=jobs, printer="Office", confirmation=code)
    assert not err and r["printed"]["print_jobs"] == 1 and len(sent) == 1


def test_with_official_client(pdf):
    """The server works with the official MCP Python SDK (if installed)."""
    mcp = pytest.importorskip("mcp")
    import asyncio
    from mcp.client.stdio import StdioServerParameters, stdio_client

    async def go():
        params = StdioServerParameters(command=sys.executable, args=[os.path.join(HERE, "..", "prp_mcp.py")],
                                       env=dict(os.environ, QT_QPA_PLATFORM="offscreen"))
        async with stdio_client(params) as (r, w):
            async with mcp.ClientSession(r, w) as s:
                await s.initialize()
                names = [t.name for t in (await s.list_tools()).tools]
                res = await s.call_tool("check_jobs", {"jobs": [{"file": pdf, "range": "1-8", "nup": 4}]})
                return names, res

    names, res = asyncio.run(go())
    data = getattr(res, "structured_content", None) or getattr(res, "structuredContent", None)
    assert "print_jobs" in names and data["paper"] == {"A4 gray": 2}
