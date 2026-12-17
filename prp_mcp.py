# -*- coding: utf-8 -*-
"""PDF Range Printer - MCP server (Model Context Protocol, stdio).

Lets an AI assistant (Claude Desktop, Claude Code, ...) read PDF page sizes, check
jobs, save the layout as a PDF and print. Printing needs a second call with the
confirmation code returned by the first one, after the user has seen the report.
No extra packages: the protocol is JSON-RPC 2.0, one message per line.

Start: prp-mcp.exe (Windows release) or python prp_mcp.py. See docs/MCP.md.

Copyright (C) 2026 Artermo
Licensed under the GNU Affero General Public License v3.0 (see LICENSE).
"""
from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile

import prp_core as core
from prp_cli import FIELDS, report, save_pdf, size_runs
from prp_core import VERSION, clean_job, close_pdf_doc, fingerprint, format_range, open_pdf, parse_range

PROTOCOL = "2025-06-18"

JOB = {
    "type": "object",
    "properties": {
        "file": {"type": "string", "description": "Absolute path of the PDF."},
        "range": {"type": "string", "description": "Pages, counted from 1: '46-88', '1-5,8,10-' (to the end), '20-1' (reverse)."},
        "nup": {"enum": [1, 2, 4, 6, 9], "description": "Pages per sheet. Default 1."},
        "copies": {"type": "integer", "minimum": 1, "maximum": 99, "description": "Default 1."},
        "paper": {"enum": ["A4", "A3"], "description": "Default A4."},
        "color": {"enum": ["gray", "color"], "description": "Default gray (black and white)."},
        "orient": {"enum": ["auto", "portrait", "landscape"], "description": "Sheet orientation. Default auto."},
        "duplex": {"enum": ["none", "long", "short"], "description": "Two-sided printing. Default none."},
        "scale": {"enum": ["fit", "actual"], "description": "Fit to sheet, or actual size (only with nup 1). Default fit."},
        "quality": {"enum": [300, 600, "vector"], "description": "Image dpi, or vector (Windows, sharper). Default 300."},
    },
    "required": ["file", "range"],
    "additionalProperties": False,
}
COMMON = {
    "jobs": {"type": "array", "items": JOB, "minItems": 1, "description": "Print jobs in printing order."},
    "excluded": {"type": "object", "additionalProperties": {"type": "string"},
                 "description": "Pages left out on purpose, per file: {\"C:/p/Project.pdf\": \"89-120\"}. "
                                "They are not reported as missing."},
    "sets": {"type": "integer", "minimum": 1, "maximum": 99, "description": "Print the whole list N times. Default 1."},
}


def schema(props, required):
    return {"type": "object", "properties": props, "required": required, "additionalProperties": False}


TOOLS = [
    dict(name="pdf_info",
         description="Page count and page sizes (A4/A3/A1..., portrait/landscape) by runs of pages. "
                     "Call this first to know which pages are text and which are drawings.",
         inputSchema=schema({"files": {"type": "array", "items": {"type": "string"}, "minItems": 1,
                                       "description": "Absolute paths of PDF files."}}, ["files"])),
    dict(name="list_printers", description="Printers on this computer; default=true marks the default printer.",
         inputSchema=schema({}, [])),
    dict(name="check_jobs",
         description="Checks jobs without printing: sheets of paper per size and color, and warnings "
                     "(pages in no job, pages in several jobs, jobs not in page order, printer limits). "
                     "Show the result to the user.",
         inputSchema=schema(dict(COMMON, printer={"type": "string", "description": "Optional: also check this printer."}),
                            ["jobs"])),
    dict(name="save_pdf",
         description="Saves the jobs as one PDF laid out as printed (one set; colors unchanged). "
                     "Good for checking a layout without paper.",
         inputSchema=schema(dict(jobs=COMMON["jobs"], excluded=COMMON["excluded"],
                                 output={"type": "string", "description": "Absolute path of the new PDF."}),
                            ["jobs", "output"])),
    dict(name="save_profile",
         description="Saves the jobs as a profile (JSON) that the PDF Range Printer window and command line can load.",
         inputSchema=schema(dict(COMMON, output={"type": "string", "description": "Absolute path of the .json file."}),
                            ["jobs", "output"])),
    dict(name="print_jobs",
         description="Prints the jobs. The first call prints nothing: it returns the report and a confirmation code. "
                     "Show the report to the user; only after the user agrees, call again with the same jobs, "
                     "printer and sets plus confirmation=<code>.",
         inputSchema=schema(dict(COMMON, printer={"type": "string", "description": "Printer name from list_printers."},
                                 confirmation={"type": "string", "description": "Code from the first call."}),
                            ["jobs", "printer"])),
    dict(name="open_in_app",
         description="Opens the PDF Range Printer window with these jobs, so the user can look at the thumbnails, "
                     "the sheet preview and change the jobs before printing.",
         inputSchema=schema(dict(COMMON), ["jobs"])),
]


class ToolError(Exception):
    pass


def absolute(path, what="file"):
    if not isinstance(path, str) or not os.path.isabs(path):
        raise ToolError(f"{what}: an absolute path is needed, not {path!r}")
    return os.path.normpath(path)


def load(args):
    """Opens the PDFs and checks the jobs. Returns (jobs, docs, excluded, sets); the caller closes docs."""
    docs, jobs, excluded = {}, [], {}
    try:
        for k, raw in enumerate(args.get("jobs") or [], 1):
            if not isinstance(raw, dict):
                raise ToolError(f"job {k}: an object is needed")
            path = absolute(raw.get("file"), f"job {k} file")
            if path not in docs:
                try:
                    docs[path] = open_pdf(path)
                except Exception as e:
                    raise ToolError(f"job {k}: cannot open {path}: {e}")
            try:
                jobs.append(clean_job(dict(raw, file=path), k, len(docs[path])))
            except ValueError as e:
                raise ToolError(str(e))
        if not jobs:
            raise ToolError("no jobs")
        for f, rng in (args.get("excluded") or {}).items():
            path = absolute(f, "excluded")
            if path not in docs:
                raise ToolError(f"excluded: {path} is not in any job")
            try:
                excluded[path] = set(parse_range(rng, len(docs[path])))
            except ValueError as e:
                raise ToolError(f"excluded {os.path.basename(path)}: {e}")
        try:
            sets = core.clean_sets(args.get("sets", 1))
        except ValueError as e:
            raise ToolError(str(e))
        return jobs, docs, excluded, sets
    except Exception:
        for d in docs.values():
            close_pdf_doc(d)
        raise


def confirmation_code(jobs, excluded, sets, printer):
    key = json.dumps(dict(jobs=[{k: j[k] for k in ("file", "range") + FIELDS} for j in jobs],
                          excluded={p: format_range(sorted(x)) for p, x in excluded.items()},
                          sets=sets, printer=printer), sort_keys=True)
    return hashlib.sha256(key.encode()).hexdigest()[:10]


def qt_app():
    from prp_cli import qt_app as app
    return app()


def printers():
    from PySide6.QtPrintSupport import QPrinterInfo
    qt_app()
    return QPrinterInfo.availablePrinterNames(), QPrinterInfo.defaultPrinterName()


def with_printer_checks(rep, jobs, printer):
    import prp_qt
    names, _ = printers()
    if printer not in names:
        raise ToolError(f"printer {printer!r} does not exist; printers: {', '.join(names) or 'none'}")
    for text in prp_qt.printer_limits(printer, jobs):
        rep["warnings"].append(dict(kind="printer", text=text))


def profile_data(jobs, excluded, sets):
    return dict(app="pdf-range-printer", version=2, sets=sets,
                jobs=[{k: j[k] for k in ("file", "range") + FIELDS} for j in jobs],
                excluded={p: format_range(sorted(x)) for p, x in excluded.items() if x})


def call(name, args):
    if name == "pdf_info":
        out = []
        for f in args.get("files") or []:
            path = absolute(f)
            try:
                doc = open_pdf(path)
            except Exception as e:
                raise ToolError(f"cannot open {path}: {e}")
            try:
                out.append(dict(file=path, pages=len(doc), sizes=size_runs(doc), fingerprint=fingerprint(doc)))
            finally:
                close_pdf_doc(doc)
        return dict(files=out)
    if name == "list_printers":
        names, default = printers()
        return dict(printers=[dict(name=n, default=n == default) for n in names])
    if name not in ("check_jobs", "save_pdf", "save_profile", "print_jobs", "open_in_app"):
        raise ToolError(f"unknown tool {name}")
    jobs, docs, excluded, sets = load(args)
    try:
        rep = report(jobs, docs, excluded, sets)
        if name == "check_jobs":
            if args.get("printer"):
                with_printer_checks(rep, jobs, args["printer"])
            return rep
        if name in ("save_pdf", "save_profile"):
            out = absolute(args.get("output"), "output")
            if out in docs:
                raise ToolError("output cannot be one of the input PDFs")
            if name == "save_pdf":
                return dict(rep, saved=dict(file=out, sheets=save_pdf(out, jobs, docs)))
            with open(out, "w", encoding="utf-8") as f:
                json.dump(profile_data(jobs, excluded, sets), f, ensure_ascii=False, indent=1)
            return dict(rep, profile=out)
        if name == "open_in_app":
            fd, prof = tempfile.mkstemp(prefix="prp_", suffix=".json")
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(profile_data(jobs, excluded, sets), f, ensure_ascii=False)
            launch_window(prof)
            return dict(rep, opened=True, profile=prof)
        printer = args.get("printer")
        with_printer_checks(rep, jobs, printer)
        code = confirmation_code(jobs, excluded, sets, printer)
        if args.get("confirmation") != code:
            note = ("Nothing was printed. Show this report (paper and warnings) to the user. "
                    f"If the user agrees, call print_jobs again with the same jobs, printer and sets "
                    f"and confirmation=\"{code}\".")
            if args.get("confirmation"):
                note = "The confirmation code does not match these jobs (they changed). " + note
            return dict(rep, printed=False, confirmation=code, note=note)
        from prp_cli import print_jobs
        sent = print_jobs(printer, jobs, docs, sets, None, lambda _: None)
        return dict(rep, printed=dict(printer=printer, print_jobs=sent))
    finally:
        for d in docs.values():
            close_pdf_doc(d)


def launch_window(profile):
    here = os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
    exe = os.path.join(here, "PDF Range Printer.exe")
    if getattr(sys, "frozen", False) and os.path.exists(exe):
        cmd = [exe]
    else:
        py = sys.executable
        pyw = os.path.join(os.path.dirname(py), "pythonw.exe")
        cmd = [pyw if os.path.exists(pyw) else py, os.path.join(here, "pdf_range_printer.pyw")]
    flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    subprocess.Popen(cmd + ["--profile", profile], creationflags=flags, close_fds=True,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def handle(msg):
    """One JSON-RPC message -> response dict, or None for notifications."""
    mid, method, params = msg.get("id"), msg.get("method"), msg.get("params") or {}
    if mid is None:  # notification (initialized, cancelled, ...)
        return None
    if method == "initialize":
        return dict(jsonrpc="2.0", id=mid, result=dict(
            protocolVersion=params.get("protocolVersion") or PROTOCOL,
            capabilities=dict(tools={}),
            serverInfo=dict(name="pdf-range-printer", version=VERSION),
            instructions="Print or save page ranges of PDF files with different settings per range. "
                         "Use pdf_info first, then check_jobs and show the report to the user. "
                         "print_jobs needs the user's agreement (confirmation code). Use absolute paths."))
    if method == "ping":
        return dict(jsonrpc="2.0", id=mid, result={})
    if method == "tools/list":
        return dict(jsonrpc="2.0", id=mid, result=dict(tools=TOOLS))
    if method == "tools/call":
        try:
            result = call(params.get("name"), params.get("arguments") or {})
            text = json.dumps(result, ensure_ascii=False, indent=1)
            return dict(jsonrpc="2.0", id=mid, result=dict(
                content=[dict(type="text", text=text)], structuredContent=result, isError=False))
        except Exception as e:  # tool errors go back to the model as results it can act on
            return dict(jsonrpc="2.0", id=mid, result=dict(
                content=[dict(type="text", text=f"Error: {e}")], isError=True))
    return dict(jsonrpc="2.0", id=mid, error=dict(code=-32601, message=f"Method not found: {method}"))


def serve(inp=None, out=None):
    """Reads requests line by line, writes responses. Anything else the libraries print
    goes to stderr, so it cannot break the protocol on stdout."""
    if out is None:
        out = os.fdopen(os.dup(sys.stdout.fileno()), "w", encoding="utf-8", newline="\n")
        os.dup2(sys.stderr.fileno(), sys.stdout.fileno())
        sys.stdout = sys.stderr
    if inp is None:
        inp = open(sys.stdin.fileno(), encoding="utf-8", closefd=False)
    core.set_language("en")
    for line in inp:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except ValueError:
            resp = dict(jsonrpc="2.0", id=None, error=dict(code=-32700, message="Parse error"))
        else:
            batch = msg if isinstance(msg, list) else [msg]
            resps = [r for r in (handle(m) for m in batch if isinstance(m, dict)) if r]
            resp = resps if isinstance(msg, list) else (resps[0] if resps else None)
        if resp:
            out.write(json.dumps(resp, ensure_ascii=False) + "\n")
            out.flush()


if __name__ == "__main__":
    serve()
