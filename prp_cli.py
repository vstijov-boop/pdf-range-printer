# -*- coding: utf-8 -*-
"""PDF Range Printer - command line.

Examples:
  prp project.pdf --info
  prp project.pdf --job "1-45:gray" --job "46-88:nup=2,gray,fit" --skip 89-120 --check
  prp project.pdf --job "46-88:nup=2,gray" --save out.pdf
  prp --profile jobs.json --print "HP LaserJet" --yes
  prp --list-printers

See docs/CLI.md for the job syntax, the profile format and the exit codes.

Copyright (C) 2026 Artermo
Licensed under the GNU Affero General Public License v3.0 (see LICENSE).
"""
from __future__ import annotations

import argparse
import json
import os
import sys

import prp_core as core
from prp_core import (VECTOR_OK, VERSION, clean_job, close_pdf_doc, fingerprint,
                      format_range, job_sheets, make_sheets, open_pdf, page_format, paper_sheets,
                      parse_range, print_job_vector, set_language, system_language, tr, unordered)

OK, BAD_INPUT, FAILED, NOT_CONFIRMED = 0, 1, 2, 3

FLAGS = {  # short words in a job spec -> field and value
    "gray": ("color", "gray"), "grey": ("color", "gray"), "bw": ("color", "gray"),
    "mono": ("color", "gray"), "color": ("color", "color"), "colour": ("color", "color"),
    "portrait": ("orient", "portrait"), "landscape": ("orient", "landscape"), "auto": ("orient", "auto"),
    "a4": ("paper", "A4"), "a3": ("paper", "A3"),
    "fit": ("scale", "fit"), "actual": ("scale", "actual"),
    "vector": ("quality", "vector"), "300": ("quality", 300), "600": ("quality", 600),
    "simplex": ("duplex", "none"), "duplex": ("duplex", "long"), "long": ("duplex", "long"),
    "short": ("duplex", "short"),
}
FIELDS = ("nup", "copies", "paper", "color", "orient", "duplex", "scale", "quality")


class InputError(Exception):
    pass


def parse_job(spec: str, path: str, n: int) -> dict:
    """'46-88:nup=2,gray,fit' -> job. The range is everything before the first ':'."""
    rng, _, opts = spec.partition(":")
    job = {"range": rng.strip(), "file": path}
    for tok in filter(None, (t.strip() for t in opts.split(","))):
        low = tok.lower()
        if "=" in tok:
            k, v = (x.strip() for x in tok.split("=", 1))
            if k not in FIELDS:
                raise InputError(tr("cli_bad_key", k=k, ok=", ".join(FIELDS)))
            job[k] = v.upper() if k == "paper" else v.lower()
        elif low in FLAGS:
            k, v = FLAGS[low]
            job[k] = v
        elif low.endswith("up") and low[:-2].isdigit():      # 2up, 4up
            job["nup"] = low[:-2]
        elif low.startswith("x") and low[1:].isdigit():      # x3 = 3 copies
            job["copies"] = low[1:]
        else:
            raise InputError(tr("cli_bad_token", t=tok, ok=", ".join(sorted(FLAGS)) + ", 2up, x3, key=value"))
    try:
        return clean_job(job, spec, n)
    except ValueError as e:
        raise InputError(str(e))


def size_runs(doc) -> list[dict]:
    """Runs of pages with the same size: [{'pages': '1-42', 'size': 'A4', 'orientation': 'portrait'}]"""
    runs = []
    for i, page in enumerate(doc, 1):
        size, orient = page_format(page)
        if runs and runs[-1]["size"] == size and runs[-1]["orientation"] == orient:
            runs[-1]["to"] = i
        else:
            runs.append(dict(start=i, to=i, size=size, orientation=orient))
    return [dict(pages=format_range(list(range(r["start"], r["to"] + 1))), size=r["size"],
                 orientation=r["orientation"]) for r in runs]


def report(jobs, docs, excluded, sets):
    """Everything the user (or an AI) should see before printing."""
    out_jobs, paper = [], {}
    for i, j in enumerate(jobs, 1):
        doc = docs[j["file"]]
        sheets = paper_sheets(doc, j) * j["copies"] * sets
        key = f"{j['paper']} {'gray' if j['color'] == 'gray' else 'color'}"
        paper[key] = paper.get(key, 0) + sheets
        out_jobs.append(dict({k: j[k] for k in ("file", "range") + FIELDS}, job=i,
                             pages=len(parse_range(j["range"], len(doc))),
                             sheet_sides=job_sheets(doc, j) * j["copies"] * sets, paper_sheets=sheets))
    warnings = []
    for path, rep in core.page_report(jobs, docs, excluded).items():
        name = os.path.basename(path)
        if rep["missing"]:
            warnings.append(dict(kind="missing", file=name, pages=format_range(rep["missing"]),
                                 text=tr("chk_missing", list=f"{name}: {format_range(rep['missing'])}")))
        if rep["doubled"]:
            warnings.append(dict(kind="doubled", file=name, pages=format_range(rep["doubled"]),
                                 text=tr("chk_dup", list=f"{name}: {format_range(rep['doubled'])}")))
    bad = unordered([(j["file"], parse_range(j["range"], len(docs[j["file"]]))[0]) for j in jobs])
    if bad:
        jobs_txt = ", ".join(str(i + 1) for i in sorted(bad))
        warnings.append(dict(kind="order", jobs=[i + 1 for i in sorted(bad)],
                             text=tr("order_print", list=jobs_txt)))
    if any(j["quality"] == "vector" for j in jobs) and not VECTOR_OK:
        warnings.append(dict(kind="vector", text=tr("no_vector")))
    return dict(jobs=out_jobs, sets=sets, paper=paper, warnings=warnings)


def qt_app():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(["prp"])


def numbered(path: str | None, i: int, count: int) -> str | None:
    """Output file of job i when printing to files: out.pdf, out_2.pdf, ..."""
    if not path or count == 1 or i == 1:
        return path
    base, ext = os.path.splitext(path)
    return f"{base}_{i}{ext}"


def print_jobs(name, jobs, docs, sets, output, say):
    from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
    import prp_qt
    qt_app()
    count, sent = len(jobs) * sets, 0
    for s in range(sets):
        for i, job in enumerate(jobs, 1):
            k = s * len(jobs) + i
            out = numbered(output, k, count)
            docname = f"{os.path.basename(job['file'])} [{job['range']}]"
            say(tr("cli_sending", i=k, n=count, d=docname))
            doc = docs[job["file"]]
            if job["quality"] == "vector" and VECTOR_OK:
                ok = print_job_vector(name, doc, job, docname, output=out)
            else:
                printer = QPrinter(QPrinterInfo.printerInfo(name), QPrinter.HighResolution)
                printer.setResolution(job["quality"] if job["quality"] != "vector" else 300)
                printer.setDocName(docname)
                if out:
                    printer.setOutputFileName(out)
                ok = prp_qt.print_job(printer, doc, job)
            if not ok:
                raise RuntimeError(tr("canceled", n=i))
            sent += 1
    return sent


def save_pdf(path, jobs, docs):
    import pymupdf
    out = pymupdf.open()
    try:
        for job in jobs:
            sheets = make_sheets(docs[job["file"]], job)
            out.insert_pdf(sheets)
            sheets.close()
        out.save(path, garbage=3, deflate=True)
        return len(out)
    finally:
        out.close()


def build_parser():
    p = argparse.ArgumentParser(
        prog="prp", description=tr("cli_desc"), epilog=tr("cli_epilog"),
        formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("pdf", nargs="*", help=tr("cli_h_pdf"))
    p.add_argument("--job", action="append", default=[], metavar="SPEC", help=tr("cli_h_job"))
    p.add_argument("--skip", action="append", default=[], metavar="RANGE", help=tr("cli_h_skip"))
    p.add_argument("--profile", metavar="FILE", help=tr("cli_h_profile"))
    p.add_argument("--sets", type=int, metavar="N", help=tr("cli_h_sets"))
    p.add_argument("--info", action="store_true", help=tr("cli_h_info"))
    p.add_argument("--check", action="store_true", help=tr("cli_h_check"))
    p.add_argument("--save", metavar="OUT.pdf", help=tr("cli_h_save"))
    p.add_argument("--save-profile", metavar="FILE", help=tr("cli_h_save_profile"))
    p.add_argument("--print", dest="printer", metavar="PRINTER", help=tr("cli_h_print"))
    p.add_argument("--yes", action="store_true", help=tr("cli_h_yes"))
    p.add_argument("--output", metavar="FILE", help=tr("cli_h_output"))
    p.add_argument("--list-printers", action="store_true", help=tr("cli_h_printers"))
    p.add_argument("--json", action="store_true", help=tr("cli_h_json"))
    p.add_argument("--lang", choices=[c for c, _ in core.LANGS], help=tr("cli_h_lang"))
    p.add_argument("--version", action="version", version=f"PDF Range Printer {VERSION}")
    return p


def run(argv=None, stdout=None) -> int:
    stdout = stdout or sys.stdout
    argv = list(sys.argv[1:] if argv is None else argv)
    lang = next((argv[i + 1] for i, a in enumerate(argv[:-1]) if a == "--lang"), None)
    set_language(lang or system_language())   # before the parser: help texts are translated
    args = build_parser().parse_args(argv)
    result = dict(ok=True, version=VERSION)

    def say(text):
        if not args.json:
            print(text, file=stdout, flush=True)

    def finish(code):
        result["ok"] = code == OK
        result["exit_code"] = code
        if args.json:
            json.dump(result, stdout, ensure_ascii=False, indent=1)
            stdout.write("\n")
        return code

    docs = {}
    try:
        if args.list_printers:
            from PySide6.QtPrintSupport import QPrinterInfo
            qt_app()
            names, default = QPrinterInfo.availablePrinterNames(), QPrinterInfo.defaultPrinterName()
            result["printers"] = [dict(name=n, default=n == default) for n in names]
            for n in names:
                say(("* " if n == default else "  ") + n)
            if not args.pdf and not args.profile:
                return finish(OK)

        for f in args.pdf:
            path = os.path.abspath(f)
            if path not in docs:
                try:
                    docs[path] = open_pdf(path)
                except Exception as e:
                    raise InputError(tr("err_open", f=path, e=e))

        if args.info:
            result["files"] = []
            for path, doc in docs.items():
                info = dict(file=path, pages=len(doc), sizes=size_runs(doc), fingerprint=fingerprint(doc))
                result["files"].append(info)
                say(f"{path}\n  " + tr("cli_pages", n=len(doc)))
                for r in info["sizes"]:
                    say(f"  {r['pages']:>12}  {r['size']} {tr(r['orientation'])}")

        jobs, excluded, sets = [], {}, 1
        if args.profile:
            if args.job:
                raise InputError(tr("cli_profile_or_job"))
            try:
                jobs, excl, sets, missing = core.read_profile_file(args.profile, None)
            except (OSError, ValueError) as e:
                raise InputError(f"{args.profile}: {e}")
            if missing:
                raise InputError(tr("profile_missing", list="\n".join(missing)))
            for path in sorted({j["file"] for j in jobs} | set(excl)):
                if path not in docs:
                    docs[path] = open_pdf(path)
            errors = core.check_ranges(jobs, docs)
            if errors:
                raise InputError("\n".join(errors))
            for path, rng in excl.items():
                excluded[path] = set(parse_range(rng, len(docs[path])))
        if args.job or args.skip:
            if len(docs) != 1 or args.profile and args.job:
                raise InputError(tr("cli_one_pdf"))
            path, doc = next(iter(docs.items()))
            jobs += [parse_job(spec, path, len(doc)) for spec in args.job]
            for rng in args.skip:
                try:
                    excluded.setdefault(path, set()).update(parse_range(rng, len(doc)))
                except ValueError as e:
                    raise InputError(f"--skip {rng}: {e}")
        if args.sets is not None:
            try:
                sets = core.clean_sets(args.sets)
            except ValueError as e:
                raise InputError(str(e))

        wants = args.check or args.save or args.printer or args.save_profile
        if wants and not jobs:
            raise InputError(tr("cli_no_jobs"))
        if not wants:
            if not (args.info or args.list_printers):
                build_parser().print_help(stdout)
            return finish(OK)

        rep = report(jobs, docs, excluded, sets)
        if args.printer:
            import prp_qt
            from PySide6.QtPrintSupport import QPrinterInfo
            qt_app()
            if args.printer not in QPrinterInfo.availablePrinterNames():
                raise InputError(tr("cli_no_printer", p=args.printer))
            for text in prp_qt.printer_limits(args.printer, jobs):
                rep["warnings"].append(dict(kind="printer", text=text))
        result.update(rep)
        say(tr("cli_jobs", n=len(jobs), s=sets))
        for j in rep["jobs"]:
            say(f"  {j['job']:>2}. {os.path.basename(j['file'])} [{j['range']}]  {j['nup']}/{tr('cli_sheet')}, "
                f"{j['color']}, {j['paper']}, {j['duplex']}, x{j['copies']}, {j['quality']}"
                f"  ->  {tr('cli_sheets', n=j['paper_sheets'])}")
        say(tr("cli_paper") + "  " + ", ".join(f"{k}: {v}" for k, v in sorted(rep["paper"].items())))
        for w in rep["warnings"]:
            say("  ! " + w["text"])

        if args.save_profile:
            data = dict(app="pdf-range-printer", version=2, sets=sets,
                        jobs=[{k: j[k] for k in ("file", "range") + FIELDS} for j in jobs],
                        excluded={p: format_range(sorted(x)) for p, x in excluded.items() if x})
            with open(args.save_profile, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
            result["profile"] = os.path.abspath(args.save_profile)
            say(tr("cli_profile_saved", f=result["profile"]))

        if args.save:
            target = os.path.abspath(args.save)
            if target in docs:
                raise InputError(tr("cli_same_file", f=target))
            n = save_pdf(target, jobs, docs)
            result["saved"] = dict(file=target, sheets=n)
            say(tr("exported", f=target, n=n))

        if args.printer:
            if not args.yes:
                result["printed"] = False
                say(tr("cli_not_sent"))
                return finish(NOT_CONFIRMED)
            sent = print_jobs(args.printer, jobs, docs, sets, args.output, say)
            result["printed"] = dict(printer=args.printer, print_jobs=sent)
            say(tr("done"))
        return finish(OK)
    except InputError as e:
        result["error"] = str(e)
        print(tr("error") + ": " + str(e), file=sys.stderr)
        return finish(BAD_INPUT)
    except Exception as e:
        result["error"] = str(e)
        print(tr("error") + ": " + str(e), file=sys.stderr)
        return finish(FAILED)
    finally:
        for doc in docs.values():
            close_pdf_doc(doc)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    try:
        sys.exit(run())
    except BrokenPipeError:  # output piped into a program that stopped reading
        sys.exit(OK)


if __name__ == "__main__":
    main()
