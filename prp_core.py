# -*- coding: utf-8 -*-
"""PDF Range Printer - core without Qt: page ranges, job checks, sheet layout,
vector sheets and Windows vector printing. Used by the window (pdf_range_printer.pyw)
and the command line (prp_cli.py).

Copyright (C) 2026 Artermo
Licensed under the GNU Affero General Public License v3.0 (see LICENSE).
"""
from __future__ import annotations

import json
import math
import os
import sys
import tempfile
from typing import Callable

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

Job = dict  # a print job: see DEFAULT_JOB for the fields, plus "file" and "cid"
Progress = Callable[[], bool]

APP_NAME = "PDF Range Printer"
VERSION = "1.4.0"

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
    "cli_desc": ("PDF Range Printer — štampa i snimanje PDF-a po opsezima strana, iz komandne linije.",
                 "PDF Range Printer — print or save page ranges of PDF files from the command line."),
    "cli_epilog": ("Zadatak (--job): OPSEG:opcije, npr. \"46-88:nup=2,gray,fit\".\n"
                   "Opcije: nup=1|2|4|6|9 (ili 2up), copies=N (ili x2), gray|color, portrait|landscape|auto,\n"
                   "a4|a3, fit|actual, simplex|long|short, vector|300|600.\n"
                   "Izlazni kodovi: 0 u redu, 1 neispravan unos, 2 greška pri snimanju ili štampi,\n"
                   "3 nije poslato na štampu jer nedostaje --yes. Detalji: docs/CLI.md",
                   "Job (--job): RANGE:options, e.g. \"46-88:nup=2,gray,fit\".\n"
                   "Options: nup=1|2|4|6|9 (or 2up), copies=N (or x2), gray|color, portrait|landscape|auto,\n"
                   "a4|a3, fit|actual, simplex|long|short, vector|300|600.\n"
                   "Exit codes: 0 ok, 1 invalid input, 2 saving or printing failed,\n"
                   "3 not sent to the printer because --yes is missing. Details: docs/CLI.md"),
    "cli_h_pdf": ("PDF fajl(ovi)", "PDF file(s)"),
    "cli_h_job": ("zadatak za PDF, može više puta", "a job for the PDF, can be repeated"),
    "cli_h_skip": ("strane koje se namjerno ne štampaju (npr. za ploter)",
                   "pages left out on purpose (e.g. for a plotter)"),
    "cli_h_profile": ("zadaci iz profila (JSON, isti kao u programu)", "jobs from a profile (JSON, same as in the program)"),
    "cli_h_sets": ("broj kompleta cijele liste", "number of sets of the whole list"),
    "cli_h_info": ("broj strana i formati strana po nizovima", "page count and page sizes by runs"),
    "cli_h_check": ("samo provjera: listovi po formatu i upozorenja", "check only: sheets per paper and warnings"),
    "cli_h_save": ("snimi raspored kao jedan PDF", "save the layout as one PDF"),
    "cli_h_save_profile": ("snimi zadatke kao profil za program", "save the jobs as a profile for the program"),
    "cli_h_print": ("pošalji na štampač (traži --yes)", "send to the printer (needs --yes)"),
    "cli_h_yes": ("potvrda da se stvarno štampa", "confirms that printing really happens"),
    "cli_h_output": ("štampaj u fajl (za PDF štampače), za više zadataka: ime_2.pdf, ...",
                     "print to a file (for PDF printers); several jobs: name_2.pdf, ..."),
    "cli_h_printers": ("spisak štampača (* = podrazumijevani)", "list printers (* = default)"),
    "cli_h_json": ("izlaz kao JSON (za skripte i AI)", "output as JSON (for scripts and AI)"),
    "cli_h_lang": ("jezik poruka", "message language"),
    "cli_bad_key": ("Nepoznata opcija „{k}“. Dozvoljeno: {ok}.", "Unknown option \"{k}\". Allowed: {ok}."),
    "cli_bad_token": ("Nepoznata riječ „{t}“. Dozvoljeno: {ok}.", "Unknown word \"{t}\". Allowed: {ok}."),
    "cli_no_printer": ("Štampač „{p}“ ne postoji. Spisak: --list-printers", "Printer \"{p}\" does not exist. List: --list-printers"),
    "cli_sending": ("Šaljem {i}/{n}: {d}", "Sending {i}/{n}: {d}"),
    "cli_pages": ("{n} strana", "{n} pages"),
    "cli_profile_or_job": ("Koristi --profile ili --job, ne oba.", "Use --profile or --job, not both."),
    "cli_one_pdf": ("--job i --skip traže tačno jedan PDF. Za više PDF-ova koristi profil.",
                    "--job and --skip need exactly one PDF. For several PDFs use a profile."),
    "cli_no_jobs": ("Nema zadataka. Dodaj --job ili --profile.", "No jobs. Add --job or --profile."),
    "cli_jobs": ("Zadataka: {n}, kompleta: {s}", "Jobs: {n}, sets: {s}"),
    "cli_sheet": ("listu", "sheet"),
    "cli_sheets": ("{n} listova", "{n} sheets"),
    "cli_paper": ("Papir:", "Paper:"),
    "cli_profile_saved": ("Profil snimljen: {f}", "Profile saved: {f}"),
    "cli_same_file": ("Ne mogu snimiti preko ulaznog PDF-a: {f}", "Cannot save over an input PDF: {f}"),
    "cli_not_sent": ("Nije poslato na štampu. Dodaj --yes da se stvarno štampa.",
                     "Not sent to the printer. Add --yes to really print."),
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


def tr(key: str, **kw) -> str:
    text = S[key][LANG]
    return text.format(**kw) if kw else text


def set_language(code: str) -> None:
    global LANG
    LANG = next((i for i, (c, _) in enumerate(LANGS) if c == code), 1)


def system_language(name: str | None = None) -> str:
    """'bcs' for Bosnian, Croatian, Serbian and Montenegrin (cnr) systems, else 'en'."""
    if name is None:
        name = ""
        if sys.platform == "win32":
            import ctypes
            buf = ctypes.create_unicode_buffer(85)
            if ctypes.windll.kernel32.GetUserDefaultLocaleName(buf, 85):
                name = buf.value
        if not name:
            import locale
            name = locale.getlocale()[0] or os.environ.get("LANG", "")
    return "bcs" if name.replace("-", "_").lower()[:2] in ("bs", "hr", "sr", "sh", "cn") else "en"


ORIENT = [("orient_auto", "auto"), ("orient_portrait", "portrait"), ("orient_landscape", "landscape")]
COLOR = [("gray", "gray"), ("colour", "color")]
NUP = [("1", 1), ("2", 2), ("4", 4), ("6", 6), ("9", 9)]
DUPLEX = [("dup_none", "none"), ("dup_long", "long"), ("dup_short", "short")]
PAPER = [("A4", "A4"), ("A3", "A3")]
SCALE = [("fit", "fit"), ("actual", "actual")]
QUALITY = [("q300", 300), ("q600", 600), ("q_vector", "vector")]

DEFAULT_JOB = dict(range="", orient="auto", color="gray", nup=1, paper="A4",
                   duplex="none", scale="fit", copies=1, quality=300)
ISO = [("A0", 841, 1189), ("A1", 594, 841), ("A2", 420, 594),
       ("A3", 297, 420), ("A4", 210, 297), ("A5", 148, 210)]


def label(key: str) -> str:
    return tr(key) if key in S else key


# --------------------------------------------------------------------------
# Pages, ranges and sheet layout
# --------------------------------------------------------------------------
def parse_range(text: str, n: int) -> list[int]:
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


def format_range(pages: list[int]) -> str:
    """[1,2,3,7] -> '1-3,7'"""
    out, i = [], 0
    while i < len(pages):
        j = i
        while j + 1 < len(pages) and pages[j + 1] == pages[j] + 1:
            j += 1
        out.append(str(pages[i]) if i == j else f"{pages[i]}-{pages[j]}")
        i = j + 1
    return ",".join(out)


def page_format(page: pymupdf.Page) -> tuple[str, str]:
    """-> ('A3', 'landscape') or ('420×891 mm', 'portrait')"""
    w, h = page.rect.width * 25.4 / 72, page.rect.height * 25.4 / 72
    s, l = sorted((w, h))
    name = next((n for n, a, b in ISO if abs(s - a) <= 6 and abs(l - b) <= 6),
                f"{s:.0f}×{l:.0f} mm")
    return name, "landscape" if w > h else "portrait"


def sheet_landscape(doc: pymupdf.Document, job: Job, pages: list[int]) -> bool:
    if job["orient"] != "auto":
        return job["orient"] == "landscape"
    r = doc[pages[0] - 1].rect
    wide = r.width > r.height
    # with 2 or 6 pages per sheet the sheet is turned against the pages
    return not wide if job["nup"] in (2, 6) else wide


def grid(nup: int, landscape: bool) -> tuple[int, int]:
    cols, rows = {1: (1, 1), 2: (1, 2), 4: (2, 2), 6: (2, 3), 9: (3, 3)}[nup]
    return (rows, cols) if landscape else (cols, rows)



def job_sheets(doc: pymupdf.Document, job: Job) -> int:
    pages = parse_range(job["range"], len(doc))
    return math.ceil(len(pages) / job["nup"])


PAPER_PT = {"A4": (595.276, 841.89), "A3": (841.89, 1190.551)}
MARGIN_PT = 5 * 72 / 25.4
def open_pdf(path: str) -> pymupdf.Document:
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


def close_pdf_doc(doc: pymupdf.Document) -> None:
    copy = getattr(doc, "prp_baked", None)
    if copy is not None:
        copy.close()
    doc.close()


def baked(doc: pymupdf.Document) -> pymupdf.Document:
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


def make_sheets(doc: pymupdf.Document, job: Job, pages: list[int] | None = None,
                progress: Progress | None = None) -> pymupdf.Document | None:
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


def paper_sheets(doc: pymupdf.Document, job: Job) -> int:
    """Sheets of paper for one copy of a job (two-sided: two sides per sheet)."""
    sides = job_sheets(doc, job)
    return sides if job["duplex"] == "none" else math.ceil(sides / 2)


def unordered(firsts: list[tuple[str, int]]) -> set[int]:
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


def _int(v, lo: int, hi: int) -> int | None:
    """Whole number in [lo, hi] (also from a string such as "2"), else None."""
    if isinstance(v, bool):
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return int(f) if f == int(f) and lo <= f <= hi else None


def clean_job(j, n=None, pages: int | None = None) -> Job:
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


def clean_sets(v) -> int:
    sets = _int(v, 1, 99)
    if sets is None:
        raise ValueError(tr("bad_sets", v=json.dumps(v, ensure_ascii=False)))
    return sets


def fingerprint(doc: pymupdf.Document) -> dict:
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


def coverage_map(jobs: list[tuple[int, str]], n: int) -> dict[int, list[int]]:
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


def _devmode(printer_name: str, job: Job, landscape: bool):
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


def print_job_vector(printer_name: str, doc: pymupdf.Document, job: Job, docname: str,
                     progress: Progress = lambda: True, output: str | None = None) -> bool:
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




def read_profile_file(path: str, current: str | None = None) -> tuple[list[Job], dict[str, str], int, list[str]]:
    """Reads and checks a whole profile. Paths may be absolute, relative to the profile,
    or just a file name next to the profile (a moved project). current = PDF for
    version 1 profiles (a bare list of jobs). Returns (jobs, excluded, sets, missing files).
    Ranges are checked later, when the PDFs are open (see check_ranges)."""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, list):  # version 1: jobs for the current PDF
        if not current:
            raise ValueError(tr("open_first"))
        data = dict(sets=1, jobs=[dict(j, file=current) if isinstance(j, dict) else j for j in data])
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
    here = os.path.dirname(os.path.abspath(path))

    def locate(f: str) -> str | None:
        for cand in (f, os.path.join(here, f), os.path.join(here, os.path.basename(f))):
            if os.path.isfile(cand):
                return os.path.abspath(cand)
        return None

    missing = sorted({j["file"] for j in jobs if locate(j["file"]) is None})
    jobs = [dict(j, file=locate(j["file"])) for j in jobs if locate(j["file"])]
    excluded = {locate(f): rng for f, rng in excluded.items() if locate(f)}
    return jobs, excluded, sets, missing


def check_ranges(jobs: list[Job], docs: dict) -> list[str]:
    """Range errors of jobs whose PDFs are open (docs: path -> document)."""
    errors = []
    for k, j in enumerate(jobs, 1):
        if j["file"] in docs:
            try:
                clean_job(j, k, len(docs[j["file"]]))
            except ValueError as e:
                errors.append(str(e))
    return errors


def page_report(jobs: list[Job], docs: dict, excluded: dict) -> dict[str, dict[str, list[int]]]:
    """Per file that has jobs: pages in no job (and not excluded) and pages in several jobs."""
    out = {}
    for path, doc in docs.items():
        own = [(i, j["range"]) for i, j in enumerate(jobs) if j["file"] == path]
        if not own:
            continue
        cov = coverage_map(own, len(doc))
        skip = excluded.get(path, set())
        out[path] = dict(missing=[p for p in range(1, len(doc) + 1) if p not in cov and p not in skip],
                         doubled=sorted(p for p, js in cov.items() if len(js) > 1))
    return out
