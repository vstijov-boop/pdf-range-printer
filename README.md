# PDF Range Printer

Print different page ranges of a PDF with different settings, in one go.

A typical engineering project has text pages in A4, drawings in A3 and a few
large sheets, and every part needs its own pages per sheet, color and paper.
Normal print dialogs handle one setting per print, so printing such a project
means many trips through the dialog. PDF Range Printer keeps a **job list**:
each job is a page range with its own settings, and **Print all** sends the
whole list to the printer.

![Screenshot](docs/screenshot.png)

## Features

- **Page thumbnails.** Select pages with click, Shift+click or Ctrl+click,
  or type a range such as `74-489` or `1-5,8,20-`.
- **Per job settings.** Pages per sheet (1, 2, 4, 6, 9), orientation,
  color or black & white, A4 or A3 paper, two-sided printing, fit to sheet or
  actual size, copies and print quality.
- **Vector printing (Windows).** With quality set to *Vector*, pages go to the
  printer as lines and text instead of images: thin CAD lines stay sharp and
  the print queue stays small. 300 and 600 dpi image printing remain as a
  fallback for printers that have trouble.
- **Save list as PDF.** The whole job list in one PDF, laid out as it will be
  printed, to check it before using paper.
- **Paper count.** Before printing you see how many sheets of each paper and
  color will be used.
- **Sheet preview.** See each sheet exactly as it will be printed.
- **Suggest jobs by page size.** The program groups pages by size and
  orientation (A4 portrait, A3 landscape, A1…) and creates the jobs from
  rules you set once per size. It can keep the page order, with a separate job
  for each run of pages.
- **Coverage check.** Thumbnails show which job each page is in. Pages that
  are in no job, or in several jobs, are listed, and you get a warning before
  printing. **Pages not in any job…** lists the missing pages by run and page
  size: add each run as a job, or exclude it from printing (for example large
  sheets that go to a plotter). Excluded pages are marked and no longer
  reported as missing.
- **Order check.** Jobs that start at a lower page than a job above them are
  marked, and **Sort** puts the list in page order (also offered before
  printing).
- **Several PDFs in one list.** For example the report, the calculations and
  the drawings of one project.
- **Sets.** Print the whole job list several times, one complete set after
  another.
- **Profiles and memory.** Save a job list as a profile and load it later,
  replacing the list or adding to it. Profiles are checked before anything
  changes, with a clear message for a wrong value. The program also remembers
  the job list for each PDF file name, so a new revision of the same file
  comes with its jobs ready; if the page count or page sizes changed, it asks
  first.
- **New revisions.** PDFs are read into memory, so a new revision can be saved
  over the open file. The program notices the change and offers to reload it;
  jobs that no longer fit are listed.
- **Checks before printing.** Paper sizes, two-sided and color printing the
  printer does not offer, pages left out and pages in several jobs are listed
  in the print confirmation. If a job fails, you can try it again, skip it or
  stop.
- **Command line for scripts and AI assistants.** `prp project.pdf --job
  "46-88:nup=2,gray,fit" --skip 1-45 --save out.pdf`, `--check` for the paper count
  and warnings, `--json` output, and printing only with `--yes`. See
  [docs/CLI.md](docs/CLI.md).
- **MCP server for AI assistants.** `prp-mcp` connects Claude Desktop, Claude Code
  or another MCP client: the assistant reads page sizes, builds and checks the jobs,
  and prints only after you confirm the report. See [docs/MCP.md](docs/MCP.md).
- **Shortcuts.** Ctrl+O add PDF, Ctrl+P print all, Ctrl+S save profile,
  Delete removes the selected job.
- **Languages.** English and Bosnian / Croatian / Serbian. Other languages can
  be added in the `S` table at the top of the source file.
- Annotations (comments, stamps, signatures) are printed.

## Installation (Windows)

**Ready to run:** download `PDF-Range-Printer-windows.zip` from
[Releases](../../releases), unpack it and start `PDF Range Printer.exe`
(`prp.exe` in the same folder is the command line, `prp-mcp.exe` the MCP server).
No Python needed. The `.sha256` file next to it holds the checksum
(`Get-FileHash PDF-Range-Printer-windows.zip` in PowerShell shows it).

**From source:**

1. Install Python 3.10 or newer, for example with
   `winget install Python.Python.3.12`.
2. Download this repository (Code → Download ZIP) and unpack it.
3. Double-click **run.bat**. The first run installs the required packages
   (PySide6, PyMuPDF, pypdfium2, pywin32) into `%LOCALAPPDATA%\PDFRangePrinter`; later runs just
   start the program.

You can also drag PDF files onto `run.bat`, or put a shortcut to it in the
*Send to* menu (`shell:sendto`).

**Standalone version:** `build_exe.bat` builds `dist\PDF Range Printer\` with
PyInstaller (`pdf_range_printer.spec`: both programs, without the unused parts of
Qt and PyMuPDF). That folder runs on PCs without Python.

**Command line from source:** `prp.bat ...` after `run.bat` has run once.

Linux and macOS: `pip install -r requirements.txt`, then
`python pdf_range_printer.pyw`.

## How printing works

No other PDF program is needed. Each job is a separate print job in the
printer queue, named after the file and the range. Copies are sent as collated
sets, because some printer drivers ignore the copy count.

- **Vector:** PyMuPDF places the pages on the sheets in a new PDF without
  converting them to images (annotations included), and PDFium, the PDF engine
  of Chrome, draws each sheet into the Windows printer driver. Paper size,
  orientation, color and duplex are set in the driver for each job.
- **300 / 600 dpi:** pages are rendered as images by PyMuPDF and printed
  through Qt. Works with every printer, but the print queue is larger.

## Usage

1. **Add PDF…** (or drag PDF files into the window).
2. Select pages and set up printing, then **Add to job list**.
   Or click **Suggest jobs by page size…** to let the program create them.
3. Check the coverage note under the thumbnails, then **Print all**.

Click a job to load it back into the form; change it and use **Update
selected**.

---

## Na našem jeziku

Program štampa različite opsege strana jednog ili više PDF-ova, svaki sa svojim
podešavanjima: strana po listu, orijentacija, boja, A4 ili A3, obostrana
štampa, kopije. Opsezi se slažu u listu zadataka koja se šalje na štampu
odjednom.

**Instalacija:** instaliraj Python (`winget install Python.Python.3.12`),
raspakuj repozitorijum i dvoklikni **run.bat**. Jezik se bira gore desno u
programu.

Mogućnosti: sličice strana, prikaz lista prije štampe, predlog zadataka po
formatu strana, vektorska štampa (oštre linije crteža, mali red štampe),
snimanje cijele liste u jedan PDF za provjeru, ponovno učitavanje nove
revizije PDF-a, provjera štampača prije štampe i nastavak poslije greške, komandna linija
(`prp`) za skripte i AI asistente, MCP server (`prp-mcp`) za Claude Desktop i
Claude Code, broj listova po formatu prije
štampe, provjera da li je svaka strana u nekom zadatku (s mogućnošću da se veliki
formati za ploter isključe iz štampe), provjera
redoslijeda zadataka po stranama uz sortiranje, više PDF-ova u
jednoj listi, štampa više kompleta, profili i automatsko pamćenje liste po
imenu fajla.

## Development

Code: `prp_core.py` (page ranges, job checks, layout, vector printing; no Qt),
`prp_qt.py` (printing as images through Qt), `pdf_range_printer.pyw` (the window),
`prp_cli.py` (the command line), `prp_mcp.py` (the MCP server, no extra packages).

`python -m pytest` runs the tests (page ranges, profiles, layout, vector
sheets, copies and two-sided printing). GitHub Actions runs them on Windows
and Linux with Python 3.10–3.13, prints test jobs to "Microsoft Print to PDF"
(vector and 300 dpi), and builds the Windows version with the exact package
versions in `constraints-build.txt`; a tag `v*` publishes it as a release.

## License

GNU Affero General Public License v3.0, see [LICENSE](LICENSE).
The program uses [PyMuPDF](https://github.com/pymupdf/PyMuPDF) (AGPL-3.0),
[PySide6](https://doc.qt.io/qtforpython-6/) (LGPL-3.0),
[pypdfium2](https://github.com/pypdfium2-team/pypdfium2) (Apache-2.0 / BSD-3-Clause)
and [pywin32](https://github.com/mhammond/pywin32) (PSF).
