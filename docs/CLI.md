# Command line (`prp`)

The command line does what the window does: page ranges with their own settings,
checks, saving the layout as a PDF and printing. It is meant for scripts and for
AI assistants, which turn a sentence such as *"pages 46-88 two per sheet, black and
white, fit to paper; skip 1-45; save it"* into one command.

- Windows release: `prp.exe` next to `PDF Range Printer.exe`.
- From source: `prp.bat ...` (after `run.bat` has installed the packages once), or
  `python prp_cli.py ...`.

## Commands

| What | Command |
|---|---|
| Page count and page sizes | `prp project.pdf --info` |
| Check jobs (nothing printed) | `prp project.pdf --job "1-45:gray" --job "46-88:2up,gray" --check` |
| Save the layout as one PDF | `prp project.pdf --job "46-88:nup=2,gray,fit" --skip 1-45 --save out.pdf` |
| Print | `prp project.pdf --job "46-88:2up,gray" --print "HP LaserJet" --yes` |
| Jobs from a profile | `prp --profile jobs.json --check` |
| Save jobs as a profile | `prp project.pdf --job ... --save-profile jobs.json` |
| List printers | `prp --list-printers` |

Options that go with them:

- `--skip RANGE` pages left out on purpose (for example drawings for a plotter);
  they are not reported as missing. Can be repeated.
- `--sets N` print the whole job list N times, set after set.
- `--json` machine-readable output (see below).
- `--lang en|bcs` message language (default: the system language).
- `--output FILE` with `--print`: print to a file (for PDF printers such as
  *Microsoft Print to PDF*). Several jobs: `FILE`, `FILE_2.pdf`, `FILE_3.pdf`, ...

`--check` is done before every `--save` and `--print`, and its report is always shown.
**`--print` sends nothing without `--yes`**: it shows the report and ends with exit code 3.
An assistant should show the report to the user, and run the command again with
`--yes` only after the user agrees.

## Job syntax (`--job`)

`RANGE:option,option,...` — the range is everything before the first `:`.

Ranges: `46-88`, `1-5,8,10-` (to the end), `-20` (from the start), `20-1` (reverse).
Pages are counted from 1, as in the PDF viewer.

| Option | Meaning | Default |
|---|---|---|
| `nup=1\|2\|4\|6\|9`, or `2up`, `4up` | pages per sheet | 1 |
| `copies=N`, or `x2`, `x3` | copies (1-99) | 1 |
| `gray` (`bw`, `mono`) / `color` | black and white / color | gray |
| `portrait` / `landscape` / `auto` | sheet orientation | auto |
| `a4` / `a3` | paper | A4 |
| `fit` / `actual` | fit to sheet / actual size (only 1 per sheet) | fit |
| `simplex` / `long` (`duplex`) / `short` | one-sided / two-sided, long or short edge | simplex |
| `vector` / `300` / `600` | vector printing (Windows) / image at 300 or 600 dpi | 300 |

Any field can also be written as `key=value`, e.g. `paper=A3`, `orient=landscape`.
A wrong word or value stops the command with exit code 1 and a message that lists
what is allowed.

## Profile (JSON)

The same file the window saves with *Save profile*. Paths may be absolute, relative
to the profile, or just a file name next to the profile.

```json
{
  "app": "pdf-range-printer",
  "version": 2,
  "sets": 1,
  "jobs": [
    {"file": "Project.pdf", "range": "1-45", "color": "gray"},
    {"file": "Project.pdf", "range": "46-88", "nup": 2, "color": "gray", "scale": "fit"},
    {"file": "Drawings.pdf", "range": "1-12", "paper": "A3", "color": "color", "quality": "vector"}
  ],
  "excluded": {"Project.pdf": "89-120"}
}
```

Job fields: `file`, `range` (required); `nup` 1/2/4/6/9, `copies` 1-99,
`paper` "A4"/"A3", `color` "gray"/"color", `orient` "auto"/"portrait"/"landscape",
`duplex` "none"/"long"/"short", `scale` "fit"/"actual", `quality` 300/600/"vector".
Missing fields take the defaults from the table above. The whole profile is checked
before anything is printed.

## JSON output (`--json`)

```json
{
 "ok": true,
 "exit_code": 0,
 "jobs": [{"job": 1, "file": "...", "range": "46-88", "nup": 2, "pages": 43,
           "sheet_sides": 22, "paper_sheets": 22, "...": "..."}],
 "sets": 1,
 "paper": {"A4 gray": 22},
 "warnings": [{"kind": "missing", "file": "Project.pdf", "pages": "89-92", "text": "..."}],
 "saved": {"file": "...", "sheets": 22},
 "printed": {"printer": "HP LaserJet", "print_jobs": 1}
}
```

Warning kinds: `missing` (pages in no job and not skipped), `doubled` (pages in
several jobs), `order` (jobs not in page order), `printer` (paper, two-sided or color
printing the printer does not report), `vector` (vector printing not available).
On an error: `"ok": false` and `"error": "message"`. `--info` adds `files` with
`pages`, `sizes` (runs of pages with the same size) and `fingerprint`.

## Exit codes

| Code | Meaning |
|---|---|
| 0 | done |
| 1 | invalid input: file, range, option, profile or printer name |
| 2 | saving or printing failed |
| 3 | not sent to the printer: `--yes` is missing |

## For AI assistants

1. `prp FILE.pdf --info --json` to learn the page count and which pages are A4, A3, ...
2. Build `--job` options (or a profile) from the user's request; use `--skip` for pages
   the user wants left out.
3. Run with `--check --json` (or `--save` to a PDF) and show the paper count and
   warnings to the user.
4. Only after the user agrees: the same command with `--print "PRINTER" --yes`.
