# MCP server (`prp-mcp`)

The MCP server lets an AI assistant (Claude Desktop, Claude Code, or any MCP client)
use PDF Range Printer directly in a conversation: *"Print Project.pdf: pages 1-45
black and white, 46-88 two per sheet, the A3 drawings in color, skip the A1 sheets."*
The assistant looks up the page sizes, builds the jobs, shows you the paper count and
the warnings, and prints only after you agree.

It runs on your computer and talks to the assistant over standard input/output
(Model Context Protocol, stdio). It needs no extra packages.

## Setup

**Claude Desktop** — add the server to `claude_desktop_config.json`
(Settings → Developer → Edit Config), then restart Claude Desktop.

Windows release (folder where you unpacked the zip):

```json
{
  "mcpServers": {
    "pdf-range-printer": {
      "command": "C:\\Tools\\PDF Range Printer\\prp-mcp.exe"
    }
  }
}
```

From source (after `run.bat` has run once):

```json
{
  "mcpServers": {
    "pdf-range-printer": {
      "command": "C:\\Users\\YOU\\AppData\\Local\\PDFRangePrinter\\env\\Scripts\\python.exe",
      "args": ["C:\\path\\to\\pdf-range-printer\\prp_mcp.py"]
    }
  }
}
```

**Claude Code:**

```
claude mcp add pdf-range-printer -- "C:\Tools\PDF Range Printer\prp-mcp.exe"
```

## Tools

| Tool | What it does |
|---|---|
| `pdf_info` | page count and page sizes by runs of pages (A4 portrait, A3 landscape, A1 ...) |
| `list_printers` | printers on this computer, with the default one marked |
| `check_jobs` | paper count per size and color, and warnings: pages in no job, pages in several jobs, jobs not in page order, printer limits |
| `save_pdf` | the jobs as one PDF, laid out as printed (to check without paper) |
| `save_profile` | the jobs as a profile for the window and the command line |
| `print_jobs` | prints, in two steps (see below) |
| `open_in_app` | opens the PDF Range Printer window with the jobs, for a look at the thumbnails and the sheet preview |

Jobs have the same fields as profiles (see [CLI.md](CLI.md)): `file` (absolute
path), `range`, and optionally `nup`, `copies`, `paper`, `color`, `orient`, `duplex`,
`scale`, `quality`. `excluded` lists pages left out on purpose, per file, and `sets`
prints the whole list several times. Every value is checked; a wrong one comes back
as an error the assistant can read and correct.

## Printing only after you agree

The first `print_jobs` call prints nothing. It returns the report (paper and warnings)
and a confirmation code. The assistant has to show you the report and call again with
the code, and the code only fits exactly the jobs, printer and number of sets that were
checked: if anything changes, a new code is needed. Claude Desktop also asks you to
approve each tool call, unless you allowed it permanently.

## Example

> **You:** Print D:\Projects\Hospital\GP-TT.pdf on the office printer. Text black and
> white, the A3 drawings in color, A1 sheets go to the plotter.
>
> **Assistant:** *(pdf_info, list_printers, check_jobs)* The file has 1106 pages:
> 1-487 A4, 488-640 A3, 641-1106 A4, plus 12 A1 sheets that I left out. That is
> 954 sheets A4 black and white and 153 sheets A3 color on "Kyocera TASKalfa".
> Pages 791-792 are in two jobs. Should I print?
>
> **You:** Remove the duplicate and print.
>
> **Assistant:** *(print_jobs twice)* Sent: 3 print jobs.
