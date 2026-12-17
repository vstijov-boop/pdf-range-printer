# -*- mode: python -*-
# PyInstaller build: the window (PDF Range Printer.exe), the command line (prp.exe) and
# the MCP server for AI assistants (prp-mcp.exe) in one folder, without the parts of Qt and PyMuPDF the program does not use.
# Build: pyinstaller --noconfirm pdf_range_printer.spec
from PyInstaller.utils.hooks import collect_all

EXCLUDES = [
    "numpy", "PIL", "tkinter", "unittest", "pydoc", "pymupdf.layout", "pymupdf4llm",
    "PySide6.QtQuick", "PySide6.QtQml", "PySide6.QtNetwork", "PySide6.QtPdf", "PySide6.QtOpenGL",
    "PySide6.QtSvg", "PySide6.QtQuickWidgets", "PySide6.QtWebEngineCore", "PySide6.QtMultimedia",
]
# files dropped from the package (matched against the path inside the package)
DROP = [
    "opengl32sw", "qt6quick", "qt6qml", "qt6pdf", "qt6network", "qt6opengl", "qt6virtualkeyboard",
    "qt6svg", "pyside6/translations/", "plugins/tls/", "plugins/networkinformation/",
    "plugins/platforminputcontexts/", "plugins/iconengines/", "qmltooling",
    "libcrypto-3-x64", "libssl-3-x64", "pymupdf/layout/", "pymupdf/mupdf-devel/",
]

datas, binaries, hidden = [], [], []
for pkg in ("pypdfium2", "pypdfium2_raw"):
    d, b, h = collect_all(pkg)
    datas += d
    binaries += b
    hidden += h


def analysis(script):
    a = Analysis([script], datas=datas, binaries=binaries, hiddenimports=hidden, excludes=EXCLUDES)

    def keep(entry):
        name = entry[0].replace("\\", "/").lower()
        return not any(d in name for d in DROP)

    a.binaries = [e for e in a.binaries if keep(e)]
    a.datas = [e for e in a.datas if keep(e)]
    return a


gui = analysis("pdf_range_printer.pyw")
cli = analysis("prp_cli.py")
mcp = analysis("prp_mcp.py")
gui_exe = EXE(PYZ(gui.pure), gui.scripts, [], exclude_binaries=True, name="PDF Range Printer",
              console=False, upx=False)
cli_exe = EXE(PYZ(cli.pure), cli.scripts, [], exclude_binaries=True, name="prp", console=True, upx=False)
mcp_exe = EXE(PYZ(mcp.pure), mcp.scripts, [], exclude_binaries=True, name="prp-mcp", console=True, upx=False)
COLLECT(gui_exe, gui.binaries, gui.datas, cli_exe, cli.binaries, cli.datas, mcp_exe, mcp.binaries, mcp.datas,
        name="PDF Range Printer", upx=False)
