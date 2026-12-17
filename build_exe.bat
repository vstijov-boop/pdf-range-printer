@echo off
rem Builds a standalone Windows version in dist\PDF Range Printer\ (no Python needed on target PCs).
setlocal
set "PY=py -3"
%PY% --version >nul 2>&1 || set "PY=python"
%PY% -m venv "%~dp0.venv" || goto fail
"%~dp0.venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r "%~dp0requirements.txt" -c "%~dp0constraints-build.txt" pyinstaller || goto fail
cd /d "%~dp0"
".venv\Scripts\pyinstaller.exe" --noconfirm pdf_range_printer.spec || goto fail
copy /y "%~dp0LICENSE" "%~dp0dist\PDF Range Printer\" >nul
copy /y "%~dp0README.md" "%~dp0dist\PDF Range Printer\" >nul
copy /y "%~dp0docs\CLI.md" "%~dp0dist\PDF Range Printer\" >nul
copy /y "%~dp0docs\MCP.md" "%~dp0dist\PDF Range Printer\" >nul
echo.
echo Done: dist\PDF Range Printer\  (PDF Range Printer.exe, prp.exe, prp-mcp.exe)
pause
exit /b 0
:fail
echo Build failed.
pause
exit /b 1
