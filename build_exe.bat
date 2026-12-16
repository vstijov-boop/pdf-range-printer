@echo off
rem Builds a standalone Windows version in dist\PDF Range Printer\ (no Python needed on target PCs).
setlocal
set "PY=py -3"
%PY% --version >nul 2>&1 || set "PY=python"
%PY% -m venv "%~dp0.venv" || goto fail
"%~dp0.venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r "%~dp0requirements.txt" pyinstaller || goto fail
"%~dp0.venv\Scripts\pyinstaller.exe" --noconfirm --windowed --name "PDF Range Printer" --collect-all pypdfium2 --collect-all pypdfium2_raw "%~dp0pdf_range_printer.pyw" || goto fail
echo.
echo Done: dist\PDF Range Printer\PDF Range Printer.exe
pause
exit /b 0
:fail
echo Build failed.
pause
exit /b 1
