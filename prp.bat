@echo off
rem PDF Range Printer - command line from source. Run run.bat once first (it installs the packages).
set "ENVDIR=%LOCALAPPDATA%\PDFRangePrinter\env"
if not exist "%ENVDIR%\Scripts\python.exe" (
  echo Run run.bat once first. / Prvo jednom pokreni run.bat.
  exit /b 1
)
"%ENVDIR%\Scripts\python.exe" "%~dp0prp_cli.py" %*
