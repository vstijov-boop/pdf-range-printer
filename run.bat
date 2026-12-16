@echo off
rem PDF Range Printer - first run installs Python packages, later runs just start the program.
setlocal
set "ENVDIR=%LOCALAPPDATA%\PDFRangePrinter\env"
if exist "%ENVDIR%\ok.txt" goto run

echo First run: installing required packages (internet needed)...
echo Prvo pokretanje: instaliram potrebne komponente (potreban internet)...
set "PY=py -3"
%PY% --version >nul 2>&1 || set "PY=python"
%PY% --version >nul 2>&1 || goto nopython
%PY% -m venv "%ENVDIR%" || goto fail
"%ENVDIR%\Scripts\python.exe" -m pip install --disable-pip-version-check -r "%~dp0requirements.txt" || goto fail
echo ok> "%ENVDIR%\ok.txt"

:run
start "" "%ENVDIR%\Scripts\pythonw.exe" "%~dp0pdf_range_printer.pyw" %*
exit /b 0

:nopython
echo.
echo Python is not installed. Install it with / Python nije instaliran. Instaliraj ga komandom:
echo     winget install Python.Python.3.12
echo and run run.bat again. / pa ponovo pokreni run.bat.
pause
exit /b 1

:fail
echo.
echo Installation failed, see the message above. / Instalacija nije uspjela, pogledaj poruku iznad.
pause
exit /b 1
