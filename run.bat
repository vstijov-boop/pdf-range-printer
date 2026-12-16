@echo off
rem PDF Range Printer - installs or updates the Python packages when needed, then starts the program.
setlocal
set "ENVDIR=%LOCALAPPDATA%\PDFRangePrinter\env"
if exist "%ENVDIR%\Scripts\python.exe" goto check

echo First run: installing required packages (internet needed)...
echo Prvo pokretanje: instaliram potrebne komponente (potreban internet)...
set "PY=py -3"
%PY% --version >nul 2>&1 || set "PY=python"
%PY% --version >nul 2>&1 || goto nopython
%PY% -m venv "%ENVDIR%" || goto fail

:check
fc /b "%~dp0requirements.txt" "%ENVDIR%\requirements.txt" >nul 2>&1 && goto run
echo Installing / updating packages... Instaliram / azuriram komponente...
"%ENVDIR%\Scripts\python.exe" -m pip install --disable-pip-version-check -r "%~dp0requirements.txt" || goto fail
copy /y "%~dp0requirements.txt" "%ENVDIR%\requirements.txt" >nul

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
