@echo off
REM One-click run: drop the two workbooks in .\input and double-click this file.
REM First run creates a virtual environment and installs dependencies.
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment...
    python -m venv .venv || goto :error
    ".venv\Scripts\python.exe" -m pip install -q -r requirements.txt || goto :error
)

set "PRODUCTS="
set "FARMER="
for %%F in ("input\*Product*.xls*") do set "PRODUCTS=%%F"
for %%F in ("input\*Farmer*.xls*") do set "FARMER=%%F"
if not defined PRODUCTS ( echo No product workbook ^(*Product*.xls*^) in .\input & goto :error )
if not defined FARMER   ( echo No farmer workbook ^(*Farmer*.xls*^) in .\input & goto :error )

".venv\Scripts\python.exe" update_catalogue.py --products "%PRODUCTS%" --farmer "%FARMER%" %*
pause
exit /b %errorlevel%

:error
pause
exit /b 1
