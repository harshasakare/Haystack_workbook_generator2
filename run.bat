@echo off
:: Double-click to launch the Haystack Workbook Validator from source.
:: Uses a hardcoded project path (not %~dp0) so this file still works when
:: copied elsewhere, e.g. into the Windows Startup folder.
set "PROJECT_DIR=C:\Users\U300489\OneDrive - Trane Technologies\Documents\Git\Haystack_workbook_generator2"
cd /d "%PROJECT_DIR%"

set "PYW=C:\Users\U300489\AppData\Local\Programs\Python\Python313\pythonw.exe"
if not exist "%PYW%" set "PYW=pythonw"

start "" "%PYW%" "%PROJECT_DIR%\main.py"
