@echo off
rem Result comparison viewer.
rem  - Double-click: opens the last used folder.
rem  - Drag a folder that contains result folders (r1, r2, ...) onto this file to open it.
set "PYW=C:\ProgramData\anaconda3\envs\pypsa_env\pythonw.exe"
set "VIEWER=%~dp0compare_results_viewer.py"
if not exist "%VIEWER%" set "VIEWER=C:\Users\Hyodong.Moon\Desktop\HDMOON\python workplace\PyPSA_GESI_Test\compare_results_viewer.py"
for %%I in ("%VIEWER%") do set "PYTHONPATH=%%~dpI"
if "%~1"=="" (
    start "" "%PYW%" "%VIEWER%"
) else (
    start "" "%PYW%" "%VIEWER%" "%~1"
)
