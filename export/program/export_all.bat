@echo off
rem Rebuild the programme from the newest Programma_synedriou*.xlsx and export every PDF version.
rem Double-click this file, or run it from any folder.
chcp 65001 >nul
cd /d "%~dp0"

echo === Building the programme from Excel ===
python "..\..\_build\build.py" || goto :error

echo.
echo === Exporting the PDFs ===
python export_programme.py || goto :error
python export_programme.py --booklet || goto :error
python export_programme.py --trifold || goto :error
python export_programme.py --trifold --cover-theme poster || goto :error
python export_programme.py --trifold --cover-theme bw || goto :error

echo.
echo Done. The PDFs are in %~dp0
pause
exit /b 0

:error
echo.
echo Something failed: see the message above.
pause
exit /b 1
