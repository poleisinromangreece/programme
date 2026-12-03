@echo off
rem Rebuild the site, copy it to the git clone, then commit and push.
rem Double-click this file, or run:  publish.bat "commit message"
setlocal
set "CLONE=D:\Users\Georgios\Desktop\Archive\Python\GitHub\poleisinromangreece\programme"
set "MSG=%~1"
if "%MSG%"=="" set "MSG=Update site"

echo === Build ===
python "%~dp0_build\build.py"
if errorlevel 1 goto failed

echo.
echo === Git ===
cd /d "%CLONE%" || goto failed
git pull --ff-only
if errorlevel 1 goto failed
git add -A
git diff --cached --quiet && (echo Nothing new to publish.& goto done)
git commit -m "%MSG%"
if errorlevel 1 goto failed
git push
if errorlevel 1 goto failed
echo.
echo Published. The site updates in a minute or two (reload with Ctrl+F5).
goto done

:failed
echo.
echo *** Something went wrong - see the messages above. ***

:done
echo.
pause
