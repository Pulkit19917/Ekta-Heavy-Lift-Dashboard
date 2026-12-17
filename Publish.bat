@echo off
rem Publish the latest SQL results to the online dashboard.
rem REPO is the folder where the GitHub repository was cloned.
set "REPO=C:\EktaOnline"

cd /d "%REPO%" || goto fail
git pull --ff-only || goto fail

cd /d "%~dp0modules" || goto fail
py export_demo_data.py || goto fail

robocopy "%~dp0demo_data" "%REPO%\demo_data" *.csv
if errorlevel 8 goto fail

cd /d "%REPO%" || goto fail
git add -f demo_data\*.csv || goto fail
git diff --cached --quiet && goto nochange
git commit -m "Update dashboard data" || goto fail
git push || goto fail
echo.
echo PUBLISHED. The online app should update in a few minutes.
if not "%~1"=="auto" pause
exit /b 0

:nochange
echo.
echo No data changes to publish.
if not "%~1"=="auto" pause
exit /b 0

:fail
echo.
echo FAILED. Send a screenshot of this window.
if not "%~1"=="auto" pause
exit /b 1
