@echo off
setlocal
title Ekta Dashboard - Run All

rem pushd supports network shares
pushd "%~dp0"
if errorlevel 1 (
    echo Could not open this folder from the command window.
    pause
    exit /b 1
)
set "PROJECT_DIR=%CD%\"

echo ==========================================
echo          EKTA DASHBOARD - RUN ALL
echo ==========================================
echo  Step 1: copy_logsheet.py
echo  Step 2: fetch_Manual.py
echo  Step 3: load_fetched.py  (loads Recheck.xlsx into SQL Server)
echo  Step 4: SQL script       (updates calculations and views)
echo  Step 5: Publish.bat      (sends the data to the online app)
echo ==========================================
echo.

rem ---- Check everything needed BEFORE starting, so it never stops half way ----
set "RECHECK="
if exist "%PROJECT_DIR%Recheck.xlsx" set "RECHECK=%PROJECT_DIR%Recheck.xlsx"
if not defined RECHECK (
    for /r "%PROJECT_DIR%Worksheets" %%F in (Recheck.xlsx) do (
        if exist "%%~fF" if not defined RECHECK set "RECHECK=%%~fF"
    )
)
if not defined RECHECK (
    echo ERROR: Recheck.xlsx was not found in the project root or in the Worksheets folder.
    goto end
)
echo Recheck.xlsx found: "%RECHECK%"
echo.

rem ---- Ask for the month ONCE, up front, so steps 1-3 then run without waiting for you ----
set "M=2026-09"
echo Which month do you want to load in Step 3?
echo   Press Enter  = 2026-09 (September 2026)
echo   Type a month = for example 2026-10
echo   Type a range = for example 2026-08:2026-09
echo   Type ALL     = every month found in the sheet
echo.
set /p M=Your choice: 
echo.

rem ================= STEP 1 =================
echo ==========================================
echo  STEP 1 of 5 : copy_logsheet.py
echo ==========================================
call :find_script copy_logsheet.py
if errorlevel 1 goto failed
python "%PYTHON_FILE%"
if errorlevel 1 goto failed
echo.
echo Step 1 finished successfully.
echo.

rem ================= STEP 2 =================
echo ==========================================
echo  STEP 2 of 5 : fetch_Manual.py
echo ==========================================
call :find_script fetch_Manual.py
if errorlevel 1 goto failed
python "%PYTHON_FILE%"
if errorlevel 1 goto failed
echo.
echo Step 2 finished successfully.
echo.

rem ================= STEP 3 =================
echo ==========================================
echo  STEP 3 of 5 : load_fetched.py  (month: %M%)
echo ==========================================
call :find_script load_fetched.py
if errorlevel 1 goto failed
if /i "%M%"=="ALL" (
    py "%PYTHON_FILE%" --file "%RECHECK%" --load
) else (
    py "%PYTHON_FILE%" --file "%RECHECK%" --month %M% --date-col date --load
)
if errorlevel 1 goto failed
echo.

echo ==========================================
echo  STEP 4 of 5 : SQL script
echo ==========================================
sqlcmd -S localhost -d logsheet_analysis -E -C -I -b -i "%PROJECT_DIR%sql\logsheet_analysis_final.sql" -o "%PROJECT_DIR%sql_run_log.txt"
if errorlevel 1 (
    echo SQL script failed. Open sql_run_log.txt to see the error.
    goto failed
)
echo Step 4 finished successfully.
echo.

echo ==========================================
echo  STEP 5 of 5 : publish to the online app
echo ==========================================
call "%PROJECT_DIR%Publish.bat" auto
if errorlevel 1 goto failed
echo.
echo All 5 steps finished.
goto end

:failed
echo.
echo ============================================================
echo  STOPPED: the step above failed, so the next steps were NOT run.
echo  Take a screenshot of this window, fix the problem, then run again.
echo ============================================================

:end
echo.
popd
pause
exit /b

rem ------------------------------------------------------------
rem  :find_script  name.py  -> sets PYTHON_FILE to its full path
rem  Looks in modules and every sub folder. errorlevel 1 if not found.
rem ------------------------------------------------------------
:find_script
set "PYTHON_FILE="
for /r "%PROJECT_DIR%modules" %%F in (%~1) do (
    if exist "%%~fF" (
        set "PYTHON_FILE=%%~fF"
        goto :found_script
    )
)
echo ERROR: %~1 was not found inside the modules folder.
exit /b 1

:found_script
echo Python script found:
echo "%PYTHON_FILE%"
echo.
exit /b 0