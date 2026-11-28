@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

:menu
cls
echo ============================================================
echo   Wael Sayed - Resume and Portfolio Hub Runner
echo ============================================================
echo.
echo   1. Start Development Server (Vite)
echo   2. Build Production Bundle (Typecheck + Vite Build)
echo   3. Install / Verify Dependencies (npm + Python check)
echo   4. Regenerate All DOCX and PDF Resumes
echo   5. Preview Production Build
echo   6. Exit
echo.
set /p "CHOICE=Select an option [1-6]: "

if "%CHOICE%"=="1" goto dev_server
if "%CHOICE%"=="2" goto build_prod
if "%CHOICE%"=="3" goto install_deps
if "%CHOICE%"=="4" goto gen_resumes
if "%CHOICE%"=="5" goto preview_prod
if "%CHOICE%"=="6" goto end_script

echo Invalid selection. Please choose 1-6.
pause
goto menu

:check_node
where node >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Node.js was not found on PATH. Please install Node.js LTS.
    pause
    goto menu
)
where npm >nul 2>&1
if errorlevel 1 (
    echo [ERROR] npm was not found on PATH.
    pause
    goto menu
)
goto :eof

:check_python
where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python was not found on PATH. Please install Python 3.10+.
    pause
    goto menu
)
goto :eof

:dev_server
call :check_node
if not exist "node_modules" (
    echo Installing npm dependencies first...
    call npm install
    if errorlevel 1 (
        echo [ERROR] npm install failed.
        pause
        goto menu
    )
)
echo Starting Vite development server...
call npm run dev
if errorlevel 1 (
    echo [ERROR] Development server exited with an error.
    pause
)
goto menu

:build_prod
call :check_node
echo Running TypeScript check and production Vite build...
call npm run build
if errorlevel 1 (
    echo [ERROR] Production build failed. Review the errors above.
    pause
    goto menu
)
echo [OK] Production bundle built into "dist".
pause
goto menu

:install_deps
call :check_node
echo Installing npm packages...
call npm install
if errorlevel 1 (
    echo [ERROR] npm install failed.
    pause
    goto menu
)
call :check_python
python -c "import docx, playwright, pypdf" >nul 2>&1
if errorlevel 1 (
    echo [WARN] One or more Python packages ^(python-docx, playwright, pypdf^) are missing.
) else (
    echo [OK] Node.js and Python resume toolchain verified.
)
pause
goto menu

:gen_resumes
call :check_python
echo Regenerating all DOCX and PDF resume variants...
python "scripts\generate_resumes.py"
if errorlevel 1 (
    echo [ERROR] Resume generation failed.
    pause
    goto menu
)
echo [OK] Resumes regenerated in "output" and "public\downloads".
pause
goto menu

:preview_prod
call :check_node
if not exist "dist" (
    echo Building production bundle before preview...
    call npm run build
    if errorlevel 1 (
        echo [ERROR] Production build failed.
        pause
        goto menu
    )
)
echo Starting production preview server...
call npm run preview
if errorlevel 1 (
    echo [ERROR] Preview server exited with an error.
    pause
)
goto menu

:end_script
endlocal
exit /b 0
