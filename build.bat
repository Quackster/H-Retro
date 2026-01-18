@echo off
echo ========================================
echo H-Retro VB6 Build Script
echo ========================================
echo.

REM Try common VB6 installation paths
set "VB6PATH="

if exist "C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE" (
    set "VB6PATH=C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE"
)
if exist "C:\Program Files\Microsoft Visual Studio\VB98\VB6.EXE" (
    set "VB6PATH=C:\Program Files\Microsoft Visual Studio\VB98\VB6.EXE"
)

if "%VB6PATH%"=="" (
    echo ERROR: VB6.EXE not found in common locations.
    echo Please set the VB6PATH variable manually or install VB6.
    echo.
    echo Manual usage:
    echo   "C:\Path\To\VB6.EXE" /make Project.vbp /out build.log
    echo.
    pause
    exit /b 1
)

echo Found VB6 at: %VB6PATH%
echo.
echo Compiling Project.vbp...
echo.

"%VB6PATH%" /make Project.vbp /out build.log

if %ERRORLEVEL% EQU 0 (
    echo.
    echo ========================================
    echo BUILD SUCCESSFUL!
    echo ========================================
    echo Output: H-Retro.exe
) else (
    echo.
    echo ========================================
    echo BUILD FAILED - Check build.log for errors
    echo ========================================
    echo.
    if exist build.log type build.log
)

echo.