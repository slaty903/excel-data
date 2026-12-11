@echo off
chcp 65001 >nul
title CCTV Category Manager - Auto Launcher (Flet)

cd /d "%~dp0"

echo ================================================
echo       CCTV CATEGORY MANAGER  (Flet)
echo ================================================
echo.

echo Checking Python...

python --version
if errorlevel 1 (
    echo Python is not installed or not in PATH.
    pause
    exit /b 1
)

python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)"
if errorlevel 1 (
    echo ERROR: Flet needs Python 3.10 or newer.
    pause
    exit /b 1
)

echo.
echo Upgrading pip...
python -m pip install --upgrade pip setuptools wheel

if errorlevel 1 (
    echo Warning: pip upgrade failed.
)

echo.
echo Checking required libraries...

set "PYPI_MIRROR=https://mirror-pypi.runflare.com/simple/"
set "TRUSTED_HOST=mirror-pypi.runflare.com"

call :InstallPackage flet flet
call :InstallPackage openpyxl openpyxl
call :InstallPackage xlrd xlrd
call :InstallPackage jdatetime jdatetime
call :InstallPackage fpdf fpdf2
call :InstallPackage uharfbuzz uharfbuzz
call :InstallPackage PIL pillow
echo.
echo All libraries checked.
echo.

if not exist "flet_app.py" (
    echo ERROR: flet_app.py not found!
    echo Put Auto_Start.bat beside flet_app.py, db.py, export.py and settings.py.
    pause
    exit /b 1
)

if not exist "export.py" (
    echo ERROR: export.py not found!
    pause
    exit /b 1
)

if not exist "settings.py" (
    echo ERROR: settings.py not found!
    pause
    exit /b 1
)

if not exist "db.py" (
    echo ERROR: db.py not found!
    echo Put Auto_Start.bat beside flet_app.py, db.py, export.py and settings.py.
    pause
    exit /b 1
)

echo Starting application...
echo.

python flet_app.py

if errorlevel 1 (
    echo.
    echo Application exited with an error.
)

echo.
pause
exit /b 0

:InstallPackage
python -c "import %~1" 2>nul
if not errorlevel 1 (
    echo [OK] %~2 is installed.
    exit /b 0
)

echo Installing %~2 ...

python -m pip install "%~2" -i %PYPI_MIRROR% --trusted-host %TRUSTED_HOST%

if errorlevel 1 (
    echo ERROR installing %~2
    pause
    exit /b 1
)

exit /b 0
