@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

echo ============================================================
echo   Temperature Log PDF to MKT Excel Extractor
echo ============================================================
echo.

REM --- 0. Verify app.py is in the same folder ---
if not exist "app.py" (
    echo [ERROR] app.py was not found in this folder:
    echo         %~dp0
    echo.
    echo Please place this .bat file inside the extracted "temp_log_app"
    echo folder alongside app.py and requirements.txt, then try again.
    pause
    exit /b 1
)

set "PYTHON_EXE="
set "TMP_PY=%TEMP%\temp_extractor_py.txt"

REM --- 1. Try Windows Python Launcher (py -3) ---
py -3 -c "import sys; assert sys.version_info >= (3, 10); print(sys.executable)" > "%TMP_PY%" 2>nul
if not errorlevel 1 (
    set /p PYTHON_EXE=<"%TMP_PY%"
)

REM --- 2. Try 'python' on PATH (ignores Windows Store stub) ---
if not defined PYTHON_EXE (
    python -c "import sys; assert sys.version_info >= (3, 10); print(sys.executable)" > "%TMP_PY%" 2>nul
    if not errorlevel 1 (
        set /p PYTHON_EXE=<"%TMP_PY%"
    )
)

REM --- 3. Search common Windows installation folders ---
if not defined PYTHON_EXE (
    for %%B in (
        "%LOCALAPPDATA%\Programs\Python"
        "C:\"
        "%ProgramFiles%"
        "%ProgramFiles(x86)%"
    ) do (
        if not defined PYTHON_EXE (
            for /d %%D in ("%%~B\Python3*") do (
                if not defined PYTHON_EXE (
                    if exist "%%~D\python.exe" (
                        "%%~D\python.exe" -c "import sys; assert sys.version_info >= (3, 10)" >nul 2>&1
                        if not errorlevel 1 set "PYTHON_EXE=%%~D\python.exe"
                    )
                )
            )
        )
    )
)

REM --- 4. Search Anaconda / Miniconda folders ---
if not defined PYTHON_EXE (
    for %%C in (
        "%USERPROFILE%\Anaconda3\python.exe"
        "%USERPROFILE%\Miniconda3\python.exe"
        "%LOCALAPPDATA%\anaconda3\python.exe"
        "%LOCALAPPDATA%\miniconda3\python.exe"
        "%ProgramData%\Anaconda3\python.exe"
        "%ProgramData%\Miniconda3\python.exe"
    ) do (
        if not defined PYTHON_EXE (
            if exist "%%~C" (
                "%%~C" -c "import sys; assert sys.version_info >= (3, 10)" >nul 2>&1
                if not errorlevel 1 set "PYTHON_EXE=%%~C"
            )
        )
    )
)

if exist "%TMP_PY%" del /q "%TMP_PY%" >nul 2>&1

REM --- 5. Abort with clear instructions if Python 3.10+ still not found ---
if not defined PYTHON_EXE (
    echo [ERROR] Python 3.10 or higher could not be found on this PC.
    echo.
    echo Please download and install Python from:
    echo   https://www.python.org/downloads/
    echo.
    echo On the first installer screen, check "Add python.exe to PATH"
    echo and click "Install Now", then double-click this file again.
    pause
    exit /b 1
)

echo Found Python: "!PYTHON_EXE!"
echo.

REM --- 6. Install required packages on first run ---
"!PYTHON_EXE!" -c "import streamlit, google.genai, fitz, openpyxl, pandas, pydantic" >nul 2>&1
if errorlevel 1 (
    echo First-time setup: Installing required Python libraries...
    echo (This takes 1-2 minutes and requires an internet connection.)
    echo.
    "!PYTHON_EXE!" -m pip install --upgrade pip
    "!PYTHON_EXE!" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo.
        echo [ERROR] Failed to install required libraries.
        echo Please check your internet connection or corporate proxy/firewall.
        pause
        exit /b 1
    )
)

REM --- 7. Launch Streamlit App ---
echo Starting the app in your browser...
echo (Keep this black window open while using the app. Press Ctrl+C to stop.)
echo.
"!PYTHON_EXE!" -m streamlit run app.py
pause
