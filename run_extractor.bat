@echo off
chcp 65001 >nul 2>&1
cd /d "%~dp0"

:: ── Detect Python (ignore Windows Store stub) ──
set "PYTHON_EXE="
for %%P in (python python3) do (
    for /f "delims=" %%I in ('where %%P 2^>nul') do (
        :: Verify it's a real .exe, not the Windows Store redirect
        for %%F in ("%%I") do (
            echo %%~fF | findstr /i "\WindowsApps" >nul
            if errorlevel 1 (
                set "PYTHON_EXE=%%~fF"
            )
        )
    )
)

if defined PYTHON_EXE (
    echo [OK] Python found: %PYTHON_EXE%
    %PYTHON_EXE% --version
    :: Detect architecture
    if "%PROCESSOR_ARCHITECTURE%"=="AMD64" (
        %PYTHON_EXE% -c "import struct; print('Architecture: 64-bit' if struct.calcsize('P')*8==64 else 'Architecture: 32-bit')"
    ) else (
        echo Architecture: 32-bit
    )
) else (
    echo [INFO] Python not found. Detecting CPU architecture...
    
    :: Detect CPU architecture (handles 32-bit app on 64-bit OS)
    set "CPU_ARCH=AMD64"
    if defined PROCESSOR_ARCHITEW6432 (
        set "CPU_ARCH=%PROCESSOR_ARCHITEW6432%"
    ) else (
        set "CPU_ARCH=%PROCESSOR_ARCHITECTURE%"
    )
    
    echo [INFO] Detected CPU architecture: %CPU_ARCH%
    
    :: Build the correct installer filename based on architecture
    set "PY_INSTALLER=python-3.15.2-amd64.exe"
    if /i "%CPU_ARCH%"=="x86" (
        set "PY_INSTALLER=python-3.15.2.exe"
    ) else if /i "%CPU_ARCH%"=="ARM64" (
        set "PY_INSTALLER=python-3.15.2-arm64.exe"
    )
    
    echo [INFO] Will install: %PY_INSTALLER%
    echo [INFO] Installing via winget...
    winget install -e --id Python.Python.3.15 --scope machine --silent --accept-package-agreements --accept-source-agreements >nul 2>&1
    if errorlevel 1 (
        echo [INFO] winget install failed. Falling back to PowerShell direct download...
        powershell -NoProfile -ExecutionPolicy Bypass -Command "
            $url = 'https://www.python.org/ftp/python/3.15.2/%PY_INSTALLER%';
            $inst = "$env:TEMP\python-installer.exe";
            Invoke-WebRequest -Uri $url -OutFile $inst -UseBasicParsing;
            Start-Process $inst -ArgumentList '/quiet InstallAllUsers=1 PrependPath=1 Include_pip=1' -Wait;
            Remove-Item $inst -Force -ErrorAction SilentlyContinue;
        "
    )
    :: Refresh PATH so python is available in this session
    set "PATH=%PATH%;%ProgramFiles%\Python315;%ProgramFiles%\Python315\Scripts;"
    for /f "delims=" %%A in ('reg query "HKLM\SOFTWARE\Python\PythonCore\3.15\InstallPath" 2^>nul ^| findstr "InstallPath"') do (
        for /f "tokens=2*" %%B in ("%%A") do set "PYTHON_EXE=%%C\python.exe"
    )
    if not defined PYTHON_EXE (
        for /f "delims=" %%I in ('where python 2^>nul') do (
            echo %%~fI | findstr /i "\WindowsApps" >nul
            if errorlevel 1 (
                set "PYTHON_EXE=%%~fI"
            )
        )
    )
    if not defined PYTHON_EXE (
        echo [ERROR] Python installation failed. Please install Python 3.15+ manually.
        pause
        exit /b 1
    )
    echo [OK] Python installed: %PYTHON_EXE%
)

:: ── Create virtual environment ──
if not exist "venv_extractor" (
    echo [SETUP] Creating virtual environment: venv_extractor
    %PYTHON_EXE% -m venv venv_extractor
)

:: ── Activate venv ──
call venv_extractor\Scripts\activate.bat

:: ── Check required packages ──
set "MISSING=0"
for %%P in (pandas pyodbc xlwt win32com) do (
    %PYTHON_EXE% -c "import %%P" 2>nul
    if errorlevel 1 (
        set "MISSING=1"
    )
)

if "%MISSING%"=="1" (
    echo [SETUP] Installing dependencies...
    pip install --upgrade pip -q
    pip install -r requirements.txt
)

echo.
echo ========================================
echo   Legacy Access Data Extractor
echo ========================================
echo.
python extract_legacy_access_to_xls.py
pause
