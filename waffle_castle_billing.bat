@echo off
setlocal
cd /d "%~dp0"

echo ==========================================
echo   Waffle Castle — Quick Billing Launcher
echo ==========================================

:: 1. Check if Python is installed; if not, install via winget
python -c "import sys" >nul 2>&1
if %errorlevel% neq 0 (
    echo [1/5] Python not found. Installing Python 3.12...
    winget install -e --id Python.Python.3.12 --silent --accept-package-agreements --accept-source-agreements
    set "PATH=%LOCALAPPDATA%\Programs\Python\Python312;%LOCALAPPDATA%\Programs\Python\Python312\Scripts;%PATH%"
    python -c "import sys" >nul 2>&1
    if %errorlevel% neq 0 (
        echo Python was installed, but Windows needs a fresh window.
        echo Please close this window and double-click start_billing.bat again.
        pause
        exit /b 1
    )
) else (
    echo [1/5] Python is already installed.
)

:: 2. Check if required packages are installed; if not, install them
python -c "import fastapi, uvicorn, openpyxl, pyautogui, pygetwindow, pydantic" >nul 2>&1
if %errorlevel% neq 0 (
    echo [2/5] Installing missing Python packages...
    python -m pip install --upgrade pip >nul 2>&1
    python -m pip install fastapi uvicorn openpyxl pyautogui pygetwindow pydantic
    if %errorlevel% neq 0 (
        echo Failed to install packages. Check your internet connection.
        pause
        exit /b 1
    )
) else (
    echo [2/5] All required packages are already installed.
)

:: 3. Kill any existing server running on port 8000
echo [3/5] Stopping any existing server on port 8000...
for /f "tokens=5" %%a in ('netstat -aon ^| findstr ":8000" ^| findstr "LISTENING"') do (
    taskkill /F /PID %%a >nul 2>&1
)

:: 4. Start the FastAPI server in a minimized window
echo [4/5] Starting billing server...
start "WaffleBillingServer" /min cmd /c "python -m uvicorn main:app --host 127.0.0.1 --port 8000"

:: Wait 3 seconds for the server to come up
timeout /t 3 /nobreak >nul

:: 5. Open the billing UI in Chrome (with silent thermal printing), fallback to default browser
echo [5/5] Opening billing page in browser...
where chrome >nul 2>&1
if %errorlevel% equ 0 (
    start "" chrome --kiosk-printing http://127.0.0.1:8000
) else if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe" (
    start "" "%ProgramFiles%\Google\Chrome\Application\chrome.exe" --kiosk-printing http://127.0.0.1:8000
) else if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" (
    start "" "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" --kiosk-printing http://127.0.0.1:8000
) else (
    start "" http://127.0.0.1:8000
)

echo Done! You can close this launcher window.
timeout /t 2 /nobreak >nul
exit /b 0