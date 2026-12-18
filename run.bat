@echo off
cd /d "%~dp0"

if not exist .venv\Scripts\python.exe (
    echo Creating virtual environment...
    python -m venv .venv || goto :fail
)

echo Installing requirements...
.venv\Scripts\python.exe -m pip install -q -r requirements.txt || goto :fail

if not exist .env copy .env.example .env >nul

findstr /c:"GEMINI_API_KEY=your_key_here" .env >nul && (
    echo Paste your Gemini key after GEMINI_API_KEY=, leave APP_USERS= empty, save and close Notepad.
    notepad .env
)

echo Starting SlideCraft. Keep this window open.
start "" cmd /c "timeout /t 5 >nul & start http://127.0.0.1:8000"
.venv\Scripts\python.exe -m uvicorn main:app
pause
exit /b

:fail
echo Setup failed. Check the error shown above.
pause
