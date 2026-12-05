@echo off
echo Starting STM - Smart Timetable Manager Backend...
echo Backend will be available at http://localhost:8000
echo Frontend: Open frontenf/index.html in your browser
echo.
echo Press Ctrl+C to stop the server.
cd /d "%~dp0backend"
if exist "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" (
    "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" -m uvicorn anti:app --host 0.0.0.0 --port 8000 --reload
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py -m uvicorn anti:app --host 0.0.0.0 --port 8000 --reload
    ) else (
        python -m uvicorn anti:app --host 0.0.0.0 --port 8000 --reload
    )
)
pause
