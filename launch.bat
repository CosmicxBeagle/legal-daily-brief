@echo off
cd /d "C:\Users\johnf\OneDrive\Desktop\legal-daily-brief"
python run.py --preview --no-email
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Something went wrong. See error above.
    pause
)
