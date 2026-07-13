@echo off
setlocal

cd /d "%~dp0"

echo =======================================================
echo  Starting KMOT...
echo =======================================================

python -m streamlit run run.py

echo.
echo Application closed or failed to start. Press any key to exit.
pause
