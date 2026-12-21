@echo off
rem FDD Agent 2.0: start the page. Double-click this file, or run it from cmd in this folder.
cd /d "%~dp0"
python -m streamlit run fdd_app.py
if errorlevel 1 pause
