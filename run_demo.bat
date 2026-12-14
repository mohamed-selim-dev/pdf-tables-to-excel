@echo off
REM Double-click to run the demo on Windows
cd /d "%~dp0"
python make_sample_pdfs.py
python pdf_to_excel.py
pause
