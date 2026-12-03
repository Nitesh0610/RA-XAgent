@echo off
cd /d "%~dp0"
echo Installing packages...
python -m pip install -r requirements.txt
echo Running experiments (2-5 min)...
python agentic_fin.py
echo Building paper...
python build_paper.py
echo.
echo DONE. Open RA-XAgent_IJPE_manuscript.docx in this folder.
pause
