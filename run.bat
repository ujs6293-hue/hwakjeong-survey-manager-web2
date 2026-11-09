@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=py
%PY% --version >nul 2>&1 || set PY=python
%PY% -m pip install --user -r requirements.txt
%PY% -X utf8 hwakjeong_survey.py
pause
