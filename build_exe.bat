@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=py
%PY% --version >nul 2>&1 || set PY=python
%PY% -m pip install --user pyinstaller -r requirements.txt
%PY% -m PyInstaller --onefile --windowed --name HwakjeongSurvey hwakjeong_survey.py
echo Done: dist\HwakjeongSurvey.exe
pause
