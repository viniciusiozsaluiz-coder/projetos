@echo off
cd /d %~dp0
python -m pip install -r requirements.txt
pyinstaller --onefile --windowed --name ControleFeriasPro --icon=icone.ico --add-data "icone.ico;." app.py
echo.
echo EXE gerado em: dist\ControleFeriasPro.exe
pause
