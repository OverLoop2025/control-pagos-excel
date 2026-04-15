@echo off
setlocal
cd /d "%~dp0"
python -m pip install -U pip
python -m pip install -r requirements.txt
python -m pip install pyinstaller
pyinstaller --noconfirm --clean --windowed --onefile --name ControlPagosExcel app/main.py
echo.
echo Listo: dist\ControlPagosExcel.exe
pause
