@echo off
setlocal enabledelayedexpansion
cd /d %~dp0

echo === Build portable (onedir) - ControlPagosExcel ===
echo Carpeta actual: %CD%

REM 1) Crear venv si no existe
if not exist ".venv\Scripts\python.exe" (
  echo [1/5] Creando entorno virtual...
  py -3 -m venv .venv
  if errorlevel 1 (
    echo ERROR: No se pudo crear .venv. Verifica que Python este instalado en esta maquina de build.
    exit /b 1
  )
)

REM 2) Activar venv
call ".venv\Scripts\activate.bat"

REM 3) Instalar deps
echo [2/5] Actualizando pip/setuptools/wheel...
python -m pip install --upgrade pip setuptools wheel

echo [3/5] Instalando requirements...
python -m pip install -r requirements.txt

REM 4) PyInstaller (pin opcional para reproducibilidad)
echo [4/5] Instalando PyInstaller...
python -m pip install pyinstaller==6.18.0

REM 5) Build
echo [5/5] Compilando...
rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul
pyinstaller --noconfirm --clean ControlPagosExcel_portable.spec

echo.
echo Listo. Ejecutable en:
echo   dist\ControlPagosExcel\ControlPagosExcel.exe
echo.
echo SUGERENCIA:
echo   Copia toda la carpeta "dist\ControlPagosExcel" a tu USB.
echo   Ejecuta el .exe desde ahi (no copies solo el .exe).
echo.
pause
