@echo off
chcp 65001 >nul
echo ==========================================
echo  GENERADOR DE CONTRATOS - Launcher
echo ==========================================
echo.

REM Check if venv exists, if not create it
if not exist "venv" (
    echo [1/3] Creando entorno virtual...
    python -m venv venv
) else (
    echo [1/3] Entorno virtual ya existe
)

REM Activate venv
echo [2/3] Activando entorno virtual...
call venv\Scripts\activate.bat

REM Install dependencies
echo [3/3] Instalando/actualizando dependencias...
pip install python-docx openpyxl

echo.
echo ==========================================
echo  Iniciando aplicacion...
echo ==========================================
python app.py
pause
