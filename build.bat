@echo off
chcp 65001 >nul
echo ==========================================
echo  GENERADOR DE CONTRATOS - Build Script
echo ==========================================
echo.

REM Check if venv exists, if not create it
if not exist "venv" (
    echo [1/5] Creando entorno virtual...
    python -m venv venv
) else (
    echo [1/5] Entorno virtual ya existe
)

REM Activate venv
echo [2/5] Activando entorno virtual...
call venv\Scripts\activate.bat

REM Install dependencies
echo [3/5] Instalando dependencias...
pip install python-docx openpyxl pyinstaller Pillow

REM Clean old build artifacts
echo [4/5] Limpiando builds anteriores...
if exist "dist" rmdir /s /q "dist"
if exist "build" rmdir /s /q "build"
if exist "*.spec" del /f /q "*.spec"
if exist "dist\GeneradorContratos.exe" del /f /q "dist\GeneradorContratos.exe"
taskkill /f /im "GeneradorContratos.exe" >nul 2>&1

REM Build with PyInstaller
echo [5/5] Empaquetando con PyInstaller...
pyinstaller --onefile --windowed --name "GeneradorContratos" ^
  --collect-all docx ^
  --collect-all openpyxl ^
  --collect-all lxml ^
  --hidden-import docx.opc ^
  --hidden-import docx.oxml ^
  --hidden-import docx.oxml.ns ^
  --hidden-import docx.oxml.parser ^
  --hidden-import docx.shared ^
  --hidden-import docx.enum.text ^
  --hidden-import docx.enum.table ^
  --hidden-import openpyxl.styles ^
  --hidden-import openpyxl.utils ^
  --hidden-import openpyxl.workbook ^
  --hidden-import openpyxl.worksheet ^
  --clean ^
  app.py

echo.
echo ==========================================
if exist "dist\GeneradorContratos.exe" (
    echo  BUILD EXITOSO!
    echo  Ejecutable: dist\GeneradorContratos.exe
) else (
    echo  ERROR: No se genero el ejecutable
)
echo ==========================================
pause
