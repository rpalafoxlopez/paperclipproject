#!/bin/bash
# ==========================================
#  GENERADOR DE CONTRATOS - Build Script (macOS)
# ==========================================
set -e
cd "$(dirname "$0")"

echo "=========================================="
echo " GENERADOR DE CONTRATOS - Build Script (macOS)"
echo "=========================================="
echo

# Verificar que existe python3
if ! command -v python3 &> /dev/null; then
    echo "ERROR: No se encontro python3. Instalalo desde https://www.python.org/downloads/"
    echo "o con Homebrew: brew install python3"
    exit 1
fi

# Crear entorno virtual si no existe
if [ ! -d "venv" ]; then
    echo "[1/5] Creando entorno virtual..."
    python3 -m venv venv
else
    echo "[1/5] Entorno virtual ya existe"
fi

# Activar entorno virtual
echo "[2/5] Activando entorno virtual..."
source venv/bin/activate

# Instalar dependencias
echo "[3/5] Instalando dependencias..."
pip install --upgrade pip > /dev/null
pip install python-docx openpyxl pyinstaller Pillow

# Limpiar builds anteriores
echo "[4/5] Limpiando builds anteriores..."
rm -rf dist build
pkill -f "GeneradorContratos" 2>/dev/null || true

# Empaquetar con PyInstaller
echo "[5/5] Empaquetando con PyInstaller..."
pyinstaller --onefile --windowed --name "GeneradorContratos" \
  --collect-all docx \
  --collect-all openpyxl \
  --collect-all lxml \
  --hidden-import docx.opc \
  --hidden-import docx.oxml \
  --hidden-import docx.oxml.ns \
  --hidden-import docx.oxml.parser \
  --hidden-import docx.shared \
  --hidden-import docx.enum.text \
  --hidden-import docx.enum.table \
  --hidden-import openpyxl.styles \
  --hidden-import openpyxl.utils \
  --hidden-import openpyxl.workbook \
  --hidden-import openpyxl.worksheet \
  --clean \
  app.py

echo
echo "=========================================="
if [ -e "dist/GeneradorContratos.app" ] || [ -e "dist/GeneradorContratos" ]; then
    echo " BUILD EXITOSO!"
    echo " Aplicacion: dist/GeneradorContratos.app (o dist/GeneradorContratos)"
    echo
    echo " NOTA: la primera vez que la abras, macOS puede bloquearla por"
    echo " venir de un 'desarrollador no identificado'. Para abrirla:"
    echo " clic derecho sobre la app -> Abrir -> Abrir (una sola vez)."
else
    echo " ERROR: No se genero la aplicacion"
fi
echo "=========================================="
