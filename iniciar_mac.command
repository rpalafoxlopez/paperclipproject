#!/bin/bash
# ==========================================
#  GENERADOR DE CONTRATOS - Launcher (macOS)
# ==========================================
# Doble clic en este archivo para ejecutar la app directamente
# desde el codigo fuente (sin necesidad de compilarla antes).
cd "$(dirname "$0")"

echo "=========================================="
echo " GENERADOR DE CONTRATOS - Launcher (macOS)"
echo "=========================================="
echo

if ! command -v python3 &> /dev/null; then
    echo "ERROR: No se encontro python3. Instalalo desde https://www.python.org/downloads/"
    echo "o con Homebrew: brew install python3"
    read -p "Presiona Enter para salir..."
    exit 1
fi

# Crear entorno virtual si no existe
if [ ! -d "venv" ]; then
    echo "[1/3] Creando entorno virtual..."
    python3 -m venv venv
else
    echo "[1/3] Entorno virtual ya existe"
fi

# Activar entorno virtual
echo "[2/3] Activando entorno virtual..."
source venv/bin/activate

# Instalar/actualizar dependencias
echo "[3/3] Instalando/actualizando dependencias..."
pip install --upgrade pip > /dev/null
pip install python-docx openpyxl

echo
echo "=========================================="
echo " Iniciando aplicacion..."
echo "=========================================="
python3 app.py

read -p "Presiona Enter para salir..."
