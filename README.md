# Generador de Contratos - 100% Offline

Aplicacion de escritorio para generar contratos masivamente a partir de plantillas Word y un archivo Excel.

## Metodo RECOMENDADO (sin PyInstaller)

Este metodo es mas confiable y rapido. No necesitas crear un .exe.

### 1. Doble clic en `iniciar.bat`

Esto automaticamente:
- Crea un entorno virtual (solo la primera vez)
- Instala las dependencias
- Lanza la aplicacion

### 2. Uso normal

1. Coloca tus plantillas `.docx` en `/plantillas/`
2. Prepara tu Excel con columnas que coincidan con las variables `{{VARIABLE}}`
3. Abre la app, carga el Excel, selecciona contratos, genera

---

## Metodo alternativo: Crear .EXE con PyInstaller

Si realmente necesitas un ejecutable standalone:

### 1. Doble clic en `build.bat`

Esto automaticamente:
- Crea el entorno virtual
- Instala todo
- Genera `dist/GeneradorContratos.exe`

### 2. Si falla con "PermissionError"

Cierra cualquier instancia del .exe abierto y vuelve a ejecutar `build.bat`.

### 3. Si falla con "ModuleNotFoundError: No module named 'docx'"

Asegurate de que:
- Estas ejecutando desde el entorno virtual activado
- PyInstaller esta instalado en el venv, no en Python global
- Usas `call venv\Scripts\activate.bat` antes de pyinstaller

---

## Dependencias

- python-docx (para leer/escribir Word)
- openpyxl (para leer Excel)
- tkinter (incluido en Python, no necesita instalacion)

---

## Estructura

```
proyecto-contratos/
├── app.py                  # Aplicacion principal
├── contract_engine.py      # Motor de generacion
├── requirements.txt        # Dependencias
├── iniciar.bat            # [RECOMENDADO] Lanza la app
├── build.bat              # Crea el .exe (alternativo)
├── plantillas/            # Tus .docx con {{VARIABLES}}
│   ├── privacidad.docx
│   ├── confidencialidad.docx
│   ├── contrato_3meses.docx
│   ├── contrato_indeterminado.docx
│   ├── finiquito.docx
│   └── termino_laboral.docx
├── output/                # Contratos generados (auto)
└── ejemplos/
    └── ejemplo_contratantes.xlsx
```

---

## Agregar nuevos contratos

Abre `contract_engine.py` y busca:

```python
# AQUI ECHA MAS CONTRATOS
```

Sigue el formato del diccionario para agregar mas contratos.

---

## Seguridad

- 100% offline - Sin conexion a internet
- Los datos nunca salen de tu computadora
- Ideal para informacion confidencial
