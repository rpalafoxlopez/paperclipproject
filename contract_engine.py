"""
============================================================
MOTOR DE CONTRATOS - Engine de Reemplazo de Plantillas
============================================================
Maneja la lectura de Excel y generacion de contratos .docx
Soporta 1 a 100+ paquetes de onboarding simultaneos

FIXES v2:
- Reemplazo robusto de variables en parrafos complejos
- Manejo de errores con logging detallado
- Soporte para variables en tablas, headers, footers
"""

import os
import re
import shutil
import unicodedata
from datetime import datetime
from docx import Document
from openpyxl import load_workbook


# ============================================================
# Conversion de numero a letras (formato legal MXN)
# Ej: 850.50 -> "OCHOCIENTOS CINCUENTA PESOS 50/100 M.N."
# ============================================================
_UNIDADES = ["", "UNO", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE",
             "OCHO", "NUEVE", "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE",
             "QUINCE", "DIECISEIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE"]
_DECENAS = ["", "", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA",
            "SETENTA", "OCHENTA", "NOVENTA"]
_CENTENAS = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS",
             "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS",
             "NOVECIENTOS"]


def _grupo_a_letras(n):
    """Convierte un numero de 0 a 999 a letras."""
    if n == 0:
        return ""
    if n == 100:
        return "CIEN"
    texto = ""
    if n >= 100:
        texto += _CENTENAS[n // 100] + " "
        n %= 100
    if 21 <= n <= 29:
        # veintiuno, veintidos, veintitres... (una sola palabra)
        especiales = {21: "VEINTIUNO", 22: "VEINTIDOS", 23: "VEINTITRES",
                      24: "VEINTICUATRO", 25: "VEINTICINCO", 26: "VEINTISEIS",
                      27: "VEINTISIETE", 28: "VEINTIOCHO", 29: "VEINTINUEVE"}
        texto += especiales[n]
    elif n >= 20:
        texto += _DECENAS[n // 10]
        if n % 10:
            texto += " Y " + _UNIDADES[n % 10]
    elif n > 0:
        texto += _UNIDADES[n]
    return texto.strip()


def numero_a_letras(numero):
    """Convierte un numero (entero o decimal) a su representacion en
    letras usada normalmente en contratos y documentos legales
    mexicanos, ej: 1234.50 -> 'MIL DOSCIENTOS TREINTA Y CUATRO PESOS
    50/100 M.N.'
    """
    try:
        numero = float(str(numero).replace(",", "").replace("$", "").strip())
    except (ValueError, TypeError):
        return ""

    entero = int(numero)
    centavos = round((numero - entero) * 100)

    if entero == 0:
        letras = "CERO"
    else:
        partes = []
        millones, resto = divmod(entero, 1_000_000)
        miles, unidades = divmod(resto, 1000)

        if millones:
            if millones == 1:
                partes.append("UN MILLON")
            else:
                partes.append(_grupo_a_letras(millones) + " MILLONES")
        if miles:
            if miles == 1:
                partes.append("MIL")
            else:
                partes.append(_grupo_a_letras(miles) + " MIL")
        if unidades or not partes:
            partes.append(_grupo_a_letras(unidades))

        letras = " ".join(p for p in partes if p).strip()
        # Apocope: "UNO" -> "UN" antes de "PESOS" (ej. "VEINTIUNO" -> "VEINTIUN")
        if letras.endswith("UNO"):
            letras = letras[:-3] + "UN"

    return f"{letras} PESOS {centavos:02d}/100 M.N."


class ContractEngine:
    """Motor principal para generacion masiva de contratos."""

    # ============================================================
    # AQUI ECHA MAS CONTRATOS - Agrega nuevos tipos de contrato aqui
    # ============================================================
    CONTRATOS_DISPONIBLES = {
        "privacidad": {
            "nombre": "Aviso de Privacidad",
            "archivo": "privacidad.docx",
            "descripcion": "Aviso de privacidad para proteccion de datos personales"
        },
        "confidencialidad": {
            "nombre": "Acuerdo de Confidencialidad (NDA)",
            "archivo": "confidencialidad.docx",
            "descripcion": "Acuerdo de no divulgacion de informacion confidencial"
        },
        "contrato_3meses": {
            "nombre": "Contrato Laboral - 3 Meses",
            "archivo": "contrato_3meses.docx",
            "descripcion": "Contrato por tiempo determinado de 3 meses"
        },
        "contrato_indeterminado": {
            "nombre": "Contrato Laboral - Indeterminado",
            "archivo": "contrato_indeterminado.docx",
            "descripcion": "Contrato por tiempo indeterminado"
        },
        "contrato_capacitacion_gerentes": {
            "nombre": "Contrato Laboral - Capacitacion Gerentes (180 dias)",
            "archivo": "contrato_capacitacion_gerentes.docx",
            "descripcion": "Contrato por capacitacion inicial de 180 dias, puesto de confianza"
        },
        "finiquito": {
            "nombre": "Finiquito",
            "archivo": "finiquito.docx",
            "descripcion": "Finiquito de relacion laboral"
        },
        "termino_laboral": {
            "nombre": "Termino de Relacion Laboral",
            "archivo": "termino_laboral.docx",
            "descripcion": "Carta de termino de relacion laboral"
        },
        # AQUI ECHA MAS CONTRATOS
    }

    def __init__(self, plantillas_dir="plantillas", output_dir="output"):
        self.plantillas_dir = plantillas_dir
        self.output_dir = output_dir
        os.makedirs(self.output_dir, exist_ok=True)

    @staticmethod
    def normalizar_variable(header):
        """
        Convierte un encabezado de Excel (con acentos, espacios,
        signos de puntuacion, etc.) en un nombre de variable "limpio"
        compatible con el formato {{VARIABLE}} usado en las plantillas
        (solo A-Z, 0-9 y guion bajo).

        Ejemplo: 'Número Exterior' -> 'NUMERO_EXTERIOR'
        """
        texto = str(header).strip().upper()
        # Quitar acentos/diacriticos
        texto = unicodedata.normalize('NFKD', texto)
        texto = ''.join(c for c in texto if not unicodedata.combining(c))
        # Cualquier caracter que no sea A-Z o 0-9 se vuelve guion bajo
        texto = re.sub(r'[^A-Z0-9]+', '_', texto)
        texto = re.sub(r'_+', '_', texto).strip('_')
        return texto

    def leer_excel(self, ruta_excel, hoja=0, fila_inicio_datos=4, filas_vacias_para_detener=30):
        """
        Lee un archivo Excel y retorna lista de diccionarios.
        Cada fila es un diccionario con los encabezados como keys.

        fila_inicio_datos: primera fila donde empiezan los datos reales
            (por defecto 4, ya que la fila 2 son encabezados y la fila 3
            suele ser texto de ayuda como "Indispensable llenar...").

        filas_vacias_para_detener: si se encuentran esta cantidad de
            filas consecutivas totalmente vacias, se deja de leer.
            Esto evita recorrer millones de filas "fantasma" que Excel
            a veces marca como usadas (por formato aplicado a columnas
            completas) aunque no tengan datos reales, lo cual puede
            tardar minutos o agotar la memoria.
        """
        # read_only=True: carga el archivo en modo streaming (mucho mas
        # rapido y ligero en memoria que el modo normal quese usaba antes).
        wb = load_workbook(ruta_excel, data_only=True, read_only=True)

        if isinstance(hoja, str):
            ws = wb[hoja]
        else:
            ws = wb.worksheets[hoja]

        # Obtener encabezados (fila 2)
        headers = []
        for cell in ws[2]:
            if cell.value:
                header = str(cell.value).strip().upper()
                headers.append(header)
            else:
                headers.append(None)

        # Leer filas de datos, empezando despues de encabezados/ayuda,
        # y usando values_only=True (mas rapido que objetos Cell).
        registros = []
        filas_vacias_seguidas = 0
        for row in ws.iter_rows(min_row=fila_inicio_datos, values_only=True):
            if all(v is None for v in row):
                filas_vacias_seguidas += 1
                if filas_vacias_seguidas >= filas_vacias_para_detener:
                    break
                continue
            filas_vacias_seguidas = 0

            registro = {}
            tiene_datos = False
            for idx, valor in enumerate(row):
                if idx < len(headers) and headers[idx]:
                    if valor is not None:
                        tiene_datos = True
                        # Formatear fechas
                        if hasattr(valor, 'strftime'):
                            valor = valor.strftime("%d/%m/%Y")
                        registro[headers[idx]] = str(valor).strip()
                    else:
                        registro[headers[idx]] = ""

            if tiene_datos:
                # Alias "limpios" para usar en plantillas como {{VARIABLE}}
                # sin depender de acentos/espacios/signos del encabezado
                # original del Excel (ej. {{NUMERO_EXTERIOR}} ademas de
                # la llave original "NÚMERO EXTERIOR").
                alias = {}
                for header, valor in list(registro.items()):
                    clave_limpia = self.normalizar_variable(header)
                    if clave_limpia and clave_limpia not in registro:
                        alias[clave_limpia] = valor
                registro.update(alias)

                # Fecha del dia de generacion, disponible siempre como
                # {{FECHA_HOY}} sin necesidad de que venga en el Excel.
                registro.setdefault("FECHA_HOY", datetime.now().strftime("%d/%m/%Y"))

                # Sueldo con letra (formato legal), calculado
                # automaticamente a partir de las columnas de salario
                # del Excel. Disponible como {{SALARIO_REAL_DIARIO_LETRA}}
                # y {{SALARIO_BASE_DE_COTIZACION_LETRA}}.
                for campo_monto in ("SALARIO_REAL_DIARIO", "SALARIO_BASE_DE_COTIZACION"):
                    valor_monto = registro.get(campo_monto, "")
                    if valor_monto:
                        registro[f"{campo_monto}_LETRA"] = numero_a_letras(valor_monto)

                registros.append(registro)

        wb.close()
        return headers, registros

    def detectar_variables(self, ruta_plantilla):
        """
        Escanea una plantilla .docx y detecta todas las variables {{VARIABLE}}.
        Retorna lista de variables unicas encontradas.
        """
        doc = Document(ruta_plantilla)
        variables = set()
        patron = re.compile(r'\{\{([A-Z_0-9]+)\}\}')

        # Buscar en parrafos
        for para in doc.paragraphs:
            encontrados = patron.findall(para.text)
            variables.update(encontrados)

        # Buscar en tablas
        for tabla in doc.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    encontrados = patron.findall(celda.text)
                    variables.update(encontrados)

        # Buscar en encabezados y pies de pagina
        for seccion in doc.sections:
            for para in seccion.header.paragraphs:
                encontrados = patron.findall(para.text)
                variables.update(encontrados)
            for para in seccion.footer.paragraphs:
                encontrados = patron.findall(para.text)
                variables.update(encontrados)

        return sorted(list(variables))

    def _reemplazar_en_parrafo_robusto(self, parrafo, datos):
        """
        Reemplaza variables en un parrafo de forma robusta.
        Maneja parrafos con multiples runs y formato complejo.
        """
        if not parrafo.runs:
            # Parrafo sin runs, intentar con text directo
            if hasattr(parrafo, 'text') and parrafo.text:
                texto_original = parrafo.text
                texto_nuevo = texto_original
                reemplazos = 0
                for var, valor in datos.items():
                    placeholder = f"{{{{{var}}}}}"
                    if placeholder in texto_nuevo:
                        texto_nuevo = texto_nuevo.replace(placeholder, str(valor))
                        reemplazos += 1
                if texto_nuevo != texto_original:
                    parrafo.text = texto_nuevo
                return reemplazos
            return 0

        # PASO 1: Reconstruir el texto completo del parrafo
        texto_completo = ""
        for run in parrafo.runs:
            texto_completo += run.text

        # PASO 2: Reemplazar variables en el texto completo
        texto_nuevo = texto_completo
        reemplazos = 0

        for var, valor in datos.items():
            placeholder = f"{{{{{var}}}}}"
            if placeholder in texto_nuevo:
                texto_nuevo = texto_nuevo.replace(placeholder, str(valor))
                reemplazos += 1

        if texto_nuevo == texto_completo:
            return 0  # No hubo cambios

        # PASO 3: Limpiar todos los runs y poner todo el texto en el primero
        if len(parrafo.runs) > 0:
            primer_run = parrafo.runs[0]

            # Guardar formato del primer run
            formato_base = {
                'bold': primer_run.bold,
                'italic': primer_run.italic,
                'underline': primer_run.underline,
                'font_name': primer_run.font.name if primer_run.font else None,
                'font_size': primer_run.font.size if primer_run.font else None,
            }

            # Limpiar todos los runs excepto el primero
            for i in range(len(parrafo.runs) - 1, 0, -1):
                try:
                    p = parrafo._p
                    p.remove(parrafo.runs[i]._r)
                except:
                    pass

            # Poner todo el texto en el primer run
            primer_run.text = texto_nuevo

            # Restaurar formato
            if formato_base['bold'] is not None:
                primer_run.bold = formato_base['bold']
            if formato_base['italic'] is not None:
                primer_run.italic = formato_base['italic']
            if formato_base['underline'] is not None:
                primer_run.underline = formato_base['underline']

        return reemplazos

    def generar_contrato(self, ruta_plantilla, datos, ruta_salida):
        """
        Genera un contrato individual reemplazando variables.
        """
        # Copiar plantilla
        shutil.copy2(ruta_plantilla, ruta_salida)

        # Abrir y modificar
        doc = Document(ruta_salida)
        total_reemplazos = 0

        # Reemplazar en parrafos del cuerpo
        for para in doc.paragraphs:
            count = self._reemplazar_en_parrafo_robusto(para, datos)
            total_reemplazos += count

        # Reemplazar en tablas
        for tabla in doc.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    for para in celda.paragraphs:
                        count = self._reemplazar_en_parrafo_robusto(para, datos)
                        total_reemplazos += count

        # Reemplazar en encabezados
        for seccion in doc.sections:
            for para in seccion.header.paragraphs:
                count = self._reemplazar_en_parrafo_robusto(para, datos)
                total_reemplazos += count
            for para in seccion.footer.paragraphs:
                count = self._reemplazar_en_parrafo_robusto(para, datos)
                total_reemplazos += count

        doc.save(ruta_salida)

        return {
            'ruta': ruta_salida,
            'reemplazos': total_reemplazos
        }

    def generar_paquete(self, registro, contratos_seleccionados, nombre_carpeta):
        """
        Genera un paquete completo de contratos para un registro.
        Retorna lista de archivos generados.
        """
        archivos_generados = []
        carpeta_destino = os.path.join(self.output_dir, nombre_carpeta)
        os.makedirs(carpeta_destino, exist_ok=True)

        for clave in contratos_seleccionados:
            if clave not in self.CONTRATOS_DISPONIBLES:
                continue

            config = self.CONTRATOS_DISPONIBLES[clave]
            ruta_plantilla = os.path.join(self.plantillas_dir, config["archivo"])

            if not os.path.exists(ruta_plantilla):
                continue

            # Nombre del archivo de salida
            nombre_base = config["archivo"].replace(".docx", "")
            nombre_salida = f"{nombre_base}_{nombre_carpeta}.docx"
            ruta_salida = os.path.join(carpeta_destino, nombre_salida)

            try:
                resultado = self.generar_contrato(ruta_plantilla, registro, ruta_salida)
                archivos_generados.append({
                    'ruta': ruta_salida,
                    'reemplazos': resultado['reemplazos'],
                    'nombre': config['nombre']
                })
            except Exception as e:
                archivos_generados.append({
                    'ruta': ruta_salida,
                    'error': str(e),
                    'nombre': config['nombre']
                })

        return archivos_generados

    def generar_todos(self, ruta_excel, contratos_seleccionados, columna_id="NOMBRE"):
        """
        Genera contratos para todos los registros del Excel.
        Retorna resumen detallado de generacion.
        """
        headers, registros = self.leer_excel(ruta_excel)

        resultados = {
            "total_registros": len(registros),
            "generados": 0,
            "errores": [],
            "carpetas": [],
            "detalle": []
        }

        for idx, registro in enumerate(registros, 1):
            # Crear nombre de carpeta basado en ID o indice
            nombre_id = registro.get(columna_id, f"registro_{idx}")
            nombre_carpeta = f"{idx:03d}_{self._sanitizar_nombre(nombre_id)}"

            try:
                archivos = self.generar_paquete(
                    registro,
                    contratos_seleccionados,
                    nombre_carpeta
                )

                exitosos = [a for a in archivos if 'error' not in a]
                fallidos = [a for a in archivos if 'error' in a]

                resultados["generados"] += 1
                resultados["carpetas"].append({
                    "carpeta": nombre_carpeta,
                    "archivos": [a['ruta'] for a in exitosos],
                    "total_archivos": len(archivos),
                    "exitosos": len(exitosos),
                    "fallidos": len(fallidos)
                })

                # Detalle por archivo
                for a in archivos:
                    resultados["detalle"].append({
                        "carpeta": nombre_carpeta,
                        "contrato": a['nombre'],
                        "ruta": a['ruta'],
                        "estado": "OK" if 'error' not in a else "ERROR",
                        "reemplazos": a.get('reemplazos', 0),
                        "error": a.get('error', None)
                    })

            except Exception as e:
                resultados["errores"].append({
                    "registro": idx,
                    "nombre": nombre_id,
                    "error": str(e)
                })

        return resultados

    def _sanitizar_nombre(self, nombre):
        """Limpia un nombre para usarlo como nombre de carpeta/archivo."""
        nombre = str(nombre).strip()
        invalidos = r'<>:"/\|?*'
        for char in invalidos:
            nombre = nombre.replace(char, '_')
        return nombre[:50]

    def obtener_contratos_disponibles(self):
        """Retorna lista de contratos disponibles con informacion."""
        disponibles = []
        for clave, config in self.CONTRATOS_DISPONIBLES.items():
            ruta = os.path.join(self.plantillas_dir, config["archivo"])
            existe = os.path.exists(ruta)
            variables = []
            if existe:
                try:
                    variables = self.detectar_variables(ruta)
                except:
                    pass

            disponibles.append({
                "clave": clave,
                "nombre": config["nombre"],
                "descripcion": config["descripcion"],
                "archivo": config["archivo"],
                "existe": existe,
                "variables": variables
            })
        return disponibles

    def obtener_columnas_excel(self, ruta_excel):
        """Retorna lista de columnas disponibles en el Excel."""
        headers, _ = self.leer_excel(ruta_excel)
        return [h for h in headers if h]


if __name__ == "__main__":
    # Prueba rapida del motor
    engine = ContractEngine()
    print("Contratos disponibles:")
    for c in engine.obtener_contratos_disponibles():
        estado = "OK" if c["existe"] else "FALTA"
        print(f"  [{estado}] {c['nombre']} ({c['archivo']})")
        if c["variables"]:
            print(f"     Variables: {', '.join(c['variables'])}")
