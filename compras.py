import os
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from var import ruta  # <--- Importas 'ruta'

# ──────────────────────────────────────────────
# CONFIGURACIÓN
# ──────────────────────────────────────────────
OUTPUT_FILE = "compras_abril.xlsx"

# Encabezados exactos según tu requerimiento
HEADERS = [
    "NO", "FECHA", "NOMBRE", "CODIGO DE GENERACIÓN", 
    "NIT", "NRC", "MONTO GRAVADO", "CONTRANS", 
    "FOVIAL", "IVA", "TOTAL IVA INCLUIDO"
]

# ──────────────────────────────────────────────
# EXTRACCIÓN DE DATOS
# ──────────────────────────────────────────────

def obtener_tributo(tributos, codigo_buscado):
    """Busca un impuesto específico por su código de Hacienda"""
    if not tributos:
        return 0.0
    for t in tributos:
        if t.get("codigo") == codigo_buscado:
            return round(float(t.get("valor", 0)), 2)
    return 0.0

def procesar_dte(data, correlativo):
    ident = data.get("identificacion", {})
    # En compras, el emisor es tu proveedor, pero el esquema DTE lo identifica así:
    emisor = data.get("emisor", {})
    resumen = data.get("resumen", {})
    tributos = resumen.get("tributos", [])

    return {
        "NO": correlativo,
        "FECHA": ident.get("fecEmi", ""),
        "NOMBRE": emisor.get("nombre", "Desconocido"),
        "CODIGO DE GENERACIÓN": ident.get("codigoGeneracion", ""),
        "NIT": emisor.get("nit", "N/A"),
        "NRC": emisor.get("nrc", "N/A"),
        "MONTO GRAVADO": round(float(resumen.get("totalGravada", 0) or 0), 2),
        "CONTRANS": obtener_tributo(tributos, "44"),
        "FOVIAL": obtener_tributo(tributos, "43"),
        "IVA": obtener_tributo(tributos, "20"),
        "TOTAL IVA INCLUIDO": round(float(resumen.get("totalPagar", 0) or 0), 2)
    }

# ──────────────────────────────────────────────
# GENERACIÓN DE EXCEL
# ──────────────────────────────────────────────
def generar_reporte():
    # CAMBIO: Usamos 'ruta' que es el nombre que viene de var.py
    if not os.path.exists(ruta):
        print(f"❌ Error: La ruta definida en var.py no existe: {ruta}")
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte Facturación"

    # Estética de encabezados
    header_fill = PatternFill("solid", fgColor="002060") 
    header_font = Font(color="FFFFFF", bold=True)

    ws.append(HEADERS)
    for col_idx, _ in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
# ... (parte anterior de los encabezados y estilos)

    correlativo = 1
    try:
        archivos = [f for f in os.listdir(ruta) if f.endswith(".json")]
    except Exception as e:
        print(f"❌ Error al leer la carpeta: {e}")
        return

    if not archivos:
        print(f"⚠️ No se encontraron archivos JSON en: {ruta}")
        return

    for nombre_archivo in archivos:
        ruta_completa = os.path.join(ruta, nombre_archivo)
        data = None
        # Lista de codificaciones para DTEs de El Salvador
        codificaciones = ["utf-8-sig", "latin-1", "cp1252"]
        
        # Bucle de reintento de lectura
        for encoding_test in codificaciones:
            try:
                with open(ruta_completa, "r", encoding=encoding_test) as f:
                    data = json.load(f)
                break  # Éxito: salimos del bucle de codificaciones
            except (UnicodeDecodeError, json.JSONDecodeError):
                continue

        if data is None:
            print(f"❌ No se pudo decodificar {nombre_archivo} (formato desconocido)")
            continue

        # Procesamiento de los datos extraídos
        try:
            if "identificacion" in data:
                fila_datos = procesar_dte(data, correlativo)
                ws.append([fila_datos.get(h) for h in HEADERS])
                
                # Aplicamos formato moneda a las columnas de dinero (7 a 11)
                for col_idx in range(7, 12):
                    ws.cell(row=ws.max_row, column=col_idx).number_format = '"$"#,##0.00'
                
                print(f"✅ {correlativo}: {nombre_archivo} procesado.")
                correlativo += 1
        except Exception as e:
            print(f"❌ Error en la estructura de datos de {nombre_archivo}: {e}")

    # Al finalizar el bucle for:
    wb.save(OUTPUT_FILE)
    print(f"\n✨ ¡Éxito! Reporte generado: {OUTPUT_FILE}")
    
if __name__ == "__main__":
    generar_reporte()