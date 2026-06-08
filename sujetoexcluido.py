import os
import json
import pandas as pd

# --- CONFIGURACIÓN ---
RUTA_CARPETA = r"C:\Users\Mar20\OneDrive\Escritorio\fse"
ARCHIVO_EXCEL = "Reporte_Sujeto_Excluido.xlsx"

def leer_json_robusto(ruta_archivo):
    """Prueba diferentes codificaciones para evitar errores de lectura."""
    codificaciones = ["utf-8-sig", "latin-1", "cp1252"]
    for enc in codificaciones:
        try:
            with open(ruta_archivo, 'r', encoding=enc) as f:
                return json.load(f)
        except (UnicodeDecodeError, json.JSONDecodeError):
            continue
    return None

def generar_reporte_excluidos():
    if not os.path.exists(RUTA_CARPETA):
        print(f"❌ La ruta {RUTA_CARPETA} no existe.")
        return

    datos_reporte = []
    correlativo = 1
    
    archivos = [f for f in os.listdir(RUTA_CARPETA) if f.lower().endswith(".json")]
    
    for nombre_archivo in archivos:
        ruta_completa = os.path.join(RUTA_CARPETA, nombre_archivo)
        data = leer_json_robusto(ruta_completa)
        
        # Validar que sea Sujeto Excluido (Tipo 14)
        if data and data.get("identificacion", {}).get("tipoDte") == "14":
            try:
                ident = data.get("identificacion", {})
                # Acceso directo al nodo sujetoExcluido en la raíz del JSON
                sujeto = data.get("sujetoExcluido", {})
                resumen = data.get("resumen", {})
                
                # Extracción de campos según tu estructura
                nombre_persona = sujeto.get("nombre", "No encontrado")
                dui_persona = sujeto.get("numDocumento") or sujeto.get("nit") or "N/A"
                
                fila = {
                    "NO": correlativo,
                    "FECHA": ident.get("fecEmi"),
                    "NOMBRE": nombre_persona,
                    "COD GENERACIÓN": ident.get("codigoGeneracion"),
                    "DUI": dui_persona,
                    "SUBTOTAL": resumen.get("totalCompra", 0),
                    "RETENCIÓN RENTA": resumen.get("reteRenta", 0),
                    "TOTAL A PAGAR": resumen.get("totalPagar", 0)
                }
                
                datos_reporte.append(fila)
                print(f"✅ {correlativo} - Procesado: {fila['NOMBRE']}")
                correlativo += 1
                
            except Exception as e:
                print(f"⚠️ Error en archivo {nombre_archivo}: {e}")

    if datos_reporte:
        df = pd.DataFrame(datos_reporte)
        columnas = ["NO", "FECHA", "NOMBRE", "COD GENERACIÓN", "DUI", "SUBTOTAL", "RETENCIÓN RENTA", "TOTAL A PAGAR"]
        df = df[columnas]
        df.to_excel(ARCHIVO_EXCEL, index=False)
        print(f"\n✨ Reporte generado con éxito: {ARCHIVO_EXCEL}")
    else:
        print("ℹ️ No se encontraron archivos con el nodo 'sujetoExcluido'.")

if __name__ == "__main__":
    generar_reporte_excluidos()