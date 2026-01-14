import win32com.client as win32
import os
import subprocess
import time
from datetime import datetime

def limpiar_excel_fantasma():
    """Cierra cualquier instancia de Excel que haya quedado colgada en segundo plano."""
    try:
        subprocess.run(["taskkill", "/f", "/im", "excel.exe"], capture_output=True)
        print("Limpiando procesos previos de Excel...")
    except Exception:
        pass

def actualizar_y_exportar_completo():
    carpeta_destino = r'C:\Users\nicol\Documents\REPORTE' 
    ruta_origen = r'C:\Users\nicol\Desktop\SCRIPT PYTHON\BASE INFORME.xlsx'
    
    fecha_hoy = datetime.now().strftime("%d-%m-%Y")
    nombre_archivo = f"Reporte Abastecimiento {fecha_hoy}.xlsx"
    ruta_destino = os.path.join(carpeta_destino, nombre_archivo)
    
    hojas_objetivo = ["TOP VTA (2)", "RESUMEN SKU", "STOCK INMOVIL", "RESUMEN CATEGORIA", "RESUMEN MACROCAT"]

    limpiar_excel_fantasma()
    time.sleep(1)

    excel = win32.Dispatch('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False 

    try:
        print(f"Abriendo archivo original...")
        wb_origen = excel.Workbooks.Open(ruta_origen)
        
        print("Actualizando datos (Tablas Dinámicas y Conexiones)...")
        wb_origen.RefreshAll()

        excel.CalculateUntilAsyncQueriesDone()
        print("Actualización completa.")

        hojas_en_archivo = [sh.Name for sh in wb_origen.Sheets]
        for h in hojas_objetivo:
            if h not in hojas_en_archivo:
                print(f"❌ ERROR: La hoja '{h}' no existe en el Excel.")
                print(f"Hojas disponibles: {hojas_en_archivo}")
                return

        print(f"Copiando hojas a nuevo libro...")

        wb_origen.Sheets(hojas_objetivo).Copy()
        wb_destino = excel.ActiveWorkbook
        
        if os.path.exists(ruta_destino):
            os.remove(ruta_destino)
            
        wb_destino.SaveAs(ruta_destino)
        wb_destino.Close()
        
        print(f"Archivo generado en: {ruta_destino}")

    except Exception as e:
        print(f"Ocurrió un error inesperado: {e}")

    finally:
        try:
            wb_origen.Close(SaveChanges=False)
        except:
            pass
        excel.Quit()
        del excel
        print("Proceso finalizado y Excel cerrado.")

if __name__ == "__main__":
    actualizar_y_exportar_completo()