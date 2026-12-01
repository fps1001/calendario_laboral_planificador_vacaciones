# Genera una PDF de previsualizacion de la impresion de UN mes (julio)
# abriendo el .xlsm ya guardado. No guarda cambios: el archivo conserva el
# area de impresion del anio completo.
import os
import time

from win32com.client.dynamic import Dispatch as DynamicDispatch

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSM = os.path.join(ROOT, "Planificador_vacaciones_2027.xlsm")
PREVIEW_DIR = os.path.join(os.environ.get("TEMP", "."), "previas_calendario")

excel = DynamicDispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
try:
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass
    wb = excel.Workbooks.Open(XLSM)
    excel.Run("SilenciosoON")
    excel.Run("ImprimirMes", 7)      # prepara la hoja "Impresión" con julio
    ws = wb.Worksheets(wb.Worksheets.Count)
    print("hoja:", repr(ws.Name), "PrintArea:", ws.PageSetup.PrintArea)
    ruta = os.path.join(PREVIEW_DIR, "mes_julio.pdf")
    ws.ExportAsFixedFormat(0, ruta)
    print("pdf:", ruta)
    wb.Close(False)
finally:
    excel.Quit()
print("PREVISUALIZACION OK")
