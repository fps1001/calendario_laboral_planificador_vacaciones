# Exporta a PDF las pestañas de datos (Usuarios, Reservas, Festivos) para
# revisar visualmente su maquetacion.
import os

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
    for nombre in ("Usuarios", "Reservas", "Festivos"):
        ws = wb.Worksheets(nombre)
        ruta = os.path.join(PREVIEW_DIR, f"hoja_{nombre.lower()}.pdf")
        ws.ExportAsFixedFormat(0, ruta)
        print("pdf:", ruta)
    wb.Close(False)
finally:
    excel.Quit()
print("HOJAS OK")
