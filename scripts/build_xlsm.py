# -*- coding: utf-8 -*-
"""
Construye Planificador_vacaciones_2027.xlsm a partir del modelo de datos de la
Excel original:

  1. Calendario : mapa anual con bloques mensuales, leyenda y botones.
  2. Usuarios   : personas, letras y colores.
  3. Reservas   : usuario, fecha inicio, fecha fin (se dan por confirmadas).

Inyecta el codigo VBA de vba/ModCalendario.bas y vba/ThisWorkbook.txt,
ejecuta las comprobaciones (incluida una de solapamiento) y guarda el .xlsm.

Requiere Microsoft Excel instalado. Activa temporalmente "Acceso al proyecto
VBA" (AccessVBOM) en el registro y lo restaura al terminar.
"""
import datetime
import os
import re
import time
import winreg

import win32com.client as win32
from win32com.client.dynamic import Dispatch as DynamicDispatch

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSM = os.path.join(ROOT, "Planificador_vacaciones_2027.xlsm")
VBA_DIR = os.path.join(ROOT, "vba")
PREVIEW_DIR = os.path.join(os.environ.get("TEMP", ROOT), "previas_calendario")

EXCEL_SECURITY_KEY = r"Software\Microsoft\Office\16.0\Excel\Security"

# ---------------------------------------------------------------------------
# paleta
# ---------------------------------------------------------------------------
def ole_rgb(r, g, b):
    return r | (g << 8) | (b << 16)

AZUL_OSCURO = ole_rgb(31, 56, 100)
AZUL_MEDIO = ole_rgb(47, 87, 152)
GRIS_TEXTO = ole_rgb(64, 64, 64)
AMARILLO = ole_rgb(255, 242, 204)
BORDE_GRIS = ole_rgb(191, 191, 191)

USUARIOS = [
    ("U1", "LUIS", "L", "5B9BD5"),
    ("U2", "FERNANDO", "F", "70AD47"),
    ("U3", "ÓSCAR", "O", "ED7D31"),
    ("U4", "ROBERTO", "R", "8064A2"),
]

# festivos precargados (revisar/anadir segun convenio y comunidad autonoma)
FESTIVOS_2027 = [
    (datetime.date(2027, 1, 1), "Año Nuevo", "Nacional"),
    (datetime.date(2027, 1, 6), "Epifanía del Señor", "Nacional"),
    (datetime.date(2027, 3, 25), "Jueves Santo", "Autonómico (habitual)"),
    (datetime.date(2027, 3, 26), "Viernes Santo", "Nacional"),
    (datetime.date(2027, 3, 29), "Lunes de Pascua", "Autonómico (habitual)"),
    (datetime.date(2027, 5, 1), "Fiesta del Trabajo", "Nacional"),
    (datetime.date(2027, 8, 15), "Asunción de la Virgen", "Nacional"),
    (datetime.date(2027, 10, 12), "Fiesta Nacional de España", "Nacional"),
    (datetime.date(2027, 11, 1), "Todos los Santos", "Nacional"),
    (datetime.date(2027, 12, 6), "Día de la Constitución", "Nacional"),
    (datetime.date(2027, 12, 8), "Inmaculada Concepción", "Nacional"),
    (datetime.date(2027, 12, 25), "Natividad del Señor", "Nacional"),
]

COLOR_FESTIVO = ole_rgb(248, 210, 210)
COLOR_FINDE = ole_rgb(235, 235, 240)
ROJO_OSCURO = ole_rgb(192, 0, 0)

# ---------------------------------------------------------------------------
# registro: acceso al proyecto VBA
# ---------------------------------------------------------------------------
def set_access_vbom(value):
    key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, EXCEL_SECURITY_KEY)
    winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, value)
    winreg.CloseKey(key)


def load_vba(name):
    with open(os.path.join(VBA_DIR, name), encoding="utf-8") as f:
        lines = f.read().splitlines()
    # las lineas "Attribute VB_Name" solo valen en ficheros .bas exportados
    return "\n".join(l for l in lines if not l.lstrip().startswith("Attribute "))


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def rng(ws, addr):
    return ws.Range(addr)


def serial_excel(fecha):
    """Serial de Excel (dias desde 1899-12-30) para escribir fechas sin
    conversiones de zona horaria."""
    return (fecha - datetime.date(1899, 12, 30)).days


# ---------------------------------------------------------------------------
# hoja Calendario (parte estatica; el VBA pinta los 12 meses)
# ---------------------------------------------------------------------------
def preparar_calendario(excel, ws):
    # anchos de columna: 7 de dias + separador, tres bloques
    for c in range(1, 25):
        letra = col_letter(c)
        if c in (8, 16):
            width = 2.2
        elif c == 24:
            width = 2.0
        else:
            width = 5.6
        rng(ws, f"{letra}:{letra}").ColumnWidth = width

    # titulo (fila 1) -- el VBA lo reescribe con el anio
    rng(ws, "A1:W1").Merge()
    rng(ws, "A1:W1").Interior.Color = AZUL_OSCURO
    rng(ws, "A1").Value = "CALENDARIO ANUAL DE VACACIONES  ·  2027"
    rng(ws, "A1").Font.Name = "Calibri"
    rng(ws, "A1").Font.Size = 18
    rng(ws, "A1").Font.Bold = True
    rng(ws, "A1").Font.Color = 0xFFFFFF
    rng(ws, "A1").HorizontalAlignment = -4108   # xlCenter
    rng(ws, "A1").VerticalAlignment = -4108
    rng(ws, "1:1").RowHeight = 34

    # fila 2: anio editable + botones
    rng(ws, "2:2").RowHeight = 24
    rng(ws, "A2").Value = "Año:"
    rng(ws, "A2").Font.Bold = True
    rng(ws, "A2").Font.Color = AZUL_OSCURO
    rng(ws, "B2").Value = 2027
    rng(ws, "B2").NumberFormat = "0"
    rng(ws, "B2").Font.Bold = True
    rng(ws, "B2").Interior.Color = AMARILLO
    rng(ws, "B2").HorizontalAlignment = -4108
    rng(ws, "B2:B2").Borders.LineStyle = 1
    rng(ws, "B2:B2").Borders.Color = ole_rgb(191, 142, 0)
    rng(ws, "B2:B2").Borders.Weight = 2

    # botones: posicion fija y comprobada para que no se solapen entre ellos
    top = rng(ws, "D2").Top + 2
    alto = rng(ws, "D2").Height - 4
    limite = rng(ws, "W2").Left + rng(ws, "W2").Width - 6
    x = rng(ws, "D2").Left + 2
    for ancho, texto, macro, color in (
        (155, "Actualizar calendario", "ActualizarCalendario", AZUL_MEDIO),
        (125, "Imprimir año", "ImprimirAnio", ole_rgb(112, 173, 71)),
        (135, "Imprimir mes…", "ImprimirMes", ole_rgb(237, 125, 49)),
    ):
        crear_boton(excel, ws, x, top, alto, ancho, texto, macro, color)
        print(f"  botón '{texto}': left={x:.0f} fin={x + ancho:.0f} "
              f"(límite: {limite:.0f})")
        assert x + ancho <= limite, f"el botón '{texto}' se sale del ancho útil"
        x += ancho + 10

    # fila separadora entre la leyenda y los bloques de mes
    rng(ws, "4:4").RowHeight = 8

    rng(ws, "3:3").RowHeight = 24


def crear_boton(excel, ws, izquierda, arriba, alto, ancho, texto, macro, color):
    """Boton con la macro asignada. Intenta boton de formulario y, si falla,
    una forma redondeada con texto."""
    # 1) boton de formulario (tiene Caption y OnAction directos)
    try:
        btn = ws.Buttons().Add(izquierda, arriba, ancho, alto)
        btn.Caption = texto
        btn.OnAction = macro
        btn.Font.Size = 9
        btn.Font.Bold = True
        btn.Placement = 3          # xlFreeFloating
        btn.PrintObject = False
        return btn
    except Exception as e:
        print("  (boton de formulario falló, se usa forma:", e, ")")

    # 2) forma redondeada con texto y OnAction
    shp = ws.Shapes.AddShape(5, izquierda, arriba, ancho, alto)  # msoShapeRoundedRectangle
    try:
        shp.TextFrame2.TextRange.Text = texto
        shp.TextFrame2.TextRange.Font.Size = 9
        shp.TextFrame2.TextRange.Font.Bold = -1
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2  # centrado
        shp.TextFrame2.VerticalAnchor = 3                       # centrado
    except Exception as e:
        print("  (no se pudo poner texto al boton:", e, ")")
    try:
        shp.Fill.ForeColor.RGB = color
        shp.Line.ForeColor.RGB = color
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0xFFFFFF
    except Exception:
        pass
    shp.OnAction = macro
    try:
        shp.Placement = 3
        shp.PrintObject = False
    except Exception:
        pass
    return shp


# ---------------------------------------------------------------------------
# hoja Usuarios
# ---------------------------------------------------------------------------
def preparar_usuarios(ws):
    rng(ws, "A1:F1").Merge()
    rng(ws, "A1").Value = "GESTIÓN DE USUARIOS  ·  VACACIONES 2027"
    rng(ws, "A1:F1").Interior.Color = AZUL_OSCURO
    rng(ws, "A1").Font.Name = "Calibri"
    rng(ws, "A1").Font.Size = 14
    rng(ws, "A1").Font.Bold = True
    rng(ws, "A1").Font.Color = 0xFFFFFF
    rng(ws, "A1").HorizontalAlignment = -4108
    rng(ws, "1:1").RowHeight = 28

    rng(ws, "A2:F2").Merge()
    rng(ws, "A2").Value = ("Edita los nombres, las letras y los colores de las personas. "
                           "El color es un código hexadecimal RGB sin # (por ejemplo, 5B9BD5). "
                           "Tras cualquier cambio, pulsa «Actualizar calendario».")
    rng(ws, "A2").Font.Size = 9
    rng(ws, "A2").Font.Italic = True
    rng(ws, "A2").Font.Color = GRIS_TEXTO
    rng(ws, "A2").WrapText = True
    rng(ws, "2:2").RowHeight = 30

    cabeceras = ["ID", "Usuario", "Letra", "Color", "Días reservados", "Notas"]
    for i, txt in enumerate(cabeceras, start=1):
        c = rng(ws, f"{col_letter(i)}3")
        c.Value = txt
        c.Font.Bold = True
        c.Font.Color = 0xFFFFFF
        c.Interior.Color = AZUL_MEDIO
        c.HorizontalAlignment = -4108

    for fila, (uid, nombre, letra, color_hex) in enumerate(USUARIOS, start=4):
        rng(ws, f"A{fila}").Value = uid
        rng(ws, f"B{fila}").Value = nombre
        rng(ws, f"C{fila}").Value = letra
        rng(ws, f"C{fila}").HorizontalAlignment = -4108
        rng(ws, f"D{fila}").Value = color_hex
        rng(ws, f"D{fila}").HorizontalAlignment = -4108
        rng(ws, f"E{fila}").Value = f'=IF($B{fila}="","",SUMIFS(Reservas!$D:$D,Reservas!$A:$A,$B{fila}))'
        rng(ws, f"E{fila}").HorizontalAlignment = -4108

    rng(ws, "A3:F7").Borders.LineStyle = 1
    rng(ws, "A3:F7").Borders.Color = BORDE_GRIS
    rng(ws, "A3:F7").Borders.Weight = 2

    for col, width in (("A", 8), ("B", 18), ("C", 8), ("D", 12), ("E", 16), ("F", 42)):
        rng(ws, f"{col}:{col}").ColumnWidth = width

    rng(ws, "A10").Value = "Cómo funciona"
    rng(ws, "A10").Font.Bold = True
    rng(ws, "A10").Font.Color = AZUL_OSCURO
    rng(ws, "A11:F11").Merge()
    rng(ws, "A11").Value = ("Cada día reservado se pinta en el calendario con el color de la persona "
                            "y su letra. Si varias personas coinciden el mismo día, la celda usa un "
                            "color mezcla y cada letra conserva su color.")
    rng(ws, "A11").Font.Size = 9
    rng(ws, "A11").WrapText = True
    rng(ws, "11:11").RowHeight = 28


# ---------------------------------------------------------------------------
# hoja Reservas (tercera pestaña)
# ---------------------------------------------------------------------------
def preparar_reservas(excel, ws):
    rng(ws, "A1:E1").Merge()
    rng(ws, "A1").Value = "RESERVAS DE VACACIONES  ·  2027"
    rng(ws, "A1:E1").Interior.Color = AZUL_OSCURO
    rng(ws, "A1").Font.Name = "Calibri"
    rng(ws, "A1").Font.Size = 14
    rng(ws, "A1").Font.Bold = True
    rng(ws, "A1").Font.Color = 0xFFFFFF
    rng(ws, "A1").HorizontalAlignment = -4108
    rng(ws, "1:1").RowHeight = 28

    rng(ws, "A2:E2").Merge()
    rng(ws, "A2").Value = ("Escribe el usuario, la fecha de inicio y la fecha de fin: la reserva queda "
                           "confirmada automáticamente. Pulsa «Actualizar calendario» (o vuelve a abrir "
                           "el archivo) para verla pintada en el mapa.")
    rng(ws, "A2").Font.Size = 9
    rng(ws, "A2").Font.Italic = True
    rng(ws, "A2").Font.Color = GRIS_TEXTO
    rng(ws, "A2").WrapText = True
    rng(ws, "2:2").RowHeight = 30

    # boton para refrescar el mapa sin cambiar de pestana
    rng(ws, "3:3").RowHeight = 26
    crear_boton(excel, ws, rng(ws, "A3").Left + 2, rng(ws, "A3").Top + 2,
                rng(ws, "A3").Height - 4, 155,
                "Actualizar calendario", "ActualizarCalendario", AZUL_MEDIO)

    cabeceras = ["Usuario", "Fecha inicio", "Fecha fin", "Días", "Notas"]
    for i, txt in enumerate(cabeceras, start=1):
        c = rng(ws, f"{col_letter(i)}4")
        c.Value = txt
        c.Font.Bold = True
        c.Font.Color = 0xFFFFFF
        c.Interior.Color = AZUL_MEDIO
        c.HorizontalAlignment = -4108

    # reserva de ejemplo (la que ya traia la Excel original)
    rng(ws, "A5").Value = "FERNANDO"
    rng(ws, "B5").Value = serial_excel(datetime.date(2027, 1, 4))
    rng(ws, "C5").Value = serial_excel(datetime.date(2027, 1, 4))
    rng(ws, "E5").Value = "Ejemplo: puedes borrarlo o editarlo"

    # dias calculados + formato de fecha hasta la fila 204
    rng(ws, "D5").Value = '=IF(OR($A5="",$B5="",$C5=""),"",$C5-$B5+1)'
    rng(ws, "D5:D204").FillDown()
    rng(ws, "D5:D204").HorizontalAlignment = -4108
    rng(ws, "B5:C204").NumberFormat = "dd/mm/aaaa"

    # desplegable con los usuarios de la pestana Usuarios
    dv = rng(ws, "A5:A204").Validation
    dv.Add(3, 1, 1, "=Usuarios!$B$4:$B$11")
    dv.IgnoreBlank = True
    try:
        dv.InCellDropdown = True
    except Exception:
        pass

    rng(ws, "A4:E204").Borders.LineStyle = 1
    rng(ws, "A4:E204").Borders.Color = BORDE_GRIS
    rng(ws, "A4:E204").Borders.Weight = 2

    for col, width in (("A", 18), ("B", 14), ("C", 14), ("D", 8), ("E", 42)):
        rng(ws, f"{col}:{col}").ColumnWidth = width


# ---------------------------------------------------------------------------
# hoja Festivos
# ---------------------------------------------------------------------------
def preparar_festivos(ws):
    rng(ws, "A1:C1").Merge()
    rng(ws, "A1").Value = "FESTIVOS  ·  2027"
    rng(ws, "A1:C1").Interior.Color = AZUL_OSCURO
    rng(ws, "A1").Font.Name = "Calibri"
    rng(ws, "A1").Font.Size = 14
    rng(ws, "A1").Font.Bold = True
    rng(ws, "A1").Font.Color = 0xFFFFFF
    rng(ws, "A1").HorizontalAlignment = -4108
    rng(ws, "1:1").RowHeight = 28

    rng(ws, "A2:C2").Merge()
    rng(ws, "A2").Value = ("Los días que aparezcan aquí se pintan en rojo claro en el calendario "
                           "(y su número de día sale en rojo). Aquí van los festivos nacionales de 2027; "
                           "revísalos y añade o quita los autonómicos y locales de vuestra zona. "
                           "Pulsa «Actualizar calendario» tras cambiarlos.")
    rng(ws, "A2").Font.Size = 9
    rng(ws, "A2").Font.Italic = True
    rng(ws, "A2").Font.Color = GRIS_TEXTO
    rng(ws, "A2").WrapText = True
    rng(ws, "2:2").RowHeight = 42

    for i, txt in enumerate(["Fecha", "Festivo", "Tipo"], start=1):
        c = rng(ws, f"{col_letter(i)}4")
        c.Value = txt
        c.Font.Bold = True
        c.Font.Color = 0xFFFFFF
        c.Interior.Color = AZUL_MEDIO
        c.HorizontalAlignment = -4108

    for fila, (fecha, nombre, tipo) in enumerate(FESTIVOS_2027, start=5):
        rng(ws, f"A{fila}").Value = serial_excel(fecha)
        rng(ws, f"B{fila}").Value = nombre
        rng(ws, f"C{fila}").Value = tipo

    rng(ws, "A5:A204").NumberFormat = "dd/mm/aaaa"
    rng(ws, "A4:C204").Borders.LineStyle = 1
    rng(ws, "A4:C204").Borders.Color = BORDE_GRIS
    rng(ws, "A4:C204").Borders.Weight = 2

    for col, width in (("A", 14), ("B", 32), ("C", 26)):
        rng(ws, f"{col}:{col}").ColumnWidth = width


# ---------------------------------------------------------------------------
# construccion y comprobaciones
# ---------------------------------------------------------------------------
def main():
    os.makedirs(PREVIEW_DIR, exist_ok=True)
    set_access_vbom(1)
    time.sleep(0.5)

    excel = DynamicDispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        try:
            excel.AutomationSecurity = 1
        except Exception:
            pass

        wb = excel.Workbooks.Add()
        while wb.Worksheets.Count < 4:
            wb.Worksheets.Add()
        while wb.Worksheets.Count > 4:
            wb.Worksheets(wb.Worksheets.Count).Delete()
        wsC = wb.Worksheets(1)
        wsU = wb.Worksheets(2)
        wsR = wb.Worksheets(3)
        wsF = wb.Worksheets(4)
        wsC.Name = "Calendario"
        wsU.Name = "Usuarios"
        wsR.Name = "Reservas"
        wsF.Name = "Festivos"

        preparar_calendario(excel, wsC)
        preparar_usuarios(wsU)
        preparar_reservas(excel, wsR)
        preparar_festivos(wsF)

        # las hojas de datos se imprimen ajustadas al ancho de la pagina
        for ws in (wsU, wsR, wsF):
            ws.PageSetup.Orientation = 1      # retrato
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = False   # las paginas que hagan falta

        # ---- inyeccion del codigo VBA ----
        vbproj = wb.VBProject
        mod = vbproj.VBComponents.Add(1)
        mod.Name = "ModCalendario"
        mod.CodeModule.AddFromString(load_vba("ModCalendario.bas"))
        tw = vbproj.VBComponents.Item("ThisWorkbook")
        if tw.CodeModule.CountOfLines > 0:
            tw.CodeModule.DeleteLines(1, tw.CodeModule.CountOfLines)
        tw.CodeModule.AddFromString(load_vba("ThisWorkbook.txt"))

        # ---- comprobaciones (modo silencioso: sin ventanas ni impresiones) ----
        excel.Run("SilenciosoON")
        excel.Run("ActualizarCalendario")
        aviso = rng(wsC, "X1").Value
        print("aviso tras ActualizarCalendario:", repr(aviso))

        # dia 4 de enero de 2027 -> fila 8, columna A (enero: filas 5-12)
        print("A8 (4 enero):", repr(rng(wsC, "A8").Value))
        print("B8 (5 enero):", repr(rng(wsC, "B8").Value))
        print("E7 (1 enero):", repr(rng(wsC, "E7").Value))
        print("A5 (banda enero):", repr(rng(wsC, "A5").Value))
        print("A3 (leyenda 1):", repr(rng(wsC, "A3").Value))
        print("E7 (1 enero, festivo):", rng(wsC, "E7").Interior.Color, "esperado", COLOR_FESTIVO)
        print("F7 (2 enero, finde):", rng(wsC, "F7").Interior.Color, "esperado", COLOR_FINDE)
        print("A9 (11 enero, laborable):", rng(wsC, "A9").Interior.Color)
        print("festivos leidos:", repr(rng(wsF, "B5").Value), repr(rng(wsF, "A5").Value))

        # ---- prueba de solapamiento (temporal, no se guarda) ----
        rng(wsR, "A6").Value = "LUIS"
        rng(wsR, "B6").Value = serial_excel(datetime.date(2027, 1, 4))
        rng(wsR, "C6").Value = serial_excel(datetime.date(2027, 1, 6))
        rng(wsR, "A7").Value = "ÓSCAR"
        rng(wsR, "B7").Value = serial_excel(datetime.date(2027, 1, 4))
        rng(wsR, "C7").Value = serial_excel(datetime.date(2027, 1, 5))
        rng(wsR, "A8").Value = "ROBERTO"
        rng(wsR, "B8").Value = serial_excel(datetime.date(2027, 1, 6))
        rng(wsR, "C8").Value = serial_excel(datetime.date(2027, 1, 8))
        excel.Run("ActualizarCalendario")
        print("aviso tras solapamiento:", repr(rng(wsC, "X1").Value))
        print("A8 (4 enero, 3 personas):", repr(rng(wsC, "A8").Value))
        print("B8 (5 enero, 2 personas):", repr(rng(wsC, "B8").Value))
        print("C8 (6 enero, 2 personas):", repr(rng(wsC, "C8").Value))
        print("D8 (7 enero, 1 persona):", repr(rng(wsC, "D8").Value))
        print("color A8:", rng(wsC, "A8").Interior.Color)
        print("color C8 (festivo con vacaciones):", rng(wsC, "C8").Interior.Color,
              "(no debe ser", COLOR_FESTIVO, ")")
        exportar_pdf(wsC, "solapamiento_enero.pdf")

        # ---- preparar impresion: mes y anio (sin imprimir de verdad) ----
        excel.Run("ImprimirMes", 7)
        wsI = wb.Worksheets(wb.Worksheets.Count)
        print("hoja Impresion:", repr(wsI.Name), "PrintArea:", wsI.PageSetup.PrintArea)
        print("titulo Impresion:", repr(wsI.Range("A1").Value))
        print("mes Impresion:", repr(wsI.Range("A5").Value))
        exportar_pdf(wsI, "mes_julio.pdf")
        excel.Run("ImprimirAnio")
        print("PrintArea anio:", wsC.PageSetup.PrintArea)

        # ---- limpiar la prueba de solapamiento, refrescar y guardar ----
        rng(wsR, "A6:E8").ClearContents()
        excel.Run("ActualizarCalendario")
        print("aviso final:", repr(rng(wsC, "X1").Value))
        print("A8 final:", repr(rng(wsC, "A8").Value))
        excel.Run("ImprimirAnio")   # deja el area de impresion del anio
        exportar_pdf(wsC, "anio_2027.pdf")

        # ---- comprobar que NO hay actualizacion en vivo: solo por boton ----
        rng(wsR, "A6").Value = "LUIS"
        rng(wsR, "B6").Value = serial_excel(datetime.date(2027, 2, 10))
        rng(wsR, "C6").Value = serial_excel(datetime.date(2027, 2, 10))
        print("sin boton, K8 (10 febrero):", repr(rng(wsC, "K8").Value),
              "(esperado '10\\n', sin cambios)")
        excel.Run("ActualizarCalendario")
        print("tras ActualizarCalendario, K8:", repr(rng(wsC, "K8").Value),
              "(esperado '10\\nL')")
        rng(wsR, "A6:E6").ClearContents()
        excel.Run("ActualizarCalendario")

        wb.SaveAs(XLSM, 52)  # xlOpenXMLWorkbookMacroEnabled
        print("guardado:", XLSM)
        wb.Close(False)
    finally:
        excel.Quit()
        set_access_vbom(0)
    print("BUILD OK")


def exportar_pdf(ws, nombre):
    ruta = os.path.join(PREVIEW_DIR, nombre)
    ws.ExportAsFixedFormat(0, ruta)  # xlTypePDF
    print("pdf:", ruta)


if __name__ == "__main__":
    main()
