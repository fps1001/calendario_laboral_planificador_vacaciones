Attribute VB_Name = "ModCalendario"
Option Explicit

' ============================================================================
'  PLANIFICADOR DE VACACIONES - CALENDARIO ANUAL
'
'  ActualizarCalendario : reconstruye y pinta el mapa anual con las reservas
'  ImprimirAnio         : imprime el calendario completo en una pagina
'  ImprimirMes          : imprime un solo mes (pregunta cual)
'
'  La hoja "Calendario" tiene 12 bloques mensuales de 7 columnas (L a D)
'  con 6 filas de semanas. Cada celda de dia muestra el numero de dia y las
'  letras de las personas que tienen vacaciones ese dia, con el color de
'  cada uno. Si coinciden varias personas, la celda se rellena con un color
'  mezcla de los suyos y las letras conservan el color de cada persona.
'  Los festivos (pestaña "Festivos") se pintan en rojo claro y los fines de
'  semana en gris azulado; si hay vacaciones, manda su color y el numero de
'  dia del festivo se muestra en rojo.
' ============================================================================

' --- geometria de la hoja "Calendario" ---
Private Const FILA_INICIO As Long = 5       ' primera fila de bloques de mes
Private Const FILAS_BLOQUE As Long = 10     ' filas que ocupa cada fila de meses
Private Const FILAS_SEMANAS As Long = 6     ' semanas mostradas por mes
Private Const COLS_BLOQUE As Long = 8       ' 7 dias + 1 columna separadora
Private Const MESES_POR_FILA As Long = 3
Private Const FILA_TITULO As Long = 1
Private Const FILA_LEYENDA As Long = 3

' Rango de impresion de cada mes (lo rellena ActualizarCalendario)
Public arrMeses(1 To 12) As String

' Si es True, los avisos se escriben en la celda X1 de "Calendario" en lugar
' de mostrar ventanas, y las impresiones se preparan pero no se envian.
' Sirve para automatizar las comprobaciones sin molestar al usuario.
Public gSilencioso As Boolean

Public Sub SilenciosoON()
    gSilencioso = True
End Sub

Public Sub SilenciosoOFF()
    gSilencioso = False
End Sub

Private Sub Avisar(ByVal msg As String)
    If gSilencioso Then
        ThisWorkbook.Worksheets("Calendario").Range("X1").Value = msg
    Else
        MsgBox msg, vbExclamation
    End If
End Sub

' ============================================================================
'  PRINCIPAL: reconstruye y pinta todo el calendario
' ============================================================================
Public Sub ActualizarCalendario()
    Dim wsC As Worksheet
    Dim anio As Long, numU As Long, m As Long
    Dim nombres() As String, letras() As String, colores() As Long
    Dim totales() As Long
    Dim porFecha As Object, festivos As Object
    Dim fila0 As Long, col0 As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Set wsC = ThisWorkbook.Worksheets("Calendario")

    ' --- anio del calendario (celda B2) ---
    If IsNumeric(wsC.Range("B2").Value) Then
        anio = CLng(wsC.Range("B2").Value)
    Else
        anio = Year(Date)
    End If
    If anio < 1900 Or anio > 9999 Then anio = Year(Date)
    wsC.Range("B2").Value = anio

    ' --- datos de usuarios y reservas ---
    numU = LeerUsuarios(nombres, letras, colores)
    If numU = 0 Then
        Avisar "No hay ningún usuario definido en la pestaña 'Usuarios'."
        GoTo Salida
    End If
    Set porFecha = LeerReservas(anio, nombres, numU)
    Set festivos = LeerFestivos()
    CalcularTotales porFecha, numU, totales

    ' --- limpiar zona del calendario y la leyenda ---
    wsC.Range(wsC.Cells(FILA_INICIO, 1), wsC.Cells(FILA_INICIO + 4 * FILAS_BLOQUE, 23)).UnMerge
    wsC.Range(wsC.Cells(FILA_INICIO, 1), wsC.Cells(FILA_INICIO + 4 * FILAS_BLOQUE, 23)).Clear
    wsC.Range(wsC.Cells(FILA_LEYENDA, 1), wsC.Cells(FILA_LEYENDA, 23)).UnMerge
    wsC.Range(wsC.Cells(FILA_LEYENDA, 1), wsC.Cells(FILA_LEYENDA, 23)).Clear

    ' --- titulo ---
    With wsC.Range("A1")
        .Value = "CALENDARIO ANUAL DE VACACIONES  ·  " & anio
        .Font.Name = "Calibri"
        .Font.Size = 18
        .Font.Bold = True
        .Font.Color = vbWhite
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsC.Range("A1:W1").Interior.Color = RGB(31, 56, 100)
    wsC.Rows(FILA_TITULO).RowHeight = 34

    ' --- leyenda con las personas y sus dias totales ---
    PintarLeyenda wsC, nombres, letras, colores, numU, totales

    ' --- los 12 bloques de mes ---
    For m = 1 To 12
        fila0 = FILA_INICIO + ((m - 1) \ MESES_POR_FILA) * FILAS_BLOQUE
        col0 = 1 + ((m - 1) Mod MESES_POR_FILA) * COLS_BLOQUE
        PintarMes wsC, anio, m, fila0, col0, porFecha, festivos, letras, colores
        arrMeses(m) = wsC.Range(wsC.Cells(fila0, col0), _
                                wsC.Cells(fila0 + FILAS_SEMANAS + 1, col0 + 6)).Address
    Next m

    ' --- configuracion de pagina para imprimir el anio ---
    ConfigurarPaginaAnio wsC

Salida:
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    Avisar "Se ha producido un error al actualizar el calendario: " & Err.Description
End Sub

' ============================================================================
'  IMPRESION
' ============================================================================
Public Sub ImprimirAnio()
    On Error GoTo ErrHandler
    ActualizarCalendario
    ConfigurarPaginaAnio ThisWorkbook.Worksheets("Calendario")
    If Not gSilencioso Then ThisWorkbook.Worksheets("Calendario").PrintOut
    Exit Sub
ErrHandler:
    Avisar "No se ha podido imprimir: " & Err.Description
End Sub

Public Sub ImprimirMes(Optional ByVal mesPrefijado As Long = 0)
    Dim m As Long
    Dim resp As Variant
    Dim wsC As Worksheet, wsI As Worksheet
    Dim anio As Long, numU As Long
    Dim nombres() As String, letras() As String, colores() As Long
    Dim totales() As Long
    Dim porFecha As Object, festivos As Object

    m = mesPrefijado
    If m < 1 Or m > 12 Then
        If gSilencioso Then
            Avisar "ImprimirMes: hay que indicar el mes (1-12)."
            Exit Sub
        End If
        resp = Application.InputBox( _
            "Indica el mes que quieres imprimir (número del 1 al 12):", _
            "Imprimir un mes", Month(Date), Type:=1)
        ' Cancelar devuelve Boolean -> nos vamos
        If VarType(resp) = vbBoolean Then Exit Sub
        m = CLng(resp)
    End If

    If m < 1 Or m > 12 Then
        Avisar "El mes debe ser un número entre 1 y 12."
        Exit Sub
    End If

    On Error GoTo ErrHandler
    ActualizarCalendario

    Set wsC = ThisWorkbook.Worksheets("Calendario")
    anio = CLng(wsC.Range("B2").Value)
    numU = LeerUsuarios(nombres, letras, colores)
    If numU = 0 Then
        Avisar "No hay ningún usuario definido en la pestaña 'Usuarios'."
        Exit Sub
    End If
    Set porFecha = LeerReservas(anio, nombres, numU)
    Set festivos = LeerFestivos()
    CalcularTotales porFecha, numU, totales

    ' La hoja "Impresión" lleva su propia cabecera (titulo + leyenda) dentro de
    ' las 7 columnas del mes, para que la pagina impresa salga completa.
    Set wsI = HojaImpresion()
    PrepararHojaImpresion wsI, anio, m, nombres, letras, colores, numU, totales, porFecha, festivos

    If Not gSilencioso Then wsI.PrintOut
    Exit Sub

ErrHandler:
    Avisar "No se ha podido imprimir: " & Err.Description
End Sub

' Devuelve (y crea si hace falta) la hoja "Impresion" para imprimir un mes
Private Function HojaImpresion() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Impresión")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "Impresión"
    End If
    Set HojaImpresion = ws
End Function

Private Sub PrepararHojaImpresion(wsI As Worksheet, ByVal anio As Long, ByVal mes As Long, _
                                  nombres() As String, letras() As String, colores() As Long, _
                                  ByVal numU As Long, totales() As Long, porFecha As Object, _
                                  festivos As Object)
    Dim i As Long, fila As Long, col0 As Long
    Dim filasLeyenda As Long, fila0 As Long
    Dim rng As Range

    On Error Resume Next
    wsI.Cells.UnMerge
    On Error GoTo 0
    wsI.Cells.Clear

    For i = 1 To 7
        wsI.Columns(i).ColumnWidth = 12
    Next i

    ' --- titulo ---
    wsI.Range(wsI.Cells(1, 1), wsI.Cells(1, 7)).Merge
    With wsI.Range("A1")
        .Value = "CALENDARIO ANUAL DE VACACIONES  ·  " & anio
        .Interior.Color = RGB(31, 56, 100)
        .Font.Name = "Calibri"
        .Font.Size = 14
        .Font.Bold = True
        .Font.Color = vbWhite
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsI.Rows(1).RowHeight = 28

    ' --- leyenda compacta: dos personas por fila ---
    filasLeyenda = (numU + 1) \ 2
    For i = 1 To numU
        fila = 1 + ((i - 1) \ 2) + 1
        If (i - 1) Mod 2 = 0 Then col0 = 1 Else col0 = 5
        Set rng = wsI.Range(wsI.Cells(fila, col0), wsI.Cells(fila, col0 + 2))
        rng.Merge
        rng.Value = letras(i) & "  ·  " & nombres(i) & "  ( " & totales(i) & " días )"
        rng.Interior.Pattern = xlSolid
        rng.Interior.Color = TintColor(colores(i), 0.62)
        rng.HorizontalAlignment = xlCenter
        rng.VerticalAlignment = xlCenter
        rng.Font.Name = "Calibri"
        rng.Font.Size = 10
        rng.Font.Color = RGB(64, 64, 64)
        On Error Resume Next
        With wsI.Cells(fila, col0).Characters(1, Len(letras(i))).Font
            .Bold = True
            .Size = 13
            .Color = colores(i)
        End With
        On Error GoTo 0
        wsI.Rows(fila).RowHeight = 22
    Next i

    ' --- chips de festivo y fin de semana ---
    fila = 2 + filasLeyenda
    Set rng = wsI.Range(wsI.Cells(fila, 1), wsI.Cells(fila, 3))
    rng.Merge
    rng.Value = "Festivo"
    rng.Interior.Pattern = xlSolid
    rng.Interior.Color = RGB(248, 210, 210)
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Font.Name = "Calibri"
    rng.Font.Size = 10
    rng.Font.Bold = True
    rng.Font.Color = RGB(192, 0, 0)

    Set rng = wsI.Range(wsI.Cells(fila, 5), wsI.Cells(fila, 7))
    rng.Merge
    rng.Value = "Fin de semana"
    rng.Interior.Pattern = xlSolid
    rng.Interior.Color = RGB(235, 235, 240)
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Font.Name = "Calibri"
    rng.Font.Size = 10
    rng.Font.Color = RGB(89, 89, 89)
    wsI.Rows(fila).RowHeight = 20

    ' --- bloque del mes (banda, cabecera y semanas) ---
    fila0 = fila + 2
    PintarMes wsI, anio, mes, fila0, 1, porFecha, festivos, letras, colores

    ' --- configuracion de pagina ---
    With wsI.PageSetup
        .PrintArea = wsI.Range(wsI.Cells(1, 1), wsI.Cells(fila0 + FILAS_SEMANAS + 1, 7)).Address
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
        .CenterVertically = True
        .TopMargin = Application.CentimetersToPoints(1.2)
        .BottomMargin = Application.CentimetersToPoints(1.2)
        .LeftMargin = Application.CentimetersToPoints(1.2)
        .RightMargin = Application.CentimetersToPoints(1.2)
        .CenterFooter = "Página &P de &N"
    End With
End Sub

Private Sub ConfigurarPaginaAnio(wsC As Worksheet)
    Dim ultimaFila As Long
    ultimaFila = FILA_INICIO + 4 * FILAS_BLOQUE - 1
    With wsC.PageSetup
        .PrintArea = wsC.Range(wsC.Cells(1, 1), wsC.Cells(ultimaFila, 23)).Address
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
        .CenterVertically = False
        .TopMargin = Application.CentimetersToPoints(1)
        .BottomMargin = Application.CentimetersToPoints(1)
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .PrintTitleRows = "$1:$" & FILA_LEYENDA
        .CenterFooter = "Página &P de &N"
    End With
End Sub

' ============================================================================
'  LECTURA DE DATOS
' ============================================================================
Private Function LeerUsuarios(ByRef nombres() As String, ByRef letras() As String, _
                              ByRef colores() As Long) As Long
    Dim wsU As Worksheet
    Dim i As Long, n As Long, l As String

    Set wsU = ThisWorkbook.Worksheets("Usuarios")
    ReDim nombres(1 To 8)
    ReDim letras(1 To 8)
    ReDim colores(1 To 8)

    For i = 4 To 11
        If Trim$(CStr(wsU.Cells(i, 2).Value)) <> "" Then
            n = n + 1
            nombres(n) = UCase$(Trim$(CStr(wsU.Cells(i, 2).Value)))
            l = Trim$(CStr(wsU.Cells(i, 3).Value))
            If l = "" Then l = Left$(nombres(n), 1)
            letras(n) = UCase$(Left$(l, 1))
            colores(n) = HexToRGB(CStr(wsU.Cells(i, 4).Value))
            ' muestra de color en la propia tabla de usuarios
            wsU.Cells(i, 4).Interior.Pattern = xlSolid
            wsU.Cells(i, 4).Interior.Color = colores(n)
            If EsOscuro(colores(n)) Then
                wsU.Cells(i, 4).Font.Color = vbWhite
            Else
                wsU.Cells(i, 4).Font.Color = RGB(40, 40, 40)
            End If
        End If
    Next i

    LeerUsuarios = n
End Function

' Devuelve un Dictionary: clave = fecha (serial Long), valor = Collection de
' indices de usuario (1..numU) que tienen vacaciones ese dia.
Private Function LeerReservas(ByVal anio As Long, nombres() As String, _
                              ByVal numU As Long) As Object
    Dim wsR As Worksheet
    Dim porFecha As Object, col As Object
    Dim f As Long, i As Long, u As Long, clave As Long
    Dim userName As String
    Dim ini As Variant, fin As Variant
    Dim dIni As Date, dFin As Date, d As Date
    Dim dup As Boolean
    Dim colNueva As Collection

    Set porFecha = CreateObject("Scripting.Dictionary")
    Set wsR = ThisWorkbook.Worksheets("Reservas")

    f = 5
    Do While Application.CountA(wsR.Range(wsR.Cells(f, 1), wsR.Cells(f, 3))) > 0
        userName = UCase$(Trim$(CStr(wsR.Cells(f, 1).Value)))
        ini = wsR.Cells(f, 2).Value
        fin = wsR.Cells(f, 3).Value

        If userName <> "" And IsDate(ini) And IsDate(fin) Then
            u = 0
            For i = 1 To numU
                If StrComp(nombres(i), userName, vbTextCompare) = 0 Then
                    u = i
                    Exit For
                End If
            Next i

            If u > 0 Then
                dIni = CDate(ini)
                dFin = CDate(fin)
                If dFin >= dIni Then
                    ' recortar al anio del calendario
                    If dIni < DateSerial(anio, 1, 1) Then dIni = DateSerial(anio, 1, 1)
                    If dFin > DateSerial(anio, 12, 31) Then dFin = DateSerial(anio, 12, 31)
                    For d = dIni To dFin
                        clave = CLng(d)
                        If Not porFecha.Exists(clave) Then
                            Set colNueva = New Collection
                            porFecha.Add clave, colNueva
                        End If
                        Set col = porFecha(clave)
                        dup = False
                        For i = 1 To col.Count
                            If CLng(col(i)) = u Then dup = True: Exit For
                        Next i
                        If Not dup Then col.Add u
                    Next d
                End If
            End If
        End If

        f = f + 1
        If f > 5000 Then Exit Do
    Loop

    Set LeerReservas = porFecha
End Function

' Devuelve un Dictionary: clave = fecha (serial Long), valor = nombre del festivo
Private Function LeerFestivos() As Object
    Dim wsF As Worksheet
    Dim festivos As Object
    Dim f As Long
    Dim fecha As Variant

    Set festivos = CreateObject("Scripting.Dictionary")

    On Error Resume Next
    Set wsF = ThisWorkbook.Worksheets("Festivos")
    On Error GoTo 0
    If wsF Is Nothing Then
        Set LeerFestivos = festivos
        Exit Function
    End If

    f = 5
    Do While Application.CountA(wsF.Range(wsF.Cells(f, 1), wsF.Cells(f, 3))) > 0
        fecha = wsF.Cells(f, 1).Value
        If IsDate(fecha) Then
            If Not festivos.Exists(CLng(CDate(fecha))) Then
                festivos.Add CLng(CDate(fecha)), CStr(wsF.Cells(f, 2).Value)
            End If
        End If
        f = f + 1
        If f > 1000 Then Exit Do
    Loop

    Set LeerFestivos = festivos
End Function

Private Sub CalcularTotales(porFecha As Object, ByVal numU As Long, _
                            ByRef totales() As Long)
    Dim k As Variant, col As Object
    Dim i As Long
    ReDim totales(1 To numU)
    For Each k In porFecha.Keys
        Set col = porFecha(k)
        For i = 1 To col.Count
            totales(CLng(col(i))) = totales(CLng(col(i))) + 1
        Next i
    Next k
End Sub

' ============================================================================
'  PINTADO
' ============================================================================
Private Sub PintarLeyenda(wsC As Worksheet, nombres() As String, letras() As String, _
                          colores() As Long, ByVal numU As Long, totales() As Long)
    Dim i As Long, col0 As Long
    Dim rng As Range
    Dim txt As String

    For i = 1 To numU
        col0 = 1 + (i - 1) * 6
        Set rng = wsC.Range(wsC.Cells(FILA_LEYENDA, col0), wsC.Cells(FILA_LEYENDA, col0 + 4))
        rng.Merge
        txt = letras(i) & "    " & nombres(i) & "    ( " & totales(i) & " días )"
        With rng
            .Value = txt
            .Interior.Pattern = xlSolid
            .Interior.Color = TintColor(colores(i), 0.62)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Name = "Calibri"
            .Font.Size = 10
            .Font.Bold = False
            .Font.Color = RGB(64, 64, 64)
        End With
        On Error Resume Next
        With wsC.Cells(FILA_LEYENDA, col0).Characters(1, Len(letras(i))).Font
            .Bold = True
            .Size = 13
            .Color = colores(i)
        End With
        On Error GoTo 0
    Next i
    wsC.Rows(FILA_LEYENDA).RowHeight = 24
End Sub

Private Sub PintarMes(wsC As Worksheet, ByVal anio As Long, ByVal mes As Long, _
                      ByVal fila0 As Long, ByVal col0 As Long, porFecha As Object, _
                      festivos As Object, letras() As String, colores() As Long)
    Dim band As Range, cel As Range
    Dim i As Long, s As Long, d As Long
    Dim primera As Date, offset As Long, ndias As Long

    ' --- banda con el nombre del mes ---
    Set band = wsC.Range(wsC.Cells(fila0, col0), wsC.Cells(fila0, col0 + 6))
    band.Merge
    With band
        .Value = NombreMes(mes) & "  " & anio
        .Interior.Color = RGB(47, 87, 152)
        .Font.Name = "Calibri"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = vbWhite
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsC.Rows(fila0).RowHeight = 20

    ' --- cabecera L M X J V S D ---
    For i = 0 To 6
        Set cel = wsC.Cells(fila0 + 1, col0 + i)
        cel.Value = Split("L,M,X,J,V,S,D", ",")(i)
        If i >= 5 Then
            cel.Interior.Color = RGB(188, 204, 232)
        Else
            cel.Interior.Color = RGB(217, 226, 243)
        End If
        With cel.Font
            .Name = "Calibri"
            .Size = 9
            .Bold = True
            .Color = RGB(31, 56, 100)
        End With
        cel.HorizontalAlignment = xlCenter
        cel.VerticalAlignment = xlCenter
    Next i
    wsC.Rows(fila0 + 1).RowHeight = 16

    ' --- rejilla de dias ---
    primera = DateSerial(anio, mes, 1)
    offset = Weekday(primera, vbMonday) - 1
    ndias = Day(DateSerial(anio, mes + 1, 0))

    For s = 0 To FILAS_SEMANAS - 1
        wsC.Rows(fila0 + 2 + s).RowHeight = 26
        For i = 0 To 6
            d = s * 7 + i + 1 - offset
            Set cel = wsC.Cells(fila0 + 2 + s, col0 + i)
            If d >= 1 And d <= ndias Then
                PintarCeldaDia cel, DateSerial(anio, mes, d), porFecha, festivos, letras, colores
            Else
                cel.Interior.Pattern = xlNone
            End If
        Next i
    Next s

    ' --- bordes finos de toda la rejilla ---
    With wsC.Range(wsC.Cells(fila0 + 1, col0), _
                   wsC.Cells(fila0 + 1 + FILAS_SEMANAS, col0 + 6)).Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
        .Weight = xlThin
    End With
End Sub

Private Sub PintarCeldaDia(cel As Range, ByVal d As Date, porFecha As Object, _
                           festivos As Object, letras() As String, colores() As Long)
    Dim idx() As Long
    Dim nRes As Long, i As Long, pos As Long
    Dim sDia As String, sLetras As String
    Dim esFestivo As Boolean, esFinde As Boolean

    nRes = ReservasDelDia(porFecha, CLng(d), idx)
    esFestivo = festivos.Exists(CLng(d))
    esFinde = (Weekday(d, vbMonday) >= 6)

    ' ---- relleno: vacaciones > festivo > fin de semana ----
    If nRes = 1 Then
        cel.Interior.Pattern = xlSolid
        cel.Interior.Color = TintColor(colores(idx(1)))
    ElseIf nRes > 1 Then
        cel.Interior.Pattern = xlSolid
        cel.Interior.Color = ColorMezcla(colores, idx, nRes)
    ElseIf esFestivo Then
        cel.Interior.Pattern = xlSolid
        cel.Interior.Color = RGB(248, 210, 210)
    ElseIf esFinde Then
        cel.Interior.Pattern = xlSolid
        cel.Interior.Color = RGB(235, 235, 240)
    Else
        cel.Interior.Pattern = xlNone
    End If

    ' ---- texto: numero de dia + letras de las personas ----
    sDia = CStr(Day(d))
    sLetras = ""
    For i = 1 To nRes
        sLetras = sLetras & letras(idx(i))
    Next i

    cel.Value = sDia & vbLf & sLetras
    With cel
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(64, 64, 64)
    End With

    With cel.Characters(1, Len(sDia)).Font
        .Size = 8
        If esFestivo Then
            .Bold = True
            .Color = RGB(192, 0, 0)
        Else
            .Bold = False
            .Color = RGB(89, 89, 89)
        End If
    End With

    For i = 1 To nRes
        pos = Len(sDia) + 2 + (i - 1)
        With cel.Characters(pos, 1).Font
            .Size = 11
            .Bold = True
            .Color = colores(idx(i))
        End With
    Next i
End Sub

' Cuando coinciden varias personas, rellena la celda con un color mezcla de
' los colores de todas ellas (en tono pastel, como el de una sola persona)
Private Function ColorMezcla(colores() As Long, idx() As Long, ByVal nRes As Long) As Long
    Dim i As Long, c As Long
    Dim r As Long, g As Long, b As Long
    For i = 1 To nRes
        c = TintColor(colores(idx(i)))
        r = r + (c And &HFF&)
        g = g + ((c \ &H100&) And &HFF&)
        b = b + ((c \ &H10000) And &HFF&)
    Next i
    ColorMezcla = RGB(r \ nRes, g \ nRes, b \ nRes)
End Function

Private Function ReservasDelDia(porFecha As Object, ByVal clave As Long, _
                                ByRef idx() As Long) As Long
    Dim col As Object
    Dim i As Long

    If porFecha.Exists(clave) Then
        Set col = porFecha(clave)
        ReDim idx(1 To col.Count)
        For i = 1 To col.Count
            idx(i) = CLng(col(i))
        Next i
        ' ordenar por usuario para que las letras siempre salgan en el orden
        ' de la tabla de usuarios (sea cual sea el orden de las reservas)
        Dim j As Long, tmp As Long
        For i = 1 To col.Count - 1
            For j = i + 1 To col.Count
                If idx(j) < idx(i) Then
                    tmp = idx(i)
                    idx(i) = idx(j)
                    idx(j) = tmp
                End If
            Next j
        Next i
        ReservasDelDia = col.Count
    Else
        ReservasDelDia = 0
    End If
End Function

' ============================================================================
'  UTILIDADES
' ============================================================================
Public Function HexToRGB(ByVal hexColor As String) As Long
    Dim s As String
    On Error GoTo Fallback
    s = UCase$(Trim$(Replace(hexColor, "#", "")))
    If Len(s) <> 6 Then GoTo Fallback
    HexToRGB = RGB(CLng("&H" & Mid$(s, 1, 2)), _
                   CLng("&H" & Mid$(s, 3, 2)), _
                   CLng("&H" & Mid$(s, 5, 2)))
    Exit Function
Fallback:
    HexToRGB = RGB(150, 150, 150)
End Function

' Mezcla un color con blanco para dar un tono pastel legible
Public Function TintColor(ByVal color As Long, Optional ByVal pctBlanco As Double = 0.55) As Long
    Dim r As Long, g As Long, b As Long
    r = (color And &HFF&)
    g = (color \ &H100&) And &HFF&
    b = (color \ &H10000) And &HFF&
    r = CLng(r * (1 - pctBlanco) + 255 * pctBlanco)
    g = CLng(g * (1 - pctBlanco) + 255 * pctBlanco)
    b = CLng(b * (1 - pctBlanco) + 255 * pctBlanco)
    TintColor = RGB(r, g, b)
End Function

Private Function EsOscuro(ByVal color As Long) As Boolean
    Dim r As Long, g As Long, b As Long
    r = (color And &HFF&)
    g = (color \ &H100&) And &HFF&
    b = (color \ &H10000) And &HFF&
    EsOscuro = (0.299 * r + 0.587 * g + 0.114 * b) < 140
End Function

Private Function NombreMes(ByVal m As Long) As String
    NombreMes = Split("ENERO,FEBRERO,MARZO,ABRIL,MAYO,JUNIO,JULIO,AGOSTO," & _
                      "SEPTIEMBRE,OCTUBRE,NOVIEMBRE,DICIEMBRE", ",")(m - 1)
End Function
