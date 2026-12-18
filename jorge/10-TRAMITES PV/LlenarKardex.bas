Attribute VB_Name = "LlenarKardex"
Option Explicit
'==========================================================================
' Hoja "PARA KARDEX" en el libro de control de cada especialista
' (REVSION TRAMITES PV). El código vive aquí; los botones de su libro llaman
' a estas macros. Llena las columnas de CANCELACIONES que le tocan a ella,
' sin tocar las de los demás.
'
' Colores: verde = lo llenó la macro | amarillo = revísalo | naranja = te toca.
' A mano (decisión de Contraloría): C, N, O, P, Q, R, S y AF.
'==========================================================================

Private Const H_ESP As String = "Especialistas"
Private Const NCK As Long = 68          'A:BP

Private Const VERDE As Long = 13561798      'RGB(198,239,206)
Private Const AMARILLO As Long = 10284031   'RGB(255,235,156)
Private Const NARANJA As Long = 11389944    'RGB(248,203,173)
Private Const MANO As Long = 14083324       'RGB(252,228,214) columnas que llena a mano

'hoja PARA KARDEX en su libro de control
Private Const H_BAN As String = "PARA KARDEX"
Private Const B_INI As Long = 6         'primera fila de folios
Private Const B_EST As Long = 90        'CL: ESTADO (el Kardex llega hasta CJ)
Private Const B_FEC As String = "E3"    'traer desde esta fecha de asignación
Private Const H_KX As String = "KARDEX"  'copia de CANCELACIONES en su libro
Private Const HORAS_VIEJO As Double = 4  'avisar si el Kardex descargado tiene más horas

Public SinMensajes As Boolean
Public UltimoAviso As String
Public RutaControlPrueba As String

Private wbCtl As Workbook       'su control (abierto solo lectura)
Private nVerde As Long, nAmarillo As Long, nNaranja As Long, nCambios As Long
Private mFila As Long            'fila en la que escribe Poner

'--------------------------------------------------------------------------
' Llenado
'--------------------------------------------------------------------------
' rec: 1 lote, 2 referencia, 3 cliente, 4 admin/nuevo cliente, 5 proceso, 6 justificación, 7 cantidad, 8 asignación
' Devuelve la fila de la especialista asignada en la hoja Especialistas (0 si no está).
Private Function LlenarDesdeRegistro(ws As Worksheet, rec As Variant) As Long
    Dim lote As String, cli As String, sup As Variant, nuevo As String
    Dim asig As String, filaEsp As Long, x As String, cant As Variant, proc As String

    lote = t(rec(1))
    Poner ws, 6, lote, False                                    'F LOTE DE SISTEMA
    If InStr(lote, "-") > 1 Then                                'D DESARROLLO / E CONDOMINIO (del lote)
        Poner ws, 4, UCase(Left(lote, InStr(lote, "-") - 1)), False
        Poner ws, 5, UCase(Mid(lote, InStr(lote, "-") + 1)), False
    End If
    Poner ws, 7, Referencia(rec(2)), False                      'G REFERENCIA
    nuevo = t(rec(4))
    If IsNumeric(nuevo) Then nuevo = ""        'a veces trae un monto en vez del lote o cliente nuevo
    'H CLIENTE (titular real). Si el inventario ya trae al nuevo titular (traspaso hecho), se usa el de su control.
    If Inventario.BuscarLote(lote, cli, sup) And Not (nuevo <> "" And InStr(" " & Norm(nuevo) & " ", " " & Norm(Split(cli & ",", ",")(0)) & " ") > 0) Then
        Poner ws, 8, cli, False
    Else
        Poner ws, 8, t(rec(3)), True
    End If
                                                                'I / J
    If nuevo = "" Then
        Poner ws, 9, "N/A", True: Poner ws, 10, "N/A", True
    ElseIf EsLote(nuevo) Then
        Poner ws, 9, nuevo, False: Poner ws, 10, "N/A", False
    Else
        Poner ws, 9, "N/A", False: Poner ws, 10, nuevo, False
    End If

    asig = t(rec(8))                                            'K / L responsables
    filaEsp = FilaEspecialista(asig)
    If filaEsp > 0 Then
        Poner ws, 11, NombreKardex(filaEsp), False
        If t(ws.Cells(mFila, 12).Value) = "" Then Poner ws, 12, NombreCorto(filaEsp), True
    ElseIf asig <> "" Then
        Poner ws, 11, asig, True
    End If

    cant = Monto(rec(7))                                        'U CANTIDAD
    If Not IsEmpty(cant) Then If cant > 0 Then Poner ws, 21, cant, True
    x = Sede(t(rec(6)))                                         'X SEDE
    If x <> "" Then Poner ws, 24, x, True
    proc = UCase(t(rec(5)))                                     'BP METODO DE PAGO
    If proc Like "SIN SALIDA*" Or proc = "CERO" Then Poner ws, 68, "SIN SALIDA DE DINERO", False
    LlenarDesdeRegistro = filaEsp
End Function

' Fechas del historial de etapas pegado en wsHist desde filaHist (solo sus columnas).
' Devuelve cuántos eventos leyó.
Private Function LlenarFechas(ws As Worksheet, wsHist As Worksheet, ByVal filaHist As Long, ByVal filaEsp As Long, ByRef msgH As String) As Long
    Dim v() As Variant, resp As String, nEv As Long, filaResp As Long
    nEv = Etapas.BloqueKardex(wsHist, filaHist, v, resp, msgH)
    Dim i As Long, c As Range
    If nEv > 0 Then
        'todo lo que sale del historial en Z..BO: fechas, # rechazos y responsables por área
        For i = 1 To UBound(v)
            If Not IsEmpty(v(i)) Then
                Set c = ws.Cells(mFila, 25 + i)
                If EsSuya(25 + i) Or t(c.Value) = "" Then
                    PonerBloque ws, v, i
                ElseIf Not Igual(c.Value, v(i)) Then
                    'columna de otra área que ya trae dato del Kardex: se respeta, con nota
                    If Not c.Comment Is Nothing Then c.Comment.Delete
                    c.AddComment "Según el historial: " & IIf(VarType(v(i)) = vbDate, Format(v(i), "dd/mm/yyyy hh:mm"), CStr(v(i)))
                    c.Comment.Shape.Width = 200: c.Comment.Shape.Height = 40
                End If
            End If
        Next i
    End If
    'L Responsable Ejecutivo: quien dio el Vo.Bo. en el historial; si no, quien lo tiene asignado
    filaResp = FilaEspecialista(resp)
    If filaResp > 0 Then
        Poner ws, 12, NombreCorto(filaResp), False
    ElseIf filaEsp > 0 And t(ws.Cells(mFila, 12).Value) = "" Then
        Poner ws, 12, NombreCorto(filaEsp), True
    End If
    LlenarFechas = nEv
End Function

' Lo que le toca a ella: naranja si está vacío; C, N, O, P, Q, R, S y AF con su color para ubicarlas.
Private Sub MarcarManuales(ws As Worksheet)
    Dim c As Variant
    For Each c In Array(3, 14, 15, 16, 17, 18, 19, 32, 21, 24, 68, 9, 10, 11, 12)
        With ws.Cells(mFila, c)
            If t(.Value) = "" Then .Interior.color = NARANJA: nNaranja = nNaranja + 1
        End With
    Next c
    For Each c In Array(3, 14, 15, 16, 17, 18, 19, 32)
        With ws.Cells(mFila, c)
            If .Interior.color <> NARANJA Then .Interior.color = MANO
        End With
    Next c
End Sub

' Sus 25 columnas del Kardex
Private Function EsSuya(ByVal c As Long) As Boolean
    Select Case c
        Case 3, 6 To 12, 14 To 19, 21, 24, 27, 28, 31 To 34, 40, 41, 68: EsSuya = True
    End Select
End Function

'--------------------------------------------------------------------------
' Su libro de control
'--------------------------------------------------------------------------
' Busca su control entre los libros abiertos; si no está, lo pide (se abre solo lectura).
Private Function HojaDeControl(ByRef fuente As String) As Worksheet
    Dim wb As Workbook, ws As Worksheet, ruta As String
    If Not wbCtl Is Nothing Then
        On Error Resume Next
        Set ws = HojaCtl(wbCtl)
        If Err.Number <> 0 Then Set wbCtl = Nothing: Set ws = Nothing
        On Error GoTo 0
        If Not ws Is Nothing Then Set HojaDeControl = ws: Exit Function
    End If
    For Each wb In Application.Workbooks
        If Not wb Is ThisWorkbook Then
            Set ws = HojaCtl(wb)
            If Not ws Is Nothing Then Set wbCtl = wb: Set HojaDeControl = ws: Exit Function
        End If
    Next wb
    If RutaControlPrueba <> "" Then
        ruta = RutaControlPrueba
    Else
        With Application.FileDialog(3)
            .Title = "Elige tu archivo de control de revisión (ej. REVISION TRAMITES PV)"
            .Filters.Clear
            .Filters.Add "Excel", "*.xlsx;*.xlsm;*.xls"
            .AllowMultiSelect = False
            If .Show <> -1 Then fuente = "cancelado": Exit Function
            ruta = .SelectedItems(1)
        End With
    End If
    Set wb = Workbooks.Open(ruta, UpdateLinks:=0, ReadOnly:=True)
    ThisWorkbook.Activate
    Set ws = HojaCtl(wb)
    If ws Is Nothing Then
        Aviso "Ese archivo no tiene la hoja de control (NOMBRE TRAMITE en A1 y # en D1). Uso CONCENTRADO MENSUAL."
        wb.Close False
        Exit Function
    End If
    Set wbCtl = wb
    Set HojaDeControl = ws
End Function

Private Function HojaCtl(wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If UCase(Trim(CStr(ws.Range("A1").Value))) Like "NOMBRE TRAMITE*" And Trim(CStr(ws.Range("D1").Value)) = "#" Then
            Set HojaCtl = ws: Exit Function
        End If
    Next ws
End Function

'--------------------------------------------------------------------------
' Escritura
'--------------------------------------------------------------------------
Private Sub Poner(ws As Worksheet, col As Long, ByVal valor As Variant, revisar As Boolean)
    Dim c As Range, antes As String
    If IsEmpty(valor) Then Exit Sub
    If VarType(valor) = vbString Then If Trim(valor) = "" Then Exit Sub
    Set c = ws.Cells(mFila, col)
    antes = t(c.Value)
    If antes <> "" And Igual(c.Value, valor) = False Then
        c.AddComment "Antes decía: " & antes
        c.Comment.Shape.Width = 200: c.Comment.Shape.Height = 40
        nCambios = nCambios + 1
    End If
    If VarType(valor) = vbDate Then
        c.NumberFormat = "dd/mm/yyyy hh:mm:ss"
        c.Value = valor
    ElseIf VarType(valor) = vbString Then
        c.NumberFormat = "@"
        c.Value = valor
    Else
        If col = 21 Then c.NumberFormat = "$#,##0.00" Else c.NumberFormat = "0"
        c.Value = valor
    End If
    If revisar Then
        c.Interior.color = AMARILLO: nAmarillo = nAmarillo + 1
    Else
        c.Interior.color = VERDE: nVerde = nVerde + 1
    End If
End Sub

' v(i) del bloque Z..BO va a la columna 25 + i
Private Sub PonerBloque(ws As Worksheet, v() As Variant, i As Long)
    If IsEmpty(v(i)) Then Exit Sub
    Poner ws, 25 + i, v(i), False
End Sub

Private Function Igual(a As Variant, b As Variant) As Boolean
    On Error Resume Next
    If VarType(b) = vbDate Then
        If IsDate(a) Then Igual = (Abs(CDate(a) - b) < 1 / 86400): Exit Function
    End If
    If IsNumeric(b) And VarType(b) <> vbString Then
        Dim s As String
        s = Replace(Replace(t(a), "$", ""), ",", "")
        If IsNumeric(s) Then Igual = (Abs(CDbl(s) - b) < 0.005): Exit Function
    End If
    Igual = (Norm(t(a)) = Norm(t(b)))
End Function

'--------------------------------------------------------------------------
' Reglas
'--------------------------------------------------------------------------
' "CPCQRO-PÑCH-161" -> es lote; un nombre de persona no
Private Function EsLote(s As String) As Boolean
    Dim p() As String
    p = Split(UCase(Trim(s)), "-")
    If UBound(p) <> 2 Then Exit Function
    If InStr(s, " ") > 0 Then Exit Function
    EsLote = (Len(p(0)) >= 5 And Len(p(0)) <= 8 And IsNumeric(p(2)))
End Function

Private Function Referencia(x As Variant) As Variant
    Dim s As String
    s = Clave(x)
    If s = "" Then Exit Function
    If IsNumeric(s) And InStr(s, ",") = 0 Then Referencia = CDbl(s) Else Referencia = s
End Function

' sede donde se imprime, según la justificación
Private Function Sede(just As String) As String
    Dim k As String, a As Variant, b As Variant, i As Long
    k = " " & Norm(just) & " "
    a = Array("LEGALARIO", "GALINDAS", "POLANCO", "LEON", "CDMX", "SAN LUIS", "SLP", "CANCUN", "MERIDA", "TIJUANA", _
              "MONTERREY", "PUEBLA", "AGUASCALIENTES", "GUADALAJARA", "DIGITAL")
    b = Array("LEGALARIO", "GALINDAS", "POLANCO", "LEON", "CDMX", "SLP", "SLP", "CANCUN", "MERIDA", "TIJUANA", _
              "MONTERREY", "PUEBLA", "AGUASCALIENTES", "GUADALAJARA", "DIGITAL")
    For i = 0 To UBound(a)
        If InStr(k, " " & a(i) & " ") > 0 Then Sede = b(i): Exit Function
    Next i
End Function

' fila en Especialistas para un nombre (corto, completo o alias)
Private Function FilaEspecialista(nombre As String) As Long
    Dim ws As Worksheet, u As Long, r As Long, n As String, p As Variant
    n = Norm(nombre)
    If n = "" Then Exit Function
    Set ws = ThisWorkbook.Worksheets(H_ESP)
    u = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To u
        If Norm(t(ws.Cells(r, 1).Value)) = n Or Norm(t(ws.Cells(r, 2).Value)) = n Then FilaEspecialista = r: Exit Function
        For Each p In Split(t(ws.Cells(r, 3).Value), ",")
            If Norm(CStr(p)) = n And n <> "" Then FilaEspecialista = r: Exit Function
        Next p
    Next r
End Function

Private Function NombreCorto(r As Long) As String
    NombreCorto = UCase(t(ThisWorkbook.Worksheets(H_ESP).Cells(r, 1).Value))
End Function

' columna E de Especialistas ("En Kardex, col. K"); si está vacía, el nombre corto
Private Function NombreKardex(r As Long) As String
    NombreKardex = UCase(t(ThisWorkbook.Worksheets(H_ESP).Cells(r, 5).Value))
    If NombreKardex = "" Then NombreKardex = NombreCorto(r)
End Function

'--------------------------------------------------------------------------
' Utilerías
'--------------------------------------------------------------------------
Private Function Monto(x As Variant) As Variant
    Dim s As String
    If IsError(x) Or IsEmpty(x) Then Exit Function
    If IsNumeric(x) And VarType(x) <> vbString Then Monto = CDbl(x): Exit Function
    s = Replace(Replace(Replace(Trim(CStr(x)), "$", ""), ",", ""), " ", "")
    If s <> "" And IsNumeric(s) Then Monto = CDbl(s)
End Function

Private Function t(x As Variant) As String
    If IsError(x) Or IsEmpty(x) Or IsNull(x) Then Exit Function
    t = Trim(CStr(x))
End Function

Private Function Clave(x As Variant) As String
    Clave = t(x)
    If Clave Like "*.0" Then Clave = Left(Clave, Len(Clave) - 2)
    If Left(Clave, 1) = "'" Then Clave = Mid(Clave, 2)
End Function

Private Function Norm(ByVal s As String) As String
    Dim a As Variant, b As Variant, i As Long, r As String, ch As String
    a = Array("á", "é", "í", "ó", "ú", "ü", "ñ", "Á", "É", "Í", "Ó", "Ú", "Ü", "Ñ")
    b = Array("a", "e", "i", "o", "u", "u", "n", "A", "E", "I", "O", "U", "U", "N")
    For i = 0 To UBound(a)
        s = Replace(s, a(i), b(i))
    Next i
    s = UCase(s)
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch Like "[A-Z0-9]" Then r = r & ch Else r = r & " "
    Next i
    Do While InStr(r, "  ") > 0: r = Replace(r, "  ", " "): Loop
    Norm = Trim(r)
End Function


Private Sub Aviso(texto As String)
    UltimoAviso = texto
    If SinMensajes Then Debug.Print texto Else MsgBox texto, vbInformation, "Para Kardex"
End Sub

'==========================================================================
' Hoja "PARA KARDEX" en SU libro de control (REVSION TRAMITES PV).
' El código vive aquí; los botones de su libro llaman a estas macros.
'  1) Traer autorizados: copia los AVANZADO (desde una fecha de asignación)
'     con sus columnas del Kardex ya llenas. Su control no se toca.
'  2) Pegar historial: en CxP copia el Historial de Etapas, da clic en la
'     fila del folio y en el botón. Llena fechas y responsables.
'  3) Copiar para Kardex: en el Kardex copia la fila del folio, da clic en
'     su fila aquí y en el botón. Junta las columnas de los demás (como están
'     hoy en el Kardex) con las suyas y deja la fila lista para Ctrl+Shift+V.
'==========================================================================

' Botón en la Guía de ControlContraloria: crea (o rehace el encabezado de) la hoja en su libro
Public Sub CrearBandejaEnMiLibro()
    Dim wb As Workbook, ws As Worksheet, wsC As Worksheet, fuente As String, nueva As Boolean
    On Error GoTo Falla
    Set wsC = HojaDeControl(fuente)
    If wsC Is Nothing Then Exit Sub
    Set wb = wsC.Parent
    If wb.ReadOnly Then
        Aviso "Tu archivo " & wb.Name & " está abierto solo lectura. Ciérralo, ábrelo normal y vuelve a dar clic."
        Exit Sub
    End If
    On Error Resume Next
    Set ws = wb.Worksheets(H_BAN)
    On Error GoTo Falla
    Application.ScreenUpdating = False
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = H_BAN: nueva = True
    End If
    ArmarBandeja ws, nueva
    Application.ScreenUpdating = True
    IrA2 ws.Range("A" & B_INI)
    Aviso "Listo: la hoja '" & H_BAN & "' quedó en tu archivo " & wb.Name & "." & vbLf & vbLf & _
          "Guarda tu archivo. Para usarla, deja abierto también ControlContraloria (si está cerrado, Excel lo abre al dar clic en un botón)."
    Exit Sub
Falla:
    Application.ScreenUpdating = True: Application.DisplayAlerts = True
    Aviso "Algo falló (" & Err.Number & "): " & Err.Description & vbLf & "Avísale a Análisis de Datos."
End Sub

Private Sub ArmarBandeja(ws As Worksheet, nueva As Boolean)
    Dim sh As Shape, c As Long
    For Each sh In ws.Shapes
        If sh.Name Like "btnK_*" Then sh.Delete
    Next sh
    With ws.Range("A1:CM3")
        .Clear
    End With
    If nueva Then
        ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 10
        ws.Columns("A:BP").ColumnWidth = 15
        ws.Columns("CL").ColumnWidth = 30: ws.Columns("CM").ColumnWidth = 18
        ws.Tab.color = RGB(0, 112, 192)
    End If
    ws.Rows(1).RowHeight = 40
    With ws.Range("A1:CM1")
        .Interior.color = RGB(31, 56, 100): .VerticalAlignment = xlCenter
    End With
    With ws.Range("A1")
        .Value = "Para Kardex": .Font.Size = 14: .Font.Bold = True: .Font.color = RGB(255, 255, 255)
    End With
    Boton ws, "B1", ChrW(8635) & "  Traer autorizados", "TraerAutorizados", RGB(0, 112, 192), "btnK_Traer"
    Boton ws, "C1", "Pegar historial", "PegarHistorialFila", RGB(191, 143, 0), "btnK_Hist"
    Boton ws, "D1", ChrW(10697) & "  Copiar para Kardex", "CopiarParaKardex", RGB(84, 130, 53), "btnK_Copiar"
    Boton ws, "E1", ChrW(8615) & "  Actualizar Kardex", "ActualizarKardex", RGB(112, 48, 160), "btnK_Actualizar"
    ws.Range("A2").Value = "0) Descarga el Kardex (Archivo > Descargar > Excel) y da clic en 'Actualizar Kardex'.   1) Traer autorizados.   2) En CxP copia el Historial de Etapas del folio, da clic en su fila y en 'Pegar historial'.   " & _
                           "3) Llena lo naranja.   4) Da clic en su fila y en 'Copiar para Kardex'; luego en el Kardex, celda A de esa fila, Ctrl+Shift+V."
    ws.Range("A2").Font.Italic = True
    ws.Range("A3").Value = "Traer AVANZADO con fecha de asignación desde:"
    ws.Range("A3").Font.Bold = True
    With ws.Range(B_FEC)
        If nueva Or Not IsDate(.Value) Then .Value = Date - 7
        .NumberFormat = "dd/mm/yyyy": .Interior.color = RGB(255, 255, 255)
        .Borders.color = RGB(31, 56, 100): .Font.Bold = True
    End With
    With ws.Range("G3"): .Value = "Llenó la macro": .Interior.color = VERDE: End With
    With ws.Range("H3"): .Value = "Revísalo": .Interior.color = AMARILLO: End With
    With ws.Range("I3"): .Value = "Te toca": .Interior.color = NARANJA: End With
    With ws.Range("J3"): .Value = "Columna a mano": .Interior.color = MANO: End With
    'letras y encabezados del Kardex
    Dim enc As Variant
    enc = EncabezadosKardex()
    For c = 1 To NCK
        ws.Cells(4, c).Value = Split(ws.Cells(1, c).Address(True, False), "$")(0)
        ws.Cells(5, c).Value = enc(c - 1)
    Next c
    With ws.Range("A4:BP4")
        .Font.Bold = True: .Font.color = RGB(89, 89, 89): .HorizontalAlignment = xlCenter
        .Interior.color = RGB(242, 242, 242)
    End With
    ws.Range("CL5").Value = "ESTADO": ws.Range("CM5").Value = "ÚLTIMO MOVIMIENTO"
    With Union(ws.Range("A5:BP5"), ws.Range("CL5:CM5"))
        .Font.Bold = True: .Font.color = RGB(255, 255, 255): .Interior.color = RGB(47, 85, 151)
        .WrapText = True: .VerticalAlignment = xlCenter: .HorizontalAlignment = xlCenter: .Font.Size = 9
    End With
    For c = 1 To NCK
        If EsSuya(c) Then ws.Cells(5, c).Interior.color = RGB(0, 112, 192)
    Next c
    ws.Rows(5).RowHeight = 48
    'inmovilizar encabezados (en la ventana de SU libro); si Excel no deja, no pasa nada
    On Error Resume Next
    ws.Parent.Activate
    ws.Activate
    If ActiveSheet Is ws Then
        ActiveWindow.FreezePanes = False
        ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
        ws.Range("B" & B_INI).Select
        ActiveWindow.FreezePanes = True
    End If
    On Error GoTo 0
End Sub

Private Function EncabezadosKardex() As Variant
    'fila 2 de CANCELACIONES del KARDEX 2026, columnas A a BP
    Dim s As String
    s = s & "FOLIO|SALIDA DE DINERO|TITULO CORRECTO TRAMITE|DESARROLLO|CONDOMINIO|LOTE DE SISTEMA|"
    s = s & "REFERENCIA|NOMBRE DE TITULAR|A QUE LOTE SE REUBICA/ TRASPASO DE RECURSO|NOMBRE DEL TITULAR AL QUE SE TRASPASA|Responsable Contraloria Corporativa|Responsable  Ejecutivo Contraloria|"
    s = s & "ESTATUS|CORRIDA|UPGRADE/RRR|CASAS PREMIUM|TRAMITE/ CONTRATO CASAS|DOC. TRAMITE SECUNDARIO (RESCISION/ RES. + CONTRATO)|"
    s = s & "LEGALARIO|ANOTAR NOMENCLATURA REPORTADA DE LEGALARIO|CANTIDAD|OBSERVACIONES|Fecha de entrega de cheque|SEDE DONDE SE IMPRIME|"
    s = s & "COMENTARIOS ADCIONALES DE POST VENTA (EJEM: PRORROGAS, MOTIVO DE CANCELACION, ETC)|FECHA GENERACION DE FOLIO|FECHA EN QUE POSTVENTA ENVIA EXPEDIENTE|FECHA EN QUE PV AVANZA EL TRÁMITE|DIAS POSTVENTA|# RECHAZOS|"
    s = s & "RESPONSABLE POSTVETA|INCIDENCIA POST VENTA|ULTIMA FECHA|FECHA  ADMINISTRACIÓN|DIAS ADMON|# RECHAZOS|"
    s = s & "RESPONSABLE ADMON|RESPONSABLE COORD ADMON|INCIDENCIA ADMINISTRACIÓN|ULTIMA FECHA|FECHA COORD, CONTABILIDAD|DIAS CONTABILIDAD|"
    s = s & "# RECHAZOS|RESPONSABLE CONTABILIDAD|RESPONSABLE COORD CONTABILIDAD|INCIDENCIA CONTABILIDAD|ULTIMA FECHA|FECHA Vo.Bo. CONTRALORÍA|"
    s = s & "DIAS EJECUTIVO CONTRALORIA|# RECHAZOS|INCIDENCIA CONTRALORÍA SR|ULTIMA FECHA|FECHA Vo.Bo. CONTRALORÍA|DIAS ESPECIALISTA CONTRALORIA|"
    s = s & "# RECHAZOS|INCIDENCIA CONTRALORÍA ESPECIALISTA|ULTIMA FECHA|FEHA DE AUT. CONTA <NOMBRE>/ <NOMBRE>|DIAS AUTORIZACIÓN|# RECHAZOS|"
    s = s & "INCIDENCIA|ULTIMA FECHA|FECHA EN QUE SE ENTREGA O TRASPASA EL DINERO|DIAS CXP|# RECHAZOS|RESPONSABLR CPP|"
    s = s & "INCIDENCIA CXP|METODO DE PAGO"
    EncabezadosKardex = Split(s, "|")
End Function

Private Sub Boton(ws As Worksheet, celda As String, texto As String, macro As String, color As Long, nombre As String)
    Dim r As Range, sh As Shape
    Set r = ws.Range(celda)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, r.Left + 4, r.Top + 6, r.Width - 8, 28)
    sh.Fill.ForeColor.RGB = color: sh.Line.Visible = msoFalse
    With sh.TextFrame2
        .VerticalAnchor = msoAnchorMiddle: .MarginLeft = 4: .MarginRight = 4
        .TextRange.Text = texto
        .TextRange.Font.Size = 10: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    sh.OnAction = "'" & ThisWorkbook.FullName & "'!LlenarKardex." & macro
    sh.Placement = xlFreeFloating
    sh.Name = nombre
End Sub

' La hoja PARA KARDEX del libro activo (o Nothing con aviso)
Private Function Bandeja() As Worksheet
    On Error Resume Next
    Set Bandeja = ActiveWorkbook.Worksheets(H_BAN)
    On Error GoTo 0
    If Bandeja Is Nothing Then Aviso "Esta macro se usa desde la hoja '" & H_BAN & "' de tu archivo de control."
End Function

' Fila seleccionada de la bandeja con folio, o 0
Private Function FilaElegida(ws As Worksheet, ByRef folio As String) As Long
    Dim r As Long
    If Not ActiveSheet Is ws Then Aviso "Da clic en la fila del folio en la hoja '" & H_BAN & "'.": Exit Function
    r = ActiveCell.Row
    folio = Clave(ws.Cells(r, 1).Value)
    If r < B_INI Or folio = "" Then Aviso "Da clic primero en la fila del folio (desde la fila " & B_INI & ").": Exit Function
    FilaElegida = r
End Function

'--------------------------------------------------------------------------
' Botón "Traer autorizados"
'--------------------------------------------------------------------------
Public Sub TraerAutorizados()
    Dim ws As Worksheet, wsC As Worksheet, u As Long, d As Variant, r As Long, i As Long
    Dim desde As Double, vistos As Object, ya As Object, folio As String, lista As Collection
    Dim rec(1 To 8) As Variant, fila As Long, filaEsp As Long, n As Long, fa As Variant
    On Error GoTo Falla

    Set ws = Bandeja(): If ws Is Nothing Then Exit Sub
    Set wsC = HojaCtl(ws.Parent)
    If wsC Is Nothing Then Aviso "No encontré tu hoja de control (NOMBRE TRAMITE en A1 y # en D1) en este archivo.": Exit Sub
    If IsDate(ws.Range(B_FEC).Value) Then desde = CDbl(CDate(ws.Range(B_FEC).Value))

    Application.ScreenUpdating = False
    'folios que ya están en la bandeja
    Set ya = CreateObject("Scripting.Dictionary")
    u = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = B_INI To u
        If Clave(ws.Cells(r, 1).Value) <> "" Then ya(Clave(ws.Cells(r, 1).Value)) = True
    Next r
    fila = Application.Max(u + 1, B_INI)

    'su control: la última fila de cada folio manda
    u = wsC.Cells(wsC.Rows.Count, 4).End(xlUp).Row
    If wsC.AutoFilterMode Then u = Application.Max(u, wsC.UsedRange.Row + wsC.UsedRange.Rows.Count - 1)
    d = wsC.Range(wsC.Cells(1, 1), wsC.Cells(u, 46)).Value2
    Set vistos = CreateObject("Scripting.Dictionary")
    Set lista = New Collection
    Dim kx As Object, wk As Worksheet, nCapt As Long, rk As Long, nD As Long, nF As Long
    Set wk = HojaKardex(ws.Parent)
    If Not wk Is Nothing Then Set kx = IndiceKardex(wk)
    For r = u To 2 Step -1
        folio = Clave(d(r, 4))
        If folio <> "" And IsNumeric(folio) And Not vistos.Exists(folio) Then
            vistos(folio) = True
            If UCase(t(d(r, 2))) = "AVANZADO" And Not ya.Exists(folio) Then
                fa = d(r, 3)
                If IsNumeric(fa) And Not IsEmpty(fa) Then
                    If CDbl(fa) >= desde Then
                        rk = 0
                        If Not kx Is Nothing Then If kx.Exists(folio) Then rk = kx(folio)
                        If rk > 0 Then
                            If YaCapturado(wk, rk) Then nCapt = nCapt + 1 Else lista.Add r
                        Else
                            lista.Add r
                        End If
                    End If
                End If
            End If
        End If
    Next r

    For i = lista.Count To 1 Step -1        'del más antiguo al más reciente
        r = lista(i)
        rec(1) = d(r, 8): rec(2) = d(r, 6): rec(3) = d(r, 7): rec(4) = d(r, 9)
        rec(5) = d(r, 13): rec(6) = d(r, 14): rec(7) = d(r, 29): rec(8) = d(r, 46)
        If t(d(r, 46)) = "" And t(d(r, 25)) <> "" Then rec(7) = Empty: rec(8) = d(r, 25)    'filas con el formato anterior (A:Y)
        mFila = fila
        With ws.Range(ws.Cells(fila, 1), ws.Cells(fila, NCK))
            .Font.Size = 9: .VerticalAlignment = xlTop
        End With
        ws.Cells(fila, 1).NumberFormat = "0": ws.Cells(fila, 1).Value = CDbl(Clave(d(r, 4)))
        filaEsp = LlenarDesdeRegistro(ws, rec)
        MarcarManuales ws
        If Not kx Is Nothing Then
            If kx.Exists(Clave(d(r, 4))) Then
                rk = kx(Clave(d(r, 4)))
                JuntarConKardex ws, fila, wk.Range(wk.Cells(rk, 1), wk.Cells(rk, NCK)), nD, nF
            End If
        End If
        If kx Is Nothing Then
            Estado ws, fila, "Falta historial"
        ElseIf kx.Exists(Clave(d(r, 4))) Then
            Estado ws, fila, "Falta historial"
        Else
            Estado ws, fila, "Falta historial. No está en el Kardex descargado"
        End If
        fila = fila + 1: n = n + 1
    Next i
    Application.ScreenUpdating = True
    Dim nota As String
    If wk Is Nothing Then
        nota = vbLf & "Sin Kardex descargado: no pude saltar los que ya capturaste. Usa 'Actualizar Kardex'."
    Else
        nota = vbLf & nCapt & " ya estaban capturados en el Kardex (" & EdadKardex(wk) & ") y no se trajeron."
    End If
    If n = 0 Then
        Aviso "No hay AVANZADO nuevos por capturar desde el " & Format(desde, "dd/mm/yyyy") & "." & nota & vbLf & _
              "Si quieres traer más atrás, cambia la fecha en " & B_FEC & "."
    Else
        IrA2 ws.Cells(fila - n, 1)
        Aviso n & " folio(s) AVANZADO agregados desde el " & Format(desde, "dd/mm/yyyy") & "." & nota & vbLf & vbLf & _
              "Siguiente: en CxP copia el Historial de Etapas de cada folio, da clic en su fila y en 'Pegar historial'."
    End If
    Exit Sub
Falla:
    Application.ScreenUpdating = True: Application.DisplayAlerts = True
    Aviso "Algo falló (" & Err.Number & "): " & Err.Description & vbLf & "Avísale a Análisis de Datos."
End Sub

'--------------------------------------------------------------------------
' Botón "Pegar historial": lo que ella copió de CxP para el folio elegido
'--------------------------------------------------------------------------
Public Sub PegarHistorialFila()
    Dim ws As Worksheet, tmp As Worksheet, r As Long, folio As String, nEv As Long, msgH As String
    Dim filaEsp As Long
    On Error GoTo Falla
    Set ws = Bandeja(): If ws Is Nothing Then Exit Sub
    r = FilaElegida(ws, folio): If r = 0 Then Exit Sub
    Set tmp = PegarEnTemporal(ws)
    If tmp Is Nothing Then Aviso "No hay nada copiado. En CxP abre el folio " & folio & " > Historial > Historial De Etapas, selecciona todo, copia y vuelve a dar clic.": Exit Sub
    Application.ScreenUpdating = False
    nVerde = 0: nAmarillo = 0: nNaranja = 0: nCambios = 0
    mFila = r
    filaEsp = FilaEspecialista(t(ws.Cells(r, 12).Value))
    nEv = LlenarFechas(ws, tmp, 1, filaEsp, msgH)
    BorrarTemporal tmp, ws
    MarcarManuales ws
    Application.ScreenUpdating = True
    IrA2 ws.Cells(r, 1)
    If nEv = 0 Then
        Aviso "Lo copiado no parece un Historial de Etapas (no encontré eventos). Vuelve a copiarlo de CxP."
    Else
        Estado ws, r, "Con historial (" & nEv & " eventos)" & IIf(msgH <> "", ". " & msgH, "")
        Aviso "Folio " & folio & ": historial con " & nEv & " eventos; " & nVerde & " celdas llenas" & _
              IIf(nCambios > 0, ", " & nCambios & " cambiaron (nota 'Antes decía')", "") & "." & IIf(msgH <> "", vbLf & msgH, "")
    End If
    Exit Sub
Falla:
    Application.ScreenUpdating = True: Application.DisplayAlerts = True
    Aviso "Algo falló (" & Err.Number & "): " & Err.Description & vbLf & "Avísale a Análisis de Datos."
End Sub

'--------------------------------------------------------------------------
' Botón "Copiar para Kardex": junta la fila actual del Kardex con la suya
'--------------------------------------------------------------------------
Public Sub CopiarParaKardex()
    Dim ws As Worksheet, tmp As Worksheet, r As Long, folio As String, c As Long
    Dim nDif As Long, nFalta As Long
    Dim src As Range, wk As Worksheet, kx As Object, de As String
    On Error GoTo Falla
    Set ws = Bandeja(): If ws Is Nothing Then Exit Sub
    r = FilaElegida(ws, folio): If r = 0 Then Exit Sub
    'si acaba de copiar la fila del folio en el Kardex, esa manda (es la más reciente)
    If Application.CutCopyMode = 0 Then Set tmp = PegarEnTemporal(ws)    'lo copiado en Excel (p. ej. esta misma fila) no cuenta
    If Not tmp Is Nothing Then
        If Clave(tmp.Cells(1, 1).Value) = folio Then
            Set src = tmp.Range(tmp.Cells(1, 1), tmp.Cells(1, NCK)): de = "la fila que copiaste del Kardex"
        Else
            BorrarTemporal tmp, ws: Set tmp = Nothing
        End If
    End If
    'si no, la hoja KARDEX descargada
    If src Is Nothing Then
        Set wk = HojaKardex(ws.Parent)
        If wk Is Nothing Then
            Aviso "No tengo el Kardex. Descárgalo (Archivo > Descargar > Excel) y da clic en 'Actualizar Kardex'." & vbLf & _
                  "O copia en el Kardex la fila del folio " & folio & " y vuelve a dar clic aquí."
            Exit Sub
        End If
        Set kx = IndiceKardex(wk)
        If Not kx.Exists(folio) Then
            Aviso "El folio " & folio & " no está en el Kardex descargado (" & EdadKardex(wk) & ")." & vbLf & _
                  "Si ya lo dieron de alta, vuelve a descargar el Kardex y da clic en 'Actualizar Kardex'."
            Exit Sub
        End If
        If HorasKardex(wk) > HORAS_VIEJO And Not SinMensajes Then
            If MsgBox("El Kardex descargado es de " & EdadKardex(wk) & "." & vbLf & _
                      "Si otra área cambió esta fila después, al pegar se perdería su cambio." & vbLf & vbLf & _
                      "¿Copiar de todos modos?", vbYesNo + vbExclamation, "Copiar para Kardex") <> vbYes Then Exit Sub
        End If
        Set src = wk.Range(wk.Cells(kx(folio), 1), wk.Cells(kx(folio), NCK))
        de = "el Kardex descargado (" & EdadKardex(wk) & ")"
    End If

    Application.ScreenUpdating = False
    JuntarConKardex ws, r, src, nDif, nFalta
    If Not tmp Is Nothing Then BorrarTemporal tmp, ws
    Estado ws, r, "Copiado al Kardex"
    Application.ScreenUpdating = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, NCK)).Copy
    Aviso "Fila del folio " & folio & " copiada (A a BP)." & vbLf & vbLf & _
          "En el Kardex, hoja CANCELACIONES: da clic en la celda A de la fila del folio " & folio & " y pega con Ctrl+Shift+V." & vbLf & _
          "Las columnas de los demás van como en " & de & "." & _
          IIf(nDif > 0, vbLf & nDif & " de tus columnas son distintas a lo que ya tenía el Kardex (nota 'En el Kardex decía').", "") & _
          IIf(nFalta > 0, vbLf & nFalta & " de tus columnas siguen vacías.", "")
    Exit Sub
Falla:
    Application.ScreenUpdating = True: Application.DisplayAlerts = True
    Aviso "Algo falló (" & Err.Number & "): " & Err.Description & vbLf & "Avísale a Análisis de Datos."
End Sub

'--------------------------------------------------------------------------
' Botón "Actualizar Kardex": copia CANCELACIONES del Kardex descargado a la hoja KARDEX de su libro
'--------------------------------------------------------------------------
Public Sub ActualizarKardex()
    Dim ws As Worksheet, wk As Worksheet, wbK As Workbook, sk As Worksheet, ruta As String, u As Long
    Dim ini As String, fMod As Date
    On Error GoTo Falla
    Set ws = Bandeja(): If ws Is Nothing Then Exit Sub
    Set wk = HojaKardex(ws.Parent)
    If Not wk Is Nothing Then ini = t(wk.Range("BS1").Value)
    If ini <> "" Then ini = Left(ini, InStrRev(ini, "\")) Else ini = Environ("USERPROFILE") & "\Downloads\"
    If RutaControlPrueba <> "" Then
        ruta = RutaControlPrueba
    Else
        With Application.FileDialog(3)
            .Title = "Elige el KARDEX 2026 que descargaste (.xlsx)"
            .Filters.Clear: .Filters.Add "Excel", "*.xlsx;*.xlsm;*.xls"
            .AllowMultiSelect = False
            .InitialFileName = ini
            If .Show <> -1 Then Exit Sub
            ruta = .SelectedItems(1)
        End With
    End If
    fMod = FileDateTime(ruta)
    Application.ScreenUpdating = False
    Set wbK = Workbooks.Open(ruta, UpdateLinks:=0, ReadOnly:=True)
    On Error Resume Next
    Set sk = wbK.Worksheets("CANCELACIONES")
    On Error GoTo Falla
    If sk Is Nothing Then
        wbK.Close False
        Application.ScreenUpdating = True
        Aviso "Ese archivo no tiene la pestaña CANCELACIONES. Elige el KARDEX 2026 descargado."
        Exit Sub
    End If
    u = sk.Cells(sk.Rows.Count, 1).End(xlUp).Row
    If wk Is Nothing Then
        Set wk = ws.Parent.Worksheets.Add(After:=ws)
        wk.Name = H_KX
        wk.Tab.color = RGB(112, 48, 160)
    End If
    wk.Cells.Clear
    sk.Range(sk.Cells(1, 1), sk.Cells(u, NCK)).Copy
    wk.Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False
    wbK.Close False
    wk.Range("BR1").Value = Now: wk.Range("BR1").NumberFormat = "dd/mm/yyyy hh:mm"
    wk.Range("BS1").Value = ruta
    wk.Range("BR2").Value = "Copia de CANCELACIONES. No la edites: se reemplaza al dar clic en 'Actualizar Kardex'."
    wk.Range("BR3").Value = "Archivo descargado el:": wk.Range("BS3").Value = fMod
    wk.Range("BS3").NumberFormat = "dd/mm/yyyy hh:mm"
    wk.Range("BR1:BS3").Font.color = RGB(112, 48, 160)
    Application.ScreenUpdating = True
    IrA2 ws.Range("A" & B_INI)
    Aviso "Kardex actualizado: " & (u - 2) & " filas de CANCELACIONES (archivo del " & Format(fMod, "dd/mm/yyyy hh:mm") & ")." & vbLf & _
          "Ahora 'Traer autorizados' se salta los que ya capturaste."
    Exit Sub
Falla:
    Application.ScreenUpdating = True: Application.DisplayAlerts = True
    Aviso "Algo falló (" & Err.Number & "): " & Err.Description & vbLf & "Avísale a Análisis de Datos."
End Sub

Private Function HojaKardex(wb As Workbook) As Worksheet
    On Error Resume Next
    Set HojaKardex = wb.Worksheets(H_KX)
End Function

' folio -> fila en la hoja KARDEX (la última si se repite)
Private Function IndiceKardex(wk As Worksheet) As Object
    Dim d As Variant, r As Long, u As Long, f As String, ix As Object
    Set ix = CreateObject("Scripting.Dictionary")
    Set IndiceKardex = ix
    u = wk.Cells(wk.Rows.Count, 1).End(xlUp).Row
    If u < 3 Then Exit Function
    d = wk.Range(wk.Cells(1, 1), wk.Cells(u, 1)).Value2
    For r = 3 To u
        f = Clave(d(r, 1))
        If f <> "" Then ix(f) = r
    Next r
End Function

' ya capturado: tiene lote de sistema (F) o responsable de Contraloría (K)
Private Function YaCapturado(wk As Worksheet, r As Long) As Boolean
    YaCapturado = (t(wk.Cells(r, 6).Value) <> "" Or t(wk.Cells(r, 11).Value) <> "")
End Function

' horas desde que se descargó el archivo
Private Function HorasKardex(wk As Worksheet) As Double
    Dim f As Variant
    f = wk.Range("BS3").Value
    If Not IsDate(f) Then f = wk.Range("BR1").Value
    If IsDate(f) Then HorasKardex = (Now - CDate(f)) * 24 Else HorasKardex = 999
End Function

Private Function EdadKardex(wk As Worksheet) As String
    Dim h As Double
    h = HorasKardex(wk)
    If h < 1 Then
        EdadKardex = "descargado hace menos de 1 hora"
    ElseIf h < 48 Then
        EdadKardex = "descargado hace " & Int(h) & " h"
    Else
        EdadKardex = "descargado hace " & Int(h / 24) & " días"
    End If
End Function

' Junta en la fila r de PARA KARDEX la fila del Kardex (src, A:BP):
' columnas de los demás = como están en el Kardex; las suyas se quedan, y si
' están vacías toman lo que ya tenía el Kardex. Si difieren, nota "En el Kardex decía".
Private Sub JuntarConKardex(ws As Worksheet, ByVal r As Long, src As Range, ByRef nDif As Long, ByRef nFalta As Long)
    Dim c As Long, k As Range, b As Range
    For c = 1 To NCK
        Set k = src.Cells(1, c): Set b = ws.Cells(r, c)
        If Not EsSuya(c) Then
            'columnas de los demás: como están en el Kardex (si ahí está vacía, se queda lo que dedujo la macro)
            If t(k.Value) <> "" Or t(b.Value) = "" Then
                If t(k.Value) <> "" And t(b.Value) <> "" And c >= 26 And c <= 67 Then
                    If Not Igual(k.Value, b.Value) And b.Comment Is Nothing Then
                        b.AddComment "Según el historial: " & t(b.Text)
                        b.Comment.Shape.Width = 200: b.Comment.Shape.Height = 40
                    End If
                End If
                b.NumberFormat = k.NumberFormat
                b.Value = k.Value
                If t(k.Value) <> "" Then b.Interior.Pattern = xlNone
            End If
        ElseIf t(b.Value) = "" Then
            If t(k.Value) <> "" Then
                b.NumberFormat = k.NumberFormat: b.Value = k.Value
                If b.Interior.color = NARANJA Then b.Interior.color = AMARILLO
            Else
                nFalta = nFalta + 1
            End If
        ElseIf t(k.Value) <> "" And Not Igual(k.Value, b.Value) Then
            If Not b.Comment Is Nothing Then b.Comment.Delete
            b.AddComment "En el Kardex decía: " & t(k.Text)
            b.Comment.Shape.Width = 200: b.Comment.Shape.Height = 40
            nDif = nDif + 1
        End If
    Next c
End Sub

' Pega el portapapeles en una hoja temporal del mismo libro; Nothing si no había nada que pegar
Private Function PegarEnTemporal(ws As Worksheet) As Worksheet
    Dim tmp As Worksheet, ok As Boolean
    Application.ScreenUpdating = False
    Set tmp = ws.Parent.Worksheets.Add(After:=ws)
    tmp.Range("A1").Select
    On Error Resume Next
    tmp.Paste
    ok = (Err.Number = 0)
    On Error GoTo 0
    If ok Then ok = (Application.WorksheetFunction.CountA(tmp.Cells) > 0)
    If Not ok Then BorrarTemporal tmp, ws: Application.ScreenUpdating = True: Exit Function
    Set PegarEnTemporal = tmp
End Function

Private Sub BorrarTemporal(tmp As Worksheet, ws As Worksheet)
    Dim a As Boolean
    a = Application.DisplayAlerts
    Application.DisplayAlerts = False
    tmp.Delete
    Application.DisplayAlerts = a
    ws.Activate
End Sub

Private Sub Estado(ws As Worksheet, r As Long, texto As String)
    ws.Cells(r, B_EST).Value = texto
    ws.Cells(r, B_EST + 1).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Cells(r, B_EST + 1).Value = Now
End Sub

Private Sub IrA2(c As Range)
    On Error Resume Next
    c.Worksheet.Parent.Activate
    c.Worksheet.Activate
    c.Select
End Sub

' Para pruebas automáticas
Public Sub PruebaRuta(ruta As String)
    RutaControlPrueba = ruta
End Sub

Public Sub PruebaModo(sinMsg As Boolean)
    SinMensajes = sinMsg
End Sub

Public Function LeerAvisoKardex() As String
    LeerAvisoKardex = UltimoAviso
End Function


