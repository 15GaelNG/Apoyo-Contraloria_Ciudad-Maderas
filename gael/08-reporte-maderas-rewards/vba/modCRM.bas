Attribute VB_Name = "modCRM"
Option Explicit
'==============================================================
' Paso 1. Cargar pagos del CRM
' Lee la descarga del Historial del CRM, toma los pagos del usuario
' REFERIDO MADERAS REWARDS en estatus NUEVA, SIN SOLICITAR y los
' agrega al CONCENTRADO con la fecha del corte.
'==============================================================

Public Sub CargarCRM()
    Dim m As Long, y As Long, corte As Variant, ruta As String
    Dim wbO As Workbook, wsO As Worksheet, ws As Worksheet, wsC As Worksheet
    Dim filaEnc As Long, mapa() As Long, j As Long, r As Long, ult As Long, ultCol As Long
    Dim txtUsuario As String, txtEstatus As String, fila As String
    Dim existentes As Object, idp As String, dest As Long
    Dim agregados As Long, repetidos As Long, revisados As Long, total As Double

    If Not ValidaPeriodo(m, y) Then Exit Sub
    corte = CorteActual()
    If IsEmpty(corte) Then
        Aviso "Escribe en INICIO la FECHA DEL CORTE que vas a trabajar (ejemplo: 09/10/2026).", vbExclamation
        Exit Sub
    End If
    ruta = ElegirArchivo("Paso 1: elige la descarga del Historial del CRM")
    If ruta = "" Then Exit Sub

    On Error GoTo fallo
    Rapido True
    Avance "abriendo la descarga del CRM..."
    Set wbO = AbrirLibro(ruta)

    ' Busca la hoja y la fila de encabezados que traen LOTE e ID de pago
    For Each ws In wbO.Worksheets
        filaEnc = FilaEncabezadosCRM(ws)
        If filaEnc > 0 Then Set wsO = ws: Exit For
    Next ws
    If wsO Is Nothing Then
        wbO.Close False
        Rapido False
        Aviso "No reconoc" & ChrW(237) & " las columnas de este archivo (no encontr" & ChrW(233) & " ID PAGO y LOTE)." & vbCrLf & _
              "Revisa que sea la descarga del Historial del CRM o ajusta la tabla COLUMNAS DEL CRM en CONFIG.", vbExclamation
        Exit Sub
    End If

    mapa = MapaColumnas(wsO, filaEnc)
    txtUsuario = Normaliza(Cfg("Usuario del CRM a filtrar"))
    txtEstatus = Normaliza(Cfg("Estatus del CRM a filtrar"))

    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    Set existentes = CreateObject("Scripting.Dictionary")
    For r = FILA_DATOS To UltimaFilaConc()
        idp = Trim$(CStr(wsC.Cells(r, C_IDPAGO).Value))
        If Len(idp) > 0 Then existentes(idp) = r
    Next r

    ult = wsO.UsedRange.Row + wsO.UsedRange.Rows.Count - 1
    ultCol = wsO.UsedRange.Column + wsO.UsedRange.Columns.Count - 1
    dest = UltimaFilaConc() + 1
    If dest < FILA_DATOS Then dest = FILA_DATOS

    For r = filaEnc + 1 To ult
        fila = ""
        For j = 1 To ultCol
            If Not IsError(wsO.Cells(r, j).Value) Then fila = fila & "|" & CStr(wsO.Cells(r, j).Value)
        Next j
        fila = Normaliza(fila)
        If Len(Replace(fila, "|", "")) = 0 Then GoTo siguiente
        revisados = revisados + 1
        If Len(txtUsuario) > 0 And InStr(fila, txtUsuario) = 0 Then GoTo siguiente
        If Len(txtEstatus) > 0 And InStr(fila, txtEstatus) = 0 Then GoTo siguiente

        idp = Trim$(CStr(wsO.Cells(r, mapa(C_IDPAGO)).Value))
        If existentes.Exists(idp) Then repetidos = repetidos + 1: GoTo siguiente

        EscribeFila wsC, dest, wsO, r, mapa, corte
        existentes(idp) = dest
        total = total + wsC.Cells(dest, C_SOL).Value
        agregados = agregados + 1
        dest = dest + 1
siguiente:
    Next r
    wbO.Close False
    Set wbO = Nothing

    FormatoConcentrado
    Rapido False
    Estado 1, IIf(agregados > 0, "Listo: " & agregados & " pagos del corte " & FechaTexto(corte), "Sin pagos nuevos")
    If gModoPrueba Then Exit Sub
    IrConcentrado
    Aviso "Listo. Agregu" & ChrW(233) & " " & agregados & " pagos al CONCENTRADO (corte " & FechaTexto(corte) & ")." & vbCrLf & _
          "Monto solicitado: " & Format$(total, "$#,##0.00") & vbCrLf & _
          IIf(repetidos > 0, repetidos & " pagos ya estaban en el CONCENTRADO y no se repitieron." & vbCrLf, "") & vbCrLf & _
          "Revisa las filas. Si alg" & ChrW(250) & "n pago no va en este corte, borra su fila completa." & vbCrLf & _
          "Sigue con el paso 2 (Excel del portal).", vbInformation
    Exit Sub
fallo:
    Rapido False
    On Error Resume Next
    If Not wbO Is Nothing Then wbO.Close False
    Aviso "Ocurri" & ChrW(243) & " un problema al leer la descarga del CRM: " & Err.Description, vbCritical
End Sub

Private Function FilaEncabezadosCRM(ByVal ws As Worksheet) As Long
    Dim r As Long
    For r = 1 To 15
        If ColumnaDe(ws, r, NombresCRM(C_IDPAGO)) > 0 And ColumnaDe(ws, r, NombresCRM(C_LOTE)) > 0 Then
            FilaEncabezadosCRM = r: Exit Function
        End If
    Next r
End Function

Public Function NombresCRM(ByVal col As Long) As String
    ' Nombres posibles de la columna en el CRM (tabla COLUMNAS DEL CRM de CONFIG)
    Dim ws As Worksheet, ini As Long, r As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_CONFIG)
    ini = ws.Range("TablaColumnasCRM").Row + 1
    For r = ini To ini + 60
        If Len(CStr(ws.Cells(r, 1).Value)) = 0 Then Exit For
        If CLng(ws.Cells(r, 1).Value) = col Then
            NombresCRM = CStr(ws.Cells(r, 2).Value) & "|" & CStr(ws.Cells(r, 3).Value)
            Exit Function
        End If
    Next r
    NombresCRM = Encabezados()(col - 1)
End Function

Private Function MapaColumnas(ByVal ws As Worksheet, ByVal filaEnc As Long) As Long()
    Dim mapa() As Long, c As Long
    ReDim mapa(1 To C_ULTIMA)
    For c = C_IDPAGO To C_REGIMEN
        If c <> C_IMP And c <> C_DESC2 And c <> C_TOTAL Then mapa(c) = ColumnaDe(ws, filaEnc, NombresCRM(c))
    Next c
    MapaColumnas = mapa
End Function

Private Sub EscribeFila(ByVal wsC As Worksheet, ByVal dest As Long, ByVal wsO As Worksheet, ByVal r As Long, _
                        mapa() As Long, ByVal corte As Variant)
    Dim c As Long, v As Variant
    wsC.Cells(dest, C_CORTE).Value = corte
    wsC.Cells(dest, C_VALID).Value = Cfg("Texto de la columna VALIDACION")
    For c = C_IDPAGO To C_REGIMEN
        If mapa(c) > 0 Then
            v = wsO.Cells(r, mapa(c)).Value
            If IsError(v) Then v = ""
            Select Case c
                Case C_PRECIO, C_TOTCOM, C_PAGCLI, C_SOL, C_DESC
                    If Len(Trim$(CStr(v))) > 0 Then v = ANum(v) Else v = Empty
                Case 23 ' PORCENTAJE
                    If Len(Trim$(CStr(v))) > 0 Then
                        v = ANum(v)
                        If v > 1 Then v = v / 100
                    End If
                Case C_IDPAGO, C_IDLOTE, C_IDCLI, C_REF, 27
                    If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then v = CDbl(v)
            End Select
            wsC.Cells(dest, c).Value = v
        End If
    Next c
    If Len(CStr(wsC.Cells(dest, C_IDUNICO).Value)) = 0 And Len(CStr(wsC.Cells(dest, C_IDLOTE).Value)) > 0 Then
        wsC.Cells(dest, C_IDUNICO).Value = "'" & wsC.Cells(dest, C_IDLOTE).Value & "-" & wsC.Cells(dest, C_IDCLI).Value
    End If
    If Len(CStr(wsC.Cells(dest, C_REGIMEN).Value)) = 0 Then wsC.Cells(dest, C_REGIMEN).Value = Cfg("R" & ChrW(233) & "gimen si el CRM no lo trae")
    PoneFormulas wsC, dest
End Sub

Public Sub PoneFormulas(ByVal ws As Worksheet, ByVal r As Long)
    ' IMPUESTO usa la SEDE (columna Y). TOTAL A PAGAR se redondea a 2 decimales.
    ws.Cells(r, C_IMP).Formula = "=IF(AG" & r & "<>""SINDICATO"",0,IF(OR(Y" & r & "=""Canc" & ChrW(250) & "n"",Y" & r & "=""Estado de M" & ChrW(233) & "xico Norte""," & _
        "Y" & r & "=""Ciudad de M" & ChrW(233) & "xico"",Y" & r & "=""Estado de M" & ChrW(233) & "xico Oriente"",Y" & r & "=""Estado de M" & ChrW(233) & "xico Occidente""," & _
        "Y" & r & "=""Santa Fe""),0.04,0.03))"
    ws.Cells(r, C_DESC2).Formula = "=ROUND((P" & r & "-Q" & r & ")*R" & r & ",2)"
    ws.Cells(r, C_TOTAL).Formula = "=ROUND((P" & r & "-Q" & r & ")-S" & r & ",2)"
End Sub

Public Sub FormatoConcentrado()
    Dim ws As Worksheet, u As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_CONC)
    u = UltimaFilaConc()
    If u < FILA_DATOS Then u = FILA_DATOS
    ws.Range(ws.Cells(FILA_DATOS, 1), ws.Cells(u, C_ULTIMA)).Font.Size = 9
    ws.Range("A" & FILA_DATOS & ":A" & u).NumberFormat = "dd-mm-yyyy"
    ws.Range("C" & FILA_DATOS & ":C" & u).NumberFormat = "0"
    ws.Range("G" & FILA_DATOS & ":G" & u).NumberFormat = "0"
    ws.Range("I" & FILA_DATOS & ":I" & u).NumberFormat = "0"
    ws.Range("K" & FILA_DATOS & ":K" & u).NumberFormat = "0"
    ws.Range("L" & FILA_DATOS & ":Q" & u).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
    ws.Range("M" & FILA_DATOS & ":M" & u).NumberFormat = "General"
    ws.Range("R" & FILA_DATOS & ":R" & u).NumberFormat = "0%"
    ws.Range("S" & FILA_DATOS & ":T" & u).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
    ws.Range("W" & FILA_DATOS & ":W" & u).NumberFormat = "0.0%"
    ws.Range("AL" & FILA_DATOS & ":AL" & u).NumberFormat = "@"
End Sub
