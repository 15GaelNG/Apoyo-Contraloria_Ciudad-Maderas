Attribute VB_Name = "Reporte160Dias"
'==============================================================================
' Reporte de lotes con más de 160 días (apartado -> estatus 9)
'
' Automatiza el procedimiento manual:
'   1. Quita la hora a FECHA DE APARTADO, FECHA DE ESTATUS 9 y FECHA DE REUBICACIÓN
'      (equivale a FECHANUMERO).
'   2. FECHA INICIO = fecha de reubicación si existe; si no, fecha de apartado
'      (la fecha original no se sobrescribe).
'   3. DÍAS TRANSCURRIDOS = estatus 9 - fecha inicio.
'   4. Filtra el mes revisado en la fecha de estatus 9 y el tipo de proceso "Normal".
'   5. Clasifica por rango y marca Postventa y anomalías.
'   6. Guarda un libro de evidencia en la carpeta "Revisiones" y, si hay casos,
'      agrega la hoja "Correo" con el borrador para Dirección Comercial.
'==============================================================================
Option Explicit

Private Const UMBRAL_DEFECTO As Long = 160
Private Const N_EXTRA As Long = 10

' Columnas agregadas (posición relativa después de las columnas originales)
Private Const X_APARTADO As Long = 1
Private Const X_ESTATUS9 As Long = 2
Private Const X_REUBIC As Long = 3
Private Const X_INICIO As Long = 4
Private Const X_USO_REUB As Long = 5
Private Const X_DIAS As Long = 6
Private Const X_RANGO As Long = 7
Private Const X_POSTVENTA As Long = 8
Private Const X_MES As Long = 9
Private Const X_OBS As Long = 10

'------------------------------------------------------------------------------
' Macro principal (botón de la hoja Inicio)
'------------------------------------------------------------------------------
Public Sub GenerarReporte160Dias()
    Dim ruta As Variant, mes As String, res As String

    ruta = Application.GetOpenFilename( _
        "Archivos de Excel (*.xlsx;*.xls;*.xlsm),*.xlsx;*.xls;*.xlsm", , _
        "Selecciona el export de Estatus 9 del CRM")
    If VarType(ruta) = vbBoolean Then Exit Sub

    mes = InputBox("Mes a revisar en formato AAAA-MM." & vbCrLf & _
                   "Por defecto, el mes anterior:", "Reporte +160 días", _
                   Format$(DateSerial(Year(Date), Month(Date) - 1, 1), "yyyy-mm"))
    If Len(mes) = 0 Then Exit Sub

    res = ProcesarArchivo(CStr(ruta), mes, LeerUmbral(), False)
    If Len(res) > 0 Then MsgBox res, vbInformation, "Reporte +160 días"
End Sub

'------------------------------------------------------------------------------
' Hace todo el cálculo. Devuelve un resumen en texto.
' silencioso = True: no deja abierto el libro de resultados (para pruebas).
'------------------------------------------------------------------------------
Public Function ProcesarArchivo(ByVal ruta As String, ByVal mes As String, _
                                ByVal umbral As Long, ByVal silencioso As Boolean) As String
    Dim wbSrc As Workbook, ws As Worksheet, wbOut As Workbook
    Dim datos As Variant, out() As Variant
    Dim ultFila As Long, ultCol As Long, filaEnc As Long
    Dim cTipo As Long, cApart As Long, cE9 As Long, cReub As Long, cGer As Long, cCom As Long
    Dim i As Long, j As Long, k As Long, nCols As Long
    Dim iniMes As Long, finMes As Long
    Dim fA As Variant, fE As Variant, fR As Variant, fI As Variant
    Dim obs As String, dias As Variant
    Dim idxNorm() As Long, nNorm As Long
    Dim idxCasos() As Long, nCasos As Long
    Dim idx90() As Long, n90 As Long
    Dim idxAnom() As Long, nAnom As Long
    Dim maxDias As Variant, meses As String, carpeta As String, archivo As String
    Dim resumen As String, resultado As String

    On Error GoTo Fallo

    ' --- Mes a revisar ---
    mes = Trim$(mes)
    If Not mes Like "####-##" Then
        ProcesarArchivo = "El mes debe tener el formato AAAA-MM (por ejemplo 2026-10)."
        Exit Function
    End If
    iniMes = CLng(DateSerial(CLng(Left$(mes, 4)), CLng(Right$(mes, 2)), 1))
    finMes = CLng(DateSerial(CLng(Left$(mes, 4)), CLng(Right$(mes, 2)) + 1, 1)) - 1

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' --- Leer el export ---
    Set wbSrc = Workbooks.Open(Filename:=ruta, ReadOnly:=True, UpdateLinks:=0)
    Set ws = wbSrc.Worksheets(1)
    ultFila = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    ultCol = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    datos = ws.Range(ws.Cells(1, 1), ws.Cells(ultFila, ultCol)).Value
    wbSrc.Close SaveChanges:=False
    Set wbSrc = Nothing

    ' --- Encabezado y columnas ---
    For i = 1 To Application.Min(15, ultFila)
        For j = 1 To ultCol
            If Norm(datos(i, j)) = "TIPO DE PROCESO" Then filaEnc = i: Exit For
        Next j
        If filaEnc > 0 Then Exit For
    Next i
    If filaEnc = 0 Then Err.Raise vbObjectError + 1, , "No encontré el encabezado 'TIPO DE PROCESO' en el archivo."

    For j = 1 To ultCol
        Select Case Norm(datos(filaEnc, j))
            Case "TIPO DE PROCESO": cTipo = j
            Case "FECHA DE APARTADO": cApart = j
            Case "FECHA DE ESTATUS 9": cE9 = j
            Case "FECHA DE REUBICACION": cReub = j
            Case "GERENTE": cGer = j
            Case "COMENTARIO": cCom = j
        End Select
    Next j
    If cApart = 0 Or cE9 = 0 Then Err.Raise vbObjectError + 2, , _
        "Faltan las columnas FECHA DE APARTADO o FECHA DE ESTATUS 9 en el archivo."

    ' --- Calcular ---
    nCols = ultCol + N_EXTRA
    ReDim out(1 To ultFila - filaEnc + 1, 1 To nCols)
    For j = 1 To ultCol: out(1, j) = Trim$(CStr(datos(filaEnc, j))): Next j
    out(1, ultCol + X_APARTADO) = "APARTADO (sin hora)"
    out(1, ultCol + X_ESTATUS9) = "ESTATUS 9 (sin hora)"
    out(1, ultCol + X_REUBIC) = "REUBICACIÓN (sin hora)"
    out(1, ultCol + X_INICIO) = "FECHA INICIO"
    out(1, ultCol + X_USO_REUB) = "SE USÓ REUBICACIÓN"
    out(1, ultCol + X_DIAS) = "DÍAS TRANSCURRIDOS"
    out(1, ultCol + X_RANGO) = "RANGO"
    out(1, ultCol + X_POSTVENTA) = "POSTVENTA"
    out(1, ultCol + X_MES) = "MES ESTATUS 9"
    out(1, ultCol + X_OBS) = "OBSERVACIONES"

    ReDim idxNorm(1 To ultFila): ReDim idxCasos(1 To ultFila)
    ReDim idx90(1 To ultFila): ReDim idxAnom(1 To ultFila)
    k = 1
    For i = filaEnc + 1 To ultFila
        If FilaVacia(datos, i, ultCol) Then GoTo Siguiente
        k = k + 1
        For j = 1 To ultCol
            If IsError(datos(i, j)) Then out(k, j) = Empty Else out(k, j) = datos(i, j)
        Next j

        fA = ParseFecha(datos(i, cApart))
        fE = ParseFecha(datos(i, cE9))
        If cReub > 0 Then fR = ParseFecha(datos(i, cReub)) Else fR = Empty
        If IsEmpty(fR) Then fI = fA Else fI = fR

        If Not IsEmpty(fA) Then out(k, ultCol + X_APARTADO) = CDate(fA)
        If Not IsEmpty(fE) Then out(k, ultCol + X_ESTATUS9) = CDate(fE)
        If Not IsEmpty(fR) Then out(k, ultCol + X_REUBIC) = CDate(fR)
        If Not IsEmpty(fI) Then out(k, ultCol + X_INICIO) = CDate(fI)
        out(k, ultCol + X_USO_REUB) = IIf(IsEmpty(fR), "No", "Sí")

        dias = Empty
        If Not IsEmpty(fE) And Not IsEmpty(fI) Then dias = fE - fI
        out(k, ultCol + X_DIAS) = dias
        out(k, ultCol + X_RANGO) = Rango(dias)
        If Not IsEmpty(fE) Then out(k, ultCol + X_MES) = Format$(CDate(fE), "yyyy-mm")

        out(k, ultCol + X_POSTVENTA) = "No"
        If cGer > 0 Then If InStr(Norm(datos(i, cGer)), "POSTVENTA") > 0 Or InStr(Norm(datos(i, cGer)), "POST VENTA") > 0 Then out(k, ultCol + X_POSTVENTA) = "Sí"
        If cCom > 0 Then If InStr(Norm(datos(i, cCom)), "POSTVENTA") > 0 Or InStr(Norm(datos(i, cCom)), "POST VENTA") > 0 Then out(k, ultCol + X_POSTVENTA) = "Sí"

        obs = ""
        If IsEmpty(fA) Then obs = obs & "Sin fecha de apartado. "
        If IsEmpty(fE) Then obs = obs & "Sin fecha de estatus 9. "
        If Not IsEmpty(fR) And Not IsEmpty(fA) Then If fR < fA Then obs = obs & "Reubicación ANTERIOR al apartado. "
        If Not IsEmpty(dias) Then If dias < 0 Then obs = obs & "Días negativos. "
        out(k, ultCol + X_OBS) = Trim$(obs)
        If Len(obs) > 0 Then nAnom = nAnom + 1: idxAnom(nAnom) = k

        If Not IsEmpty(fE) Then
            If InStr(meses, Format$(CDate(fE), "yyyy-mm")) = 0 Then meses = meses & IIf(Len(meses) > 0, ", ", "") & Format$(CDate(fE), "yyyy-mm")
            If fE >= iniMes And fE <= finMes And cTipo > 0 Then
                If Norm(datos(i, cTipo)) = "NORMAL" Then
                    nNorm = nNorm + 1: idxNorm(nNorm) = k
                End If
            End If
        End If
Siguiente:
    Next i

    ' Ordenar normales por días (mayor a menor) y separar casos
    OrdenarPorDias idxNorm, nNorm, out, ultCol + X_DIAS
    For i = 1 To nNorm
        dias = out(idxNorm(i), ultCol + X_DIAS)
        If Not IsEmpty(dias) Then
            If IsEmpty(maxDias) Then maxDias = dias Else If dias > maxDias Then maxDias = dias
            If dias > umbral Then
                nCasos = nCasos + 1: idxCasos(nCasos) = idxNorm(i)
            ElseIf dias >= 90 Then
                n90 = n90 + 1: idx90(n90) = idxNorm(i)
            End If
        End If
    Next i

    ' --- Libro de resultados ---
    Set wbOut = Workbooks.Add(xlWBATWorksheet)
    wbOut.Worksheets(1).Name = "Resumen"
    EscribirHoja wbOut, "Casos +" & umbral, out, idxCasos, nCasos, nCols, ultCol, True
    EscribirHoja wbOut, "Rango 90-" & umbral, out, idx90, n90, nCols, ultCol, False
    EscribirHoja wbOut, "Normales del mes", out, idxNorm, nNorm, nCols, ultCol, False
    EscribirHoja wbOut, "Anomalías", out, idxAnom, nAnom, nCols, ultCol, False
    EscribirHoja wbOut, "Datos calculados", out, Nothing, k - 1, nCols, ultCol, False

    If nCasos > 0 Then
        resultado = "HAY CASOS PARA REVISAR"
    Else
        resultado = "Sin casos: no hay nada que reportar"
    End If

    With wbOut.Worksheets("Resumen")
        .Range("A1:B1").Value = Array("Concepto", "Valor")
        .Range("A2:B2").Value = Array("Archivo de origen", Mid$(ruta, InStrRev(ruta, "\") + 1))
        .Range("A3").Value = "Fecha de la revisión": .Range("B3").Value = Date
        .Range("A4:B4").Value = Array("Mes revisado (fecha de estatus 9)", "'" & mes)
        .Range("A5:B5").Value = Array("Meses presentes en el archivo", "'" & IIf(Len(meses) > 0, meses, "—"))
        .Range("A6:B6").Value = Array("Registros en el export", k - 1)
        .Range("A7:B7").Value = Array("Ventas normales del mes revisado", nNorm)
        .Range("A8:B8").Value = Array("Máximo de días", IIf(IsEmpty(maxDias), "—", maxDias))
        .Range("A9:B9").Value = Array("Casos con más de " & umbral & " días", nCasos)
        .Range("A10:B10").Value = Array("Casos de 90 a " & umbral & " días", n90)
        .Range("A11:B11").Value = Array("Registros con anomalías", nAnom)
        .Range("A12:B12").Value = Array("Resultado", resultado)
        .Range("B3").NumberFormat = "dd/mm/yyyy"
        .Range("B2:B12").HorizontalAlignment = xlLeft
        FormatoEncabezado .Range("A1:B1")
        .Range("A12:B12").Font.Bold = True
        If nCasos > 0 Then .Range("B12").Font.Color = RGB(192, 0, 0)
        If nNorm = 0 Then
            .Range("A14").Value = "AVISO: el archivo no trae ventas normales con estatus 9 en " & mes & _
                                  ". Revisa que se haya descargado el periodo correcto."
            .Range("A14").Font.Color = RGB(192, 0, 0)
        End If
        .Columns("A:B").AutoFit
    End With

    If nCasos > 0 Then HojaCorreo wbOut, out, idxCasos, nCasos, ultCol, datos, filaEnc, mes, umbral
    wbOut.Worksheets("Resumen").Activate

    ' --- Guardar evidencia ---
    carpeta = ThisWorkbook.Path & Application.PathSeparator & "Revisiones"
    If Len(Dir$(carpeta, vbDirectory)) = 0 Then MkDir carpeta
    archivo = carpeta & Application.PathSeparator & "Revision_160dias_" & mes & ".xlsx"
    wbOut.SaveAs Filename:=archivo, FileFormat:=xlOpenXMLWorkbook
    If silencioso Then wbOut.Close SaveChanges:=False

    resumen = "Mes revisado: " & mes & "   (umbral " & umbral & " días)" & vbCrLf & _
              "Ventas normales del mes: " & nNorm & vbCrLf & _
              "Máximo de días: " & IIf(IsEmpty(maxDias), "—", maxDias) & vbCrLf & _
              "Casos con más de " & umbral & " días: " & nCasos & vbCrLf & _
              "Casos de 90 a " & umbral & " días: " & n90 & vbCrLf & _
              "Registros con anomalías: " & nAnom & vbCrLf & vbCrLf & resultado
    If nNorm = 0 Then resumen = resumen & vbCrLf & vbCrLf & _
        "AVISO: no hay ventas normales con estatus 9 en ese mes. ¿Se descargó el periodo correcto?" & _
        vbCrLf & "Meses en el archivo: " & meses
    If nCasos > 0 Then resumen = resumen & vbCrLf & "Revisa la hoja 'Correo' con el borrador para Dirección Comercial."
    resumen = resumen & vbCrLf & vbCrLf & "Evidencia guardada en:" & vbCrLf & archivo
    ProcesarArchivo = resumen

Salida:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Function
Fallo:
    ProcesarArchivo = "Error: " & Err.Description
    If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
    Resume Salida
End Function

'------------------------------------------------------------------------------
' Auxiliares
'------------------------------------------------------------------------------
Private Function LeerUmbral() As Long
    On Error Resume Next
    LeerUmbral = CLng(ThisWorkbook.Names("Umbral").RefersToRange.Value)
    If LeerUmbral <= 0 Then LeerUmbral = UMBRAL_DEFECTO
End Function

Private Function Norm(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    s = UCase$(Trim$(Replace(CStr(v), ChrW(160), " ")))
    s = Replace(s, ChrW(193), "A"): s = Replace(s, ChrW(201), "E")
    s = Replace(s, ChrW(205), "I"): s = Replace(s, ChrW(211), "O")
    s = Replace(s, ChrW(218), "U"): s = Replace(s, ChrW(220), "U")
    s = Replace(s, ChrW(209), "N")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    Norm = s
End Function

' Convierte texto o fecha con hora a número de fecha sin hora. "NO APLICA" -> Empty.
Private Function ParseFecha(ByVal v As Variant) As Variant
    Dim s As String, n As String
    ParseFecha = Empty
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then ParseFecha = CLng(Int(CDbl(v))): Exit Function
    If IsNumeric(v) And VarType(v) <> vbString Then
        If v > 1000 Then ParseFecha = CLng(Int(CDbl(v)))
        Exit Function
    End If
    s = Trim$(CStr(v)): n = Norm(s)
    If n = "" Or n = "NO APLICA" Or n = "N/A" Or n = "NA" Or n = "-" Then Exit Function
    If s Like "####-##-##*" Then
        ParseFecha = CLng(DateSerial(CLng(Left$(s, 4)), CLng(Mid$(s, 6, 2)), CLng(Mid$(s, 9, 2))))
    ElseIf s Like "##/##/####*" Then
        ParseFecha = CLng(DateSerial(CLng(Mid$(s, 7, 4)), CLng(Mid$(s, 4, 2)), CLng(Left$(s, 2))))
    ElseIf IsDate(s) Then
        ParseFecha = CLng(Int(CDbl(CDate(s))))
    End If
End Function

Private Function Rango(ByVal dias As Variant) As String
    If IsEmpty(dias) Then
        Rango = "Sin dato"
    ElseIf dias >= 161 Then
        Rango = "161 o más (confirmar con Dir. Comercial)"
    ElseIf dias >= 90 Then
        Rango = "90 a 160 (penalización estipulada)"
    Else
        Rango = "Hasta 89"
    End If
End Function

Private Function FilaVacia(datos As Variant, ByVal i As Long, ByVal nCols As Long) As Boolean
    Dim j As Long
    For j = 1 To nCols
        If Not IsError(datos(i, j)) Then
            If Len(Trim$(CStr(datos(i, j)))) > 0 Then Exit Function
        End If
    Next j
    FilaVacia = True
End Function

Private Sub OrdenarPorDias(idx() As Long, ByVal n As Long, out() As Variant, ByVal colDias As Long)
    Dim i As Long, j As Long, t As Long, a As Double, b As Double
    For i = 2 To n
        t = idx(i): j = i - 1
        a = ValorDias(out(t, colDias))
        Do While j >= 1
            b = ValorDias(out(idx(j), colDias))
            If b >= a Then Exit Do
            idx(j + 1) = idx(j): j = j - 1
        Loop
        idx(j + 1) = t
    Next i
End Sub

Private Function ValorDias(ByVal v As Variant) As Double
    If IsEmpty(v) Then ValorDias = -1E+30 Else ValorDias = CDbl(v)
End Function

' Escribe en una hoja nueva el encabezado + las filas indicadas (o todas si idx es Nothing)
Private Sub EscribirHoja(wb As Workbook, ByVal nombre As String, out() As Variant, idx As Variant, _
                         ByVal n As Long, ByVal nCols As Long, ByVal ultCol As Long, ByVal esCasos As Boolean)
    Dim ws As Worksheet, arr() As Variant, i As Long, j As Long, extra As Long, f As Long
    If esCasos Then extra = 2
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = Left$(nombre, 31)

    ReDim arr(1 To n + 1, 1 To nCols + extra)
    For i = 0 To n
        If i = 0 Then
            f = 1
        ElseIf IsObject(idx) Then
            f = i + 1
        Else
            f = idx(i)
        End If
        For j = 1 To nCols: arr(i + 1, j) = out(f, j): Next j
        If esCasos Then
            If i = 0 Then
                arr(1, nCols + 1) = "RESIDENCIA (revisar depósito de seriedad)"
                arr(1, nCols + 2) = "¿SE REPORTA?"
            ElseIf out(f, ultCol + X_POSTVENTA) = "Sí" Then
                arr(i + 1, nCols + 2) = "No: consultar a Contraloría Postventa"
            Else
                arr(i + 1, nCols + 2) = "Pendiente de validar residencia"
            End If
        End If
    Next i

    With ws.Range("A1").Resize(n + 1, nCols + extra)
        .Value = arr
        ws.Range(ws.Cells(2, ultCol + X_APARTADO), ws.Cells(n + 1, ultCol + X_INICIO)).NumberFormat = "dd/mm/yyyy"
        FormatoEncabezado .Rows(1)
        ws.Range(ws.Cells(1, ultCol + 1), ws.Cells(1, nCols + extra)).Interior.Color = RGB(197, 90, 17)
        .AutoFilter
        .Columns.AutoFit
    End With
    For j = 1 To nCols + extra
        If ws.Columns(j).ColumnWidth > 50 Then ws.Columns(j).ColumnWidth = 50
    Next j
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
    On Error GoTo 0
End Sub

Private Sub FormatoEncabezado(r As Range)
    r.Font.Bold = True
    r.Font.Color = RGB(255, 255, 255)
    r.Interior.Color = RGB(31, 78, 120)
End Sub

Private Function ColPorNombre(datos As Variant, ByVal filaEnc As Long, ByVal nombre As String) As Long
    Dim j As Long
    For j = LBound(datos, 2) To UBound(datos, 2)
        If Norm(datos(filaEnc, j)) = nombre Then ColPorNombre = j: Exit Function
    Next j
End Function

Private Sub HojaCorreo(wb As Workbook, out() As Variant, idx() As Long, ByVal n As Long, ByVal ultCol As Long, _
                       datos As Variant, ByVal filaEnc As Long, ByVal mes As String, ByVal umbral As Long)
    Dim ws As Worksheet, cols As Variant, titulos As Variant, i As Long, j As Long, c As Long, fila As Long
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets("Resumen"))
    ws.Name = "Correo"
    ws.Range("A1").Value = "Asunto: Lotes con más de " & umbral & " días para ingreso de contrato – " & mes
    ws.Range("A1").Font.Bold = True
    ws.Range("A3").Value = "Buen día,"
    ws.Range("A5").Value = "En la revisión de contratos ingresados (estatus 9) durante " & mes & _
        ", los siguientes lotes de venta normal superaron los " & umbral & _
        " días entre el apartado y el ingreso del contrato:"

    titulos = Array("PROYECTO", "LOTE", "CLIENTE", "GERENTE", "FECHA INICIO", "ESTATUS 9", "DÍAS")
    cols = Array(ColPorNombre(datos, filaEnc, "PROYECTO"), ColPorNombre(datos, filaEnc, "LOTE"), _
                 ColPorNombre(datos, filaEnc, "CLIENTE"), ColPorNombre(datos, filaEnc, "GERENTE"), _
                 ultCol + X_INICIO, ultCol + X_ESTATUS9, ultCol + X_DIAS)
    fila = 7
    For j = 0 To UBound(titulos): ws.Cells(fila, j + 1).Value = titulos(j): Next j
    FormatoEncabezado ws.Range(ws.Cells(fila, 1), ws.Cells(fila, UBound(titulos) + 1))
    For i = 1 To n
        For j = 0 To UBound(cols)
            c = cols(j)
            If c > 0 Then ws.Cells(fila + i, j + 1).Value = out(idx(i), c)
        Next j
    Next i
    ws.Range(ws.Cells(fila + 1, 5), ws.Cells(fila + n, 6)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(fila, 1), ws.Cells(fila + n, UBound(titulos) + 1)).Borders.LineStyle = xlContinuous

    fila = fila + n + 2
    ws.Cells(fila, 1).Value = "Con base en la autorización de ingreso de contratos y expedientes vigente desde el " & _
        "01/11/2020, le solicito confirmar el monto de penalización que se aplicará a los comisionistas."
    ws.Cells(fila + 2, 1).Value = "Saludos."
    ws.Cells(fila + 4, 1).Value = "ANTES DE ENVIAR: quitar los lotes de clientes extranjeros y los de Postventa."
    ws.Cells(fila + 4, 1).Font.Color = RGB(192, 0, 0)
    ws.Range("B:G").Columns.AutoFit
    ws.Columns("A").ColumnWidth = 18
End Sub
