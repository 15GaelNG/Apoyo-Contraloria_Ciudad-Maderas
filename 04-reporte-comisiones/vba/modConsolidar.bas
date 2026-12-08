Attribute VB_Name = "modConsolidar"
Option Explicit
'==============================================================
' PASO 2 - Consolidar: lee la hoja CONCENTRADO de cada validacion
' marcada con SI y arma el concentrado del mes (formato de Victor).
'==============================================================

Private mOut() As Variant
Private mN As Long

Public Sub Consolidar()
    Dim m As Long, y As Long, wsA As Worksheet, wsC As Worksheet
    Dim r As Long, ultima As Long, total As Long, hechos As Long
    Dim ruta As String, tipo As String, prod As String, grupo As String
    Dim leidas As Long, suma As Double, errores As String, msg As String

    If Not ValidaPeriodo(m, y) Then Exit Sub
    Set wsA = ThisWorkbook.Worksheets(HOJA_ARCHIVOS)
    ultima = wsA.Cells(wsA.Rows.Count, A_ARCHIVO).End(xlUp).Row
    total = ContarIncluidos()
    If total = 0 Then
        Aviso "No hay archivos marcados con SI en la hoja ARCHIVOS." & vbCrLf & "Primero da clic en  1. Buscar validaciones del mes.", vbExclamation, "Reporte de Comisiones"
        Exit Sub
    End If
    If Aviso("Se van a leer " & total & " archivos de validación de " & NombreMes(m) & " " & y & "." & vbCrLf & _
              "Puede tardar varios minutos (los archivos de Internomex son grandes)." & vbCrLf & vbCrLf & "¿Continuar?", _
              vbQuestion + vbYesNo, "Paso 2 - Consolidar") = vbNo Then Exit Sub

    On Error GoTo Falla
    Rapido True
    ReDim mOut(1 To 11, 1 To 1000)
    mN = 0
    For r = 5 To ultima
        If Normaliza(CStr(wsA.Cells(r, A_INCLUIR).Value)) = "SI" Then
            hechos = hechos + 1
            ruta = CStr(wsA.Cells(r, A_RUTA).Value)
            tipo = CStr(wsA.Cells(r, A_TIPO).Value)
            prod = CStr(wsA.Cells(r, A_PRODUCTO).Value)
            grupo = CStr(wsA.Cells(r, A_GRUPO).Value)
            Avance "leyendo " & hechos & " de " & total & ": " & wsA.Cells(r, A_ARCHIVO).Value
            leidas = 0: suma = 0
            msg = LeeArchivo(ruta, tipo, prod, grupo, leidas, suma)
            wsA.Cells(r, A_FILAS).Value = leidas
            wsA.Cells(r, A_MONTO).Value = suma
            If Len(msg) > 0 Then
                wsA.Cells(r, A_OBS).Value = "ERROR: " & msg
                errores = errores & vbCrLf & "- " & wsA.Cells(r, A_ARCHIVO).Value & ": " & msg
            End If
        End If
    Next r

    ' Vacia resultados en CONCENTRADO
    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    LimpiaConcentrado wsC
    If mN > 0 Then
        Dim res() As Variant, i As Long, j As Long
        ReDim res(1 To mN, 1 To 11)
        For i = 1 To mN
            For j = 1 To 11
                res(i, j) = mOut(j, i)
            Next j
        Next i
        wsC.Range(wsC.Cells(FILA_DATOS, 1), wsC.Cells(FILA_DATOS + mN - 1, 11)).Value = res
        FormatoConcentrado wsC, mN
    End If
    Rapido False

    Estado 2, mN & " filas consolidadas de " & hechos & " archivos" & IIf(Len(errores) > 0, " (con avisos)", "")
    Estado 3, "Pendiente"
    wsC.Activate
    wsC.Range("A" & FILA_DATOS).Select
    msg = "Listo: " & Format(mN, "#,##0") & " filas de " & hechos & " archivos." & vbCrLf & _
          "Total solicitado: " & Format(wsC.Range("E2").Value, "$#,##0.00")
    If Len(errores) > 0 Then msg = msg & vbCrLf & vbCrLf & "Archivos con aviso (revisa la columna OBSERVACIÓN en ARCHIVOS):" & errores
    msg = msg & vbCrLf & vbCrLf & "Siguiente: baja la base del CRM con el favorito y da clic en  3. Cotejar con CRM."
    Aviso msg, IIf(Len(errores) > 0, vbExclamation, vbInformation), "Paso 2 terminado"
    Exit Sub
Falla:
    Rapido False
    Aviso "Ocurrió un problema al consolidar: " & Err.Description, vbCritical, "Reporte de Comisiones"
End Sub

Public Sub LimpiaConcentrado(ByVal wsC As Worksheet)
    Dim u As Long
    If wsC.AutoFilterMode Then wsC.AutoFilter.ShowAllData
    u = wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row
    If u >= FILA_DATOS Then wsC.Range(wsC.Cells(FILA_DATOS, 1), wsC.Cells(u, 11)).Clear
End Sub

Public Sub FormatoConcentrado(ByVal wsC As Worksheet, ByVal n As Long)
    With wsC.Range(wsC.Cells(FILA_DATOS, 1), wsC.Cells(FILA_DATOS + n - 1, 11))
        .Font.Name = "Calibri"
        .Font.Size = 9
    End With
    wsC.Range(wsC.Cells(FILA_DATOS, C_SOL), wsC.Cells(FILA_DATOS + n - 1, C_SOL)).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
End Sub

Private Sub Agrega(ByVal id As Variant, ByVal proy As Variant, ByVal cond As Variant, ByVal lote As Variant, _
                   ByVal monto As Variant, ByVal prod As String, ByVal valid As String, ByVal est As String, ByVal grupo As String)
    mN = mN + 1
    If mN > UBound(mOut, 2) Then ReDim Preserve mOut(1 To 11, 1 To UBound(mOut, 2) * 2)
    mOut(C_ID, mN) = id
    mOut(C_PROY, mN) = proy
    mOut(C_COND, mN) = cond
    mOut(C_LOTE, mN) = LimpiaLote(lote)
    mOut(C_SOL, mN) = monto
    mOut(C_PROD, mN) = prod
    mOut(C_VAL, mN) = valid
    mOut(C_EST, mN) = est
    mOut(C_COM, mN) = Empty
    mOut(C_RES, mN) = Empty
    mOut(C_GRUPO, mN) = grupo
End Sub

Private Function LimpiaLote(ByVal lote As Variant) As Variant
    ' Algunas validaciones de OOAM traen el lote como
    ' "LOTES: CDMQRO-NARH-084OOAM: CDMQRO-NARO-084"; se deja solo el lote
    ' del terreno (CDMQRO-NARH-084), igual que en el reporte de Victor.
    Dim t As String, p As Long
    LimpiaLote = lote
    If IsError(lote) Or IsEmpty(lote) Then Exit Function
    t = Trim$(CStr(lote))
    If UCase$(Left$(t, 6)) <> "LOTES:" Then Exit Function
    t = Trim$(Mid$(t, 7))
    p = InStr(1, t, "OOAM:", vbTextCompare)
    If p > 0 Then t = Trim$(Left$(t, p - 1))
    LimpiaLote = t
End Function

Private Function LeeArchivo(ByVal ruta As String, ByVal tipo As String, ByVal prod As String, ByVal grupo As String, _
                            ByRef leidas As Long, ByRef suma As Double) As String
    Dim wb As Workbook, nombreVal As String, intento As Long, rutaAbrir As String, temporal As String
    nombreVal = SinExtension(Mid$(ruta, InStrRev(ruta, "\") + 1))
    rutaAbrir = ruta
    ' Excel no abre rutas de mas de 218 caracteres: en ese caso se lee una copia temporal (el original no se toca)
    If Len(ruta) > 210 Then
        temporal = Environ$("TEMP") & "\RC_" & Format(Now, "hhnnss") & "_" & Int(Rnd() * 100000) & Mid$(ruta, InStrRev(ruta, "."))
        On Error Resume Next
        FileCopy ruta, temporal
        If Err.Number = 0 Then rutaAbrir = temporal Else temporal = ""
        On Error GoTo 0
    End If
    ' Abre el archivo (con reintentos: a veces la red o un archivo abierto por otra persona tarda en responder)
    For intento = 1 To 3
        On Error Resume Next
        Set wb = Nothing
        Set wb = Workbooks.Open(Filename:=rutaAbrir, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, Notify:=False, AddToMru:=False)
        On Error GoTo 0
        If Not wb Is Nothing Then Exit For
        Application.Wait Now + TimeSerial(0, 0, 3)
    Next intento
    If wb Is Nothing Then GoTo NoAbre
    On Error GoTo Falla
    Select Case tipo
        Case "GPH": LeeArchivo = LeeGPH(wb, prod, nombreVal, grupo, leidas, suma)
        Case "COMISIONES PERSONA": LeeArchivo = LeePersona(wb, prod, nombreVal, grupo, leidas, suma)
        Case Else
            ' Sales Force no trae hoja CONCENTRADO: sus ventas vienen en la hoja VENTAS SF
            If HojaExiste(wb, "CONCENTRADO") Is Nothing And Not HojaExiste(wb, "VENTAS SF") Is Nothing Then
                LeeArchivo = LeeSalesForce(wb, nombreVal, leidas, suma)
            Else
                LeeArchivo = LeeConcentrado(wb, prod, nombreVal, grupo, leidas, suma)
            End If
    End Select
    wb.Close SaveChanges:=False
    BorraTemporal temporal
    Exit Function
NoAbre:
    LeeArchivo = "no se pudo abrir el archivo después de 3 intentos (¿lo tiene abierto alguien más o no hay red?)"
    BorraTemporal temporal
    Exit Function
Falla:
    LeeArchivo = Err.Description
    On Error Resume Next
    wb.Close SaveChanges:=False
    BorraTemporal temporal
End Function

Private Sub BorraTemporal(ByVal temporal As String)
    If Len(temporal) = 0 Then Exit Sub
    On Error Resume Next
    SetAttr temporal, vbNormal
    Kill temporal
End Sub

Private Function LeeConcentrado(ByVal wb As Workbook, ByVal prod As String, ByVal nombreVal As String, ByVal grupo As String, _
                                ByRef leidas As Long, ByRef suma As Double) As String
    ' Hoja CONCENTRADO: encabezados en la fila 2 (se busca entre las filas 1 a 6)
    Dim ws As Worksheet, data As Variant, hr As Long, r As Long, ultima As Long, ultCol As Long
    Dim cId As Long, cPr As Long, cCo As Long, cLo As Long, cMo As Long, hdr As Variant
    Set ws = HojaExiste(wb, "CONCENTRADO")
    If ws Is Nothing Then LeeConcentrado = "no tiene hoja CONCENTRADO": Exit Function
    If ws.AutoFilterMode Then
        If ws.FilterMode Then ws.ShowAllData
    End If
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    ultCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If ultima < 3 Then LeeConcentrado = "la hoja CONCENTRADO está vacía": Exit Function
    For hr = 1 To 6
        hdr = ws.Range(ws.Cells(hr, 1), ws.Cells(hr, ultCol)).Value
        cId = BuscaColumna(hdr, "ID PAGO", "ID")
        cPr = BuscaColumna(hdr, "PROYECTO")
        If cId > 0 And cPr > 0 Then Exit For
    Next hr
    If cId = 0 Or cPr = 0 Then LeeConcentrado = "no encontré los encabezados ID / PROYECTO": Exit Function
    cCo = BuscaColumna(hdr, "CONDOMINIO")
    cLo = BuscaColumna(hdr, "LOTE", "NOMBRE LOTE")
    cMo = BuscaColumna(hdr, "SOLICITADO", "DISPERSADO", "TOTAL A PAGAR")
    If cMo = 0 Then LeeConcentrado = "no encontré la columna SOLICITADO / DISPERSADO / TOTAL A PAGAR": Exit Function
    If ultima <= hr Then Exit Function
    data = ws.Range(ws.Cells(hr + 1, 1), ws.Cells(ultima, ultCol)).Value
    For r = 1 To UBound(data, 1)
        If EsTexto(data(r, cId)) Then
            Agrega data(r, cId), data(r, cPr), Valor(data, r, cCo), Valor(data, r, cLo), data(r, cMo), prod, nombreVal, "", grupo
            leidas = leidas + 1
            If Not IsError(data(r, cMo)) Then
                If IsNumeric(data(r, cMo)) And Not IsEmpty(data(r, cMo)) Then suma = suma + CDbl(data(r, cMo))
            End If
        End If
    Next r
End Function

Private Function LeeSalesForce(ByVal wb As Workbook, ByVal nombreVal As String, _
                               ByRef leidas As Long, ByRef suma As Double) As String
    ' Sales Force: hoja VENTAS SF (encabezados en la fila 3). Igual que Victor:
    ' ID = Id Salesforce, PROYECTO = Desarrollo, monto = Importe de Recompensa,
    ' producto TERRENOS y estatus N/A (no se coteja contra el CRM).
    Dim ws As Worksheet, data As Variant, hr As Long, r As Long, ultima As Long, ultCol As Long
    Dim cId As Long, cPr As Long, cCo As Long, cLo As Long, cMo As Long, hdr As Variant
    Set ws = HojaExiste(wb, "VENTAS SF")
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    ultCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    For hr = 1 To 8
        hdr = ws.Range(ws.Cells(hr, 1), ws.Cells(hr, Application.Max(ultCol, 2))).Value
        cId = BuscaColumna(hdr, "ID SALESFORCE")
        cMo = BuscaColumna(hdr, "IMPORTE DE RECOMPENSA")
        If cId > 0 And cMo > 0 Then Exit For
    Next hr
    If cId = 0 Or cMo = 0 Then LeeSalesForce = "no encontré los encabezados Id Salesforce / Importe de Recompensa en la hoja VENTAS SF": Exit Function
    cPr = BuscaColumna(hdr, "DESARROLLO")
    cCo = BuscaColumna(hdr, "CONDOMINIO")
    cLo = BuscaColumna(hdr, "LOTE")
    If ultima <= hr Then Exit Function
    data = ws.Range(ws.Cells(hr + 1, 1), ws.Cells(ultima, ultCol)).Value
    For r = 1 To UBound(data, 1)
        If EsTexto(data(r, cId)) And Not IsError(data(r, cMo)) Then
            If IsNumeric(data(r, cMo)) And Len(CStr(data(r, cMo))) > 0 Then
                If CDbl(data(r, cMo)) <> 0 Then
                    Agrega data(r, cId), Valor(data, r, cPr), Valor(data, r, cCo), Valor(data, r, cLo), data(r, cMo), "TERRENOS", nombreVal, "N/A", "N/A"
                    leidas = leidas + 1
                    suma = suma + CDbl(data(r, cMo))
                End If
            End If
        End If
    Next r
End Function

Private Function EsTexto(ByVal v As Variant) As Boolean
    ' Verdadero si la celda tiene algo (y no es un error tipo #N/A)
    If IsError(v) Then
        EsTexto = False
    ElseIf IsEmpty(v) Then
        EsTexto = False
    Else
        EsTexto = Len(Trim$(CStr(v))) > 0
    End If
End Function

Private Function Valor(ByRef data As Variant, ByVal r As Long, ByVal c As Long) As Variant
    If c = 0 Then Valor = Empty Else Valor = data(r, c)
End Function

Private Function LeeGPH(ByVal wb As Workbook, ByVal prod As String, ByVal nombreVal As String, ByVal grupo As String, _
                        ByRef leidas As Long, ByRef suma As Double) As String
    ' GPH: la hoja del mes (encabezados en fila 1, columna TOTAL A PAGAR)
    Dim ws As Worksheet, data As Variant, r As Long, cMo As Long, cRef As Long, hdr As Variant
    Dim ultima As Long, ultCol As Long, encontrada As Boolean
    For Each ws In wb.Worksheets
        ultCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
        hdr = ws.Range(ws.Cells(1, 1), ws.Cells(1, Application.Max(ultCol, 2))).Value
        cMo = BuscaColumna(hdr, "TOTAL A PAGAR")
        cRef = BuscaColumna(hdr, "REFERENCIA DE LOTE")
        If cMo > 0 And cRef > 0 Then encontrada = True: Exit For
    Next ws
    If Not encontrada Then LeeGPH = "no encontré la hoja con REFERENCIA DE LOTE / TOTAL A PAGAR": Exit Function
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ultima < 2 Then Exit Function
    data = ws.Range(ws.Cells(2, 1), ws.Cells(ultima, ultCol)).Value
    For r = 1 To UBound(data, 1)
        If EsTexto(data(r, cRef)) And Not IsError(data(r, cMo)) Then
            If IsNumeric(data(r, cMo)) And Len(CStr(data(r, cMo))) > 0 Then
                Agrega "N/A", "QUERETARO", "QUERETARO", "QUERETARO", data(r, cMo), prod, nombreVal, "N/A", "N/A"
                leidas = leidas + 1
                suma = suma + CDbl(data(r, cMo))
            End If
        End If
    Next r
End Function

Private Function LeePersona(ByVal wb As Workbook, ByVal prod As String, ByVal nombreVal As String, ByVal grupo As String, _
                            ByRef leidas As Long, ByRef suma As Double) As String
    ' Ej. "COMISIONES - GASTON JURY AGUILAR": hoja COMISIONES, filas con monto en PENDIENTE
    Dim ws As Worksheet, data As Variant, hr As Long, r As Long, ultima As Long, ultCol As Long
    Dim cPr As Long, cCo As Long, cLo As Long, cMo As Long, cEs As Long, hdr As Variant, activo As Boolean
    Set ws = HojaExiste(wb, "COMISIONES")
    If ws Is Nothing Then LeePersona = "no tiene hoja COMISIONES": Exit Function
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    ultCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    For hr = 1 To 10
        hdr = ws.Range(ws.Cells(hr, 1), ws.Cells(hr, ultCol)).Value
        cPr = BuscaColumna(hdr, "PROYECTO")
        cMo = BuscaColumna(hdr, "PENDIENTE")
        If cPr > 0 And cMo > 0 Then Exit For
    Next hr
    If cPr = 0 Or cMo = 0 Then LeePersona = "no encontré los encabezados PROYECTO / PENDIENTE en la hoja COMISIONES": Exit Function
    cCo = BuscaColumna(hdr, "CONDOMINIO")
    cLo = BuscaColumna(hdr, "LOTE")
    cEs = BuscaColumna(hdr, "ESTATUS COMISION")
    If ultima <= hr Then Exit Function
    data = ws.Range(ws.Cells(hr + 1, 1), ws.Cells(ultima, ultCol)).Value
    For r = 1 To UBound(data, 1)
        ' Igual que Victor: solo comisiones con ESTATUS COMISION = ACTIVO / ACTIVA
        activo = True
        If cEs > 0 Then activo = (Left$(Normaliza(CStr(IIf(IsError(data(r, cEs)), "", data(r, cEs)))), 5) = "ACTIV")
        If Not IsError(data(r, cMo)) And activo Then
            If IsNumeric(data(r, cMo)) And Len(CStr(data(r, cMo))) > 0 Then
                If CDbl(data(r, cMo)) <> 0 And EsTexto(data(r, cPr)) Then
                    Agrega "N/A", data(r, cPr), Valor(data, r, cCo), Valor(data, r, cLo), data(r, cMo), prod, nombreVal, "N/A", "N/A"
                    leidas = leidas + 1
                    suma = suma + CDbl(data(r, cMo))
                End If
            End If
        End If
    Next r
End Function

