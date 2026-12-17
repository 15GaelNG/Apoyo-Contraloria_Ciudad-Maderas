Attribute VB_Name = "ModuloAcuses"
Option Explicit

' ============================================================================
'  Genera "ACUSES PENDIENTES REESTRUCTURA AL <fecha>.xlsx" a partir del
'  Reporte de ventas del CRM (Reportes > Reporte de ventas > Reestructura).
'
'  Reglas:
'   - Solo entran los lotes cuyo ESTATUS CONTRATACION sea exactamente uno de los
'     textos de la hoja ESTATUS INCLUIDOS (sin importar mayusculas ni espacios extra)
'   - Dias en proceso = fecha de corte - fecha ultimo status
'   - Rango: -10 / +10 / +30 / +60 dias.  Menos de 10 = En tiempo, 10 o mas = Urgente
'   - Estatus asesor / Tipo de asesor salen de la Lista de usuarios del CRM (columnas ESTATUS y TIPO).
'     Si un asesor no esta en la lista, se usa la hoja CATALOGO ASESORES como respaldo.
' ============================================================================

Private Const HOJA_CAT As String = "CATALOGO ASESORES"
Private Const HOJA_EST As String = "ESTATUS INCLUIDOS"

Public Sub GenerarReporteAcuses()
    Dim archivo As Variant, usuarios As Variant, txt As String, fCorte As Date, coment As Object

    archivo = Application.GetOpenFilename("Excel (*.xlsx;*.xls),*.xlsx;*.xls", , _
              "1/2  Selecciona el Reporte de ventas descargado del CRM")
    If VarType(archivo) = vbBoolean Then Exit Sub

    usuarios = Application.GetOpenFilename("Excel (*.xlsx;*.xls),*.xlsx;*.xls", , _
              "2/2  Selecciona la Lista de usuarios del CRM (Cancelar = usar solo el catalogo)")
    If VarType(usuarios) = vbBoolean Then usuarios = ""

    txt = InputBox("Fecha de corte (dd/mm/aaaa):", "Reporte de acuses pendientes", Format(Date, "dd/mm/yyyy"))
    If Len(txt) = 0 Then Exit Sub
    If Not ParseFechaDMY(txt, fCorte) Then
        MsgBox "La fecha debe tener el formato dd/mm/aaaa.", vbExclamation
        Exit Sub
    End If

    ' Comentarios de un reporte anterior (opcional)
    Set coment = CreateObject("Scripting.Dictionary")
    If MsgBox(ChrW(191) & "Quieres copiar los comentarios de las gerencias de un reporte anterior?" & vbCrLf & _
              "(Solo se copian a los lotes que sigan pendientes)", vbYesNo + vbQuestion) = vbYes Then
        Dim prev As Variant
        prev = Application.GetOpenFilename("Excel (*.xlsx),*.xlsx", , "Selecciona el reporte ACUSES PENDIENTES anterior")
        If VarType(prev) <> vbBoolean Then CargarComentarios CStr(prev), coment
    End If

    MsgBox GenerarReporteCore(CStr(archivo), fCorte, coment, CStr(usuarios)), vbInformation, "Reporte de acuses pendientes"
End Sub

' Version sin ventanas (para ejecutarla desde otro proceso):
'   GenerarDesdeRutas("C:\...\Reporte de ventas.xlsx", "07/12/2026", "C:\...\ACUSES ANTERIOR.xlsx" o "", "C:\...\Lista de usuarios.xlsx" o "")
Public Function GenerarDesdeRutas(ByVal archivo As String, ByVal fechaDMY As String, ByVal reporteAnterior As String, _
                                  Optional ByVal usuarios As String = "") As String
    Dim f As Date, coment As Object
    If Not ParseFechaDMY(fechaDMY, f) Then GenerarDesdeRutas = "Fecha no valida": Exit Function
    Set coment = CreateObject("Scripting.Dictionary")
    If Len(reporteAnterior) > 0 Then CargarComentarios reporteAnterior, coment
    GenerarDesdeRutas = GenerarReporteCore(archivo, f, coment, usuarios)
End Function

' Logica del reporte, sin dialogos (devuelve el mensaje de resultado)
Public Function GenerarReporteCore(ByVal archivo As String, ByVal fCorte As Date, ByVal coment As Object, _
                                   Optional ByVal usuarios As String = "") As String
    Dim wbV As Workbook, wsV As Worksheet, data As Variant
    Dim hdrRow As Long, lastRow As Long, lastCol As Long, r As Long, c As Long, i As Long, j As Long
    Dim cols(1 To 14) As Long, nombres As Variant
    Dim cat As Object, gerCnt As Object, faltan As Object
    Dim outArr() As Variant, nOut As Long, dias As Long
    Dim est As String, n As Long, ases As String, ger As String, lote As String
    Dim calcPrev As XlCalculation, paso As String, par As Variant

    On Error GoTo Fallo
    paso = "abrir reporte de ventas"
    Application.ScreenUpdating = False
    calcPrev = Application.Calculation
    Application.StatusBar = "Leyendo reporte de ventas..."

    Set wbV = Workbooks.Open(archivo, UpdateLinks:=0, ReadOnly:=True)
    Set wsV = wbV.Worksheets(1)
    For r = 1 To 10
        If Application.WorksheetFunction.CountIf(wsV.Rows(r), "*ESTATUS LOTE*") > 0 Then hdrRow = r: Exit For
    Next r
    If hdrRow = 0 Then Err.Raise vbObjectError + 1, , "No encontre los encabezados (ESTATUS LOTE) en el reporte de ventas."
    lastCol = wsV.Cells(hdrRow, wsV.Columns.Count).End(xlToLeft).Column
    lastRow = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row
    data = wsV.Range(wsV.Cells(1, 1), wsV.Cells(lastRow, lastCol)).Value
    wbV.Close False
    Set wbV = Nothing

    nombres = Array("TIPO DE PROCESO", "PROYECTO", "CONDOMINIO", "LOTE", "REFERENCIA DESTINO", _
                    "LOTE(S) ORIGEN", "CLIENTE", "ASESOR", "GERENTE", "SUBDIRECTOR", _
                    "ESTATUS LOTE", "ESTATUS CONTRATACI", "LTIMO STATUS", "PROCESO")
    For i = 0 To 13
        cols(i + 1) = BuscarCol(data, hdrRow, lastCol, CStr(nombres(i)))
        If cols(i + 1) = 0 Then Err.Raise vbObjectError + 2, , "Falta la columna '" & nombres(i) & "' en el reporte de ventas."
    Next i

    paso = "catalogo de asesores"
    Set cat = CreateObject("Scripting.Dictionary")
    Dim wsCat As Worksheet
    Set wsCat = ThisWorkbook.Worksheets(HOJA_CAT)
    For r = 2 To wsCat.Cells(wsCat.Rows.Count, 1).End(xlUp).Row
        ases = NormNombre(CStr(wsCat.Cells(r, 1).Value))
        If Len(ases) > 0 And Not cat.Exists(ases) Then cat.Add ases, Array(wsCat.Cells(r, 2).Value, wsCat.Cells(r, 3).Value)
    Next r

    paso = "lista de usuarios"
    Dim usr As Object, nUsr As Long
    Set usr = CreateObject("Scripting.Dictionary")
    If Len(usuarios) > 0 Then
        Application.StatusBar = "Leyendo lista de usuarios..."
        nUsr = CargarUsuarios(usuarios, usr)
    End If

    paso = "estatus incluidos"
    Dim incl As Object, otros As Object, wsEst As Worksheet
    Set incl = CreateObject("Scripting.Dictionary")
    Set otros = CreateObject("Scripting.Dictionary")
    Set wsEst = ThisWorkbook.Worksheets(HOJA_EST)
    For r = 2 To wsEst.Cells(wsEst.Rows.Count, 1).End(xlUp).Row
        est = NormTexto(CStr(wsEst.Cells(r, 1).Value))
        If Len(est) > 0 And Not incl.Exists(est) Then incl.Add est, True
    Next r
    If incl.Count = 0 Then Err.Raise vbObjectError + 4, , "La hoja '" & HOJA_EST & "' no tiene estatus."

    paso = "filtro de lotes"
    Application.StatusBar = "Filtrando lotes pendientes..."
    ReDim outArr(1 To lastRow, 1 To 21)
    Set gerCnt = CreateObject("Scripting.Dictionary")
    Set faltan = CreateObject("Scripting.Dictionary")
    Dim fecha As Date, urg As Long, enTiempo As Long, sinCat As Long, conCom As Long, deLista As Long, deCat As Object, sinAses As Long
    Set deCat = CreateObject("Scripting.Dictionary")
    For r = hdrRow + 1 To lastRow
        est = Trim$(CStr(data(r, cols(12))))
        If Not incl.Exists(NormTexto(est)) Then
            ' Aviso: estatus 10-14 que no estan en la lista y que no terminan en 15
            n = NumEstatus(est)
            If n >= 10 And n <= 14 And SufijoEstatus(est) <> "15" Then otros(est) = otros(est) + 1
        Else
            nOut = nOut + 1
            For j = 1 To 14
                outArr(nOut, j) = data(r, cols(j))
            Next j
            If ParseFechaCRM(data(r, cols(13)), fecha) Then
                outArr(nOut, 13) = fecha
                dias = Int(fCorte) - Int(fecha)
            Else
                dias = 0
            End If
            ' Estatus asesor / Tipo de asesor
            ases = NormNombre(CStr(data(r, cols(8))))
            If usr.Exists(ases) Then
                par = usr.Item(ases)
                outArr(nOut, 18) = par(0)
                outArr(nOut, 19) = par(1)
                deLista = deLista + 1
            ElseIf cat.Exists(ases) Then
                par = cat.Item(ases)
                outArr(nOut, 18) = par(0)
                outArr(nOut, 19) = par(1)
                If nUsr > 0 And Len(ases) > 0 And Not deCat.Exists(ases) Then deCat.Add ases, Trim$(CStr(data(r, cols(8))))
            End If
            If Len(ases) = 0 Then
                sinAses = sinAses + 1
            ElseIf IsEmpty(outArr(nOut, 19)) Or CStr(outArr(nOut, 19)) = "" Then
                sinCat = sinCat + 1
                If Len(ases) > 0 And Not cat.Exists(ases) And Not faltan.Exists(ases) Then faltan.Add ases, Trim$(CStr(data(r, cols(8))))
            End If
            ' Comentarios anteriores
            lote = Trim$(CStr(data(r, cols(4))))
            If coment.Exists(lote) Then
                par = coment.Item(lote)
                outArr(nOut, 20) = par(0)
                outArr(nOut, 21) = par(1)
                conCom = conCom + 1
            End If
            If dias >= 10 Then
                urg = urg + 1
                ger = Trim$(CStr(data(r, cols(9))))
                gerCnt(ger) = gerCnt(ger) + 1
            Else
                enTiempo = enTiempo + 1
            End If
        End If
    Next r
    If nOut = 0 Then Err.Raise vbObjectError + 3, , "Ningun lote tiene alguno de los estatus de la hoja '" & HOJA_EST & "'."

    ' Agregar asesores nuevos al catalogo
    Dim k As Variant, rr As Long
    rr = wsCat.Cells(wsCat.Rows.Count, 1).End(xlUp).Row
    For Each k In faltan.Keys
        rr = rr + 1
        wsCat.Cells(rr, 1).Value = faltan(k)
        wsCat.Cells(rr, 2).Resize(1, 2).Interior.Color = RGB(255, 235, 156)
    Next k

    ' ------------------------------------------------------------ Libro nuevo
    paso = "hoja CONCENTRADO"
    Application.StatusBar = "Armando el reporte..."
    Application.Calculation = xlCalculationManual
    Dim wbN As Workbook, wsR As Worksheet, wsC As Worksheet, ult As Long
    Set wbN = Workbooks.Add(xlWBATWorksheet)
    Set wsR = wbN.Worksheets(1): wsR.Name = "REPORTE"
    Set wsC = wbN.Worksheets.Add(After:=wsR): wsC.Name = "CONCENTRADO"
    wbN.Names.Add Name:="FechaCorte", RefersTo:="=REPORTE!$B$1"

    Dim enc As Variant, dS As String
    dS = " d" & ChrW(237) & "as"
    enc = Array("TIPO DE PROCESO", "PROYECTO", "CONDOMINIO", "LOTE", "REFERENCIA DESTINO", "LOTE(S) ORIGEN", _
                "CLIENTE", "ASESOR", "GERENTE", "SUBDIRECTOR", "ESTATUS LOTE", _
                "ESTATUS CONTRATACI" & ChrW(211) & "N", "FECHA " & ChrW(218) & "LTIMO STATUS", "PROCESO", _
                "DIAS EN PROCESO", "Rango", "Estatus", "Estatus asesor", "Tipo de asesor", "Estatus", "Comentarios")
    ult = nOut + 2
    With wsC
        .Range("A1").Value = "Reporte de ventas"
        .Range("A1").Font.Bold = True
        .Range("A2").Resize(1, 21).Value = enc
        .Range("A3").Resize(nOut, 21).Value = outArr
        .Range("M3:M" & ult).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        .Range("O3:O" & ult).Formula = "=DAYS(FechaCorte,INT(M3))"
        .Range("O3:O" & ult).NumberFormat = "0"
        .Range("P3:P" & ult).Formula = "=IF(O3<10,""-" & " 10" & dS & """,IF(O3<30,""+ 10" & dS & """,IF(O3<60,""+ 30" & dS & """,""+ 60" & dS & """)))"
        .Range("Q3:Q" & ult).Formula = "=IF(O3<10,""En tiempo"",""Urgente"")"
        wsR.Range("B1").Value = fCorte
        .Calculate
        .Range("A2:U" & ult).Sort Key1:=.Range("O2"), Order1:=xlDescending, Header:=xlYes
        With .Range("A2:U2")
            .Font.Bold = True: .Font.Color = vbWhite
            .Interior.Color = RGB(31, 78, 120)
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: .WrapText = True
        End With
        With .Range("O2:Q2")
            .Interior.Color = RGB(255, 255, 0): .Font.Color = vbBlack
        End With
        .Range("A2:U" & ult).AutoFilter
        Dim w As Variant
        w = Array(20, 40, 40, 19, 19, 30, 40, 37, 32, 31, 13, 60, 21, 12, 12, 11, 11, 26, 18, 30, 50)
        For i = 0 To 20: .Columns(i + 1).ColumnWidth = w(i): Next i
        With .Range("Q3:Q" & ult).FormatConditions.Add(xlCellValue, xlEqual, "=""Urgente""")
            .Font.Color = RGB(156, 0, 6): .Interior.Color = RGB(255, 199, 206)
        End With
        With .Range("Q3:Q" & ult).FormatConditions.Add(xlCellValue, xlEqual, "=""En tiempo""")
            .Font.Color = RGB(0, 97, 0): .Interior.Color = RGB(198, 239, 206)
        End With
    End With
    wsC.Activate
    ActiveWindow.FreezePanes = False
    wsC.Range("A3").Select
    ActiveWindow.FreezePanes = True

    ' ------------------------------------------------------------ REPORTE
    paso = "hoja REPORTE"
    Dim g() As String, cn() As Long, tmpS As String, tmpN As Long, m As Long
    m = gerCnt.Count
    If m > 0 Then
        ReDim g(1 To m): ReDim cn(1 To m)
        i = 0
        For Each k In gerCnt.Keys
            i = i + 1: g(i) = k: cn(i) = gerCnt(k)
        Next k
        For i = 1 To m - 1
            For j = i + 1 To m
                If cn(j) > cn(i) Then
                    tmpN = cn(i): cn(i) = cn(j): cn(j) = tmpN
                    tmpS = g(i): g(i) = g(j): g(j) = tmpS
                End If
            Next j
        Next i
    End If
    Dim rI As String, rP As String, rQ As String, crit As String, fila As Long
    rI = "CONCENTRADO!$I$3:$I$" & ult
    rP = "CONCENTRADO!$P$3:$P$" & ult
    rQ = "CONCENTRADO!$Q$3:$Q$" & ult
    With wsR
        .Range("A1").Value = "Fecha de corte": .Range("A1").Font.Bold = True
        .Range("B1").NumberFormat = "dd/mm/yyyy": .Range("B1").Font.Bold = True
        .Range("A2").Value = "Estatus": .Range("A2").Font.Bold = True
        .Range("B2").Value = "Urgente"
        .Range("A4:E4").Value = Array("GERENTES", "LOTES", "+ 10" & dS, "+ 30" & dS, "+ 60" & dS)
        With .Range("A4:E4")
            .Font.Bold = True: .Font.Color = vbWhite: .Interior.Color = RGB(31, 78, 120)
            .HorizontalAlignment = xlCenter
        End With
        fila = 5
        For i = 1 To m
            If g(i) = "" Then
                .Cells(fila, 1).Value = "(en blanco)": crit = """"""
            Else
                .Cells(fila, 1).Value = g(i): crit = """" & Replace(g(i), """", """""") & """"
            End If
            .Cells(fila, 2).Formula = "=COUNTIFS(" & rI & "," & crit & "," & rQ & ",""Urgente"")"
            .Cells(fila, 3).Formula = "=COUNTIFS(" & rI & "," & crit & "," & rP & ",""+ 10" & dS & """)"
            .Cells(fila, 4).Formula = "=COUNTIFS(" & rI & "," & crit & "," & rP & ",""+ 30" & dS & """)"
            .Cells(fila, 5).Formula = "=COUNTIFS(" & rI & "," & crit & "," & rP & ",""+ 60" & dS & """)"
            fila = fila + 1
        Next i
        .Cells(fila, 1).Value = "Total general"
        For c = 2 To 5
            .Cells(fila, c).FormulaR1C1 = "=SUM(R5C:R[-1]C)"
        Next c
        .Range(.Cells(fila, 1), .Cells(fila, 5)).Font.Bold = True
        .Range(.Cells(fila, 1), .Cells(fila, 5)).Borders(xlEdgeTop).LineStyle = xlContinuous
        .Cells(fila + 2, 1).Value = "En tiempo (- 10" & dS & "): " & enTiempo & " lotes"
        .Columns(1).ColumnWidth = 36
        .Columns("B:E").ColumnWidth = 11
    End With
    Application.Calculation = calcPrev
    Application.Calculate
    wsR.Activate

    ' ------------------------------------------------------------ Guardar
    paso = "guardar"
    Dim carpeta As String, nombre As String
    carpeta = Left$(archivo, InStrRev(archivo, "\"))
    nombre = "ACUSES PENDIENTES REESTRUCTURA AL " & Format(Day(fCorte), "00") & "-" & MesTexto(Month(fCorte)) & "-" & Year(fCorte) & ".xlsx"
    Application.DisplayAlerts = False
    wbN.SaveAs Filename:=carpeta & nombre, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    If faltan.Count > 0 Then ThisWorkbook.Save

    Application.StatusBar = False
    Application.ScreenUpdating = True

    Dim msg As String
    msg = "Reporte generado:" & vbCrLf & nombre & vbCrLf & vbCrLf & _
          "Lotes pendientes: " & nOut & vbCrLf & _
          "Urgentes (+10 d" & ChrW(237) & "as): " & urg & vbCrLf & _
          "En tiempo: " & enTiempo
    If conCom > 0 Then msg = msg & vbCrLf & "Comentarios copiados del reporte anterior: " & conCom
    If Len(usuarios) = 0 Then
        msg = msg & vbCrLf & vbCrLf & "No se us" & ChrW(243) & " la Lista de usuarios: Estatus/Tipo de asesor salieron solo del cat" & ChrW(225) & "logo."
    ElseIf nUsr = 0 Then
        msg = msg & vbCrLf & vbCrLf & "AVISO: no pude leer la Lista de usuarios (" & ChrW(191) & "es el archivo correcto?). Se us" & ChrW(243) & " solo el cat" & ChrW(225) & "logo."
    Else
        msg = msg & vbCrLf & "Filas con Estatus/Tipo de asesor de la Lista de usuarios: " & deLista
        If deCat.Count > 0 Then
            msg = msg & vbCrLf & vbCrLf & "Estos asesores no est" & ChrW(225) & "n en la Lista de usuarios; se tom" & ChrW(243) & " el dato del cat" & ChrW(225) & "logo:"
            For Each k In deCat.Keys: msg = msg & vbCrLf & "  - " & deCat(k): Next k
        End If
    End If
    If otros.Count > 0 Then
        msg = msg & vbCrLf & vbCrLf & "AVISO: estos estatus NO se incluyeron porque no est" & ChrW(225) & "n en la hoja '" & HOJA_EST & "'. " & _
              "Si alguno debe ir, agr" & ChrW(233) & "galo a esa hoja:"
        For Each k In otros.Keys: msg = msg & vbCrLf & "  - " & k & "  (" & otros(k) & " lotes)": Next k
    End If
    If sinAses > 0 Then msg = msg & vbCrLf & vbCrLf & "Nota: " & sinAses & " lotes no tienen asesor en el CRM (quedan sin Estatus/Tipo de asesor)."
    If sinCat > 0 Then
        msg = msg & vbCrLf & vbCrLf & "ATENCI" & ChrW(211) & "N: " & sinCat & " filas sin Estatus/Tipo de asesor."
        If faltan.Count > 0 Then
            msg = msg & vbCrLf & "Se agregaron a la hoja '" & HOJA_CAT & "' (en amarillo) estos asesores nuevos:"
            For Each k In faltan.Keys: msg = msg & vbCrLf & "  - " & faltan(k): Next k
        End If
        msg = msg & vbCrLf & "Llena los asesores en amarillo de la hoja '" & HOJA_CAT & "' y vuelve a generar el reporte."
    End If
    GenerarReporteCore = msg
    Exit Function

Fallo:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    If calcPrev <> 0 Then Application.Calculation = calcPrev
    Dim errMsg As String
    errMsg = Err.Description
    On Error Resume Next
    If Not wbV Is Nothing Then wbV.Close False
    If Not wbN Is Nothing Then wbN.Close False
    On Error GoTo 0
    If paso = "guardar" Then errMsg = errMsg & vbCrLf & vbCrLf & "Si tienes abierto un reporte con ese mismo nombre, ci" & ChrW(233) & "rralo y vuelve a intentar."
    GenerarReporteCore = "No se pudo generar el reporte (paso: " & paso & "):" & vbCrLf & errMsg
End Function

' ---------------------------------------------------------------- Auxiliares
Private Function BuscarCol(data As Variant, hdrRow As Long, lastCol As Long, clave As String) As Long
    Dim c As Long, h As String
    For c = 1 To lastCol            ' coincidencia exacta
        If UCase$(Trim$(CStr(data(hdrRow, c)))) = clave Then BuscarCol = c: Exit Function
    Next c
    For c = 1 To lastCol            ' coincidencia parcial (encabezados con acentos)
        h = UCase$(Trim$(CStr(data(hdrRow, c))))
        If InStr(1, h, clave, vbBinaryCompare) > 0 Then BuscarCol = c: Exit Function
    Next c
End Function

Private Function NormTexto(ByVal s As String) As String
    ' Mayusculas, sin espacios al inicio/fin ni espacios dobles
    s = UCase$(Trim$(Replace(Replace(s, vbCr, " "), vbLf, " ")))
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    NormTexto = s
End Function

Private Function NormNombre(ByVal s As String) As String
    ' Nombre de persona: mayusculas, sin acentos, sin espacios dobles
    Dim i As Long, a As Variant, b As Variant
    s = NormTexto(Replace(s, ChrW(160), " "))
    a = Array(ChrW(193), ChrW(201), ChrW(205), ChrW(211), ChrW(218), ChrW(220), ChrW(209), ChrW(192), ChrW(200), ChrW(204), ChrW(210), ChrW(217))
    b = Array("A", "E", "I", "O", "U", "U", "N", "A", "E", "I", "O", "U")
    For i = 0 To UBound(a): s = Replace(s, a(i), b(i)): Next i
    NormNombre = s
End Function

Private Function CargarUsuarios(ByVal ruta As String, ByVal dict As Object) As Long
    ' Lista de usuarios del CRM -> dict(nombre) = Array(ESTATUS, TIPO, ID)
    ' Si un nombre aparece varias veces (reingresos), se queda el registro con el ID mas alto (el mas reciente).
    Dim wb As Workbook, ws As Worksheet, v As Variant, r As Long, h As Long
    Dim ultR As Long, ultC As Long, cNom As Long, cEst As Long, cTipo As Long, cId As Long
    Dim nom As String, idN As Double, prev As Variant
    On Error GoTo Salir
    Set wb = Workbooks.Open(ruta, UpdateLinks:=0, ReadOnly:=True)
    Set ws = wb.Worksheets(1)
    For r = 1 To 10
        If Application.WorksheetFunction.CountIf(ws.Rows(r), "*NOMBRE*") > 0 Then h = r: Exit For
    Next r
    If h = 0 Then GoTo Salir
    ultC = ws.Cells(h, ws.Columns.Count).End(xlToLeft).Column
    ultR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    v = ws.Range(ws.Cells(1, 1), ws.Cells(ultR, ultC)).Value
    wb.Close False: Set wb = Nothing
    cNom = BuscarCol(v, h, ultC, "NOMBRE")
    cEst = BuscarCol(v, h, ultC, "ESTATUS")
    cTipo = BuscarCol(v, h, ultC, "TIPO")
    cId = BuscarCol(v, h, ultC, "ID")
    If cNom = 0 Or cEst = 0 Or cTipo = 0 Then GoTo Salir
    For r = h + 1 To ultR
        nom = NormNombre(CStr(v(r, cNom)))
        If Len(nom) > 0 Then
            idN = 0
            If cId > 0 Then
                If IsNumeric(v(r, cId)) Then idN = CDbl(v(r, cId))
            End If
            If dict.Exists(nom) Then
                prev = dict(nom)
                If idN > prev(2) Then dict(nom) = Array(v(r, cEst), v(r, cTipo), idN)
            Else
                dict.Add nom, Array(v(r, cEst), v(r, cTipo), idN)
            End If
        End If
    Next r
    CargarUsuarios = dict.Count
Salir:
    If Not wb Is Nothing Then wb.Close False
End Function

Private Function NumEstatus(ByVal s As String) As Long
    Dim p As Long
    p = InStr(s, ".")
    If p > 1 Then
        If IsNumeric(Left$(s, p - 1)) Then NumEstatus = CLng(Left$(s, p - 1))
    End If
End Function

Private Function SufijoEstatus(ByVal s As String) As String
    ' "...Listo Contraloria 15" -> "15"
    Dim i As Long
    s = Trim$(s)
    i = Len(s)
    Do While i > 0
        If Mid$(s, i, 1) Like "#" Then i = i - 1 Else Exit Do
    Loop
    SufijoEstatus = Mid$(s, i + 1)
End Function

Private Function ParseFechaCRM(ByVal v As Variant, ByRef f As Date) As Boolean
    Dim s As String
    If VarType(v) = vbDate Then f = v: ParseFechaCRM = True: Exit Function
    If IsNumeric(v) And Not IsEmpty(v) Then
        If CDbl(v) > 1 Then f = CDate(CDbl(v)): ParseFechaCRM = True
        Exit Function
    End If
    s = Trim$(CStr(v))       ' formato del CRM: 2025-06-12 16:27:53.000
    If Len(s) >= 10 And Mid$(s, 5, 1) = "-" And Mid$(s, 8, 1) = "-" Then
        f = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
        If Len(s) >= 19 Then f = f + TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2)))
        ParseFechaCRM = True
    End If
End Function

Private Function ParseFechaDMY(ByVal s As String, ByRef f As Date) As Boolean
    Dim p As Variant
    p = Split(Trim$(Replace(s, "-", "/")), "/")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2))) Then Exit Function
    If CLng(p(1)) < 1 Or CLng(p(1)) > 12 Or CLng(p(0)) < 1 Or CLng(p(0)) > 31 Then Exit Function
    f = DateSerial(CLng(p(2)), CLng(p(1)), CLng(p(0)))
    ParseFechaDMY = True
End Function

Private Function MesTexto(ByVal m As Long) As String
    MesTexto = Split("ENERO,FEBRERO,MARZO,ABRIL,MAYO,JUNIO,JULIO,AGOSTO,SEPTIEMBRE,OCTUBRE,NOVIEMBRE,DICIEMBRE", ",")(m - 1)
End Function

Private Sub CargarComentarios(ByVal ruta As String, ByVal dict As Object)
    Dim wb As Workbook, ws As Worksheet, v As Variant, r As Long, c As Long
    Dim cLote As Long, cCom As Long, ultR As Long, ultC As Long, lote As String
    On Error GoTo Salir
    Set wb = Workbooks.Open(ruta, UpdateLinks:=0, ReadOnly:=True)
    Set ws = wb.Worksheets("CONCENTRADO")
    ultR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ultC = ws.Cells(2, ws.Columns.Count).End(xlToLeft).Column
    v = ws.Range(ws.Cells(1, 1), ws.Cells(ultR, ultC)).Value
    For c = 1 To ultC
        Select Case UCase$(Trim$(CStr(v(2, c))))
            Case "LOTE": cLote = c
            Case "COMENTARIOS": cCom = c
        End Select
    Next c
    If cLote > 0 And cCom > 1 Then
        For r = 3 To ultR
            If Len(Trim$(CStr(v(r, cCom)))) > 0 Or Len(Trim$(CStr(v(r, cCom - 1)))) > 0 Then
                lote = Trim$(CStr(v(r, cLote)))
                dict(lote) = Array(v(r, cCom - 1), v(r, cCom))
            End If
        Next r
    End If
Salir:
    If Not wb Is Nothing Then wb.Close False
End Sub
