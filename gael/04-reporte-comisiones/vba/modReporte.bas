Attribute VB_Name = "modReporte"
Option Explicit
'==============================================================
' PASO 4 - Generar el reporte final (mismo formato que el de Victor)
'   "1. VALIDACION COMISIONES <MES>.xlsx"
'   Hojas: TOTALES (tabla dinamica por producto), CONCENTRADO, PENDIENTES
'   Se guarda en la carpeta local configurada \<año>\<mes>
'==============================================================

Public Sub GenerarReporte()
    Dim m As Long, y As Long, wsC As Worksheet, wsP As Worksheet, n As Long, np As Long
    Dim wb As Workbook, wsT As Worksheet, wsN As Worksheet, wsPe As Worksheet
    Dim carpeta As String, archivo As String, pc As PivotCache, pt As PivotTable
    Dim incluirCotejo As Boolean

    If Not ValidaPeriodo(m, y) Then Exit Sub
    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    Set wsP = ThisWorkbook.Worksheets(HOJA_PEND)
    n = wsC.Cells(wsC.Rows.Count, C_ID).End(xlUp).Row - FILA_DATOS + 1
    If n < 1 Then
        Aviso "El CONCENTRADO está vacío. Primero haz los pasos 1, 2 y 3.", vbExclamation, "Reporte de Comisiones"
        Exit Sub
    End If
    If Len(CStr(wsC.Cells(FILA_DATOS, C_RES).Value)) = 0 Then
        If Aviso("Todavía no haces el paso  3. Cotejar con CRM  (la columna ESTATUS EN CRM está vacía)." & vbCrLf & vbCrLf & _
                  "¿Quieres generar el reporte así?", vbQuestion + vbYesNo, "Reporte de Comisiones") = vbNo Then Exit Sub
    End If

    carpeta = ExpandeRuta(Cfg("Carpeta de salida (local)")) & "\" & y & "\" & Format(m, "00") & ". " & NombreMes(m)
    CreaCarpetas carpeta
    archivo = carpeta & "\1. VALIDACION COMISIONES " & NombreMes(m) & ".xlsx"
    If Len(Dir(archivo)) > 0 Then
        If Aviso("Ya existe el reporte:" & vbCrLf & archivo & vbCrLf & vbCrLf & "¿Quieres reemplazarlo?", vbQuestion + vbYesNo, "Reporte de Comisiones") = vbNo Then Exit Sub
    End If

    On Error GoTo Falla
    Rapido True
    Avance "armando el reporte..."
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set wsN = wb.Worksheets(1)
    wsN.Name = "CONCENTRADO"
    Set wsT = wb.Worksheets.Add(Before:=wsN)
    wsT.Name = "TOTALES"

    ' --- CONCENTRADO (fila 2 total, fila 4 encabezados, datos desde la 5) ---
    With wsN
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 9
        .Range("D2").Value = "TOTAL COMISION MENSUAL"
        .Range("D2:E2").Font.Bold = True
        .Range("A4:J4").Value = Array("ID", " PROYECTO ", " CONDOMINIO ", " LOTE ", " SOLICITADO ", "PRODUCTO", "VALIDACIÓN", "ESTATUS EN CRM", "COMENTARIOS", "RESULTADO COTEJO")
        .Range("A4:J4").Font.Bold = True
        .Range("A5").Resize(n, 10).Value = wsC.Range(wsC.Cells(FILA_DATOS, 1), wsC.Cells(FILA_DATOS + n - 1, 10)).Value
        .Range("E2").Formula = "=SUBTOTAL(9,E5:E1048576)"
        .Range("E2,E5:E" & 4 + n).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
        .Range("A4:J" & 4 + n).AutoFilter
        .Columns("A").ColumnWidth = 10
        .Columns("B").ColumnWidth = 12
        .Columns("C").ColumnWidth = 30
        .Columns("D").ColumnWidth = 20
        .Columns("E").ColumnWidth = 14
        .Columns("F").ColumnWidth = 18
        .Columns("G").ColumnWidth = 60
        .Columns("H").ColumnWidth = 22
        .Columns("I").ColumnWidth = 30
        .Columns("J").ColumnWidth = 24
    End With
    wsN.Activate
    With wb.Windows(1)
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = 4
        .FreezePanes = True
    End With

    ' --- TOTALES (tabla dinamica por producto) ---
    With wsT
        .Cells.Font.Name = "Calibri"
        .Range("B3").Value = "COMISIONES SOLICITADAS "
        .Range("B4").Value = "POR PRODUCTO"
        .Range("B5").Value = DateSerial(y, m, 1)
        .Range("B5").NumberFormat = "mmmm yyyy"
        .Range("B3:B5").Font.Bold = True
        .Range("B3:B5").Font.Size = 12
    End With
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="CONCENTRADO!R4C1:R" & 4 + n & "C10", Version:=6)
    Set pt = pc.CreatePivotTable(TableDestination:=wsT.Range("B8"), TableName:="TablaDinámica1", DefaultVersion:=6)
    With pt
        .RowAxisLayout xlTabularRow
        .PivotFields("PRODUCTO").Orientation = xlRowField
        GPHalFinal pt
        .AddDataField .PivotFields(" SOLICITADO "), "Suma de  SOLICITADO ", xlSum
        .DataBodyRange.NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
        .TableStyle2 = "PivotStyleMedium2"
    End With
    ' Segunda tabla: por resultado del cotejo (ayuda a revisar)
    Set pt = pc.CreatePivotTable(TableDestination:=wsT.Range("F8"), TableName:="TablaCotejo", DefaultVersion:=6)
    With pt
        .RowAxisLayout xlTabularRow
        .PivotFields("RESULTADO COTEJO").Orientation = xlRowField
        .AddDataField .PivotFields("ID"), "Registros", xlCount
        .AddDataField .PivotFields(" SOLICITADO "), "Monto", xlSum
        .DataFields("Monto").NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
        .TableStyle2 = "PivotStyleMedium2"
    End With
    wsT.Range("F7").Value = "RESULTADO DEL COTEJO CON CRM"
    wsT.Range("F7").Font.Bold = True
    wsT.Columns("B:I").AutoFit

    ' --- PENDIENTES ---
    np = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row - 4
    If np > 0 Then
        Set wsPe = wb.Worksheets.Add(After:=wsN)
        wsPe.Name = "PENDIENTES"
        wsP.Range("A4:M" & 4 + np).Copy
        wsPe.Range("A4").PasteSpecial xlPasteValuesAndNumberFormats
        wsPe.Range("A4").PasteSpecial xlPasteFormats
        Application.CutCopyMode = False
        wsPe.Range("B2").Value = "Pagos que no están en el estatus esperado (" & np & ")"
        wsPe.Range("B2").Font.Bold = True
        wsPe.Columns("A:M").AutoFit
        wsPe.Columns("G").ColumnWidth = 60
    End If

    wsT.Activate
    wsT.Range("A1").Select
    wb.SaveAs Filename:=archivo, FileFormat:=xlOpenXMLWorkbook
    Rapido False
    Estado 4, "Guardado: " & archivo
    Aviso "¡Listo! El reporte quedó guardado en:" & vbCrLf & vbCrLf & archivo & vbCrLf & vbCrLf & _
           "Filas: " & Format(n, "#,##0") & "   Total: " & Format(wsN.Range("E2").Value, "$#,##0.00") & vbCrLf & _
           "Pendientes: " & IIf(np > 0, np, 0) & vbCrLf & vbCrLf & _
           "El archivo queda abierto para que lo revises.", vbInformation, "Paso 4 terminado"
    Exit Sub
Falla:
    Rapido False
    Aviso "Ocurrió un problema al generar el reporte: " & Err.Description, vbCritical, "Reporte de Comisiones"
End Sub

Private Sub GPHalFinal(ByVal pt As PivotTable)
    ' Igual que el reporte de Victor: GPH MANTENIMIENTO va al final de la tabla
    On Error Resume Next
    With pt.PivotFields("PRODUCTO")
        .PivotItems("GPH MANTENIMIENTO").Position = .PivotItems.Count
    End With
End Sub
