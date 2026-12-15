Attribute VB_Name = "modReporte"
Option Explicit
'==============================================================
' Paso 5. Generar reporte del mes
' Crea "Validacion de Comisiones MADERAS REWARDS <MES>-<ANIO>.xlsx"
' con TOTALES (tablas dinamicas y cuadres), CONCENTRADO,
' MADERAS REWARDS, Cxp y FACTURAS.
'==============================================================

Private Const MONEDA As String = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"

Public Sub GenerarReporte()
    Dim m As Long, y As Long, wsC As Worksheet, uC As Long, r As Long
    Dim sinRef As Long, sinUuid As Long, wb As Workbook, wsT As Worksheet, hojas As Variant
    Dim carpeta As String, nombre As String, ruta As String, hayFact As Boolean

    If Not ValidaPeriodo(m, y) Then Exit Sub
    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    uC = UltimaFilaConc()
    If uC < FILA_DATOS Then
        Aviso "El CONCENTRADO est" & ChrW(225) & " vac" & ChrW(237) & "o. Primero haz los pasos 1 a 3.", vbExclamation
        Exit Sub
    End If
    If UltimaFila(ThisWorkbook.Worksheets(HOJA_CXP), 1, 3) < 4 Then
        Aviso "Falta la hoja Cxp. Haz el paso 3 (Cuentas por pagar) antes de generar el reporte.", vbExclamation
        Exit Sub
    End If
    For r = FILA_DATOS To uC
        If Len(CStr(wsC.Cells(r, C_REFERIDO).Value)) = 0 Then sinRef = sinRef + 1
        If Len(CStr(wsC.Cells(r, C_UUID).Value)) = 0 Then sinUuid = sinUuid + 1
    Next r
    If sinRef + sinUuid > 0 Then
        If Aviso("Antes de generar el reporte, revisa:" & vbCrLf & _
                 IIf(sinRef > 0, "  - " & sinRef & " filas sin REFERIDO (paso 2)" & vbCrLf, "") & _
                 IIf(sinUuid > 0, "  - " & sinUuid & " filas sin factura (paso 4)" & vbCrLf, "") & vbCrLf & _
                 "Puedes generarlo as" & ChrW(237) & " y volver a generarlo cuando completes los datos." & vbCrLf & _
                 ChrW(191) & "Generarlo de todos modos?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
    End If

    On Error GoTo fallo
    Rapido True
    Avance "armando el reporte..."
    Application.Calculate
    hayFact = UltimaFila(ThisWorkbook.Worksheets(HOJA_FACT), 7, 1) > 1
    If hayFact Then
        hojas = Array(HOJA_CONC, HOJA_PORTAL, HOJA_CXP, HOJA_FACT)
    Else
        hojas = Array(HOJA_CONC, HOJA_PORTAL, HOJA_CXP)
    End If
    ThisWorkbook.Worksheets(hojas).Copy
    Set wb = ActiveWorkbook
    Set wsT = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsT.Name = HOJA_TOT
    ArmaTotales wb, wsT, hayFact

    ' Guarda
    carpeta = ExpandeRuta(Cfg("Carpeta donde se guarda el reporte"))
    If Not CarpetaExiste(carpeta) Then
        carpeta = ExpandeRuta(Cfg("Carpeta alterna (si no hay red)"))
        CreaCarpetas carpeta
    End If
    If gModoPrueba And Len(gRutaPrueba) > 0 Then carpeta = gRutaPrueba
    nombre = "Validacion de Comisiones MADERAS REWARDS " & NombreMes(m) & "-" & y & ".xlsx"
    ruta = carpeta & "\" & nombre
    If Len(Dir(ruta)) > 0 Then
        Rapido False
        If Aviso("Ya existe el archivo:" & vbCrLf & ruta & vbCrLf & vbCrLf & ChrW(191) & "Lo reemplazo con esta versi" & ChrW(243) & "n?" & vbCrLf & _
                 "(Si contestas No, lo guardo con otro nombre.)", vbQuestion + vbYesNo) = vbNo Then
            ruta = carpeta & "\" & Replace(nombre, ".xlsx", " " & Format$(Now, "yyyy-mm-dd hhmm") & ".xlsx")
        End If
        Rapido True
    End If
    wsT.Activate
    wsT.Range("A1").Select
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=ruta, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    Rapido False
    Estado 5, "Guardado: " & nombre
    If gModoPrueba Then
        gBitacora = gBitacora & "REPORTE: " & ruta & vbLf
        wb.Close False
        Exit Sub
    End If
    Aviso "Listo. El reporte se guard" & ChrW(243) & " en:" & vbCrLf & ruta & vbCrLf & vbCrLf & _
          "Revisa los cuadres en la hoja TOTALES (columna VALIDACION). Si todo dice CUADRA, ya puedes enviarlo" & vbCrLf & _
          "junto con los PDF y XML de las facturas.", vbInformation
    Exit Sub
fallo:
    Rapido False
    Aviso "Ocurri" & ChrW(243) & " un problema al generar el reporte: " & Err.Description, vbCritical
End Sub

Private Sub ArmaTotales(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal hayFact As Boolean)
    Dim uC As Long, wsX As Worksheet, uX As Long, colX As Long, xCant As Long, xEmp As Long, xJust As Long
    Dim pc As PivotCache, pt As PivotTable, r As Long, fi As Long, i As Long, corte As Variant, monto As Variant
    Dim wsI As Worksheet, proveedor As String, filaTot As Long, filaIntx As Long, f As Long, color As Long
    Dim rango As String

    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 9
    ActiveWindow.DisplayGridlines = False
    proveedor = Cfg("Proveedor (persona que factura)")
    uC = UltimaFilaConc()

    ' 1. Total por empresa (tabla dinamica)
    Titulo ws.Range("A1:C1"), "TOTAL DE COMISIONES MADERAS REWARDS"
    rango = "'" & HOJA_CONC & "'!R" & FILA_ENC & "C1:R" & uC & "C" & C_ULTIMA
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=rango)
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("A3"), TableName:="TD_EMPRESA")
    pt.PivotFields("EMPRESA").Orientation = xlRowField
    pt.PivotFields("REGIMEN").Orientation = xlColumnField
    pt.AddDataField(pt.PivotFields("TOTAL A PAGAR"), "Suma de TOTAL A PAGAR", xlSum).NumberFormat = MONEDA
    pt.TableStyle2 = "PivotStyleMedium2"

    ' 2. Total por referido y lote (tabla dinamica)
    Titulo ws.Range("A15:C15"), "TOTAL DE COMISIONES POR REFERIDO"
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("A17"), TableName:="TD_REFERIDO")
    pt.RowAxisLayout xlTabularRow
    pt.PivotFields("REFERIDO").Orientation = xlRowField
    pt.PivotFields("REFERIDO").Subtotals(1) = False
    pt.PivotFields("LOTE").Orientation = xlRowField
    pt.AddDataField(pt.PivotFields("TOTAL A PAGAR"), "Total", xlSum).NumberFormat = MONEDA
    pt.TableStyle2 = "PivotStyleDark2"

    ' 3. Solicitado por Internomex (de la tabla de cortes de INICIO)
    Titulo ws.Range("F1:I1"), "SOLICITADO POR INTERNOMEX"
    Encab ws.Range("F2:I2"), Array("VALIDACI" & ChrW(211) & "N", "CONCEPTO", "CANTIDAD", "EMPRESA")
    Set wsI = ThisWorkbook.Worksheets(HOJA_INICIO)
    f = 3
    For i = 0 To MAX_CORTES - 1
        corte = AFecha(wsI.Cells(FILA_CORTE1 + i, 2).Value)
        If Not IsEmpty(corte) Then
            ws.Cells(f, 6).Value = "VALIDACION MADERAS REWARDS " & FechaTexto(corte)
            ws.Cells(f, 7).Value = "ESQUEMAS"
            ws.Cells(f, 8).Value = ANum(wsI.Cells(FILA_CORTE1 + i, 3).Value)
            ws.Cells(f, 9).Value = proveedor
            f = f + 1
        End If
    Next i
    ws.Cells(f, 7).Value = "TOTAL"
    ws.Cells(f, 7).Font.Bold = True
    If f > 3 Then ws.Cells(f, 8).Formula = "=SUM(H3:H" & f - 1 & ")" Else ws.Cells(f, 8).Value = 0
    ws.Cells(f, 8).Font.Bold = True
    ws.Range("H3:H" & f).NumberFormat = MONEDA
    ws.Range("F2:I" & f).Borders.LineStyle = xlContinuous
    filaIntx = f

    ' 4. Cuentas por pagar por empresa (tabla dinamica)
    Set wsX = wb.Worksheets(HOJA_CXP)
    uX = UltimaFila(wsX, ColumnaDe(wsX, 3, "CANTIDAD"), 3)
    colX = wsX.Cells(3, wsX.Columns.Count).End(xlToLeft).Column
    Titulo ws.Range("F12:G12"), "CUENTAS POR PAGAR"
    rango = "'" & HOJA_CXP & "'!R3C1:R" & uX & "C" & colX
    Set pt = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=rango).CreatePivotTable(TableDestination:=ws.Range("F14"), TableName:="TD_CXP")
    pt.PivotFields("EMPRESA").Orientation = xlRowField
    pt.AddDataField(pt.PivotFields("CANTIDAD"), "Suma de CANTIDAD", xlSum).NumberFormat = MONEDA
    pt.TableStyle2 = "PivotStyleMedium15"

    ' 5. Tabla de pagos: una fila por solicitud de Cxp, contra el CONCENTRADO
    xCant = ColumnaDe(wsX, 3, "CANTIDAD")
    xEmp = ColumnaDe(wsX, 3, "EMPRESA")
    xJust = ColumnaDe(wsX, 3, "JUSTIFICACION|JUSTIFICACI" & ChrW(211) & "N")
    Titulo ws.Range("L1:R1"), "TABLA DE PAGOS"
    Encab ws.Range("L2:R2"), Array("FECHA DE CORTE", "EMPRESA", "REGIMEN", "TOTAL CONCENTRADO", "SOLICITADO CXP", "DIFERENCIA", "JUSTIFICACION")
    fi = 3
    For r = 4 To uX
        If Len(CStr(wsX.Cells(r, xCant).Value)) > 0 Then
            corte = Empty
            If xJust > 0 Then corte = CorteDeJustificacion(CStr(wsX.Cells(r, xJust).Value))
            ws.Cells(fi, 12).Value = corte
            ws.Cells(fi, 13).Value = wsX.Cells(r, xEmp).Value
            ws.Cells(fi, 14).Value = "ESQUEMAS"
            ws.Cells(fi, 15).Formula = "=SUMIFS('" & HOJA_CONC & "'!$T:$T,'" & HOJA_CONC & "'!$M:$M,M" & fi & ",'" & HOJA_CONC & "'!$A:$A,L" & fi & ")"
            ws.Cells(fi, 16).Formula = "='" & HOJA_CXP & "'!" & wsX.Cells(r, xCant).Address(False, False)
            ws.Cells(fi, 17).Formula = "=ROUND(O" & fi & "-P" & fi & ",2)"
            If xJust > 0 Then ws.Cells(fi, 18).Value = wsX.Cells(r, xJust).Value
            color = ColorEmpresa(CStr(wsX.Cells(r, xEmp).Value))
            If color >= 0 Then ws.Cells(fi, 13).Interior.Color = color
            fi = fi + 1
        End If
    Next r
    ws.Range("L3:L" & fi).NumberFormat = "dd-mm-yyyy"
    ws.Range("O3:Q" & fi).NumberFormat = MONEDA
    If fi > 3 Then ws.Range("L2:R" & fi - 1).Borders.LineStyle = xlContinuous
    PintaDiferencia ws.Range("Q3:Q" & Application.Max(3, fi - 1))

    ' 6. Cuadres
    f = fi + 2
    Titulo ws.Range("L" & f & ":O" & f), "COMPROBACI" & ChrW(211) & "N"
    Encab ws.Range("L" & f + 1 & ":O" & f + 1), Array("CONCEPTO", "MONTO", "DIFERENCIA", "VALIDACION")
    filaTot = f + 2
    ws.Cells(filaTot, 12).Value = "TOTAL CONCENTRADO (TOTAL A PAGAR)"
    ws.Cells(filaTot, 13).Formula = "=SUM('" & HOJA_CONC & "'!T" & FILA_DATOS & ":T" & uC & ")"
    Cuadre ws, filaTot + 1, filaTot, "SOLICITADO A CUENTAS POR PAGAR", "=SUM('" & HOJA_CXP & "'!" & wsX.Range(wsX.Cells(4, xCant), wsX.Cells(uX, xCant)).Address & ")"
    Cuadre ws, filaTot + 2, filaTot, "SOLICITADO POR INTERNOMEX", "=H" & filaIntx
    If hayFact Then
        Cuadre ws, filaTot + 3, filaTot, "TOTAL FACTURAS (XML)", "=SUM('" & HOJA_FACT & "'!I:I)"
        f = filaTot + 3
    Else
        ws.Cells(filaTot + 3, 12).Value = "TOTAL FACTURAS (XML)"
        ws.Cells(filaTot + 3, 15).Value = "SIN FACTURAS"
        f = filaTot + 3
    End If
    ws.Range("M" & filaTot & ":N" & f).NumberFormat = MONEDA
    ws.Range("L" & filaTot - 1 & ":O" & f).Borders.LineStyle = xlContinuous
    ws.Range("L" & filaTot & ":L" & f).Font.Bold = True

    ws.Columns("A").ColumnWidth = 34
    ws.Columns("B:C").ColumnWidth = 16
    ws.Columns("D:E").ColumnWidth = 3
    ws.Columns("F").ColumnWidth = 36
    ws.Columns("G").ColumnWidth = 12
    ws.Columns("H").ColumnWidth = 15
    ws.Columns("I").ColumnWidth = 34
    ws.Columns("J:K").ColumnWidth = 3
    ws.Columns("L").ColumnWidth = 34
    ws.Columns("M:Q").ColumnWidth = 16
    ws.Columns("R").ColumnWidth = 70
    ws.Tab.Color = RGB(255, 192, 0)
End Sub

Private Sub Cuadre(ByVal ws As Worksheet, ByVal r As Long, ByVal filaTot As Long, ByVal texto As String, ByVal frm As String)
    Dim tol As Double
    tol = ANum(Cfg("Tolerancia para cuadrar (pesos)"))
    If tol <= 0 Then tol = 0.05
    ws.Cells(r, 12).Value = texto
    ws.Cells(r, 13).Formula = frm
    ws.Cells(r, 14).Formula = "=ROUND(M" & filaTot & "-M" & r & ",2)"
    ws.Cells(r, 15).Formula = "=IF(ABS(N" & r & ")<=" & Replace(CStr(tol), ",", ".") & ",""CUADRA"",""REVISAR"")"
    PintaDiferencia ws.Cells(r, 15)
End Sub

Private Sub PintaDiferencia(ByVal rg As Range)
    Dim fc As FormatCondition
    rg.FormatConditions.Delete
    If rg.Column = 15 Then
        Set fc = rg.FormatConditions.Add(xlCellValue, xlEqual, "=""CUADRA""")
        fc.Interior.Color = RGB(198, 239, 206)
        Set fc = rg.FormatConditions.Add(xlCellValue, xlEqual, "=""REVISAR""")
        fc.Interior.Color = RGB(255, 199, 206)
    Else
        Set fc = rg.FormatConditions.Add(xlCellValue, xlNotBetween, "=-0.05", "=0.05")
        fc.Interior.Color = RGB(255, 199, 206)
    End If
End Sub

Private Sub Titulo(ByVal rg As Range, ByVal texto As String)
    rg.Merge
    rg.Value = texto
    rg.Font.Bold = True
    rg.Interior.Color = RGB(255, 192, 0)
    rg.HorizontalAlignment = xlCenter
End Sub

Private Sub Encab(ByVal rg As Range, ByVal textos As Variant)
    Dim i As Long
    For i = 0 To UBound(textos)
        rg.Cells(1, i + 1).Value = textos(i)
    Next i
    rg.Font.Bold = True
    rg.Font.Color = RGB(255, 255, 255)
    rg.Interior.Color = RGB(68, 84, 106)
    rg.HorizontalAlignment = xlCenter
    rg.WrapText = True
End Sub
