Attribute VB_Name = "modCxp"
Option Explicit
'==============================================================
' Paso 3. Cargar la descarga de Cuentas por pagar
' Pega en la hoja Cxp las solicitudes de MADERAS REWARDS (sin repetir
' por numero #) y convierte CANTIDAD a numero.
'==============================================================

Public Sub CargarCxp()
    Dim ruta As String, wbO As Workbook, wsO As Worksheet, ws As Worksheet, wsX As Worksheet
    Dim filaEnc As Long, ultCol As Long, ult As Long, r As Long, dest As Long
    Dim cNum As Long, cCant As Long, cJust As Long, cRefB As Long, cProv As Long
    Dim ya As Object, num As String, txt As String, filtro As String, proveedor As String
    Dim agregadas As Long, repetidas As Long, total As Double, xCant As Long, xNum As Long

    ruta = ElegirArchivo("Paso 3: elige la descarga de Cuentas por pagar")
    If ruta = "" Then Exit Sub

    On Error GoTo fallo
    Rapido True
    Avance "leyendo Cuentas por pagar..."
    Set wbO = AbrirLibro(ruta)
    For Each ws In wbO.Worksheets
        filaEnc = BuscaFilaEnc(ws, 10, "CANTIDAD", "PROVEEDOR", "EMPRESA")
        If filaEnc > 0 Then Set wsO = ws: Exit For
    Next ws
    If wsO Is Nothing Then
        wbO.Close False
        Rapido False
        Aviso "Este archivo no parece la descarga de Cuentas por pagar (no trae CANTIDAD, PROVEEDOR y EMPRESA).", vbExclamation
        Exit Sub
    End If
    ultCol = wsO.Cells(filaEnc, wsO.Columns.Count).End(xlToLeft).Column
    ult = wsO.UsedRange.Row + wsO.UsedRange.Rows.Count - 1
    cNum = ColumnaDe(wsO, filaEnc, "#|FOLIO|ID")
    cCant = ColumnaDe(wsO, filaEnc, "CANTIDAD")
    cJust = ColumnaDe(wsO, filaEnc, "JUSTIFICACION|JUSTIFICACI" & ChrW(211) & "N")
    cRefB = ColumnaDe(wsO, filaEnc, "REFERENCIA BANCARIA")
    cProv = ColumnaDe(wsO, filaEnc, "PROVEEDOR")
    filtro = SinEspacios(Cfg("Texto que identifica la solicitud en Cxp"))
    proveedor = Normaliza(Cfg("Proveedor (persona que factura)"))

    Set wsX = ThisWorkbook.Worksheets(HOJA_CXP)
    If Len(CStr(wsX.Range("A3").Value)) = 0 Then
        ' Primera carga del mes: titulos y encabezados como en la descarga
        wsX.Cells.Clear
        wsX.Range("A1").Value = "CUENTAS POR PAGAR"
        wsX.Range("A2").Value = "LISTADO DE PAGOS A AUTORIZAR"
        wsX.Range("A1:A2").Font.Bold = True
        wsO.Range(wsO.Cells(filaEnc, 1), wsO.Cells(filaEnc, ultCol)).Copy
        wsX.Range("A3").PasteSpecial xlPasteValues
        Application.CutCopyMode = False
        wsX.Rows(3).Font.Bold = True
        ' Las tablas dinamicas necesitan que todas las columnas tengan nombre
        For r = 1 To ultCol
            If Len(Trim$(CStr(wsX.Cells(3, r).Value))) = 0 Then wsX.Cells(3, r).Value = "COLUMNA " & r
        Next r
    End If
    xNum = ColumnaDe(wsX, 3, "#|FOLIO|ID")
    xCant = ColumnaDe(wsX, 3, "CANTIDAD")
    Set ya = CreateObject("Scripting.Dictionary")
    If xNum > 0 Then
        For r = 4 To UltimaFila(wsX, xCant, 3)
            num = Trim$(CStr(wsX.Cells(r, xNum).Value))
            If Len(num) > 0 Then ya(num) = True
        Next r
    End If
    dest = UltimaFila(wsX, xCant, 3) + 1

    For r = filaEnc + 1 To ult
        If Len(Trim$(CStr(wsO.Cells(r, cCant).Value))) = 0 Then GoTo sig
        ' Solo solicitudes de Maderas Rewards (por justificacion, referencia bancaria o proveedor)
        txt = ""
        If cJust > 0 Then txt = txt & SinEspacios(CStr(wsO.Cells(r, cJust).Value))
        If cRefB > 0 Then txt = txt & "|" & SinEspacios(CStr(wsO.Cells(r, cRefB).Value))
        If Len(filtro) > 0 And InStr(txt, filtro) = 0 Then
            If Len(proveedor) = 0 Or Normaliza(CStr(wsO.Cells(r, cProv).Value)) <> proveedor Then GoTo sig
        End If
        If cNum > 0 Then
            num = Trim$(CStr(wsO.Cells(r, cNum).Value))
            If ya.Exists(num) Then repetidas = repetidas + 1: GoTo sig
            ya(num) = True
        End If
        ' Copia columna por columna segun el encabezado (por si Cxp cambia el orden)
        Dim jx As Long, jo As Long
        For jx = 1 To wsX.Cells(3, wsX.Columns.Count).End(xlToLeft).Column
            jo = ColumnaDe(wsO, filaEnc, CStr(wsX.Cells(3, jx).Value))
            If jo > 0 Then wsX.Cells(dest, jx).Value = wsO.Cells(r, jo).Value
        Next jx
        wsX.Cells(dest, xCant).Value = ANum(wsX.Cells(dest, xCant).Value)
        total = total + wsX.Cells(dest, xCant).Value
        agregadas = agregadas + 1
        dest = dest + 1
sig:
    Next r
    Application.CutCopyMode = False
    wbO.Close False
    Set wbO = Nothing
    wsX.Columns(xCant).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
    wsX.Cells.Font.Size = 9

    Rapido False
    Estado 3, "Listo: " & agregadas & " solicitudes (" & Format$(total, "$#,##0.00") & ")"
    If gModoPrueba Then Exit Sub
    IrCxp
    Aviso "Listo. Agregu" & ChrW(233) & " " & agregadas & " solicitudes de Maderas Rewards a la hoja Cxp por " & Format$(total, "$#,##0.00") & "." & vbCrLf & _
          IIf(repetidas > 0, repetidas & " ya estaban y no se repitieron." & vbCrLf, "") & vbCrLf & _
          "Captura en INICIO el monto que solicit" & ChrW(243) & " Internomex para este corte (puedes pegarlo tal cual viene en el correo)." & vbCrLf & _
          "Cuando lleguen las facturas, sigue con el paso 4.", vbInformation
    Exit Sub
fallo:
    Rapido False
    On Error Resume Next
    Application.CutCopyMode = False
    If Not wbO Is Nothing Then wbO.Close False
    Aviso "Ocurri" & ChrW(243) & " un problema al leer Cuentas por pagar: " & Err.Description, vbCritical
End Sub

Public Function CorteDeJustificacion(ByVal just As String) As Variant
    ' La fecha del corte es el ultimo bloque de la justificacion: ...||MADERAS REWARDS||09-10-2026
    Dim p As Variant
    p = Split(just, "||")
    If UBound(p) < 0 Then CorteDeJustificacion = Empty: Exit Function
    CorteDeJustificacion = AFecha(Trim$(p(UBound(p))))
End Function
