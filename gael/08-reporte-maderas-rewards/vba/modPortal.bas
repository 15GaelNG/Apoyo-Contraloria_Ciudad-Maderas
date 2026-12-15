Attribute VB_Name = "modPortal"
Option Explicit
'==============================================================
' Paso 2. Cargar Excel del portal Maderas Rewards
' Pega en la hoja MADERAS REWARDS solo los lotes del CONCENTRADO
' y llena REFERIDO y CTA CLABE por LOTE (sin BUSCARV a mano).
'==============================================================

Public Sub CargarPortal()
    Dim ruta As String, wbO As Workbook, wsO As Worksheet, ws As Worksheet, wsP As Worksheet, wsC As Worksheet
    Dim filaEnc As Long, cLote As Long, cUsu As Long, cClabe As Long, ultCol As Long, ult As Long
    Dim lotes As Object, datos As Object, r As Long, lote As String, dest As Long, filaYa As Object
    Dim llenos As Long, faltan As Long, sinClabe As Long, uC As Long, lista As String

    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    uC = UltimaFilaConc()
    If uC < FILA_DATOS Then
        Aviso "El CONCENTRADO est" & ChrW(225) & " vac" & ChrW(237) & "o. Primero haz el paso 1 (pagos del CRM).", vbExclamation
        Exit Sub
    End If
    ruta = ElegirArchivo("Paso 2: elige el Excel que exportaste del portal Maderas Rewards")
    If ruta = "" Then Exit Sub

    On Error GoTo fallo
    Rapido True
    Avance "leyendo el Excel del portal..."
    Set wbO = AbrirLibro(ruta)
    For Each ws In wbO.Worksheets
        filaEnc = BuscaFilaEnc(ws, 10, "Lote", "Usuario")
        If filaEnc > 0 Then Set wsO = ws: Exit For
    Next ws
    If wsO Is Nothing Then
        wbO.Close False
        Rapido False
        Aviso "Este archivo no parece la exportaci" & ChrW(243) & "n del portal (no trae las columnas Lote y Usuario).", vbExclamation
        Exit Sub
    End If
    cLote = ColumnaDe(wsO, filaEnc, "Lote")
    cUsu = ColumnaDe(wsO, filaEnc, "Usuario")
    cClabe = ColumnaDe(wsO, filaEnc, "Cuenta CLABE|CLABE|CTA CLABE")
    ultCol = wsO.Cells(filaEnc, wsO.Columns.Count).End(xlToLeft).Column
    ult = wsO.UsedRange.Row + wsO.UsedRange.Rows.Count - 1

    ' Lotes que hay en el CONCENTRADO
    Set lotes = CreateObject("Scripting.Dictionary")
    For r = FILA_DATOS To uC
        lote = Normaliza(CStr(wsC.Cells(r, C_LOTE).Value))
        If Len(lote) > 0 Then lotes(lote) = True
    Next r

    ' Copia a la hoja MADERAS REWARDS: encabezados + filas de esos lotes (una vez por lote)
    Set wsP = ThisWorkbook.Worksheets(HOJA_PORTAL)
    Set filaYa = CreateObject("Scripting.Dictionary")
    ' Conserva lo que ya estaba (cortes anteriores del mes)
    If Len(CStr(wsP.Range("A1").Value)) > 0 Then
        Dim cL As Long
        cL = ColumnaDe(wsP, 1, "Lote")
        If cL > 0 Then
            For r = 2 To UltimaFila(wsP, cL)
                lote = Normaliza(CStr(wsP.Cells(r, cL).Value))
                If Len(lote) > 0 Then filaYa(lote) = r
            Next r
        End If
    End If
    If filaYa.Count = 0 Then
        wsP.Cells.Clear
        wsO.Range(wsO.Cells(filaEnc, 1), wsO.Cells(filaEnc, ultCol)).Copy
        wsP.Range("A1").PasteSpecial xlPasteValues
        wsP.Rows(1).Font.Bold = True
    End If
    dest = UltimaFila(wsP, 1, 1) + 1
    Set datos = CreateObject("Scripting.Dictionary")
    For r = filaEnc + 1 To ult
        lote = Normaliza(CStr(wsO.Cells(r, cLote).Value))
        If lotes.Exists(lote) And Not datos.Exists(lote) Then
            If cClabe > 0 Then
                datos(lote) = Array(CStr(wsO.Cells(r, cUsu).Value), TextoClabe(wsO.Cells(r, cClabe)))
            Else
                datos(lote) = Array(CStr(wsO.Cells(r, cUsu).Value), "")
            End If
            If Not filaYa.Exists(lote) Then
                wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, ultCol)).Copy
                wsP.Cells(dest, 1).PasteSpecial xlPasteValues
                filaYa(lote) = dest
                dest = dest + 1
            End If
        End If
    Next r
    Application.CutCopyMode = False
    wbO.Close False
    Set wbO = Nothing
    If cClabe > 0 Then wsP.Columns(cClabe).NumberFormat = "@"
    wsP.Cells.Font.Size = 9

    ' Llena REFERIDO y CLABE en el CONCENTRADO
    For r = FILA_DATOS To uC
        lote = Normaliza(CStr(wsC.Cells(r, C_LOTE).Value))
        If Len(lote) = 0 Then GoTo sig
        wsC.Range(wsC.Cells(r, C_REFERIDO), wsC.Cells(r, C_CLABE)).Interior.Pattern = xlNone
        If datos.Exists(lote) Then
            wsC.Cells(r, C_REFERIDO).Value = datos(lote)(0)
            wsC.Cells(r, C_CLABE).NumberFormat = "@"
            wsC.Cells(r, C_CLABE).Value = datos(lote)(1)
            llenos = llenos + 1
            If Len(Trim$(datos(lote)(1))) = 0 Then
                wsC.Cells(r, C_CLABE).Interior.Color = RGB(255, 255, 0)
                sinClabe = sinClabe + 1
            End If
        ElseIf Len(CStr(wsC.Cells(r, C_REFERIDO).Value)) = 0 Then
            wsC.Range(wsC.Cells(r, C_REFERIDO), wsC.Cells(r, C_CLABE)).Interior.Color = RGB(255, 255, 0)
            faltan = faltan + 1
            lista = lista & vbCrLf & "  - " & wsC.Cells(r, C_LOTE).Value
        End If
sig:
    Next r

    Rapido False
    Estado 2, "Listo: " & llenos & " con referido" & IIf(faltan + sinClabe > 0, ", " & (faltan + sinClabe) & " por revisar (amarillo)", "")
    If gModoPrueba Then Exit Sub
    IrConcentrado
    Aviso "Listo. Llen" & ChrW(233) & " REFERIDO y CTA CLABE en " & llenos & " filas." & vbCrLf & _
          IIf(faltan > 0, faltan & " lotes no est" & ChrW(225) & "n en el portal (marcados en amarillo):" & lista & vbCrLf, "") & _
          IIf(sinClabe > 0, sinClabe & " referidos no tienen CLABE en el portal (amarillo)." & vbCrLf, "") & vbCrLf & _
          "Sigue con el paso 3 (Cuentas por pagar).", IIf(faltan + sinClabe > 0, vbExclamation, vbInformation)
    Exit Sub
fallo:
    Rapido False
    On Error Resume Next
    Application.CutCopyMode = False
    If Not wbO Is Nothing Then wbO.Close False
    Aviso "Ocurri" & ChrW(243) & " un problema al leer el Excel del portal: " & Err.Description, vbCritical
End Sub

Private Function TextoClabe(ByVal c As Range) As String
    ' Las CLABE numericas (18 digitos) se leen como texto para no perder digitos
    If IsError(c.Value) Then Exit Function
    If IsNumeric(c.Value) And Not IsEmpty(c.Value) And VarType(c.Value) <> vbString Then
        TextoClabe = Format$(c.Value, "000000000000000000")
    Else
        TextoClabe = Trim$(CStr(c.Value))
    End If
End Function
