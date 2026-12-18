Attribute VB_Name = "Inventario"
Option Explicit
'==========================================================================
' Inventario de lotes (Google Sheet "INVENTARIO", descargado como .xlsx o .csv)
' Se carga a la hoja "Inventario" de este libro y se usa al pasar folios al
' control personal: CLIENTE (con copropietarios) y SUPERFICIE por LOTE.
'==========================================================================

Private Const H_INV As String = "Inventario"
Private Const FILA_DATOS As Long = 3
'columnas de la hoja Inventario
Private Const I_LOTE As Long = 1
Private Const I_CLIENTE As Long = 2
Private Const I_COPROP As Long = 3
Private Const I_SUP As Long = 4
Private Const I_REF As Long = 5
Private Const I_ESTATUS As Long = 6
Private Const I_ACT As Long = 7
Private Const NC_INV As Long = 7

Private idxInv As Object      'LOTE normalizado -> fila en la hoja Inventario
Private datInv As Variant

'--------------------------------------------------------------------------
' Botón
'--------------------------------------------------------------------------
Public Sub ActualizarInventario()
    Dim ruta As String
    With Application.FileDialog(3)
        .Title = "Elige el inventario descargado de Drive (.xlsx o .csv)"
        .Filters.Clear
        .Filters.Add "Excel o CSV", "*.xlsx;*.xls;*.xlsm;*.csv"
        .AllowMultiSelect = False
        .InitialFileName = Environ$("USERPROFILE") & "\Downloads\"
        If .Show <> -1 Then Exit Sub
        ruta = .SelectedItems(1)
    End With
    CargarInventario ruta
End Sub

Public Sub PruebaInventario(ruta As String)
    Asignacion.SinMensajes = True
    CargarInventario ruta
    Asignacion.SinMensajes = False
End Sub

Private Sub CargarInventario(ruta As String)
    Dim wb As Workbook, ws As Worksheet, wsI As Worksheet, hdr As Long, v As Variant
    Dim cLote As Long, cCli As Long, cCop As Long, cSup As Long, cRef As Long, cEst As Long, cAct As Long
    Dim ult As Long, nc As Long, r As Long, n As Long, out() As Variant, lote As String, actualizado As String

    Application.ScreenUpdating = False
    Application.StatusBar = "Abriendo el inventario…"
    Set wb = Workbooks.Open(Filename:=ruta, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False, Local:=True)
    For Each ws In wb.Worksheets
        hdr = FilaEncabezado(ws)
        If hdr > 0 Then Exit For
    Next ws
    If hdr = 0 Then
        wb.Close False
        Application.StatusBar = False: Application.ScreenUpdating = True
        AvisoInv "No encontré las columnas LOTE, CLIENTE y SUPERFICIE en " & Mid(ruta, InStrRev(ruta, "\") + 1) & "."
        Exit Sub
    End If
    nc = ws.Cells(hdr, ws.Columns.Count).End(xlToLeft).Column
    cLote = col(ws, hdr, nc, "LOTE"): cCli = col(ws, hdr, nc, "CLIENTE")
    cCop = col(ws, hdr, nc, "COPROPIETARIO"): cSup = col(ws, hdr, nc, "SUPERFICIE")
    cRef = col(ws, hdr, nc, "REFERENCIA"): cEst = col(ws, hdr, nc, "ESTATUS")
    cAct = col(ws, hdr, nc, "ACTUALIZADO")
    ult = ws.Cells(ws.Rows.Count, cLote).End(xlUp).Row
    Application.StatusBar = "Leyendo " & Format(ult - hdr, "#,##0") & " lotes…"
    v = ws.Range(ws.Cells(1, 1), ws.Cells(ult, nc)).Value2

    ReDim out(1 To ult - hdr, 1 To NC_INV)
    For r = hdr + 1 To ult
        lote = Trim(CStr(Nz(v(r, cLote))))
        If lote <> "" Then
            n = n + 1
            out(n, I_LOTE) = "'" & lote
            out(n, I_CLIENTE) = "'" & Trim(CStr(Nz(v(r, cCli))))
            If cCop > 0 Then out(n, I_COPROP) = "'" & Trim(CStr(Nz(v(r, cCop))))
            If cSup > 0 Then out(n, I_SUP) = Numero(v(r, cSup))
            If cRef > 0 Then out(n, I_REF) = Nz(v(r, cRef))
            If cEst > 0 Then out(n, I_ESTATUS) = "'" & Trim(CStr(Nz(v(r, cEst))))
            If cAct > 0 Then
                out(n, I_ACT) = Nz(v(r, cAct))
                If actualizado = "" And CStr(out(n, I_ACT)) <> "" Then actualizado = TextoFecha(out(n, I_ACT))
            End If
        End If
    Next r
    wb.Close False

    Set wsI = ThisWorkbook.Worksheets(H_INV)
    wsI.Range(wsI.Cells(FILA_DATOS, 1), wsI.Cells(wsI.Rows.Count, NC_INV)).ClearContents
    If n > 0 Then wsI.Cells(FILA_DATOS, 1).Resize(n, NC_INV).Value = SubM(out, n, NC_INV)
    wsI.Range("B1").Value = "Inventario: " & Format(n, "#,##0") & " lotes · actualizado en Drive: " & IIf(actualizado = "", "(sin fecha)", actualizado) & _
                            " · cargado: " & Format(Now, "dd/mm/yyyy hh:mm")
    Set idxInv = Nothing
    Application.StatusBar = False
    Application.ScreenUpdating = True
    AvisoInv "Inventario cargado: " & Format(n, "#,##0") & " lotes." & vbCrLf & "Actualizado en Drive: " & IIf(actualizado = "", "(sin fecha)", actualizado)
End Sub

'--------------------------------------------------------------------------
' Consulta (la usa ControlPersonal)
'--------------------------------------------------------------------------
' Devuelve True si el lote está en el inventario; cliente = "TITULAR Y COPROPIETARIO…"
Public Function BuscarLote(ByVal lote As String, cliente As String, superficie As Variant) As Boolean
    Dim r As Long, cop As String
    If idxInv Is Nothing Then Indexar
    lote = UCase(Trim(lote))
    cliente = "": superficie = Empty
    If lote = "" Or Not idxInv.Exists(lote) Then Exit Function
    r = idxInv(lote)
    cliente = Trim(CStr(Nz(datInv(r, I_CLIENTE))))
    If UCase(cliente) = "SIN ESPECIFICAR" Then cliente = ""
    cop = Trim(CStr(Nz(datInv(r, I_COPROP))))
    If cliente <> "" And cop <> "" And UCase(cop) <> "SIN ESPECIFICAR" And UCase(cop) <> "N/A" Then cliente = UnirNombres(cliente, cop)
    superficie = datInv(r, I_SUP)
    If UCase(cliente) = "SIN ESPECIFICAR" Or UCase(cliente) = "N/A" Then cliente = ""
    BuscarLote = (cliente <> "")
End Function

Public Function FechaInventario() As String
    Dim t As String
    t = CStr(ThisWorkbook.Worksheets(H_INV).Range("B1").Value)
    If InStr(t, "actualizado en Drive: ") > 0 Then
        t = Mid(t, InStr(t, "actualizado en Drive: ") + 22)
        If InStr(t, " ·") > 0 Then t = Left(t, InStr(t, " ·") - 1)
        FechaInventario = t
    End If
End Function

Public Function HayInventario() As Boolean
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(H_INV)
    HayInventario = (ws.Cells(ws.Rows.Count, 1).End(xlUp).Row >= FILA_DATOS)
End Function

Private Sub Indexar()
    Dim ws As Worksheet, ult As Long, r As Long
    Set idxInv = CreateObject("Scripting.Dictionary")
    Set ws = ThisWorkbook.Worksheets(H_INV)
    ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ult < FILA_DATOS Then datInv = Empty: Exit Sub
    datInv = ws.Range(ws.Cells(FILA_DATOS, 1), ws.Cells(ult, NC_INV)).Value
    If Not IsArray(datInv) Then Exit Sub
    For r = 1 To UBound(datInv, 1)
        idxInv(UCase(Trim(CStr(Nz(datInv(r, I_LOTE)))))) = r
    Next r
End Sub

' "<TITULAR>" + "<COPROPIETARIO 1> - <COPROPIETARIO 2>"
'   -> "<TITULAR>, <COPROPIETARIO 1> Y <COPROPIETARIO 2>"
Private Function UnirNombres(titular As String, cop As String) As String
    Dim p() As String, i As Long, todos As New Collection, t As String
    todos.Add titular
    p = Split(Replace(Replace(cop, " / ", " - "), ";", " - "), " - ")
    For i = 0 To UBound(p)
        If Trim(p(i)) <> "" Then todos.Add Trim(p(i))
    Next i
    For i = 1 To todos.Count
        If i = 1 Then
            t = todos(i)
        ElseIf i = todos.Count Then
            t = t & " Y " & todos(i)
        Else
            t = t & ", " & todos(i)
        End If
    Next i
    UnirNombres = t
End Function

'--------------------------------------------------------------------------
' Utilidades
'--------------------------------------------------------------------------
Private Function FilaEncabezado(ws As Worksheet) As Long
    Dim r As Long, nc As Long
    For r = 1 To 10
        nc = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If col(ws, r, nc, "LOTE") > 0 And col(ws, r, nc, "CLIENTE") > 0 And col(ws, r, nc, "SUPERFICIE") > 0 Then
            FilaEncabezado = r: Exit Function
        End If
    Next r
End Function

' columna cuyo encabezado empieza con el nombre (COPROPIETARIO (S) -> "COPROPIETARIO")
Private Function col(ws As Worksheet, r As Long, nc As Long, nombre As String) As Long
    Dim c As Long, t As String
    For c = 1 To nc
        t = UCase(Trim(CStr(Nz(ws.Cells(r, c).Value))))
        If t = nombre Or t Like nombre & " (*" Or t Like nombre & "(*" Then col = c: Exit Function
    Next c
End Function

Private Function Nz(x As Variant) As Variant
    If IsError(x) Or IsNull(x) Or IsEmpty(x) Then Nz = "" Else Nz = x
End Function

' 213.68 o "213,68" (coma decimal) -> 213.68
Private Function Numero(x As Variant) As Variant
    Dim s As String
    x = Nz(x)
    If VarType(x) <> vbString Then Numero = x: Exit Function
    s = Trim(Replace(Replace(x, " ", ""), "m2", "", , , vbTextCompare))
    If s = "" Then Numero = Empty: Exit Function
    If InStr(s, ",") > 0 And InStr(s, ".") = 0 Then s = Replace(s, ",", ".")
    s = Replace(s, ",", "")
    If IsNumeric(Replace(s, ".", "")) Then Numero = Val(s) Else Numero = "'" & x
End Function

Private Function TextoFecha(x As Variant) As String
    If VarType(x) = vbDouble Or VarType(x) = vbDate Then
        TextoFecha = Format(CDate(x), "dd/mm/yyyy hh:mm")
    Else
        TextoFecha = CStr(x)
    End If
End Function

Private Function SubM(m As Variant, n As Long, nc As Long) As Variant
    Dim o() As Variant, i As Long, j As Long
    ReDim o(1 To n, 1 To nc)
    For i = 1 To n
        For j = 1 To nc: o(i, j) = m(i, j): Next j
    Next i
    SubM = o
End Function

Private Sub AvisoInv(texto As String)
    Asignacion.UltimoAviso = texto
    If Asignacion.SinMensajes Then Debug.Print texto Else MsgBox texto, vbInformation, "Inventario"
End Sub


