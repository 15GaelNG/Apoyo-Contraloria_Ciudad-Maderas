Attribute VB_Name = "ControlPersonal"
Option Explicit
'==========================================================================
' Pasa los folios asignados hoy a una persona a su archivo de control
' personal (ej. "REVISION TRAMITES PV.xlsx" de <NOMBRE>).
'
' Formato de su control (desde el 23/11/2026), 46 columnas A:AT:
'   A NOMBRE TRAMITE   B COMENTARIOS   C FECHA DE ASIGNACION      (suyas)
'   D #   E EMPRESA   F REFERENCIA(=REF. LOTE)   G CLIENTE   H LOTE
'   I ADMINISTRADORA / NUEVO CLIENTE   J SUPERFICIE              (suyas)
'   K APORTADO (= IMPORTE APORTADO del reporte)
'   L..AT = columnas H..AP de ASIGNACION DIARIA (F ENTREGA PV … ASIGNACIÓN)
' Lo que ya está en su archivo no se toca. Si el folio ya existe, solo se
' cambia su FECHA DE ASIGNACION y la fila original se guarda en HISTORICO.
'==========================================================================

Private Const H_ASIG As String = "ASIGNACION DIARIA"
Private Const NC_CTRL As Long = 46          'A:AT
Private Const C_FOLIO As Long = 4           'D
Private Const C_FECHA As Long = 3           'C
Private Const H_HIST As String = "HISTORICO"

'--------------------------------------------------------------------------
' Botón
'--------------------------------------------------------------------------
Public Sub PasarAMiControl()
    Dim quien As String, ruta As String
    quien = Trim(CStr(ThisWorkbook.Worksheets(H_ASIG).Range("C1").Value))
    If quien = "" Or InStr(quien, ",") > 0 Then
        quien = Trim(InputBox("¿De quién es el control personal?" & vbCrLf & _
                              "(el nombre como aparece en la columna ASIGNACIÓN)", "Pasar a mi control", _
                              Trim(Split(quien & ",", ",")(0))))
    End If
    If quien = "" Then Exit Sub
    quien = UCase(quien)

    'cada vez elige (sube) su archivo de control
    With Application.FileDialog(3)
        .Title = "Elige el archivo de control de " & quien
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsx;*.xlsm;*.xls"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub
        ruta = .SelectedItems(1)
    End With
    Pasar ruta, quien, Date
End Sub

Public Sub PruebaPasar(ruta As String, quien As String, fecha As Date)
    Asignacion.SinMensajes = True
    Pasar ruta, UCase(quien), fecha
    Asignacion.SinMensajes = False
End Sub

'--------------------------------------------------------------------------
' Proceso
'--------------------------------------------------------------------------
Private Sub Pasar(ruta As String, quien As String, fecha As Date)
    Dim wsA As Worksheet, ultA As Long, datos As Variant, r As Long, n As Long
    Dim wb As Workbook, yaAbierto As Boolean, wsC As Worksheet, wsH As Worksheet
    Dim idx As Object, ultC As Long, plantilla As Long, f As String, fila As Long
    Dim nNuevos As Long, nFecha As Long, nIgual As Long, salida() As Variant, c As Long
    Dim anterior As Variant, nombreArch As String
    Dim cliInv As String, supInv As Variant, nInv As Long, sinInv As String, notaInv As String

    '--- folios de esa persona en ASIGNACION DIARIA
    Set wsA = ThisWorkbook.Worksheets(H_ASIG)
    ultA = wsA.Cells(wsA.Rows.Count, 1).End(xlUp).Row
    If ultA < 3 Then Aviso "ASIGNACION DIARIA está vacía. Primero asigna los folios del día.": Exit Sub
    datos = wsA.Range(wsA.Cells(3, 1), wsA.Cells(ultA, 42)).Value
    For r = 1 To UBound(datos, 1)
        If UCase(t(datos(r, 42))) = quien Then n = n + 1
    Next r
    If n = 0 Then Aviso "Hoy no hay folios asignados a " & quien & " en ASIGNACION DIARIA.": Exit Sub

    '--- abrir su archivo (o usarlo si ya lo tiene abierto)
    nombreArch = Mid(ruta, InStrRev(ruta, "\") + 1)
    On Error Resume Next
    Set wb = Workbooks(nombreArch)
    On Error GoTo 0
    If Not wb Is Nothing Then
        If LCase(wb.FullName) <> LCase(ruta) Then Aviso "Ya hay otro archivo abierto con el nombre " & nombreArch & ". Ciérralo e inténtalo de nuevo.": Exit Sub
        yaAbierto = True
    Else
        Application.ScreenUpdating = False
        Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, AddToMru:=False)
        If wb.ReadOnly Then
            wb.Close False
            Application.ScreenUpdating = True
            Aviso "El archivo está abierto por otra persona o es de solo lectura:" & vbCrLf & ruta
            Exit Sub
        End If
    End If
    Set wsC = HojaControl(wb)
    If wsC Is Nothing Then
        If Not yaAbierto Then wb.Close False
        Application.ScreenUpdating = True
        Aviso "No encontré la hoja de control en " & nombreArch & " (una hoja cuya celda A1 diga NOMBRE TRAMITE)."
        Exit Sub
    End If
    Application.ScreenUpdating = False
    Set wsH = HojaHistorico(wb)

    '--- índice de folios que ya están (la última fila de cada folio)
    Set idx = CreateObject("Scripting.Dictionary")
    ultC = UltimaFila(wsC)
    For r = 2 To ultC
        f = Clave(wsC.Cells(r, C_FOLIO).Value)
        If f <> "" Then idx(f) = r
    Next r
    'fila modelo para el formato: la última que ya usa el formato de 46 columnas
    For r = ultC To 2 Step -1
        If Not IsEmpty(wsC.Cells(r, NC_CTRL).Value) Then plantilla = r: Exit For
    Next r

    For r = 1 To UBound(datos, 1)
        If UCase(t(datos(r, 42))) = quien Then
            f = Clave(datos(r, 1))
            If idx.Exists(f) Then
                fila = idx(f)
                anterior = wsC.Cells(fila, C_FECHA).Value
                If IsDate(anterior) Then
                    If Int(CDate(anterior)) = Int(fecha) Then nIgual = nIgual + 1: GoTo siguiente
                End If
                AgregarHistorico wsH, wsC, fila, anterior, fecha
                wsC.Cells(fila, C_FECHA).Value = Int(fecha)
                nFecha = nFecha + 1
            Else
                ultC = ultC + 1
                Do While Not FilaVacia(wsC, ultC): ultC = ultC + 1: Loop   'nunca se escribe sobre una fila con datos
                ReDim salida(1 To 1, 1 To NC_CTRL)
                salida(1, C_FECHA) = Int(fecha)
                salida(1, 4) = v(datos(r, 1))        'D  #
                salida(1, 5) = v(datos(r, 2))        'E  EMPRESA
                salida(1, 6) = v(datos(r, 5))        'F  REFERENCIA = REF. LOTE
                'G CLIENTE y J SUPERFICIE: del inventario por LOTE; si no está, el CLIENTE del reporte
                If Inventario.BuscarLote(t(datos(r, 4)), cliInv, supInv) Then
                    salida(1, 7) = "'" & cliInv
                    If Not IsEmpty(supInv) Then salida(1, 10) = supInv
                    nInv = nInv + 1
                Else
                    salida(1, 7) = v(datos(r, 3))
                    If Not IsEmpty(supInv) Then salida(1, 10) = supInv
                    If sinInv <> "" Then sinInv = sinInv & ", "
                    sinInv = sinInv & t(datos(r, 4))
                End If
                salida(1, 8) = v(datos(r, 4))        'H  LOTE
                'K APORTADO queda vacía para el dato verificado; lo de postventa va en la nota
                For c = 12 To NC_CTRL                'L..AT = H..AP
                    salida(1, c) = v(datos(r, c - 4))
                Next c
                If plantilla > 0 Then
                    wsC.Range(wsC.Cells(plantilla, 1), wsC.Cells(plantilla, NC_CTRL)).Copy
                    wsC.Cells(ultC, 1).PasteSpecial xlPasteFormats
                    Application.CutCopyMode = False
                End If
                wsC.Range(wsC.Cells(ultC, 1), wsC.Cells(ultC, NC_CTRL)).Value = salida
                wsC.Cells(ultC, C_FECHA).NumberFormat = "dd/mm/yyyy"
                NotaAportado wsC.Cells(ultC, 11), datos(r, 19)
                idx(f) = ultC
                nNuevos = nNuevos + 1
            End If
        End If
siguiente:
    Next r

    wb.Save
    If Not yaAbierto Then wb.Close False
    Application.ScreenUpdating = True
    If nNuevos > 0 Then
        If Not Inventario.HayInventario() Then
            notaInv = vbCrLf & vbCrLf & "No hay inventario cargado: CLIENTE quedó como viene en el reporte y SUPERFICIE vacía."
        Else
            notaInv = vbCrLf & vbCrLf & "CLIENTE y SUPERFICIE del inventario (" & Inventario.FechaInventario() & "): " & nInv & " de " & nNuevos & _
                      IIf(sinInv <> "", vbCrLf & "Sin titular en el inventario (CLIENTE queda como en el reporte): " & sinInv, "")
        End If
    End If
    Aviso "Control de " & quien & " (" & nombreArch & "):" & vbCrLf & _
          "  " & nNuevos & " folios nuevos agregados al final" & vbCrLf & _
          "  " & nFecha & " folios que ya estaban: se cambió su fecha de asignación (la fila original quedó en HISTORICO)" & _
          IIf(nIgual > 0, vbCrLf & "  " & nIgual & " ya tenían la fecha de hoy (sin cambios)", "") & notaInv
End Sub

'--------------------------------------------------------------------------
' HISTORICO: fecha del cambio, fila, fecha anterior y nueva, y la fila original completa
'--------------------------------------------------------------------------
Private Function HojaHistorico(wb As Workbook) As Worksheet
    Dim ws As Worksheet, enc As Variant, i As Long
    On Error Resume Next
    Set ws = wb.Worksheets(H_HIST)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = H_HIST
        ws.Range("A1:E1").Value = Array("FECHA DEL CAMBIO", "FILA EN EL CONTROL", "CAMBIO", "VALOR ANTERIOR", "VALOR NUEVO")
        enc = EncabezadosControl()
        For i = 1 To NC_CTRL
            ws.Cells(1, 5 + i).Value = "ORIGINAL: " & enc(i - 1)
        Next i
        With ws.Range(ws.Cells(1, 1), ws.Cells(1, 5 + NC_CTRL))
            .Font.Bold = True
            .Interior.color = RGB(221, 235, 247)
        End With
        ws.Range(ws.Cells(1, 1), ws.Cells(1, 5)).Interior.color = RGB(255, 242, 204)
        ws.Columns("A").ColumnWidth = 17: ws.Columns("B:C").ColumnWidth = 14
        ws.Columns("D:E").ColumnWidth = 14
        ws.Range("A1").AutoFilter
    End If
    Set HojaHistorico = ws
End Function

Private Sub AgregarHistorico(wsH As Worksheet, wsC As Worksheet, fila As Long, anterior As Variant, nueva As Date)
    Dim r As Long
    r = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row + 1
    wsH.Cells(r, 1).Value = Now
    wsH.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
    wsH.Cells(r, 2).Value = fila
    wsH.Cells(r, 3).Value = "FECHA DE ASIGNACION"
    wsH.Cells(r, 4).Value = anterior
    wsH.Cells(r, 4).NumberFormat = "dd/mm/yyyy"
    wsH.Cells(r, 5).Value = nueva
    wsH.Cells(r, 5).NumberFormat = "dd/mm/yyyy"
    wsC.Range(wsC.Cells(fila, 1), wsC.Cells(fila, NC_CTRL)).Copy
    wsH.Cells(r, 6).PasteSpecial xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False
End Sub

Private Function EncabezadosControl() As Variant
    EncabezadosControl = Array("NOMBRE TRAMITE", "COMENTARIOS", "FECHA DE ASIGNACION", "#", "EMPRESA", "REFERENCIA", "CLIENTE", "LOTE", _
        "ADMINISTRADORA / NUEVO CLIENTE", "SUPERFICIE", "APORTADO", "F ENTREGA PV", "PROCESO", "JUSTIFICACION", "SOLICITANTE", _
        "CUENTA CONTABLE", "CUENTA ORDEN", "COSTO LOTE", "SUPERFICIE", "PRECIO M2", "PREDIAL", "PENALIZACIÓN", "IMPORTE APORTADO", _
        "MANTENIMIENTO", "MOTIVO", "DETALLE MOTIVO", "ULT VOBO", "FECHA VOBO", "CANTIDAD", "PAGADO", "RESTANTE", "DIAS T", _
        "RECHAZOS", "ESTATUS", "F CAPTURA", "HISTORIAL OBS.", "MOVIMIENTO", "USUARIO", "DEPARTAMENTO", "TIEMPO EN EL PANEL", _
        "SOLO HORAS EN EL PANEL", "¿VENCIDO?", "AREA", "ESTATUS", "ASIGNADO", "ASIGNACIÓN")
End Function

'--------------------------------------------------------------------------
' Utilidades
'--------------------------------------------------------------------------
' nota en K con el importe aportado que capturó postventa (sin verificar)
Private Sub NotaAportado(c As Range, x As Variant)
    Dim m As Variant
    m = Monto(x)
    If IsEmpty(m) Then Exit Sub
    If Not c.Comment Is Nothing Then c.Comment.Delete
    If IsNumeric(m) And VarType(m) <> vbString Then
        c.AddComment "Importe aportado según postventa (carátula / reporte): $" & Format(m, "#,##0.00") & vbLf & "Sin verificar."
    Else
        c.AddComment "Importe aportado según postventa: " & t(x) & vbLf & "Sin verificar."
    End If
    c.Comment.Shape.Width = 220: c.Comment.Shape.Height = 45
End Sub

Private Function HojaControl(wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If UCase(Trim(CStr(ws.Range("A1").Value))) Like "NOMBRE TRAMITE*" And Trim(CStr(ws.Range("D1").Value)) = "#" Then
            Set HojaControl = ws: Exit Function
        End If
    Next ws
End Function

' última fila con algo en A:AT. Se lee el contenido directo (no End(xlUp)), porque con
' el filtro puesto End(xlUp) se salta las filas ocultas.
Private Function UltimaFila(ws As Worksheet) As Long
    Dim ur As Range, v As Variant, r As Long, c As Long, n As Long
    Set ur = ws.UsedRange
    n = ur.Row + ur.Rows.Count - 1
    If n < 2 Then UltimaFila = 1: Exit Function
    v = ws.Range(ws.Cells(1, 1), ws.Cells(n, NC_CTRL)).Formula
    For r = n To 2 Step -1
        For c = 1 To NC_CTRL
            If CStr(v(r, c)) <> "" Then UltimaFila = r: Exit Function
        Next c
    Next r
    UltimaFila = 1
End Function

Private Function FilaVacia(ws As Worksheet, r As Long) As Boolean
    FilaVacia = (Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 1), ws.Cells(r, NC_CTRL))) = 0)
End Function

' el valor tal como está en ASIGNACION DIARIA: el texto se queda como texto
Private Function v(x As Variant) As Variant
    If IsError(x) Or IsEmpty(x) Then
        v = x
    ElseIf VarType(x) = vbString Then
        If x = "" Then v = Empty Else v = "'" & x
    Else
        v = x
    End If
End Function

' "$132,612.16" -> 132612.16 (como lo captura ella); si no es monto, se deja igual
Private Function Monto(x As Variant) As Variant
    Dim s As String
    If IsError(x) Or IsEmpty(x) Then Monto = Empty: Exit Function
    If IsNumeric(x) And VarType(x) <> vbString Then Monto = x: Exit Function
    s = Replace(Replace(Replace(Trim(CStr(x)), "$", ""), ",", ""), " ", "")
    If s <> "" And IsNumeric(s) Then Monto = Val(s) Else Monto = v(x)
End Function

Private Function t(x As Variant) As String
    If IsError(x) Or IsEmpty(x) Or IsNull(x) Then Exit Function
    t = Trim(CStr(x))
End Function

Private Function Clave(x As Variant) As String
    Clave = t(x)
    If Clave Like "*.0" Then Clave = Left(Clave, Len(Clave) - 2)
End Function

Private Function SoloLetras(s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch Like "[A-Za-z0-9]" Then SoloLetras = SoloLetras & ch
    Next i
End Function

Private Function RutaGuardada(nombre As String) As String
    Dim t As String
    On Error Resume Next
    t = ThisWorkbook.Names(nombre).RefersTo
    On Error GoTo 0
    If Len(t) > 3 Then RutaGuardada = Replace(Mid(t, 3, Len(t) - 3), """""", """")
End Function

Private Sub GuardarRuta(nombre As String, ruta As String)
    On Error Resume Next
    ThisWorkbook.Names(nombre).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nombre, RefersTo:="=""" & Replace(ruta, """", """""") & """", Visible:=False
End Sub

Private Sub Aviso(texto As String)
    Asignacion.UltimoAviso = texto
    If Asignacion.SinMensajes Then Debug.Print texto Else MsgBox texto, vbInformation, "Pasar a mi control"
End Sub


