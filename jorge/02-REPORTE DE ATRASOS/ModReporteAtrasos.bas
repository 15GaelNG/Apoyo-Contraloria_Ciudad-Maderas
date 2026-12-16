Attribute VB_Name = "ModReporteAtrasos"
Option Explicit

' Genera el reporte de atrasos del proceso de contratacion.
' Reglas editables en las hojas PLAZOS y EXCLUSIONES.

Private Const F_PROY As Long = 0
Private Const F_COND As Long = 1
Private Const F_LOTE As Long = 2
Private Const F_SEDE As Long = 3
Private Const F_TIPO As Long = 4
Private Const F_GER As Long = 5
Private Const F_ETAPA As Long = 6
Private Const F_FECHA As Long = 7
Private Const F_DIAS As Long = 8
Private Const F_PROC_N As Long = 9
Private Const F_EST_N As Long = 10
Private Const F_TIPO_N As Long = 11
Private Const F_RAW As Long = 12
Private Const F_PROC_TXT As Long = 13
Private Const F_COMENT As Long = 14

Private Const COLOR_ENCABEZADO As Long = 6299648 ' azul marino

Private Type Regla
    Pestana As String
    Tipo As String
    Columna As String
    Valor As String
    Modo As String
    Plazo As Long
    SoloFisicos As Boolean
End Type

Public Sub GenerarReporte()
    Dim r As String, rutasT As String, rutasC As String
    rutasT = ElegirArchivos("Paso 1 de 2: selecciona los archivos de TERRENOS (Ctrl+E para todos)")
    If Len(rutasT) = 0 Then Exit Sub
    rutasC = ElegirArchivos("Paso 2 de 2: selecciona el archivo de CASAS")
    If Len(rutasC) = 0 Then
        If MsgBox("No seleccionaste archivo de casas." & vbCrLf & "¿Generar el reporte solo con terrenos?", vbYesNo + vbQuestion, "Reporte de atrasos") <> vbYes Then Exit Sub
    End If
    r = EjecutarReporte(rutasT, rutasC, Empty, "", True)
    If Len(r) > 0 Then
        If MsgBox("Reporte generado:" & vbCrLf & r & vbCrLf & vbCrLf & "¿Abrirlo ahora?", vbYesNo + vbInformation, "Reporte de atrasos") = vbYes Then
            Workbooks.Open r
        End If
    End If
End Sub

Private Function ElegirArchivos(ByVal titulo As String) As String
    Dim i As Long, s As String
    With Application.FileDialog(3)
        .Title = titulo
        .AllowMultiSelect = True
        .ButtonName = "Seleccionar"
        .Filters.Clear
        .Filters.Add "Archivos de Excel", "*.xlsx;*.xls"
        If Len(ThisWorkbook.Path) > 0 And LCase$(Left$(ThisWorkbook.Path, 4)) <> "http" Then .InitialFileName = ThisWorkbook.Path & "\"
        If .Show = -1 Then
            For i = 1 To .SelectedItems.Count
                If i > 1 Then s = s & "|"
                s = s & .SelectedItems(i)
            Next i
        End If
    End With
    ElegirArchivos = s
End Function

Private Function ListaRutas(ByVal rutas As String) As Collection
    Dim x As Variant
    Set ListaRutas = New Collection
    If Len(rutas) = 0 Then Exit Function
    For Each x In Split(rutas, "|")
        If Len(x) > 0 Then ListaRutas.Add CStr(x)
    Next x
End Function

Private Function NombreArchivo(ByVal ruta As String) As String
    NombreArchivo = Mid$(ruta, InStrRev(ruta, "\") + 1)
End Function

Public Function EjecutarReporte(ByVal rutasT As String, ByVal rutasC As String, ByVal corteParam As Variant, ByVal salidaParam As String, ByVal interactivo As Boolean) As String
    Dim calcPrev As Long, wbOut As Workbook
    calcPrev = Application.Calculation
    On Error GoTo Fallo
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim archivosT As Collection, archivosC As Collection, rutaX As Variant, fTxt As String
    Set archivosT = ListaRutas(rutasT)
    Set archivosC = ListaRutas(rutasC)
    If archivosT.Count = 0 Then Err.Raise vbObjectError + 3, , "No se seleccionaron archivos de terrenos."

    Dim fechas As Object: Set fechas = CreateObject("Scripting.Dictionary")
    For Each rutaX In archivosT
        fTxt = FechaDeNombre(NombreArchivo(CStr(rutaX)))
        If Len(fTxt) > 0 Then fechas(fTxt) = True
    Next rutaX
    If fechas.Count > 1 Then Err.Raise vbObjectError + 4, , "Seleccionaste descargas de distintas fechas (" & Join(fechas.Keys, ", ") & "). Elige solo las del día a reportar."

    Dim carpeta As String
    carpeta = Left$(archivosT(1), InStrRev(archivosT(1), "\") - 1)
    If LCase$(Left$(carpeta, 4)) = "http" Then Err.Raise vbObjectError + 1, , "Los archivos están en una ubicación de la nube. Cópialos a una carpeta local."

    Dim corte As Date
    If IsDate(corteParam) Then
        corte = CDate(corteParam)
    ElseIf IsDate(ThisWorkbook.Worksheets("INICIO").Range("B5").Value) And Not IsEmpty(ThisWorkbook.Worksheets("INICIO").Range("B5").Value) Then
        corte = CDate(ThisWorkbook.Worksheets("INICIO").Range("B5").Value)
    ElseIf fechas.Count = 1 Then
        Dim k As Variant: k = fechas.Keys()(0)
        corte = DateSerial(CInt(Left$(k, 4)), CInt(Mid$(k, 6, 2)), CInt(Right$(k, 2)))
    Else
        corte = Date
    End If

    Dim reglas() As Regla, nReglas As Long
    CargarReglas reglas, nReglas
    Dim excl As Collection: Set excl = CargarExclusiones()

    Dim avisos As New Collection
    Dim baseT As New Collection, baseC As New Collection, excluidos As New Collection
    Dim hdrT As Variant, hdrC As Variant
    Dim totalT As Long, noNormal As Long, vacios As Long, duplicados As Long
    Dim vistos As Object: Set vistos = CreateObject("Scripting.Dictionary")
    Dim i As Long

    For i = 1 To archivosT.Count
        If i Mod 3 = 0 Then Application.StatusBar = "Leyendo terrenos " & i & " de " & archivosT.Count
        LeerTerrenos archivosT(i), corte, excl, baseT, excluidos, hdrT, totalT, noNormal, vacios, duplicados, vistos
    Next i

    Dim casasValidas As Long
    For i = 1 To archivosC.Count
        casasValidas = casasValidas + LeerCasas(archivosC(i), NombreArchivo(archivosC(i)), corte, baseC, excluidos, hdrC, avisos)
    Next i
    If casasValidas = 0 Then avisos.Add "FALTA CASAS: no hay un 'Reporte de clientes en proceso' con registros activos. Este reporte NO incluye atrasos de casas."
    If vacios > 0 Then avisos.Add vacios & " archivo(s) de terrenos sin registros. Confirma que esas sedes realmente no tienen lotes."
    If duplicados > 0 Then avisos.Add duplicados & " lote(s) repetidos entre archivos; se contaron una sola vez."
    If fechas.Count = 1 Then
        If Format$(corte, "yyyy-mm-dd") <> fechas.Keys()(0) Then avisos.Add "La fecha de corte (" & Format$(corte, "dd/mm/yyyy") & ") es distinta a la de las descargas (" & fechas.Keys()(0) & ")."
    End If

    Application.StatusBar = "Calculando atrasos..."
    Dim tabs As Object: Set tabs = CreateObject("Scripting.Dictionary")
    Dim marcasT As Object: Set marcasT = CreateObject("Scripting.Dictionary")
    Dim marcasC As Object: Set marcasC = CreateObject("Scripting.Dictionary")
    For i = 0 To nReglas - 1
        If Not tabs.Exists(reglas(i).Pestana) Then tabs.Add reglas(i).Pestana, Array(New Collection, New Collection)
    Next i
    AplicarReglas baseT, "TERRENOS", reglas, nReglas, tabs, 0, marcasT
    AplicarReglas baseC, "CASAS", reglas, nReglas, tabs, 1, marcasC

    Application.StatusBar = "Escribiendo reporte..."
    Set wbOut = Workbooks.Add(xlWBATWorksheet)
    Dim wsR As Worksheet: Set wsR = wbOut.Worksheets(1)
    wsR.Name = "RESUMEN"
    EscribirBase wbOut, "TERRENOS", hdrT, baseT, marcasT
    EscribirBase wbOut, "CASAS", hdrC, baseC, marcasC

    Dim t As Variant, ws As Worksheet, fila As Long
    For Each t In tabs.Keys
        Set ws = wbOut.Worksheets.Add(After:=wbOut.Worksheets(wbOut.Worksheets.Count))
        ws.Name = CStr(t)
        EscribirTabla ws, Array("TERRENO / CASA", "PROYECTO", "CONDOMINIO", "LOTE", "SEDE", "TIPO CONTRATO", "GERENTE", "PROCESO DE CONTRATACIÓN", "ESTATUS", "COMENTARIO", "ULTIMO MOVIMIENTO", "DIAS TRANSCURRIDOS", "ESTATUS", "COMENTARIOS"), tabs(t)(0), tabs(t)(1)
        AjustarHoja ws
    Next t
    EscribirExcluidos wbOut, excluidos
    EscribirResumen wsR, corte, carpeta, archivosT.Count, totalT, noNormal, baseT.Count, baseC.Count, excluidos.Count, tabs, avisos
    wsR.Activate

    Dim destino As String
    destino = salidaParam
    If Len(destino) = 0 Then destino = carpeta & "\Salida"
    If Len(Dir(destino, vbDirectory)) = 0 Then MkDir destino
    Dim ruta As String, v As Long
    ruta = destino & "\Reporte de atrasos " & Format$(corte, "yyyy-mm-dd") & ".xlsx"
    v = 1
    Do While Len(Dir(ruta)) > 0
        v = v + 1
        ruta = destino & "\Reporte de atrasos " & Format$(corte, "yyyy-mm-dd") & " v" & v & ".xlsx"
    Loop
    wbOut.SaveAs Filename:=ruta, FileFormat:=xlOpenXMLWorkbook
    wbOut.Close SaveChanges:=False
    Set wbOut = Nothing
    EjecutarReporte = ruta

Salir:
    Application.StatusBar = False
    Application.Calculation = calcPrev
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Function

Fallo:
    Dim msg As String: msg = Err.Description
    On Error Resume Next
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    On Error GoTo 0
    If interactivo Then
        Application.ScreenUpdating = True
        MsgBox msg, vbCritical, "Reporte de atrasos"
        EjecutarReporte = ""
        Resume Salir
    Else
        EjecutarReporte = "ERROR: " & msg
        Resume Salir
    End If
End Function

Private Sub CargarReglas(ByRef reglas() As Regla, ByRef n As Long)
    Dim ws As Worksheet, f As Long, u As Long
    Set ws = ThisWorkbook.Worksheets("PLAZOS")
    u = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If u < 5 Then Err.Raise vbObjectError + 10, , "La hoja PLAZOS no tiene reglas."
    ReDim reglas(0 To u - 5)
    n = 0
    For f = 5 To u
        If Len(Trim$(CStr(ws.Cells(f, 1).Value))) > 0 Then
            If Not IsNumeric(ws.Cells(f, 6).Value) Or IsEmpty(ws.Cells(f, 6).Value) Then Err.Raise vbObjectError + 11, , "PLAZOS fila " & f & ": el plazo debe ser un número."
            With reglas(n)
                .Pestana = Trim$(CStr(ws.Cells(f, 1).Value))
                .Tipo = Norm(ws.Cells(f, 2).Value)
                .Columna = Norm(ws.Cells(f, 3).Value)
                .Valor = Norm(ws.Cells(f, 4).Value)
                .Modo = Norm(ws.Cells(f, 5).Value)
                .Plazo = CLng(ws.Cells(f, 6).Value)
                .SoloFisicos = (Norm(ws.Cells(f, 7).Value) = "SI")
                If .Tipo <> "TERRENOS" And .Tipo <> "CASAS" Then Err.Raise vbObjectError + 12, , "PLAZOS fila " & f & ": el tipo debe ser TERRENOS o CASAS."
                If .Columna <> "PROCESO" And .Columna <> "ESTATUS" Then Err.Raise vbObjectError + 13, , "PLAZOS fila " & f & ": la columna debe ser PROCESO o ESTATUS."
                If .Modo <> "IGUAL" And .Modo <> "CONTIENE" Then Err.Raise vbObjectError + 14, , "PLAZOS fila " & f & ": la coincidencia debe ser IGUAL o CONTIENE."
            End With
            n = n + 1
        End If
    Next f
    If n = 0 Then Err.Raise vbObjectError + 10, , "La hoja PLAZOS no tiene reglas."
End Sub

Private Function CargarExclusiones() As Collection
    Dim ws As Worksheet, f As Long, u As Long, s As String
    Set CargarExclusiones = New Collection
    Set ws = ThisWorkbook.Worksheets("EXCLUSIONES")
    u = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For f = 5 To u
        s = NormPalabras(ws.Cells(f, 1).Value)
        If Len(s) > 0 Then CargarExclusiones.Add s
    Next f
End Function

Private Sub LeerTerrenos(ByVal ruta As String, ByVal corte As Date, excl As Collection, baseT As Collection, excluidos As Collection, ByRef hdr As Variant, ByRef total As Long, ByRef noNormal As Long, ByRef vacios As Long, ByRef duplicados As Long, vistos As Object)
    Dim v As Variant, h As Long, m As Object, nC As Long, f As Long, c As Long
    v = LeerDatos(ruta)
    h = FilaEncabezado(v)
    If h = 0 Then Err.Raise vbObjectError + 20, , "Sin encabezados reconocibles: " & ruta
    Set m = MapaColumnas(v, h, nC)
    Dim req As Variant, x As Variant, hh() As Variant
    req = Array("PROYECTO", "CONDOMINIO", "LOTE", "SEDE", "TIPO CONTRATO", "ASESOR(ES)", "GERENTE", "PROCESO DE CONTRATACION", "ESTATUS", "ULTIMO MOVIMIENTO", "ESTATUS DEL LOTE")
    For Each x In req
        If Not m.Exists(x) Then Err.Raise vbObjectError + 21, , "Falta la columna '" & x & "' en: " & ruta
    Next x
    If IsEmpty(hdr) Then
        ReDim hh(1 To nC)
        For c = 1 To nC: hh(c) = Trim$(Txt(v(h, c))): Next c
        hdr = hh
    ElseIf UBound(hdr) <> nC Then
        Err.Raise vbObjectError + 22, , "El archivo tiene columnas distintas a los demás: " & ruta
    Else
        For c = 1 To nC
            If Norm(hdr(c)) <> Norm(v(h, c)) Then Err.Raise vbObjectError + 22, , "El archivo tiene columnas distintas a los demás: " & ruta
        Next c
    End If
    If UBound(v, 1) <= h Then vacios = vacios + 1: Exit Sub

    Dim n0 As Long: n0 = total
    Dim lote As String, motivo As String, d As Date, raw() As Variant
    For f = h + 1 To UBound(v, 1)
        lote = Trim$(Txt(v(f, m("LOTE"))))
        If Len(lote) > 0 Then
            total = total + 1
            If vistos.Exists(lote) Then
                duplicados = duplicados + 1
            Else
                vistos(lote) = True
                If Norm(v(f, m("ESTATUS DEL LOTE"))) <> "APARTADOVENTA NORMAL" Then
                    noNormal = noNormal + 1
                Else
                    motivo = MotivoExclusion(v(f, m("ASESOR(ES)")), v(f, m("GERENTE")), excl)
                    If Len(motivo) > 0 Then
                        excluidos.Add Array("TERRENOS", Txt(v(f, m("PROYECTO"))), lote, Txt(v(f, m("ASESOR(ES)"))), Txt(v(f, m("GERENTE"))), "Expediente especial: " & motivo)
                    ElseIf Not ParseFecha(v(f, m("ULTIMO MOVIMIENTO")), d) Then
                        excluidos.Add Array("TERRENOS", Txt(v(f, m("PROYECTO"))), lote, Txt(v(f, m("ASESOR(ES)"))), Txt(v(f, m("GERENTE"))), "Fecha de último movimiento inválida: " & Txt(v(f, m("ULTIMO MOVIMIENTO"))))
                    Else
                        ReDim raw(1 To nC)
                        For c = 1 To nC: raw(c) = Txt(v(f, c)): Next c
                        baseT.Add Array(Txt(v(f, m("PROYECTO"))), Txt(v(f, m("CONDOMINIO"))), lote, Txt(v(f, m("SEDE"))), Txt(v(f, m("TIPO CONTRATO"))), Txt(v(f, m("GERENTE"))), Txt(v(f, m("ESTATUS"))), d, CLng(corte - d), Norm(v(f, m("PROCESO DE CONTRATACION"))), Norm(v(f, m("ESTATUS"))), Norm(v(f, m("TIPO CONTRATO"))), raw, Txt(v(f, m("PROCESO DE CONTRATACION"))), Opc(v, f, m, "COMENTARIO"))
                    End If
                End If
            End If
        End If
    Next f
    If total = n0 Then vacios = vacios + 1
End Sub

Private Function LeerCasas(ByVal ruta As String, ByVal nombre As String, ByVal corte As Date, baseC As Collection, excluidos As Collection, ByRef hdr As Variant, avisos As Collection) As Long
    Dim v As Variant, h As Long, m As Object, nC As Long, f As Long, c As Long, x As Variant
    v = LeerDatos(ruta)
    h = FilaEncabezado(v)
    If h = 0 Then avisos.Add "Se ignoró '" & nombre & "': sin encabezados reconocibles.": Exit Function
    Set m = MapaColumnas(v, h, nC)
    For Each x In Array("PROYECTO", "CONDOMINIO", "LOTE", "ESTADO", "TIPO DE CONTRATO", "GERENTE", "PROCESO ACTUAL", "FECHA DE AVANCE")
        If Not m.Exists(x) Then avisos.Add "Se ignoró '" & nombre & "': falta la columna " & x & ".": Exit Function
    Next x
    Dim activos As Long, finalizados As Long, d As Date, raw() As Variant, lote As String, hh() As Variant
    For f = h + 1 To UBound(v, 1)
        lote = Trim$(Txt(v(f, m("LOTE"))))
        If Len(lote) > 0 Then
            If Norm(v(f, m("PROCESO ACTUAL"))) = "FINALIZADO" Then
                finalizados = finalizados + 1
            ElseIf Not ParseFecha(v(f, m("FECHA DE AVANCE")), d) Then
                excluidos.Add Array("CASAS", Txt(v(f, m("PROYECTO"))), lote, "", Txt(v(f, m("GERENTE"))), "Fecha de avance inválida: " & Txt(v(f, m("FECHA DE AVANCE"))))
                activos = activos + 1
            Else
                If IsEmpty(hdr) Then
                    ReDim hh(1 To nC)
                    For c = 1 To nC: hh(c) = Trim$(Txt(v(h, c))): Next c
                    hdr = hh
                End If
                ReDim raw(1 To nC)
                For c = 1 To nC: raw(c) = Txt(v(f, c)): Next c
                baseC.Add Array(Txt(v(f, m("PROYECTO"))), Txt(v(f, m("CONDOMINIO"))), lote, Txt(v(f, m("ESTADO"))), Txt(v(f, m("TIPO DE CONTRATO"))), Txt(v(f, m("GERENTE"))), "", d, CLng(corte - d), Norm(v(f, m("PROCESO ACTUAL"))), Norm(v(f, m("PROCESO ACTUAL"))), Norm(v(f, m("TIPO DE CONTRATO"))), raw, Txt(v(f, m("PROCESO ACTUAL"))), "")
                activos = activos + 1
            End If
        End If
    Next f
    If activos = 0 And finalizados > 0 Then avisos.Add "Se ignoró '" & nombre & "': sus " & finalizados & " registros están FINALIZADOS. Se necesita el reporte de clientes EN PROCESO."
    LeerCasas = activos
End Function

Private Sub AplicarReglas(base As Collection, ByVal tipo As String, reglas() As Regla, ByVal n As Long, tabs As Object, ByVal idx As Long, marcas As Object)
    Dim fila As Variant, i As Long, valor As String, ok As Boolean
    For Each fila In base
        For i = 0 To n - 1
            If reglas(i).Tipo = tipo Then
                If reglas(i).Columna = "PROCESO" Then valor = fila(F_PROC_N) Else valor = fila(F_EST_N)
                If reglas(i).Modo = "IGUAL" Then ok = (valor = reglas(i).Valor) Else ok = (InStr(valor, reglas(i).Valor) > 0)
                If ok And reglas(i).SoloFisicos Then ok = (fila(F_TIPO_N) = "FISICO")
                If ok And fila(F_DIAS) > reglas(i).Plazo Then
                    tabs(reglas(i).Pestana)(idx).Add fila
                    marcas(fila(F_LOTE)) = "ATRASO"
                End If
            End If
        Next i
    Next fila
End Sub

Private Sub EscribirBase(wb As Workbook, ByVal nombre As String, hdr As Variant, base As Collection, marcas As Object)
    Dim ws As Worksheet, nC As Long, n As Long, f As Long, c As Long, fila As Variant
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nombre
    If IsEmpty(hdr) Or base.Count = 0 Then
        ws.Range("A1").Value = "Sin registros para esta base."
        Exit Sub
    End If
    nC = UBound(hdr)
    n = base.Count
    Dim enc() As Variant, datos() As Variant, calc() As Variant
    ReDim enc(1 To 1, 1 To nC + 4)
    For c = 1 To nC: enc(1, c) = hdr(c): Next c
    enc(1, nC + 1) = "ULTIMO MOVIMIENTO": enc(1, nC + 2) = "DIAS TRANSCURRIDOS": enc(1, nC + 3) = "ESTATUS": enc(1, nC + 4) = "COMENTARIOS"
    ReDim datos(1 To n, 1 To nC)
    ReDim calc(1 To n, 1 To 3)
    f = 0
    For Each fila In base
        f = f + 1
        For c = 1 To nC: datos(f, c) = fila(F_RAW)(c): Next c
        calc(f, 1) = CDbl(fila(F_FECHA))
        calc(f, 2) = fila(F_DIAS)
        If marcas.Exists(fila(F_LOTE)) Then calc(f, 3) = "ATRASO" Else calc(f, 3) = "EN TIEMPO"
    Next fila
    ws.Range("A1").Resize(1, nC + 4).Value = enc
    ws.Range("A2").Resize(n, nC).NumberFormat = "@"
    ws.Range("A2").Resize(n, nC).Value = datos
    ws.Cells(2, nC + 1).Resize(n, 3).Value = calc
    ws.Cells(2, nC + 1).Resize(n, 1).NumberFormat = "dd/mm/yyyy"
    ws.Cells(2, nC + 2).Resize(n, 1).FormulaR1C1 = "=TODAY()-RC[-1]"
    ws.Cells(2, nC + 2).Resize(n, 1).NumberFormat = "0"
    FormatoEncabezado ws.Range("A1").Resize(1, nC + 4)
    ws.Range("A1").Resize(n + 1, nC + 4).AutoFilter
    ws.Range("A:" & ColLetra(nC + 4)).ColumnWidth = 16
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Sub EscribirTabla(ByVal ws As Worksheet, ByVal enc As Variant, ByVal filasT As Collection, ByVal filasC As Collection)
    ws.Cells(1, 1).Resize(1, 14).Value = enc
    FormatoEncabezado ws.Cells(1, 1).Resize(1, 14)
    Dim n As Long, f As Long, a() As Variant, b() As Variant
    n = filasT.Count + filasC.Count
    If n = 0 Then
        ws.Cells(2, 1).Value = "Sin atrasos"
        ws.Cells(2, 1).Font.Italic = True
        Exit Sub
    End If
    ReDim a(1 To n, 1 To 10)
    ReDim b(1 To n, 1 To 3)
    AgregarFilas filasT, "Terreno", a, b, f
    AgregarFilas filasC, "Casa", a, b, f
    ws.Cells(2, 1).Resize(n, 10).NumberFormat = "@"
    ws.Cells(2, 1).Resize(n, 10).Value = a
    ws.Cells(2, 11).Resize(n, 3).Value = b
    ws.Cells(2, 11).Resize(n, 1).NumberFormat = "dd/mm/yyyy"
    ws.Cells(2, 12).Resize(n, 1).FormulaR1C1 = "=TODAY()-RC[-1]"
    ws.Cells(2, 12).Resize(n, 1).NumberFormat = "0"
    With ws.Cells(1, 1).Resize(n + 1, 14).Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With
    ws.Cells(2, 11).Resize(n, 3).HorizontalAlignment = xlCenter
End Sub

Private Sub AgregarFilas(ByVal filas As Collection, ByVal etiqueta As String, ByRef a() As Variant, ByRef b() As Variant, ByRef f As Long)
    Dim r As Variant, c As Long
    For Each r In filas
        f = f + 1
        a(f, 1) = etiqueta
        For c = 0 To 5: a(f, c + 2) = r(c): Next c
        a(f, 8) = r(F_PROC_TXT)
        a(f, 9) = r(F_ETAPA)
        a(f, 10) = r(F_COMENT)
        b(f, 1) = CDbl(r(F_FECHA))
        b(f, 2) = r(F_DIAS)
        b(f, 3) = "ATRASO"
    Next r
End Sub

Private Sub EscribirExcluidos(wb As Workbook, excluidos As Collection)
    Dim ws As Worksheet, f As Long, c As Long, r As Variant, a() As Variant
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = "EXCLUIDOS"
    ws.Range("A1:F1").Value = Array("BASE", "PROYECTO", "LOTE", "ASESOR", "GERENTE", "MOTIVO")
    FormatoEncabezado ws.Range("A1:F1")
    If excluidos.Count > 0 Then
        ReDim a(1 To excluidos.Count, 1 To 6)
        For Each r In excluidos
            f = f + 1
            For c = 0 To 5: a(f, c + 1) = r(c): Next c
        Next r
        ws.Range("A2").Resize(excluidos.Count, 6).NumberFormat = "@"
        ws.Range("A2").Resize(excluidos.Count, 6).Value = a
    End If
    ws.Columns("A:C").ColumnWidth = 18
    ws.Columns("D:E").ColumnWidth = 32
    ws.Columns("F").ColumnWidth = 48
End Sub

Private Sub EscribirResumen(ws As Worksheet, ByVal corte As Date, ByVal carpeta As String, ByVal nArch As Long, ByVal totalT As Long, ByVal noNormal As Long, ByVal nT As Long, ByVal nC As Long, ByVal nEx As Long, tabs As Object, avisos As Collection)
    Dim f As Long, t As Variant, sT As Long, sC As Long, a As Variant
    ws.Range("A1").Value = "Reporte de atrasos del proceso de contratación"
    ws.Range("A1").Font.Size = 14: ws.Range("A1").Font.Bold = True
    ws.Range("A3").Value = "Fecha de corte": ws.Range("B3").Value = CDbl(corte): ws.Range("B3").NumberFormat = "dd/mm/yyyy"
    ws.Range("A4").Value = "Archivos de terrenos leídos": ws.Range("B4").Value = nArch
    ws.Range("A5").Value = "Registros de terrenos": ws.Range("B5").Value = totalT
    ws.Range("A6").Value = "Fuera de venta normal": ws.Range("B6").Value = noNormal
    ws.Range("A7").Value = "Excluidos (ver hoja EXCLUIDOS)": ws.Range("B7").Value = nEx
    ws.Range("A8").Value = "Base depurada de terrenos": ws.Range("B8").Value = nT
    ws.Range("A9").Value = "Base de casas en proceso": ws.Range("B9").Value = nC
    ws.Range("B3:B9").HorizontalAlignment = xlRight
    ws.Range("A11:D11").Value = Array("Pestaña", "Terrenos", "Casas", "Total")
    FormatoEncabezado ws.Range("A11:D11")
    f = 11
    For Each t In tabs.Keys
        f = f + 1
        ws.Cells(f, 1).Value = CStr(t)
        ws.Cells(f, 2).Value = tabs(t)(0).Count
        ws.Cells(f, 3).Value = tabs(t)(1).Count
        ws.Cells(f, 4).Formula = "=B" & f & "+C" & f
        sT = sT + tabs(t)(0).Count: sC = sC + tabs(t)(1).Count
    Next t
    f = f + 1
    ws.Cells(f, 1).Value = "Total"
    ws.Cells(f, 2).Formula = "=SUM(B12:B" & f - 1 & ")"
    ws.Cells(f, 3).Formula = "=SUM(C12:C" & f - 1 & ")"
    ws.Cells(f, 4).Formula = "=SUM(D12:D" & f - 1 & ")"
    ws.Range(ws.Cells(f, 1), ws.Cells(f, 4)).Font.Bold = True
    ws.Calculate
    f = f + 2
    ws.Cells(f, 1).Value = "Avisos": ws.Cells(f, 1).Font.Bold = True
    If avisos.Count = 0 Then
        f = f + 1: ws.Cells(f, 1).Value = "Sin avisos."
    Else
        For Each a In avisos
            f = f + 1
            ws.Range(ws.Cells(f, 1), ws.Cells(f, 6)).Merge
            ws.Cells(f, 1).Value = a
            ws.Cells(f, 1).WrapText = True
            ws.Cells(f, 1).VerticalAlignment = xlTop
            ws.Rows(f).RowHeight = 32
            ws.Cells(f, 1).Font.Color = RGB(192, 0, 0)
        Next a
    End If
    ws.Columns("A").ColumnWidth = 34
    ws.Columns("B:D").ColumnWidth = 13
    ws.Columns("E:F").ColumnWidth = 18
End Sub

Private Sub AjustarHoja(ws As Worksheet)
    ws.Columns("A").ColumnWidth = 11
    ws.Columns("B").ColumnWidth = 11
    ws.Columns("C").ColumnWidth = 34
    ws.Columns("D").ColumnWidth = 19
    ws.Columns("E").ColumnWidth = 24
    ws.Columns("F").ColumnWidth = 11
    ws.Columns("G").ColumnWidth = 36
    ws.Columns("H").ColumnWidth = 44
    ws.Columns("I").ColumnWidth = 36
    ws.Columns("J").ColumnWidth = 30
    ws.Columns("K:M").ColumnWidth = 13
    ws.Columns("N").ColumnWidth = 30
End Sub

Private Function Opc(v As Variant, ByVal f As Long, m As Object, ByVal k As String) As String
    If m.Exists(k) Then Opc = Txt(v(f, m(k)))
End Function

Private Sub FormatoEncabezado(r As Range)
    With r
        .Interior.Color = COLOR_ENCABEZADO
        .Font.Color = vbWhite
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
End Sub

Private Function LeerDatos(ByVal ruta As String) As Variant
    Dim wb As Workbook, w As Workbook, ws As Worksheet, uF As Long, uC As Long, yaAbierto As Boolean
    For Each w In Application.Workbooks
        If StrComp(w.FullName, ruta, vbTextCompare) = 0 Then
            Set wb = w
            yaAbierto = True
            Exit For
        End If
    Next w
    If wb Is Nothing Then Set wb = Workbooks.Open(Filename:=ruta, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set ws = wb.Worksheets(1)
    uF = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    uC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If uF < 2 Then uF = 2
    If uC < 2 Then uC = 2
    LeerDatos = ws.Range(ws.Cells(1, 1), ws.Cells(uF, uC)).Value
    If Not yaAbierto Then wb.Close SaveChanges:=False
End Function

Private Function FilaEncabezado(v As Variant) As Long
    Dim f As Long, c As Long, tieneP As Boolean, tieneL As Boolean, s As String
    For f = 1 To Application.Min(10, UBound(v, 1))
        tieneP = False: tieneL = False
        For c = 1 To UBound(v, 2)
            s = Norm(v(f, c))
            If s = "PROYECTO" Then tieneP = True
            If s = "LOTE" Then tieneL = True
        Next c
        If tieneP And tieneL Then FilaEncabezado = f: Exit Function
    Next f
End Function

Private Function MapaColumnas(v As Variant, ByVal h As Long, ByRef nC As Long) As Object
    Dim m As Object, c As Long, s As String
    Set m = CreateObject("Scripting.Dictionary")
    For c = 1 To UBound(v, 2)
        s = Norm(v(h, c))
        If Len(s) > 0 Then
            If Not m.Exists(s) Then m.Add s, c
            nC = c
        End If
    Next c
    Set MapaColumnas = m
End Function

Private Function MotivoExclusion(asesor As Variant, gerente As Variant, excl As Collection) As String
    Dim a As String, g As String, e As Variant
    a = " " & NormPalabras(asesor) & " "
    g = " " & NormPalabras(gerente) & " "
    For Each e In excl
        If InStr(a, " " & e & " ") > 0 Or InStr(g, " " & e & " ") > 0 Then
            MotivoExclusion = CStr(e)
            Exit Function
        End If
    Next e
End Function

Private Function ParseFecha(v As Variant, ByRef d As Date) As Boolean
    On Error GoTo NoValida
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = DateSerial(Year(v), Month(v), Day(v)): ParseFecha = True: Exit Function
    End If
    If VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbCurrency Then
        If v > 20000 And v < 80000 Then d = CDate(Int(v)): ParseFecha = True
        Exit Function
    End If
    Dim s As String: s = Trim$(CStr(v))
    If s Like "####-##-##*" Then
        d = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
        ParseFecha = (Format$(d, "yyyy-mm-dd") = Left$(s, 10))
    ElseIf s Like "##/##/####*" Then
        d = DateSerial(CInt(Mid$(s, 7, 4)), CInt(Mid$(s, 4, 2)), CInt(Left$(s, 2)))
        ParseFecha = (Format$(d, "dd/mm/yyyy") = Left$(s, 10))
    End If
    Exit Function
NoValida:
    ParseFecha = False
End Function

Private Function FechaDeNombre(ByVal nombre As String) As String
    Dim p As Long, s As String
    p = InStr(1, nombre, " al ", vbTextCompare)
    If p > 0 Then
        s = Mid$(nombre, p + 4, 10)
        If s Like "####-##-##" Then FechaDeNombre = s
    End If
End Function

Private Function Txt(v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = CStr(v)
End Function

Private Function Norm(v As Variant) As String
    Dim s As String
    s = UCase$(Txt(v))
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, ChrW(193), "A")
    s = Replace(s, ChrW(201), "E")
    s = Replace(s, ChrW(205), "I")
    s = Replace(s, ChrW(211), "O")
    s = Replace(s, ChrW(218), "U")
    s = Replace(s, ChrW(220), "U")
    s = Replace(s, ChrW(209), "N")
    Norm = Application.WorksheetFunction.Trim(s)
End Function

Private Function NormPalabras(v As Variant) As String
    Dim s As String, x As Variant
    s = Norm(v)
    For Each x In Array(",", ";", "/", "-", "(", ")", ".", ":", "|")
        s = Replace(s, x, " ")
    Next x
    NormPalabras = Application.WorksheetFunction.Trim(s)
End Function

Private Function ColLetra(ByVal n As Long) As String
    ColLetra = Split(Cells(1, n).Address(True, False), "$")(0)
End Function
