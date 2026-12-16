Attribute VB_Name = "modSencillo"
Option Explicit
'==========================================================================
'  REPORTE DE CLIENTES CON MÁS DE 10 LOTES  (versión sencilla)
'
'  Hace lo mismo que el proceso manual, en un archivo nuevo:
'    1. Une los inventarios del CRM y quita los lotes repetidos (ID LOTE).
'    2. Limpia el nombre del cliente (acentos, puntos, espacios).
'    3. Separa a los copropietarios: cada uno queda en su propio renglón.
'    4. Tabla dinámica general y tabla dinámica sin estatus 15.
'    5. Hoja "Clientes +10" con GENERAL, EN PROCESO, NEODATA y ESTATUS.
'==========================================================================

Public gSilencioso As Boolean
Public gUltimoMensaje As String
Public gRutaPrueba As String          'solo para pruebas automáticas
Public gNeodataPrueba As String
Public gSalidaPrueba As String

Private Const LIMITE As Long = 10
Private dCache As Object

'--------------------------------------------------------------------------
Public Sub GenerarReporte()
    Dim archivos As Collection, rutaNeo As String, i As Long, t0 As Double
    Dim encab() As String, nEnc As Long, mapa As Object
    Dim datos() As Variant, n As Long, vistos As Object, info As String, repetidos As String
    Dim totLotes As Long, totRep As Long, f As String, carpeta As String

    On Error GoTo Fallo
    Set archivos = New Collection

    '--- 1. elegir inventarios
    If gSilencioso Then
        f = Dir(gRutaPrueba & "\Inventario de lotes*.xlsx")
        Do While Len(f) > 0
            archivos.Add gRutaPrueba & "\" & f
            f = Dir()
        Loop
        rutaNeo = gNeodataPrueba
    Else
        With Application.FileDialog(3)
            .Title = "Elige los inventarios del CRM (varios con Ctrl+clic, todos con Ctrl+E)"
            .ButtonName = "Cargar"
            .AllowMultiSelect = True
            .Filters.Clear
            .Filters.Add "Archivos de Excel", "*.xlsx;*.xlsm;*.xls;*.xlsb"
            If Len(ThisWorkbook.Path) > 0 Then .InitialFileName = ThisWorkbook.Path & "\"
            If .Show <> -1 Then Exit Sub
            For i = 1 To .SelectedItems.Count
                If LCase$(.SelectedItems(i)) <> LCase$(ThisWorkbook.FullName) Then archivos.Add .SelectedItems(i)
            Next
        End With
        If archivos.Count = 0 Then Exit Sub
        rutaNeo = RutaNeodataGuardada()
        If Len(rutaNeo) = 0 Then
            If MsgBox("¿Quieres cruzar también con el catálogo de clientes de Neodata?" & vbLf & vbLf & _
                      "Si dices que no, la columna NEODATA queda vacía. Puedes completarla después con el botón " & _
                      """Completar NEODATA en una revisión"".", vbYesNo + vbQuestion, "Neodata") = vbYes Then
                rutaNeo = PedirArchivoNeodata()
            End If
        End If
    End If
    carpeta = Left$(archivos(1), InStrRev(archivos(1), "\") - 1)
    If gSilencioso And Len(gSalidaPrueba) > 0 Then carpeta = gSalidaPrueba

    t0 = Timer
    Acelerar True
    Set dCache = CreateObject("Scripting.Dictionary")
    Set vistos = CreateObject("Scripting.Dictionary")

    '--- 2. leer y limpiar
    For i = 1 To archivos.Count
        Application.StatusBar = "Leyendo " & i & " de " & archivos.Count & ": " & NombreArchivo(archivos(i)) & "..."
        DoEvents
        LeerArchivo archivos(i), encab, nEnc, mapa, datos, n, vistos, info, repetidos, totLotes, totRep
    Next
    If n = 0 Then
        Acelerar False
        Aviso "No encontré lotes con cliente en los archivos elegidos.", vbExclamation
        Exit Sub
    End If

    '--- 3. armar el archivo de revisión
    Application.StatusBar = "Armando el archivo de revisión..."
    Dim wbN As Workbook, ruta As String
    Set wbN = ArmarLibro(encab, nEnc, datos, n, rutaNeo, info, repetidos, totLotes, totRep, archivos.Count)
    Erase datos

    ruta = carpeta & "\Revisión +10 lotes " & Format$(Now, "dd-mm-yyyy hhnn") & ".xlsx"
    Application.DisplayAlerts = False
    wbN.SaveAs Filename:=ruta, FileFormat:=51
    Application.DisplayAlerts = True
    Acelerar False

    Dim msg As String
    msg = "Listo en " & Format$(Timer - t0, "0") & " segundos." & vbLf & vbLf & _
          "Se guardó en:" & vbLf & ruta & vbLf & vbLf & info
    If Len(repetidos) > 0 Then msg = msg & vbLf & vbLf & "Estos archivos venían repetidos y no se contaron dos veces:" & repetidos
    If gSilencioso Then
        gUltimoMensaje = msg & vbLf & "RUTA=" & ruta
        wbN.Close SaveChanges:=False
    Else
        wbN.Activate
        wbN.Worksheets(1).Activate
        Aviso msg
    End If
    Exit Sub
Fallo:
    Acelerar False
    Application.DisplayAlerts = True
    Aviso "No se pudo generar el reporte." & vbLf & vbLf & "Detalle: " & Err.Description, vbCritical
End Sub

'--------------------------------------------------------------------------
'  Lee un inventario. Cada lote con cliente se agrega una vez por titular y
'  una vez por cada copropietario.
'--------------------------------------------------------------------------
Private Sub LeerArchivo(ByVal ruta As String, encab() As String, nEnc As Long, mapa As Object, _
                        datos() As Variant, n As Long, vistos As Object, info As String, repetidos As String, _
                        totLotes As Long, totRep As Long)
    Dim wb As Workbook, ws As Worksheet, v As Variant, fe As Long, r As Long, c As Long, ultCol As Long, ultFila As Long
    Dim colArch() As Long, h As String, k As Long, cID As Long, cCli As Long, cCop As Long, cLote As Long, cProy As Long
    Dim id As String, tit As String, cop As String, partes() As String, p As Long, nom As String, enLote As String
    Dim nuevos As Long, rep As Long, re As Object, nombre As String

    nombre = NombreArchivo(ruta)
    Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Set ws = wb.Worksheets(1)
    ultCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If ultCol > 150 Then ultCol = 150
    For r = 1 To 15
        For c = 1 To ultCol
            If LimpiarTexto(ws.Cells(r, c).Value) = "CLIENTE" Then fe = r: Exit For
        Next
        If fe > 0 Then Exit For
    Next
    If fe = 0 Then
        wb.Close SaveChanges:=False
        info = info & vbLf & "• " & nombre & ": no tiene columna CLIENTE, no se leyó"
        Exit Sub
    End If

    'el primer archivo define las columnas; los demás se acomodan por nombre de encabezado
    If nEnc = 0 Then
        Set mapa = CreateObject("Scripting.Dictionary")
        ReDim encab(1 To ultCol)
        For c = 1 To ultCol
            h = Trim$(CStr(ws.Cells(fe, c).Value))
            If Len(h) > 0 Then
                nEnc = nEnc + 1
                encab(nEnc) = h
                If Not mapa.Exists(LimpiarTexto(h)) Then mapa(LimpiarTexto(h)) = nEnc
            End If
        Next
        ReDim Preserve encab(1 To nEnc)
        ReDim datos(1 To nEnc + 3, 1 To 50000)
    End If
    ReDim colArch(1 To nEnc)
    For c = 1 To ultCol
        h = LimpiarTexto(ws.Cells(fe, c).Value)
        If mapa.Exists(h) Then If colArch(mapa(h)) = 0 Then colArch(mapa(h)) = c
    Next
    cID = ColDe(mapa, "ID LOTE"): cCli = ColDe(mapa, "CLIENTE"): cProy = ColDe(mapa, "PROYECTO"): cLote = ColDe(mapa, "LOTE")
    cCop = ColDe(mapa, "COPROPIETARIO S"): If cCop = 0 Then cCop = ColDe(mapa, "COPROPIETARIO")

    ultFila = ws.Cells(ws.Rows.Count, colArch(cCli)).End(xlUp).Row
    If cID > 0 Then
        If colArch(cID) > 0 Then
            If ws.Cells(ws.Rows.Count, colArch(cID)).End(xlUp).Row > ultFila Then ultFila = ws.Cells(ws.Rows.Count, colArch(cID)).End(xlUp).Row
        End If
    End If
    If ultFila <= fe Then
        wb.Close SaveChanges:=False
        Exit Sub
    End If
    v = ws.Range(ws.Cells(fe + 1, 1), ws.Cells(ultFila, ultCol)).Value
    wb.Close SaveChanges:=False

    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\s+-\s+"
    re.Global = True

    For r = 1 To UBound(v, 1)
        id = ""
        If cID > 0 Then If colArch(cID) > 0 Then id = Txt(v(r, colArch(cID)))
        If Len(id) = 0 Then
            If cProy > 0 And cLote > 0 Then id = Txt(v(r, colArch(cProy))) & "|" & Txt(v(r, colArch(cLote)))
        End If
        If Len(id) = 0 Or id = "|" Then GoTo Siguiente
        If vistos.Exists(id) Then rep = rep + 1: GoTo Siguiente
        vistos.Add id, True
        nuevos = nuevos + 1

        enLote = "|"
        tit = LimpiarTexto(v(r, colArch(cCli)))
        If NombreValido(tit) Then
            Agregar datos, n, nEnc, v, r, colArch, ClaveCliente(tit), "Titular", nombre
            enLote = enLote & ClaveCliente(tit) & "|"
        End If
        If cCop > 0 Then
            If colArch(cCop) > 0 Then
                cop = Txt(v(r, colArch(cCop)))
                If Len(cop) > 0 Then
                    partes = Split(re.Replace(" " & cop & " ", "|"), "|")
                    For p = 0 To UBound(partes)
                        nom = LimpiarTexto(partes(p))
                        If NombreValido(nom) Then
                            nom = ClaveCliente(nom)
                            If InStr(enLote, "|" & nom & "|") = 0 Then
                                Agregar datos, n, nEnc, v, r, colArch, nom, "Copropietario", nombre
                                enLote = enLote & nom & "|"
                            End If
                        End If
                    Next
                End If
            End If
        End If
Siguiente:
    Next
    totLotes = totLotes + nuevos
    totRep = totRep + rep
    If nuevos = 0 And rep > 0 Then repetidos = repetidos & vbLf & "   • " & nombre
End Sub

Private Sub Agregar(datos() As Variant, n As Long, ByVal nEnc As Long, v As Variant, ByVal r As Long, _
                    colArch() As Long, ByVal cliente As String, ByVal rol As String, ByVal archivo As String)
    Dim c As Long
    n = n + 1
    If n > UBound(datos, 2) Then ReDim Preserve datos(1 To nEnc + 3, 1 To UBound(datos, 2) * 2)
    datos(1, n) = cliente
    datos(2, n) = rol
    For c = 1 To nEnc
        If colArch(c) > 0 Then datos(c + 2, n) = v(r, colArch(c))
    Next
    datos(nEnc + 3, n) = archivo
End Sub

'--------------------------------------------------------------------------
'  Arma el libro de revisión
'--------------------------------------------------------------------------
Private Function ArmarLibro(encab() As String, ByVal nEnc As Long, datos() As Variant, ByVal n As Long, _
                            ByVal rutaNeo As String, ByVal info As String, ByVal repetidos As String, _
                            ByVal totLotes As Long, ByVal totRep As Long, ByVal nArch As Long) As Workbook
    Dim wbN As Workbook, wsC As Worksheet, wsG As Worksheet, wsP As Worksheet, wsI As Worksheet
    Dim m As Long, r As Long, c As Long, sal() As Variant, cEstC As Long, nomEstC As String
    Dim dGen As Object, dProc As Object, k As String, kk As Variant, est As String

    Set wbN = Workbooks.Add(xlWBATWorksheet)
    Set wsI = wbN.Worksheets(1): wsI.Name = "Inventario"
    Set wsP = wbN.Worksheets.Add(Before:=wsI): wsP.Name = "En proceso"
    Set wsG = wbN.Worksheets.Add(Before:=wsP): wsG.Name = "Tabla general"
    Set wsC = wbN.Worksheets.Add(Before:=wsG): wsC.Name = "Clientes +10"

    '--- Inventario limpio
    m = nEnc + 3
    ReDim sal(1 To n + 1, 1 To m)
    sal(1, 1) = "CLIENTE LIMPIO"
    sal(1, 2) = "TITULAR / COPROPIETARIO"
    For c = 1 To nEnc: sal(1, c + 2) = encab(c): Next
    sal(1, m) = "ARCHIVO"
    For r = 1 To n
        For c = 1 To m
            sal(r + 1, c) = datos(c, r)
        Next
    Next
    wsI.Range("A1").Resize(n + 1, m).Value = sal
    Erase sal
    With wsI.Range("A1").Resize(1, m)
        .Font.Bold = True
        .Interior.color = RGB(255, 242, 204)
    End With
    wsI.Range("A1:B1").Interior.color = RGB(198, 224, 180)
    wsI.Columns(1).ColumnWidth = 40
    wsI.Columns(2).ColumnWidth = 14
    wsI.Range("A1").Resize(n + 1, m).AutoFilter
    wsI.Activate
    ActiveWindow.FreezePanes = False
    wsI.Range("B2").Select
    ActiveWindow.FreezePanes = True

    '--- columna de estatus de contratación
    For c = 1 To nEnc
        If LimpiarTexto(encab(c)) = "ESTATUS CONTRATACION" Then cEstC = c + 2: nomEstC = encab(c)
    Next

    '--- conteos para la hoja Clientes +10
    Set dGen = CreateObject("Scripting.Dictionary")
    Set dProc = CreateObject("Scripting.Dictionary")
    For r = 1 To n
        k = datos(1, r)
        dGen(k) = dGen(k) + 1
        est = ""
        If cEstC > 0 Then est = Txt(datos(cEstC, r))
        If Left$(est, 3) <> "15." Then dProc(k) = dProc(k) + 1
    Next

    '--- tablas dinámicas (como las del proceso manual)
    Dim pc As PivotCache, pt As PivotTable, pi As PivotItem, fuente As String
    fuente = "'Inventario'!R1C1:R" & (n + 1) & "C" & m
    Set pc = wbN.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=fuente)

    Set pt = pc.CreatePivotTable(TableDestination:=wsG.Range("A3"), TableName:="TablaGeneral")
    With pt
        .PivotFields("CLIENTE LIMPIO").Orientation = xlRowField
        .AddDataField .PivotFields(encab(1)), "Lotes (todos los estatus)", xlCount
        .PivotFields("CLIENTE LIMPIO").AutoSort xlDescending, "Lotes (todos los estatus)"
        .RowAxisLayout xlTabularRow
    End With
    wsG.Range("A1").Value = "Lotes por cliente · todos los estatus (doble clic en un número para ver el detalle de esos lotes)"
    wsG.Range("A1").Font.Bold = True
    wsG.Columns(1).ColumnWidth = 48

    Set pt = pc.CreatePivotTable(TableDestination:=wsP.Range("A5"), TableName:="TablaEnProceso")
    With pt
        .PivotFields("CLIENTE LIMPIO").Orientation = xlRowField
        If Len(nomEstC) > 0 Then
            .PivotFields(nomEstC).Orientation = xlPageField
            .PivotFields(nomEstC).EnableMultiplePageItems = True
            For Each pi In .PivotFields(nomEstC).PivotItems
                If Left$(pi.Name, 3) = "15." Then pi.Visible = False
            Next
        End If
        .AddDataField .PivotFields(encab(1)), "Lotes en proceso (sin 15)", xlCount
        .PivotFields("CLIENTE LIMPIO").AutoSort xlDescending, "Lotes en proceso (sin 15)"
        .RowAxisLayout xlTabularRow
    End With
    wsP.Range("A1").Value = "Lotes por cliente · sin estatus 15 (Acuse entregado). El filtro de arriba se puede cambiar."
    wsP.Range("A1").Font.Bold = True
    wsP.Columns(1).ColumnWidth = 48

    '--- Neodata (opcional)
    Dim dNeo As Object, infoNeo As String
    If Len(rutaNeo) > 0 Then Set dNeo = LeerNeodata(rutaNeo, infoNeo)

    '--- nombres parecidos
    Dim dParecidos As Object
    Set dParecidos = NombresParecidos(dGen)

    '--- hoja Clientes +10
    Dim lista As Object, filas() As Variant, nf As Long
    Set lista = CreateObject("Scripting.Dictionary")
    For Each kk In dGen.Keys
        If dGen(kk) > LIMITE Or dParecidos.Exists(kk) Then lista(kk) = True
    Next
    nf = lista.Count
    ReDim filas(1 To Application.WorksheetFunction.Max(nf, 1), 1 To 6)
    r = 0
    For Each kk In lista.Keys
        r = r + 1
        filas(r, 1) = kk
        filas(r, 2) = ""        'EN PROCESO: BUSCARV a la tabla dinámica "En proceso"
        filas(r, 3) = ""        'GENERAL: BUSCARV a la tabla dinámica "Tabla general"
        If Not dNeo Is Nothing Then
            filas(r, 4) = ValorNeodata(CStr(kk), dNeo)
        End If
        filas(r, 5) = ""
        If dParecidos.Exists(kk) Then filas(r, 6) = dParecidos(kk)
    Next

    With wsC
        .Range("A1").Value = "Clientes con más de 10 lotes · revisión del " & Format$(Date, "dd/mm/yyyy")
        .Range("A1").Font.Size = 14
        .Range("A1").Font.Bold = True
        .Range("A2").Value = Format$(nArch, "0") & " inventarios · " & Format$(totLotes, "#,##0") & " lotes" & _
            IIf(totRep > 0, " · " & Format$(totRep, "#,##0") & " lotes repetidos no se contaron dos veces", "") & _
            IIf(Len(infoNeo) > 0, " · " & infoNeo, "")
        .Range("A2").Font.color = RGB(89, 89, 89)
        .Range("A3").Value = "EN PROCESO = tabla dinámica ""En proceso"" (filtro: sin 15. Acuse entregado)  ·  " & _
                             "GENERAL = tabla dinámica ""Tabla general"" (todos los estatus)  ·  las dos con BUSCARV, como en el proceso manual."
        .Range("A3").Font.color = RGB(89, 89, 89)
        .Range("A3").Font.Italic = True
        .Range("A4:F4").Value = Array("CLIENTE", "EN PROCESO (sin 15)", "GENERAL", "NEODATA", "ESTATUS", "OJO: NOMBRE PARECIDO (revisar si es el mismo cliente)")
        If nf > 0 Then .Range("A5").Resize(nf, 6).Value = filas
        Dim lo As ListObject
        Set lo = .ListObjects.Add(xlSrcRange, .Range("A4").Resize(Application.WorksheetFunction.Max(nf, 1) + 1, 6), , xlYes)
        lo.Name = "ClientesMas10"
        lo.TableStyle = "TableStyleMedium10"
        If nf > 0 Then
            'mismas fórmulas que usa ella (en Excel en español se ven como =SI.ERROR(BUSCARV(...)))
            lo.ListColumns(2).DataBodyRange.Formula = "=IFERROR(VLOOKUP(A5,'En proceso'!$A:$B,2,FALSE),0)"
            lo.ListColumns(3).DataBodyRange.Formula = "=IFERROR(VLOOKUP(A5,'Tabla general'!$A:$B,2,FALSE),0)"
            wbN.Application.Calculate
        End If
        If nf > 1 Then
            lo.Sort.SortFields.Clear
            lo.Sort.SortFields.Add Key:=lo.ListColumns(3).DataBodyRange, Order:=xlDescending
            lo.Sort.Header = xlYes
            lo.Sort.Apply
        End If
        If Not dNeo Is Nothing Then FormatoNeodata lo
        .Range("D5").Resize(Application.WorksheetFunction.Max(nf, 1), 1).WrapText = True
        .Columns("A").ColumnWidth = 52
        .Columns("B:D").ColumnWidth = 12
        .Columns("E").ColumnWidth = 48
        .Columns("F").ColumnWidth = 60
        .Range("B:D").HorizontalAlignment = xlCenter
        .Range("E5").Resize(Application.WorksheetFunction.Max(nf, 1), 1).Font.color = RGB(0, 128, 0)
        .Range("E5").Resize(Application.WorksheetFunction.Max(nf, 1), 1).Font.Bold = True
        .Range("F5").Resize(Application.WorksheetFunction.Max(nf, 1), 1).Font.color = RGB(192, 0, 0)
        .Range("A" & nf + 7).Value = "ESTATUS: cópialo del Drive ""Lotes +10"" (autorizado, intercambio, reestructura, pendiente autorización...)."
        .Range("A" & nf + 8).Value = "Para el correo: en la hoja ""Tabla general"" da doble clic en el número de lotes del cliente y copia la tabla que sale."
        .Range("A" & nf + 9).Value = "Clientes con 10 o menos lotes aparecen aquí solo si tienen un nombre parecido con el que juntos pasarían de 10."
        .Range("A" & nf + 7 & ":A" & nf + 9).Font.color = RGB(89, 89, 89)
        .Range("A" & nf + 7 & ":A" & nf + 9).Font.Italic = True
        .Activate
        ActiveWindow.FreezePanes = False
        .Range("A5").Select
        ActiveWindow.FreezePanes = True
        .Range("A1").Select
    End With
    Set ArmarLibro = wbN
End Function

'--------------------------------------------------------------------------
'  Nombres casi iguales (errores de dedo o palabras en otro orden) que
'  juntos pasan de 10 lotes.
'--------------------------------------------------------------------------
Private Function NombresParecidos(dGen As Object) As Object
    Dim d As Object, ks As Variant, nk As Long, i As Long, j As Long, cnt() As Long, cub As Object, col As Collection
    Dim jj As Variant, s As Double, minA As Long, need As Long, tk As Object, t As String, partes() As String, p As Long, q As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set NombresParecidos = d
    ks = dGen.Keys: nk = dGen.Count
    If nk = 0 Then Exit Function
    ReDim cnt(0 To nk - 1)
    Set cub = CreateObject("Scripting.Dictionary")
    Set tk = CreateObject("Scripting.Dictionary")
    For i = 0 To nk - 1
        cnt(i) = dGen(ks(i))
        If Not cub.Exists(Left$(ks(i), 2)) Then cub.Add Left$(ks(i), 2), New Collection
        cub(Left$(ks(i), 2)).Add i
        t = TokensOrdenados(CStr(ks(i)))
        If tk.Exists(t) Then tk(t) = tk(t) & "|" & i Else tk.Add t, CStr(i)
    Next
    'mismas palabras en otro orden
    For Each jj In tk.Keys
        If InStr(tk(jj), "|") > 0 Then
            partes = Split(tk(jj), "|")
            For p = 0 To UBound(partes) - 1
                For q = p + 1 To UBound(partes)
                    i = CLng(partes(p)): j = CLng(partes(q))
                    If cnt(i) + cnt(j) > LIMITE Then Anotar d, ks, cnt, i, j
                Next
            Next
        End If
    Next
    'casi iguales
    minA = Int(LIMITE / 2) + 1
    For i = 0 To nk - 1
        If cnt(i) >= minA Then
            need = LIMITE + 1 - cnt(i): If need < 1 Then need = 1
            Set col = cub(Left$(ks(i), 2))
            For Each jj In col
                j = jj
                If j <> i And cnt(j) >= need Then
                    If cnt(j) < minA Or cnt(i) > cnt(j) Or (cnt(i) = cnt(j) And ks(i) < ks(j)) Then
                        s = Similitud(CStr(ks(i)), CStr(ks(j)), 0.88)
                        If s >= 0.88 Then Anotar d, ks, cnt, i, j
                    End If
                End If
            Next
        End If
    Next
End Function

Private Sub Anotar(d As Object, ks As Variant, cnt() As Long, ByVal i As Long, ByVal j As Long)
    Dim a As String, b As String
    a = ks(i) & " (" & cnt(i) & ")"
    b = ks(j) & " (" & cnt(j) & ")"
    If InStr(d(ks(i)), b) = 0 Then d(ks(i)) = IIf(Len(d(ks(i))) > 0, d(ks(i)) & "; ", "") & b
    If InStr(d(ks(j)), a) = 0 Then d(ks(j)) = IIf(Len(d(ks(j))) > 0, d(ks(j)) & "; ", "") & a
End Sub

'--------------------------------------------------------------------------
'  NEODATA
'  Lee el catálogo de clientes descargado de Neodata y cuenta cuántos
'  registros (lotes) tiene cada cliente. Funciona con:
'    • el catálogo tal cual (un renglón por contrato, columna Cliente), o
'    • una tabla dinámica ya hecha (Cliente | Cuenta de ...).
'  Quita la empresa GPH (mantenimiento y tomas de agua) y los cancelados.
'  Si un renglón trae varios clientes separados por "/", cuenta a cada uno.
'--------------------------------------------------------------------------
Private Function LeerNeodata(ByVal ruta As String, ByRef info As String) As Object
    Dim d As Object, wb As Workbook, ws As Worksheet, wsSel As Worksheet, r As Long, c As Long, fe As Long
    Dim cC As Long, cE As Long, cS As Long, cN As Long, uc As Long, ult As Long, h As String, v As Variant
    Dim partes() As String, p As Long, nm As String, suma As Double, filas As Long, nGph As Long, nCanc As Long
    Dim intento As Long

    Set d = CreateObject("Scripting.Dictionary")
    Set LeerNeodata = d
    If dCache Is Nothing Then Set dCache = CreateObject("Scripting.Dictionary")
    Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)

    'buscar el encabezado del cliente (primero nombres claros, luego "NOMBRE")
    For intento = 1 To 2
        For Each ws In wb.Worksheets
            uc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
            If uc > 100 Then uc = 100
            For r = 1 To 30
                For c = 1 To uc
                    h = LimpiarTexto(ws.Cells(r, c).Value)
                    If intento = 1 Then
                        Select Case h
                            Case "CLIENTE", "NOMBRE CLIENTE", "NOMBRE DEL CLIENTE", "CLIENTES", "ETIQUETAS DE FILA"
                                fe = r: cC = c
                        End Select
                    ElseIf h = "NOMBRE" Then
                        fe = r: cC = c
                    End If
                    If fe > 0 Then Exit For
                Next
                If fe > 0 Then Exit For
            Next
            If fe > 0 Then Set wsSel = ws: Exit For
        Next
        If fe > 0 Then Exit For
    Next
    If fe = 0 Then
        info = "Neodata: no encontré una columna ""Cliente"" en " & NombreArchivo(ruta)
        wb.Close SaveChanges:=False
        Exit Function
    End If

    Set ws = wsSel
    uc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If uc > 100 Then uc = 100
    For c = 1 To uc
        h = LimpiarTexto(ws.Cells(fe, c).Value)
        If h = "EMPRESA" Then cE = c
        If h = "ESTATUS" Or h = "ESTATUS CONTRATO" Or h = "ESTADO" Then cS = c
    Next
    h = LimpiarTexto(ws.Cells(fe, cC + 1).Value)
    If Left$(h, 6) = "CUENTA" Or Left$(h, 5) = "TOTAL" Or Left$(h, 5) = "LOTES" Or Left$(h, 4) = "SUMA" Then cN = cC + 1

    ult = ws.Cells(ws.Rows.Count, cC).End(xlUp).Row
    If ult > fe Then v = ws.Range(ws.Cells(fe + 1, 1), ws.Cells(ult, uc)).Value
    wb.Close SaveChanges:=False
    If IsEmpty(v) Then
        info = "Neodata: el archivo no trae clientes"
        Exit Function
    End If

    For r = 1 To UBound(v, 1)
        If cE > 0 Then
            If LimpiarTexto(v(r, cE)) Like "GPH*" Then nGph = nGph + 1: GoTo Sig
        End If
        If cS > 0 Then
            If InStr(LimpiarTexto(v(r, cS)), "CANCEL") > 0 Then nCanc = nCanc + 1: GoTo Sig
        End If
        suma = 1
        If cN > 0 Then
            If IsNumeric(v(r, cN)) And Not IsEmpty(v(r, cN)) Then suma = CDbl(v(r, cN)) Else suma = 0
        End If
        If suma > 0 Then
            partes = Split(Txt(v(r, cC)), "/")
            For p = 0 To UBound(partes)
                nm = LimpiarTexto(partes(p))
                If NombreValido(nm) And nm <> "TOTAL GENERAL" Then
                    nm = ClaveCliente(nm)
                    d(nm) = d(nm) + suma
                End If
            Next
            filas = filas + 1
        End If
Sig:
    Next
    info = "Neodata: " & NombreArchivo(ruta) & " (" & Format$(filas, "#,##0") & " registros, " & _
           Format$(d.Count, "#,##0") & " clientes"
    If nGph > 0 Then info = info & "; sin " & Format$(nGph, "#,##0") & " de GPH"
    If nCanc > 0 Then info = info & "; sin " & Format$(nCanc, "#,##0") & " cancelados"
    info = info & ")"
End Function

'Número de lotes en Neodata, o "No aparece" con el nombre más parecido.
Private Function ValorNeodata(ByVal k As String, dNeo As Object) As Variant
    Dim kk As Variant, s As Double, mejor As Double, nom As String
    If dNeo.Exists(k) Then
        ValorNeodata = dNeo(k)
        Exit Function
    End If
    Dim tk() As String, tc() As String, nk As Long, nc As Long
    tk = Split(k, " "): nk = UBound(tk)
    For Each kk In dNeo.Keys
        If Left$(kk, 2) = Left$(k, 2) Then
            s = Similitud(k, CStr(kk), 0.85)
            'mismo primer nombre y mismos dos apellidos (p. ej. "BYRON R BIGGS BARAHONA")
            If s = 0 And nk >= 2 Then
                tc = Split(CStr(kk), " "): nc = UBound(tc)
                If nc >= 2 Then
                    If tc(0) = tk(0) And tc(nc) = tk(nk) And tc(nc - 1) = tk(nk - 1) Then s = 0.8
                End If
            End If
            If s > mejor Then mejor = s: nom = kk
        End If
    Next
    If mejor > 0 Then
        ValorNeodata = "No aparece. ¿Es " & nom & " (" & dNeo(nom) & ")?"
    Else
        ValorNeodata = "No aparece"
    End If
End Function

Private Function RutaNeodataGuardada() As String
    Dim r As String
    On Error Resume Next
    r = Trim$(CStr(ThisWorkbook.Names("neoRuta").RefersToRange.Value))
    On Error GoTo 0
    If Len(r) > 0 Then
        If Len(Dir(r)) > 0 Then RutaNeodataGuardada = r
    End If
End Function

Private Function PedirArchivoNeodata() As String
    Dim fn As Variant
    fn = Application.GetOpenFilename("Excel (*.xlsx;*.xlsm;*.xls;*.xlsb;*.csv),*.xlsx;*.xlsm;*.xls;*.xlsb;*.csv", , _
                                     "Elige el catálogo de clientes de Neodata")
    If VarType(fn) = vbString Then
        PedirArchivoNeodata = fn
        MostrarNeodata CStr(fn)
    End If
End Function

Private Sub MostrarNeodata(ByVal ruta As String)
    On Error Resume Next
    With ThisWorkbook.Names("neoRuta").RefersToRange
        .Value = ruta
        If Len(ruta) > 0 Then
            .Offset(1, 0).Value = "Archivo elegido el " & Format$(Now, "dd/mm/yyyy hh:nn") & ". Se usará en cada reporte hasta que lo cambies o lo quites."
        Else
            .Offset(1, 0).Value = "Sin archivo: la columna NEODATA queda vacía (o la macro te pregunta al generar)."
        End If
    End With
End Sub

'--- Botón: elegir el catálogo de Neodata
Public Sub ElegirNeodata()
    Dim r As String, info As String, d As Object
    r = PedirArchivoNeodata()
    If Len(r) = 0 Then Exit Sub
    Application.Cursor = xlWait
    Application.ScreenUpdating = False
    Set dCache = CreateObject("Scripting.Dictionary")
    Set d = LeerNeodata(r, info)
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    If d.Count = 0 Then
        Aviso "No pude leer clientes de ese archivo." & vbLf & vbLf & info & vbLf & vbLf & _
              "Debe tener una columna llamada Cliente (o Nombre del cliente).", vbExclamation
        MostrarNeodata ""
    Else
        Aviso "Listo, el catálogo de Neodata se leyó bien:" & vbLf & info & vbLf & vbLf & _
              "Se usará solo al presionar ""Generar reporte"". Si ya tienes una revisión hecha, usa ""Completar NEODATA en una revisión""."
    End If
End Sub

'--- Botón: quitar el catálogo de Neodata
Public Sub QuitarNeodata()
    MostrarNeodata ""
End Sub

'--- Botón: llenar la columna NEODATA de una revisión que ya existe
Public Sub CompletarNeodata()
    Dim wbR As Workbook, abierto As Boolean, fn As Variant, rutaNeo As String, info As String
    Dim dNeo As Object, lo As ListObject, r As Long, k As String, nOk As Long, nNo As Long, wb As Workbook

    On Error GoTo Fallo
    'la revisión: si hay una abierta, esa; si no, la pide
    For Each wb In Workbooks
        If Not wb Is ThisWorkbook Then
            If HojaExiste(wb, "Clientes +10") Then Set wbR = wb: abierto = True
        End If
    Next
    If wbR Is Nothing Then
        fn = Application.GetOpenFilename("Revisión (*.xlsx),*.xlsx", , "Elige la revisión de +10 lotes que quieres completar")
        If VarType(fn) <> vbString Then Exit Sub
        Set wbR = Workbooks.Open(fn)
        If Not HojaExiste(wbR, "Clientes +10") Then
            Aviso "Ese archivo no tiene la hoja ""Clientes +10"".", vbExclamation
            Exit Sub
        End If
    ElseIf Not gSilencioso Then
        If MsgBox("¿Completo la columna NEODATA de la revisión abierta?" & vbLf & vbLf & wbR.Name, vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    rutaNeo = RutaNeodataGuardada()
    If gSilencioso Then rutaNeo = gNeodataPrueba
    If Len(rutaNeo) = 0 Then rutaNeo = PedirArchivoNeodata()
    If Len(rutaNeo) = 0 Then Exit Sub

    Acelerar True
    Set dCache = CreateObject("Scripting.Dictionary")
    Set dNeo = LeerNeodata(rutaNeo, info)
    If dNeo.Count = 0 Then
        Acelerar False
        Aviso "No pude leer clientes del catálogo de Neodata." & vbLf & info, vbExclamation
        Exit Sub
    End If

    Set lo = wbR.Worksheets("Clientes +10").ListObjects(1)
    If Not lo.DataBodyRange Is Nothing Then
        For r = 1 To lo.ListRows.Count
            k = ClaveCliente(LimpiarTexto(lo.DataBodyRange.Cells(r, 1).Value))
            If Len(k) > 0 Then
                lo.DataBodyRange.Cells(r, 4).Value = ValorNeodata(k, dNeo)
                If IsNumeric(lo.DataBodyRange.Cells(r, 4).Value) Then nOk = nOk + 1 Else nNo = nNo + 1
            End If
        Next
        FormatoNeodata lo
    End If
    AgregarNotaNeodata wbR.Worksheets("Clientes +10"), info
    wbR.Save
    Acelerar False
    wbR.Activate
    Aviso "Columna NEODATA completada en " & wbR.Name & ":" & vbLf & _
          "   • " & nOk & " clientes encontrados" & vbLf & _
          "   • " & nNo & " no aparecen (revisa la sugerencia de nombre parecido)" & vbLf & vbLf & info
    Exit Sub
Fallo:
    Acelerar False
    Aviso "No se pudo completar Neodata: " & Err.Description, vbCritical
End Sub

Private Sub FormatoNeodata(lo As ListObject)
    Dim rg As Range
    If lo.DataBodyRange Is Nothing Then Exit Sub
    Set rg = lo.ListColumns(4).DataBodyRange
    rg.FormatConditions.Delete
    With rg.FormatConditions.Add(Type:=xlExpression, Formula1:="=ISTEXT(" & rg.Cells(1, 1).Address(False, False) & ")")
        .Font.color = RGB(192, 0, 0)
    End With
    With rg.FormatConditions.Add(Type:=xlExpression, _
         Formula1:="=AND(ISNUMBER(" & rg.Cells(1, 1).Address(False, False) & ")," & rg.Cells(1, 1).Address(False, False) & "<>" & rg.Cells(1, 1).Offset(0, -1).Address(False, False) & ")")
        .Font.color = RGB(197, 90, 17)
        .Font.Bold = True
    End With
    rg.HorizontalAlignment = xlCenter
    rg.ShrinkToFit = False
End Sub

Private Sub AgregarNotaNeodata(ws As Worksheet, ByVal info As String)
    Dim t As String
    t = CStr(ws.Range("A2").Value)
    If InStr(t, " · Neodata:") > 0 Then t = Left$(t, InStr(t, " · Neodata:") - 1)
    ws.Range("A2").Value = t & " · " & info
End Sub

Private Function HojaExiste(wb As Workbook, ByVal nombre As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = nombre Then HojaExiste = True: Exit Function
    Next
End Function

'==========================================================================
'  LIMPIEZA DE NOMBRES
'==========================================================================
'Mayúsculas, sin acentos (Ñ -> N), sin signos y con un solo espacio.
Public Function LimpiarTexto(ByVal v As Variant) As String
    Dim s As String, res As String, i As Long, c As Long, n As Long, k As Long, ch As String, espacio As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    s = UCase$(CStr(v))
    n = Len(s)
    If n = 0 Then Exit Function
    res = Space$(n)
    espacio = True
    For i = 1 To n
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        Select Case c
            Case 48 To 57, 65 To 90: ch = ChrW$(c)
            Case 192 To 198, 224 To 230: ch = "A"
            Case 199, 231: ch = "C"
            Case 200 To 203, 232 To 235: ch = "E"
            Case 204 To 207, 236 To 239: ch = "I"
            Case 209, 241: ch = "N"
            Case 210 To 214, 216, 242 To 246, 248: ch = "O"
            Case 217 To 220, 249 To 252: ch = "U"
            Case 221, 253, 255: ch = "Y"
            Case Else: ch = " "
        End Select
        If ch = " " Then
            If Not espacio Then
                k = k + 1: Mid$(res, k, 1) = " ": espacio = True
            End If
        Else
            k = k + 1: Mid$(res, k, 1) = ch: espacio = False
        End If
    Next
    LimpiarTexto = Trim$(Left$(res, k))
End Function

'Además: MA -> MARIA y quita "SA DE CV", "S A P I DE C V", "SC", etc. del final.
Private Function ClaveCliente(ByVal limpio As String) As String
    Dim t() As String, i As Long, fin As Long, unido As String, quitar As Boolean, r As String
    If dCache Is Nothing Then Set dCache = CreateObject("Scripting.Dictionary")
    If dCache.Exists(limpio) Then ClaveCliente = dCache(limpio): Exit Function
    t = Split(limpio, " ")
    For i = 0 To UBound(t)
        If t(i) = "MA" Then t(i) = "MARIA"
    Next
    fin = UBound(t)
    Do While fin > 0
        Select Case t(fin)
            Case "SA", "S", "A", "DE", "C", "V", "CV", "SAPI", "P", "I", "RL", "R", "L", "SC", "SOFOM", "ENR", "SAB", "AC", "SPR", "SRL", "ER", "SCP", "B"
                fin = fin - 1
            Case Else
                Exit Do
        End Select
    Loop
    If fin < UBound(t) Then
        unido = ""
        For i = fin + 1 To UBound(t): unido = unido & t(i): Next
        quitar = (InStr(unido, "CV") > 0 Or InStr(unido, "SAPI") > 0 Or InStr(unido, "SOFOM") > 0)
        If Not quitar Then
            Select Case unido
                Case "SA", "SC", "AC", "SAB", "SPR", "SRL", "SCP", "SDERL"
                    quitar = True
            End Select
        End If
        If Not quitar Then fin = UBound(t)
    End If
    For i = 0 To fin
        If Len(t(i)) > 0 Then
            If Len(r) > 0 Then r = r & " "
            r = r & t(i)
        End If
    Next
    dCache(limpio) = r
    ClaveCliente = r
End Function

Private Function NombreValido(ByVal s As String) As Boolean
    If Len(s) < 3 Then Exit Function
    Select Case s
        Case "SIN ESPECIFICAR", "SIN INFORMACION", "NULL", "UNDEFINED", "NO APLICA", "SIN NOMBRE", "N A", "NA"
            Exit Function
    End Select
    NombreValido = True
End Function

Private Function TokensOrdenados(ByVal s As String) As String
    Dim t() As String, i As Long, j As Long, n As Long, tmp As String, o() As String
    t = Split(s, " ")
    ReDim o(0 To UBound(t))
    n = -1
    For i = 0 To UBound(t)
        Select Case t(i)
            Case "DE", "LA", "DEL", "LOS", "LAS", "Y", "E", ""
            Case Else
                n = n + 1: o(n) = t(i)
        End Select
    Next
    If n < 0 Then Exit Function
    For i = 1 To n
        tmp = o(i): j = i - 1
        Do While j >= 0
            If o(j) <= tmp Then Exit Do
            o(j + 1) = o(j): j = j - 1
        Loop
        o(j + 1) = tmp
    Next
    ReDim Preserve o(0 To n)
    TokensOrdenados = Join(o, " ")
End Function

Private Function Similitud(ByVal a As String, ByVal b As String, ByVal minimo As Double) As Double
    Dim la As Long, lb As Long, maxL As Long, maxd As Long, i As Long, j As Long, v As Long, minFila As Long
    Dim prev() As Long, cur() As Long, tmp() As Long, ba() As Byte, bb() As Byte
    la = Len(a): lb = Len(b)
    maxL = la: If lb > maxL Then maxL = lb
    If maxL = 0 Then Exit Function
    maxd = Int((1 - minimo) * maxL)
    If Abs(la - lb) > maxd Or la = 0 Or lb = 0 Then Exit Function
    ba = StrConv(a, vbFromUnicode): bb = StrConv(b, vbFromUnicode)
    ReDim prev(0 To lb): ReDim cur(0 To lb)
    For j = 0 To lb: prev(j) = j: Next
    For i = 1 To la
        cur(0) = i: minFila = i
        For j = 1 To lb
            If ba(i - 1) = bb(j - 1) Then v = prev(j - 1) Else v = prev(j - 1) + 1
            If prev(j) + 1 < v Then v = prev(j) + 1
            If cur(j - 1) + 1 < v Then v = cur(j - 1) + 1
            cur(j) = v
            If v < minFila Then minFila = v
        Next
        If minFila > maxd Then Exit Function
        tmp = prev: prev = cur: cur = tmp
    Next
    If prev(lb) <= maxd Then Similitud = 1 - prev(lb) / maxL
End Function

'==========================================================================
'  UTILERÍAS
'==========================================================================
Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(Replace(CStr(v), ChrW$(160), " "))
End Function

Private Function ColDe(mapa As Object, ByVal nombre As String) As Long
    If mapa.Exists(nombre) Then ColDe = mapa(nombre)
End Function

Private Function NombreArchivo(ByVal ruta As String) As String
    NombreArchivo = Mid$(ruta, InStrRev(ruta, "\") + 1)
End Function

Private Sub Aviso(ByVal msg As String, Optional ByVal icono As VbMsgBoxStyle = vbInformation)
    gUltimoMensaje = msg
    If Not gSilencioso Then MsgBox msg, icono, "Clientes con más de 10 lotes"
End Sub

Private Sub Acelerar(ByVal activar As Boolean)
    With Application
        .ScreenUpdating = Not activar
        .EnableEvents = Not activar
        If activar Then
            .Calculation = xlCalculationManual
            .Cursor = xlWait
        Else
            .Calculation = xlCalculationAutomatic
            .StatusBar = False
            .Cursor = xlDefault
        End If
    End With
End Sub

'--- para pruebas automáticas
Public Sub Probar(ByVal carpeta As String, ByVal neodata As String, ByVal salida As String)
    gSilencioso = True
    gSalidaPrueba = salida
    gRutaPrueba = carpeta
    gNeodataPrueba = neodata
    GenerarReporte
End Sub

Public Sub ProbarCompletar(ByVal neodata As String)
    gSilencioso = True
    gNeodataPrueba = neodata
    CompletarNeodata
End Sub

Public Function UltimoMensaje() As String
    UltimoMensaje = gUltimoMensaje
End Function
