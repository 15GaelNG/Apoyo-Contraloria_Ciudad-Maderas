Attribute VB_Name = "modUtil"
Option Explicit

' ============================================================
'  Utilerías: texto, fechas, encabezados, lectura y escritura
' ============================================================

Public Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    Set NewDict = d
End Function

Public Function Txt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

' Mayúsculas, sin acentos y sin espacios dobles
Public Function NormTxt(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(Txt(v))
    s = Replace(s, ChrW(193), "A"): s = Replace(s, ChrW(201), "E"): s = Replace(s, ChrW(205), "I")
    s = Replace(s, ChrW(211), "O"): s = Replace(s, ChrW(218), "U"): s = Replace(s, ChrW(220), "U")
    s = Replace(s, ChrW(209), "N")
    s = Replace(s, vbCr, " "): s = Replace(s, vbLf, " "): s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormTxt = Trim$(s)
End Function

' Clave de encabezado: solo letras y números
Public Function HdrKey(ByVal v As Variant) As String
    Dim s As String, i As Long, c As String, r As String
    s = NormTxt(v)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Then r = r & c
    Next i
    HdrKey = r
End Function

Public Function FilaEncabezado(d As Variant, claves As Variant, Optional ByVal maxFila As Long = 15) As Long
    Dim r As Long, c As Long, k As Variant, hk As String, lim As Long
    lim = maxFila
    If UBound(d, 1) < lim Then lim = UBound(d, 1)
    For r = 1 To lim
        For c = 1 To UBound(d, 2)
            hk = HdrKey(d(r, c))
            If hk <> "" Then
                For Each k In claves
                    If hk = HdrKey(k) Then
                        FilaEncabezado = r
                        Exit Function
                    End If
                Next k
            End If
        Next c
    Next r
End Function

Public Function ListaEncabezados(d As Variant, ByVal h As Long) As String
    Dim c As Long, s As String
    For c = 1 To UBound(d, 2)
        If Txt(d(h, c)) <> "" Then s = s & Txt(d(h, c)) & " | "
    Next c
    If Len(s) > 700 Then s = Left$(s, 700) & "..."
    ListaEncabezados = s
End Function

' Busca una columna por sinónimos: primero coincidencia exacta, luego "empieza con"
Public Function Col(d As Variant, ByVal h As Long, sinonimos As Variant, _
                    Optional ByVal desdeCol As Long = 1, Optional ByVal requerida As Boolean = False, _
                    Optional ByVal origen As String = "") As Long
    Dim c As Long, k As Variant, hk As String, sk As String, pase As Long
    For pase = 1 To 2
        For Each k In sinonimos
            sk = HdrKey(k)
            For c = desdeCol To UBound(d, 2)
                hk = HdrKey(d(h, c))
                If hk <> "" Then
                    If pase = 1 Then
                        If hk = sk Then Col = c: Exit Function
                    Else
                        If Left$(hk, Len(sk)) = sk Then Col = c: Exit Function
                    End If
                End If
            Next c
        Next k
    Next pase
    If requerida Then
        Err.Raise vbObjectError + 513, , "No encontré la columna """ & sinonimos(LBound(sinonimos)) & """ en " & origen & "." & _
            vbLf & vbLf & "Encabezados encontrados: " & ListaEncabezados(d, h)
    End If
End Function

Public Function Celda(d As Variant, ByVal r As Long, ByVal c As Long) As Variant
    If c <= 0 Then
        Celda = Empty
    Else
        Celda = d(r, c)
    End If
End Function

' Convierte fecha en texto (dd/mm/aaaa, aaaa-mm-dd hh:mm:ss) o número de Excel a Date. Devuelve Empty si no es fecha.
Public Function ParseFecha(ByVal v As Variant) As Variant
    Dim s As String, p() As String, y As Long
    ParseFecha = Empty
    On Error GoTo noFecha
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then ParseFecha = CDate(Int(CDbl(v))): Exit Function
    If IsNumeric(v) Then
        If CDbl(v) > 20000 And CDbl(v) < 80000 Then ParseFecha = CDate(Int(CDbl(v)))
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) >= 10 Then
        If (Mid$(s, 5, 1) = "-" Or Mid$(s, 5, 1) = "/") And Mid$(s, 8, 1) = Mid$(s, 5, 1) And IsNumeric(Left$(s, 4)) Then
            If IsNumeric(Mid$(s, 6, 2)) And IsNumeric(Mid$(s, 9, 2)) Then
                ParseFecha = DateSerial(CLng(Left$(s, 4)), CLng(Mid$(s, 6, 2)), CLng(Mid$(s, 9, 2)))
            End If
            Exit Function
        End If
    End If
    If InStr(s, " ") > 0 Then s = Left$(s, InStr(s, " ") - 1)
    s = Replace(s, "-", "/")
    p = Split(s, "/")
    If UBound(p) = 2 Then
        If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then
            y = CLng(p(2))
            If y < 100 Then y = y + 2000
            If CLng(p(1)) >= 1 And CLng(p(1)) <= 12 And CLng(p(0)) >= 1 And CLng(p(0)) <= 31 Then
                ParseFecha = DateSerial(y, CLng(p(1)), CLng(p(0)))
            End If
        End If
    End If
    Exit Function
noFecha:
    ParseFecha = Empty
End Function

' Nomenclatura de lote normalizada: sin prefijo de cupón (C-, O-, S-), sin espacios y número sin ceros a la izquierda
Public Function NormLote(ByVal v As Variant) As String
    Dim s As String, p() As String, i As Long, r As String
    s = Replace(NormTxt(v), " ", "")
    If s = "" Or s = "N/A" Or s = "NA" Or Left$(s, 3) = "SIN" Then Exit Function
    p = Split(s, "-")
    If UBound(p) < 2 Then NormLote = s: Exit Function
    If UBound(p) >= 3 And Len(p(0)) = 1 Then
        r = ""
        For i = 1 To UBound(p)
            r = r & IIf(r = "", "", "-") & p(i)
        Next i
        p = Split(r, "-")
    End If
    r = p(UBound(p))
    If Len(r) > 0 And Not (r Like "*[!0-9]*") Then
        Do While Len(r) > 1 And Left$(r, 1) = "0"
            r = Mid$(r, 2)
        Loop
        p(UBound(p)) = r
    End If
    NormLote = Join(p, "-")
End Function

' Clave base del lote para contar cupones entre productos (terreno, casa, OOAM, seguro):
' quita la última letra del código de condominio (ARLH -> ARL, CRAO -> CRA)
Public Function ClaveBase(ByVal lote As String) As String
    Dim p() As String
    If lote = "" Then Exit Function
    p = Split(lote, "-")
    If UBound(p) >= 2 Then
        If Len(p(1)) >= 3 Then p(1) = Left$(p(1), Len(p(1)) - 1)
    End If
    ClaveBase = Join(p, "-")
End Function

' Estado del proyecto a partir del código (CMVQRO -> QRO, CMCROO -> ROO)
Public Function EstadoDe(ByVal lote As String, ByVal proyecto As String) As String
    Dim cod As String
    cod = CodProyecto(lote, proyecto)
    If Len(cod) >= 3 Then EstadoDe = Right$(cod, 3)
End Function

' Código del proyecto (p. ej. CPQQRO). Se toma del lote (CPQQRO-EBAH-042); la columna PROYECTO
' solo se usa si trae un código corto, porque el reporte del sistema trae el nombre completo.
Public Function CodProyecto(ByVal lote As String, ByVal proyecto As String) As String
    Dim cod As String
    If InStr(lote, "-") > 0 Then cod = NormTxt(Split(lote, "-")(0))
    If Len(cod) < 4 Or Len(cod) > 8 Or InStr(cod, " ") > 0 Then
        cod = NormTxt(proyecto)
        If Len(cod) > 8 Or InStr(cod, " ") > 0 Or InStr(cod, "-") > 0 Then cod = ""
    End If
    CodProyecto = cod
End Function

' Compara nombres: coinciden si son iguales o comparten al menos 2 palabras de más de 2 letras
Public Function NombresCoinciden(ByVal a As String, ByVal b As String) As Boolean
    Dim na As String, nb As String, wa() As String, w As Variant, n As Long
    na = NormTxt(a): nb = NormTxt(b)
    If na = "" Or nb = "" Then NombresCoinciden = True: Exit Function
    If na = nb Then NombresCoinciden = True: Exit Function
    wa = Split(na, " ")
    For Each w In wa
        If Len(w) > 2 Then
            If InStr(" " & nb & " ", " " & w & " ") > 0 Then n = n + 1
        End If
    Next w
    NombresCoinciden = (n >= 2)
End Function

Public Function NombreArchivo(ByVal ruta As String) As String
    NombreArchivo = Mid$(ruta, InStrRev(ruta, "\") + 1)
End Function

Public Function AbrirLibro(ByVal ruta As String) As Workbook
    ' Abre solo para leer, sin macros ni avisos. Si el archivo trae tablas dinámicas u objetos dañados
    ' (pasa con descargas de Google Drive), reintenta reparando y, si aún falla, extrayendo solo los datos.
    Dim sec As Long, ev As Boolean, da As Boolean, intento As Long, msg As String, wb As Workbook
    sec = Application.AutomationSecurity
    ev = Application.EnableEvents
    da = Application.DisplayAlerts
    Application.AutomationSecurity = 3   ' abrir sin ejecutar macros del archivo
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    On Error Resume Next
    For intento = 0 To 2
        Err.Clear
        Set wb = Nothing
        Select Case intento
            Case 0: Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
            Case 1: Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, CorruptLoad:=xlRepairFile)
            Case 2: Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, CorruptLoad:=xlExtractData)
        End Select
        If Err.Number = 0 And Not wb Is Nothing Then Exit For
        If msg = "" Then msg = Err.Description
    Next intento
    On Error GoTo 0
    Application.AutomationSecurity = sec
    Application.EnableEvents = ev
    Application.DisplayAlerts = da
    If wb Is Nothing Then Err.Raise vbObjectError + 514, , "No pude abrir el archivo " & NombreArchivo(ruta) & ": " & msg
    Set AbrirLibro = wb
End Function

Public Function DatosHoja(ByVal ws As Worksheet) As Variant
    Dim ur As Range, lr As Long, lc As Long, rg As Range, d As Variant, v As Variant, c As Long, r As Long
    Set ur = ws.UsedRange
    lr = ur.Row + ur.Rows.Count - 1
    lc = ur.Column + ur.Columns.Count - 1
    If lr < 2 Then lr = 2
    If lc < 2 Then lc = 2
    Set rg = ws.Range(ws.Cells(1, 1), ws.Cells(lr, lc))
    On Error Resume Next
    d = rg.Value
    If Err.Number = 0 Then
        On Error GoTo 0
        DatosHoja = d
        Exit Function
    End If
    ' Alguna celda con formato de fecha trae un número fuera de rango (año > 9999) y .Value se desborda:
    ' se lee columna por columna y solo la columna que falla queda como número (Value2)
    Err.Clear
    d = rg.Value2
    For c = 1 To lc
        v = rg.Columns(c).Value
        If Err.Number = 0 Then
            For r = 1 To lr
                d(r, c) = v(r, 1)
            Next r
        Else
            Err.Clear
        End If
    Next c
    On Error GoTo 0
    DatosHoja = d
End Function

Public Function ComoLista(ByVal v As Variant) As Collection
    Dim c As New Collection, x As Variant
    If IsArray(v) Then
        For Each x In v
            If Txt(x) <> "" Then c.Add CStr(x)
        Next x
    ElseIf Txt(v) <> "" And Txt(v) <> "False" And Txt(v) <> "Falso" Then
        c.Add CStr(v)
    End If
    Set ComoLista = c
End Function

Public Function ElegirArchivos(ByVal Titulo As String) As Variant
    Dim r As Variant
    MsgBox Titulo, vbInformation, "Selecciona el archivo"
    r = Application.GetOpenFilename(FileFilter:="Archivos de Excel (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", _
                                    Title:=Titulo, MultiSelect:=True)
    If IsArray(r) Then ElegirArchivos = r Else ElegirArchivos = Empty
End Function

Public Function HojaLimpia(ByVal nombre As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nombre)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nombre
    Else
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        ws.Cells.Clear
    End If
    Set HojaLimpia = ws
End Function

Public Function ColorEstatus(ByVal est As String) As Long
    Dim s As String
    s = NormTxt(est)
    If s = "APLICA" Or s = "VALIDADO CONTRALORIA" Or s = "SI APLICA" Then
        ColorEstatus = RGB(198, 239, 206)
    ElseIf Left$(s, 9) = "NO APLICA" Then
        ColorEstatus = RGB(255, 199, 206)
    ElseIf Left$(s, 7) = "PAUSADO" Then
        ColorEstatus = RGB(230, 230, 230)
    ElseIf Left$(s, 7) = "REVISAR" Then
        ColorEstatus = RGB(255, 235, 156)
    Else
        ColorEstatus = -1
    End If
End Function

' Escribe una tabla con título, encabezado con formato, filtros y colores de estatus
Public Sub EscribirTabla(ByVal ws As Worksheet, ByVal filaIni As Long, encabezados As Variant, filas As Collection, _
                         Optional ByVal colEstatus As Long = 0)
    Dim n As Long, m As Long, i As Long, j As Long, arr() As Variant, f As Variant, k As Long, colr As Long
    m = UBound(encabezados) - LBound(encabezados) + 1
    For j = 1 To m
        ws.Cells(filaIni, j).Value = encabezados(LBound(encabezados) + j - 1)
    Next j
    With ws.Range(ws.Cells(filaIni, 1), ws.Cells(filaIni, m))
        .Font.Bold = True
        .Font.color = RGB(255, 255, 255)
        .Interior.color = RGB(31, 78, 61)
        .WrapText = True
        .VerticalAlignment = -4108
        .HorizontalAlignment = -4108
        .RowHeight = 32
    End With
    n = filas.Count
    If n > 0 Then
        ReDim arr(1 To n, 1 To m)
        i = 0
        For Each f In filas
            i = i + 1
            For j = 1 To m
                arr(i, j) = f(LBound(f) + j - 1)
            Next j
        Next f
        ws.Cells(filaIni + 1, 1).Resize(n, m).Value = arr
        For j = 1 To m
            For k = 1 To n
                If Not IsEmpty(arr(k, j)) Then
                    If VarType(arr(k, j)) = vbDate Then ws.Cells(filaIni + 1, j).Resize(n, 1).NumberFormat = "dd/mm/yyyy"
                    Exit For
                End If
            Next k
        Next j
        If colEstatus > 0 Then
            For k = 1 To n
                colr = ColorEstatus(Txt(arr(k, colEstatus)))
                If colr <> -1 Then ws.Cells(filaIni + k, colEstatus).Interior.color = colr
            Next k
        End If
    End If
    ws.Range(ws.Cells(filaIni, 1), ws.Cells(filaIni + IIf(n = 0, 1, n), m)).AutoFilter
    For j = 1 To m
        ws.Columns(j).AutoFit
        If ws.Columns(j).ColumnWidth > 45 Then ws.Columns(j).ColumnWidth = 45
        If ws.Columns(j).ColumnWidth < 10 Then ws.Columns(j).ColumnWidth = 10
    Next j
    ws.Rows(filaIni).RowHeight = 32
End Sub

Public Sub Titulo(ByVal ws As Worksheet, ByVal t As String, ByVal subt As String)
    ws.Cells(1, 1).Value = t
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.color = RGB(31, 78, 61)
    ws.Cells(2, 1).Value = subt
    ws.Cells(2, 1).Font.Italic = True
    ws.Cells(2, 1).Font.color = RGB(89, 89, 89)
End Sub

Public Sub Congelar(ByVal ws As Worksheet, ByVal fila As Long)
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(fila + 1, 1).Select
    ActiveWindow.FreezePanes = True
    ws.Cells(1, 1).Select
End Sub

Public Function CarpetaSalidas() As String
    Dim p As String
    p = ThisWorkbook.Path & "\Salidas memorial"
    If Dir(p, vbDirectory) = "" Then MkDir p
    CarpetaSalidas = p
End Function
