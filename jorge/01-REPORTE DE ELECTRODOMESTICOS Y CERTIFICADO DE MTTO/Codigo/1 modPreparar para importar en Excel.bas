Attribute VB_Name = "modPreparar"
Option Explicit

' Prepara el concentrado para la revision semanal:
' cruza el reporte de clientes finalizados, mueve lotes de EN PROCESO,
' agrega lotes nuevos, marca PENDIENTE, filtra y arma la lista de revision.
' Sugiere certificado y electrodomestico leyendo la hoja AUT, en PREPARAR.
' Lo que no se entienda en AUT queda como REVISAR: la macro nunca adivina un beneficio.
' AH y AI se cargan solas en los casos claros, al preparar y al capturar datos. Nunca pisa una captura manual.
' Nunca guarda el archivo: eso queda en manos de la responsable.

Private Const HOJA_FIN As String = "FINALIZADOS"
Private Const HOJA_PROC As String = "EN PROCESO"
Private Const HOJA_PREP As String = "PREPARAR"
Private Const HOJA_AUT As String = "AUT"
Private Const HOJA_CTL As String = "AUTO_CONTROL"
Private Const FILA_TABLA As Long = 7
Private mAvisoRespaldo As String

Private autSinEntender As String

Public Sub PrepararRevision()
    Dim ruta As Variant
    ChDirSeguro ThisWorkbook.Path
    ruta = Application.GetOpenFilename("Reporte de clientes finalizados (*.xlsx),*.xlsx", , _
        "Selecciona el reporte de clientes finalizados descargado del CRM")
    If VarType(ruta) = vbBoolean Then Exit Sub
    Dim resultado As String
    resultado = EjecutarPreparacion(CStr(ruta), True)
    If Len(resultado) > 0 Then MsgBox resultado, vbInformation, "Preparar revision"
End Sub

Public Function RecalcularSugerencias() As String
    Dim ws As Worksheet, wsF As Worksheet
    Set ws = ThisWorkbook.Worksheets(HOJA_PREP)
    Set wsF = ThisWorkbook.Worksheets(HOJA_FIN)
    Dim ultimo As Long: ultimo = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ultimo <= FILA_TABLA Then
        RecalcularSugerencias = "No hay lotes en la lista."
        Exit Function
    End If

    Dim reglas As Variant: reglas = CargarReglas()
    Dim fin As Object
    Set fin = LotesDeHoja(wsF, 3, 3, wsF.Cells(wsF.Rows.Count, 3).End(xlUp).Row)
    ws.Range(ws.Cells(FILA_TABLA + 1, 13), ws.Cells(ultimo, 15)).Clear

    Dim fila As Long, sM As String, sE As String
    Dim nAplica As Long, nNo As Long, nRev As Long
    For fila = FILA_TABLA + 1 To ultimo
        EscribirSugerenciaFila ws, wsF, fin, reglas, fila, sM, sE
        If sM = "REVISAR" Or sE = "REVISAR" Then
            nRev = nRev + 1
        ElseIf sM = "APLICA" Or Left$(sE, 6) = "APLICA" Then
            nAplica = nAplica + 1
        Else
            nNo = nNo + 1
        End If
    Next fila
    With ws.Range(ws.Cells(FILA_TABLA + 1, 13), ws.Cells(ultimo, 15))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(217, 217, 217)
        .VerticalAlignment = xlTop
        .WrapText = True
    End With
    RecalcularSugerencias = "Sugerencias: " & nAplica & " con algun beneficio, " & nNo & " sin beneficio, " & nRev & " por revisar."
    If Len(autSinEntender) > 0 Then RecalcularSugerencias = RecalcularSugerencias & vbCrLf & _
        "ATENCION: no se entendio el periodo en AUT, filas: " & AvisoAut() & "."
End Function

Public Function AvisoAut() As String
    If Len(autSinEntender) > 0 Then AvisoAut = Left$(autSinEntender, Len(autSinEntender) - 2)
End Function

Private Sub EscribirSugerenciaFila(ByVal ws As Worksheet, ByVal wsF As Worksheet, ByVal fin As Object, ByRef reglas As Variant, _
        ByVal fila As Long, ByRef sM As String, ByRef sE As String)
    Dim lote As String, mot As String, apCrm As Variant
    lote = Trim$(CStr(ws.Cells(fila, 2).Value))
    If fin.Exists(lote) Then
        apCrm = ws.Cells(fila, 5).Value
        If IsEmpty(apCrm) Then apCrm = ws.Cells(fila, 4).Value
        SugerirFila wsF, CLng(fin(lote)), reglas, apCrm, ws.Cells(fila, 9).Value, sM, sE, mot
    Else
        sM = "REVISAR": sE = "REVISAR": mot = "El lote ya no esta en FINALIZADOS."
    End If
    ws.Range(ws.Cells(fila, 13), ws.Cells(fila, 14)).Interior.Pattern = xlNone
    ws.Cells(fila, 13).Value = sM
    ws.Cells(fila, 14).Value = sE
    ws.Cells(fila, 15).Value = mot
    PintarSugerencia ws.Cells(fila, 13)
    PintarSugerencia ws.Cells(fila, 14)
End Sub

' Se ejecuta al editar cualquier hoja. Solo reacciona a AUT y a las columnas de captura de FINALIZADOS.
Public Sub CambioEnHoja(ByVal Sh As Object, ByVal Target As Range)
    Dim eventos As Boolean: eventos = Application.EnableEvents
    On Error GoTo Fin
    If Sh.Name = HOJA_AUT Then
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        RecalcularSugerencias
        CargarAutomatico False
    ElseIf Sh.Name = HOJA_FIN Then
        Dim zona As Range
        Set zona = Application.Intersect(Target, Sh.Range("Z:AB,AD:AE,AH:AI"))
        If zona Is Nothing Then Exit Sub
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        If zona.Cells.Count > 3000 Then
            RecalcularSugerencias
            CargarAutomatico False
        Else
            ProcesarCambios Sh, zona
        End If
    End If
Fin:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Private Sub ProcesarCambios(ByVal wsF As Worksheet, ByVal zona As Range)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(HOJA_PREP)
    Dim ultimo As Long: ultimo = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ultimo <= FILA_TABLA Then Exit Sub
    Dim lista As Object: Set lista = LotesDeHoja(ws, 2, FILA_TABLA + 1, ultimo)
    Dim fin As Object: Set fin = LotesDeHoja(wsF, 3, 3, wsF.Cells(wsF.Rows.Count, 3).End(xlUp).Row)
    Dim reglas As Variant: reglas = CargarReglas()
    Dim wsC As Worksheet: Set wsC = HojaControl()
    Dim ctl As Object: Set ctl = LeerControl(wsC)
    Dim vistas As Object: Set vistas = CreateObject("Scripting.Dictionary")
    Dim area As Range, fl As Range, lote As String, sM As String, sE As String, n As Long
    For Each area In zona.Areas
        For Each fl In area.Rows
            If Not vistas.Exists(fl.Row) Then
                vistas.Add fl.Row, True
                If Not IsError(wsF.Cells(fl.Row, 3).Value) Then
                    lote = Trim$(CStr(wsF.Cells(fl.Row, 3).Value))
                    If lista.Exists(lote) Then
                        wsF.Rows(fl.Row).Calculate
                        EscribirSugerenciaFila ws, wsF, fin, reglas, CLng(lista(lote)), sM, sE
                        AutollenarFila ws, wsF, wsC, ctl, fin, CLng(lista(lote)), n
                    End If
                End If
            End If
        Next fl
    Next area
End Sub

Public Function CargarAutomatico(ByVal conRespaldo As Boolean) As String
    Dim ws As Worksheet, wsF As Worksheet, wsC As Worksheet
    Set ws = ThisWorkbook.Worksheets(HOJA_PREP)
    Set wsF = ThisWorkbook.Worksheets(HOJA_FIN)
    Dim ultimo As Long: ultimo = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ultimo <= FILA_TABLA Then Exit Function
    Set wsC = HojaControl()
    Dim ctl As Object: Set ctl = LeerControl(wsC)
    Dim fin As Object: Set fin = LotesDeHoja(wsF, 3, 3, wsF.Cells(wsF.Rows.Count, 3).End(xlUp).Row)
    Dim fila As Long, r As Long, motivo As String, cargados As Long

    If conRespaldo Then
        Dim porEscribir As Long, lote As String
        For fila = FILA_TABLA + 1 To ultimo
            lote = Trim$(CStr(ws.Cells(fila, 2).Value))
            If fin.Exists(lote) Then
                r = CLng(fin(lote))
                If Len(EstadoControl(wsC, ctl, lote)) = 0 And Len(TextoOficialCelda(wsF.Cells(r, 34))) = 0 And _
                        Len(TextoOficialCelda(wsF.Cells(r, 35))) = 0 Then
                    If ListoParaCargar(ws, wsF, r, fila, motivo) Then porEscribir = porEscribir + 1
                End If
            End If
        Next fila
        If porEscribir > 0 Then GuardarRespaldo
    End If

    For fila = FILA_TABLA + 1 To ultimo
        AutollenarFila ws, wsF, wsC, ctl, fin, fila, cargados
    Next fila
    With ws.Range(ws.Cells(FILA_TABLA + 1, 16), ws.Cells(ultimo, 16))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(217, 217, 217)
        .VerticalAlignment = xlTop
        .WrapText = True
    End With
    CargarAutomatico = "Beneficios cargados automaticamente: " & cargados & ". Pendientes o manuales: " & _
        (ultimo - FILA_TABLA - cargados) & "."
End Function

Private Sub AutollenarFila(ByVal ws As Worksheet, ByVal wsF As Worksheet, ByVal wsC As Worksheet, ByVal ctl As Object, _
        ByVal fin As Object, ByVal fila As Long, ByRef cargados As Long)
    Dim lote As String, r As Long, estado As String, ah As String, ai As String, motivo As String
    lote = Trim$(CStr(ws.Cells(fila, 2).Value))
    If Not fin.Exists(lote) Then
        EstadoLista ws.Cells(fila, 16), "Pendiente: el lote ya no esta en FINALIZADOS", False
        Exit Sub
    End If
    r = CLng(fin(lote))
    ah = TextoOficialCelda(wsF.Cells(r, 34))
    ai = TextoOficialCelda(wsF.Cells(r, 35))
    estado = EstadoControl(wsC, ctl, lote)

    If estado = "MANUAL" Then
        EstadoLista ws.Cells(fila, 16), "Captura manual: no se modifica", False
        Exit Sub
    End If
    If estado = "AUTO" Then
        If ah <> CStr(wsC.Cells(ctl(lote), 2).Value) Or ai <> CStr(wsC.Cells(ctl(lote), 3).Value) Then
            GuardarControl wsC, ctl, lote, ah, ai, "MANUAL"
            EstadoLista ws.Cells(fila, 16), "Captura manual: no se modifica", False
            Exit Sub
        End If
    ElseIf Len(ah) > 0 Or Len(ai) > 0 Then
        GuardarControl wsC, ctl, lote, ah, ai, "MANUAL"
        EstadoLista ws.Cells(fila, 16), "Captura manual: no se modifica", False
        Exit Sub
    End If

    If ListoParaCargar(ws, wsF, r, fila, motivo) Then
        Dim nuevoAh As String, nuevoAi As String
        nuevoAh = CStr(ws.Cells(fila, 13).Value)
        nuevoAi = TextoOficial(CStr(ws.Cells(fila, 14).Value))
        If ah <> nuevoAh Then wsF.Cells(r, 34).Value = nuevoAh
        If ai <> nuevoAi Then wsF.Cells(r, 35).Value = nuevoAi
        GuardarControl wsC, ctl, lote, nuevoAh, nuevoAi, "AUTO"
        EstadoLista ws.Cells(fila, 16), "Cargado automaticamente", True
        cargados = cargados + 1
    Else
        If estado = "AUTO" Then
            wsF.Range(wsF.Cells(r, 34), wsF.Cells(r, 35)).ClearContents
            GuardarControl wsC, ctl, lote, "", "", ""
        End If
        EstadoLista ws.Cells(fila, 16), "Pendiente: " & motivo, False
    End If
End Sub

Private Sub EstadoLista(ByVal c As Range, ByVal texto As String, ByVal cargado As Boolean)
    c.Value = texto
    c.Interior.Color = IIf(cargado, RGB(198, 239, 206), RGB(255, 235, 156))
End Sub

Private Function TextoOficialCelda(ByVal c As Range) As String
    If IsError(c.Value) Then
        TextoOficialCelda = "#ERROR"
    Else
        TextoOficialCelda = Trim$(CStr(c.Value))
    End If
End Function

Private Function ListoParaCargar(ByVal ws As Worksheet, ByVal wsF As Worksheet, ByVal r As Long, ByVal fila As Long, ByRef motivo As String) As Boolean
    Dim sM As String, sE As String, c As Variant
    motivo = ""
    sM = CStr(ws.Cells(fila, 13).Value)
    sE = CStr(ws.Cells(fila, 14).Value)
    If CStr(ws.Cells(fila, 11).Value) = "ALTA" Then
        motivo = "prioridad ALTA"
        Exit Function
    End If
    For Each c In Array(26, 27, 28, 30, 31)
        If Len(TextoOficialCelda(wsF.Cells(r, c))) = 0 Then
            motivo = "falta capturar enganche o fechas"
            Exit Function
        End If
    Next c
    If sM <> "APLICA" And sM <> "NO APLICA" Then
        motivo = "certificado por revisar"
    ElseIf sE <> "NO APLICA" And Left$(sE, 8) <> "APLICA: " Then
        motivo = "electrodomestico por revisar"
    ElseIf InStr(1, CStr(ws.Cells(fila, 15).Value), "CRM", vbTextCompare) > 0 Then
        motivo = "datos del CRM sin confirmar"
    Else
        ListoParaCargar = True
    End If
End Function

' Hoja oculta que distingue lo cargado por la macro de lo capturado a mano.
Private Function HojaControl() As Worksheet
    On Error Resume Next
    Set HojaControl = ThisWorkbook.Worksheets(HOJA_CTL)
    On Error GoTo 0
    If HojaControl Is Nothing Then
        Dim visible As Worksheet: Set visible = ActiveSheet
        Set HojaControl = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        HojaControl.Name = HOJA_CTL
        HojaControl.Range("A1:D1").Value = Array("LOTE", "CERTIFICADO", "ELECTRODOMESTICO", "ESTADO")
        HojaControl.Visible = xlSheetVeryHidden
        visible.Activate
    End If
End Function

Private Function LeerControl(ByVal wsC As Worksheet) As Object
    Set LeerControl = LotesDeHoja(wsC, 1, 2, wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row)
End Function

Private Function EstadoControl(ByVal wsC As Worksheet, ByVal ctl As Object, ByVal lote As String) As String
    If ctl.Exists(lote) Then EstadoControl = CStr(wsC.Cells(ctl(lote), 4).Value)
End Function

Private Sub GuardarControl(ByVal wsC As Worksheet, ByVal ctl As Object, ByVal lote As String, ByVal ah As String, ByVal ai As String, ByVal estado As String)
    Dim r As Long
    If ctl.Exists(lote) Then
        r = ctl(lote)
    Else
        r = wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row + 1
        ctl.Add lote, r
        wsC.Cells(r, 1).NumberFormat = "@"
        wsC.Cells(r, 1).Value = lote
    End If
    wsC.Range(wsC.Cells(r, 2), wsC.Cells(r, 3)).NumberFormat = "@"
    wsC.Cells(r, 2).Value = ah
    wsC.Cells(r, 3).Value = ai
    wsC.Cells(r, 4).Value = estado
End Sub

' Al iniciar un reporte nuevo, lo ya reportado queda como definitivo.
Private Sub CerrarControlAnterior(ByVal wsF As Worksheet)
    Dim wsC As Worksheet: Set wsC = HojaControl()
    Dim fin As Object: Set fin = LotesDeHoja(wsF, 3, 3, wsF.Cells(wsF.Rows.Count, 3).End(xlUp).Row)
    Dim r As Long, lote As String, v As Variant, quitar As Boolean
    For r = wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        lote = Trim$(CStr(wsC.Cells(r, 1).Value))
        quitar = (Len(CStr(wsC.Cells(r, 4).Value)) = 0) Or Not fin.Exists(lote)
        If Not quitar Then
            v = wsF.Cells(CLng(fin(lote)), 36).Value2
            If VarType(v) = vbDouble Then quitar = (Int(v) < CLng(Date))
        End If
        If quitar Then wsC.Rows(r).Delete
    Next r
End Sub

Private Function TextoOficial(ByVal s As String) As String
    If s = "NO APLICA" Then
        TextoOficial = s
        Exit Function
    End If
    Dim p As String: p = Trim$(Mid$(s, 9))
    Select Case UCase$(p)
        Case "2 MINI SPLITS": TextoOficial = "BONO (2 MINI SPLIT)"
        Case "LAVADORA Y REFRIGERADOR": TextoOficial = "BONO(LAVADORA Y REFRIGERADOR)"
        Case Else: TextoOficial = "BONO (" & p & ")"
    End Select
End Function

Public Sub GenerarArchivosCorreo()
    Dim wsF As Worksheet, ultima As Double, resp As Variant, f As Variant, res As String
    Set wsF = ThisWorkbook.Worksheets(HOJA_FIN)
    ultima = UltimaFechaReporte(wsF)
    If ultima = 0 Then
        MsgBox "No hay lotes con fecha en la columna AJ.", vbExclamation, "Generar archivos"
        Exit Sub
    End If
    resp = Application.InputBox("Fecha de reporte (columna AJ) de los lotes que se van a enviar:", _
        "Generar archivos para correo", Format$(CDate(ultima), "dd/mm/yyyy"), Type:=2)
    If VarType(resp) = vbBoolean Then Exit Sub
    f = AFecha(CStr(resp))
    If IsEmpty(f) Then
        MsgBox "Escribe la fecha como dd/mm/aaaa.", vbExclamation, "Generar archivos"
        Exit Sub
    End If
    res = EjecutarArchivos(CDate(f), True)
    If Len(res) > 0 Then MsgBox res, vbInformation, "Generar archivos"
End Sub

' Crea un archivo por destinatario solo con los lotes acreedores. La columna del otro
' beneficio y los lotes que no aplican se omiten, no se ocultan. No modifica el concentrado.
Public Function EjecutarArchivos(ByVal fecha As Date, ByVal interactivo As Boolean) As String
    Dim wsF As Worksheet, wbSalida As Workbook
    On Error GoTo Fallo
    Set wsF = ThisWorkbook.Worksheets(HOJA_FIN)
    If Len(ThisWorkbook.Path) = 0 Then Err.Raise vbObjectError + 6, , "Guarda el archivo antes de generar los reportes."

    Dim cert As New Collection, elec As New Collection
    Dim r As Long, ult As Long, total As Long, sinDecision As Long, a As String, b As String
    ult = wsF.Cells(wsF.Rows.Count, 3).End(xlUp).Row
    For r = 3 To ult
        If EsFechaReporte(wsF.Cells(r, 36).Value2, fecha) Then
            total = total + 1
            a = TextoCelda(wsF.Cells(r, 34).Value)
            b = TextoCelda(wsF.Cells(r, 35).Value)
            If Len(a) = 0 Or Len(b) = 0 Then sinDecision = sinDecision + 1
            If a = "APLICA" Or a = "SI APLICA" Then cert.Add r
            If EsBeneficioElectro(b) Then elec.Add r
        End If
    Next r
    If total = 0 Then
        EjecutarArchivos = "No hay lotes con fecha de reporte " & Format$(fecha, "dd/mm/yyyy") & "."
        Exit Function
    End If

    If interactivo Then
        Dim aviso As String
        aviso = "Lotes con fecha " & Format$(fecha, "dd/mm/yyyy") & ": " & total & vbCrLf & _
            "Certificados que aplican: " & cert.Count & vbCrLf & "Electrodomesticos que aplican: " & elec.Count
        If sinDecision > 0 Then aviso = aviso & vbCrLf & vbCrLf & "ATENCION: " & sinDecision & _
            " lotes siguen sin decision completa y podrian quedar fuera."
        aviso = aviso & vbCrLf & vbCrLf & "¿Generar los archivos?"
        If MsgBox(aviso, IIf(sinDecision > 0, vbExclamation, vbQuestion) + vbYesNo, "Generar archivos") <> vbYes Then Exit Function
    End If

    Application.ScreenUpdating = False
    Dim carpeta As String, rutaC As String, rutaE As String, sufijo As String
    carpeta = ThisWorkbook.Path & "\Reportes para correo"
    If Len(Dir$(carpeta, vbDirectory)) = 0 Then MkDir carpeta
    sufijo = " " & Format$(fecha, "dd-mm-yyyy")
    If cert.Count > 0 Then
        rutaC = NombreLibre(carpeta, "VALIDACI" & ChrW(211) & "N DE CERTIFICADOS" & sufijo)
        Set wbSalida = CrearArchivo(wsF, cert, 35)
        wbSalida.SaveAs Filename:=rutaC, FileFormat:=xlOpenXMLWorkbook
        wbSalida.Close SaveChanges:=False
        Set wbSalida = Nothing
    End If
    If elec.Count > 0 Then
        rutaE = NombreLibre(carpeta, "VALIDACI" & ChrW(211) & "N DE ELECTRODOMESTICOS" & sufijo)
        Set wbSalida = CrearArchivo(wsF, elec, 34)
        wbSalida.SaveAs Filename:=rutaE, FileFormat:=xlOpenXMLWorkbook
        wbSalida.Close SaveChanges:=False
        Set wbSalida = Nothing
    End If
    ThisWorkbook.Activate

    EjecutarArchivos = "Archivos creados en la carpeta Reportes para correo:" & vbCrLf & _
        "Certificados: " & cert.Count & " lotes" & vbCrLf & "Electrodomesticos: " & elec.Count & " lotes"
    If sinDecision > 0 Then EjecutarArchivos = EjecutarArchivos & vbCrLf & vbCrLf & _
        "Quedaron " & sinDecision & " lotes sin decision completa."
    EjecutarArchivos = EjecutarArchivos & vbCrLf & vbCrLf & "No se envio ningun correo."

Salida:
    Application.ScreenUpdating = True
    Exit Function
Fallo:
    Dim msg As String: msg = "No se pudieron generar los archivos: " & Err.Description
    On Error Resume Next
    If Not wbSalida Is Nothing Then wbSalida.Close SaveChanges:=False
    Set wbSalida = Nothing
    ThisWorkbook.Activate
    On Error GoTo 0
    If interactivo Then
        MsgBox msg, vbCritical, "Generar archivos"
        EjecutarArchivos = ""
    Else
        EjecutarArchivos = msg
    End If
    Application.ScreenUpdating = True
End Function

Private Function CrearArchivo(ByVal wsF As Worksheet, ByVal filas As Collection, ByVal colExcluir As Long) As Workbook
    Dim wb As Workbook, ws As Worksheet, c As Long, i As Long, r As Long, v As Variant
    On Error GoTo FalloArchivo
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "Hoja1"
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 11

    For c = 1 To 36
        With ws.Cells(1, c)
            .Value = wsF.Cells(2, c).Value
            .Interior.Color = wsF.Cells(2, c).Interior.Color
            .Font.Color = wsF.Cells(2, c).Font.Color
            .Font.Bold = True
            .WrapText = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
    Next c

    For i = 1 To filas.Count
        r = filas(i)
        For c = 1 To 36
            ws.Cells(i + 1, c).NumberFormat = wsF.Cells(r, c).NumberFormat
            v = wsF.Cells(r, c).Value2
            If Not IsError(v) Then
                If VarType(v) = vbString Then
                    If Len(v) > 0 Then
                        If InStr("=+-@", Left$(v, 1)) > 0 Then
                            ws.Cells(i + 1, c).Value = "'" & v
                        Else
                            ws.Cells(i + 1, c).Value2 = v
                        End If
                    End If
                ElseIf Not IsEmpty(v) Then
                    ws.Cells(i + 1, c).Value2 = v
                End If
            End If
        Next c
    Next i

    ws.Columns(colExcluir).Delete
    Dim uc As Long: uc = 35
    Dim ur As Long: ur = filas.Count + 1
    With ws.Range(ws.Cells(1, 1), ws.Cells(ur, uc))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
    End With
    ws.Range(ws.Cells(2, 1), ws.Cells(ur, uc)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(2, 1), ws.Cells(ur, uc)).Columns.AutoFit
    For c = 1 To uc
        If ws.Columns(c).ColumnWidth < 12 Then ws.Columns(c).ColumnWidth = 12
        If ws.Columns(c).ColumnWidth > 36 Then ws.Columns(c).ColumnWidth = 36
    Next c
    ws.Rows(1).RowHeight = 60
    ws.Range(ws.Cells(1, 1), ws.Cells(ur, uc)).AutoFilter
    ' Inmovilizar el encabezado es solo visual: si Excel no lo permite, el archivo sigue siendo valido.
    On Error Resume Next
    wb.Activate
    ws.Activate
    wb.Windows(1).FreezePanes = False
    wb.Windows(1).SplitColumn = 0
    wb.Windows(1).SplitRow = 1
    wb.Windows(1).FreezePanes = True
    On Error GoTo FalloArchivo
    Set CrearArchivo = wb
    Exit Function
FalloArchivo:
    Dim nErr As Long, dErr As String
    nErr = Err.Number: dErr = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise nErr, , dErr
End Function

Private Function UltimaFechaReporte(ByVal ws As Worksheet) As Double
    Dim r As Long, v As Variant
    For r = 3 To ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
        v = ws.Cells(r, 36).Value2
        If VarType(v) = vbDouble Then
            If v > 40000 And v > UltimaFechaReporte Then UltimaFechaReporte = Int(v)
        End If
    Next r
End Function

Private Function EsFechaReporte(ByVal v As Variant, ByVal fecha As Date) As Boolean
    If VarType(v) = vbDouble Then EsFechaReporte = (Int(v) = CLng(fecha))
End Function

Private Function TextoCelda(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    TextoCelda = UCase$(Trim$(CStr(v)))
End Function

Private Function EsBeneficioElectro(ByVal t As String) As Boolean
    Select Case t
        Case "", "NO APLICA", "N/A", "NA", "NO", "X", "REPETIDO"
            EsBeneficioElectro = False
        Case Else
            EsBeneficioElectro = True
    End Select
End Function

Private Function NombreLibre(ByVal carpeta As String, ByVal base As String) As String
    Dim p As String, n As Long
    p = carpeta & "\" & base & ".xlsx"
    n = 1
    Do While Len(Dir$(p)) > 0
        n = n + 1
        p = carpeta & "\" & base & " (" & n & ").xlsx"
    Loop
    NombreLibre = p
End Function

Private Sub PintarSugerencia(ByVal c As Range)
    Dim t As String: t = CStr(c.Value)
    If t = "REVISAR" Then
        c.Interior.Color = RGB(255, 235, 156)
    ElseIf Left$(t, 6) = "APLICA" Then
        c.Interior.Color = RGB(198, 239, 206)
    ElseIf t = "NO APLICA" Then
        c.Interior.Color = RGB(248, 203, 173)
    End If
End Sub

Public Function CargarReglas() As Variant
    ' AUT tiene dos tablas: electrodomestico en A:D y mantenimiento en E:H.
    ' Cada renglon de salida: 1 desde, 2 hasta, 3 lado (1 electro, 2 mto), 4 regla, 5 dias, 6 enganche, 7 fila, 8 anual.
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(HOJA_AUT)
    Dim ult As Long, ult2 As Long
    ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ult2 = ws.Cells(ws.Rows.Count, 5).End(xlUp).Row
    If ult2 > ult Then ult = ult2
    If ult < 3 Then Err.Raise vbObjectError + 5, , "La hoja AUT no tiene periodos."
    Dim salida() As Variant, r As Long, n As Long, anioE As Long, anioM As Long
    ReDim salida(1 To (ult - 2) * 2, 1 To 8)
    autSinEntender = ""
    For r = 3 To ult
        LeerLadoAut ws, r, 1, anioE, salida, n
        LeerLadoAut ws, r, 2, anioM, salida, n
    Next r
    If n = 0 Then Err.Raise vbObjectError + 5, , "No se pudo leer ningun periodo de la hoja AUT."
    CargarReglas = salida
End Function

Private Sub LeerLadoAut(ByVal ws As Worksheet, ByVal r As Long, ByVal lado As Long, ByRef anio As Long, _
        ByRef salida() As Variant, ByRef n As Long)
    Dim v As Variant, t As String, d1 As Date, d2 As Date, anual As Boolean
    v = ws.Cells(r, IIf(lado = 1, 1, 5)).Value
    If IsError(v) Or IsEmpty(v) Then Exit Sub
    t = TextoAut(v)
    If Len(t) = 0 Then Exit Sub
    ' Living, Premium y Terreno + Casa se atienden como casos especiales del lote.
    If InStr(t, "LIVING") > 0 Or InStr(t, "PREMIUM") > 0 Then Exit Sub
    If Not LeerPeriodo(v, anio, d1, d2, anual) Then
        If lado = 1 Or InStr(autSinEntender, r & ", ") = 0 Then autSinEntender = autSinEntender & r & ", "
        Exit Sub
    End If
    anio = Year(d2)

    Dim regla As String, dias As Variant, cond As Variant, lim As Variant, minimo As Variant
    If lado = 1 Then
        regla = ProductoAut(ws.Cells(r, 3).Value)
        dias = ws.Cells(r, 2).Value
        cond = ws.Cells(r, 4).Value
    Else
        regla = ReglaMtoAut(ws.Cells(r, 7).Value)
        dias = ws.Cells(r, 6).Value
        cond = ws.Cells(r, 8).Value
    End If
    If regla <> "NO" And regla <> "REVISAR" Then
        If Not LeerDias(dias, lim) Then
            regla = "REVISAR"
        ElseIf Not LeerMinimo(cond, minimo) Then
            regla = "REVISAR"
        End If
    End If
    If regla = "NO" Or regla = "REVISAR" Then
        lim = Empty
        minimo = Empty
    End If

    n = n + 1
    salida(n, 1) = d1
    salida(n, 2) = d2
    salida(n, 3) = lado
    salida(n, 4) = regla
    salida(n, 5) = lim
    salida(n, 6) = minimo
    salida(n, 7) = r
    salida(n, 8) = anual
End Sub

Private Function TextoAut(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Dim s As String: s = UCase$(CStr(v))
    s = Replace(s, ChrW(193), "A")
    s = Replace(s, ChrW(201), "E")
    s = Replace(s, ChrW(205), "I")
    s = Replace(s, ChrW(211), "O")
    s = Replace(s, ChrW(218), "U")
    s = Replace(s, ChrW(220), "U")
    s = Replace(s, ChrW(209), "N")
    TextoAut = Application.WorksheetFunction.Trim(s)
End Function

Private Function LeerPeriodo(ByVal v As Variant, ByVal anioPrevio As Long, ByRef d1 As Date, ByRef d2 As Date, ByRef anual As Boolean) As Boolean
    anual = False
    If VarType(v) = vbDate Then
        d1 = DateSerial(Year(v), Month(v), 1)
        d2 = DateSerial(Year(v), Month(v) + 1, 0)
        LeerPeriodo = True
        Exit Function
    End If
    If VarType(v) <> vbString Then Exit Function

    Dim s As String, p As Long
    s = TextoAut(v)
    p = InStr(s, "(")
    If p > 0 Then s = Left$(s, p - 1)
    p = InStr(s, Chr$(34))
    If p > 0 Then s = Left$(s, p - 1)
    s = Replace(Replace(s, "/", " "), "-", " ")
    s = " " & Application.WorksheetFunction.Trim(s) & " "
    s = Replace(s, " DE ", " ")
    s = Application.WorksheetFunction.Trim(s)
    If Len(s) = 0 Then Exit Function

    Dim t As Variant, n As Long, k As Long, i As Long, y As Long, m As Long
    t = Split(s, " ")
    n = UBound(t) + 1
    If n = 2 Then
        y = AnioToken(t(1))
        If y = 0 Then Exit Function
        If t(0) = "ANO" Then
            d1 = DateSerial(y, 1, 1)
            d2 = DateSerial(y, 12, 31)
            anual = True
            LeerPeriodo = True
            Exit Function
        End If
        m = MesToken(t(0))
        If m = 0 Then Exit Function
        d1 = DateSerial(y, m, 1)
        d2 = DateSerial(y, m + 1, 0)
        LeerPeriodo = True
        Exit Function
    End If

    k = -1
    For i = 0 To n - 1
        If t(i) = "AL" Then
            k = i
            Exit For
        End If
    Next i
    If k < 1 Or k > 2 Then Exit Function
    If n - k - 1 < 2 Or n - k - 1 > 3 Then Exit Function

    Dim dia1 As Long, dia2 As Long, mes1 As Long, mes2 As Long, y1 As Long
    dia2 = DiaToken(t(k + 1))
    mes2 = MesToken(t(k + 2))
    If n - k - 1 = 3 Then
        y = AnioToken(t(k + 3))
    Else
        y = anioPrevio
    End If
    dia1 = DiaToken(t(0))
    If k = 2 Then
        mes1 = MesToken(t(1))
    Else
        mes1 = mes2
    End If
    If y = 0 Or dia1 = 0 Or dia2 = 0 Or mes1 = 0 Or mes2 = 0 Then Exit Function
    y1 = y
    If mes1 > mes2 Then y1 = y - 1
    If Day(DateSerial(y1, mes1, dia1)) <> dia1 Or Day(DateSerial(y, mes2, dia2)) <> dia2 Then Exit Function
    d1 = DateSerial(y1, mes1, dia1)
    d2 = DateSerial(y, mes2, dia2)
    LeerPeriodo = (d1 <= d2)
End Function

Private Function DiaToken(ByVal t As String) As Long
    If t Like "#" Or t Like "##" Then
        If CLng(t) >= 1 And CLng(t) <= 31 Then DiaToken = CLng(t)
    End If
End Function

Private Function AnioToken(ByVal t As String) As Long
    If t Like "####" Then
        AnioToken = CLng(t)
    ElseIf t Like "##" Then
        AnioToken = 2000 + CLng(t)
    End If
End Function

Private Function MesToken(ByVal t As String) As Long
    If t Like "#" Or t Like "##" Then
        If CLng(t) >= 1 And CLng(t) <= 12 Then MesToken = CLng(t)
        Exit Function
    End If
    If Len(t) < 3 Then Exit Function
    Dim nombres As Variant, i As Long
    nombres = Array("ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE")
    For i = 0 To 11
        If Left$(nombres(i), Len(t)) = t Then
            MesToken = i + 1
            Exit Function
        End If
    Next i
End Function

Private Function LeerDias(ByVal v As Variant, ByRef lim As Variant) As Boolean
    Dim t As String: t = TextoAut(v)
    lim = Empty
    If t = "N/A" Or t = "NA" Then
        LeerDias = True
    ElseIf t Like "#*DIA*" Then
        If Val(t) > 0 Then
            lim = CLng(Val(t))
            LeerDias = True
        End If
    End If
End Function

Private Function LeerMinimo(ByVal v As Variant, ByRef minimo As Variant) As Boolean
    Dim t As String: t = TextoAut(v)
    minimo = Empty
    If Len(t) = 0 Then Exit Function
    If t = "N/A" Or t = "NA" Or InStr(t, "CUALQUIER") > 0 Or InStr(t, "TODO TIPO") > 0 Or Left$(t, 5) = "TODOS" Then
        LeerMinimo = True
        Exit Function
    End If
    Dim p As Long, i As Long
    p = InStr(t, "%")
    If p < 2 Or InStr(t, "ADELANTE") = 0 Then Exit Function
    i = p - 1
    Do While i >= 1
        If Not Mid$(t, i, 1) Like "#" Then Exit Do
        i = i - 1
    Loop
    If i = p - 1 Then Exit Function
    minimo = CLng(Mid$(t, i + 1, p - i - 1))
    LeerMinimo = True
End Function

Private Function ReglaMtoAut(ByVal v As Variant) As String
    Dim t As String: t = TextoAut(v)
    ReglaMtoAut = "REVISAR"
    If t = "N/A" Or t = "NA" Or t = "NO" Then
        ReglaMtoAut = "NO"
    ElseIf InStr(t, "GRATIS") > 0 And (InStr(t, "MANT") > 0 Or InStr(t, "MTT") > 0 Or InStr(t, "MTO") > 0) Then
        ReglaMtoAut = "SI"
    End If
End Function

Private Function ProductoAut(ByVal v As Variant) As String
    Dim t As String, p As Long, q As Long
    t = TextoAut(v)
    ProductoAut = "REVISAR"
    If Len(t) = 0 Then Exit Function
    If t = "N/A" Or t = "NA" Or t = "NO" Then
        ProductoAut = "NO"
        Exit Function
    End If
    ' Si depende del prototipo o de la plaza, lo decide una persona.
    If InStr(t, ":") > 0 Or InStr(t, "CLIENTES") > 0 Then Exit Function
    If InStr(t, "OPCIONES") > 0 Then
        p = InStr(t, "(")
        q = InStr(t, ")")
        If p > 0 And q > p Then ProductoAut = "ELEGIR: " & Trim$(Mid$(t, p + 1, q - p - 1))
        Exit Function
    End If
    If Left$(t, 22) = "TODOS LOS DESARROLLOS " Then t = Trim$(Mid$(t, 23))
    t = Replace(t, "DOS MINI SPLITS", "2 MINI SPLITS")
    If InStr(t, "MINI SPLIT") = 0 And InStr(t, "REFRIGERADOR") = 0 And InStr(t, "LAVADORA") = 0 And _
        InStr(t, "MICROONDAS") = 0 And InStr(t, "PANTALLA") = 0 And InStr(t, "CENTRO DE LAVADO") = 0 Then Exit Function
    If InStr(t, " O ") > 0 Then
        ProductoAut = "ELEGIR: " & t
    Else
        ProductoAut = t
    End If
End Function

Private Function EvaluarLado(ByRef reglas As Variant, ByVal lado As Long, ByVal ap As Variant, ByVal fo As Variant, _
        ByVal eng As Variant, ByRef mot As String) As String
    Dim i As Long, pos As Long, posAnual As Long, otras As String, ultimoPeriodo As Date
    For i = 1 To UBound(reglas, 1)
        If VarType(reglas(i, 1)) = vbDate Then
            If reglas(i, 3) = lado And Not reglas(i, 8) Then
                If reglas(i, 2) > ultimoPeriodo Then ultimoPeriodo = reglas(i, 2)
            End If
            If reglas(i, 3) = lado And CDate(ap) >= reglas(i, 1) And CDate(ap) <= reglas(i, 2) Then
                If reglas(i, 8) Then
                    posAnual = i
                ElseIf pos = 0 Then
                    pos = i
                ElseIf CStr(reglas(i, 4)) <> CStr(reglas(pos, 4)) Or CStr(reglas(i, 5)) <> CStr(reglas(pos, 5)) Or _
                        CStr(reglas(i, 6)) <> CStr(reglas(pos, 6)) Then
                    otras = otras & " y " & reglas(i, 7)
                End If
            End If
        End If
    Next i
    If Len(otras) > 0 Then
        EvaluarLado = "REVISAR"
        mot = "AUT tiene reglas distintas para esa fecha (filas " & reglas(pos, 7) & otras & ")."
        Exit Function
    End If
    ' Una fila anual solo cubre huecos entre periodos ya capturados, nunca meses futuros aun sin autorizacion.
    If pos = 0 And CDate(ap) <= ultimoPeriodo Then pos = posAnual
    If pos = 0 Then
        EvaluarLado = "REVISAR"
        mot = "AUT no tiene autorizacion para ese periodo."
        Exit Function
    End If
    EvaluarLado = Evaluar(reglas(pos, 4), reglas(pos, 5), reglas(pos, 6), ap, fo, eng, mot)
End Function

Public Sub SugerirFila(ByVal wsF As Worksheet, ByVal r As Long, ByRef reglas As Variant, ByVal apCrm As Variant, _
        ByVal engCrm As Variant, ByRef sM As String, ByRef sE As String, ByRef mot As String)
    Dim ap As Variant, fo As Variant, eng As Variant, nota As String
    mot = ""
    ap = AFecha(wsF.Cells(r, 28).Value)
    If IsEmpty(ap) Then ap = AFecha(wsF.Cells(r, 27).Value)
    If IsEmpty(ap) Then
        ap = AFecha(apCrm)
        If Not IsEmpty(ap) Then nota = nota & "Apartado tomado del CRM: confirmar con el recibo. "
    End If
    fo = AFecha(wsF.Cells(r, 31).Value)
    If IsEmpty(fo) Then fo = AFecha(wsF.Cells(r, 30).Value)
    eng = PorcentajeDe(wsF.Cells(r, 26).Value)
    If IsEmpty(eng) Then
        eng = PorcentajeDe(engCrm)
        If Not IsEmpty(eng) Then nota = nota & "Enganche tomado del CRM: confirmar. "
    End If

    sM = "REVISAR": sE = "REVISAR"
    If IsEmpty(ap) Then
        mot = "Falta fecha de apartado."
        Exit Sub
    End If
    If EsFalso(wsF.Cells(r, 29).Value) Or EsFalso(wsF.Cells(r, 32).Value) Then
        mot = Trim$(nota & "Las fechas de control no coinciden: validar antes de decidir.")
        Exit Sub
    End If
    Dim especial As String: especial = TipoEspecial(wsF, r)
    If Len(especial) > 0 Then
        mot = Trim$(nota & especial & ": tiene condiciones propias en AUT.")
        Exit Sub
    End If

    Dim motCert As String, motElec As String
    sM = EvaluarLado(reglas, 2, ap, fo, eng, motCert)
    sE = EvaluarLado(reglas, 1, ap, fo, eng, motElec)
    mot = Trim$(nota & "Certificado: " & motCert & " Electrodomestico: " & motElec)
End Sub

Private Function Evaluar(ByVal regla As Variant, ByVal limite As Variant, ByVal minimo As Variant, ByVal ap As Variant, _
        ByVal fo As Variant, ByVal eng As Variant, ByRef mot As String) As String
    Dim t As String, elegir As Boolean
    t = Trim$(CStr(regla))
    Evaluar = "REVISAR"
    If Len(t) = 0 Or StrComp(t, "REVISAR", vbTextCompare) = 0 Then
        mot = "autorizacion sin definir en AUT."
        Exit Function
    End If
    If StrComp(t, "NO", vbTextCompare) = 0 Then
        Evaluar = "NO APLICA"
        mot = "sin autorizacion en ese periodo."
        Exit Function
    End If
    elegir = (StrComp(Left$(t, 6), "ELEGIR", vbTextCompare) = 0)

    If EsNumero(limite) Then
        If IsEmpty(fo) Then
            mot = "falta fecha de formalizacion."
            Exit Function
        End If
        Dim dias As Long: dias = CDate(fo) - CDate(ap)
        If dias < 0 Then
            mot = "formalizacion anterior al apartado."
            Exit Function
        End If
        If dias > CLng(limite) Then
            Evaluar = "NO APLICA"
            mot = dias & " dias, limite " & limite & "."
            Exit Function
        End If
    End If
    If EsNumero(minimo) Then
        If IsEmpty(eng) Then
            mot = "falta enganche."
            Exit Function
        End If
        If CDbl(eng) < CDbl(minimo) Then
            Evaluar = "NO APLICA"
            mot = "enganche " & eng & "%, minimo " & minimo & "%."
            Exit Function
        End If
    End If

    If elegir Then
        mot = "cumple; capturar la opcion del cliente (" & Trim$(Mid$(t, 8)) & ")."
    ElseIf StrComp(t, "SI", vbTextCompare) = 0 Then
        Evaluar = "APLICA"
        mot = "cumple."
    Else
        Evaluar = "APLICA: " & t
        mot = "cumple."
    End If
End Function

Private Function TipoEspecial(ByVal wsF As Worksheet, ByVal r As Long) As String
    Dim cond As String, tipo As String
    If Not IsError(wsF.Cells(r, 4).Value) Then cond = UCase$(CStr(wsF.Cells(r, 4).Value))
    If Not IsError(wsF.Cells(r, 22).Value) Then tipo = UCase$(Trim$(CStr(wsF.Cells(r, 22).Value)))
    If InStr(cond, "PREMIUM") > 0 Then
        TipoEspecial = "Casa Premium"
    ElseIf tipo = "CASA + LOTE" Then
        TipoEspecial = "Terreno + Casa"
    ElseIf InStr(cond, "-ROBLE-") > 0 Or InStr(cond, "-CEIBA-") > 0 Then
        TipoEspecial = "Posible Living (Roble o Ceiba)"
    End If
End Function

Private Function EsFalso(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If VarType(v) = vbBoolean Then EsFalso = Not v
End Function

Private Function EsNumero(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If Len(Trim$(CStr(v))) = 0 Then Exit Function
    EsNumero = IsNumeric(v)
End Function

Public Function PorcentajeDe(ByVal v As Variant) As Variant
    PorcentajeDe = Empty
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Dim x As Double
    If VarType(v) = vbString Then
        Dim s As String, i As Long, ini As Long, fin As Long, ch As String
        s = Replace(CStr(v), ",", ".")
        For i = 1 To Len(s)
            ch = Mid$(s, i, 1)
            If ch Like "#" Or (ch = "." And ini > 0) Then
                If ini = 0 Then ini = i
                fin = i
            ElseIf ini > 0 Then
                Exit For
            End If
        Next i
        If ini = 0 Then Exit Function
        x = Val(Mid$(s, ini, fin - ini + 1))
        If InStr(s, "%") = 0 And x < 1 Then x = x * 100
    ElseIf IsNumeric(v) Then
        x = CDbl(v)
        If x < 1 Then x = x * 100
    Else
        Exit Function
    End If
    PorcentajeDe = Round(x, 2)
End Function

Public Function EjecutarPreparacion(ByVal ruta As String, ByVal interactivo As Boolean) As String
    Dim calcPrev As XlCalculation, wbCrm As Workbook, cerrarCrm As Boolean
    calcPrev = Application.Calculation
    mAvisoRespaldo = ""
    On Error GoTo Fallo

    Dim wsF As Worksheet, wsP As Worksheet
    Set wsF = ThisWorkbook.Worksheets(HOJA_FIN)
    Set wsP = ThisWorkbook.Worksheets(HOJA_PROC)

    Set wbCrm = AbrirCrm(ruta, cerrarCrm)
    Dim wsC As Worksheet: Set wsC = wbCrm.Worksheets(1)
    ' El CRM ha entregado el reporte con titulo en la fila 1 y encabezados en la 2, o sin titulo
    ' y con encabezados en la fila 1. Se busca la fila de encabezados en lugar de suponerla.
    Dim fe As Long: fe = FilaEncabezados(wsC)
    Dim titulo As String: titulo = Trim$(CStr(wsC.Cells(1, 1).Value))
    If fe = 0 Then
        Err.Raise vbObjectError + 1, , "El archivo elegido no es el reporte de clientes finalizados."
    ElseIf InStr(1, titulo, "clientes finalizados", vbTextCompare) = 0 Then
        titulo = "Reporte de clientes finalizados (" & wbCrm.Name & ")"
    End If

    Dim avisoCrm As String
    Dim h As Object: Set h = ResolverEncabezados(wsC, fe, avisoCrm)

    Dim ultC As Long: ultC = wsC.Cells(wsC.Rows.Count, h("LOTE")).End(xlUp).Row
    Dim ultColC As Long: ultColC = wsC.Cells(fe, wsC.Columns.Count).End(xlToLeft).Column
    If ultC <= fe Then Err.Raise vbObjectError + 3, , "El reporte no trae lotes."
    Dim datos As Variant
    datos = wsC.Range(wsC.Cells(fe + 1, 1), wsC.Cells(ultC, ultColC)).Value

    Dim crm As Object: Set crm = CreateObject("Scripting.Dictionary")
    crm.CompareMode = vbTextCompare
    Dim i As Long, lote As String
    For i = 1 To UBound(datos, 1)
        lote = Trim$(CStr(datos(i, h("LOTE"))))
        If Len(lote) > 0 And Not crm.Exists(lote) Then crm.Add lote, i
    Next i

    Dim ultF As Long: ultF = wsF.Cells(wsF.Rows.Count, 3).End(xlUp).Row
    Dim fin As Object: Set fin = LotesDeHoja(wsF, 3, 3, ultF)
    Dim ultP As Long: ultP = wsP.Cells(wsP.Rows.Count, 3).End(xlUp).Row
    Dim proc As Object: Set proc = LotesDeHoja(wsP, 3, 2, ultP)

    Dim nuevos As Object: Set nuevos = CreateObject("Scripting.Dictionary")
    nuevos.CompareMode = vbTextCompare
    Dim k As Variant, deProceso As Long
    For Each k In crm.Keys
        If Not fin.Exists(k) Then
            nuevos.Add k, crm(k)
            If proc.Exists(k) Then deProceso = deProceso + 1
        End If
    Next k

    Dim colRep As Long: colRep = ColumnaReporte(Date)
    Dim porFechar As Long: porFechar = ContarPendientes(wsF, colRep, ultF)

    If interactivo Then
        Dim aviso As String
        aviso = titulo & vbCrLf & vbCrLf & "Lotes por agregar a FINALIZADOS: " & nuevos.Count & vbCrLf & _
            "De ellos, vienen de EN PROCESO: " & deProceso & vbCrLf & _
            "Fecha de reporte: " & Format$(Date, "dd/mm/yyyy") & " en columna " & IIf(colRep = 36, "AJ (lunes)", "AN (jueves)") & _
            ", para " & (porFechar + nuevos.Count) & " lotes pendientes." & vbCrLf & vbCrLf & _
            "Antes de cambiar nada se guardara un respaldo en la carpeta Respaldos." & vbCrLf & "¿Continuar?"
        If MsgBox(aviso, vbQuestion + vbYesNo, "Preparar revision") <> vbYes Then GoTo Salida
    End If

    If nuevos.Count > 0 Or porFechar > 0 Then
        If Not GuardarRespaldo() And interactivo Then
            If MsgBox("No se pudo guardar el respaldo." & vbCrLf & mAvisoRespaldo & vbCrLf & vbCrLf & _
                "Puedes continuar sin respaldo: la macro no guarda el archivo, asi que si algo no te gusta " & _
                "puedes cerrarlo sin guardar." & vbCrLf & "¿Continuar?", vbExclamation + vbYesNo, "Preparar revision") <> vbYes Then GoTo Salida
        End If
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If wsF.FilterMode Then wsF.ShowAllData
    If wsP.FilterMode Then wsP.ShowAllData

    Dim origen As Object: Set origen = CreateObject("Scripting.Dictionary")
    origen.CompareMode = vbTextCompare

    If nuevos.Count > 0 Then
        Dim r As Long: r = ultF + 1
        wsF.Range(wsF.Cells(ultF, 1), wsF.Cells(ultF, 40)).Copy
        wsF.Range(wsF.Cells(r, 1), wsF.Cells(r + nuevos.Count - 1, 40)).PasteSpecial xlPasteFormats
        Application.CutCopyMode = False

        For Each k In nuevos.Keys
            EscribirLote wsF, r, datos, CLng(nuevos(k)), h
            If proc.Exists(k) Then
                TraerControlDeProceso wsP, CLng(proc(k)), wsF, r
                origen(k) = "Venia de EN PROCESO"
            Else
                origen(k) = "Nuevo del CRM"
            End If
            r = r + 1
        Next k
        ultF = r - 1

        For i = ultP To 2 Step -1
            lote = Trim$(CStr(wsP.Cells(i, 3).Value))
            If Len(lote) > 0 Then
                If nuevos.Exists(lote) Then wsP.Rows(i).Delete
            End If
        Next i
    End If

    Application.Calculation = calcPrev
    Application.Calculate

    CerrarControlAnterior wsF
    Dim total As Long, alta As Long
    ArmarListaRevision wsF, datos, h, crm, origen, ultF, titulo, nuevos.Count, deProceso, total, alta
    Dim fechados As Long: fechados = PonerFechaReporte(wsF, ultF, Date)
    Dim resumenSug As String: resumenSug = RecalcularSugerencias()
    Dim resumenAuto As String: resumenAuto = CargarAutomatico(nuevos.Count = 0 And porFechar = 0)
    AplicarVista wsF, ultF

    EjecutarPreparacion = "Listo. Agregados: " & nuevos.Count & " (de EN PROCESO: " & deProceso & ")." & vbCrLf & _
        "Lotes por revisar: " & total & ". Con prioridad ALTA: " & alta & "." & vbCrLf & resumenSug & vbCrLf & resumenAuto & vbCrLf & _
        "Fecha de reporte " & Format$(Date, "dd/mm/yyyy") & " puesta en " & fechados & " lotes (columna " & IIf(colRep = 36, "AJ", "AN") & ")." & vbCrLf & vbCrLf & _
        "El archivo NO se guardo: revisa el resultado y guarda cuando estes conforme."
    If Len(avisoCrm) > 0 Then EjecutarPreparacion = EjecutarPreparacion & vbCrLf & vbCrLf & avisoCrm
    If Len(mAvisoRespaldo) > 0 Then EjecutarPreparacion = EjecutarPreparacion & vbCrLf & vbCrLf & mAvisoRespaldo

Salida:
    If cerrarCrm And Not wbCrm Is Nothing Then wbCrm.Close SaveChanges:=False
    Application.CutCopyMode = False
    Application.Calculation = calcPrev
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Left$(EjecutarPreparacion, 5) = "Listo" Then MostrarFinalizados
    Exit Function

Fallo:
    Dim msg As String: msg = "No se pudo preparar el archivo: " & Err.Description
    If interactivo Then
        MsgBox msg, vbCritical, "Preparar revision"
        EjecutarPreparacion = ""
    Else
        EjecutarPreparacion = msg
    End If
    Resume Salida
End Function

' AJ guarda el reporte del lunes (si el lunes es inhabil, martes o miercoles) y AN el del jueves.
Private Function ColumnaReporte(ByVal fecha As Date) As Long
    If Weekday(fecha, vbMonday) <= 3 Then
        ColumnaReporte = 36
    Else
        ColumnaReporte = 40
    End If
End Function

Private Function EsPendiente(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    EsPendiente = (StrComp(Trim$(CStr(v)), "PENDIENTE", vbTextCompare) = 0)
End Function

Private Function ContarPendientes(ByVal ws As Worksheet, ByVal col As Long, ByVal ultF As Long) As Long
    Dim r As Long
    For r = 3 To ultF
        If EsPendiente(ws.Cells(r, col).Value) Then ContarPendientes = ContarPendientes + 1
    Next r
End Function

' Solo cambia celdas en PENDIENTE: nunca toca fechas anteriores, ANTERIORES, REPETIDO u otras marcas.
Public Function PonerFechaReporte(ByVal ws As Worksheet, ByVal ultF As Long, ByVal fecha As Date) As Long
    Dim r As Long, col As Long
    col = ColumnaReporte(fecha)
    For r = 3 To ultF
        If EsPendiente(ws.Cells(r, col).Value) Then
            ws.Cells(r, col).NumberFormat = "dd/mm/yyyy"
            ws.Cells(r, col).Value2 = CDbl(fecha)
            PonerFechaReporte = PonerFechaReporte + 1
        End If
    Next r
End Function

Private Function EsDeEsteCiclo(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If EsPendiente(v) Then
        EsDeEsteCiclo = True
    ElseIf VarType(v) = vbDate Then
        EsDeEsteCiclo = (Int(CDbl(v)) = CLng(Date))
    End If
End Function

Private Function AbrirCrm(ByVal ruta As String, ByRef cerrar As Boolean) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, ruta, vbTextCompare) = 0 Then
            Set AbrirCrm = wb
            cerrar = False
            Exit Function
        End If
    Next wb
    Set AbrirCrm = Application.Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True)
    cerrar = True
End Function

Private Function Encabezados(ByVal ws As Worksheet, ByVal fila As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Dim c As Long, ult As Long, t As String
    ult = ws.Cells(fila, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To ult
        t = Trim$(CStr(ws.Cells(fila, c).Value))
        If Len(t) > 0 And Not d.Exists(t) Then d.Add t, c
    Next c
    Set Encabezados = d
End Function

Private Function Mapa() As Variant
    Mapa = Array( _
        Array(1, "ID LOTE"), Array(3, "LOTE"), Array(4, "CONDOMINIO"), Array(5, "PROYECTO"), _
        Array(6, "CLIENTE"), Array(7, "ASESOR"), Array(8, "COORDINADOR"), Array(9, "GERENTE"), _
        Array(10, "FECHA INICIO MENSUALIDAD"), Array(11, "FECHA DE AVANCE"), _
        Array(12, "TIEMPO EN PROCESO (HÁBILES)"), Array(13, "TIEMPO EN PROCESO (NATURALES)"), _
        Array(14, "FECHA DE APARTADO"), Array(15, "PROPUESTAS DE MODELOS"), Array(16, "PROPUESTA FINAL"), _
        Array(17, "ADEUDO"), Array(18, "TOTAL DE ENGANCHE"), Array(19, "SUPERFICIE TERRENO"), _
        Array(20, "MOVIMIENTO"), Array(21, "VENTA COMPARTIDA"), Array(22, "CASA + LOTE"), _
        Array(23, "FECHA INICIO CONSTRUCCIÓN"), Array(24, "CASA CONSTRUIDA"), Array(25, "NÚMERO DEL PASO ACTUAL"))
End Function

Private Function ColumnasFaltantes(ByVal h As Object) As String
    Dim m As Variant, i As Long, s As String
    m = Mapa()
    For i = LBound(m) To UBound(m)
        If Not h.Exists(m(i)(1)) Then s = s & m(i)(1) & "; "
    Next i
    If Not h.Exists("FECHA DE APARTADO REAL") Then s = s & "FECHA DE APARTADO REAL; "
    If Not h.Exists("% DE ENGANCHE") Then s = s & "% DE ENGANCHE; "
    ColumnasFaltantes = s
End Function

' Orden de columnas conocido del reporte de finalizados. El CRM a veces cambia los
' titulos sin cambiar los datos, asi que cada columna se comprueba por su contenido.
Private Function OrdenCrm(ByVal conReferencia As Boolean) As Variant
    Dim base As String
    base = "ID PROCESO|ID LOTE|LOTE|CONDOMINIO|PROYECTO|ID CLIENTE|CLIENTE|ESTADO|DOMICILIO|URBANIZACIÓN|" & _
        "LANZAMIENTO|CORREO MODIFICADO|ASESOR|COORDINADOR|GERENTE|SUBDIRECTOR|DIRECTOR REGIONAL|DIRECTOR REGIONAL 2|" & _
        "SEDE GERENCIA|FECHA DE APARTADO|FECHA DE APARTADO REAL|MOVIMIENTO|PROCESO ACTUAL|NÚMERO DEL PASO ACTUAL|" & _
        "FECHA DE AVANCE|TIEMPO EN PROCESO (HÁBILES)|TIEMPO EN PROCESO (NATURALES)|PROPUESTAS DE MODELOS|PROPUESTA FINAL|" & _
        "ADEUDO|% DE ENGANCHE|TOTAL DE ENGANCHE|FECHA INICIO MENSUALIDAD|NÚMERO DE MSI|MSI ENGANCHE DIFERIDO|TOTAL DEL PLAZO|" & _
        "EDAD CLIENTE (CF)|SUPERFICIE TERRENO|SUPERFICIE CONSTRUCCIÓN|ESTUDIO TOPOGRÁFICO|VENTA COMPARTIDA|CASA + LOTE|" & _
        "CASA CONSTRUIDA|TIPO DE CONTRATO|TRÁMITE PV|UBICACIÓN|FECHA INICIO CONSTRUCCIÓN|FECHA DE ENTREGA|" & _
        "RESPONSABLE CONTRALORÍA|RESPONSABLE TITULACIÓN|EJECUTIVO FINAL|MONTO PAGADO|PORCENTAJE PAGADO"
    If conReferencia Then base = Replace(base, "|LOTE|CONDOMINIO|", "|LOTE|REFERENCIA|CONDOMINIO|")
    OrdenCrm = Split(base, "|")
End Function

Private Function ResolverEncabezados(ByVal wsC As Worksheet, ByVal fe As Long, ByRef aviso As String) As Object
    Dim h As Object, falta As String, malas As String, alt As Object, conRef As Boolean
    aviso = ""
    Set h = Encabezados(wsC, fe)
    falta = ColumnasFaltantes(h)
    If Len(falta) = 0 Then
        malas = ColumnasIncoherentes(wsC, h, fe)
        If Len(malas) = 0 Then
            Set ResolverEncabezados = h
            Exit Function
        End If
    End If

    ' Los titulos no sirven: se prueba el orden conocido, con y sin la columna REFERENCIA.
    If UCase$(Trim$(CStr(wsC.Cells(fe, 3).Value))) = "LOTE" Then
        conRef = (UCase$(Trim$(CStr(wsC.Cells(fe, 4).Value))) = "REFERENCIA")
        Set alt = MapaPorOrden(OrdenCrm(conRef))
        If Len(ColumnasIncoherentes(wsC, alt, fe)) = 0 Then
            Set ResolverEncabezados = alt
            aviso = "Aviso: los titulos del reporte del CRM no coinciden con sus datos (" & _
                IIf(Len(falta) > 0, "faltan: " & falta, "no cuadran: " & malas) & _
                "). La macro reconocio cada columna por su contenido y las comprobo antes de cargar."
            Exit Function
        End If
    End If

    If Len(falta) > 0 Then
        Err.Raise vbObjectError + 2, , "Al reporte le faltan columnas: " & falta & vbCrLf & _
            "Tampoco se pudieron reconocer por su contenido. Es posible que el CRM haya cambiado el formato del reporte."
    Else
        Err.Raise vbObjectError + 2, , "Los datos de estas columnas no corresponden a su titulo: " & malas & vbCrLf & _
            "Revisa el reporte del CRM antes de cargarlo."
    End If
End Function

Private Function MapaPorOrden(ByVal orden As Variant) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Dim i As Long
    For i = LBound(orden) To UBound(orden)
        If Not d.Exists(orden(i)) Then d.Add orden(i), i - LBound(orden) + 1
    Next i
    Set MapaPorOrden = d
End Function

' Devuelve las columnas cuyo contenido no corresponde a lo que la macro espera.
Private Function ColumnasIncoherentes(ByVal wsC As Worksheet, ByVal h As Object, ByVal fe As Long) As String
    Dim pruebas As Variant, i As Long, s As String
    pruebas = Array( _
        Array("LOTE", "lote"), Array("FECHA DE APARTADO", "fecha"), Array("FECHA DE APARTADO REAL", "fecha"), _
        Array("FECHA DE AVANCE", "fecha"), Array("FECHA INICIO MENSUALIDAD", "fechatexto"), _
        Array("TIEMPO EN PROCESO (HÁBILES)", "dias"), Array("TIEMPO EN PROCESO (NATURALES)", "dias"), _
        Array("PROPUESTAS DE MODELOS", "texto"), Array("PROPUESTA FINAL", "texto"), Array("ADEUDO", "numero"), _
        Array("% DE ENGANCHE", "enganche"), Array("TOTAL DE ENGANCHE", "numero"), Array("SUPERFICIE TERRENO", "numero"), _
        Array("NÚMERO DEL PASO ACTUAL", "numero"), Array("VENTA COMPARTIDA", "compartida"), _
        Array("CASA + LOTE", "casa"), Array("CASA CONSTRUIDA", "sino"), Array("FECHA INICIO CONSTRUCCIÓN", "fecha"))
    Dim ult As Long: ult = wsC.Cells(wsC.Rows.Count, 3).End(xlUp).Row
    If ult <= fe Then Exit Function
    For i = LBound(pruebas) To UBound(pruebas)
        If h.Exists(pruebas(i)(0)) Then
            If Not ColumnaCoherente(wsC.Range(wsC.Cells(fe + 1, h(pruebas(i)(0))), wsC.Cells(ult, h(pruebas(i)(0)))).Value, pruebas(i)(1)) Then
                s = s & pruebas(i)(0) & "; "
            End If
        End If
    Next i
    ColumnasIncoherentes = s
End Function

Private Function ColumnaCoherente(ByVal v As Variant, ByVal tipo As String) As Boolean
    Dim r As Long, x As Variant, t As String, ok As Long, n As Long, bien As Boolean
    If Not IsArray(v) Then
        Dim uno(1 To 1, 1 To 1) As Variant
        uno(1, 1) = v
        v = uno
    End If
    For r = 1 To UBound(v, 1)
        x = v(r, 1)
        If Not IsError(x) And Not IsEmpty(x) Then
            t = UCase$(Trim$(CStr(x)))
            If Len(t) > 0 And Left$(t, 4) <> "SIN " Then
                n = n + 1
                Select Case tipo
                    Case "lote": bien = (VarType(x) = vbString And InStr(t, "-") > 0)
                    Case "fecha": bien = Not IsEmpty(AFechaHora(x))
                    Case "texto": bien = (VarType(x) = vbString And Not IsNumeric(t))
                    Case "fechatexto": bien = (VarType(x) = vbDate Or (VarType(x) = vbString And Not IsNumeric(t)))
                    Case "numero": bien = Not IsEmpty(ANumero(x))
                    Case "dias": bien = (InStr(t, "DÍA") > 0 Or InStr(t, "DIA") > 0)
                    Case "enganche": bien = (InStr(t, "ENGANCHE") > 0 Or InStr(t, "%") > 0 Or _
                        (Not IsEmpty(ANumero(x)) And Val(t) <= 100))
                    Case "compartida": bien = (InStr(t, "COMPARTIDA") > 0 Or InStr(t, "APLICA") > 0)
                    Case "casa": bien = (InStr(t, "CASA") > 0)
                    Case "sino": bien = (t = "SI" Or t = "SÍ" Or t = "NO")
                End Select
                If bien Then ok = ok + 1
            End If
        End If
    Next r
    ' Una columna sin datos validos no se rechaza; con datos, al menos el 90 % debe cuadrar.
    ColumnaCoherente = (n = 0 Or ok >= 0.9 * n)
End Function

' Fila donde estan los titulos de columna: la que trae ID LOTE y LOTE (filas 1 a 10). 0 si no la hay.
Private Function FilaEncabezados(ByVal wsC As Worksheet) As Long
    Dim r As Long, c As Long, t As String, conLote As Boolean, conId As Boolean
    For r = 1 To 10
        conLote = False: conId = False
        For c = 1 To 10
            t = UCase$(Trim$(CStr(wsC.Cells(r, c).Value)))
            If t = "LOTE" Then conLote = True
            If t = "ID LOTE" Then conId = True
        Next c
        If conLote And conId Then
            FilaEncabezados = r
            Exit Function
        End If
    Next r
End Function

' Convierte montos que vienen como numero o como texto con $ y comas. Vacio si no es un monto.
Private Function ANumero(ByVal v As Variant) As Variant
    ANumero = Empty
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) <> vbString Then
        If IsNumeric(v) Then ANumero = CDbl(v)
        Exit Function
    End If
    Dim s As String: s = Trim$(Replace(Replace(Replace(CStr(v), "$", ""), ",", ""), Chr$(160), ""))
    If Len(s) = 0 Then Exit Function
    Dim neg As Boolean
    If Left$(s, 1) = "-" Then neg = True: s = Mid$(s, 2)
    If s Like "*[!0-9.]*" Or Len(s) = 0 Or Len(s) - Len(Replace(s, ".", "")) > 1 Or s = "." Then Exit Function
    ANumero = IIf(neg, -Val(s), Val(s))
End Function

Private Function LotesDeHoja(ByVal ws As Worksheet, ByVal col As Long, ByVal desde As Long, ByVal hasta As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Dim r As Long, t As String
    For r = desde To hasta
        If Not IsError(ws.Cells(r, col).Value) Then
            t = Trim$(CStr(ws.Cells(r, col).Value))
            If Len(t) > 0 And Not d.Exists(t) Then d.Add t, r
        End If
    Next r
    Set LotesDeHoja = d
End Function

Private Sub EscribirLote(ByVal ws As Worksheet, ByVal r As Long, ByRef datos As Variant, ByVal i As Long, ByVal h As Object)
    Dim m As Variant, n As Long, col As Long, v As Variant, f As Variant
    m = Mapa()
    For n = LBound(m) To UBound(m)
        col = m(n)(0)
        v = datos(i, h(m(n)(1)))
        Select Case col
            Case 10, 14, 23
                f = AFecha(v)
                If IsEmpty(f) Then
                    EscribirTexto ws.Cells(r, col), v
                Else
                    ws.Cells(r, col).NumberFormat = "dd/mm/yyyy"
                    ws.Cells(r, col).Value2 = CDbl(CDate(f))
                End If
            Case 11
                f = AFechaHora(v)
                If IsEmpty(f) Then
                    EscribirTexto ws.Cells(r, col), v
                Else
                    ws.Cells(r, col).NumberFormat = "dd/mm/yyyy hh:mm"
                    ws.Cells(r, col).Value2 = CDbl(f)
                End If
            Case 17, 18
                ' El CRM puede mandar los montos como numero o como texto ("$55,590.61").
                f = ANumero(v)
                If IsEmpty(f) Then
                    EscribirTexto ws.Cells(r, col), v
                Else
                    ws.Cells(r, col).Value2 = f
                End If
            Case Else
                EscribirTexto ws.Cells(r, col), v
        End Select
    Next n
    ws.Cells(r, 2).Formula = "=MID(C" & r & ",1,6)"
    ' Quedan vacias hasta capturar las fechas, para no mostrar VERDADERO o 0 dias sin datos.
    ws.Cells(r, 29).Formula = "=IF(OR(AA" & r & "="""",AB" & r & "=""""),"""",AA" & r & "=AB" & r & ")"
    ws.Cells(r, 32).Formula = "=IF(OR(AD" & r & "="""",AE" & r & "=""""),"""",AD" & r & "=AE" & r & ")"
    ws.Cells(r, 33).NumberFormat = "0"
    ws.Cells(r, 33).Formula = "=IF(OR(AB" & r & "="""",AE" & r & "=""""),"""",AE" & r & "-AB" & r & ")"
    ws.Cells(r, 37).Formula = "=B" & r
    ws.Cells(r, 36).Value = "PENDIENTE"
    ws.Cells(r, 40).Value = "PENDIENTE"
End Sub

Private Sub EscribirTexto(ByVal c As Range, ByVal v As Variant)
    If IsError(v) Then Exit Sub
    If VarType(v) = vbString Then
        If Len(v) > 0 Then
            If InStr("=+-@", Left$(v, 1)) > 0 Then
                c.Value = "'" & v
            Else
                c.NumberFormat = "General"
                c.Value = v
                If VarType(c.Value) <> vbString Then
                    c.NumberFormat = "@"
                    c.Value = v
                End If
            End If
        End If
    Else
        c.Value = v
    End If
End Sub

Private Sub TraerControlDeProceso(ByVal wsP As Worksheet, ByVal rp As Long, ByVal wsF As Worksheet, ByVal r As Long)
    Dim pares As Variant, i As Long, v As Variant
    pares = Array(Array(15, 27), Array(18, 28), Array(20, 30), Array(21, 31))
    For i = LBound(pares) To UBound(pares)
        v = wsP.Cells(rp, pares(i)(0)).Value
        If Not IsError(v) Then
            If VarType(v) = vbDate Then
                If Year(v) >= 2000 Then wsF.Cells(r, pares(i)(1)).Value = v
            End If
        End If
    Next i
    pares = Array(Array(28, 38), Array(29, 39))
    For i = LBound(pares) To UBound(pares)
        v = wsP.Cells(rp, pares(i)(0)).Value
        If Not IsError(v) Then
            If Len(Trim$(CStr(v))) > 0 And CStr(v) <> "#N/A" Then wsF.Cells(r, pares(i)(1)).Value = v
        End If
    Next i
End Sub

Private Function AFecha(ByVal v As Variant) As Variant
    Dim x As Variant: x = AFechaHora(v)
    If IsEmpty(x) Then
        AFecha = Empty
    Else
        AFecha = DateSerial(Year(x), Month(x), Day(x))
    End If
End Function

Private Function AFechaHora(ByVal v As Variant) As Variant
    AFechaHora = Empty
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        AFechaHora = CDate(v)
        Exit Function
    End If
    If VarType(v) <> vbString Then Exit Function
    Dim s As String: s = Replace(Trim$(CStr(v)), "/", "-")
    If Len(s) < 10 Then Exit Function
    Dim p As Variant, y As Long, m As Long, d As Long
    p = Split(Left$(s, 10), "-")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2))) Then Exit Function
    If Len(p(0)) = 4 Then
        y = CLng(p(0)): m = CLng(p(1)): d = CLng(p(2))
    ElseIf Len(p(2)) = 4 Then
        d = CLng(p(0)): m = CLng(p(1)): y = CLng(p(2))
    Else
        Exit Function
    End If
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    Dim f As Date: f = DateSerial(y, m, d)
    If Month(f) <> m Then Exit Function
    If Len(s) >= 16 Then
        Dim hh As String, mi As String
        hh = Mid$(s, 12, 2): mi = Mid$(s, 15, 2)
        If IsNumeric(hh) And IsNumeric(mi) Then
            If CLng(hh) < 24 And CLng(mi) < 60 Then f = f + TimeSerial(CLng(hh), CLng(mi), 0)
        End If
    End If
    AFechaHora = f
End Function

Private Sub ArmarListaRevision(ByVal wsF As Worksheet, ByRef datos As Variant, ByVal h As Object, ByVal crm As Object, _
        ByVal origen As Object, ByVal ultF As Long, ByVal titulo As String, ByVal agregados As Long, ByVal deProceso As Long, _
        ByRef total As Long, ByRef alta As Long)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(HOJA_PREP)
    Dim ultimo As Long: ultimo = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ultimo > FILA_TABLA Then
        ws.Hyperlinks.Delete
        ws.Range(ws.Cells(FILA_TABLA + 1, 1), ws.Cells(ultimo, 16)).Clear
    End If

    ws.Range("B3").Value = titulo
    ws.Range("B4").Value = "Ultima preparacion: " & Format$(Now, "dd/mm/yyyy hh:nn") & "  |  Agregados: " & agregados & "  |  De EN PROCESO: " & deProceso

    Dim r As Long, fila As Long, lote As String, v As Variant
    Dim wsC As Worksheet: Set wsC = HojaControl()
    Dim ctl As Object: Set ctl = LeerControl(wsC)
    fila = FILA_TABLA + 1
    For r = 3 To ultF
        lote = Trim$(CStr(wsF.Cells(r, 3).Value))
        If Len(lote) > 0 Then
            v = wsF.Cells(r, 34).Value
            If Not IsError(v) Then
                If Len(Trim$(CStr(v))) = 0 Or Len(EstadoControl(wsC, ctl, lote)) > 0 Then
                    EscribirRevision ws, fila, wsF, r, lote, datos, h, crm, origen, alta
                    fila = fila + 1
                    total = total + 1
                End If
            End If
        End If
    Next r
    If total > 0 Then
        With ws.Range(ws.Cells(FILA_TABLA + 1, 1), ws.Cells(fila - 1, 12))
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(217, 217, 217)
            .VerticalAlignment = xlTop
        End With
        ws.Range(ws.Cells(FILA_TABLA + 1, 12), ws.Cells(fila - 1, 12)).WrapText = True
    End If
End Sub

Private Sub EscribirRevision(ByVal ws As Worksheet, ByVal fila As Long, ByVal wsF As Worksheet, ByVal r As Long, ByVal lote As String, _
        ByRef datos As Variant, ByVal h As Object, ByVal crm As Object, ByVal origen As Object, ByRef alta As Long)
    Dim org As String, nota As String, prioridad As String
    If origen.Exists(lote) Then
        org = origen(lote)
    ElseIf EsDeEsteCiclo(wsF.Cells(r, 36).Value) Or EsDeEsteCiclo(wsF.Cells(r, 40).Value) Then
        org = "Pendiente anterior"
    Else
        org = "Con fecha, sin decision"
    End If

    ws.Hyperlinks.Add Anchor:=ws.Cells(fila, 1), Address:="", SubAddress:="'" & HOJA_FIN & "'!C" & r, TextToDisplay:=CStr(r)
    ws.Cells(fila, 2).Value = lote
    ws.Cells(fila, 3).Value = org
    prioridad = "NORMAL"

    Dim fc As Variant: fc = AFecha(wsF.Cells(r, 27).Value)
    If Not IsEmpty(fc) Then ws.Cells(fila, 10).Value = CDate(fc)

    If crm.Exists(lote) Then
        Dim i As Long: i = crm(lote)
        Dim ap As Variant, re As Variant, me_ As Variant, av As Variant, ref As Variant
        ap = AFecha(datos(i, h("FECHA DE APARTADO")))
        re = AFecha(datos(i, h("FECHA DE APARTADO REAL")))
        me_ = AFecha(datos(i, h("FECHA INICIO MENSUALIDAD")))
        av = AFecha(datos(i, h("FECHA DE AVANCE")))
        ref = IIf(IsEmpty(re), ap, re)
        If Not IsEmpty(ap) Then ws.Cells(fila, 4).Value = CDate(ap)
        If Not IsEmpty(re) Then ws.Cells(fila, 5).Value = CDate(re)
        If Not IsEmpty(me_) Then ws.Cells(fila, 6).Value = CDate(me_)
        If Not IsEmpty(ref) Then ws.Cells(fila, 7).Value = DateAdd("m", 2, CDate(ref))
        If Not IsEmpty(ref) And Not IsEmpty(av) Then ws.Cells(fila, 8).Value = CDate(av) - CDate(ref)
        If Not IsError(datos(i, h("% DE ENGANCHE"))) Then ws.Cells(fila, 9).Value = datos(i, h("% DE ENGANCHE"))

        If Not IsEmpty(ap) And Not IsEmpty(re) Then
            If CDate(ap) <> CDate(re) Then nota = nota & "CRM trae dos fechas de apartado. "
        End If
        If IsEmpty(ref) Or IsEmpty(me_) Then
            nota = nota & "Falta fecha de apartado o mensualidad. "
            prioridad = "ALTA"
        ElseIf CDate(me_) <> DateAdd("m", 2, CDate(ref)) Then
            nota = nota & "La mensualidad no cae dos meses despues: buscar autorizacion. "
            prioridad = "ALTA"
        End If
        If Not IsEmpty(fc) And Not IsEmpty(ref) Then
            If CDate(fc) <> CDate(ref) Then
                nota = nota & "El concentrado tiene otra fecha de apartado. "
                prioridad = "ALTA"
            End If
        End If
    Else
        nota = "No aparece en el reporte del CRM: confirmar si se cancelo o reubico. "
        prioridad = "ALTA"
    End If

    ws.Cells(fila, 11).Value = prioridad
    ws.Cells(fila, 12).Value = Trim$(nota)
    ws.Range(ws.Cells(fila, 4), ws.Cells(fila, 7)).NumberFormat = "dd/mm/yyyy"
    ws.Cells(fila, 10).NumberFormat = "dd/mm/yyyy"
    If prioridad = "ALTA" Then
        ws.Cells(fila, 11).Interior.Color = RGB(248, 203, 173)
        ws.Cells(fila, 11).Font.Bold = True
        alta = alta + 1
    End If
End Sub

' Muestra todos los lotes del reporte, ya cargados o pendientes, sin ocultar columnas.
Private Sub AplicarVista(ByVal wsF As Worksheet, ByVal ultF As Long)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(HOJA_PREP)
    Dim ultimo As Long, n As Long, fila As Long, lotes() As String
    wsF.Columns("A:AN").Hidden = False
    If wsF.AutoFilterMode Then wsF.AutoFilterMode = False
    wsF.Range("A2:AQ" & ultF).AutoFilter
    ultimo = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ultimo <= FILA_TABLA Then Exit Sub
    ReDim lotes(0 To ultimo - FILA_TABLA - 1)
    For fila = FILA_TABLA + 1 To ultimo
        lotes(n) = Trim$(CStr(ws.Cells(fila, 2).Value))
        n = n + 1
    Next fila
    wsF.Range("A2:AQ" & ultF).AutoFilter Field:=3, Criteria1:=lotes, Operator:=xlFilterValues
End Sub

Private Sub MostrarFinalizados()
    Dim ws As Worksheet, wsF As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_PREP)
    Set wsF = ThisWorkbook.Worksheets(HOJA_FIN)
    wsF.Activate
    r = CLng(ws.Cells(FILA_TABLA + 1, 1).Value)
    If r >= 3 Then Application.Goto Reference:=wsF.Cells(r, 26), Scroll:=True
    On Error GoTo 0
End Sub

' Guarda una copia antes de cambiar nada. Si no se puede en la carpeta Respaldos junto al
' archivo (ruta muy larga, archivo abierto desde OneDrive/Drive/correo, sin permisos), prueba
' un nombre corto y despues la carpeta Documentos. Nunca detiene la macro por si sola.
Private Function GuardarRespaldo() As Boolean
    If Len(ThisWorkbook.Path) = 0 Then Err.Raise vbObjectError + 4, , "Guarda el archivo antes de ejecutar la macro."
    Dim marca As String: marca = Format$(Now, "yyyymmdd_hhnnss")
    Dim base As String, ext As String, p As Long
    base = ThisWorkbook.Name
    p = InStrRev(base, ".")
    If p > 1 Then ext = Mid$(base, p): base = Left$(base, p - 1) Else ext = ".xlsm"
    Dim junto As String, docs As String, motivo As String, ruta As String
    If LCase$(Left$(ThisWorkbook.Path, 4)) <> "http" Then junto = ThisWorkbook.Path & "\Respaldos"
    On Error Resume Next
    docs = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    On Error GoTo 0
    If Len(docs) > 0 Then docs = docs & "\Respaldos macro electrodomesticos"

    If Len(junto) > 0 Then
        ruta = junto & "\" & base & " respaldo " & marca & ext
        If CopiaRespaldo(ruta, motivo) Then GuardarRespaldo = True: Exit Function
        ruta = junto & "\Respaldo " & marca & ext
        If CopiaRespaldo(ruta, motivo) Then
            mAvisoRespaldo = "Respaldo guardado con nombre corto: " & ruta
            GuardarRespaldo = True: Exit Function
        End If
    Else
        motivo = "el archivo esta abierto desde internet (OneDrive/SharePoint)"
    End If
    If Len(docs) > 0 Then
        Dim primero As String: primero = motivo
        ruta = docs & "\Respaldo " & marca & ext
        If CopiaRespaldo(ruta, motivo) Then
            mAvisoRespaldo = "Aviso: el respaldo no se pudo guardar junto al archivo (" & primero & "). Se guardo en: " & ruta
            GuardarRespaldo = True: Exit Function
        End If
    End If
    mAvisoRespaldo = "Aviso: no se pudo guardar el respaldo (" & motivo & "). Carpeta del archivo: " & ThisWorkbook.Path
End Function

Private Function CopiaRespaldo(ByVal ruta As String, ByRef motivo As String) As Boolean
    Dim carpeta As String: carpeta = Left$(ruta, InStrRev(ruta, "\") - 1)
    If Len(ruta) > 218 Then
        motivo = "la ruta es demasiado larga (" & Len(ruta) & " caracteres; Excel acepta 218)"
        Exit Function
    End If
    On Error Resume Next
    If Len(Dir$(carpeta, vbDirectory)) = 0 Then MkDir carpeta
    If Err.Number <> 0 Then
        motivo = "no se pudo crear la carpeta " & carpeta & ": " & Err.Description
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    ThisWorkbook.SaveCopyAs ruta
    If Err.Number <> 0 Then
        motivo = "Excel no permitio guardar la copia en " & carpeta & " (" & Err.Description & ")"
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    CopiaRespaldo = True
End Function

Private Sub ChDirSeguro(ByVal p As String)
    On Error Resume Next
    If Len(p) > 0 Then
        ChDrive Left$(p, 1)
        ChDir p
    End If
    On Error GoTo 0
End Sub
