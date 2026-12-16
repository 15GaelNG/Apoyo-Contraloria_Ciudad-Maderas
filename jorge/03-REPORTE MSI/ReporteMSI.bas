Attribute VB_Name = "ReporteMSI"
'==============================================================================
' REPORTE DE MSI EN SISTEMA (CRM Terrenos) - Macro
'
' Se seleccionan uno o varios "Inventario de lotes*.xlsx" (uno por sede).
' Genera "Reporte MSI <fecha>.xlsx" con las hojas:
'   RESUMEN       conteos por archivo, por tipo de lote y por motivo
'   SUBIR TICKET  lotes a corregir (con columna ALERTA para revisar antes)
'   TODOS         toda la información de todos los archivos, ya revisada
'   <una hoja por archivo>  (nombrada con los estados de sus proyectos: SLP, YUC, QRO-GTO...)
' y además "Solicitud de MSI <fecha>.xlsx" (para adjuntar a TI) y "Ticket MSI <fecha>.txt".
' Todo se guarda en la carpeta "salida" junto a este archivo de macro.
'==============================================================================
Option Explicit

' ------------------------- REGLAS (editar aquí) ------------------------------
Private Const LIMITE_M2 As Double = 200          ' < 200 m2 -> 36 ; >= 200 m2 -> 48
Private Const MSI_MENOR As Long = 36
Private Const MSI_MAYOR As Long = 48
Private Const MSI_COMERCIAL As Long = 48
Private Const FECHA_REGLA As Date = #12/2/2024#  ' apartados antes de esta fecha conservan sus MSI

' Estatus que no se revisan (contratados, etc.). Se compara el estatus base por prefijo.
Private Const ESTATUS_EXCLUIDOS As String = "Contratado|Dirección|Jurídico|Intercambio|Donación|PPM"
' Estatus base que no pertenecen a terrenos (si el estatus dice "casa" sí se revisa).
Private Const ESTATUS_NO_TERRENOS As String = "Bloqueado no reubicado|Bloqueado reubicado|Bloqueado Reubicación Flex|Bloqueado por solicitud de documentación|Disponible reubicación"
' Tipo de venta (después del doble espacio) que no se revisa.
Private Const VENTAS_NO_TERRENOS As String = "Reestructura|Reubicación|Venta de particulares|Donación|Intercambio|Bono"
Private Const COMENTARIO_NO_TERRENOS As String = "ESTATUS NO PERTENECE A TERRENOS"
' Proyectos con una condición especial en el manual (solo genera alerta).
Private Const PROYECTOS_ESPECIALES As String = "CMVQRO"
' -----------------------------------------------------------------------------

Private Const EXTRA_COLS As String = "MSI ESPERADOS|ESTATUS REVISIÓN|COMENTARIOS|MSI SOLICITADOS|ALERTA|ARCHIVO ORIGEN"

Private hdr() As String          ' encabezados canónicos (del primer archivo)
Private nHdr As Long
Private cLote As Long, cSup As Long, cMsi As Long, cEst As Long, cEstC As Long
Private cFecha As Long, cProc As Long, cCond As Long, cProy As Long, cId As Long

'==============================================================================
' Botón: seleccionar uno o varios inventarios y generar el reporte
'==============================================================================
Public Sub GenerarReporteMSI()
    Dim rutas As String, i As Long
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Selecciona los 'Inventario de lotes' (puedes elegir varios con Ctrl o Shift)"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Archivos de Excel", "*.xlsx;*.xls;*.xlsm"
        .InitialFileName = ThisWorkbook.Path & "\"
        If .Show <> -1 Then Exit Sub
        For i = 1 To .SelectedItems.Count
            rutas = rutas & IIf(rutas = "", "", "|") & .SelectedItems(i)
        Next i
    End With
    MsgBox Procesar(rutas, ThisWorkbook.Path & "\salida"), vbInformation, "Reporte de MSI"
End Sub

'==============================================================================
' Proceso principal. rutas = rutas completas separadas por "|". Devuelve un texto con el resultado.
'==============================================================================
Public Function Procesar(ByVal rutas As String, ByVal salida As String) As String
    Dim t0 As Double: t0 = Timer
    Dim archivos() As String: archivos = Split(rutas, "|")
    If Dir(salida, vbDirectory) = "" Then MkDir salida

    Dim calc As XlCalculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    calc = Application.Calculation
    Application.Calculation = xlCalculationManual
    On Error GoTo Fallo

    Dim hoy As String: hoy = Format(Date, "dd-mm-yyyy")
    Dim wbOut As Workbook: Set wbOut = Workbooks.Add(xlWBATWorksheet)
    Dim wsRes As Worksheet, wsTk As Worksheet, wsAll As Worksheet
    Set wsRes = wbOut.Worksheets(1): wsRes.Name = "RESUMEN"
    Set wsTk = wbOut.Worksheets.Add(After:=wsRes): wsTk.Name = "SUBIR TICKET"
    Set wsAll = wbOut.Worksheets.Add(After:=wsTk): wsAll.Name = "TODOS"

    Dim vistos As Object: Set vistos = CreateObject("Scripting.Dictionary")
    Dim cuenta As Object: Set cuenta = CreateObject("Scripting.Dictionary")   ' tipo|estatus
    Dim motivos As Object: Set motivos = CreateObject("Scripting.Dictionary") ' estatus|comentario
    Dim porArchivo As New Collection                                          ' filas del resumen por archivo
    Dim filaAll As Long, filaTk As Long: filaAll = 2: filaTk = 2
    Dim totalLeido As Long, duplicados As Long, nExc As Long, nRev As Long, nTk As Long

    Dim extras() As String: extras = Split(EXTRA_COLS, "|")
    Dim nExtra As Long: nExtra = UBound(extras) + 1
    Dim colsTk As Variant
    colsTk = Array("PROYECTO", "CONDOMINIO", "LOTE", "ID LOTE", "TIPO DE LOTE", "SUPERFICIE", _
                   "MESES SIN INTERESES", "ESTATUS", "FECHA DE APARTADO", "COMENTARIOS", _
                   "MSI SOLICITADOS", "ALERTA")

    Dim i As Long, k As Long, r As Long, c As Long, nombreArch As String
    For i = 0 To UBound(archivos)
        nombreArch = Mid(archivos(i), InStrRev(archivos(i), "\") + 1)
        Application.StatusBar = "Reporte MSI: leyendo " & nombreArch & " (" & (i + 1) & " de " & (UBound(archivos) + 1) & ")..."
        Dim wbIn As Workbook, datos As Variant
        Set wbIn = Workbooks.Open(archivos(i), ReadOnly:=True, UpdateLinks:=0)
        datos = wbIn.Worksheets(1).UsedRange.Value
        wbIn.Close SaveChanges:=False

        Dim fHdr As Long: fHdr = 0
        For r = 1 To Application.Min(5, UBound(datos, 1))
            If UCase(Trim(CStr(datos(r, 1)))) = "PROYECTO" Then fHdr = r: Exit For
        Next r
        If fHdr = 0 Then Err.Raise vbObjectError + 1, , "El archivo " & nombreArch & " no parece un inventario de lotes (no encontré la columna PROYECTO)."

        If i = 0 Then
            nHdr = UBound(datos, 2)
            ReDim hdr(1 To nHdr)
            For c = 1 To nHdr: hdr(c) = UCase(Trim(CStr(datos(fHdr, c)))): Next c
            cProy = ColIdx("PROYECTO"): cCond = ColIdx("CONDOMINIO"): cLote = ColIdx("LOTE")
            cId = ColIdx("ID LOTE"): cSup = ColIdx("SUPERFICIE"): cMsi = ColIdx("MESES SIN INTERESES")
            cEst = ColIdx("ESTATUS"): cEstC = ColIdx("ESTATUS CONTRATACIÓN")
            cFecha = ColIdx("FECHA DE APARTADO"): cProc = ColIdx("TIPO DE PROCESO")
            EscribirEncabezados wsAll, extras
            For c = 0 To UBound(colsTk): wsTk.Cells(1, c + 1).Value = colsTk(c): Next c
        End If
        Dim mapa() As Long: ReDim mapa(1 To nHdr)
        For c = 1 To nHdr
            mapa(c) = 0
            For k = 1 To UBound(datos, 2)
                If UCase(Trim(CStr(datos(fHdr, k)))) = hdr(c) Then mapa(c) = k: Exit For
            Next k
        Next c

        Dim nFil As Long: nFil = UBound(datos, 1) - fHdr
        Dim outAll() As Variant, outTk() As Variant
        ReDim outAll(1 To nFil + 1, 1 To nHdr + 2 + nExtra)
        ReDim outTk(1 To nFil + 1, 1 To UBound(colsTk) + 1)
        Dim nA As Long, nT As Long, nE As Long, nD As Long, nL As Long
        nA = 0: nT = 0: nE = 0: nD = 0: nL = 0
        Dim estados As Object: Set estados = CreateObject("Scripting.Dictionary")

        For r = fHdr + 1 To UBound(datos, 1)
            Dim v() As Variant: ReDim v(1 To nHdr)
            For c = 1 To nHdr
                If mapa(c) > 0 Then v(c) = datos(r, mapa(c)) Else v(c) = Empty
            Next c
            If IsEmpty(v(cProy)) Or UCase(CStr(v(cProy))) = "PROYECTO" Then GoTo Siguiente
            totalLeido = totalLeido + 1: nL = nL + 1
            Dim idl As String: idl = CStr(v(cId))
            If vistos.Exists(idl) Then duplicados = duplicados + 1: nD = nD + 1: GoTo Siguiente
            vistos.Add idl, True
            Sumar estados, UCase(Right(Trim(CStr(v(cProy))), 3))

            Dim base As String, venta As String
            SepararEstatus CStr(v(cEst)), base, venta

            Dim tipo As String, sup As Double, supOk As Boolean, msi As Variant, esperado As Variant
            Dim est As String, com As String, sol As Variant, alerta As String
            tipo = TipoDeLote(CStr(v(cCond)))
            If tipo = "HABITACIONALES" And TieneCasa(base) Then tipo = "CASAS"
            supOk = LeerSuperficie(v(cSup), sup)
            msi = v(cMsi)
            alerta = "": sol = Empty

            If EmpiezaCon(base, ESTATUS_EXCLUIDOS) Then
                esperado = Empty: est = "EXCLUIDO": com = "ESTATUS QUE NO SE REVISA (" & UCase(base) & ")"
                nE = nE + 1
            Else
                If tipo = "COMERCIALES" Then
                    esperado = MSI_COMERCIAL
                ElseIf sup >= LIMITE_M2 Then
                    esperado = MSI_MAYOR
                Else
                    esperado = MSI_MENOR
                End If
                Evaluar v, base, venta, tipo, supOk, msi, CLng(esperado), est, com, sol
                If est = "SUBIR TICKET" Then alerta = Alertas(v, base, venta, msi)
                Sumar cuenta, tipo & "|" & est
                If est <> "CORRECTO" Then Sumar motivos, est & "|" & com
                nRev = nRev + 1
            End If

            nA = nA + 1
            k = 0
            For c = 1 To nHdr
                k = k + 1: outAll(nA, k) = v(c)
                If c = cLote Then k = k + 1: outAll(nA, k) = tipo
                If c = cSup Then k = k + 1: outAll(nA, k) = IIf(supOk, sup, Empty)
            Next c
            outAll(nA, k + 1) = esperado
            outAll(nA, k + 2) = est
            outAll(nA, k + 3) = com
            outAll(nA, k + 4) = sol
            outAll(nA, k + 5) = alerta
            outAll(nA, k + 6) = nombreArch

            If est = "SUBIR TICKET" Then
                nT = nT + 1
                outTk(nT, 1) = v(cProy): outTk(nT, 2) = v(cCond): outTk(nT, 3) = v(cLote)
                outTk(nT, 4) = v(cId): outTk(nT, 5) = tipo: outTk(nT, 6) = v(cSup)
                outTk(nT, 7) = msi: outTk(nT, 8) = v(cEst): outTk(nT, 9) = v(cFecha)
                outTk(nT, 10) = com: outTk(nT, 11) = sol: outTk(nT, 12) = alerta
            End If
Siguiente:
        Next r

        Dim nombreHoja As String: nombreHoja = ""
        If nA > 0 Then
            Dim bloque As Variant: bloque = Recortar(outAll, nA)
            wsAll.Cells(filaAll, 1).Resize(nA, UBound(outAll, 2)).Value = bloque
            filaAll = filaAll + nA
            ' Hoja propia del archivo
            Dim wsF As Worksheet
            Set wsF = wbOut.Worksheets.Add(After:=wbOut.Worksheets(wbOut.Worksheets.Count))
            nombreHoja = NombreLibre(wbOut, NombreDeEstados(estados))
            wsF.Name = nombreHoja
            wsAll.Rows(1).Copy wsF.Rows(1)
            wsF.Cells(2, 1).Resize(nA, UBound(outAll, 2)).Value = bloque
            DarFormato wsF
        End If
        If nT > 0 Then
            wsTk.Cells(filaTk, 1).Resize(nT, UBound(outTk, 2)).Value = Recortar(outTk, nT)
            filaTk = filaTk + nT
        End If
        nExc = nExc + nE: nTk = nTk + nT
        porArchivo.Add Array(nombreArch, IIf(nombreHoja = "", "(sin hoja: todo duplicado)", nombreHoja), _
                             nL, nD, nA, nE, nA - nE, nT)
        Erase datos: Erase outAll: Erase outTk
    Next i

    Application.StatusBar = "Reporte MSI: dando formato..."
    If nTk > 1 Then
        wsTk.Range("A1").CurrentRegion.Sort Key1:=wsTk.Range("A1"), Key2:=wsTk.Range("B1"), _
            Key3:=wsTk.Range("C1"), Header:=xlYes
    End If
    EscribirResumen wsRes, porArchivo, totalLeido, duplicados, nExc, nRev, nTk, cuenta, motivos
    DarFormato wsTk: DarFormato wsAll

    Dim fRep As String, fSol As String, fTxt As String
    fRep = salida & "\Reporte MSI " & hoy & ".xlsx"
    fSol = salida & "\Solicitud de MSI " & hoy & ".xlsx"
    fTxt = salida & "\Ticket MSI " & hoy & ".txt"

    ' Archivo para TI: proyecto, condominio, lote, tipo, superficie, MSI, comentarios, MSI solicitados
    Dim wbSol As Workbook: Set wbSol = Workbooks.Add(xlWBATWorksheet)
    With wbSol.Worksheets(1)
        .Name = "Solicitud MSI"
        Dim colsSol As Variant: colsSol = Array(1, 2, 3, 5, 6, 7, 10, 11)
        For c = 0 To UBound(colsSol)
            wsTk.Columns(colsSol(c)).Copy .Columns(c + 1)
        Next c
        DarFormato wbSol.Worksheets(1)
    End With
    wbSol.SaveAs fSol, FileFormat:=xlOpenXMLWorkbook
    wbSol.Close False

    wsRes.Activate
    wbOut.SaveAs fRep, FileFormat:=xlOpenXMLWorkbook
    EscribirTicket fTxt, nTk, hoy

    Procesar = "Listo en " & Format((Timer - t0) / 60, "0.0") & " min." & vbCrLf & vbCrLf & _
               "Archivos leídos: " & (UBound(archivos) + 1) & vbCrLf & _
               "Lotes únicos: " & (totalLeido - duplicados) & " (duplicados quitados: " & duplicados & ")" & vbCrLf & _
               "Excluidos por estatus: " & nExc & vbCrLf & _
               "Lotes revisados: " & nRev & vbCrLf & _
               "LOTES PARA TICKET: " & nTk & vbCrLf & vbCrLf & _
               "Archivos en: " & salida
Salir:
    Application.StatusBar = False
    Application.Calculation = calc
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Function
Fallo:
    Procesar = "Error: " & Err.Description
    Resume Salir
End Function

'==============================================================================
' Reglas
'==============================================================================
Private Sub Evaluar(v() As Variant, base As String, venta As String, tipo As String, supOk As Boolean, _
                    msi As Variant, esperado As Long, est As String, com As String, sol As Variant)
    sol = Empty: com = ""
    If Not supOk And tipo <> "COMERCIALES" Then est = "REVISAR": com = "SUPERFICIE NO LEGIBLE": Exit Sub
    If IsNumeric(msi) And Not IsEmpty(msi) Then
        If CLng(msi) = esperado Then est = "CORRECTO": Exit Sub
    End If

    est = "OK"
    If Not TieneCasa(base) And EmpiezaCon(base, ESTATUS_NO_TERRENOS) Then com = COMENTARIO_NO_TERRENOS: Exit Sub
    If venta <> "" And EmpiezaCon(venta, VENTAS_NO_TERRENOS) Then com = COMENTARIO_NO_TERRENOS: Exit Sub
    ' MSI distintos de 36 y 48: los bloqueados y disponibles no se tocan (sesión 18/11/2026, min 28:57)
    Dim m As Long: m = -1
    If IsNumeric(msi) And Not IsEmpty(msi) Then m = CLng(msi)
    If m <> MSI_MENOR And m <> MSI_MAYOR And EmpiezaCon(base, "Bloque|Disponible") Then
        com = COMENTARIO_NO_TERRENOS & " (BLOQUEADO/DISPONIBLE CON " & m & " MSI)": Exit Sub
    End If
    Dim proc As String: proc = Trim(CStr(v(cProc)))
    If proc <> "" And LCase(proc) <> "normal" And LCase(proc) <> "null" Then
        com = COMENTARIO_NO_TERRENOS & " (TIPO DE PROCESO " & UCase(proc) & ")": Exit Sub
    End If
    If Left(Trim(CStr(v(cEstC))), 2) = "3." Then com = "ESTATUS 3. REVISIÓN POSTVENTA (VENTA DE PARTICULARES)": Exit Sub
    If InStr(1, CStr(v(cEst)), "Lib. Contralor", vbTextCompare) > 0 Then
        com = "EN LIBERACIÓN DE CONTRALORÍA, TOMARÁ LOS MESES DE RESPALDO": Exit Sub
    End If
    Dim fa As Date
    If LeerFecha(v(cFecha), fa) Then
        If fa < FECHA_REGLA Then com = "FECHA DE APARTADO " & Year(fa) & " (ANTES DE DICIEMBRE 2024)": Exit Sub
    End If
    est = "SUBIR TICKET"
    com = "LE CORRESPONDEN " & esperado & " MSI"
    sol = esperado
End Sub

Private Function Alertas(v() As Variant, base As String, venta As String, msi As Variant) As String
    Dim a As String, fa As Date
    If LCase(base) = "apartado" And venta = "" Then a = a & " | APARTADO SIN TIPO DE VENTA: CONFIRMAR QUE SEA VENTA NORMAL"
    If LCase(base) = "bloqueo" And LeerFecha(v(cFecha), fa) Then a = a & " | BLOQUEO CON FECHA DE APARTADO: REVISAR COMENTARIO DEL LOTE"
    If IsNumeric(msi) And Not IsEmpty(msi) Then
        If CLng(msi) = 0 Then a = a & " | MSI EN 0"
    End If
    If EmpiezaCon(CStr(v(cProy)), PROYECTOS_ESPECIALES) Then a = a & " | " & CStr(v(cProy)) & ": REVISAR CONDICIÓN DEL MANUAL PARA APARTADOS DEL 14/05/2026 AL 10/07/2026"
    Dim cnd As String: cnd = UCase(CStr(v(cCond)))
    If InStr(cnd, "CASA") = 0 And InStr(cnd, "COMERCIAL") = 0 And InStr(cnd, "HABITACIONAL") = 0 And InStr(cnd, "MULTI") = 0 Then
        a = a & " | TIPO DE LOTE ASUMIDO (EL CONDOMINIO NO LO INDICA)"
    End If
    If a <> "" Then a = Mid(a, 4)
    Alertas = a
End Function

Private Function TipoDeLote(cond As String) As String
    Dim c As String: c = UCase(cond)
    If InStr(c, "CASAS") > 0 Then
        TipoDeLote = "CASAS"
    ElseIf InStr(c, "COMERCIAL") > 0 Or InStr(c, "MULTI") > 0 Then
        TipoDeLote = "COMERCIALES"
    Else
        TipoDeLote = "HABITACIONALES"
    End If
End Function

'==============================================================================
' Utilidades
'==============================================================================
Private Function ColIdx(nombre As String) As Long
    Dim c As Long
    For c = 1 To nHdr
        If hdr(c) = UCase(nombre) Then ColIdx = c: Exit Function
    Next c
    Err.Raise vbObjectError + 2, , "Falta la columna '" & nombre & "' en el inventario"
End Function

Private Sub SepararEstatus(ByVal s As String, base As String, venta As String)
    s = Trim(s)
    Dim p As Long: p = InStr(s, "  ")
    If p > 0 Then
        base = Trim(Left(s, p - 1)): venta = Trim(Mid(s, p))
    Else
        base = s: venta = ""
    End If
End Sub

Private Function TieneCasa(base As String) As Boolean
    TieneCasa = (" " & LCase(base) & " ") Like "* casa *"
End Function

Private Function EmpiezaCon(texto As String, lista As String) As Boolean
    Dim x As Variant
    For Each x In Split(lista, "|")
        If LCase(Left(texto, Len(x))) = LCase(x) Then EmpiezaCon = True: Exit Function
    Next x
End Function

Private Function LeerSuperficie(x As Variant, sup As Double) As Boolean
    Dim s As String: s = Replace(Trim(CStr(x)), ",", "")
    sup = 0
    If s = "" Then Exit Function
    If IsNumeric(x) And VarType(x) <> vbString Then sup = CDbl(x): LeerSuperficie = True: Exit Function
    If Not (Left(s, 1) Like "#") Then Exit Function
    sup = Val(s)              ' Val siempre usa punto decimal: "119.00 m2" -> 119
    LeerSuperficie = True
End Function

Private Function LeerFecha(x As Variant, f As Date) As Boolean
    If VarType(x) = vbDate Then f = x: LeerFecha = True: Exit Function
    Dim s As String: s = Trim(CStr(x))
    If Len(s) >= 10 And Mid(s, 5, 1) = "-" And Mid(s, 8, 1) = "-" Then   ' aaaa-mm-dd ...
        On Error GoTo NoEs
        f = DateSerial(CInt(Left(s, 4)), CInt(Mid(s, 6, 2)), CInt(Mid(s, 9, 2)))
        LeerFecha = True
    End If
NoEs:
End Function

Private Sub Sumar(d As Object, clave As String)
    If d.Exists(clave) Then d(clave) = d(clave) + 1 Else d.Add clave, 1
End Sub

Private Function Recortar(a() As Variant, n As Long) As Variant
    Dim b() As Variant, r As Long, c As Long
    ReDim b(1 To n, 1 To UBound(a, 2))
    For r = 1 To n
        For c = 1 To UBound(a, 2): b(r, c) = a(r, c): Next c
    Next r
    Recortar = b
End Function

' "QRO-GTO" a partir de los estados de los proyectos (últimas 3 letras), del más al menos frecuente
Private Function NombreDeEstados(estados As Object) As String
    Dim usados As Object: Set usados = CreateObject("Scripting.Dictionary")
    Dim s As String, k As Variant, mejor As String, n As Long, j As Long
    For j = 1 To estados.Count
        mejor = "": n = -1
        For Each k In estados.Keys
            If Not usados.Exists(k) And estados(k) > n Then mejor = k: n = estados(k)
        Next k
        usados.Add mejor, True
        If Len(s) + Len(mejor) + 1 > 25 Then Exit For
        s = s & IIf(s = "", "", "-") & mejor
    Next j
    If s = "" Then s = "SIN PROYECTO"
    NombreDeEstados = s
End Function

Private Function NombreLibre(wb As Workbook, ByVal nombre As String) As String
    Dim prueba As String, n As Long, ws As Worksheet, existe As Boolean
    nombre = Left(nombre, 25): prueba = nombre: n = 1
    Do
        existe = False
        For Each ws In wb.Worksheets
            If UCase(ws.Name) = UCase(prueba) Then existe = True: Exit For
        Next ws
        If Not existe Then Exit Do
        n = n + 1: prueba = nombre & " (" & n & ")"
    Loop
    NombreLibre = prueba
End Function

Private Sub EscribirEncabezados(ws As Worksheet, extras() As String)
    Dim c As Long, k As Long
    k = 0
    For c = 1 To nHdr
        k = k + 1: ws.Cells(1, k).Value = hdr(c)
        If c = cLote Then k = k + 1: ws.Cells(1, k).Value = "TIPO DE LOTE"
        If c = cSup Then k = k + 1: ws.Cells(1, k).Value = "SUPERFICIE M2"
    Next c
    For c = 0 To UBound(extras): ws.Cells(1, k + 1 + c).Value = extras(c): Next c
End Sub

Private Sub DarFormato(ws As Worksheet)
    With ws
        .Rows(1).Font.Bold = True
        .Rows(1).Interior.Color = RGB(255, 242, 0)
        If .UsedRange.Rows.Count > 1 Then .Range("A1").CurrentRegion.AutoFilter
        .Activate
        ActiveWindow.FreezePanes = False
        .Range("A2").Select
        ActiveWindow.FreezePanes = True
        .Range("A1").CurrentRegion.Columns.AutoFit
        Dim col As Range
        For Each col In .UsedRange.Columns
            If col.ColumnWidth > 45 Then col.ColumnWidth = 45
        Next col
        .Range("A1").Select
    End With
End Sub

Private Sub EscribirResumen(ws As Worksheet, porArchivo As Collection, leidas As Long, dup As Long, nExc As Long, _
                            nRev As Long, nTk As Long, cuenta As Object, motivos As Object)
    Dim r As Long, t As Variant, e As Variant, k As Variant, p() As String, fila As Variant, j As Long

    ' 1. Totales
    Dim etiquetas As Variant, valores As Variant
    etiquetas = Array("Dato", "Fecha de generación", "Archivos leídos", "Filas leídas", "Duplicados quitados", _
                      "Lotes excluidos por estatus", "Lotes revisados", "Lotes para ticket")
    valores = Array("Valor", Format(Now, "dd/mm/yyyy hh:mm"), porArchivo.Count, leidas, dup, nExc, nRev, nTk)
    For r = 0 To UBound(etiquetas)
        ws.Cells(r + 1, 1).Value = etiquetas(r): ws.Cells(r + 1, 2).Value = valores(r)
    Next r
    ws.Range("A1:B1").Font.Bold = True

    ' 2. Por archivo
    r = UBound(etiquetas) + 4
    ws.Cells(r, 1).Resize(1, 8).Value = Array("ARCHIVO", "HOJA", "FILAS", "DUPLICADAS", "LOTES", "EXCLUIDOS", "REVISADOS", "PARA TICKET")
    ws.Rows(r).Font.Bold = True
    For Each fila In porArchivo
        r = r + 1
        For j = 0 To 7: ws.Cells(r, j + 1).Value = fila(j): Next j
    Next fila

    ' 3. Por tipo de lote
    Dim tipos As Variant, ests As Variant
    tipos = Array("CASAS", "COMERCIALES", "HABITACIONALES")
    ests = Array("CORRECTO", "OK", "SUBIR TICKET", "REVISAR")
    r = r + 3
    ws.Cells(r, 1).Value = "TIPO DE LOTE"
    For e = 0 To UBound(ests): ws.Cells(r, e + 2).Value = ests(e): Next e
    ws.Cells(r, UBound(ests) + 3).Value = "TOTAL"
    ws.Rows(r).Font.Bold = True
    For t = 0 To UBound(tipos)
        r = r + 1: ws.Cells(r, 1).Value = tipos(t)
        For e = 0 To UBound(ests)
            k = tipos(t) & "|" & ests(e)
            ws.Cells(r, e + 2).Value = IIf(cuenta.Exists(k), cuenta(k), 0)
        Next e
        ws.Cells(r, UBound(ests) + 3).FormulaR1C1 = "=SUM(RC2:RC[-1])"
    Next t
    r = r + 1: ws.Cells(r, 1).Value = "TOTAL": ws.Rows(r).Font.Bold = True
    For e = 0 To UBound(ests) + 1
        ws.Cells(r, e + 2).FormulaR1C1 = "=SUM(R[-3]C:R[-1]C)"
    Next e

    ' 4. Por motivo
    r = r + 3
    ws.Cells(r, 1).Resize(1, 3).Value = Array("ESTATUS REVISIÓN", "COMENTARIOS", "LOTES")
    ws.Rows(r).Font.Bold = True
    Dim ini As Long: ini = r + 1
    For Each k In motivos.Keys
        r = r + 1: p = Split(k, "|")
        ws.Cells(r, 1).Value = p(0): ws.Cells(r, 2).Value = p(1): ws.Cells(r, 3).Value = motivos(k)
    Next k
    If r > ini Then ws.Range(ws.Cells(ini, 1), ws.Cells(r, 3)).Sort Key1:=ws.Cells(ini, 1), Key2:=ws.Cells(ini, 2), Header:=xlNo
    ws.Calculate
    ws.Columns("A:H").AutoFit
End Sub

Private Sub EscribirTicket(ruta As String, nTk As Long, hoy As String)
    Dim n As Integer: n = FreeFile
    Open ruta For Output As #n
    Print #n, "Asunto: SOLICITUD DE MSI EN INVENTARIO"
    Print #n, "Departamento: CONTRALORÍA | Tipo de solicitud: Atención de Soporte | Tipo de petición: Solicitud | Categoría: Otros (SOLICITUD DE MSI EN INVENTARIO)"
    Print #n, ""
    Print #n, "Hola, buen día."
    Print #n, ""
    Print #n, "Solicito su apoyo para actualizar los MSI en inventario del sistema CRM, los MSI, tanto MSI y de respaldo."
    Print #n, "Se adjunta el archivo ""Solicitud de MSI " & hoy & ".xlsx"" con " & nTk & " lotes."
    Print #n, ""
    Print #n, "SOLICITUD DE TICKET"
    Print #n, "LINK: https://maderascrm.gphsis.com/asesor/registrosLoteVentasAsesor"
    Print #n, "NOMBRE DE USUARIO: "
    Print #n, "PUESTO: "
    Print #n, "FECHA Y HORA: " & Format(Now, "dd/mm/yyyy hh:mm AM/PM")
    Print #n, "NOMBRE DEL SISTEMA: INTERNOMEX"
    Print #n, "ID LOTE: varios"
    Print #n, "LOTE EN SISTEMA: varios"
    Close #n
End Sub
