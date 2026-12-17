Attribute VB_Name = "Asignacion"
'==========================================================================
' Asignación diaria de folios de Contraloría.
' Escribe en hojas con las MISMAS columnas que el archivo
' "Asignación Folios PV": ASIGNACION DIARIA (A:AQ) y CONCENTRADO MENSUAL (A:AS).
'
' Regla: el folio va con quien ya lo trabajó; si nadie lo ha trabajado, con
' quien está trabajando hoy.
'   1) El folio ya está en CONCENTRADO MENSUAL o en la Memoria Kardex
'   2) En el historial de observaciones del folio aparece una especialista
'   3) Otro folio del mismo lote ya está en CONCENTRADO MENSUAL
'   4) Nuevo: se asigna a quien trabaja (si son varias, se reparten parejo,
'      empezando por los de mayor prioridad)
' El motivo de cada asignación queda como nota en la celda de ASIGNACIÓN.
'==========================================================================
Option Explicit

Private Const CELDA_QUIEN As String = "C1"      '¿Quién trabaja hoy? (fila 1 de ASIGNACION DIARIA)
Private Const CELDA_RESULT As String = "K1"     'resumen de la última asignación
Private Const H_ASIG As String = "ASIGNACION DIARIA"
Private Const H_CONC As String = "CONCENTRADO MENSUAL"
Private Const H_MEM As String = "Memoria Kardex"
Private Const H_ESP As String = "Especialistas"
Private Const NC_ASIG As Long = 43          'A:AQ
Private Const NC_EXP As Long = 31           'A:AE, columnas del reporte del sistema
Private Const C_ASIGNADO As Long = 41       'AO
Private Const C_ASIGNACION As Long = 42     'AP
Private Const C_FECHA_ASIG As Long = 43     'AQ en CONCENTRADO MENSUAL
Private Const NC_MEM As Long = 8

Public SinMensajes As Boolean
Public RutaPrueba As String
Public UltimoAviso As String

Private alias As Object       'nombre normalizado -> nombre corto
Private activa As Object      'nombre corto -> True/False

'--------------------------------------------------------------------------
' Botón "Asignar folios del reporte…"
'--------------------------------------------------------------------------
Public Sub AsignarFolios()
    Dim ruta As String, quien As String
    quien = Trim(CStr(ThisWorkbook.Worksheets(H_ASIG).Range(CELDA_QUIEN).Value))
    If quien = "" Then Avisar "Primero escribe en la celda C1 quién trabaja hoy.": Exit Sub
    If RutaPrueba <> "" Then
        ruta = RutaPrueba
    Else
        ruta = ElegirArchivo("Elige el reporte exportado del sistema (folios en curso)")
        If ruta = "" Then Exit Sub
    End If
    Asignar ruta, quien
End Sub

Private Sub Asignar(ruta As String, quien As String)
    Dim d As Variant, nF As Long, nc As Long, col As Object, r As Long, c As Long, k As Long
    Dim inicios() As Long, nFol As Long, filaFin As Long, i As Long, n As Long
    Dim out() As Variant, porFolio As Object, porLote As Object, fila As Variant
    Dim folio As String, lote As String, estatus As String, just As String, persona As String
    Dim motivos() As String, fVobo As Date, fEnt As Date, horas As Double, prio As String
    Dim ws As Worksheet, corte As Date, cuenta As Object, resumen As String, key As Variant
    Dim usr As String, p As String, equipo() As String, nEq As Long, vistos As Object
    Dim nuevos() As Long, nNue As Long, j As Long, t As Long, mejor As Long, previo As String
    Dim enc As Variant

    On Error GoTo Fallo
    Application.ScreenUpdating = False
    Application.StatusBar = "Leyendo reporte..."
    CargarEspecialistas
    'una o varias personas separadas por coma
    For Each fila In Split(quien, ",")
        p = NombreCorto(CStr(fila))
        If p = "" And Trim(CStr(fila)) <> "" Then Err.Raise vbObjectError + 5, , "'" & Trim(CStr(fila)) & "' no está en la hoja Especialistas."
        If p <> "" Then nEq = nEq + 1: ReDim Preserve equipo(1 To nEq): equipo(nEq) = p
    Next fila
    If nEq = 0 Then Err.Raise vbObjectError + 6, , "Escribe en la celda C1 quién trabaja hoy."
    corte = Now

    d = LeerPrimeraHoja(ruta, nF, nc)
    For r = 1 To nF
        If Trim(Txt(d(r, 1))) = "#" Then Exit For
    Next r
    If r > nF Then Err.Raise vbObjectError + 1, , "El archivo no parece el reporte del sistema (no encuentro la columna #)."
    Set col = CreateObject("Scripting.Dictionary")
    col.CompareMode = 1
    For c = 1 To nc
        If Trim(Txt(d(r, c))) <> "" Then
            If Not col.Exists(Clave(Txt(d(r, c)))) Then col(Clave(Txt(d(r, c)))) = c
        End If
    Next c
    If Not col.Exists("ESTATUS") Or Not col.Exists("LOTE") Then _
        Err.Raise vbObjectError + 2, , "No encuentro las columnas ESTATUS y LOTE en el reporte."

    ReDim inicios(1 To nF)
    For k = r + 1 To nF
        If Not IsEmpty(d(k, 1)) Then
            If IsNumeric(d(k, 1)) Then nFol = nFol + 1: inicios(nFol) = k
        End If
    Next k
    If nFol = 0 Then Err.Raise vbObjectError + 3, , "El reporte no tiene folios."

    'encabezados de su hoja (fila 2), para tomar cada columna del reporte por nombre
    Set ws = ThisWorkbook.Worksheets(H_ASIG)
    enc = ws.Range(ws.Cells(2, 1), ws.Cells(2, NC_EXP)).Value

    CargarMemoria porFolio, porLote
    ReDim out(1 To nFol, 1 To NC_ASIG)
    ReDim motivos(1 To nFol)
    ReDim nuevos(1 To nFol)
    Set cuenta = CreateObject("Scripting.Dictionary")
    Set vistos = CreateObject("Scripting.Dictionary")

    For i = 1 To nFol
        r = inicios(i)
        If i < nFol Then filaFin = inicios(i + 1) - 1 Else filaFin = nF
        estatus = CStr(Vc(d, r, col, "ESTATUS"))
        folio = Txt(d(r, 1))
        If InStr(Clave(estatus), "CONTRALORIA") > 0 And Not vistos.Exists(folio) Then
            vistos(folio) = True
            n = n + 1
            lote = Trim(Txt(Vc(d, r, col, "LOTE")))
            just = Txt(Vc(d, r, col, "JUSTIFICACION"))
            fVobo = AFecha(Vc(d, r, col, "FECHA VOBO"))
            fEnt = AFecha(Vc(d, r, col, "F ENTREGA PV"))

            'A:AE tal cual vienen del reporte
            For c = 1 To NC_EXP
                out(n, c) = Vc(d, r, col, Clave(CStr(enc(1, c))))
                'el texto se queda como texto (Excel no lo convierte en número o fecha)
                If VarType(out(n, c)) = vbString Then
                    If out(n, c) <> "" Then out(n, c) = "'" & out(n, c)
                End If
            Next c

            'regla de asignación
            persona = "": previo = ""
            If porFolio.Exists(folio) Then
                p = porFolio(folio)(0): previo = p
                If EstaActiva(p) Then persona = p: motivos(n) = "Ya lo trabajó (" & porFolio(folio)(1) & ")"
            End If
            If persona = "" Then
                For k = filaFin To r + 1 Step -1     'del más reciente al más antiguo
                    If Trim(Txt(d(k, 4))) <> "" Then
                        usr = NombreCorto(Txt(d(k, 4)))
                        If usr <> "" And EstaActiva(usr) Then persona = usr: motivos(n) = "Aparece en el historial de observaciones del folio": Exit For
                    End If
                Next k
            End If
            If persona = "" And lote <> "" Then
                If porLote.Exists(Clave(lote)) Then
                    p = porLote(Clave(lote))(0)
                    If EstaActiva(p) Then persona = p: motivos(n) = "Mismo lote que el folio " & porLote(Clave(lote))(1)
                End If
            End If
            If persona = "" Then nNue = nNue + 1: nuevos(nNue) = n

            'AJ:AP, mismas columnas que su archivo
            horas = HorasHabiles(fVobo, corte)
            prio = Prioridad(just)
            If fVobo > 0 Then out(n, 36) = HorasTexto(horas): out(n, 37) = Int(horas)   'AJ, AK
            If fEnt > 0 Then out(n, 38) = IIf(fEnt <= corte, "VENCIDO", "NORMAL")      'AL
            out(n, 39) = prio                                                         'AM AREA
            out(n, 40) = Urgencia(prio, horas)                                         'AN ESTATUS
            If previo <> "" Then out(n, C_ASIGNADO) = previo Else out(n, C_ASIGNADO) = CVErr(xlErrNA)
            out(n, C_ASIGNACION) = persona
            If persona <> "" Then cuenta(persona) = cuenta(persona) + 1
        End If
    Next i
    If n = 0 Then Err.Raise vbObjectError + 4, , "El reporte no tiene folios en Vo.Bo. Contraloría."

    'folios nuevos: ordenar por prioridad y horas, y repartir a quien lleve menos
    For i = 1 To nNue - 1
        For j = i + 1 To nNue
            If out(nuevos(j), 39) < out(nuevos(i), 39) Or _
               (out(nuevos(j), 39) = out(nuevos(i), 39) And Val(out(nuevos(j), 37)) > Val(out(nuevos(i), 37))) Then
                t = nuevos(i): nuevos(i) = nuevos(j): nuevos(j) = t
            End If
        Next j
    Next i
    For i = 1 To nNue
        mejor = 1
        For j = 2 To nEq
            If cuenta(equipo(j)) < cuenta(equipo(mejor)) Then mejor = j
        Next j
        out(nuevos(i), C_ASIGNACION) = equipo(mejor)
        motivos(nuevos(i)) = IIf(nEq = 1, "Nuevo: a quien trabaja hoy", "Nuevo: reparto entre quienes trabajan hoy")
        cuenta(equipo(mejor)) = cuenta(equipo(mejor)) + 1
    Next i

    'escribir en ASIGNACION DIARIA (fila 1 = corte, fila 2 = encabezados, datos desde la 3)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.ClearComments
    ws.Range(ws.Cells(3, 1), ws.Cells(ws.Rows.Count, NC_ASIG)).Clear
    ws.Range("H1").Formula = "=NOW()"
    ws.Range("H1").NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Cells(3, 1).Resize(n, NC_ASIG).Value = SubMatriz(out, n, NC_ASIG)
    'AJ:AO con fórmulas, como su archivo (AK y AL corregidas). AP (ASIGNACIÓN) queda como valor.
    With ws
        .Range("AJ3:AJ" & (2 + n)).Formula = "=HorasLaboralesTexto(X3,$H$1)"
        .Range("AK3:AK" & (2 + n)).Formula = "=IF(X3="""","""",HorasLaborales(X3,$H$1))"
        .Range("AL3:AL" & (2 + n)).Formula = "=IF(H3="""","""",IF(IFERROR(DATEVALUE(H3),H3)<=$H$1,""VENCIDO"",""NORMAL""))"
        .Range("AM3:AM" & (2 + n)).Formula = "=IF(ISNUMBER(SEARCH(""CASAS"", J3)), ""1. CASAS PREMIUM"", IF(ISNUMBER(SEARCH(""REESTRUCTURA"", J3)), ""2. UPGRADE"", IF(ISNUMBER(SEARCH(""UPGRADE"", J3)), ""2. UPGRADE"", IF(ISNUMBER(SEARCH(""URGENTE"", J3)), ""3. URGENTE"", ""4. NORMAL""))))"
        .Range("AN3:AN" & (2 + n)).Formula = "=IF(OR($AM3=""1. CASAS PREMIUM"", $AM3=""2. UPGRADE""),IF($AK3>= 5, ""URGENTE VENCIDO"", ""URGENTE""),IF($AK3 >= 8, ""URGENTE"", ""NORMAL""))"
        .Range("AO3:AO" & (2 + n)).Formula = "=VLOOKUP(A3,'CONCENTRADO MENSUAL'!$A$3:$AP$1048576,42,FALSE)"
    End With
    DarFormatoDatos ws, n, NC_ASIG
    For i = 1 To n
        If motivos(i) <> "" Then ws.Cells(2 + i, C_ASIGNACION).AddComment motivos(i)
    Next i
    ws.Range(ws.Cells(2, 1), ws.Cells(2 + n, NC_ASIG)).AutoFilter

    For Each key In cuenta.Keys
        resumen = resumen & IIf(resumen = "", "", "   ") & key & ": " & cuenta(key)
    Next key
    ws.Range(CELDA_RESULT).Value = n & " folios (" & Mid(ruta, InStrRev(ruta, "\") + 1) & ")   |   " & resumen
    Application.StatusBar = False
    Application.ScreenUpdating = True
    ws.Activate
    Avisar n & " folios asignados en ASIGNACION DIARIA." & vbLf & resumen & vbLf & vbLf & _
           "Revisa la columna ASIGNACIÓN (el motivo está en la nota de cada celda; puedes cambiar nombres a mano) " & _
           "y luego da clic en 'Guardar en CONCENTRADO MENSUAL'."
    Exit Sub
Fallo:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Avisar "No se pudo asignar: " & Err.Description
End Sub

'--------------------------------------------------------------------------
' Botón "Guardar en CONCENTRADO MENSUAL": pasa las filas del día como valores
' (A:AP) y pone la FECHA DE ASIGNACIÓN (AQ). Si el folio ya estaba, solo
' actualiza ASIGNACIÓN cuando cambió.
'--------------------------------------------------------------------------
Public Sub GuardarAsignacion()
    Dim ws As Worksheet, wc As Worksheet, ult As Long, r As Long, folio As String
    Dim idx As Object, ultC As Long, nuevos As Long, cambios As Long, fila As Long, hoy As Date
    Set ws = ThisWorkbook.Worksheets(H_ASIG)
    Set wc = ThisWorkbook.Worksheets(H_CONC)
    ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ult < 3 Then Avisar "No hay asignación que guardar.": Exit Sub
    hoy = Now
    Set idx = CreateObject("Scripting.Dictionary")
    ultC = wc.Cells(wc.Rows.Count, 1).End(xlUp).Row
    For r = 3 To ultC
        idx(CStr(wc.Cells(r, 1).Value)) = r
    Next r
    Application.ScreenUpdating = False
    If wc.AutoFilterMode Then wc.AutoFilter.ShowAllData
    For r = 3 To ult
        folio = CStr(ws.Cells(r, 1).Value)
        If folio <> "" And Trim(CStr(ws.Cells(r, C_ASIGNACION).Value)) <> "" Then
            If idx.Exists(folio) Then
                fila = idx(folio)
                If UCase(Trim(CStr(wc.Cells(fila, C_ASIGNACION).Value))) <> UCase(Trim(CStr(ws.Cells(r, C_ASIGNACION).Value))) Then
                    wc.Cells(fila, C_ASIGNACION).Value = ws.Cells(r, C_ASIGNACION).Value
                    cambios = cambios + 1
                End If
            Else
                ultC = ultC + 1: fila = ultC: idx(folio) = fila: nuevos = nuevos + 1
                wc.Range(wc.Cells(fila, 1), wc.Cells(fila, C_ASIGNACION)).Value = _
                    ws.Range(ws.Cells(r, 1), ws.Cells(r, C_ASIGNACION)).Value
                wc.Cells(fila, C_FECHA_ASIG).Value = hoy
                wc.Cells(fila, C_FECHA_ASIG).NumberFormat = "dd/mm/yyyy hh:mm"
            End If
        End If
    Next r
    DarFormatoDatos wc, ultC - 2, 45
    Application.ScreenUpdating = True
    Avisar "CONCENTRADO MENSUAL actualizado: " & nuevos & " folios nuevos, " & cambios & " con cambio de persona."
End Sub

'--------------------------------------------------------------------------
' Botón "Actualizar desde Kardex…": toma folio, lote y responsable de
' Contraloría del Kardex descargado (no modifica el Kardex).
'--------------------------------------------------------------------------
Public Sub ActualizarDesdeKardex()
    Dim ruta As String
    If RutaPrueba <> "" Then
        ruta = RutaPrueba
    Else
        ruta = ElegirArchivo("Elige el Kardex descargado de Drive (.xlsx)")
        If ruta = "" Then Exit Sub
    End If
    CargarKardex ruta
End Sub

Private Sub CargarKardex(ruta As String)
    Dim wb As Workbook, sh As String, ws As Worksheet, d As Variant, nF As Long, nc As Long
    Dim c As Long, r As Long, cF As Long, cL As Long, cN As Long, cR As Long, cT As Long, cZ As Long
    Dim wc As Worksheet, idx As Object, ultC As Long, folio As String, resp As String
    Dim nuevos As Long, out() As Variant, n As Long, h As String, r0 As Long, nom As String
    Dim leidas As String

    On Error GoTo Fallo
    Application.ScreenUpdating = False
    Application.StatusBar = "Abriendo Kardex (puede tardar un minuto)..."
    CargarEspecialistas
    Set wc = ThisWorkbook.Worksheets(H_MEM)
    Set idx = CreateObject("Scripting.Dictionary")
    ultC = wc.Cells(wc.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ultC
        idx(CStr(wc.Cells(r, 1).Value)) = r
    Next r

    Set wb = Workbooks.Open(Filename:=ruta, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    'pestañas de cancelaciones y devoluciones (no "DEV EN CURSO" ni las demás)
    For Each ws In wb.Worksheets
        nom = Clave(ws.Name)
        If (InStr(nom, "CANCELACION") > 0 Or InStr(nom, "DEVOLUCION") > 0) And InStr(nom, "CURSO") = 0 Then
            sh = ws.Name
            Application.StatusBar = "Leyendo " & sh & "..."
            nF = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            nc = 30
            If nF < 3 Then nF = 3
            d = ws.Range(ws.Cells(1, 1), ws.Cells(nF, nc)).Value2
            'fila de encabezados: la que dice FOLIO en la columna A (primeras 10 filas)
            r0 = 0
            For r = 1 To 10
                If Clave(Txt(d(r, 1))) = "FOLIO" Then r0 = r: Exit For
            Next r
            cF = 0: cL = 0: cN = 0: cR = 0: cT = 0: cZ = 0
            If r0 > 0 Then
            For c = 1 To nc
                h = Clave(Txt(d(r0, c)))
                If h = "FOLIO" And cF = 0 Then cF = c
                If InStr(h, "LOTE DE SISTEMA") = 1 And cL = 0 Then cL = c
                If InStr(h, "NOMBRE DE") = 1 And cN = 0 Then cN = c
                If InStr(h, "TITULO CORRECTO") = 1 And cT = 0 Then cT = c
                If InStr(h, "FECHA GENERACION") = 1 And cZ = 0 Then cZ = c
                If InStr(h, "RESPONSABLE") = 1 And cR = 0 Then cR = c
            Next c
            End If
            If cF > 0 And cR > 0 Then
                leidas = leidas & IIf(leidas = "", "", ", ") & sh
                ReDim out(1 To nF, 1 To NC_MEM)
                n = 0
                For r = r0 + 1 To nF
                    folio = Trim(Txt(d(r, cF)))
                    resp = Trim(Txt(d(r, cR)))
                    If folio <> "" And IsNumeric(folio) And resp <> "" Then
                        If Not idx.Exists(folio) Then
                            n = n + 1
                            out(n, 1) = CDbl(folio)
                            If cL > 0 Then out(n, 2) = Txt(d(r, cL))
                            If cN > 0 Then out(n, 3) = Txt(d(r, cN))
                            If cT > 0 Then out(n, 4) = Txt(d(r, cT))
                            out(n, 5) = NombreCortoO(resp)
                            If cZ > 0 Then If AFecha(d(r, cZ)) > 0 Then out(n, 6) = AFecha(d(r, cZ))
                            out(n, 7) = "KARDEX " & sh
                            idx(folio) = -1
                        End If
                    End If
                Next r
                If n > 0 Then
                    wc.Cells(ultC + 1, 1).Resize(n, NC_MEM).Value = SubMatriz(out, n, NC_MEM)
                    wc.Cells(ultC + 1, 6).Resize(n).NumberFormat = "dd/mm/yyyy hh:mm"
                    ultC = ultC + n: nuevos = nuevos + n
                End If
            End If
        End If
    Next ws
    wb.Close False: Set wb = Nothing
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If leidas = "" Then
        Avisar "No encontré en ese archivo las pestañas del Kardex." & vbLf & _
               "Necesito pestañas cuyo nombre diga CANCELACIONES o DEVOLUCIONES, con una fila de encabezados que " & _
               "empiece con FOLIO y una columna de Responsable. Si el Kardex está en Google, descárgalo como Excel (.xlsx)."
    Else
        Avisar "Leí " & leidas & ". Se agregaron " & nuevos & " folios a la Memoria Kardex (los que ya estaban no se tocaron)."
    End If
    Exit Sub
Fallo:
    If Not wb Is Nothing Then wb.Close False
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Avisar "No se pudo leer el Kardex: " & Err.Description
End Sub

'--------------------------------------------------------------------------
' Reglas de prioridad y urgencia (las del archivo de asignación, corregidas)
'--------------------------------------------------------------------------
Private Function Prioridad(just As String) As String
    Dim s As String: s = Clave(just)
    If InStr(s, "CASAS") > 0 Then
        Prioridad = "1. CASAS PREMIUM"
    ElseIf InStr(s, "REESTRUCTURA") > 0 Or InStr(s, "UPGRADE") > 0 Then
        Prioridad = "2. UPGRADE"
    ElseIf InStr(s, "URGENTE") > 0 Then
        Prioridad = "3. URGENTE"
    Else
        Prioridad = "4. NORMAL"
    End If
End Function

Private Function Urgencia(prio As String, horas As Double) As String
    If Left(prio, 1) = "1" Or Left(prio, 1) = "2" Then
        Urgencia = IIf(horas >= 5, "URGENTE VENCIDO", "URGENTE")
    Else
        Urgencia = IIf(horas >= 8, "URGENTE", "NORMAL")
    End If
End Function

' Horas hábiles (lunes a viernes, 8:00 a 18:00) entre dos fechas
Public Function HorasHabiles(ByVal d1 As Date, ByVal d2 As Date) As Double
    Dim dia As Date, a As Date, b As Date, tot As Double
    If d1 <= 0 Or d2 <= d1 Then Exit Function
    For dia = Int(d1) To Int(d2)
        If Weekday(dia, vbMonday) <= 5 Then
            a = dia + TimeSerial(8, 0, 0): b = dia + TimeSerial(18, 0, 0)
            If d1 > a Then a = d1
            If d2 < b Then b = d2
            If b > a Then tot = tot + (b - a) * 24
        End If
    Next dia
    HorasHabiles = tot
End Function

'--------------------------------------------------------------------------
' Especialistas y memoria
'--------------------------------------------------------------------------
Private Sub CargarEspecialistas()
    Dim ws As Worksheet, r As Long, corto As String, partes As Variant, p As Variant
    Set alias = CreateObject("Scripting.Dictionary")
    Set activa = CreateObject("Scripting.Dictionary")
    Set ws = ThisWorkbook.Worksheets(H_ESP)
    r = 2
    Do While Trim(CStr(ws.Cells(r, 1).Value)) <> ""
        corto = UCase(Trim(CStr(ws.Cells(r, 1).Value)))
        alias(Clave(corto)) = corto
        If Trim(CStr(ws.Cells(r, 2).Value)) <> "" Then alias(Clave(CStr(ws.Cells(r, 2).Value))) = corto
        partes = Split(CStr(ws.Cells(r, 3).Value), ",")
        For Each p In partes
            If Trim(CStr(p)) <> "" Then alias(Clave(CStr(p))) = corto
        Next p
        activa(corto) = (Clave(CStr(ws.Cells(r, 4).Value)) <> "NO")
        r = r + 1
    Loop
End Sub

' Nombre corto de una especialista ("" si no es especialista)
Private Function NombreCorto(nombre As String) As String
    Dim k As String: k = Clave(Replace(nombre, Chr(160), " "))
    Do While InStr(k, "  ") > 0: k = Replace(k, "  ", " "): Loop
    If alias.Exists(k) Then NombreCorto = alias(k)
End Function

' Igual, pero si no la conoce devuelve el nombre tal cual (en mayúsculas)
Private Function NombreCortoO(nombre As String) As String
    NombreCortoO = NombreCorto(nombre)
    If NombreCortoO = "" Then NombreCortoO = UCase(Trim(nombre))
End Function

Private Function EstaActiva(corto As String) As Boolean
    If activa.Exists(corto) Then EstaActiva = activa(corto)
End Function

' Memoria de quién trabajó cada folio:
'   primero la hoja Memoria Kardex, después CONCENTRADO MENSUAL (esta manda).
'   La regla de "mismo lote" usa CONCENTRADO MENSUAL y los folios de meses cerrados de los
'   últimos 45 días (el Kardex es historia vieja).
Private Sub CargarMemoria(porFolio As Object, porLote As Object)
    Dim wm As Worksheet, wc As Worksheet, ult As Long, d As Variant, r As Long
    Dim p As String, f As String, l As String
    Set porFolio = CreateObject("Scripting.Dictionary")
    Set porLote = CreateObject("Scripting.Dictionary")

    Set wm = ThisWorkbook.Worksheets(H_MEM)
    ult = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    If ult >= 2 Then
        d = wm.Range(wm.Cells(1, 1), wm.Cells(ult, NC_MEM)).Value2
        For r = 2 To ult
            f = Trim(Txt(d(r, 1)))
            p = NombreCortoO(Txt(d(r, 5)))
            If f <> "" And p <> "" Then
                If Left(Clave(Txt(d(r, 7))), 11) = "CONCENTRADO" Then
                    'folio de un mes cerrado: cuenta como "ya lo trabajó" y, si es reciente, para "mismo lote"
                    porFolio(f) = Array(p, Txt(d(r, 7)))
                    l = Clave(Txt(d(r, 2)))
                    If l <> "" And IsNumeric(d(r, 6)) And Not IsEmpty(d(r, 6)) Then
                        If CDbl(d(r, 6)) >= CDbl(Date) - 45 Then porLote(l) = Array(p, f)
                    End If
                Else
                    porFolio(f) = Array(p, "Kardex")
                End If
            End If
        Next r
    End If

    Set wc = ThisWorkbook.Worksheets(H_CONC)
    ult = wc.Cells(wc.Rows.Count, 1).End(xlUp).Row
    If ult >= 3 Then
        d = wc.Range(wc.Cells(1, 1), wc.Cells(ult, C_ASIGNACION)).Value2
        For r = 3 To ult
            f = Trim(Txt(d(r, 1)))
            p = NombreCortoO(Txt(d(r, C_ASIGNACION)))
            l = Clave(Txt(d(r, 4)))
            If f <> "" And p <> "" Then
                porFolio(f) = Array(p, "CONCENTRADO MENSUAL")
                If l <> "" Then porLote(l) = Array(p, f)
            End If
        Next r
    End If
End Sub

' Presentación de las filas de datos (desde la fila 3): no cambia valores ni columnas
Private Sub DarFormatoDatos(ws As Worksheet, n As Long, nc As Long)
    Dim rg As Range, fc As FormatCondition
    If n < 1 Then Exit Sub
    Set rg = ws.Range(ws.Cells(3, 1), ws.Cells(2 + n, nc))
    rg.Font.Name = "Calibri": rg.Font.Size = 10
    rg.WrapText = False
    rg.VerticalAlignment = xlCenter
    ws.Rows("3:" & (2 + n)).RowHeight = 16
    With rg.Borders
        .LineStyle = xlContinuous: .Weight = xlHairline: .color = RGB(208, 215, 229)
    End With
    'columnas que calcula la macro centradas, ASIGNACIÓN resaltada
    ws.Range(ws.Cells(3, 37), ws.Cells(2 + n, 40)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(3, C_ASIGNADO), ws.Cells(2 + n, C_ASIGNACION)).HorizontalAlignment = xlCenter
    With ws.Range(ws.Cells(3, C_ASIGNACION), ws.Cells(2 + n, C_ASIGNACION))
        .Interior.color = RGB(255, 242, 204): .Font.Bold = True: .Font.color = RGB(31, 56, 100)
    End With
    'colores: urgencia, vencido y prioridad
    rg.FormatConditions.Delete
    With ws.Range(ws.Cells(3, 40), ws.Cells(2 + n, 40)).FormatConditions
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""URGENTE VENCIDO""")
        fc.Interior.color = RGB(255, 199, 206): fc.Font.color = RGB(156, 0, 6): fc.Font.Bold = True
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""URGENTE""")
        fc.Interior.color = RGB(255, 235, 156): fc.Font.color = RGB(156, 87, 0)
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""NORMAL""")
        fc.Interior.color = RGB(198, 239, 206): fc.Font.color = RGB(0, 97, 0)
    End With
    With ws.Range(ws.Cells(3, 38), ws.Cells(2 + n, 38)).FormatConditions
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""VENCIDO""")
        fc.Font.color = RGB(192, 0, 0): fc.Font.Bold = True
    End With
    With ws.Range(ws.Cells(3, 39), ws.Cells(2 + n, 39)).FormatConditions
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""1. CASAS PREMIUM""")
        fc.Font.color = RGB(112, 48, 160): fc.Font.Bold = True
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""2. UPGRADE""")
        fc.Font.color = RGB(0, 112, 192): fc.Font.Bold = True
        Set fc = .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""3. URGENTE""")
        fc.Font.color = RGB(197, 90, 17): fc.Font.Bold = True
    End With
End Sub

' "270 horas, 47 minutos", como la función HorasLaboralesTexto de su archivo
Private Function HorasTexto(horas As Double) As String
    Dim mins As Long
    mins = CLng(horas * 60)
    HorasTexto = (mins \ 60) & " horas, " & (mins Mod 60) & " minutos"
End Function

'--------------------------------------------------------------------------
' Utilidades
'--------------------------------------------------------------------------
Private Function ElegirArchivo(titulo As String) As String
    With Application.FileDialog(3)
        .Title = titulo
        .Filters.Clear
        .Filters.Add "Excel o CSV", "*.xlsx;*.xls;*.xlsm;*.csv"
        .AllowMultiSelect = False
        .InitialFileName = Environ$("USERPROFILE") & "\Downloads\"
        If .Show = -1 Then ElegirArchivo = .SelectedItems(1)
    End With
End Function

Private Function LeerPrimeraHoja(ruta As String, nF As Long, nc As Long) As Variant
    Dim wbR As Workbook, wsR As Worksheet
    Set wbR = Workbooks.Open(Filename:=ruta, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set wsR = HojaDelReporte(wbR)
    If wsR Is Nothing Then
        wbR.Close False
        Err.Raise vbObjectError + 7, , "Ninguna hoja de ese archivo tiene el reporte del sistema (encabezados #, LOTE, ESTATUS...)."
    End If
    nF = wsR.UsedRange.Row + wsR.UsedRange.Rows.Count - 1
    nc = wsR.UsedRange.Column + wsR.UsedRange.Columns.Count - 1
    On Error Resume Next
    LeerPrimeraHoja = wsR.Range(wsR.Cells(1, 1), wsR.Cells(nF, nc)).Value
    If Err.Number <> 0 Then Err.Clear: LeerPrimeraHoja = wsR.Range(wsR.Cells(1, 1), wsR.Cells(nF, nc)).Value2
    On Error GoTo 0
    wbR.Close False
End Function

' Primera hoja del libro que tenga, en sus primeras 15 filas, un encabezado con # en A y una columna ESTATUS
Private Function HojaDelReporte(wb As Workbook) As Worksheet
    Dim ws As Worksheet, r As Long, c As Long
    For Each ws In wb.Worksheets
        For r = 1 To 15
            If Trim(CStr(ws.Cells(r, 1).Text)) = "#" Then
                For c = 2 To 60
                    If Clave(CStr(ws.Cells(r, c).Text)) = "ESTATUS" Then Set HojaDelReporte = ws: Exit Function
                Next c
            End If
        Next r
    Next ws
End Function

Private Function Txt(v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim(Replace(Replace(CStr(v), vbCr, " "), vbLf, " "))
End Function

Private Function SubMatriz(m As Variant, n As Long, nc As Long) As Variant
    Dim o() As Variant, i As Long, j As Long
    ReDim o(1 To n, 1 To nc)
    For i = 1 To n
        For j = 1 To nc
            o(i, j) = m(i, j)
        Next j
    Next i
    SubMatriz = o
End Function

Private Function Vc(d As Variant, r As Long, col As Object, nombre As String) As Variant
    If col.Exists(nombre) Then
        If Not IsError(d(r, col(nombre))) Then Vc = d(r, col(nombre))
    End If
End Function

Private Function AFecha(v As Variant) As Date
    Dim s As String
    On Error GoTo E
    If VarType(v) = vbDate Then AFecha = v: Exit Function
    If IsNumeric(v) And Not IsEmpty(v) Then
        If CDbl(v) > 30000 And CDbl(v) < 80000 Then AFecha = CDate(CDbl(v))
        Exit Function
    End If
    s = Trim(CStr(v))
    If Len(s) >= 10 And Mid(s, 5, 1) = "-" Then
        AFecha = DateSerial(CInt(Left(s, 4)), CInt(Mid(s, 6, 2)), CInt(Mid(s, 9, 2)))
        If Len(s) >= 19 Then AFecha = AFecha + TimeSerial(CInt(Mid(s, 12, 2)), CInt(Mid(s, 15, 2)), CInt(Mid(s, 18, 2)))
    ElseIf Len(s) >= 10 And Mid(s, 3, 1) = "/" Then
        AFecha = DateSerial(CInt(Mid(s, 7, 4)), CInt(Mid(s, 4, 2)), CInt(Left(s, 2)))
    End If
    Exit Function
E:
    AFecha = 0
End Function

Private Sub Avisar(texto As String)
    UltimoAviso = texto
    If SinMensajes Then Debug.Print texto Else MsgBox texto, vbInformation, "Asignación de folios"
End Sub

Private Function Clave(ByVal s As String) As String
    Dim a As Variant, b As Variant, i As Long
    a = Array("á", "é", "í", "ó", "ú", "ü", "ñ", "Á", "É", "Í", "Ó", "Ú", "Ü", "Ñ")
    b = Array("a", "e", "i", "o", "u", "u", "n", "A", "E", "I", "O", "U", "U", "N")
    For i = 0 To UBound(a)
        s = Replace(s, a(i), b(i))
    Next i
    Clave = UCase(Trim(s))
End Function

' Para pruebas automáticas
Public Sub PruebaAsignar(ruta As String, quien As String)
    SinMensajes = True
    CargarEspecialistas
    Asignar ruta, quien
    SinMensajes = False
End Sub

Public Sub PruebaKardex(ruta As String)
    SinMensajes = True
    CargarKardex ruta
    SinMensajes = False
End Sub

Public Function LeerAviso() As String
    LeerAviso = UltimoAviso
End Function

Public Sub PruebaGuardar()
    SinMensajes = True
    GuardarAsignacion
    SinMensajes = False
End Sub

' Al armar el libro: da formato a las filas que ya trae CONCENTRADO MENSUAL
Public Sub FormatoInicial()
    Dim wc As Worksheet, ult As Long
    Set wc = ThisWorkbook.Worksheets(H_CONC)
    ult = wc.Cells(wc.Rows.Count, 1).End(xlUp).Row
    If ult >= 3 Then DarFormatoDatos wc, ult - 2, 45
End Sub


