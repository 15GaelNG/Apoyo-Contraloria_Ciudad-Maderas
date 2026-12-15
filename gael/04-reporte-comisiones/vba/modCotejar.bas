Attribute VB_Name = "modCotejar"
Option Explicit
'==============================================================
' PASO 3 - Cotejar con el CRM
' Lee los archivos BASE_REPORTE_COMISIONES_<año>_....xlsx que baja el
' favorito "Descargas CRM" y llena ESTATUS EN CRM y RESULTADO COTEJO.
' Reglas (confirmadas con Victor):
'  - Validaciones normales y extemporaneas: debe estar PAGADO.
'  - Validaciones de Resguardos: debe estar RESGUARDO PERSONAL.
'  - Si un ID no aparece, se busca en otros años y en Historial Canceladas
'    (por eso la base trae activos + canceladas de varios años).
'  - GPH y "COMISIONES - persona" no estan en el CRM: estatus N/A.
'==============================================================

Public Sub Cotejar()
    Dim m As Long, y As Long, wsC As Worksheet, n As Long, data As Variant
    Dim carpeta As String, f As String, archivos As Collection, a As Variant
    Dim necesarias As Object, base As Object, r As Long, g As String, k As String
    Dim grupos As Variant, gi As Variant, est As String, fuente As String, esperado As String
    Dim ok As Long, noPag As Long, noEnc As Long, na As Long, canc As Long, res As String
    Dim anios As String, info As Variant, faltan As String

    If Not ValidaPeriodo(m, y) Then Exit Sub
    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    n = wsC.Cells(wsC.Rows.Count, C_ID).End(xlUp).Row - FILA_DATOS + 1
    If n < 1 Then
        Aviso "El CONCENTRADO está vacío. Primero haz el paso  2. Consolidar.", vbExclamation, "Reporte de Comisiones"
        Exit Sub
    End If

    carpeta = ExpandeRuta(Cfg("Carpeta de bases del CRM"))
    Set archivos = New Collection
    f = Dir(carpeta & "\BASE_REPORTE_COMISIONES_*.xls*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then archivos.Add f
        f = Dir()
    Loop
    If archivos.Count = 0 Then
        Aviso "No encontré archivos de la base del CRM en:" & vbCrLf & carpeta & vbCrLf & vbCrLf & _
               "1) Entra al CRM Terrenos > Comisiones > Historial." & vbCrLf & _
               "2) Da clic en el favorito  Descargas CRM  y elige  Base para Reporte de Comisiones  (año actual y los 2 anteriores)." & vbCrLf & _
               "3) Guarda los archivos BASE_REPORTE_COMISIONES_... en esa carpeta (o cambia la carpeta en CONFIGURACIÓN).", _
               vbExclamation, "Falta la base del CRM"
        Exit Sub
    End If

    On Error GoTo Falla
    Rapido True
    data = wsC.Range(wsC.Cells(FILA_DATOS, 1), wsC.Cells(FILA_DATOS + n - 1, 11)).Value

    ' 1) Llaves que necesitamos (grupo-ID)
    Set necesarias = CreateObject("Scripting.Dictionary")
    For r = 1 To n
        g = CStr(data(r, C_GRUPO))
        If g <> "N/A" And g <> "" And CStr(data(r, C_ID)) <> "N/A" Then
            For Each gi In GruposDe(g)
                necesarias(gi & "-" & Trim$(CStr(data(r, C_ID)))) = True
            Next gi
        End If
    Next r

    ' 2) Lee solo la base mas reciente de cada año (si hay varias descargas del mismo año,
    '    las viejas se ignoran), y guarda solo lo necesario
    Set archivos = UltimaPorAnio(archivos, carpeta)
    Set base = CreateObject("Scripting.Dictionary")
    For Each a In OrdenaTexto(archivos)
        Avance "leyendo base del CRM " & a & "..."
        LeeBase carpeta & "\" & a, necesarias, base
        anios = anios & IIf(Len(anios) > 0, ", ", "") & a
    Next a

    faltan = ProductosSinDatos(necesarias, base)

    ' 3) Coteja
    For r = 1 To n
        g = CStr(data(r, C_GRUPO))
        If g = "N/A" Or CStr(data(r, C_ID)) = "N/A" Then
            data(r, C_EST) = "N/A"
            data(r, C_RES) = "N/A (NO ESTÁ EN CRM)"
            na = na + 1
        Else
            est = "": fuente = ""
            For Each gi In GruposDe(g)
                k = gi & "-" & Trim$(CStr(data(r, C_ID)))
                If base.Exists(k) Then
                    info = base.Item(k)
                    est = info(0): fuente = info(1)
                    Exit For
                End If
            Next gi
            If Len(est) = 0 Then
                data(r, C_EST) = ""
                data(r, C_RES) = "NO ENCONTRADO"
                noEnc = noEnc + 1
            Else
                data(r, C_EST) = est
                If InStr(Normaliza(CStr(data(r, C_VAL))), "RESGUARDO") > 0 Then
                    esperado = "RESGUARDO PERSONAL"
                Else
                    esperado = "PAGADO"
                End If
                If Left$(Normaliza(est), Len(esperado)) = esperado Then
                    If fuente = "CANCELADAS" Then
                        res = "OK (LOTE EN CANCELADAS)": canc = canc + 1
                    Else
                        res = "OK"
                    End If
                    ok = ok + 1
                Else
                    res = "NO ESTÁ " & esperado
                    noPag = noPag + 1
                End If
                data(r, C_RES) = res
            End If
        End If
    Next r
    wsC.Range(wsC.Cells(FILA_DATOS, 1), wsC.Cells(FILA_DATOS + n - 1, 11)).Value = data
    ColoreaResultado wsC, n
    ArmaPendientes data, n
    Rapido False

    Estado 3, "OK: " & Format(ok, "#,##0") & " | No pagado: " & noPag & " | No encontrado: " & noEnc & " | N/A: " & na
    Aviso "Cotejo terminado (" & Format(n, "#,##0") & " filas):" & vbCrLf & vbCrLf & _
           "   OK: " & Format(ok, "#,##0") & IIf(canc > 0, "  (de ellos " & canc & " en lotes cancelados)", "") & vbCrLf & _
           "   Con otro estatus: " & Format(noPag, "#,##0") & vbCrLf & _
           "   No encontrados en el CRM: " & Format(noEnc, "#,##0") & vbCrLf & _
           "   N/A (GPH y comisiones por persona): " & Format(na, "#,##0") & vbCrLf & vbCrLf & _
           "Bases usadas: " & anios & vbCrLf & vbCrLf & _
           IIf(Len(faltan) > 0, "OJO: la base del CRM no trae ningún registro de: " & faltan & "." & vbCrLf & _
           "Por eso salen como NO ENCONTRADO. Vuelve a bajar la base con el favorito y revisa que no marque" & vbCrLf & _
           "'0 registros' en esos productos (puede ser permiso del usuario del CRM)." & vbCrLf & vbCrLf, "") & _
           IIf(noPag + noEnc > 0, "Revisa la hoja PENDIENTES y dales seguimiento." & vbCrLf & _
           "Si hay NO ENCONTRADOS, baja también la base de años anteriores y vuelve a cotejar." & vbCrLf & vbCrLf, "") & _
           "Siguiente:  4. Generar reporte.", IIf(Len(faltan) > 0, vbExclamation, vbInformation), "Paso 3 terminado"
    If noPag + noEnc > 0 Then IrA HOJA_PEND Else IrA HOJA_CONC
    Exit Sub
Falla:
    Rapido False
    Aviso "Ocurrió un problema al cotejar: " & Err.Description, vbCritical, "Reporte de Comisiones"
End Sub

Private Function GruposDe(ByVal g As String) As Variant
    ' "?" = producto sin grupo conocido: se busca en todos
    If g = "?" Then GruposDe = Array("P", "3", "4", "5", "6") Else GruposDe = Array(g)
End Function

Private Function UltimaPorAnio(ByVal c As Collection, ByVal carpeta As String) As Collection
    ' BASE_REPORTE_COMISIONES_<año>_<fecha>.xlsx: por cada año se queda el archivo mas reciente
    Dim d As Object, a As Variant, anio As String, k As Variant, out As New Collection
    Set d = CreateObject("Scripting.Dictionary")
    For Each a In c
        anio = Mid$(CStr(a), Len("BASE_REPORTE_COMISIONES_") + 1, 4)
        If Not d.Exists(anio) Then
            d.Add anio, CStr(a)
        ElseIf FileDateTime(carpeta & "\" & CStr(a)) > FileDateTime(carpeta & "\" & d.Item(anio)) Then
            d.Item(anio) = CStr(a)
        End If
    Next a
    For Each k In d.Keys: out.Add d.Item(k): Next k
    Set UltimaPorAnio = out
End Function

Private Function ProductosSinDatos(ByVal necesarias As Object, ByVal base As Object) As String
    ' Productos que el concentrado necesita pero de los que la base no trajo ni un registro
    Dim pedidos As Object, hallados As Object, k As Variant, g As String, txt As String
    Set pedidos = CreateObject("Scripting.Dictionary"): Set hallados = CreateObject("Scripting.Dictionary")
    For Each k In necesarias.Keys
        g = Left$(CStr(k), InStr(CStr(k), "-") - 1): pedidos(g) = True
    Next k
    For Each k In base.Keys
        g = Left$(CStr(k), InStr(CStr(k), "-") - 1): hallados(g) = True
    Next k
    For Each k In pedidos.Keys
        If Not hallados.Exists(k) Then
            Select Case CStr(k)
                Case "P": g = "Terrenos / Upgrade"
                Case "3": g = "Casas Premium"
                Case "4": g = "Seguro Maderas"
                Case "5": g = "Memorial Maderas"
                Case "6": g = "OOAM"
                Case Else: g = "grupo " & CStr(k)
            End Select
            txt = txt & IIf(Len(txt) > 0, ", ", "") & g
        End If
    Next k
    ProductosSinDatos = txt
End Function

Private Function OrdenaTexto(ByVal c As Collection) As Collection
    Dim arr() As String, i As Long, j As Long, t As String, out As New Collection
    ReDim arr(1 To c.Count)
    For i = 1 To c.Count: arr(i) = c(i): Next i
    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) < arr(i) Then t = arr(i): arr(i) = arr(j): arr(j) = t
        Next j
    Next i
    For i = 1 To UBound(arr): out.Add arr(i): Next i
    Set OrdenaTexto = out
End Function

Private Sub LeeBase(ByVal ruta As String, ByVal necesarias As Object, ByVal base As Object)
    ' Hojas "Base", "Base 2", ... Columnas: A LLAVE, B FUENTE, F ESTATUS
    Dim wb As Workbook, ws As Worksheet, ult As Long, colA As Variant, colB As Variant, colF As Variant
    Dim i As Long, k As String, actual As Variant
    Set wb = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, Notify:=False, AddToMru:=False)
    For Each ws In wb.Worksheets
        If Left$(Normaliza(ws.Name), 4) = "BASE" Then
            ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If ult >= 2 Then
                colA = ws.Range("A2:A" & ult).Value
                colB = ws.Range("B2:B" & ult).Value
                colF = ws.Range("F2:F" & ult).Value
                For i = 1 To UBound(colA, 1)
                    k = Trim$(CStr(colA(i, 1)))
                    If necesarias.Exists(k) Then
                        If base.Exists(k) Then
                            actual = base.Item(k)
                            ' Los archivos se leen del mas viejo al mas nuevo: se queda el mas reciente,
                            ' salvo que lo nuevo sea CANCELADAS y lo que ya habia sea ACTIVOS del mismo año
                            If CStr(colB(i, 1)) = "ACTIVOS" Or actual(1) = "CANCELADAS" Then
                                base.Item(k) = Array(CStr(colF(i, 1)), CStr(colB(i, 1)))
                            End If
                        Else
                            base.Add k, Array(CStr(colF(i, 1)), CStr(colB(i, 1)))
                        End If
                    End If
                Next i
            End If
        End If
    Next ws
    wb.Close SaveChanges:=False
End Sub

Private Sub ColoreaResultado(ByVal wsC As Worksheet, ByVal n As Long)
    Dim rg As Range, fc As FormatCondition
    Set rg = wsC.Range(wsC.Cells(FILA_DATOS, C_RES), wsC.Cells(FILA_DATOS + n - 1, C_RES))
    rg.FormatConditions.Delete
    Set fc = rg.FormatConditions.Add(Type:=xlTextString, String:="NO ", TextOperator:=xlBeginsWith)
    fc.Interior.Color = RGB(255, 199, 206): fc.Font.Color = RGB(156, 0, 6)
    Set fc = rg.FormatConditions.Add(Type:=xlTextString, String:="OK", TextOperator:=xlBeginsWith)
    fc.Interior.Color = RGB(198, 239, 206): fc.Font.Color = RGB(0, 97, 0)
End Sub

Private Sub ArmaPendientes(ByVal data As Variant, ByVal n As Long)
    Dim ws As Worksheet, r As Long, p As Long, out() As Variant, u As Long, j As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_PEND)
    u = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If u >= 5 Then ws.Range("A5:N" & u).Clear
    For r = 1 To n
        If Left$(CStr(data(r, C_RES)), 3) = "NO " Then p = p + 1
    Next r
    ws.Range("B2").Value = "Pendientes de " & NombreMes(MesSeleccionado()) & " " & AnioSeleccionado() & ": " & p
    If p = 0 Then Exit Sub
    ReDim out(1 To p, 1 To 9)
    p = 0
    For r = 1 To n
        If Left$(CStr(data(r, C_RES)), 3) = "NO " Then
            p = p + 1
            out(p, 1) = data(r, C_ID): out(p, 2) = data(r, C_PROY): out(p, 3) = data(r, C_COND)
            out(p, 4) = data(r, C_LOTE): out(p, 5) = data(r, C_SOL): out(p, 6) = data(r, C_PROD)
            out(p, 7) = data(r, C_VAL): out(p, 8) = data(r, C_EST): out(p, 9) = data(r, C_RES)
        End If
    Next r
    ws.Range("A5").Resize(p, 9).Value = out
    ws.Range("A5").Resize(p, 14).Font.Size = 9
    ws.Range("E5").Resize(p, 1).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
End Sub
