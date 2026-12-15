Attribute VB_Name = "modBuscar"
Option Explicit
'==============================================================
' PASO 1 - Buscar las validaciones del mes en las carpetas
' Solo toma archivos de VALIDACION del mes elegido. Manda la carpeta
' del mes (ej. 08.-AGOSTO); si el archivo no esta en una carpeta de
' mes, se usa la fecha del nombre.
'==============================================================

Private mLista As Collection     ' resultados
Private mExcluir As Variant      ' palabras que descartan un archivo
Private mMes As Long, mAnio As Long
Private mRaiz As String          ' carpeta del producto que se esta recorriendo

Public Sub BuscarValidaciones()
    Dim m As Long, y As Long
    Dim ws As Worksheet, wsC As Worksheet
    Dim fila As Long, prod As String, carpeta As String, raiz As String
    Dim incluir As String, marcado As String, grupo As String
    Dim rutaVal As String, rutaGPH As String
    Dim i As Long, item As Variant, n As Long

    If Not ValidaPeriodo(m, y) Then Exit Sub
    mMes = m: mAnio = y

    rutaVal = ExpandeRuta(Cfg("Ruta de validaciones"))
    rutaGPH = ExpandeRuta(Cfg("Ruta de GPH (mantenimiento y prediales)"))
    If Not CarpetaExiste(rutaVal) Then
        Aviso "No encuentro la carpeta de validaciones:" & vbCrLf & rutaVal & vbCrLf & vbCrLf & _
               "Revisa que tengas acceso a la red de Contraloría o corrige la ruta en CONFIGURACIÓN.", vbCritical, "Reporte de Comisiones"
        Exit Sub
    End If

    mExcluir = Split(Normaliza(Cfg("Palabras que descartan un archivo")), ",")
    Set mLista = New Collection

    On Error GoTo Falla
    Rapido True
    Set wsC = ThisWorkbook.Worksheets(HOJA_CONFIG)
    fila = wsC.Columns(1).Find(What:="PRODUCTO", LookIn:=xlValues, LookAt:=xlWhole).Row + 1
    Do While Len(Trim$(CStr(wsC.Cells(fila, 1).Value))) > 0
        prod = Trim$(CStr(wsC.Cells(fila, 1).Value))
        carpeta = Trim$(CStr(wsC.Cells(fila, 2).Value))
        incluir = Normaliza(CStr(wsC.Cells(fila, 3).Value))
        marcado = Normaliza(CStr(wsC.Cells(fila, 4).Value))
        grupo = Trim$(CStr(wsC.Cells(fila, 5).Value))
        If incluir = "SI" Then
            If Normaliza(carpeta) = "RUTA GPH" Then
                raiz = rutaGPH
            Else
                raiz = rutaVal & "\" & carpeta
            End If
            Avance "buscando en " & prod & "..."
            If CarpetaExiste(raiz) Then
                mRaiz = raiz
                RecorreCarpeta raiz, prod, (marcado = "SI"), grupo, 0
            Else
                mLista.Add Array("NO", prod, "", "(no se encontró la carpeta)", raiz, "", "Revisa la ruta en CONFIGURACIÓN", "", "", "", grupo)
            End If
        End If
        fila = fila + 1
    Loop

    MarcaDuplicados

    ' Escribe resultados
    Set ws = ThisWorkbook.Worksheets(HOJA_ARCHIVOS)
    ws.Unprotect
    ws.Range("A5:K" & Application.Max(5, ws.Cells(ws.Rows.Count, 4).End(xlUp).Row)).ClearContents
    ws.Range("B2").Value = "Validaciones encontradas para " & NombreMes(m) & " " & y
    n = 0
    For Each item In mLista
        n = n + 1
        For i = 0 To 10
            ws.Cells(4 + n, i + 1).Value = item(i)
        Next i
    Next item
    If n > 0 Then
        ws.Range("A5:K" & 4 + n).Sort Key1:=ws.Range("B5"), Order1:=xlAscending, Key2:=ws.Range("C5"), Order2:=xlAscending, Header:=xlNo
    End If
    Rapido False

    Estado 1, n & " archivos encontrados (" & ContarIncluidos() & " marcados)"
    ws.Activate
    ws.Range("A5").Select
    Aviso "Encontré " & n & " archivos de validación para " & NombreMes(m) & " " & y & "." & vbCrLf & vbCrLf & _
           "Revisa la lista: en la columna INCLUIR deja SI en los que van y NO en los que no." & vbCrLf & _
           "Lee la columna OBSERVACIÓN (posibles duplicados, productos por confirmar)." & vbCrLf & vbCrLf & _
           "Cuando esté lista, regresa a INICIO y da clic en  2. Consolidar.", vbInformation, "Paso 1 terminado"
    Exit Sub
Falla:
    Rapido False
    Aviso "Ocurrió un problema al buscar archivos: " & Err.Description, vbCritical, "Reporte de Comisiones"
End Sub

Public Function ContarIncluidos() As Long
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_ARCHIVOS)
    For r = 5 To ws.Cells(ws.Rows.Count, A_ARCHIVO).End(xlUp).Row
        If Normaliza(CStr(ws.Cells(r, A_INCLUIR).Value)) = "SI" Then n = n + 1
    Next r
    ContarIncluidos = n
End Function

Private Sub RecorreCarpeta(ByVal ruta As String, ByVal prod As String, ByVal marcado As Boolean, ByVal grupo As String, ByVal nivel As Long)
    Dim f As String, nombres As New Collection, sub_ As Variant, nm As Variant
    Dim mesA As Long, anioA As Long, nN As String, tipo As String, obs As String
    Dim mesN As Long, anioN As Long, obsFecha As String

    If nivel > 6 Then Exit Sub
    ' Archivos de esta carpeta
    f = Dir(ruta & "\*.xls*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then nombres.Add f
        f = Dir()
    Loop
    For Each nm In nombres
        nN = Normaliza(SinExtension(CStr(nm)))
        If EsArchivoValido(nN, prod) Then
            mesA = 0: anioA = 0: mesN = 0: anioN = 0: obsFecha = ""
            FechaDeTexto nN, mesN, anioN
            FechaDeCarpeta ruta, mesA, anioA
            If mesA > 0 Then
                ' Manda la carpeta del mes
                If anioA = 0 Then anioA = anioN
                If mesN > 0 And (mesN <> mesA Or (anioN > 0 And anioN <> anioA)) Then
                    obsFecha = "El nombre trae otra fecha, pero está en la carpeta " & UltimaCarpeta(ruta) & "; se tomó el mes de la carpeta."
                End If
            Else
                ' No esta en carpeta de mes: se usa la fecha del nombre
                mesA = mesN: anioA = anioN
                If mesA = 0 Or anioA = 0 Then FechaDeRuta ruta, mesA, anioA
            End If
            If mesA = mMes And anioA = mAnio Then
                tipo = "CONCENTRADO"
                If Normaliza(prod) = "GPH MANTENIMIENTO" Then tipo = "GPH"
                If Left$(nN, 12) = "COMISIONES -" Then tipo = "COMISIONES PERSONA"
                obs = ""
                If Not marcado Then obs = "Producto por confirmar: revisa si este mes va en el reporte."
                If Len(obsFecha) > 0 Then obs = Trim$(obs & " " & obsFecha)
                mLista.Add Array(IIf(marcado, "SI", "NO"), prod, DiaDeTexto(nN), CStr(nm), ruta, tipo, obs, "", "", ruta & "\" & CStr(nm), grupo)
            End If
        End If
    Next nm
    ' Subcarpetas
    Dim subs As New Collection
    f = Dir(ruta & "\*", vbDirectory)
    Do While Len(f) > 0
        If f <> "." And f <> ".." Then
            If (GetAttr(ruta & "\" & f) And vbDirectory) = vbDirectory Then subs.Add f
        End If
        f = Dir()
    Loop
    For Each sub_ In subs
        If CarpetaUtil(CStr(sub_)) Then RecorreCarpeta ruta & "\" & sub_, prod, marcado, grupo, nivel + 1
    Next sub_
End Sub

Private Function CarpetaUtil(ByVal nombre As String) As Boolean
    ' Se salta carpetas de otros años y carpetas de soporte
    Dim n As String, tokens As Variant, t As Variant, tieneAnio As Boolean, otroAnio As Boolean
    n = Normaliza(nombre)
    If InStr(n, "RESPALDO") > 0 Or InStr(n, "EVIDENCIA") > 0 Or InStr(n, "DOCUMENTOS") > 0 _
       Or InStr(n, "DESCUENTO") > 0 Or InStr(n, "SOLICITUD") > 0 Or Left$(n, 1) = "#" Then
        CarpetaUtil = False: Exit Function
    End If
    tokens = Tokeniza(n)
    For Each t In tokens
        If Len(t) = 4 And IsNumeric(t) Then
            If CLng(t) >= 2015 And CLng(t) <= 2100 Then
                If CLng(t) = mAnio Then tieneAnio = True Else otroAnio = True
            End If
        End If
    Next t
    CarpetaUtil = tieneAnio Or Not otroAnio
End Function

Private Function EsArchivoValido(ByVal nN As String, ByVal prod As String) As Boolean
    Dim p As Variant
    For Each p In mExcluir
        If Len(Trim$(p)) > 0 Then
            If InStr(nN, Trim$(p)) > 0 Then EsArchivoValido = False: Exit Function
        End If
    Next p
    If Normaliza(prod) = "GPH MANTENIMIENTO" Then
        EsArchivoValido = (InStr(nN, "VALIDACION") > 0) And _
            (InStr(nN, "MTTO") > 0 Or InStr(nN, "MANTENIMIENTO") > 0 Or InStr(nN, "PREDIAL") > 0)
    Else
        EsArchivoValido = (InStr(nN, "VALIDACION") > 0) Or (InStr(nN, "RESGUARDOS") > 0) Or (Left$(nN, 12) = "COMISIONES -")
    End If
End Function

Public Function Tokeniza(ByVal s As String) As Variant
    ' Separa en palabras y numeros (todo lo que no es letra o digito separa)
    Dim i As Long, ch As String, actual As String, tipoAct As Long, tipoCh As Long
    Dim out() As String, n As Long
    ReDim out(0 To 0)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z]" Then
            tipoCh = 1
        ElseIf ch Like "[0-9]" Then
            tipoCh = 2
        Else
            tipoCh = 0
        End If
        If tipoCh <> tipoAct Or tipoCh = 0 Then
            If Len(actual) > 0 Then ReDim Preserve out(0 To n): out(n) = actual: n = n + 1
            actual = ""
        End If
        If tipoCh <> 0 Then actual = actual & ch
        tipoAct = tipoCh
    Next i
    If Len(actual) > 0 Then ReDim Preserve out(0 To n): out(n) = actual: n = n + 1
    If n = 0 Then Tokeniza = Array() Else Tokeniza = out
End Function

Private Function MesDeToken(ByVal t As String) As Long
    ' "SEP", "SEPT", "SEPTIEMB", "SEPTIEMBRE" -> 9
    Dim i As Long, nm As String
    If Len(t) < 3 Then Exit Function
    For i = 1 To 12
        nm = NombreMes(i)
        If Len(t) <= Len(nm) Then
            If Left$(nm, Len(t)) = t Then MesDeToken = i: Exit Function
        End If
    Next i
End Function

Public Sub FechaDeTexto(ByVal nN As String, ByRef mes As Long, ByRef anio As Long)
    ' Busca la fecha en un texto normalizado. Prefiere el mes que esta pegado
    ' a un dia o a un año (ej. 10-SEPTIEMBRE-2026, SEPTIEMBRE 2026, SEP-26).
    Dim tk As Variant, i As Long, mm As Long, score As Long, best As Long
    Dim bestMes As Long, bestAnio As Long, a As Long
    tk = Tokeniza(nN)
    If UBound(tk) < 0 Then Exit Sub
    best = -1
    For i = 0 To UBound(tk)
        mm = MesDeToken(CStr(tk(i)))
        If mm > 0 Then
            score = 0: a = 0
            If i < UBound(tk) Then
                If IsNumeric(tk(i + 1)) Then
                    If Len(tk(i + 1)) = 4 Then a = CLng(tk(i + 1)): score = score + 2
                    If Len(tk(i + 1)) = 2 And i > 0 Then
                        If Not IsNumeric(tk(i - 1)) Then a = 2000 + CLng(tk(i + 1)): score = score + 2
                    End If
                End If
            End If
            If i > 0 Then
                If IsNumeric(tk(i - 1)) And Len(tk(i - 1)) <= 2 Then score = score + 1
            End If
            If score >= best Then best = score: bestMes = mm: bestAnio = a
        End If
    Next i
    ' Fecha numerica dd-mm-aaaa
    If bestMes = 0 Or best = 0 Then
        For i = 0 To UBound(tk) - 2
            If IsNumeric(tk(i)) And IsNumeric(tk(i + 1)) And IsNumeric(tk(i + 2)) Then
                If Len(tk(i)) <= 2 And Len(tk(i + 1)) <= 2 And Len(tk(i + 2)) = 4 Then
                    If CLng(tk(i + 1)) >= 1 And CLng(tk(i + 1)) <= 12 Then
                        bestMes = CLng(tk(i + 1)): bestAnio = CLng(tk(i + 2)): best = 3
                    End If
                End If
            End If
        Next i
    End If
    ' Año suelto si no se encontro junto al mes
    If bestMes > 0 And bestAnio = 0 Then
        For i = 0 To UBound(tk)
            If IsNumeric(tk(i)) And Len(tk(i)) = 4 Then
                If CLng(tk(i)) >= 2015 And CLng(tk(i)) <= 2100 Then bestAnio = CLng(tk(i))
            End If
        Next i
    End If
    If best < 0 And bestMes = 0 Then Exit Sub
    mes = bestMes
    anio = bestAnio
End Sub

Private Sub FechaDeRuta(ByVal ruta As String, ByRef mes As Long, ByRef anio As Long)
    ' Toma el mes y el año de los nombres de las carpetas (de la mas interna hacia afuera)
    Dim partes As Variant, i As Long, mm As Long, aa As Long
    partes = Split(ruta, "\")
    For i = UBound(partes) To 0 Step -1
        mm = 0: aa = 0
        FechaDeTexto Normaliza(CStr(partes(i))), mm, aa
        If mes = 0 And mm > 0 Then mes = mm
        If anio = 0 And aa > 0 Then anio = aa
        If anio = 0 Then
            Dim t As Variant
            For Each t In Tokeniza(Normaliza(CStr(partes(i))))
                If IsNumeric(t) And Len(t) = 4 Then
                    If CLng(t) >= 2015 And CLng(t) <= 2100 Then anio = CLng(t)
                End If
            Next t
        End If
        If mes > 0 And anio > 0 Then Exit For
    Next i
End Sub

Private Sub FechaDeCarpeta(ByVal ruta As String, ByRef mes As Long, ByRef anio As Long)
    ' Mes de la carpeta de mes mas cercana al archivo (solo dentro de la carpeta
    ' del producto). El año sale de esa carpeta o de las de arriba (ej. 2026).
    Dim rel As String, partes As Variant, i As Long, mm As Long, aa As Long, t As Variant
    mes = 0: anio = 0
    If Len(mRaiz) = 0 Then Exit Sub
    If UCase$(Left$(ruta, Len(mRaiz))) <> UCase$(mRaiz) Then Exit Sub
    rel = Mid$(ruta, Len(mRaiz) + 2)
    If Len(rel) = 0 Then Exit Sub
    partes = Split(rel, "\")
    For i = UBound(partes) To 0 Step -1
        mm = 0: aa = 0
        FechaDeTexto Normaliza(CStr(partes(i))), mm, aa
        If mes = 0 And mm > 0 Then mes = mm: anio = aa
        If mes > 0 And anio = 0 Then
            For Each t In Tokeniza(Normaliza(CStr(partes(i))))
                If IsNumeric(t) And Len(t) = 4 Then
                    If CLng(t) >= 2015 And CLng(t) <= 2100 Then anio = CLng(t)
                End If
            Next t
        End If
        If mes > 0 And anio > 0 Then Exit For
    Next i
End Sub

Private Function DiaDeTexto(ByVal nN As String) As String
    ' Regresa la fecha del nombre como texto corto (ej. 10-SEP) para ordenar y revisar
    Dim tk As Variant, i As Long
    tk = Tokeniza(nN)
    For i = 1 To UBound(tk)
        If IsNumeric(tk(i - 1)) And Len(tk(i - 1)) <= 2 And MesDeToken(CStr(tk(i))) > 0 Then
            DiaDeTexto = "'" & Format(CLng(tk(i - 1)), "00") & "-" & Left$(NombreMes(MesDeToken(CStr(tk(i)))), 3)
            Exit Function
        End If
    Next i
    DiaDeTexto = "'MES"
End Function

Private Function ClaveDuplicado(ByVal nombre As String) As String
    Dim n As String, i As Long
    n = Normaliza(SinExtension(nombre))
    n = Replace(n, "COPIA DE ", "")
    For i = 1 To 9
        n = Replace(n, "(" & i & ")", "")
    Next i
    n = Replace(n, " ACTUAL", "")
    n = Replace(n, " OK", "")
    Do While Right$(n, 1) = "." Or Right$(n, 1) = " "
        n = Left$(n, Len(n) - 1)
    Loop
    ClaveDuplicado = n
End Function

Private Sub MarcaDuplicados()
    ' Si hay dos archivos "iguales" (copias), deja marcado solo uno:
    ' el que esta en la carpeta del mes; si empatan, el mas reciente.
    Dim i As Long, j As Long, a As Variant, b As Variant, ka As String, kb As String
    Dim arr() As Variant, n As Long, ganador As Long, perdedor As Long
    n = mLista.Count
    If n < 2 Then Exit Sub
    ReDim arr(1 To n)
    For i = 1 To n: arr(i) = mLista(i): Next i
    For i = 1 To n - 1
        For j = i + 1 To n
            a = arr(i): b = arr(j)
            ka = ClaveDuplicado(CStr(a(3))): kb = ClaveDuplicado(CStr(b(3)))
            If ka = kb And a(1) = b(1) Then
                ganador = i: perdedor = j
                If PuntajeCarpeta(CStr(b(4))) > PuntajeCarpeta(CStr(a(4))) Then
                    ganador = j: perdedor = i
                ElseIf PuntajeCarpeta(CStr(b(4))) = PuntajeCarpeta(CStr(a(4))) Then
                    If FileDateTime(CStr(b(9))) > FileDateTime(CStr(a(9))) Then ganador = j: perdedor = i
                End If
                a = arr(perdedor)
                a(0) = "NO"
                a(6) = "POSIBLE DUPLICADO de: " & arr(ganador)(3) & " (carpeta " & UltimaCarpeta(CStr(arr(ganador)(4))) & "). Revisa cuál es el bueno."
                arr(perdedor) = a
                b = arr(ganador)
                If Len(b(6)) = 0 Then b(6) = "Tiene una copia en otra carpeta; se tomó este."
                arr(ganador) = b
            End If
        Next j
    Next i
    Set mLista = New Collection
    For i = 1 To n: mLista.Add arr(i): Next i
End Sub

Private Function PuntajeCarpeta(ByVal ruta As String) As Long
    Dim mm As Long, aa As Long
    FechaDeTexto Normaliza(UltimaCarpeta(ruta)), mm, aa
    If mm = mMes Then PuntajeCarpeta = 1 Else PuntajeCarpeta = 0
End Function

Private Function UltimaCarpeta(ByVal ruta As String) As String
    UltimaCarpeta = Mid$(ruta, InStrRev(ruta, "\") + 1)
End Function
