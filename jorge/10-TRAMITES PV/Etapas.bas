Attribute VB_Name = "Etapas"
'==========================================================================
' Lee el "Historial de Etapas" de un folio (copiado de Cuentas por Pagar y
' pegado por la hoja PARA KARDEX) y arma el bloque de fechas, rechazos y
' responsables por área del Kardex:
'   CANCELACIONES: columnas Z a BO  |  DEVOLUCIONES: columnas T a BI
' (las dos hojas tienen las mismas 42 columnas en el mismo orden).
' Reglas validadas contra el Kardex con los folios 734181, 734149 y 852029.
'==========================================================================
Option Explicit

Private Const FILA_PEGAR As Long = 1        'primera fila del historial pegado
Private Const NCOLS As Long = 42

'Grupos de etapas (en orden del flujo)
Private Const G_PV As Long = 1
Private Const G_ADM As Long = 2
Private Const G_CONTAB As Long = 3
Private Const G_CON As Long = 4      'Vo.Bo. Contraloría
Private Const G_DIR As Long = 5      'Vo.Bo. Dir. Contraloría (flujo anterior)
Private Const G_DG As Long = 6       'Espera autorización de pago DG
Private Const G_POST As Long = 7     'Revisión Aux. PV / Dirección PV / parcialidades (flujo anterior)
Private Const G_CXP As Long = 8
Private Const NG As Long = 8

Private Type Evento
    t As Date
    texto As String
    usuario As String
End Type

Private Sub AgregarLinea(lineas() As String, nl As Long, ByVal s As String)
    s = Trim(Replace(Replace(s, Chr(160), " "), vbTab, " "))
    If s = "" Then Exit Sub
    nl = nl + 1
    If nl > UBound(lineas) Then ReDim Preserve lineas(1 To UBound(lineas) * 2)
    lineas(nl) = s
End Sub

'--------------------------------------------------------------------------
' Lectura del texto pegado
' Formato: EVENTO / (vacío) / "por USUARIO" / "11/Dic/202611:17:25"
'--------------------------------------------------------------------------
Private Function LeerEventos(ws As Worksheet, ev() As Evento, Optional ByVal filaIni As Long = FILA_PEGAR) As Long
    Dim ult As Long, r As Long, c As Long, lin As String, lineas() As String, nl As Long
    Dim i As Long, n As Long, t As Date, prev As String
    Dim v As Variant, Txt As String, partes() As String, k As Long
    ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For c = 2 To 6
        If ws.Cells(ws.Rows.Count, c).End(xlUp).Row > ult Then ult = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
    Next c
    If ult < filaIni Then Exit Function
    ReDim lineas(1 To 100)
    For r = filaIni To ult
        lin = ""
        For c = 1 To 6
            v = ws.Cells(r, c).Value
            If Not IsError(v) Then
                Txt = Replace(Replace(CStr(v), vbCrLf, vbLf), vbCr, vbLf)
                If InStr(Txt, vbLf) > 0 Then
                    'todo el historial quedó dentro de una celda: una línea por renglón del texto
                    partes = Split(Txt, vbLf)
                    For k = LBound(partes) To UBound(partes)
                        AgregarLinea lineas, nl, partes(k)
                    Next k
                ElseIf Trim(Txt) <> "" Then
                    lin = lin & " " & Trim(CStr(ws.Cells(r, c).Text))   'como antes: lo que se ve en la celda
                End If
            End If
        Next c
        AgregarLinea lineas, nl, lin
    Next r
    If nl < 3 Then Exit Function
    ReDim ev(1 To nl)
    For i = 1 To nl
        If LCase(Left(lineas(i), 4)) = "por " And i < nl Then
            t = FechaHist(lineas(i + 1))
            If t > 0 And i > 1 Then
                n = n + 1
                ev(n).texto = lineas(i - 1)
                ev(n).usuario = Trim(Mid(lineas(i), 5))
                ev(n).t = t
            End If
        End If
    Next i
    LeerEventos = n
End Function

' "11/Dic/202611:17:25" (o con espacio entre fecha y hora) -> Date
Private Function FechaHist(s As String) As Date
    Dim re As Object, m As Object, mes As Long
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(\d{1,2})/([A-Za-zé]{3})/(\d{4})\s*(\d{1,2}):(\d{2}):(\d{2})"
    If Not re.Test(s) Then Exit Function
    Set m = re.Execute(s)(0)
    mes = InStr(1, "ENEFEBMARABRMAYJUNJULAGOSEPOCTNOVDIC", UCase(m.SubMatches(1)), vbTextCompare)
    If mes = 0 Or (mes - 1) Mod 3 <> 0 Then Exit Function
    mes = (mes + 2) \ 3
    FechaHist = DateSerial(CInt(m.SubMatches(2)), mes, CInt(m.SubMatches(0))) + _
                TimeSerial(CInt(m.SubMatches(3)), CInt(m.SubMatches(4)), CInt(m.SubMatches(5)))
End Function

' El historial viene del más reciente al más antiguo y no siempre en orden:
' se invierte y se ordena por fecha (orden estable).
Private Sub OrdenarEventos(ev() As Evento, n As Long)
    Dim i As Long, j As Long, tmp As Evento
    For i = 1 To n \ 2
        tmp = ev(i): ev(i) = ev(n - i + 1): ev(n - i + 1) = tmp
    Next i
    For i = 2 To n
        tmp = ev(i)
        j = i - 1
        Do While j >= 1
            If ev(j).t <= tmp.t Then Exit Do
            ev(j + 1) = ev(j)
            j = j - 1
        Loop
        ev(j + 1) = tmp
    Next i
End Sub

'--------------------------------------------------------------------------
' Máquina de etapas -> 42 columnas (Z..BO de CANCELACIONES)
'--------------------------------------------------------------------------
Private Function CalcularBloque(ev() As Evento, n As Long, v() As Variant, ByRef respCon As String) As String
    Dim i As Long, Txt As String, destino As String, g As Long, gAct As Long, etAct As String
    Dim entrada(1 To NG) As Date, salida(1 To NG) As Date, rech(1 To NG) As Long, llego(1 To NG) As Boolean
    Dim respGrupo(1 To NG) As String
    Dim ultAvanceEtapa As Object, creada As Date, aa As Date
    Dim autorizado As Date, cxpEntrada As Date, cxpEnvio As Date, dispersado As Date, pasoPost As Boolean
    Dim esRegreso As Boolean, esCambio As Boolean, k As Long

    Set ultAvanceEtapa = CreateObject("Scripting.Dictionary")
    gAct = G_PV: etAct = "BORRADOR"

    For i = 1 To n
        Txt = Clave(ev(i).texto)
        destino = "": esRegreso = False: esCambio = False

        If InStr(Txt, "SE HA CREADO UNA NUEVA SOLICITUD") = 1 Then
            creada = ev(i).t: llego(G_PV) = True: entrada(G_PV) = ev(i).t
        ElseIf InStr(Txt, "SE HA AUTORIZADO UN PAGO") = 1 Then
            If autorizado = 0 Then autorizado = ev(i).t
        ElseIf InStr(Txt, "CXP ENVIO PAGO A DISPERSION") = 1 Then
            If cxpEnvio = 0 Then cxpEnvio = ev(i).t
        ElseIf InStr(Txt, "HA DISPERSADO LA SOLICITUD") = 1 Then
            If dispersado = 0 Then dispersado = ev(i).t
        ElseIf InStr(Txt, "SE AVANZO A CUENTAS POR PAGAR") = 1 Then
            destino = "CUENTAS POR PAGAR": esCambio = True
        ElseIf InStr(Txt, "SE AVANZO A ETAPA ") = 1 Then
            destino = Mid(Txt, Len("SE AVANZO A ETAPA ") + 1): esCambio = True
        ElseIf InStr(Txt, "ACTUALIZACION DE ETAPA:") = 1 Then
            destino = Trim(Mid(Txt, Len("ACTUALIZACION DE ETAPA:") + 1)): esCambio = True
        ElseIf InStr(Txt, "SE REGRESO A ETAPA ") = 1 Then
            destino = Mid(Txt, Len("SE REGRESO A ETAPA ") + 1): esCambio = True: esRegreso = True
        ElseIf InStr(Txt, "CAMBIO DE ETAPA:") = 1 Then
            destino = Trim(Mid(Txt, Len("CAMBIO DE ETAPA:") + 1))
            k = InStr(destino, " A PETICION")
            If k > 0 Then destino = Trim(Left(destino, k - 1))
            esCambio = (destino <> "")
        End If

        If esCambio Then
            g = GrupoDe(destino)
            If g > 0 Then
                'quién avanzó por última vez desde la etapa actual (responsable si luego se la regresan)
                If Not esRegreso Then ultAvanceEtapa(etAct) = ev(i).usuario
                If esRegreso Then
                    rech(g) = rech(g) + 1
                    If ultAvanceEtapa.Exists(EtapaBase(destino)) Then respGrupo(g) = ultAvanceEtapa(EtapaBase(destino))
                    'un regreso a Borrador hecho por Contraloría reinicia "PV envía expediente"
                    If g = G_PV And (gAct = G_CON Or gAct = G_DIR) Then aa = ev(i).t
                End If
                If g <> gAct Then
                    If g > gAct Then salida(gAct) = ev(i).t    'salida hacia adelante
                    entrada(g) = ev(i).t
                    llego(g) = True
                End If
                If g = G_POST Then pasoPost = True
                If g = G_CXP And cxpEntrada = 0 Then cxpEntrada = ev(i).t
                gAct = g: etAct = EtapaBase(destino)
            End If
        End If
    Next i

    If creada = 0 Then CalcularBloque = "No encontré 'SE HA CREADO UNA NUEVA SOLICITUD'."
    If aa = 0 Then aa = creada

    'Bloque Z..BO (1..42)
    PonerFecha v, 1, creada                       'Z  fecha generación
    PonerFecha v, 2, aa                           'AA PV envía expediente
    PonerFecha v, 3, salida(G_PV)                 'AB PV avanza
    If llego(G_ADM) Then v(5) = rech(G_PV)        'AD # rechazos PV
    If rech(G_PV) > 0 Then v(6) = respGrupo(G_PV) 'AE responsable PV
    PonerFecha v, 8, entrada(G_ADM)               'AG última fecha (llega a Admón.)
    PonerFecha v, 9, salida(G_ADM)                'AH fecha Administración
    If llego(G_CONTAB) Then v(11) = rech(G_ADM)   'AJ
    If rech(G_ADM) > 0 Then v(12) = respGrupo(G_ADM) 'AK
    PonerFecha v, 15, entrada(G_CONTAB)           'AN
    PonerFecha v, 16, salida(G_CONTAB)            'AO fecha Contabilidad
    If llego(G_CON) Then v(18) = rech(G_CONTAB)   'AQ
    If rech(G_CONTAB) > 0 Then v(19) = respGrupo(G_CONTAB) 'AR
    If llego(G_DIR) Then
        'flujo anterior: ejecutivo (Vo.Bo. Contraloría) + especialista (Dir. Contraloría)
        PonerFecha v, 22, entrada(G_CON)          'AU
        PonerFecha v, 23, salida(G_CON)           'AV
        v(25) = rech(G_CON)                       'AX
        PonerFecha v, 27, entrada(G_DIR)          'AZ
        PonerFecha v, 28, salida(G_DIR)           'BA
        If llego(G_DG) Then v(30) = rech(G_DIR)   'BC
        respCon = UsuarioQueSalio(ev, n, "VO.BO. DIR.CONTRALORIA")
    Else
        'flujo actual: la especialista trabaja en Vo.Bo. Contraloría
        If llego(G_CON) Then v(22) = "N/A": v(23) = "N/A"
        PonerFecha v, 27, entrada(G_CON)          'AZ
        PonerFecha v, 28, salida(G_CON)           'BA
        If llego(G_DG) Then v(30) = rech(G_CON)   'BC
        respCon = UsuarioQueSalio(ev, n, "VO.BO. CONTRALORIA")
    End If
    PonerFecha v, 32, entrada(G_DG)               'BE
    If autorizado > 0 Then PonerFecha v, 33, autorizado Else PonerFecha v, 33, salida(G_DG) 'BF
    If autorizado > 0 Or salida(G_DG) > 0 Then v(35) = rech(G_DG) 'BH
    If pasoPost Then PonerFecha v, 37, cxpEnvio Else PonerFecha v, 37, cxpEntrada  'BJ
    PonerFecha v, 38, dispersado                  'BK
    If dispersado > 0 Then v(40) = rech(G_CXP)    'BM
End Function

Private Sub PonerFecha(v() As Variant, i As Long, t As Date)
    If t > 0 Then v(i) = t
End Sub

Private Function UsuarioQueSalio(ev() As Evento, n As Long, etapa As String) As String
    'último usuario que avanzó el folio estando en la etapa indicada
    Dim i As Long, g As Long, actual As String, Txt As String, dest As String
    actual = "BORRADOR"
    For i = 1 To n
        Txt = Clave(ev(i).texto): dest = ""
        If InStr(Txt, "SE AVANZO A ETAPA ") = 1 Then dest = Mid(Txt, 19)
        If InStr(Txt, "ACTUALIZACION DE ETAPA:") = 1 Then dest = Trim(Mid(Txt, 24))
        If InStr(Txt, "SE REGRESO A ETAPA ") = 1 Then dest = Mid(Txt, 20)
        If InStr(Txt, "SE AVANZO A CUENTAS POR PAGAR") = 1 Then dest = "CUENTAS POR PAGAR"
        If dest <> "" Then
            If actual = etapa And InStr(Txt, "SE REGRESO") <> 1 Then UsuarioQueSalio = ev(i).usuario
            actual = EtapaBase(dest)
        End If
    Next i
End Function

Private Function EtapaBase(destino As String) As String
    Dim s As String: s = Clave(destino)
    s = Replace(s, "DIR. CONTRALORIA", "DIR.CONTRALORIA")
    EtapaBase = s
End Function

Private Function GrupoDe(destino As String) As Long
    Dim s As String: s = EtapaBase(destino)
    If InStr(s, "BORRADOR") > 0 Then
        GrupoDe = G_PV
    ElseIf InStr(s, "ADMINISTRACION") > 0 Then
        GrupoDe = G_ADM
    ElseIf InStr(s, "CONTABILIDAD") > 0 Then
        GrupoDe = G_CONTAB
    ElseIf InStr(s, "DIR.CONTRALORIA") > 0 Then
        GrupoDe = G_DIR
    ElseIf InStr(s, "CONTRALORIA") > 0 Then
        GrupoDe = G_CON
    ElseIf InStr(s, "ESPERA AUTORIZACION") > 0 Then
        GrupoDe = G_DG
    ElseIf InStr(s, "CUENTAS POR PAGAR") > 0 Then
        GrupoDe = G_CXP
    ElseIf InStr(s, "REVISION AUX") > 0 Or InStr(s, "DIRECCION DE POST VENTA") > 0 Or _
           InStr(s, "PARCIALIDAD") > 0 Or InStr(s, "COMPLETANDO PAGO") > 0 Then
        GrupoDe = G_POST
    End If
End Function


Private Function Clave(ByVal s As String) As String
    Dim a As Variant, b As Variant, i As Long
    a = Array("á", "é", "í", "ó", "ú", "ü", "ñ", "Á", "É", "Í", "Ó", "Ú", "Ü", "Ñ")
    b = Array("a", "e", "i", "o", "u", "u", "n", "A", "E", "I", "O", "U", "U", "N")
    For i = 0 To UBound(a)
        s = Replace(s, a(i), b(i))
    Next i
    Clave = UCase(Trim(s))
End Function

'--------------------------------------------------------------------------
' Para la hoja PARA KARDEX: lee el historial pegado en ws desde filaIni
' y devuelve las 42 columnas Z..BO en v(1..42). Regresa el # de eventos.
'--------------------------------------------------------------------------
Public Function BloqueKardex(ws As Worksheet, ByVal filaIni As Long, v() As Variant, ByRef respCon As String, ByRef msg As String) As Long
    Dim ev() As Evento, n As Long
    ReDim v(1 To NCOLS)
    n = LeerEventos(ws, ev, filaIni)
    If n = 0 Then Exit Function
    OrdenarEventos ev, n
    msg = CalcularBloque(ev, n, v, respCon)
    BloqueKardex = n
End Function


