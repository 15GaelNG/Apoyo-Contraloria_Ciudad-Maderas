Attribute VB_Name = "modUtil"
Option Explicit
'==============================================================
' Sistema Reporte de Comisiones - Utilerias generales
' Control Interno / Contraloria (Comisiones) - Ciudad Maderas
'==============================================================

Public Const HOJA_INICIO As String = "INICIO"
Public Const HOJA_CONFIG As String = "CONFIG"
Public Const HOJA_ARCHIVOS As String = "ARCHIVOS"
Public Const HOJA_CONC As String = "CONCENTRADO"
Public Const HOJA_PEND As String = "PENDIENTES"

' Columnas de la hoja ARCHIVOS
Public Const A_INCLUIR As Long = 1
Public Const A_PRODUCTO As Long = 2
Public Const A_FECHA As Long = 3
Public Const A_ARCHIVO As Long = 4
Public Const A_CARPETA As Long = 5
Public Const A_TIPO As Long = 6
Public Const A_OBS As Long = 7
Public Const A_FILAS As Long = 8
Public Const A_MONTO As Long = 9
Public Const A_RUTA As Long = 10
Public Const A_GRUPO As Long = 11

' Columnas de la hoja CONCENTRADO (encabezados en la fila 4, datos desde la 5)
Public Const C_ID As Long = 1
Public Const C_PROY As Long = 2
Public Const C_COND As Long = 3
Public Const C_LOTE As Long = 4
Public Const C_SOL As Long = 5
Public Const C_PROD As Long = 6
Public Const C_VAL As Long = 7
Public Const C_EST As Long = 8
Public Const C_COM As Long = 9
Public Const C_RES As Long = 10
Public Const C_GRUPO As Long = 11
Public Const FILA_ENC As Long = 4
Public Const FILA_DATOS As Long = 5

Public gModoPrueba As Boolean
Public gBitacora As String

Public Function Aviso(ByVal texto As String, Optional ByVal estilo As VbMsgBoxStyle = vbOKOnly, Optional ByVal titulo As String = "Reporte de Comisiones") As VbMsgBoxResult
    ' Muestra mensajes al usuario. En modo prueba no detiene la ejecucion: los guarda y contesta "Si".
    If gModoPrueba Then
        gBitacora = gBitacora & "[" & titulo & "] " & Replace(texto, vbCrLf, " | ") & vbLf
        Aviso = vbYes
    Else
        Aviso = MsgBox(texto, estilo, titulo)
    End If
End Function

Public Sub ModoPrueba(ByVal activar As Boolean)
    gModoPrueba = activar
    gBitacora = ""
End Sub

Public Function LeeBitacora() As String
    LeeBitacora = gBitacora
End Function

Public Function Meses() As Variant
    Meses = Array("ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", _
                  "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE")
End Function

Public Function NombreMes(ByVal m As Long) As String
    NombreMes = Meses()(m - 1)
End Function

Public Function Normaliza(ByVal s As String) As String
    Dim a As Variant, b As Variant, i As Long
    s = UCase$(Trim$(s))
    a = Array("Á", "É", "Í", "Ó", "Ú", "Ü", "Ñ", "À", "È", "Ì", "Ò", "Ù", Chr(160))
    b = Array("A", "E", "I", "O", "U", "U", "N", "A", "E", "I", "O", "U", " ")
    For i = 0 To UBound(a)
        s = Replace(s, a(i), b(i))
    Next i
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Normaliza = s
End Function

' Expande variables de entorno tipo %USERPROFILE%
Public Function ExpandeRuta(ByVal r As String) As String
    Dim p1 As Long, p2 As Long, v As String
    r = Trim$(r)
    Do
        p1 = InStr(r, "%")
        If p1 = 0 Then Exit Do
        p2 = InStr(p1 + 1, r, "%")
        If p2 = 0 Then Exit Do
        v = Environ$(Mid$(r, p1 + 1, p2 - p1 - 1))
        r = Left$(r, p1 - 1) & v & Mid$(r, p2 + 1)
    Loop
    If Right$(r, 1) = "\" Then r = Left$(r, Len(r) - 1)
    ExpandeRuta = r
End Function

Public Function Cfg(ByVal clave As String) As String
    Dim ws As Worksheet, c As Range
    Set ws = ThisWorkbook.Worksheets(HOJA_CONFIG)
    Set c = ws.Columns(1).Find(What:=clave, LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then
        Cfg = ""
    Else
        Cfg = CStr(c.Offset(0, 1).Value)
    End If
End Function

Public Function MesSeleccionado() As Long
    Dim v As String, i As Long
    v = Normaliza(CStr(ThisWorkbook.Worksheets(HOJA_INICIO).Range("MesReporte").Value))
    For i = 1 To 12
        If NombreMes(i) = v Then MesSeleccionado = i: Exit Function
    Next i
    MesSeleccionado = 0
End Function

Public Function AnioSeleccionado() As Long
    Dim v As Variant
    v = ThisWorkbook.Worksheets(HOJA_INICIO).Range("AnioReporte").Value
    If IsNumeric(v) Then AnioSeleccionado = CLng(v) Else AnioSeleccionado = 0
End Function

Public Function ValidaPeriodo(ByRef m As Long, ByRef y As Long) As Boolean
    m = MesSeleccionado()
    y = AnioSeleccionado()
    If m = 0 Or y < 2020 Or y > 2100 Then
        Aviso "Primero elige el MES y el AÑO del reporte en la hoja INICIO.", vbExclamation, "Reporte de Comisiones"
        ValidaPeriodo = False
    Else
        ValidaPeriodo = True
    End If
End Function

Public Sub Rapido(ByVal activar As Boolean)
    With Application
        If activar Then
            .ScreenUpdating = False
            .EnableEvents = False
            .DisplayAlerts = False
            .Calculation = xlCalculationManual
            .AskToUpdateLinks = False
        Else
            .ScreenUpdating = True
            .EnableEvents = True
            .DisplayAlerts = True
            .Calculation = xlCalculationAutomatic
            .AskToUpdateLinks = True
            .StatusBar = False
        End If
    End With
End Sub

Public Sub Estado(ByVal paso As Long, ByVal texto As String)
    ' Escribe el estado de un paso en el panel INICIO
    On Error Resume Next
    With ThisWorkbook.Worksheets(HOJA_INICIO)
        .Range("EstadoPaso" & paso).Value = texto
        .Range("FechaPaso" & paso).Value = Now
    End With
End Sub

Public Sub Avance(ByVal texto As String)
    Application.StatusBar = "Reporte de Comisiones: " & texto
    DoEvents
End Sub

Public Function CarpetaExiste(ByVal r As String) As Boolean
    On Error Resume Next
    CarpetaExiste = (Len(r) > 0) And ((GetAttr(r) And vbDirectory) = vbDirectory)
End Function

Public Sub CreaCarpetas(ByVal r As String)
    ' Crea la ruta completa si no existe (incluye subcarpetas)
    Dim partes As Variant, i As Long, acum As String
    If CarpetaExiste(r) Then Exit Sub
    partes = Split(r, "\")
    For i = 0 To UBound(partes)
        If i = 0 Then
            acum = partes(0)
        Else
            acum = acum & "\" & partes(i)
            If Len(partes(i)) > 0 And Not CarpetaExiste(acum) Then
                On Error Resume Next
                MkDir acum
                On Error GoTo 0
            End If
        End If
    Next i
End Sub

Public Function SinExtension(ByVal nombre As String) As String
    Dim p As Long
    p = InStrRev(nombre, ".")
    If p > 0 Then SinExtension = Left$(nombre, p - 1) Else SinExtension = nombre
End Function

Public Function BuscaColumna(ByVal fila As Variant, ParamArray nombres() As Variant) As Long
    ' fila: arreglo 2D (1 x n) con encabezados. Regresa la primera columna que coincide.
    Dim j As Long, k As Long, h As String
    For k = LBound(nombres) To UBound(nombres)
        For j = LBound(fila, 2) To UBound(fila, 2)
            h = Normaliza(CStr(fila(LBound(fila, 1), j)))
            If h = Normaliza(CStr(nombres(k))) Then BuscaColumna = j: Exit Function
        Next j
    Next k
    BuscaColumna = 0
End Function

Public Function HojaExiste(ByVal wb As Workbook, ByVal nombre As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If Normaliza(ws.Name) = Normaliza(nombre) Then Set HojaExiste = ws: Exit Function
    Next ws
    Set HojaExiste = Nothing
End Function

Public Sub IrA(ByVal hoja As String)
    ThisWorkbook.Worksheets(hoja).Activate
    ThisWorkbook.Worksheets(hoja).Range("A1").Select
End Sub

Public Sub IrInicio(): IrA HOJA_INICIO: End Sub
Public Sub IrConfig(): IrA HOJA_CONFIG: End Sub
Public Sub IrArchivos(): IrA HOJA_ARCHIVOS: End Sub
Public Sub IrConcentrado(): IrA HOJA_CONC: End Sub
Public Sub IrPendientes(): IrA HOJA_PEND: End Sub

Public Sub AbrirCarpetaSalida()
    Dim r As String
    r = ExpandeRuta(Cfg("Carpeta de salida (local)"))
    CreaCarpetas r
    Shell "explorer.exe """ & r & """", vbNormalFocus
End Sub

Public Sub AbrirCarpetaBasesCRM()
    Dim r As String
    r = ExpandeRuta(Cfg("Carpeta de bases del CRM"))
    CreaCarpetas r
    Shell "explorer.exe """ & r & """", vbNormalFocus
End Sub
