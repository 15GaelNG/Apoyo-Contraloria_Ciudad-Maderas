Attribute VB_Name = "modUtil"
Option Explicit
'==============================================================
' Sistema Reporte Maderas Rewards - Utilerias generales
' Control Interno / Contraloria (Comisiones) - Ciudad Maderas
'==============================================================

Public Const APP As String = "Reporte Maderas Rewards"
Public Const HOJA_INICIO As String = "INICIO"
Public Const HOJA_CONFIG As String = "CONFIG"
Public Const HOJA_CONC As String = "CONCENTRADO"
Public Const HOJA_PORTAL As String = "MADERAS REWARDS"
Public Const HOJA_CXP As String = "Cxp"
Public Const HOJA_FACT As String = "FACTURAS"
Public Const HOJA_TOT As String = "TOTALES"

' CONCENTRADO: subtotales en fila 1, encabezados en fila 2, datos desde la fila 3
Public Const FILA_ENC As Long = 2
Public Const FILA_DATOS As Long = 3
Public Const C_CORTE As Long = 1      ' A FECHA DE CORTE
Public Const C_VALID As Long = 2      ' B VALIDACION
Public Const C_IDPAGO As Long = 3     ' C ID PAGO
Public Const C_PROY As Long = 4       ' D PROYECTO
Public Const C_COND As Long = 5       ' E CONDOMINIO
Public Const C_LOTE As Long = 6       ' F LOTE
Public Const C_IDLOTE As Long = 7     ' G ID LOTE
Public Const C_CLIENTE As Long = 8    ' H CLIENTE
Public Const C_IDCLI As Long = 9      ' I ID CLIENTE
Public Const C_IDUNICO As Long = 10   ' J ID UNICO
Public Const C_REF As Long = 11       ' K REFERENCIA
Public Const C_PRECIO As Long = 12    ' L PRECIO DEL LOTE
Public Const C_EMPRESA As Long = 13   ' M EMPRESA
Public Const C_TOTCOM As Long = 14    ' N TOTAL DE LA COMISION
Public Const C_PAGCLI As Long = 15    ' O PAGADO POR EL CLIENTE
Public Const C_SOL As Long = 16       ' P SOLICITADO
Public Const C_DESC As Long = 17      ' Q DESCUENTO
Public Const C_IMP As Long = 18       ' R IMPUESTO (formula)
Public Const C_DESC2 As Long = 19     ' S DESCUENTO 2 (formula)
Public Const C_TOTAL As Long = 20     ' T TOTAL A PAGAR (formula)
Public Const C_SEDE As Long = 25      ' Y SEDE
Public Const C_USUARIO As Long = 26   ' Z USUARIO
Public Const C_PUESTO As Long = 29    ' AC PUESTO
Public Const C_REGIMEN As Long = 33   ' AG REGIMEN
Public Const C_COMENT As Long = 34    ' AH COMENTARIOS
Public Const C_UUID As Long = 35      ' AI VALIDACION INTERNOMEX
Public Const C_PAGADO As Long = 36    ' AJ ESTATUS PAGADO
Public Const C_REFERIDO As Long = 37  ' AK REFERIDO
Public Const C_CLABE As Long = 38     ' AL CTA CLABE
Public Const C_ULTIMA As Long = 38

' INICIO: tabla de cortes del mes (filas 9 a 12)
Public Const FILA_CORTE1 As Long = 9
Public Const MAX_CORTES As Long = 4

Public gModoPrueba As Boolean
Public gBitacora As String
Public gRutaPrueba As String

Public Function Encabezados() As Variant
    Encabezados = Array("FECHA DE CORTE", "VALIDACION", "ID PAGO", "PROYECTO", "CONDOMINIO", "LOTE", "ID LOTE", _
        "CLIENTE", "ID CLIENTE", "ID " & ChrW(218) & "NICO", "REFERENCIA", "PRECIO DEL LOTE", "EMPRESA", _
        "TOTAL DE LA COMISI" & ChrW(211) & "N", "PAGADO POR EL CLIENTE", "SOLICITADO", "DESCUENTO", "IMPUESTO", _
        "DESCUENTO 2", "TOTAL A PAGAR", "TIPO DE VENTA", "PLAN DE VENTA", "PORCENTAJE", "FECHA APARTADO", "SEDE", _
        "USUARIO", "ID USUARIO", "ESTATUS", "PUESTO", "PERIODO DE PAGO", "C" & ChrW(211) & "DIGO POSTAL", _
        "FECHA DE ENV" & ChrW(205) & "O", "REGIMEN", "COMENTARIOS", "VALIDACION INTERNOMEX", "ESTATUS PAGADO", _
        "REFERIDO", "CTA CLABE")
End Function

Public Function Aviso(ByVal texto As String, Optional ByVal estilo As VbMsgBoxStyle = vbOKOnly, Optional ByVal titulo As String = APP) As VbMsgBoxResult
    ' En modo prueba no detiene la ejecucion: guarda el mensaje y contesta "Si".
    If gModoPrueba Then
        gBitacora = gBitacora & "[" & titulo & "] " & Replace(texto, vbCrLf, " | ") & vbLf
        Aviso = vbYes
    Else
        Aviso = MsgBox(texto, estilo, titulo)
    End If
End Function

Public Sub ModoPrueba(ByVal activar As Boolean, Optional ByVal ruta As String = "")
    gModoPrueba = activar
    gBitacora = ""
    gRutaPrueba = ruta
End Sub

Public Function LeeBitacora() As String
    LeeBitacora = gBitacora
End Function

Public Function ElegirArchivo(ByVal titulo As String) As String
    ' Abre el cuadro para elegir un Excel. En modo prueba usa gRutaPrueba.
    Dim r As Variant, carpeta As String
    If gModoPrueba Then ElegirArchivo = gRutaPrueba: Exit Function
    carpeta = ExpandeRuta(Cfg("Carpeta de descargas"))
    If CarpetaExiste(carpeta) Then
        On Error Resume Next
        ChDrive Left$(carpeta, 1)
        ChDir carpeta
        On Error GoTo 0
    End If
    r = Application.GetOpenFilename("Archivos de Excel (*.xlsx;*.xls;*.xlsm;*.csv),*.xlsx;*.xls;*.xlsm;*.csv", , titulo)
    If VarType(r) = vbBoolean Then ElegirArchivo = "" Else ElegirArchivo = CStr(r)
End Function

Public Function ElegirCarpeta(ByVal titulo As String) As String
    If gModoPrueba Then ElegirCarpeta = gRutaPrueba: Exit Function
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = titulo
        .InitialFileName = ExpandeRuta(Cfg("Carpeta de descargas")) & "\"
        If .Show = -1 Then ElegirCarpeta = .SelectedItems(1) Else ElegirCarpeta = ""
    End With
End Function

Public Function Meses() As Variant
    Meses = Array("ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", _
                  "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE")
End Function

Public Function NombreMes(ByVal m As Long) As String
    NombreMes = Meses()(m - 1)
End Function

Public Function Normaliza(ByVal s As String) As String
    ' Mayusculas, sin acentos, sin espacios dobles ni espacios duros
    Dim a As Variant, b As Variant, i As Long
    s = UCase$(Trim$(Replace(s, Chr(160), " ")))
    a = Array(ChrW(193), ChrW(201), ChrW(205), ChrW(211), ChrW(218), ChrW(220), ChrW(209))
    b = Array("A", "E", "I", "O", "U", "U", "N")
    For i = 0 To UBound(a)
        s = Replace(s, a(i), b(i))
    Next i
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbCr, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Normaliza = Trim$(s)
End Function

Public Function SinEspacios(ByVal s As String) As String
    SinEspacios = Replace(Normaliza(s), " ", "")
End Function

Public Function ANum(ByVal v As Variant) As Double
    ' Convierte montos que llegan como texto ("$ 11,140.03", "1.50%") a numero
    Dim s As String
    If IsError(v) Then ANum = 0: Exit Function
    If IsEmpty(v) Then ANum = 0: Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbSingle Then
        ANum = CDbl(v): Exit Function
    End If
    s = CStr(v)
    s = Replace(s, Chr(160), "")
    s = Replace(s, " ", "")
    s = Replace(s, "$", "")
    s = Replace(s, ",", "")
    s = Replace(s, "%", "")
    If Len(s) = 0 Then ANum = 0 Else ANum = Val(s)
End Function

Public Function AFecha(ByVal v As Variant) As Variant
    ' Convierte "dd/mm/aaaa", "dd-mm-aaaa" o "aaaa-mm-dd..." a fecha. Si no puede, regresa Empty.
    Dim s As String, p As Variant
    If IsDate(v) And VarType(v) = vbDate Then AFecha = DateValue(v): Exit Function
    If IsNumeric(v) And Not IsEmpty(v) Then
        If CDbl(v) > 30000 And CDbl(v) < 80000 Then AFecha = CDate(CLng(v)): Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) < 8 Then AFecha = Empty: Exit Function
    s = Replace(s, "/", "-")
    If InStr(s, " ") > 0 Then s = Left$(s, InStr(s, " ") - 1)
    If InStr(s, "T") > 0 Then s = Left$(s, InStr(s, "T") - 1)
    p = Split(s, "-")
    If UBound(p) <> 2 Then AFecha = Empty: Exit Function
    On Error GoTo malo
    If Len(p(0)) = 4 Then
        AFecha = DateSerial(CLng(p(0)), CLng(p(1)), CLng(p(2)))
    Else
        AFecha = DateSerial(CLng(p(2)), CLng(p(1)), CLng(p(0)))
    End If
    Exit Function
malo:
    AFecha = Empty
End Function

Public Function ExpandeRuta(ByVal r As String) As String
    ' Expande variables de entorno tipo %USERPROFILE%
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
    If c Is Nothing Then Cfg = "" Else Cfg = Trim$(CStr(c.Offset(0, 1).Value))
End Function

Public Function MesSeleccionado() As Long
    Dim v As String, i As Long
    v = Normaliza(CStr(ThisWorkbook.Worksheets(HOJA_INICIO).Range("MesReporte").Value))
    For i = 1 To 12
        If NombreMes(i) = v Then MesSeleccionado = i: Exit Function
    Next i
End Function

Public Function AnioSeleccionado() As Long
    Dim v As Variant
    v = ThisWorkbook.Worksheets(HOJA_INICIO).Range("AnioReporte").Value
    If IsNumeric(v) Then AnioSeleccionado = CLng(v)
End Function

Public Function ValidaPeriodo(ByRef m As Long, ByRef y As Long) As Boolean
    m = MesSeleccionado()
    y = AnioSeleccionado()
    If m = 0 Or y < 2020 Or y > 2100 Then
        Aviso "Primero elige el MES y el A" & ChrW(209) & "O del reporte en la hoja INICIO.", vbExclamation
        ValidaPeriodo = False
    Else
        ValidaPeriodo = True
    End If
End Function

Public Function CorteActual() As Variant
    ' Fecha del corte que se esta trabajando (celda CorteActual de INICIO)
    CorteActual = AFecha(ThisWorkbook.Worksheets(HOJA_INICIO).Range("CorteActual").Value)
End Function

Public Sub Rapido(ByVal activar As Boolean)
    With Application
        If activar Then
            .ScreenUpdating = False
            .EnableEvents = False
            .DisplayAlerts = False
            .Calculation = xlCalculationManual
        Else
            .ScreenUpdating = True
            .EnableEvents = True
            .DisplayAlerts = True
            .Calculation = xlCalculationAutomatic
            .StatusBar = False
        End If
    End With
End Sub

Public Sub Estado(ByVal paso As Long, ByVal texto As String)
    On Error Resume Next
    With ThisWorkbook.Worksheets(HOJA_INICIO)
        .Range("EstadoPaso" & paso).Value = texto
        .Range("FechaPaso" & paso).Value = Now
    End With
End Sub

Public Sub Avance(ByVal texto As String)
    Application.StatusBar = APP & ": " & texto
    DoEvents
End Sub

Public Function CarpetaExiste(ByVal r As String) As Boolean
    On Error Resume Next
    CarpetaExiste = (Len(r) > 0) And ((GetAttr(r) And vbDirectory) = vbDirectory)
End Function

Public Sub CreaCarpetas(ByVal r As String)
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

Public Function UltimaFila(ByVal ws As Worksheet, ByVal col As Long, Optional ByVal minimo As Long = 1) As Long
    Dim u As Long
    u = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If u < minimo Then u = minimo
    UltimaFila = u
End Function

Public Function UltimaFilaConc() As Long
    ' Ultima fila con datos en CONCENTRADO (por ID PAGO o LOTE)
    Dim ws As Worksheet, a As Long, b As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_CONC)
    a = ws.Cells(ws.Rows.Count, C_IDPAGO).End(xlUp).Row
    b = ws.Cells(ws.Rows.Count, C_LOTE).End(xlUp).Row
    If b > a Then a = b
    If a < FILA_ENC Then a = FILA_ENC
    UltimaFilaConc = a
End Function

Public Function AbrirLibro(ByVal ruta As String) As Workbook
    ' Abre un archivo de descarga en solo lectura
    Application.DisplayAlerts = False
    Set AbrirLibro = Workbooks.Open(Filename:=ruta, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True)
    Application.DisplayAlerts = True
End Function

Public Function BuscaFilaEnc(ByVal ws As Worksheet, ByVal maxFila As Long, ParamArray nombres() As Variant) As Long
    ' Regresa la primera fila (de 1 a maxFila) que contiene TODOS los encabezados dados
    Dim r As Long, k As Long, ok As Boolean
    For r = 1 To maxFila
        ok = True
        For k = LBound(nombres) To UBound(nombres)
            If ColumnaDe(ws, r, CStr(nombres(k))) = 0 Then ok = False: Exit For
        Next k
        If ok Then BuscaFilaEnc = r: Exit Function
    Next r
End Function

Public Function ColumnaDe(ByVal ws As Worksheet, ByVal fila As Long, ByVal lista As String) As Long
    ' Busca en la fila la primera columna cuyo encabezado sea alguno de la lista (separada por |)
    Dim nombres As Variant, k As Long, j As Long, ult As Long, h As String
    nombres = Split(lista, "|")
    ult = ws.Cells(fila, ws.Columns.Count).End(xlToLeft).Column
    For k = 0 To UBound(nombres)
        For j = 1 To ult
            h = ""
            If Not IsError(ws.Cells(fila, j).Value) Then h = Normaliza(CStr(ws.Cells(fila, j).Value))
            If Len(h) > 0 And h = Normaliza(CStr(nombres(k))) Then ColumnaDe = j: Exit Function
        Next j
    Next k
End Function

Public Function EmpresaDeReceptor(ByVal rfc As String, ByVal nombre As String) As String
    ' Usa la tabla EMPRESAS de CONFIG: primero por RFC, luego por razon social sin espacios
    Dim ws As Worksheet, r As Long, ini As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_CONFIG)
    ini = ws.Range("TablaEmpresas").Row + 1
    For r = ini To ini + 30
        If Len(CStr(ws.Cells(r, 1).Value)) = 0 Then Exit For
        If Len(rfc) > 0 And UCase$(Trim$(CStr(ws.Cells(r, 3).Value))) = UCase$(Trim$(rfc)) Then
            EmpresaDeReceptor = CStr(ws.Cells(r, 1).Value): Exit Function
        End If
    Next r
    For r = ini To ini + 30
        If Len(CStr(ws.Cells(r, 1).Value)) = 0 Then Exit For
        If SinEspacios(CStr(ws.Cells(r, 2).Value)) = SinEspacios(nombre) Then
            EmpresaDeReceptor = CStr(ws.Cells(r, 1).Value): Exit Function
        End If
    Next r
    EmpresaDeReceptor = ""
End Function

Public Function ColorEmpresa(ByVal clave As String) As Long
    Dim ws As Worksheet, r As Long, ini As Long
    Set ws = ThisWorkbook.Worksheets(HOJA_CONFIG)
    ini = ws.Range("TablaEmpresas").Row + 1
    ColorEmpresa = -1
    For r = ini To ini + 30
        If Len(CStr(ws.Cells(r, 1).Value)) = 0 Then Exit For
        If UCase$(CStr(ws.Cells(r, 1).Value)) = UCase$(clave) Then ColorEmpresa = ws.Cells(r, 4).Interior.Color: Exit Function
    Next r
End Function

Public Function FechaTexto(ByVal d As Variant) As String
    If IsEmpty(d) Then FechaTexto = "" Else FechaTexto = Format$(d, "dd-mm-yyyy")
End Function

Public Sub IrA(ByVal hoja As String)
    ThisWorkbook.Worksheets(hoja).Activate
    ThisWorkbook.Worksheets(hoja).Range("A1").Select
End Sub

Public Sub IrInicio(): IrA HOJA_INICIO: End Sub
Public Sub IrConfig(): IrA HOJA_CONFIG: End Sub
Public Sub IrConcentrado(): IrA HOJA_CONC: End Sub
Public Sub IrPortal(): IrA HOJA_PORTAL: End Sub
Public Sub IrCxp(): IrA HOJA_CXP: End Sub
Public Sub IrFacturas(): IrA HOJA_FACT: End Sub

Public Sub AbrirCarpetaReportes()
    Dim r As String
    r = ExpandeRuta(Cfg("Carpeta donde se guarda el reporte"))
    If Not CarpetaExiste(r) Then r = ExpandeRuta(Cfg("Carpeta alterna (si no hay red)"))
    CreaCarpetas r
    Shell "explorer.exe """ & r & """", vbNormalFocus
End Sub
