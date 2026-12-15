Attribute VB_Name = "modFacturas"
Option Explicit
'==============================================================
' Paso 4. Leer facturas XML
' Lee los XML (CFDI) de una carpeta, los registra en FACTURAS y
' asigna el UUID a las filas del CONCENTRADO por EMPRESA + CORTE + MONTO.
' Al asignar la factura marca ESTATUS PAGADO = PAGADO.
'==============================================================

Private Const F_FECHA As Long = 1
Private Const F_EMISOR As Long = 2
Private Const F_RFCE As Long = 3
Private Const F_RECEPTOR As Long = 4
Private Const F_RFCR As Long = 5
Private Const F_EMPRESA As Long = 6
Private Const F_UUID As Long = 7
Private Const F_SUB As Long = 8
Private Const F_TOTAL As Long = 9
Private Const F_CORTE As Long = 10
Private Const F_MONTO As Long = 11
Private Const F_DIF As Long = 12
Private Const F_RES As Long = 13
Private Const F_ARCH As Long = 14

Public Sub LeerFacturas()
    Dim carpeta As String, f As String, wsF As Worksheet, ya As Object, r As Long, dest As Long
    Dim nuevas As Long, noCfdi As Long, dat As Variant

    If UltimaFilaConc() < FILA_DATOS Then
        Aviso "El CONCENTRADO est" & ChrW(225) & " vac" & ChrW(237) & "o. Primero haz los pasos 1 a 3.", vbExclamation
        Exit Sub
    End If
    carpeta = ElegirCarpeta("Paso 4: elige la carpeta donde guardaste los XML de las facturas")
    If carpeta = "" Then Exit Sub

    On Error GoTo fallo
    Rapido True
    Set wsF = ThisWorkbook.Worksheets(HOJA_FACT)
    Set ya = CreateObject("Scripting.Dictionary")
    For r = 2 To UltimaFila(wsF, F_UUID, 1)
        If Len(CStr(wsF.Cells(r, F_UUID).Value)) > 0 Then ya(UCase$(CStr(wsF.Cells(r, F_UUID).Value))) = True
    Next r
    dest = UltimaFila(wsF, F_UUID, 1) + 1

    f = Dir(carpeta & "\*.xml")
    Do While Len(f) > 0
        Avance "leyendo " & f
        dat = LeeCFDI(carpeta & "\" & f)
        If IsEmpty(dat) Then
            noCfdi = noCfdi + 1
        ElseIf Not ya.Exists(UCase$(dat(5))) Then
            wsF.Cells(dest, F_FECHA).Value = dat(0)
            wsF.Cells(dest, F_EMISOR).Value = dat(1)
            wsF.Cells(dest, F_RFCE).Value = dat(2)
            wsF.Cells(dest, F_RECEPTOR).Value = dat(3)
            wsF.Cells(dest, F_RFCR).Value = dat(4)
            wsF.Cells(dest, F_EMPRESA).Value = EmpresaDeReceptor(CStr(dat(4)), CStr(dat(3)))
            wsF.Cells(dest, F_UUID).Value = UCase$(dat(5))
            wsF.Cells(dest, F_SUB).Value = dat(6)
            wsF.Cells(dest, F_TOTAL).Value = dat(7)
            wsF.Cells(dest, F_ARCH).Value = f
            ya(UCase$(dat(5))) = True
            nuevas = nuevas + 1
            dest = dest + 1
        End If
        f = Dir()
    Loop
    wsF.Columns(F_FECHA).NumberFormat = "dd-mm-yyyy"
    wsF.Columns(F_CORTE).NumberFormat = "dd-mm-yyyy"
    wsF.Range(wsF.Columns(F_SUB), wsF.Columns(F_TOTAL)).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"
    wsF.Range(wsF.Columns(F_MONTO), wsF.Columns(F_DIF)).NumberFormat = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* ""-""??_-;_-@_-"

    Dim resumen As String
    resumen = AsignarFacturas()
    Rapido False
    Estado 4, "Listo: " & (UltimaFila(wsF, F_UUID, 1) - 1) & " facturas"
    If gModoPrueba Then gBitacora = gBitacora & resumen & vbLf: Exit Sub
    IrFacturas
    Aviso "Le" & ChrW(237) & " " & nuevas & " facturas nuevas" & IIf(noCfdi > 0, " (" & noCfdi & " XML no eran facturas y se omitieron)", "") & "." & vbCrLf & vbCrLf & resumen, vbInformation
    Exit Sub
fallo:
    Rapido False
    Aviso "Ocurri" & ChrW(243) & " un problema al leer las facturas: " & Err.Description, vbCritical
End Sub

Private Function LeeCFDI(ByVal ruta As String) As Variant
    ' Regresa Array(fecha, emisor, rfcEmisor, receptor, rfcReceptor, uuid, subtotal, total) o Empty
    Dim doc As Object, raiz As Object, n As Object, c As Object
    Dim emi As String, rfcE As String, rec As String, rfcR As String, uuid As String
    On Error GoTo malo
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.async = False
    doc.validateOnParse = False
    If Not doc.Load(ruta) Then GoTo malo
    Set raiz = doc.DocumentElement
    If raiz Is Nothing Then GoTo malo
    If raiz.BaseName <> "Comprobante" Then GoTo malo
    For Each n In raiz.ChildNodes
        Select Case n.BaseName
            Case "Emisor"
                emi = Atributo(n, "Nombre"): rfcE = Atributo(n, "Rfc")
            Case "Receptor"
                rec = Atributo(n, "Nombre"): rfcR = Atributo(n, "Rfc")
            Case "Complemento"
                For Each c In n.ChildNodes
                    If c.BaseName = "TimbreFiscalDigital" Then uuid = Atributo(c, "UUID")
                Next c
        End Select
    Next n
    If Len(uuid) = 0 Then GoTo malo
    LeeCFDI = Array(AFecha(Atributo(raiz, "Fecha")), emi, rfcE, rec, rfcR, uuid, _
                    Val(Atributo(raiz, "SubTotal")), Val(Atributo(raiz, "Total")))
    Exit Function
malo:
    LeeCFDI = Empty
End Function

Private Function Atributo(ByVal n As Object, ByVal nombre As String) As String
    Dim a As Object
    Set a = n.Attributes.getNamedItem(nombre)
    If a Is Nothing Then Atributo = "" Else Atributo = CStr(a.Text)
End Function

Public Function AsignarFacturas() As String
    ' Cruza FACTURAS contra los grupos EMPRESA + FECHA DE CORTE del CONCENTRADO
    Dim wsC As Worksheet, wsF As Worksheet, grupos As Object, usados As Object, k As Variant
    Dim r As Long, uC As Long, uF As Long, clave As String, tol As Double
    Dim mejor As String, dif As Double, difMejor As Double, emp As String, tot As Double, subt As Double
    Dim filas As Variant, i As Long, sinFactura As String, sinGrupo As String, okN As Long

    Set wsC = ThisWorkbook.Worksheets(HOJA_CONC)
    Set wsF = ThisWorkbook.Worksheets(HOJA_FACT)
    ThisWorkbook.Worksheets(HOJA_CONC).Calculate
    tol = ANum(Cfg("Tolerancia para cuadrar (pesos)"))
    If tol <= 0 Then tol = 0.05
    uC = UltimaFilaConc()
    uF = UltimaFila(wsF, F_UUID, 1)

    ' Grupos: clave = EMPRESA|aaaammdd -> Array(suma, filas separadas por coma, corte)
    Set grupos = CreateObject("Scripting.Dictionary")
    For r = FILA_DATOS To uC
        If Len(CStr(wsC.Cells(r, C_EMPRESA).Value)) > 0 Then
            clave = UCase$(Trim$(CStr(wsC.Cells(r, C_EMPRESA).Value))) & "|" & Format$(wsC.Cells(r, C_CORTE).Value, "yyyymmdd")
            If grupos.Exists(clave) Then
                grupos(clave) = Array(grupos(clave)(0) + ANum(wsC.Cells(r, C_TOTAL).Value), grupos(clave)(1) & "," & r, grupos(clave)(2))
            Else
                grupos(clave) = Array(ANum(wsC.Cells(r, C_TOTAL).Value), CStr(r), wsC.Cells(r, C_CORTE).Value)
            End If
            ' Limpia la asignacion anterior
            wsC.Cells(r, C_UUID).Value = ""
            wsC.Cells(r, C_UUID).Interior.Pattern = xlNone
            If CStr(wsC.Cells(r, C_PAGADO).Value) = "PAGADO" Then wsC.Cells(r, C_PAGADO).Value = ""
        End If
    Next r

    Set usados = CreateObject("Scripting.Dictionary")
    For r = 2 To uF
        wsF.Range(wsF.Cells(r, F_CORTE), wsF.Cells(r, F_RES)).ClearContents
        wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, F_ARCH)).Interior.Pattern = xlNone
        emp = UCase$(Trim$(CStr(wsF.Cells(r, F_EMPRESA).Value)))
        tot = ANum(wsF.Cells(r, F_TOTAL).Value)
        subt = ANum(wsF.Cells(r, F_SUB).Value)
        mejor = "": difMejor = 1E+30
        If Len(emp) = 0 Then
            wsF.Cells(r, F_RES).Value = "EMPRESA NO RECONOCIDA (revisa la tabla EMPRESAS en CONFIG)"
            GoTo pinta
        End If
        For Each k In grupos.Keys
            If Left$(k, Len(emp) + 1) = emp & "|" And Not usados.Exists(k) Then
                dif = Abs(tot - grupos(k)(0))   ' Se cuadra con el TOTAL del XML (confirmado por el especialista)
                If dif < difMejor Then difMejor = dif: mejor = k
            End If
        Next k
        If Len(mejor) = 0 Then
            wsF.Cells(r, F_RES).Value = "SIN CORTE PARA ESTA EMPRESA (no hay pagos pendientes de factura)"
            GoTo pinta
        End If
        usados(mejor) = r
        wsF.Cells(r, F_CORTE).Value = grupos(mejor)(2)
        wsF.Cells(r, F_MONTO).Value = grupos(mejor)(0)
        wsF.Cells(r, F_DIF).Value = Round(tot - grupos(mejor)(0), 2)
        If difMejor <= tol Then
            wsF.Cells(r, F_RES).Value = "CUADRA"
            okN = okN + 1
        Else
            wsF.Cells(r, F_RES).Value = "REVISAR: el monto no cuadra"
        End If
        filas = Split(grupos(mejor)(1), ",")
        For i = 0 To UBound(filas)
            wsC.Cells(CLng(filas(i)), C_UUID).Value = wsF.Cells(r, F_UUID).Value
            wsC.Cells(CLng(filas(i)), C_PAGADO).Value = "PAGADO"
        Next i
pinta:
        If wsF.Cells(r, F_RES).Value = "CUADRA" Then
            wsF.Cells(r, F_RES).Interior.Color = RGB(198, 239, 206)
        Else
            wsF.Cells(r, F_RES).Interior.Color = RGB(255, 199, 206)
            sinGrupo = sinGrupo & vbCrLf & "  - " & wsF.Cells(r, F_EMPRESA).Value & " " & Format$(tot, "$#,##0.00") & ": " & wsF.Cells(r, F_RES).Value
        End If
    Next r

    For Each k In grupos.Keys
        If Not usados.Exists(k) Then
            sinFactura = sinFactura & vbCrLf & "  - " & Split(k, "|")(0) & " corte " & FechaTexto(grupos(k)(2)) & ": " & Format$(grupos(k)(0), "$#,##0.00")
            filas = Split(grupos(k)(1), ",")
            For i = 0 To UBound(filas)
                wsC.Cells(CLng(filas(i)), C_UUID).Interior.Color = RGB(255, 255, 0)
            Next i
        End If
    Next k

    AsignarFacturas = okN & " facturas cuadran con el CONCENTRADO." & _
        IIf(Len(sinGrupo) > 0, vbCrLf & vbCrLf & "REVISAR estas facturas:" & sinGrupo, "") & _
        IIf(Len(sinFactura) > 0, vbCrLf & vbCrLf & "Pagos que todav" & ChrW(237) & "a no tienen factura (amarillo en el CONCENTRADO):" & sinFactura, "")
End Function
