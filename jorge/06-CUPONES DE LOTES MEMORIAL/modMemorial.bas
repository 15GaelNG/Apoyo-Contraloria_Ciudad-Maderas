Attribute VB_Name = "modMemorial"
Option Explicit

' ============================================================
'  Reporte de cupones de lotes memorial
'  1) Revisión diaria del panel de Memorial
'  2) Concentrado semanal (corte jueves a miércoles)
' ============================================================

Public Const ST_APLICA As String = "APLICA"
Public Const ST_NOAPLICA As String = "NO APLICA"
Public Const ST_PAUSADO As String = "PAUSADO"
Public Const ST_COMPROBANTE As String = "REVISAR COMPROBANTE"
Public Const ST_REVISAR As String = "REVISAR"

Private Const HOJA_DIARIA As String = "REVISION DIARIA"
Private Const HOJA_CONC As String = "CONCENTRADO"
Private Const HOJA_NOAPL As String = "NO APLICAN"
Private Const HOJA_DRV_T As String = "PARA DRIVE TERRENOS"
Private Const HOJA_DRV_C As String = "PARA DRIVE CASAS"
Private Const HOJA_RES As String = "RESUMEN"

Private mArchivos As String

' ---------------- Configuración ----------------

Private mPaso As String

Private Function Cfg(ByVal nombre As String) As Variant
    Cfg = ThisWorkbook.Names("cfg_" & nombre).RefersToRange.Value
End Function

Private Function CfgFecha(ByVal nombre As String) As Variant
    CfgFecha = ParseFecha(Cfg(nombre))
End Function

Public Function FechaReporte() As Date
    Dim v As Variant
    v = CfgFecha("FechaReporte")
    If IsEmpty(v) Then FechaReporte = Date Else FechaReporte = v
End Function

Public Sub CalcularCorte(ByRef ini As Date, ByRef fin As Date)
    Dim v1 As Variant, v2 As Variant, d As Date
    v1 = CfgFecha("InicioCorte"): v2 = CfgFecha("FinCorte")
    If Not IsEmpty(v1) And Not IsEmpty(v2) Then
        ini = v1: fin = v2
        Exit Sub
    End If
    d = FechaReporte() - 1
    Do While Weekday(d) <> vbWednesday
        d = d - 1
    Loop
    fin = d
    ini = d - 6
End Sub

' ---------------- Carga de archivos ----------------

' Descarga del panel de Memorial (CRM > Memorial > Consulta de prospectos)
Private Sub CargarPanel(ByVal ruta As String, ByVal estatus As String, lista As Collection, porClave As Object, porNombre As Object)
    Dim wb As Workbook, d As Variant, h As Long, r As Long, org As String
    Dim cId As Long, cNom As Long, cLug As Long, cReg As Long, cAsesor As Long, cNomen As Long, cFol As Long, cCom As Long
    Dim rec As Object, lug As String, clave As String, n As Long, vistos As Object, cVal As Long, nNuevos As Long, com As String
    Set wb = AbrirLibro(ruta)
    d = DatosHoja(wb.Worksheets(1))
    wb.Close False
    org = "la descarga del panel (" & NombreArchivo(ruta) & ")"
    h = FilaEncabezado(d, Array("FOLIO CUPON", "LUGAR DE PROSPECCION", "ID PROSPECTO"))
    If h = 0 Then Err.Raise vbObjectError + 600, , "No encontré los encabezados del panel de Memorial (ID PROSPECTO, LUGAR DE PROSPECCIÓN, FOLIO CUPÓN) en " & NombreArchivo(ruta) & "."
    cId = Col(d, h, Array("ID PROSPECTO"), , True, org)
    cNom = Col(d, h, Array("NOMBRE"), , True, org)
    cLug = Col(d, h, Array("LUGAR DE PROSPECCION"), , True, org)
    cFol = Col(d, h, Array("FOLIO CUPON", "FOLIO"), , True, org)
    cReg = Col(d, h, Array("FECHA DE REGISTRO PROSPECTO", "FECHA DE REGISTRO"))
    cAsesor = Col(d, h, Array("ASESOR"))
    cNomen = Col(d, h, Array("NOMENCLATURA ORIGINAL", "NOMECLATURA PRODUCTO", "NOMENCLATURA PRODUCTO", "NOMENCLATURA"))
    cCom = Col(d, h, Array("COMENTARIOS VALIDACION CUPON", "COMENTARIOS"))
    cVal = Col(d, h, Array("VALIDACION CUPON"))
    Set vistos = NewDict
    For r = h + 1 To UBound(d, 1)
        lug = NormTxt(d(r, cLug))
        If lug = "CASAS" Or lug = "TERRENOS" Then
            If Not vistos.Exists(Txt(d(r, cId))) Then
                vistos.Add Txt(d(r, cId)), True
                Set rec = NewDict
                rec("estatusPanel") = estatus
                rec("origen") = lug
                rec("id") = Txt(d(r, cId))
                rec("nombre") = Txt(d(r, cNom))
                rec("registro") = ParseFecha(Celda(d, r, cReg))
                rec("asesor") = Txt(Celda(d, r, cAsesor))
                rec("folio") = Txt(d(r, cFol))
                rec("comentario") = Txt(Celda(d, r, cCom))
                rec("validacion") = Txt(Celda(d, r, cVal))
                ' Nuevo del día: el panel lo marca PENDIENTE POR VALIDAR y aún no tiene comentario de una revisión anterior
                com = NormTxt(rec("comentario"))
                If cVal > 0 Then
                    rec("nuevo") = (InStr(NormTxt(rec("validacion")), "PENDIENTE") > 0)
                Else
                    rec("nuevo") = (com = "" Or com = "N/A" Or com = "NA")
                End If
                If rec("nuevo") Then nNuevos = nNuevos + 1
                clave = NormLote(rec("folio"))
                If clave = "" And cNomen > 0 Then clave = NormLote(d(r, cNomen))
                rec("clave") = clave
                lista.Add rec
                If clave <> "" Then
                    If Not porClave.Exists(clave) Then porClave.Add clave, rec
                End If
                If Not porNombre.Exists(NormTxt(rec("nombre"))) Then porNombre.Add NormTxt(rec("nombre")), rec
                n = n + 1
            End If
        End If
    Next r
    mArchivos = mArchivos & "Panel (" & estatus & "): " & NombreArchivo(ruta) & " - " & n & " registros de casas y terrenos" & _
        IIf(estatus = "PENDIENTES/PAUSADOS", " (" & nNuevos & " nuevos por validar)", "") & vbLf
End Sub

' Identifica si un archivo es el reporte de terrenos o el de casas, sin importar en qué paso se eligió
Private Function TipoArchivo(ByVal ruta As String) As String
    Dim wb As Workbook, ws As Worksheet, d As Variant, nom As String, lc As Long
    ' Por nombre, sin abrir (el inventario pesa mucho)
    nom = NormTxt(NombreArchivo(ruta))
    If Left$(nom, 19) = "INVENTARIO DE LOTES" Then TipoArchivo = "TERRENOS": Exit Function
    If Left$(nom, 31) = "REPORTE DE CLIENTES FINALIZADOS" Then TipoArchivo = "CASAS": Exit Function
    Set wb = AbrirLibro(ruta)
    For Each ws In wb.Worksheets
        If NormTxt(ws.Name) = "FINALIZADOS" Then TipoArchivo = "CASAS MTO": Exit For
        lc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
        If lc < 2 Then lc = 2
        d = ws.Range(ws.Cells(1, 1), ws.Cells(15, lc)).Value
        If FilaEncabezado(d, Array("FECHA DE CONTRATADO", "ESTATUS CONTRATACION")) > 0 Then TipoArchivo = "TERRENOS": Exit For
        If FilaEncabezado(d, Array("ID LOTE")) > 0 Then TipoArchivo = "CASAS": Exit For
    Next ws
    wb.Close False
End Function

' Junta los archivos elegidos en los pasos de terrenos y casas y los manda al cargador que corresponde
' El archivo VALIDACIÓN MTO se carga antes que el reporte del sistema para que sus datos validados tengan prioridad
Private Sub RepartirArchivos(ByVal terrenos As Variant, ByVal casas As Variant, terOut As Collection, casOut As Collection)
    Dim f As Variant, tipo As String, mto As New Collection, sis As New Collection
    For Each f In ComoLista(terrenos)
        tipo = TipoArchivo(CStr(f))
        If tipo = "CASAS MTO" Then
            mto.Add CStr(f)
        ElseIf tipo = "CASAS" Then
            sis.Add CStr(f)
        Else
            terOut.Add CStr(f)
        End If
    Next f
    For Each f In ComoLista(casas)
        tipo = TipoArchivo(CStr(f))
        If tipo = "TERRENOS" Then
            terOut.Add CStr(f)
        ElseIf tipo = "CASAS MTO" Then
            mto.Add CStr(f)
        Else
            sis.Add CStr(f)
        End If
    Next f
    For Each f In mto
        casOut.Add f
    Next f
    For Each f In sis
        casOut.Add f
    Next f
End Sub

' Une dos selecciones de archivos (cada una puede venir vacía) en una sola lista
Private Function UnirArchivos(ByVal a As Variant, ByVal b As Variant) As Variant
    Dim c As Collection, f As Variant, r() As String, i As Long
    Set c = ComoLista(a)
    For Each f In ComoLista(b)
        c.Add f
    Next f
    If c.Count = 0 Then UnirArchivos = Empty: Exit Function
    ReDim r(1 To c.Count)
    For i = 1 To c.Count
        r(i) = c(i)
    Next i
    UnirArchivos = r
End Function

' Reporte de lotes contratados del CRM de terrenos
Private Sub CargarTerrenos(ByVal ruta As String, lista As Collection, porClave As Object, porNombre As Object)
    Dim wb As Workbook, ws As Worksheet, d As Variant, h As Long, r As Long, org As String, n As Long
    Dim cPro As Long, cCon As Long, cLot As Long, cTC As Long, cCli As Long, cSede As Long, cAsesor As Long
    Dim cGer As Long, cProc As Long, cCom As Long, cFC As Long, cFA As Long, cTV As Long
    Dim rec As Object, clave As String, nom As String
    Dim esInv As Boolean, cEst As Long, cPaso As Long, estTxt As String, base As String, tipo As String, paso As String, pp As Long
    Dim cDir As Long, cReu As Long, cFReu As Long, reu As String
    Set wb = AbrirLibro(ruta)
    For Each ws In wb.Worksheets
        d = DatosHoja(ws)
        h = FilaEncabezado(d, Array("FECHA DE CONTRATADO"))
        If h > 0 Then Exit For
        ' Inventario de lotes del sistema de terrenos
        h = FilaEncabezado(d, Array("ESTATUS CONTRATACION"))
        If h > 0 Then esInv = True: Exit For
    Next ws
    wb.Close False
    If h = 0 Then Err.Raise vbObjectError + 601, , "No reconocí " & NombreArchivo(ruta) & " como archivo de terrenos (no trae FECHA DE CONTRATADO ni ESTATUS CONTRATACIÓN)." & vbLf & vbLf & _
        "En el paso de terrenos va el Inventario de lotes o el reporte de Lotes contratados del sistema de terrenos. Si no lo tienes, cancela ese paso."
    If esInv Then org = "el inventario de lotes (" & NombreArchivo(ruta) & ")" Else org = "el reporte de lotes contratados (" & NombreArchivo(ruta) & ")"
    cLot = Col(d, h, Array("LOTE", "NOMENCLATURA LOTE", "NOMENCLATURA"), , True, org)
    If esInv Then
        cEst = Col(d, h, Array("ESTATUS"), , True, org)
        cPaso = Col(d, h, Array("ESTATUS CONTRATACION"))
    Else
        cFC = Col(d, h, Array("FECHA DE CONTRATADO"), , True, org)
    End If
    cFA = Col(d, h, Array("FECHA DE APARTADO"), , True, org)
    cCli = Col(d, h, Array("CLIENTE", "NOMBRE DEL CLIENTE", "NOMBRE CLIENTE"), , True, org)
    cPro = Col(d, h, Array("PROYECTO"))
    cCon = Col(d, h, Array("CONDOMINIO"))
    cTC = Col(d, h, Array("TIPO CONTRATO", "TIPO DE CONTRATO"))
    cSede = Col(d, h, Array("SEDE", "PLAZA"))
    cAsesor = Col(d, h, Array("ASESOR(ES)", "ASESORES", "ASESOR"))
    cGer = Col(d, h, Array("GERENTE"))
    If Not esInv Then cProc = Col(d, h, Array("PROCESO CONTRATACION", "PROCESO DE CONTRATACION", "ESTATUS DE CONTRATACION"))
    cCom = Col(d, h, Array("COMENTARIO"))
    cTV = Col(d, h, Array("TIPO DE VENTA", "TIPO VENTA"))
    If Not esInv Then
        ' Estado del domicilio del cliente (JALISCO, QRO...) y lotes reubicados
        cDir = Col(d, h, Array("DIRECCION"))
        cReu = Col(d, h, Array("REUBICACION"))
        cFReu = Col(d, h, Array("FECHA DE REUBICACION"))
    End If
    For r = h + 1 To UBound(d, 1)
        clave = NormLote(d(r, cLot))
        If clave <> "" Then
            Set rec = NewDict
            rec("origen") = "TERRENOS"
            rec("lote") = Txt(d(r, cLot))
            rec("clave") = clave
            rec("proyecto") = Txt(Celda(d, r, cPro))
            rec("condominio") = Txt(Celda(d, r, cCon))
            rec("tipoContrato") = Txt(Celda(d, r, cTC))
            rec("cliente") = Txt(d(r, cCli))
            rec("sede") = Txt(Celda(d, r, cSede))
            rec("asesores") = Txt(Celda(d, r, cAsesor))
            rec("gerente") = Txt(Celda(d, r, cGer))
            rec("proceso") = Txt(Celda(d, r, cProc))
            rec("comentario") = Txt(Celda(d, r, cCom))
            rec("fContratado") = ParseFecha(Celda(d, r, cFC))
            rec("fApartado") = ParseFecha(d(r, cFA))
            rec("tipoVenta") = Txt(Celda(d, r, cTV))
            rec("dom") = Txt(Celda(d, r, cDir))
            rec("domCRM") = True
            rec("urna") = ""
            rec("noAplica") = ""
            rec("reubicado") = ""
            reu = NormTxt(Celda(d, r, cReu))
            If reu <> "" And reu <> "NO APLICA" And reu <> "N/A" And reu <> "NA" Then
                rec("reubicado") = Txt(Celda(d, r, cReu)) & IIf(Txt(Celda(d, r, cFReu)) <> "" And NormTxt(Celda(d, r, cFReu)) <> "NO APLICA", " el " & Format(ParseFecha(Celda(d, r, cFReu)), "dd/mm/yyyy"), "")
            End If
            If esInv Then
                ' ESTATUS del inventario: "Contratado  Venta normal", "Apartado  Reestructura", "Dirección", "Disponible"...
                estTxt = Trim$(Txt(d(r, cEst)))
                pp = InStr(estTxt, "  ")
                If pp > 0 Then
                    base = Trim$(Left$(estTxt, pp - 1)): tipo = Trim$(Mid$(estTxt, pp))
                Else
                    base = estTxt: tipo = ""
                End If
                paso = Txt(Celda(d, r, cPaso))
                If NormTxt(paso) = "SIN ESPECIFICAR" Then paso = ""
                If Left$(NormTxt(base), 10) = "CONTRATADO" Then
                    rec("proceso") = "LOTE CONTRATADO"
                    rec("tipoVenta") = tipo
                    If InStr(NormTxt(base), "INTERCAMBIO") > 0 Then rec("tipoVenta") = "Intercambio"
                ElseIf NormTxt(base) = "DIRECCION" Or NormTxt(base) = "INTERCAMBIO" Or InStr(NormTxt(base), "DONACION") > 0 Then
                    rec("proceso") = "LOTE CONTRATADO"
                    rec("noAplica") = "Lote de " & base & " en inventario"
                ElseIf Left$(NormTxt(base), 10) = "DISPONIBLE" Then
                    rec("proceso") = "LOTE CONTRATADO"
                    rec("noAplica") = "Lote " & estTxt & " en inventario (liberado)"
                Else
                    rec("proceso") = "Inventario: " & base & IIf(tipo <> "", " - " & tipo, "") & IIf(paso <> "", " (paso " & paso & ")", "")
                End If
            End If
            If Not porClave.Exists(clave) Then
                porClave.Add clave, rec
                lista.Add rec
                n = n + 1
                nom = NormTxt(rec("cliente"))
                If nom <> "" Then
                    If porNombre.Exists(nom) Then porNombre(nom) = Empty Else porNombre.Add nom, clave
                End If
            End If
        End If
    Next r
    mArchivos = mArchivos & "Terrenos: " & NombreArchivo(ruta) & " - " & n & " lotes" & _
        IIf(esInv, " (inventario: sin fecha de contratado, no sirve para el corte semanal)", "") & vbLf
End Sub

' Archivo VALIDACIÓN MTO (casas): pestañas FINALIZADOS y EN PROCESO
Private Sub CargarCasas(ByVal ruta As String, lista As Collection, porClave As Object, enProceso As Object)
    Dim wb As Workbook, ws As Worksheet, wsP As Worksheet, d As Variant, h As Long, r As Long, org As String, n As Long
    Dim cLot As Long, cPro As Long, cCon As Long, cCli As Long, cFF As Long, cFA As Long, cDes As Long, cDom As Long
    Dim cUrna As Long, cFRM As Long, cAsesor As Long, cGer As Long, rec As Object, clave As String, k As Variant
    Dim cProc As Long, wsX As Worksheet, nEnProc As Long, aviso As String, domCRM As Boolean, nDup As Long
    Set wb = AbrirLibro(ruta)
    On Error Resume Next
    Set ws = wb.Worksheets("FINALIZADOS")
    Set wsP = wb.Worksheets("EN PROCESO")
    On Error GoTo 0
    If ws Is Nothing Then
        ' Reporte de clientes finalizados descargado del sistema: se usa la primera hoja con encabezados de lote
        For Each wsX In wb.Worksheets
            d = DatosHoja(wsX)
            If IsArray(d) Then
                If FilaEncabezado(d, Array("ID LOTE")) > 0 Then Set ws = wsX: Exit For
            End If
        Next wsX
    End If
    If ws Is Nothing Then
        wb.Close False
        Err.Raise vbObjectError + 602, , "El archivo " & NombreArchivo(ruta) & " no tiene la pestaña FINALIZADOS ni una hoja con la columna ID LOTE." & vbLf & _
            "Selecciona el archivo VALIDACIÓN MTO de casas o el Reporte de clientes finalizados del sistema."
    End If
    d = DatosHoja(ws)
    org = "la hoja " & ws.Name & " de " & NombreArchivo(ruta)
    h = FilaEncabezado(d, Array("ID LOTE", "URNA", "LOTE"))
    If h = 0 Then wb.Close False: Err.Raise vbObjectError + 603, , "No encontré los encabezados en " & org & "."
    cLot = Col(d, h, Array("LOTE"), , True, org)
    cPro = Col(d, h, Array("PROYECTO"))
    cCon = Col(d, h, Array("CONDOMINIO"))
    cCli = Col(d, h, Array("CLIENTE", "NOMBRE DEL CLIENTE", "NOMBRE CLIENTE", "NOMBRE"))
    ' La fecha es opcional: solo se usa para ubicar la casa en el corte semanal
    cFF = Col(d, h, Array("FECHA DE FORMALIZACION CONTROL", "FECHA DE FORMALIZACION", "FECHA DE CONTRATADO", "FECHA DE CONTRATACION", "FECHA DE FINALIZACION"))
    If cFF = 0 Then aviso = " (sin fecha de formalización: estas casas no se pueden ubicar en el corte semanal)"
    cFA = Col(d, h, Array("FECHA DE APARTADO CONTROL", "FECHA DE APARTADO", "FECHA APARTADO"))
    cDes = Col(d, h, Array("DESARROLLO"))
    ' DOM (archivo VALIDACIÓN MTO) o ESTADO del cliente (reporte del sistema); DOMICILIO es la dirección completa
    cDom = Col(d, h, Array("DOM", "ESTADO"))
    If cDom > 0 Then domCRM = (HdrKey(d(h, cDom)) = "ESTADO")
    cProc = Col(d, h, Array("PROCESO ACTUAL"))
    cUrna = Col(d, h, Array("URNA"))
    cAsesor = Col(d, h, Array("ASESOR", "ASESORES"))
    cGer = Col(d, h, Array("GERENTE"))
    If cUrna > 0 Then cFRM = Col(d, h, Array("FECHA DE REPORTE"), cUrna + 1)
    For r = h + 1 To UBound(d, 1)
        clave = NormLote(d(r, cLot))
        If clave <> "" And cProc > 0 Then
            ' En el reporte del sistema, un lote que no esté FINALIZADO se trata como en proceso
            If NormTxt(d(r, cProc)) <> "" And InStr(NormTxt(d(r, cProc)), "FINALIZADO") = 0 Then
                enProceso(clave) = True
                nEnProc = nEnProc + 1
                clave = ""
            End If
        End If
        If clave <> "" Then
            Set rec = NewDict
            rec("origen") = "CASAS"
            rec("lote") = Txt(d(r, cLot))
            rec("clave") = clave
            rec("proyecto") = Txt(Celda(d, r, cPro))
            rec("condominio") = Txt(Celda(d, r, cCon))
            rec("tipoContrato") = ""
            rec("cliente") = Txt(Celda(d, r, cCli))
            rec("sede") = ""
            rec("asesores") = Txt(Celda(d, r, cAsesor))
            rec("gerente") = Txt(Celda(d, r, cGer))
            rec("proceso") = "LOTE CONTRATADO"
            rec("comentario") = ""
            rec("fContratado") = ParseFecha(Celda(d, r, cFF))
            rec("fApartado") = ParseFecha(Celda(d, r, cFA))
            rec("tipoVenta") = ""
            rec("dom") = Txt(Celda(d, r, cDom))
            rec("domCRM") = domCRM
            rec("urna") = Txt(Celda(d, r, cUrna))
            rec("fRepMemorial") = Txt(Celda(d, r, cFRM))
            rec("archivo") = ruta
            If porClave.Exists(clave) Then
                If porClave(clave)("archivo") = ruta Then
                    ' lote repetido en el mismo archivo: se queda el registro más abajo (el más reciente)
                    For Each k In rec.Keys
                        porClave(clave)(k) = rec(k)
                    Next k
                Else
                    ' mismo lote en otro archivo (MTO + reporte del sistema): solo se completan los datos vacíos,
                    ' así se conserva lo validado en MTO (domicilio, URNA, fecha de formalización)
                    nDup = nDup + 1
                    If NormDom(porClave(clave)("dom")) = "" And NormDom(rec("dom")) <> "" Then
                        porClave(clave)("dom") = rec("dom")
                        porClave(clave)("domCRM") = rec("domCRM")
                    End If
                    For Each k In rec.Keys
                        If k <> "dom" And k <> "domCRM" And k <> "archivo" Then
                            If IsEmpty(porClave(clave)(k)) Then
                                porClave(clave)(k) = rec(k)
                            ElseIf VarType(porClave(clave)(k)) = vbString Then
                                If porClave(clave)(k) = "" Then porClave(clave)(k) = rec(k)
                            End If
                        End If
                    Next k
                End If
            Else
                porClave.Add clave, rec
                lista.Add rec
                n = n + 1
            End If
        End If
    Next r
    If Not wsP Is Nothing Then
        d = DatosHoja(wsP)
        h = FilaEncabezado(d, Array("ID LOTE", "LOTE"))
        If h > 0 Then
            cLot = Col(d, h, Array("LOTE"))
            If cLot > 0 Then
                For r = h + 1 To UBound(d, 1)
                    clave = NormLote(d(r, cLot))
                    If clave <> "" Then enProceso(clave) = True
                Next r
            End If
        End If
    End If
    wb.Close False
    mArchivos = mArchivos & "Casas: " & NombreArchivo(ruta) & " - " & n & IIf(nDup > 0, " finalizados nuevos (" & nDup & " ya venían en el otro archivo)", " finalizados") & ", " & IIf(wsP Is Nothing, nEnProc, enProceso.Count) & " en proceso" & aviso & vbLf
End Sub

' Descarga en Excel del Drive REPORTE LOTES MEMORIAL: pestañas BASE ...
Private Sub CargarDrive(ByVal ruta As String, drv As Object)
    Dim wb As Workbook, ws As Worksheet, d As Variant, h As Long, r As Long, n As Long, hojas As String
    Dim cLot As Long, cApl As Long, cCli As Long, cFR As Long, lote As String, base As String, apl As String
    Set wb = AbrirLibro(ruta)
    For Each ws In wb.Worksheets
        If Left$(NormTxt(ws.Name), 5) = "BASE " Then
            d = DatosHoja(ws)
            h = FilaEncabezado(d, Array("LOTE", "NOMENCLATURA LOTE SISTEMA", "NOMENCLATURA LOTE"))
            If h > 0 Then
                cLot = Col(d, h, Array("LOTE", "NOMENCLATURA LOTE SISTEMA", "NOMENCLATURA LOTE", "NOMENCLATURA"))
                cApl = Col(d, h, Array("APLICA PROMOCION DE URNA MEMORIAL", "APLICA PROMOCION", "APLICA"))
                cCli = Col(d, h, Array("NOMBRE DEL CLIENTE(S)", "NOMBRE DEL CLIENTE", "CLIENTE"))
                cFR = Col(d, h, Array("FECHA DE REPORTE", "FECHA"))
                hojas = hojas & ws.Name & ", "
                For r = h + 1 To UBound(d, 1)
                    lote = NormLote(d(r, cLot))
                    If lote <> "" Then
                        apl = NormTxt(Celda(d, r, cApl))
                        If cApl = 0 Or InStr(apl, "SI") > 0 Or InStr(apl, "VALIDADO") > 0 Then
                            base = ClaveBase(lote)
                            If Not drv.Exists(base) Then drv.Add base, New Collection
                            drv(base).Add Array(NormTxt(ws.Name), lote, Txt(Celda(d, r, cCli)), Txt(Celda(d, r, cFR)))
                            n = n + 1
                        End If
                    End If
                Next r
            End If
        End If
    Next ws
    wb.Close False
    If hojas = "" Then Err.Raise vbObjectError + 604, , "El archivo " & NombreArchivo(ruta) & " no tiene pestañas BASE (BASE TERRENOS, BASE CASAS...). Descarga el Drive REPORTE LOTES MEMORIAL como Excel."
    mArchivos = mArchivos & "Drive memorial: " & NombreArchivo(ruta) & " - " & n & " cupones en " & Left$(hojas, Len(hojas) - 2) & vbLf
End Sub

' Cupones ya registrados en el Drive para el mismo lote (en otras pestañas)
Private Function CuponesPrevios(drv As Object, ByVal origen As String, ByVal lote As String, ByRef yaRegistrado As Boolean, ByRef detalle As String) As Long
    Dim base As String, e As Variant, miHoja As String, n As Long
    yaRegistrado = False: detalle = ""
    If drv Is Nothing Then CuponesPrevios = -1: Exit Function
    If drv.Count = 0 Then CuponesPrevios = -1: Exit Function
    miHoja = "BASE " & origen
    base = ClaveBase(lote)
    If drv.Exists(base) Then
        For Each e In drv(base)
            If e(0) = miHoja And e(1) = lote Then
                yaRegistrado = True
            Else
                n = n + 1
                detalle = detalle & e(0) & " " & e(1) & IIf(e(3) <> "", " (" & e(3) & ")", "") & "; "
            End If
        Next e
    End If
    CuponesPrevios = n
End Function

' ---------------- Reglas ----------------

Private Function EsVerdad(rec As Object, ByVal k As String) As Boolean
    If rec.Exists(k) Then
        If VarType(rec(k)) = vbBoolean Then EsVerdad = rec(k)
    End If
End Function

' Domicilio del cliente normalizado: vacíos del sistema (N/A, SIN ESPECIFICAR...) cuentan como "sin dato"
Private Function NormDom(ByVal v As Variant) As String
    Dim s As String
    s = NormTxt(v)
    Select Case s
        Case "N/A", "NA", "#N/A", "N A", "SIN ESPECIFICAR", "SIN ASIGNAR", "SIN DATO", "0", "-"
            s = ""
    End Select
    If InStr(s, "QUERETARO") > 0 Then s = "QRO"
    NormDom = s
End Function

Public Sub Evaluar(rec As Object, ByVal nPrevios As Long, ByVal detPrevios As String, ByRef est As String, ByRef mot As String)
    Dim personas As String, p As Variant, tv As String, valida As String, fA As Variant, ini As Variant
    Dim estado As String, aplican As String, urna As String, dom As String, origen As String, cod As String, extra As String
    origen = rec("origen")
    est = "": mot = ""

    ' 1. Asesor o gerente de intercambio, donación, Postventa o Dirección
    personas = NormTxt(rec("asesores") & " " & rec("gerente"))
    For Each p In Split(Cfg("PalabrasExcluir"), ";")
        If NormTxt(p) <> "" Then
            If InStr(personas, NormTxt(p)) > 0 Then
                est = ST_NOAPLICA: mot = "Venta excluida: asesor o gerente contiene """ & Trim$(p) & """ (" & Trim$(rec("asesores") & " / " & rec("gerente")) & ")"
                Exit Sub
            End If
        End If
    Next p

    ' 2. Tipo de venta
    tv = NormTxt(rec("tipoVenta"))
    valida = NormTxt(Cfg("TipoVentaValido"))
    If tv <> "" Then
        If InStr(tv, "SIN ESPECIFICAR") > 0 Then
            est = ST_REVISAR: mot = "Tipo de venta sin especificar en el CRM"
            Exit Sub
        ElseIf InStr(tv, valida) = 0 Then
            est = ST_NOAPLICA: mot = "Tipo de venta: " & rec("tipoVenta")
            Exit Sub
        End If
    End If

    ' 3. Fecha de apartado dentro del criterio vigente
    fA = rec("fApartado")
    If origen = "CASAS" Then ini = CfgFecha("InicioCriterioCasas") Else ini = CfgFecha("InicioCriterioTerrenos")
    If Not IsEmpty(fA) And Not IsEmpty(ini) Then
        If fA < ini Then
            est = ST_REVISAR: mot = "Apartado el " & Format(fA, "dd/mm/yyyy") & ", antes del criterio vigente (" & Format(ini, "dd/mm/yyyy") & ")"
            Exit Sub
        End If
    End If

    ' 4. Máximo de cupones por lote
    If nPrevios >= CLng(Cfg("MaxCupones")) Then
        est = ST_NOAPLICA: mot = "Ya tiene " & nPrevios & " cupones registrados en el Drive: " & detPrevios
        Exit Sub
    End If

    ' 5. Casas: decisión ya registrada en el archivo de validación
    urna = NormTxt(rec("urna"))
    dom = NormDom(rec("dom"))
    If origen = "CASAS" Then
        If InStr(urna, "NO APLICA") > 0 Then
            est = ST_NOAPLICA: mot = "VALIDACIÓN MTO: URNA = NO APLICA" & IIf(dom <> "", " (DOM: " & rec("dom") & ")", "")
            Exit Sub
        ElseIf InStr(urna, "SI APLICA") > 0 Or urna = "APLICA" Then
            est = ST_APLICA: mot = "VALIDACIÓN MTO: URNA = SI APLICA" & IIf(dom <> "", " (DOM: " & rec("dom") & ")", "")
            Exit Sub
        End If
    End If

    ' 6. Plaza del proyecto
    estado = EstadoDe(rec("clave"), rec("proyecto"))
    cod = CodProyecto(rec("clave"), rec("proyecto"))
    aplican = ";" & NormTxt(Replace(Cfg("EstadosQueAplican"), " ", "")) & ";"
    extra = ";" & NormTxt(Replace(Cfg("ProyectosQRO"), " ", "")) & ";"
    If estado <> "" And InStr(aplican, ";" & estado & ";") > 0 Then
        est = ST_APLICA: mot = "Proyecto de Querétaro (" & cod & "): aplica sin revisar comprobante"
    ElseIf cod <> "" And InStr(extra, ";" & cod & ";") > 0 Then
        est = ST_APLICA: mot = "Desarrollo que cuenta como Querétaro según CRITERIOS (" & cod & "): aplica sin revisar comprobante"
    End If
    If est = ST_APLICA Then
        If rec.Exists("reubicado") Then
            If rec("reubicado") <> "" Then est = ST_REVISAR: mot = "Lote " & rec("reubicado") & ": confirmar que no recibió cupón en el lote original. " & mot
        End If
        Exit Sub
    End If

    ' 7. Proyecto foráneo: depende del comprobante de domicilio
    If InStr(dom, "CARTA") > 0 Then
        est = ST_NOAPLICA: mot = "Proyecto foráneo con carta domicilio"
    ElseIf dom = "QRO" Or InStr(dom, "QUERETARO") > 0 Then
        est = ST_APLICA: mot = "Proyecto foráneo (" & estado & ") con domicilio en Querétaro"
    ElseIf dom <> "" And EsVerdad(rec, "domCRM") Then
        ' El estado capturado en el CRM no siempre coincide con el comprobante: se revisa a mano
        est = ST_COMPROBANTE: mot = "Proyecto foráneo (" & estado & "): el CRM registra domicilio en " & rec("dom") & "; confirmar con el comprobante de domicilio"
    ElseIf dom <> "" Then
        est = ST_NOAPLICA: mot = "Proyecto foráneo (" & estado & ") con domicilio fuera de Querétaro: " & rec("dom")
    Else
        est = ST_COMPROBANTE: mot = "Proyecto foráneo (" & estado & "): revisar comprobante de domicilio en CRM > Clientes > Documentación"
    End If
End Sub

' ============================================================
'  1) REVISIÓN DIARIA
' ============================================================

Public Sub BotonRevisionDiaria()
    Dim fPanel As Variant, fTer As Variant, fMto As Variant, fSis As Variant, fDrv As Variant
    fPanel = ElegirArchivos("1 de 5: descarga del panel de Memorial con estatus PENDIENTES / PAUSADOS" & vbLf & "(CRM > Memorial > Consulta de prospectos > Excel).")
    If IsEmpty(fPanel) Then Exit Sub
    fTer = ElegirArchivos("2 de 5: terrenos: Inventario de lotes (puedes elegir varios a la vez) o reporte de Lotes contratados del sistema de terrenos." & vbLf & "Si no lo tienes o no hay terrenos en el panel, cancela.")
    fMto = ElegirArchivos("3 de 5: casas: archivo VALIDACIÓN MTO (pestañas FINALIZADOS y EN PROCESO)." & vbLf & "Cancela si no lo vas a usar.")
    fSis = ElegirArchivos("4 de 5: casas: Reporte de clientes finalizados descargado del sistema de casas." & vbLf & "Cancela si no lo vas a usar.")
    fDrv = ElegirArchivos("5 de 5 (opcional): descarga en Excel del Drive REPORTE LOTES MEMORIAL, para revisar el máximo de cupones por lote." & vbLf & "Cancela para omitir.")
    RevisionDiaria fPanel, fTer, UnirArchivos(fMto, fSis), fDrv, False
End Sub

Public Sub RevisionDiaria(ByVal panel As Variant, ByVal terrenos As Variant, ByVal casas As Variant, ByVal drive As Variant, Optional ByVal silencioso As Boolean = False)
    Dim t0 As Double, f As Variant, lista As New Collection, pClave As Object, pNombre As Object
    Dim terL As New Collection, ter As Object, terNom As Object, casL As New Collection, casF As Object, casP As Object, drv As Object
    Dim rec As Object, crm As Object, filas As New Collection, est As String, mot As String
    Dim nPrev As Long, yaReg As Boolean, det As String, hayTer As Boolean, hayCas As Boolean, k As Variant
    Dim cuenta As Object, ws As Worksheet, ses As Boolean, fTerL As Collection, fCasL As Collection

    t0 = Timer
    mArchivos = ""
    mPaso = ""
    ses = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo fallo

    Set pClave = NewDict: Set pNombre = NewDict
    Set ter = NewDict: Set terNom = NewDict: Set casF = NewDict: Set casP = NewDict: Set drv = NewDict
    For Each f In ComoLista(panel)
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarPanel CStr(f), "PENDIENTES/PAUSADOS", lista, pClave, pNombre
    Next f
    Set fTerL = New Collection: Set fCasL = New Collection
    RepartirArchivos terrenos, casas, fTerL, fCasL
    For Each f In fTerL
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarTerrenos CStr(f), terL, ter, terNom
        hayTer = True
    Next f
    For Each f In fCasL
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarCasas CStr(f), casL, casF, casP
        hayCas = True
    Next f
    For Each f In ComoLista(drive)
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarDrive CStr(f), drv
    Next f

    mPaso = "revisando los lotes"
    Set cuenta = NewDict
    For Each rec In lista
        Set crm = Nothing
        est = "": mot = "": nPrev = -1: det = ""
        If rec("origen") = "TERRENOS" Then
            If rec("clave") <> "" Then
                If ter.Exists(rec("clave")) Then Set crm = ter(rec("clave"))
            ElseIf terNom.Exists(NormTxt(rec("nombre"))) Then
                If Not IsEmpty(terNom(NormTxt(rec("nombre")))) Then Set crm = ter(terNom(NormTxt(rec("nombre"))))
            End If
            If crm Is Nothing Then
                If rec("clave") = "" Then
                    est = ST_PAUSADO: mot = "El panel no trae nomenclatura de lote (" & rec("folio") & "): no se puede validar"
                ElseIf hayTer Then
                    est = ST_PAUSADO: mot = "No aparece en el archivo de terrenos: aún no se contrata"
                Else
                    est = ST_REVISAR: mot = "No se cargó el archivo de terrenos (inventario o lotes contratados)"
                End If
            ElseIf crm("noAplica") <> "" Then
                est = ST_NOAPLICA: mot = crm("noAplica")
            ElseIf NormTxt(crm("proceso")) <> "" And InStr(NormTxt(crm("proceso")), "CONTRATADO") = 0 Then
                est = ST_PAUSADO: mot = "Proceso de contratación: " & crm("proceso")
            End If
        Else
            If casF.Exists(rec("clave")) Then
                Set crm = casF(rec("clave"))
            ElseIf casP.Exists(rec("clave")) Then
                est = ST_PAUSADO: mot = "Aún en proceso de contratación (pestaña EN PROCESO)"
            ElseIf hayCas Then
                est = ST_PAUSADO: mot = "No aparece en FINALIZADOS ni en EN PROCESO del archivo de casas"
            Else
                est = ST_REVISAR: mot = "No se cargó el archivo VALIDACIÓN MTO de casas"
            End If
        End If

        If Not crm Is Nothing And est = "" Then
            nPrev = CuponesPrevios(drv, rec("origen"), crm("clave"), yaReg, det)
            Evaluar crm, IIf(nPrev < 0, 0, nPrev), det, est, mot
            If Not NombresCoinciden(rec("nombre"), crm("cliente")) Then
                est = ST_REVISAR: mot = "El cliente del panel no coincide con el del CRM. " & mot
            End If
            If yaReg Then mot = mot & " | Ya está registrado en el Drive"
        End If

        cuenta(est) = cuenta(est) + 1
        If crm Is Nothing Then
            filas.Add Array(rec("id"), IIf(rec("nuevo"), "NUEVO", ""), rec("origen"), rec("folio"), IIf(rec("folio") Like "[A-Z]-*-*-*", Mid$(rec("folio"), 3), rec("folio")), CodProyecto(rec("clave"), ""), rec("nombre"), "", _
                rec("registro"), Empty, Empty, "", rec("asesor"), "", rec("comentario"), est, mot, est, "")
        Else
            filas.Add Array(rec("id"), IIf(rec("nuevo"), "NUEVO", ""), rec("origen"), rec("folio"), crm("lote"), CodProyecto(crm("clave"), crm("proyecto")), rec("nombre"), crm("cliente"), _
                rec("registro"), crm("fApartado"), crm("fContratado"), crm("tipoVenta"), Trim$(crm("asesores") & " / " & crm("gerente")), _
                IIf(nPrev < 0, "", nPrev), rec("comentario"), est, mot, est, "")
        End If
    Next rec

    Set ws = HojaLimpia(HOJA_DIARIA)
    Titulo ws, "Revisión diaria del panel de Memorial - " & Format(Date, "dd/mm/yyyy"), _
        "Cambia la columna DECISIÓN FINAL si no estás de acuerdo con la sugerencia; después usa ""Guardar autorizados e incidencias"". NUEVO = apareció hoy por validar en el panel."
    EscribirTabla ws, 4, Array("ID PROSPECTO", "NUEVO", "ORIGEN", "FOLIO CUPÓN", "LOTE", "PROYECTO", "CLIENTE (PANEL)", "CLIENTE (CRM)", _
        "FECHA REGISTRO PANEL", "FECHA DE APARTADO", "FECHA DE CONTRATADO", "TIPO DE VENTA", "ASESOR / GERENTE", "CUPONES PREVIOS (DRIVE)", _
        "COMENTARIO EN PANEL", "ESTATUS SUGERIDO", "MOTIVO", "DECISIÓN FINAL", "COMENTARIOS"), filas, 16
    ws.Columns(2).ColumnWidth = 9
    ws.Columns(17).ColumnWidth = 60
    ws.Columns(17).WrapText = True
    ws.Columns(18).Interior.color = RGB(242, 248, 244)
    ws.Cells(4, 18).Interior.color = RGB(31, 78, 61)
    If filas.Count > 0 Then
        ws.Range(ws.Cells(5, 2), ws.Cells(4 + filas.Count, 2)).FormatConditions.Delete
        With ws.Range(ws.Cells(5, 2), ws.Cells(4 + filas.Count, 2)).FormatConditions.Add(Type:=1, Operator:=3, Formula1:="=""NUEVO""")
            .Interior.color = RGB(255, 235, 156)
            .Font.Bold = True
        End With
    End If
    Congelar ws, 4

    EscribirResumen "Revisión diaria", t0, cuenta, lista.Count, "", ""
    Application.ScreenUpdating = ses
    ws.Activate
    If Not silencioso Then
        MsgBox "Revisión lista: " & lista.Count & " lotes de casas y terrenos en el panel (" & ContarNuevos(lista) & " nuevos por validar, marcados en amarillo)." & vbLf & vbLf & TextoCuenta(cuenta) & vbLf & _
               "Revisa los marcados REVISAR, valida en el CRM los APLICA y después guarda los archivos.", vbInformation, "Revisión diaria"
    End If
    Exit Sub
fallo:
    Application.ScreenUpdating = ses
    If silencioso Then ThisWorkbook.Worksheets("Config").Range("E1").Value = "ERROR: " & Err.Description: Exit Sub
    MsgBox Err.Description & vbLf & vbLf & "Paso: " & mPaso, vbExclamation, "No se pudo completar la revisión"
End Sub

Private Function ContarNuevos(lista As Collection) As Long
    Dim rec As Object
    For Each rec In lista
        If EsVerdad(rec, "nuevo") Then ContarNuevos = ContarNuevos + 1
    Next rec
End Function

Public Sub BotonGuardarDiaria(Optional ByVal silencioso As Boolean = False)
    Dim ws As Worksheet, d As Variant, h As Long, r As Long, cDecision As Long, aut As New Collection, inc As New Collection
    Dim c As Long, fila() As Variant, rutaA As String, rutaI As String
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_DIARIA)
    On Error GoTo fallo
    If ws Is Nothing Then MsgBox "Primero corre la revisión diaria.", vbExclamation: Exit Sub
    d = DatosHoja(ws)
    h = 4
    cDecision = Col(d, h, Array("DECISION FINAL"), , True, "la hoja " & HOJA_DIARIA)
    For r = h + 1 To UBound(d, 1)
        If Txt(d(r, 1)) <> "" Then
            ReDim fila(0 To UBound(d, 2) - 1)
            For c = 1 To UBound(d, 2)
                fila(c - 1) = d(r, c)
            Next c
            If NormTxt(d(r, cDecision)) = ST_APLICA Then aut.Add fila Else inc.Add fila
        End If
    Next r
    rutaA = GuardarLista(d, h, aut, "Memorial autorizados " & Format(Date, "dd-mm-yyyy"), cDecision)
    rutaI = GuardarLista(d, h, inc, "Incidencias prospectos memorial " & Format(Date, "dd-mm-yyyy"), cDecision)
    If Not silencioso Then MsgBox "Archivos guardados:" & vbLf & vbLf & aut.Count & " autorizados: " & rutaA & vbLf & vbLf & inc.Count & " incidencias: " & rutaI, vbInformation, "Guardar"
    Exit Sub
fallo:
    If silencioso Then ThisWorkbook.Worksheets("Config").Range("E1").Value = "ERROR: " & Err.Description: Exit Sub
    MsgBox Err.Description, vbExclamation
End Sub

Private Function GuardarLista(d As Variant, ByVal h As Long, filas As Collection, ByVal nombre As String, ByVal colEst As Long) As String
    Dim wb As Workbook, ws As Worksheet, enc() As Variant, c As Long, ruta As String
    ReDim enc(0 To UBound(d, 2) - 1)
    For c = 1 To UBound(d, 2)
        enc(c - 1) = d(h, c)
    Next c
    Set wb = Workbooks.Add(-4167)
    Set ws = wb.Worksheets(1)
    ws.Name = "Lotes"
    EscribirTabla ws, 1, enc, filas, colEst
    ruta = CarpetaSalidas() & "\" & nombre & ".xlsx"
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=ruta, FileFormat:=51
    Application.DisplayAlerts = True
    wb.Close False
    GuardarLista = ruta
End Function

' ============================================================
'  2) CONCENTRADO SEMANAL (JUEVES)
' ============================================================

Public Sub BotonConcentrado()
    Dim fTer As Variant, fCas As Variant, fMto As Variant, fSis As Variant, fPen As Variant, fAut As Variant, fDrv As Variant, ini As Date, fin As Date
    CalcularCorte ini, fin
    If MsgBox("Corte: lotes contratados del " & Format(ini, "dddd dd/mm/yyyy") & " al " & Format(fin, "dddd dd/mm/yyyy") & "." & vbLf & _
              "(Se puede cambiar en la hoja Config.)" & vbLf & vbLf & "¿Continuar?", vbQuestion + vbOKCancel, "Concentrado del jueves") <> vbOK Then Exit Sub
    fTer = ElegirArchivos("1 de 6: terrenos: reporte de Lotes contratados del sistema de terrenos (trae la fecha de contratado para el corte). Cancela si no lo tienes.")
    fMto = ElegirArchivos("2 de 6: casas: archivo VALIDACIÓN MTO (entran las casas con FECHA DE REPORTE = PENDIENTE). Cancela si no lo vas a usar.")
    fSis = ElegirArchivos("3 de 6: casas: Reporte de clientes finalizados descargado del sistema de casas. Cancela si no lo vas a usar.")
    fCas = UnirArchivos(fMto, fSis)
    fPen = ElegirArchivos("4 de 6: descarga del panel de Memorial con estatus PENDIENTES / PAUSADOS.")
    fAut = ElegirArchivos("5 de 6: descarga del panel de Memorial con estatus AUTORIZADOS.")
    fDrv = ElegirArchivos("6 de 6 (opcional): descarga en Excel del Drive REPORTE LOTES MEMORIAL. Cancela para omitir.")
    If IsEmpty(fTer) And IsEmpty(fCas) Then MsgBox "Se necesita al menos el reporte de terrenos o el de casas.", vbExclamation: Exit Sub
    ConcentradoSemanal fTer, fCas, fPen, fAut, fDrv, False
End Sub

Public Sub ConcentradoSemanal(ByVal terrenos As Variant, ByVal casas As Variant, ByVal panelPend As Variant, ByVal panelAut As Variant, _
                              ByVal drive As Variant, Optional ByVal silencioso As Boolean = False)
    Dim t0 As Double, ini As Date, fin As Date, fRep As Date, f As Variant, ses As Boolean, fTerL As Collection, fCasL As Collection
    Dim terL As New Collection, ter As Object, terNom As Object, casL As New Collection, casF As Object, casP As Object, drv As Object
    Dim pend As New Collection, pendC As Object, pendN As Object, aut As New Collection, autC As Object, autN As Object
    Dim conc As New Collection, noApl As New Collection, dT As New Collection, dC As New Collection
    Dim rec As Object, est As String, mot As String, nPrev As Long, yaReg As Boolean, det As String
    Dim sist As String, estCup As String, folio As String, obs As String, monto As Variant, aplTxt As String
    Dim cuenta As Object, fueraCorte As Long, noContratados As Long, porValidar As Long, sinSistema As Long
    Dim grupos As Variant, g As Variant, ws As Worksheet, ase As Variant, i As Long, enCorte As Boolean, frm As String, yaRep As Long, pendMto As Long

    t0 = Timer
    mArchivos = ""
    mPaso = ""
    ses = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo fallo
    mPaso = "leyendo las fechas de Config"
    fRep = FechaReporte()
    CalcularCorte ini, fin

    Set ter = NewDict: Set terNom = NewDict: Set casF = NewDict: Set casP = NewDict: Set drv = NewDict
    Set pendC = NewDict: Set pendN = NewDict: Set autC = NewDict: Set autN = NewDict
    Set fTerL = New Collection: Set fCasL = New Collection
    RepartirArchivos terrenos, casas, fTerL, fCasL
    For Each f In fTerL
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarTerrenos CStr(f), terL, ter, terNom
    Next f
    For Each f In fCasL
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarCasas CStr(f), casL, casF, casP
    Next f
    For Each f In ComoLista(panelPend)
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarPanel CStr(f), "PENDIENTES/PAUSADOS", pend, pendC, pendN
    Next f
    For Each f In ComoLista(panelAut)
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarPanel CStr(f), "AUTORIZADOS", aut, autC, autN
    Next f
    For Each f In ComoLista(drive)
        mPaso = "leyendo " & NombreArchivo(CStr(f))
        CargarDrive CStr(f), drv
    Next f

    mPaso = "revisando los lotes"
    Set cuenta = NewDict
    grupos = Array(terL, casL)
    For Each g In grupos
        For Each rec In g
            ' Casas con VALIDACIÓN MTO: entran las que tienen FECHA DE REPORTE = PENDIENTE (como filtra Gabriela),
            ' sin importar la fecha; las que ya tienen fecha de reporte ya se reportaron.
            ' Sin esa columna (reporte del sistema) y terrenos: fecha de contratado dentro del corte.
            enCorte = False
            frm = ""
            If rec("origen") = "CASAS" And rec.Exists("fRepMemorial") Then frm = NormTxt(rec("fRepMemorial"))
            If frm <> "" Then
                If InStr(frm, "PENDIENTE") > 0 Then enCorte = True: pendMto = pendMto + 1 Else yaRep = yaRep + 1
            ElseIf Not IsEmpty(rec("fContratado")) Then
                enCorte = (rec("fContratado") >= ini And rec("fContratado") <= fin)
            End If
            If Not enCorte Then
                fueraCorte = fueraCorte + 1
            ElseIf NormTxt(rec("proceso")) <> "" And InStr(NormTxt(rec("proceso")), "CONTRATADO") = 0 Then
                noContratados = noContratados + 1
            Else
                nPrev = CuponesPrevios(drv, rec("origen"), rec("clave"), yaReg, det)
                Evaluar rec, IIf(nPrev < 0, 0, nPrev), det, est, mot
                cuenta(est) = cuenta(est) + 1
                If est = ST_NOAPLICA Then
                    noApl.Add Array(rec("origen"), CodProyecto(rec("clave"), rec("proyecto")), rec("condominio"), rec("lote"), rec("cliente"), _
                                    rec("fContratado"), rec("fApartado"), rec("tipoVenta"), mot)
                Else
                    ' Situación en el panel de Memorial
                    sist = "NO": estCup = "": folio = "": monto = Empty: obs = "NO SE ENCUENTRA EN SISTEMA CRM"
                    If autC.Exists(rec("clave")) Then
                        sist = "SI": estCup = "AUTORIZADO": folio = autC(rec("clave"))("folio"): monto = Cfg("MontoCupon")
                        obs = "Ya validado en la revisión diaria"
                    ElseIf pendC.Exists(rec("clave")) Then
                        sist = "SI": estCup = "NO REDIMIDO": folio = pendC(rec("clave"))("folio"): monto = Cfg("MontoCupon")
                        obs = "Pendiente: validar el cupón en el panel de Memorial"
                        If est = ST_APLICA Then porValidar = porValidar + 1
                    Else
                        sinSistema = sinSistema + 1
                    End If
                    If est = ST_APLICA Then aplTxt = "VALIDADO CONTRALORIA" Else aplTxt = "PENDIENTE POR VALIDAR"
                    If yaReg Then obs = obs & " | Ya registrado en el Drive"
                    conc.Add Array(fRep, sist, rec("origen"), rec("origen"), CodProyecto(rec("clave"), rec("proyecto")), rec("condominio"), _
                                   rec("lote"), "", "", rec("cliente"), rec("fContratado"), rec("fApartado"), "", "", aplTxt, monto, estCup, folio, obs, _
                                   est & ": " & mot)
                    If est = ST_APLICA And Not yaReg Then
                        If rec("origen") = "TERRENOS" Then
                            ase = Split(Replace(Replace(Replace(rec("asesores"), vbLf, ","), ";", ","), "/", ","), ",")
                            dT.Add Array(fRep, CodProyecto(rec("clave"), rec("proyecto")), rec("condominio"), rec("lote"), _
                                         IIf(rec("tipoContrato") = "", "NA", rec("tipoContrato")), rec("cliente"), "", rec("fContratado"), rec("fApartado"), _
                                         UCase$(rec("sede")), Parte(ase, 0), "NA", Parte(ase, 1), "NA", Parte(ase, 2), "NA", rec("gerente"), _
                                         IIf(rec("proceso") = "", "LOTE CONTRATADO", rec("proceso")), rec("tipoVenta"), "SI APLICA", Cfg("TextoComentario"))
                        Else
                            dC.Add Array(fRep, CodProyecto(rec("clave"), rec("proyecto")), rec("condominio"), rec("lote"), rec("cliente"), _
                                         rec("fContratado"), rec("fApartado"), IIf(NormDom(rec("dom")) = "", "QRO", NormDom(rec("dom"))), "SI APLICA", mot)
                        End If
                    End If
                End If
            End If
        Next rec
    Next g

    ' Concentrado
    Set ws = HojaLimpia(HOJA_CONC)
    Titulo ws, "Concentrado memorial al " & Format(fRep, "dd/mm/yyyy") & "  -  corte del " & Format(ini, "dd/mm/yyyy") & " al " & Format(fin, "dd/mm/yyyy"), _
        "Terrenos y casas contratados en el corte que aplican o están por revisar. Los REVISAR se deciden a mano antes de guardar."
    EscribirTabla ws, 4, Array("Fecha Correo", "Sistema Prospectos", "ORIGEN", "MEDIO DE VALIDACION", "Proyecto", "Condominio", _
        "Nomenclatura Lote sistema", "Nomenclatura OOAM/SEGUROS", "CASA?", "Nombre del cliente(s)", "Fecha de contratado", "Fecha de apartado", _
        "RESIDENCIA", "DESARROLLO", "¿Aplica promocion de Urna/Memorial?", "MONTO", "ESTATUS CUPÓN", "CUPÓN", "OBSERVACIONES", "ESTATUS Y MOTIVO (MACRO)"), conc, 15
    ws.Columns(16).NumberFormat = "$#,##0"
    ws.Columns(20).ColumnWidth = 70
    Congelar ws, 4

    Set ws = HojaLimpia(HOJA_NOAPL)
    Titulo ws, "Lotes del corte que no aplican", "No pasan al concentrado. Revisa el motivo por si hay un caso especial."
    EscribirTabla ws, 4, Array("ORIGEN", "PROYECTO", "CONDOMINIO", "LOTE", "CLIENTE", "FECHA DE CONTRATADO", "FECHA DE APARTADO", "TIPO DE VENTA", "MOTIVO"), noApl
    ws.Columns(9).ColumnWidth = 70
    Congelar ws, 4

    Set ws = HojaLimpia(HOJA_DRV_T)
    Titulo ws, "Filas para pegar en el Drive REPORTE LOTES MEMORIAL - pestaña BASE TERRENOS", "Solo los terrenos que aplican y no están ya en el Drive. Copia desde la fila 5."
    EscribirTabla ws, 4, Array("Fecha de Reporte", "Proyecto", "Condominio", "Lote", "Tipo de Contrato", "Nombre del cliente(s)", "Copropietarios", _
        "Fecha de contratado", "Fecha de apartado", "Plaza", "Asesor 1", "Ubicacion Asesor 1", "Asesor 2", "Ubicacion Asesor 2", "Asesor 3", _
        "Ubicacion Asesor 3", "Gerente", "Estatus de Contratacion", "TIPO DE VENTA", "¿Aplica promocion de Urna/Memorial?", "Comentarios"), dT, 20

    Set ws = HojaLimpia(HOJA_DRV_C)
    Titulo ws, "Filas para pegar en el Drive REPORTE LOTES MEMORIAL - pestaña BASE CASAS", "Solo las casas que aplican y no están ya en el Drive. Verifica el orden de columnas contra la pestaña BASE CASAS."
    EscribirTabla ws, 4, Array("Fecha de Reporte", "Proyecto", "Condominio", "Lote", "Nombre del cliente(s)", "Fecha de contratado", "Fecha de apartado", _
        "Domicilio", "¿Aplica promocion de Urna/Memorial?", "Comentarios"), dC, 9

    EscribirResumen "Concentrado semanal", t0, cuenta, conc.Count + noApl.Count, _
        "Corte: " & Format(ini, "dd/mm/yyyy") & " al " & Format(fin, "dd/mm/yyyy") & " | Fecha de reporte: " & Format(fRep, "dd/mm/yyyy"), _
        "Fuera del corte: " & fueraCorte & " | En el corte sin proceso contratado: " & noContratados & vbLf & _
        "Casas con FECHA DE REPORTE = PENDIENTE en VALIDACIÓN MTO: " & pendMto & " (ya reportadas antes: " & yaRep & ")" & vbLf & _
        "Cupones por validar en el panel: " & porValidar & " | Sin registro en el panel: " & sinSistema & vbLf & _
        "Filas para el Drive: " & dT.Count & " terrenos, " & dC.Count & " casas"

    Application.ScreenUpdating = ses
    ThisWorkbook.Worksheets(HOJA_CONC).Activate
    If Not silencioso Then
        MsgBox "Concentrado listo (corte " & Format(ini, "dd/mm") & " al " & Format(fin, "dd/mm") & ")." & vbLf & vbLf & _
               conc.Count & " lotes en el concentrado, " & noApl.Count & " no aplican." & vbLf & TextoCuenta(cuenta) & vbLf & _
               "Cupones por validar en el panel: " & porValidar & vbLf & "Sin registro en el panel: " & sinSistema, vbInformation, "Concentrado del jueves"
    End If
    Exit Sub
fallo:
    Application.ScreenUpdating = ses
    If silencioso Then ThisWorkbook.Worksheets("Config").Range("E1").Value = "ERROR: " & Err.Description: Exit Sub
    MsgBox Err.Description & vbLf & vbLf & "Paso: " & mPaso, vbExclamation, "No se pudo generar el concentrado"
End Sub

Private Function Parte(arr As Variant, ByVal i As Long) As String
    Parte = "NA"
    If IsArray(arr) Then
        If UBound(arr) >= i Then
            If Trim$(arr(i)) <> "" Then Parte = Trim$(arr(i))
        End If
    End If
End Function

' Plantilla "Reporte Memorial al 00-00-2026 T y C.xlsx": en la ruta de Config o junto a este archivo
Private Function RutaPlantilla() As String
    Dim p As String
    p = Trim$(Txt(Cfg("PlantillaConcentrado")))
    If p = "" Then Exit Function
    If InStr(p, "\") = 0 Then p = ThisWorkbook.Path & "\" & p
    If Dir(p) <> "" Then RutaPlantilla = p
End Function

Public Sub BotonGuardarConcentrado(Optional ByVal silencioso As Boolean = False)
    Dim ws As Worksheet, wb As Workbook, ruta As String, fRep As Date, plantilla As String, wsD As Worksheet, n As Long, ult As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_CONC)
    On Error GoTo fallo
    If ws Is Nothing Then MsgBox "Primero genera el concentrado.", vbExclamation: Exit Sub
    fRep = FechaReporte()
    ruta = CarpetaSalidas() & "\Reporte Memorial al " & Format(fRep, "dd-mm-yyyy") & " T y C.xlsx"
    plantilla = RutaPlantilla()
    If plantilla <> "" Then
        ' Se llena la plantilla de Gabriela (CONCENTRADO, encabezados en la fila 2) para conservar su formato
        n = ws.Cells(ws.Rows.Count, 1).End(-4162).Row - 4
        Set wb = Workbooks.Open(plantilla, ReadOnly:=True)
        Set wsD = Nothing
        On Error Resume Next
        Set wsD = wb.Worksheets("CONCENTRADO")
        On Error GoTo fallo
        If wsD Is Nothing Then Set wsD = wb.Worksheets(1)
        ult = wsD.Cells(wsD.Rows.Count, 1).End(-4162).Row
        If wsD.UsedRange.Row + wsD.UsedRange.Rows.Count - 1 > ult Then ult = wsD.UsedRange.Row + wsD.UsedRange.Rows.Count - 1
        If ult >= 3 Then wsD.Range("A3:S" & ult).ClearContents
        If n > 0 Then wsD.Range("A3").Resize(n, 19).Value = ws.Range("A5").Resize(n, 19).Value
        Application.DisplayAlerts = False
        wb.SaveAs Filename:=ruta, FileFormat:=51
        Application.DisplayAlerts = True
        wb.Close False
    Else
        ws.Copy
        Set wb = ActiveWorkbook
        With wb.Worksheets(1)
            .Name = "CONCENTRADO"
            .Columns(20).Delete
            .Rows("1:3").Delete
        End With
        Application.DisplayAlerts = False
        wb.SaveAs Filename:=ruta, FileFormat:=51
        Application.DisplayAlerts = True
        wb.Close False
    End If
    If Not silencioso Then MsgBox "Concentrado guardado en:" & vbLf & ruta & IIf(plantilla = "", vbLf & vbLf & "(No encontré la plantilla " & Cfg("PlantillaConcentrado") & " junto a este archivo; se guardó con formato propio.)", ""), vbInformation, "Guardar"
    Exit Sub
fallo:
    Application.DisplayAlerts = True
    On Error Resume Next
    If Not wb Is Nothing Then If wb.Name <> ThisWorkbook.Name Then wb.Close False
    On Error GoTo 0
    If silencioso Then ThisWorkbook.Worksheets("Config").Range("E1").Value = "ERROR: " & Err.Description: Exit Sub
    MsgBox Err.Description, vbExclamation
End Sub

' ---------------- Resumen ----------------

Private Function TextoCuenta(cuenta As Object) As String
    Dim k As Variant, s As String
    For Each k In Array(ST_APLICA, ST_COMPROBANTE, ST_REVISAR, ST_PAUSADO, ST_NOAPLICA)
        If cuenta.Exists(k) Then s = s & "  " & k & ": " & cuenta(k) & vbLf
    Next k
    TextoCuenta = s
End Function

Private Sub EscribirResumen(ByVal proceso As String, ByVal t0 As Double, cuenta As Object, ByVal total As Long, ByVal linea1 As String, ByVal linea2 As String)
    Dim ws As Worksheet, r As Long, k As Variant, p As Variant
    Set ws = HojaLimpia(HOJA_RES)
    Titulo ws, "Resumen - " & proceso, "Generado el " & Format(Now, "dd/mm/yyyy hh:nn") & " en " & Format(Timer - t0, "0.0") & " segundos"
    r = 4
    If linea1 <> "" Then ws.Cells(r, 1).Value = linea1: r = r + 1
    If linea2 <> "" Then
        For Each p In Split(linea2, vbLf)
            ws.Cells(r, 1).Value = p: r = r + 1
        Next p
    End If
    r = r + 1
    ws.Cells(r, 1).Value = "Archivos leídos": ws.Cells(r, 1).Font.Bold = True: r = r + 1
    For Each p In Split(mArchivos, vbLf)
        If p <> "" Then ws.Cells(r, 1).Value = p: r = r + 1
    Next p
    r = r + 1
    ws.Cells(r, 1).Value = "Estatus": ws.Cells(r, 2).Value = "Lotes"
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Font.Bold = True
    r = r + 1
    For Each k In Array(ST_APLICA, ST_COMPROBANTE, ST_REVISAR, ST_PAUSADO, ST_NOAPLICA)
        If cuenta.Exists(k) Then
            ws.Cells(r, 1).Value = k: ws.Cells(r, 2).Value = cuenta(k)
            ws.Cells(r, 1).Interior.color = ColorEstatus(CStr(k))
            r = r + 1
        End If
    Next k
    ws.Cells(r, 1).Value = "Total": ws.Cells(r, 2).Value = total: ws.Rows(r).Font.Bold = True
    ws.Columns(1).ColumnWidth = 90
End Sub
