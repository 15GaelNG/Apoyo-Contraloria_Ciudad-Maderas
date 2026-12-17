Attribute VB_Name = "CierreMes"
'==========================================================================
' Botón "Cerrar mes" (Guía, Mantenimiento).
'   1) Guarda una copia del libro tal como está en la carpeta "Meses anteriores"
'      (ControlContraloria 2026-12.xlsm). Esa copia funciona igual, por si la consultan.
'   2) Pasa los folios de CONCENTRADO MENSUAL a la Memoria Kardex (folio, lote,
'      cliente, trámite, persona), para que la regla "ya lo trabajó" y la de
'      "mismo lote" sigan funcionando el mes siguiente.
'   3) Vacía ASIGNACION DIARIA y CONCENTRADO MENSUAL desde la fila 3 y guarda.
' El archivo de trabajo conserva su nombre, así los botones del libro de cada
' especialista siguen apuntando aquí.
'==========================================================================
Option Explicit

Private Const H_ASIG As String = "ASIGNACION DIARIA"
Private Const H_CONC As String = "CONCENTRADO MENSUAL"
Private Const H_MEM As String = "Memoria Kardex"
Private Const C_ASIGNACION As Long = 42
Private Const C_FECHA_ASIG As Long = 43
Private Const CARPETA As String = "Meses anteriores"

Public PruebaCierre As Boolean
Public AvisoCierre As String

Public Sub CerrarMes()
    Dim wc As Worksheet, wa As Worksheet, wm As Worksheet
    Dim ultC As Long, ultA As Long, ultM As Long, r As Long, d As Variant
    Dim fMax As Date, mes As String, dirA As String, arch As String, k As Long
    Dim idx As Object, f As String, p As String, fila As Long, n As Long, nNuevos As Long
    Dim fx As Variant

    On Error GoTo Falla
    Set wc = ThisWorkbook.Worksheets(H_CONC)
    Set wa = ThisWorkbook.Worksheets(H_ASIG)
    Set wm = ThisWorkbook.Worksheets(H_MEM)
    ultC = wc.Cells(wc.Rows.Count, 1).End(xlUp).Row
    ultA = wa.Cells(wa.Rows.Count, 1).End(xlUp).Row
    If ultC < 3 And ultA < 3 Then Aviso "CONCENTRADO MENSUAL ya está vacío; no hay mes que cerrar.": Exit Sub

    'mes que se cierra: el de la fecha de asignación más reciente
    If ultC >= 3 Then
        d = wc.Range(wc.Cells(1, 1), wc.Cells(ultC, C_FECHA_ASIG)).Value2
        For r = 3 To ultC
            If IsNumeric(d(r, C_FECHA_ASIG)) And Not IsEmpty(d(r, C_FECHA_ASIG)) Then
                If CDbl(d(r, C_FECHA_ASIG)) > CDbl(fMax) Then fMax = CDate(d(r, C_FECHA_ASIG))
            End If
        Next r
    End If
    If fMax = 0 Then fMax = Now
    mes = Format(fMax, "yyyy-mm")

    If Not PruebaCierre Then
        If MsgBox("Se va a cerrar el mes " & mes & " (" & IIf(ultC >= 3, ultC - 2, 0) & " folios en CONCENTRADO)." & vbLf & vbLf & _
                  "1. Se guarda una copia de este archivo en la carpeta """ & CARPETA & """." & vbLf & _
                  "2. Los folios pasan a la Memoria Kardex, para que la asignación siga reconociéndolos." & vbLf & _
                  "3. Se vacían ASIGNACION DIARIA y CONCENTRADO MENSUAL." & vbLf & vbLf & _
                  "Antes, asegúrate de haber dado clic en Guardar en CONCENTRADO. ¿Continuar?", _
                  vbYesNo + vbQuestion, "Cerrar mes") <> vbYes Then Exit Sub
    End If

    '1) copia del mes
    dirA = ThisWorkbook.Path & Application.PathSeparator & CARPETA
    If Dir(dirA, vbDirectory) = "" Then MkDir dirA
    arch = dirA & Application.PathSeparator & "ControlContraloria " & mes & ".xlsm"
    k = 1
    Do While Dir(arch) <> ""
        k = k + 1
        arch = dirA & Application.PathSeparator & "ControlContraloria " & mes & " (" & k & ").xlsm"
    Loop
    ThisWorkbook.SaveCopyAs arch

    Application.ScreenUpdating = False
    '2) CONCENTRADO -> Memoria Kardex (si el folio ya estaba, manda CONCENTRADO)
    If ultC >= 3 Then
        Set idx = CreateObject("Scripting.Dictionary")
        ultM = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        For r = 2 To ultM
            idx(CStr(wm.Cells(r, 1).Value2)) = r
        Next r
        d = wc.Range(wc.Cells(1, 1), wc.Cells(ultC, C_FECHA_ASIG)).Value2
        For r = 3 To ultC
            f = Trim(CStr(d(r, 1)))
            p = Trim(CStr(d(r, C_ASIGNACION)))
            If f <> "" And p <> "" Then
                If IsNumeric(f) Then fx = CDbl(f) Else fx = f
                If idx.Exists(CStr(fx)) Then
                    fila = idx(CStr(fx))
                Else
                    ultM = ultM + 1: fila = ultM: idx(CStr(fx)) = fila: nNuevos = nNuevos + 1
                End If
                wm.Cells(fila, 1).Value = fx
                wm.Cells(fila, 2).Value = d(r, 4)      'lote
                wm.Cells(fila, 3).Value = d(r, 3)      'cliente
                wm.Cells(fila, 4).Value = d(r, 9)      'proceso
                wm.Cells(fila, 5).Value = p
                If IsNumeric(d(r, C_FECHA_ASIG)) And Not IsEmpty(d(r, C_FECHA_ASIG)) Then
                    wm.Cells(fila, 6).Value = CDate(d(r, C_FECHA_ASIG))
                    wm.Cells(fila, 6).NumberFormat = "dd/mm/yyyy hh:mm"
                End If
                wm.Cells(fila, 7).Value = "CONCENTRADO " & mes
                n = n + 1
            End If
        Next r
    End If

    '3) vaciar
    If wc.AutoFilterMode Then If wc.FilterMode Then wc.ShowAllData
    If wa.AutoFilterMode Then If wa.FilterMode Then wa.ShowAllData
    If ultC >= 3 Then wc.Rows("3:" & ultC).Delete
    If ultA >= 3 Then wa.Rows("3:" & ultA).Delete
    wa.Range("K1").ClearContents
    Application.ScreenUpdating = True
    If Not PruebaCierre Then ThisWorkbook.Save

    Aviso "Mes " & mes & " cerrado." & vbLf & vbLf & _
          "Copia guardada en:" & vbLf & arch & vbLf & vbLf & _
          n & " folios pasaron a la Memoria Kardex (" & nNuevos & " nuevos)." & vbLf & _
          "ASIGNACION DIARIA y CONCENTRADO MENSUAL quedaron vacíos para el mes nuevo."
    Exit Sub
Falla:
    Application.ScreenUpdating = True
    Aviso "No se pudo cerrar el mes (" & Err.Number & "): " & Err.Description
End Sub

Public Sub PruebaCerrarMes()
    PruebaCierre = True
    CerrarMes
    PruebaCierre = False
End Sub

Public Function LeerAvisoCierre() As String
    LeerAvisoCierre = AvisoCierre
End Function

Private Sub Aviso(texto As String)
    AvisoCierre = texto
    If Not PruebaCierre Then MsgBox texto, vbInformation, "Cerrar mes"
End Sub
