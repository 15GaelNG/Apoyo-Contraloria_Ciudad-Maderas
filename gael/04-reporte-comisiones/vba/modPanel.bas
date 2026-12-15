Attribute VB_Name = "modPanel"
Option Explicit
'==============================================================
' Panel y utilidades del usuario
'==============================================================

Public Sub NuevoMes()
    ' Limpia ARCHIVOS, CONCENTRADO y PENDIENTES para empezar otro mes
    If Aviso("Esto borra la lista de archivos, el CONCENTRADO y los PENDIENTES que tiene el sistema" & vbCrLf & _
              "(NO borra ningún reporte ya guardado ni toca las carpetas de Contraloría)." & vbCrLf & vbCrLf & _
              "¿Empezar un mes nuevo?", vbQuestion + vbYesNo, "Reporte de Comisiones") = vbNo Then Exit Sub
    Dim ws As Worksheet, u As Long
    Rapido True
    Set ws = ThisWorkbook.Worksheets(HOJA_ARCHIVOS)
    u = Application.Max(5, ws.Cells(ws.Rows.Count, A_ARCHIVO).End(xlUp).Row)
    ws.Range("A5:K" & u).ClearContents
    ws.Range("B2").Value = "Validaciones encontradas"
    LimpiaConcentrado ThisWorkbook.Worksheets(HOJA_CONC)
    Set ws = ThisWorkbook.Worksheets(HOJA_PEND)
    u = Application.Max(5, ws.Cells(ws.Rows.Count, 1).End(xlUp).Row)
    ws.Range("A5:N" & u).Clear
    ws.Range("B2").Value = "Pendientes"
    Dim i As Long
    For i = 1 To 4
        Estado i, "Pendiente"
    Next i
    Rapido False
    IrInicio
    Aviso "Listo. Elige el MES y el AÑO y empieza con el paso 1.", vbInformation, "Reporte de Comisiones"
End Sub

Public Sub Ayuda()
    Aviso "CÓMO SE USA (cada mes):" & vbCrLf & vbCrLf & _
        "0. Baja la base del CRM: CRM Terrenos > Comisiones > Historial > favorito 'Descargas CRM' >" & vbCrLf & _
        "   'Base para Reporte de Comisiones' (año actual y los 2 anteriores). Guarda los archivos en la carpeta de bases." & vbCrLf & vbCrLf & _
        "1. Elige MES y AÑO y da clic en  1. Buscar validaciones del mes." & vbCrLf & _
        "   Revisa la lista (SI / NO) y lee las observaciones." & vbCrLf & _
        "2. Clic en  2. Consolidar: arma el CONCENTRADO." & vbCrLf & _
        "3. Clic en  3. Cotejar con CRM: llena el estatus y arma PENDIENTES." & vbCrLf & _
        "4. Clic en  4. Generar reporte: guarda '1. VALIDACION COMISIONES <MES>.xlsx' en tu carpeta local." & vbCrLf & vbCrLf & _
        "Las rutas se cambian en CONFIGURACIÓN. El sistema solo LEE las carpetas de Contraloría; nunca las modifica.", _
        vbInformation, "Ayuda - Reporte de Comisiones"
End Sub
