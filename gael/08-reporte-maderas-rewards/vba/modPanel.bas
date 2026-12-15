Attribute VB_Name = "modPanel"
Option Explicit
'==============================================================
' Panel: nuevo mes y ayuda
'==============================================================

Public Sub NuevoMes()
    Dim ws As Worksheet, i As Long, u As Long
    If Aviso("Esto limpia el CONCENTRADO, MADERAS REWARDS, Cxp, FACTURAS y la tabla de cortes del sistema." & vbCrLf & _
             "NO borra ning" & ChrW(250) & "n reporte ya guardado." & vbCrLf & vbCrLf & _
             ChrW(191) & "Empezar un mes nuevo?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
    Rapido True
    Set ws = ThisWorkbook.Worksheets(HOJA_CONC)
    u = UltimaFilaConc()
    If u >= FILA_DATOS Then ws.Range(ws.Cells(FILA_DATOS, 1), ws.Cells(u, C_ULTIMA)).Clear
    ws.Range(ws.Cells(FILA_DATOS, 1), ws.Cells(FILA_DATOS + 200, C_ULTIMA)).Font.Size = 9
    ThisWorkbook.Worksheets(HOJA_PORTAL).Cells.Clear
    ThisWorkbook.Worksheets(HOJA_CXP).Cells.Clear
    Set ws = ThisWorkbook.Worksheets(HOJA_FACT)
    u = UltimaFila(ws, 7, 1)
    If u >= 2 Then ws.Range("A2:N" & u).Clear
    Set ws = ThisWorkbook.Worksheets(HOJA_INICIO)
    ws.Range(ws.Cells(FILA_CORTE1, 2), ws.Cells(FILA_CORTE1 + MAX_CORTES - 1, 3)).ClearContents
    ws.Range("CorteActual").ClearContents
    For i = 1 To 5
        Estado i, "Pendiente"
    Next i
    Rapido False
    IrInicio
    Aviso "Listo. Elige el MES y el A" & ChrW(209) & "O, escribe la fecha del primer corte y empieza con el paso 1.", vbInformation
End Sub

Public Sub Ayuda()
    Aviso "C" & ChrW(211) & "MO SE USA" & vbCrLf & vbCrLf & _
        "EN CADA CORTE:" & vbCrLf & _
        "0. Baja tus archivos: Historial 2026 del CRM, Exportar Excel del portal Maderas Rewards y la solicitud de Cuentas por pagar." & vbCrLf & _
        "   Escribe en INICIO la FECHA DEL CORTE y an" & ChrW(243) & "tala tambi" & ChrW(233) & "n en la tabla de cortes." & vbCrLf & _
        "1. Cargar pagos del CRM: agrega al CONCENTRADO los pagos NUEVA, SIN SOLICITAR de REFERIDO MADERAS REWARDS." & vbCrLf & _
        "2. Cargar Excel del portal: llena REFERIDO y CTA CLABE. Lo que falte queda en amarillo." & vbCrLf & _
        "3. Cargar Cuentas por pagar: pega la solicitud en la hoja Cxp." & vbCrLf & _
        "   Pega en la tabla de cortes el monto que solicit" & ChrW(243) & " Internomex (tal cual viene en el correo)." & vbCrLf & vbCrLf & _
        "CUANDO LLEGAN LAS FACTURAS:" & vbCrLf & _
        "4. Leer facturas XML: elige la carpeta con los XML. Pone el UUID y PAGADO en el CONCENTRADO." & vbCrLf & _
        "5. Generar reporte: guarda 'Validacion de Comisiones MADERAS REWARDS <MES>-<A" & ChrW(209) & "O>.xlsx'." & vbCrLf & _
        "   Revisa en TOTALES que todo diga CUADRA y env" & ChrW(237) & "alo con los PDF y XML." & vbCrLf & vbCrLf & _
        "Al empezar otro mes: bot" & ChrW(243) & "n Nuevo mes. Las rutas y nombres se cambian en CONFIG.", _
        vbInformation, "Ayuda - " & APP
End Sub
