Attribute VB_Name = "modSetup"
Option Explicit

Public Function ConstruirLibro() As String
    Dim ws As Worksheet, s As Shape, verde As Long, gris As Long, i As Long, pasos As Variant
    On Error GoTo FalloS
    verde = RGB(20, 83, 69)
    gris = RGB(96, 96, 96)
    Application.DisplayAlerts = False
    Do While ThisWorkbook.Worksheets.Count > 1
        ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count).Delete
    Loop
    Set ws = ThisWorkbook.Worksheets(1)
    ws.Name = "Inicio"
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 5
    ws.Columns("C").ColumnWidth = 95

    ws.Range("A1:D3").Interior.Color = verde
    ws.Rows(1).RowHeight = 12
    ws.Rows(2).RowHeight = 36
    ws.Rows(3).RowHeight = 22
    With ws.Range("B2")
        .Value = "Clientes con más de 10 lotes"
        .Font.Name = "Segoe UI Semibold"
        .Font.Size = 20
        .Font.Color = RGB(255, 255, 255)
        .VerticalAlignment = xlBottom
    End With
    With ws.Range("B3")
        .Value = "Contraloría · Manual CTR-MP04-SP01-MC015"
        .Font.Color = RGB(196, 226, 214)
    End With

    ws.Rows(5).RowHeight = 14
    ws.Rows(6).RowHeight = 26
    ws.Rows(7).RowHeight = 26
    Set s = ws.Shapes.AddShape(5, ws.Range("B6").Left + 2, ws.Range("B6").Top, 300, 50)
    With s
        .Name = "btnGenerar"
        .Fill.ForeColor.RGB = verde
        .Line.Visible = 0
        .Adjustments(1) = 0.2
        .Placement = xlFreeFloating
        .OnAction = "GenerarReporte"
        With .TextFrame2
            .VerticalAnchor = 3
            .TextRange.Text = "Generar reporte"
            .TextRange.ParagraphFormat.Alignment = 2
            .TextRange.Font.Name = "Segoe UI Semibold"
            .TextRange.Font.Size = 15
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    End With

    'catálogo de Neodata
    With ws.Range("B9")
        .Value = "CATÁLOGO DE NEODATA (opcional)"
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(46, 125, 103)
    End With
    ws.Range("B10").Value = "Archivo:"
    ws.Range("B10").Font.Color = gris
    ws.Range("B10").Font.Size = 9
    With ws.Range("C10")
        .Value = ""
        .Font.Bold = True
        .IndentLevel = 1
    End With
    ThisWorkbook.Names.Add Name:="neoRuta", RefersTo:="='Inicio'!$C$10"
    With ws.Range("C11")
        .Value = "Sin archivo: la columna NEODATA queda vacía (o la macro te pregunta al generar)."
        .Font.Size = 9
        .Font.Color = gris
        .IndentLevel = 1
    End With
    ws.Rows(12).RowHeight = 8
    ws.Rows(13).RowHeight = 30
    BotonChico ws, ws.Range("C13").Left + 4, ws.Range("C13").Top, 190, "Elegir archivo de Neodata", "ElegirNeodata", RGB(46, 125, 103)
    BotonChico ws, ws.Range("C13").Left + 200, ws.Range("C13").Top, 240, "Completar NEODATA en una revisión", "CompletarNeodata", RGB(31, 78, 121)
    BotonChico ws, ws.Range("C13").Left + 446, ws.Range("C13").Top, 70, "Quitar", "QuitarNeodata", RGB(140, 140, 140)

    With ws.Range("B15")
        .Value = "CÓMO SE USA"
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(46, 125, 103)
    End With
    pasos = Array( _
        "Descarga del CRM el inventario de cada sede (CRM › Lotes › Inventario).", _
        "Presiona ""Generar reporte"" y elige los inventarios (Ctrl+clic para varios, Ctrl+E para todos). Si elegiste un catálogo de Neodata, la columna NEODATA se llena sola.", _
        "Se crea un archivo nuevo ""Revisión +10 lotes (fecha)"" en la misma carpeta de los inventarios y se abre solo.", _
        "En la hoja ""Clientes +10"" llena la columna ESTATUS con lo que dice el Drive ""Lotes +10"", como siempre.", _
        "Para el correo a Ventas: en ""Tabla general"" da doble clic en el número de lotes del cliente y copia la tabla que sale.")
    For i = 0 To UBound(pasos)
        With ws.Cells(16 + i, 2)
            .Value = i + 1
            .Font.Name = "Segoe UI Semibold"
            .Font.Size = 13
            .Font.Color = RGB(46, 125, 103)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        With ws.Cells(16 + i, 3)
            .Value = pasos(i)
            .WrapText = True
            .VerticalAlignment = xlCenter
        End With
        ws.Rows(16 + i).RowHeight = 32
        With ws.Range(ws.Cells(16 + i, 2), ws.Cells(16 + i, 3)).Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Color = RGB(222, 226, 224)
        End With
    Next

    With ws.Range("B22")
        .Value = "QUÉ HACE SOLA LA MACRO (lo que antes era manual)"
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(46, 125, 103)
    End With
    pasos = Array( _
        "• Une todos los inventarios en uno y quita los lotes repetidos (si bajaste dos veces el mismo archivo, no se cuenta doble).", _
        "• Limpia el nombre del cliente: quita acentos, puntos, comas, guiones bajos, diagonales y espacios de más; ""MA."" pasa a MARIA y se quita ""SA DE CV"".", _
        "• Separa a los copropietarios: cada uno queda en su propio renglón con todos los datos del lote (lo que antes era Texto en columnas y pegar cliente por cliente).", _
        "• Hace las dos tablas dinámicas: todos los estatus y sin el estatus 15.", _
        "• Arma la hoja ""Clientes +10"" con GENERAL, EN PROCESO y NEODATA (en naranja si no coincide con el CRM; si el cliente no aparece, sugiere el nombre más parecido) y avisa cuando un nombre se parece a otro.")
    For i = 0 To UBound(pasos)
        With ws.Cells(23 + i, 3)
            .Value = pasos(i)
            .WrapText = True
            .Font.Color = gris
            .Font.Size = 9.5
        End With
        ws.Rows(23 + i).RowHeight = 28
    Next
    ws.Range("A1").Select
    Application.DisplayAlerts = True
    ConstruirLibro = "OK"
    Exit Function
FalloS:
    ConstruirLibro = "ERROR: " & Err.Number & " " & Err.Description
End Function

Private Sub BotonChico(ws As Worksheet, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal texto As String, ByVal macro As String, ByVal color As Long)
    Dim s As Shape
    Set s = ws.Shapes.AddShape(5, x, y + 2, w, 26)
    With s
        .Fill.ForeColor.RGB = color
        .Line.Visible = 0
        .Adjustments(1) = 0.2
        .Placement = xlFreeFloating
        .OnAction = macro
        With .TextFrame2
            .VerticalAnchor = 3
            .MarginLeft = 2: .MarginRight = 2
            .TextRange.Text = texto
            .TextRange.ParagraphFormat.Alignment = 2
            .TextRange.Font.Name = "Segoe UI Semibold"
            .TextRange.Font.Size = 10
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    End With
End Sub
