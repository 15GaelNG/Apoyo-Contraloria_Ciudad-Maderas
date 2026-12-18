Attribute VB_Name = "FuncionesHoras"
' Funciones de las columnas TIEMPO EN EL PANEL y SOLO HORAS EN EL PANEL.
' HorasLaboralesTexto es la misma función del archivo "Asignación Folios PV" (Módulo1), sin cambios.
Function HorasLaboralesTexto(FechaInicio As Date, FechaFin As Date) As String
    Dim FechaActual As Date
    Dim TotalHoras As Double
    Dim HoraInicioDia As Date, HoraFinDia As Date
    Dim horas As Long, Minutos As Long

    If FechaInicio >= FechaFin Then
        HorasLaboralesTexto = "0 horas, 0 minutos"
        Exit Function
    End If

    FechaActual = Int(FechaInicio)

    Do While FechaActual <= Int(FechaFin)
        If Weekday(FechaActual, vbMonday) <= 5 Then
            HoraInicioDia = FechaActual + TimeSerial(8, 0, 0)
            HoraFinDia = FechaActual + TimeSerial(18, 0, 0)

            If Int(FechaInicio) = Int(FechaFin) Then
                ' Mismo día
                TotalHoras = TotalHoras + (Application.WorksheetFunction.Max(0, Application.WorksheetFunction.Min(FechaFin, HoraFinDia) - Application.WorksheetFunction.Max(FechaInicio, HoraInicioDia))) * 24
            ElseIf FechaActual = Int(FechaInicio) Then
                ' Primer día
                If FechaInicio < HoraFinDia Then
                    TotalHoras = TotalHoras + (HoraFinDia - Application.WorksheetFunction.Max(FechaInicio, HoraInicioDia)) * 24
                End If
            ElseIf FechaActual = Int(FechaFin) Then
                ' Último día
                If FechaFin > HoraInicioDia Then
                    TotalHoras = TotalHoras + (Application.WorksheetFunction.Min(FechaFin, HoraFinDia) - HoraInicioDia) * 24
                End If
            Else
                ' Días intermedios
                TotalHoras = TotalHoras + 10
            End If
        End If
        FechaActual = FechaActual + 1
    Loop

    horas = Int(TotalHoras)
    Minutos = Round((TotalHoras - horas) * 60)

    HorasLaboralesTexto = horas & " horas, " & Minutos & " minutos"
End Function

' Igual que HorasLaboralesTexto, pero devuelve las horas como número (para SOLO HORAS EN EL PANEL).
' Su archivo usaba =MID(AJ3,1,1), que solo tomaba el primer dígito.
Function HorasLaborales(FechaInicio As Date, FechaFin As Date) As Double
    Dim FechaActual As Date
    Dim TotalHoras As Double
    Dim HoraInicioDia As Date, HoraFinDia As Date
    If FechaInicio >= FechaFin Then Exit Function
    FechaActual = Int(FechaInicio)
    Do While FechaActual <= Int(FechaFin)
        If Weekday(FechaActual, vbMonday) <= 5 Then
            HoraInicioDia = FechaActual + TimeSerial(8, 0, 0)
            HoraFinDia = FechaActual + TimeSerial(18, 0, 0)
            If Int(FechaInicio) = Int(FechaFin) Then
                TotalHoras = TotalHoras + (Application.WorksheetFunction.Max(0, Application.WorksheetFunction.Min(FechaFin, HoraFinDia) - Application.WorksheetFunction.Max(FechaInicio, HoraInicioDia))) * 24
            ElseIf FechaActual = Int(FechaInicio) Then
                If FechaInicio < HoraFinDia Then TotalHoras = TotalHoras + (HoraFinDia - Application.WorksheetFunction.Max(FechaInicio, HoraInicioDia)) * 24
            ElseIf FechaActual = Int(FechaFin) Then
                If FechaFin > HoraInicioDia Then TotalHoras = TotalHoras + (Application.WorksheetFunction.Min(FechaFin, HoraFinDia) - HoraInicioDia) * 24
            Else
                TotalHoras = TotalHoras + 10
            End If
        End If
        FechaActual = FechaActual + 1
    Loop
    HorasLaborales = Int(TotalHoras)
End Function
