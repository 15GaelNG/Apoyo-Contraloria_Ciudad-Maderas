import shutil
import sys

s = sys.argv[1]
bas = s + r"\modPreparar.bas"
shutil.copy(bas, s + r"\modPreparar_antes_respaldo.bas")
t = open(bas, encoding="utf-8", newline="").read().replace("\r\n", "\n")


def rep(text, old, new):
    assert text.count(old) == 1, old[:70]
    return text.replace(old, new)


t = rep(t, 'Private Const FILA_TABLA As Long = 7\n',
        'Private Const FILA_TABLA As Long = 7\nPrivate mAvisoRespaldo As String\n')

t = rep(t, '''    calcPrev = Application.Calculation
    On Error GoTo Fallo
''', '''    calcPrev = Application.Calculation
    mAvisoRespaldo = ""
    On Error GoTo Fallo
''')

t = rep(t, '''    If nuevos.Count > 0 Or porFechar > 0 Then GuardarRespaldo
''', '''    If nuevos.Count > 0 Or porFechar > 0 Then
        If Not GuardarRespaldo() And interactivo Then
            If MsgBox("No se pudo guardar el respaldo." & vbCrLf & mAvisoRespaldo & vbCrLf & vbCrLf & _
                "Puedes continuar sin respaldo: la macro no guarda el archivo, asi que si algo no te gusta " & _
                "puedes cerrarlo sin guardar." & vbCrLf & "¿Continuar?", vbExclamation + vbYesNo, "Preparar revision") <> vbYes Then GoTo Salida
        End If
    End If
''')

t = rep(t, '''        If porEscribir > 0 Then GuardarRespaldo
''', '''        If porEscribir > 0 Then GuardarRespaldo
''')

t = rep(t, '''    If Len(avisoCrm) > 0 Then EjecutarPreparacion = EjecutarPreparacion & vbCrLf & vbCrLf & avisoCrm
''', '''    If Len(avisoCrm) > 0 Then EjecutarPreparacion = EjecutarPreparacion & vbCrLf & vbCrLf & avisoCrm
    If Len(mAvisoRespaldo) > 0 Then EjecutarPreparacion = EjecutarPreparacion & vbCrLf & vbCrLf & mAvisoRespaldo
''')

viejo = '''Private Sub GuardarRespaldo()
    Dim carpeta As String, base As String
    If Len(ThisWorkbook.Path) = 0 Then Err.Raise vbObjectError + 4, , "Guarda el archivo antes de ejecutar la macro."
    carpeta = ThisWorkbook.Path & "\\Respaldos"
    If Len(Dir$(carpeta, vbDirectory)) = 0 Then MkDir carpeta
    base = ThisWorkbook.Name
    base = Left$(base, InStrRev(base, ".") - 1)
    ThisWorkbook.SaveCopyAs carpeta & "\\" & base & " respaldo " & Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
End Sub
'''
nuevo = '''' Guarda una copia antes de cambiar nada. Si no se puede en la carpeta Respaldos junto al
' archivo (ruta muy larga, archivo abierto desde OneDrive/Drive/correo, sin permisos), prueba
' un nombre corto y despues la carpeta Documentos. Nunca detiene la macro por si sola.
Private Function GuardarRespaldo() As Boolean
    If Len(ThisWorkbook.Path) = 0 Then Err.Raise vbObjectError + 4, , "Guarda el archivo antes de ejecutar la macro."
    Dim marca As String: marca = Format$(Now, "yyyymmdd_hhnnss")
    Dim base As String, ext As String, p As Long
    base = ThisWorkbook.Name
    p = InStrRev(base, ".")
    If p > 1 Then ext = Mid$(base, p): base = Left$(base, p - 1) Else ext = ".xlsm"
    Dim junto As String, docs As String, motivo As String, ruta As String
    If LCase$(Left$(ThisWorkbook.Path, 4)) <> "http" Then junto = ThisWorkbook.Path & "\\Respaldos"
    On Error Resume Next
    docs = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    On Error GoTo 0
    If Len(docs) > 0 Then docs = docs & "\\Respaldos macro electrodomesticos"

    If Len(junto) > 0 Then
        ruta = junto & "\\" & base & " respaldo " & marca & ext
        If CopiaRespaldo(ruta, motivo) Then GuardarRespaldo = True: Exit Function
        ruta = junto & "\\Respaldo " & marca & ext
        If CopiaRespaldo(ruta, motivo) Then
            mAvisoRespaldo = "Respaldo guardado con nombre corto: " & ruta
            GuardarRespaldo = True: Exit Function
        End If
    Else
        motivo = "el archivo esta abierto desde internet (OneDrive/SharePoint)"
    End If
    If Len(docs) > 0 Then
        Dim primero As String: primero = motivo
        ruta = docs & "\\Respaldo " & marca & ext
        If CopiaRespaldo(ruta, motivo) Then
            mAvisoRespaldo = "Aviso: el respaldo no se pudo guardar junto al archivo (" & primero & "). Se guardo en: " & ruta
            GuardarRespaldo = True: Exit Function
        End If
    End If
    mAvisoRespaldo = "Aviso: no se pudo guardar el respaldo (" & motivo & "). Carpeta del archivo: " & ThisWorkbook.Path
End Function

Private Function CopiaRespaldo(ByVal ruta As String, ByRef motivo As String) As Boolean
    Dim carpeta As String: carpeta = Left$(ruta, InStrRev(ruta, "\\") - 1)
    If Len(ruta) > 218 Then
        motivo = "la ruta es demasiado larga (" & Len(ruta) & " caracteres; Excel acepta 218)"
        Exit Function
    End If
    On Error Resume Next
    If Len(Dir$(carpeta, vbDirectory)) = 0 Then MkDir carpeta
    If Err.Number <> 0 Then
        motivo = "no se pudo crear la carpeta " & carpeta & ": " & Err.Description
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    ThisWorkbook.SaveCopyAs ruta
    If Err.Number <> 0 Then
        motivo = "Excel no permitio guardar la copia en " & carpeta & " (" & Err.Description & ")"
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    CopiaRespaldo = True
End Function
'''
t = rep(t, viejo, nuevo)
open(bas, "w", encoding="utf-8", newline="\n").write(t)
print("parche aplicado")
