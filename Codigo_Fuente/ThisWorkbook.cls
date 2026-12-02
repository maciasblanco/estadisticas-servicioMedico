VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1  'True
'End
'Attribute VB_Name = "ThisWorkbook"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = True
'Attribute VB_Exposed = True
Option Explicit

' -------------------------------------------------------------------
'  EVENTO: Workbook_Open
'  Se ejecuta al abrir el libro. Hace dos cosas:
'   1) Renombra la hoja de trabajo con la fecha de hoy.
'   2) Abre el formulario de login (frmLogin).
' -------------------------------------------------------------------
Private Sub Workbook_Open()
    Dim ws As Worksheet
    Dim nombreActual As String
    Dim fechaIni As String
    Dim nuevoNombre As String

    On Error GoTo Errores

    ' --- 1) Renombrar la hoja de trabajo con la fecha de hoy ---
    If gNombreHojaEditada <> "" Then
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(gNombreHojaEditada)
        On Error GoTo Errores

        If Not ws Is Nothing Then
            nombreActual = ws.Name

            ' Extraemos la fecha inicial del nombre (Ej: "Dat_26-11-18_al_26-11-18")
            ' La fecha inicial ocupa los caracteres de la posición 5 a la 12
            fechaIni = Mid(nombreActual, 5, 8)

            ' Construimos el nuevo nombre con la fecha de hoy
            nuevoNombre = "Dat_" & fechaIni & "_al_" & Format(Date, "yy-mm-dd")

            ' Si el nombre cambió (porque es un día nuevo) y no supera los 31 caracteres, lo renombramos
            If Len(nuevoNombre) <= 31 And ws.Name <> nuevoNombre Then
                ws.Name = nuevoNombre
                gNombreHojaEditada = nuevoNombre
            End If
        End If
        Set ws = Nothing
    End If

    ' --- 2) Abrir el formulario de login ---
    ' ? ESTA ES LA LÍNEA QUE FALTABA
    frmLogin.Show

    Exit Sub

Errores:
    ' Si algo falla al renombrar, no impedimos el login
    MsgBox "Error al inicializar el libro:" & vbCrLf & Err.Description, _
           vbCritical, "Error de inicio"

    ' Aun con error, intentamos abrir el login
    On Error Resume Next
    frmLogin.Show
    On Error GoTo 0
End Sub

