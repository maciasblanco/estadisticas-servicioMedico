VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLogin 
   Caption         =   "Iniciar Sesión"
   ClientHeight    =   2505
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   3615
   OleObjectBlob   =   "frmLogin.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Version 5#
'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLogin
'   Caption = "Iniciar Sesión"
'   ClientHeight = 2505
'   ClientLeft = 120
'   ClientTop = 465
'   ClientWidth = 3615
'   OleObjectBlob   =   "frmLogin.frx":0000
'   StartUpPosition = 1    'Centrar en propietario
'End
'Attribute VB_Name = "frmLogin"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = True
'Attribute VB_Exposed = False

Option Explicit

' -------------------------------------------------------------------
'  VARIABLE DE CONTROL
'  Indica si el login se abrió como pantalla de inicio (True) o
'  desde otra parte del sistema (False). Si es inicio y el usuario
'  cancela, se cierra el libro.
' -------------------------------------------------------------------
Private mEsInicio As Boolean

' -------------------------------------------------------------------
'  PROPIEDAD PÚBLICA
'  Permite al llamador indicar si es la primera vez que se abre.
'  Uso:  frmLogin.EsInicio = True : frmLogin.Show
' -------------------------------------------------------------------
Public Property Let EsInicio(ByVal valor As Boolean)
    mEsInicio = valor
End Property

Public Property Get EsInicio() As Boolean
    EsInicio = mEsInicio
End Property

' -------------------------------------------------------------------
'  INICIALIZACIÓN
' -------------------------------------------------------------------
Private Sub UserForm_Initialize()
    ' Por defecto asumimos que es pantalla de inicio
    ' (ThisWorkbook.Workbook_Open lo abre como inicio)
    If Not mEsInicio Then mEsInicio = True

    Me.txtUsuario.SetFocus
End Sub

' -------------------------------------------------------------------
'  BOTÓN INGRESAR
' -------------------------------------------------------------------
Private Sub btnIngresar_Click()
    Dim usuario As String, clave As String, mensaje As String
    Dim usuarioLimpio As String

    On Error GoTo Errores

    usuarioLimpio = UCase(Trim(Me.txtUsuario.Value))
    clave = Trim(Me.txtClave.Value)

    If usuarioLimpio = "" Or clave = "" Then
        MsgBox "Debe ingresar usuario y clave.", vbExclamation, "Atención"
        Exit Sub
    End If

    If ValidarLogin(usuarioLimpio, clave, mensaje) Then
        RegistrarHistorico ACC_LOGIN, "SISTEMA", "", "", "", "", "Ingreso al sistema"
        Unload Me
        ' Abre el menú principal
        frmMenuPrincipal.Show
    Else
        RegistrarHistorico ACC_LOGIN_FALLO, "SISTEMA", "", "USUARIO", usuarioLimpio, "", mensaje
        MsgBox mensaje, vbCritical, "Error de acceso"
        Me.txtClave.Value = ""
        Me.txtClave.SetFocus
    End If

    Exit Sub

Errores:
    MsgBox "Error inesperado en el login:" & vbCrLf & Err.Description, _
           vbCritical, "Error"
End Sub

' -------------------------------------------------------------------
'  BOTÓN SALIR
'  Si el login es la pantalla de inicio y el usuario cancela,
'  se cierra el libro para no quedar con Excel abierto sin sesión.
' -------------------------------------------------------------------
Private Sub btnSalir_Click()
    If MsgBox("¿Está seguro que desea salir sin iniciar sesión?", _
              vbYesNo + vbQuestion, "Salir") = vbNo Then
        Exit Sub
    End If

    Unload Me

    ' ? Solo cerramos el libro si el login era la pantalla de inicio
    If mEsInicio Then
        On Error Resume Next
        ThisWorkbook.Close SaveChanges:=False
        On Error GoTo 0
    End If
End Sub

' -------------------------------------------------------------------
'  SOPORTE PARA ENTER EN EL CAMPO USUARIO (pasa el foco a clave)
' -------------------------------------------------------------------
Private Sub txtUsuario_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, _
                               ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Me.txtClave.SetFocus
        KeyCode = 0
    End If
End Sub

' -------------------------------------------------------------------
'  SOPORTE PARA ENTER EN EL CAMPO CLAVE (dispara login)
' -------------------------------------------------------------------
Private Sub txtClave_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, _
                             ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        btnIngresar_Click
        KeyCode = 0
    End If
End Sub

