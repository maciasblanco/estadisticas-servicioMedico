VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUsuarios 
   Caption         =   "GESTIÓN DE USUARIOS DEL SISTEMA"
   ClientHeight    =   8175
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10185
   OleObjectBlob   =   "frmUsuarios.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "frmUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Version 5#
'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUsuarios
'   Caption = "Gestión de Usuarios"
'   ClientHeight = 7000
'   ClientLeft = 120
'   ClientTop = 465
'   ClientWidth = 12000
'   StartUpPosition = 1    'Centrar en propietario
'End
'Begin VB.Label lblTitulo
'   Caption = "GESTIÓN DE USUARIOS DEL SISTEMA"
'   Height = 300
'   Left = 240
'   TabIndex = 0
'   Top = 120
'   Width = 9000
'End
'Begin VB.Label lblLista
'   Caption = "Usuarios registrados:"
'   Height = 200
'   Left = 240
'   TabIndex = 1
'   Top = 500
'   Width = 6000
'End
'Begin VB.ListBox lstUsuarios
'   Height = 2400
'   Left = 240
'   TabIndex = 2
'   Top = 720
'   Width = 11520
'End
'Begin VB.Label lblID
'   Caption = "ID:"
'   Height = 200
'   Left = 240
'   TabIndex = 3
'   Top = 3420
'   Width = 400
'End
'Begin VB.TextBox txtID
'   Enabled = 0             'False
'   Height = 240
'   Left = 700
'   TabIndex = 4
'   Top = 3400
'   Width = 600
'End
'Begin VB.Label lblUsuario
'   Caption = "Usuario:"
'   Height = 200
'   Left = 1500
'   TabIndex = 5
'   Top = 3420
'   Width = 700
'End
'Begin VB.TextBox txtUsuario
'   Height = 240
'   Left = 2260
'   TabIndex = 6
'   Top = 3400
'   Width = 2400
'End
'Begin VB.Label lblNombre
'   Caption = "Nombre completo:"
'   Height = 200
'   Left = 240
'   TabIndex = 7
'   Top = 3720
'   Width = 1400
'End
'Begin VB.TextBox txtNombre
'   Height = 240
'   Left = 1700
'   TabIndex = 8
'   Top = 3700
'   Width = 4000
'End
'Begin VB.Label lblRol
'   Caption = "Rol:"
'   Height = 200
'   Left = 240
'   TabIndex = 9
'   Top = 4020
'   Width = 400
'End
'Begin VB.ComboBox cboRol
'   Height = 240
'   Left = 700
'   Style = 2              'Dropdown List
'   TabIndex = 10
'   Top = 4000
'   Width = 1800
'End
'Begin VB.CheckBox chkActivo
'   Caption = "Activo"
'   Height = 240
'   Left = 2700
'   TabIndex = 11
'   Top = 4000
'   Width = 1200
'End
'Begin VB.Label lblClave
'   Caption = "Clave:"
'   Height = 200
'   Left = 240
'   TabIndex = 12
'   Top = 4320
'   Width = 400
'End
'Begin VB.TextBox txtClave
'   Height = 240
'   IMEMode = 3            'DISABLE
'   Left = 700
'   PasswordChar = "*"
'   TabIndex = 13
'   Top = 4300
'   Width = 2400
'End
'Begin VB.Label lblAyudaClave
'   Caption = "Mínimo 8 caracteres, con mayúscula, minúscula, dígito y carácter especial."
'   Height = 200
'   Left = 700
'   TabIndex = 14
'   Top = 4600
'   Width = 9000
'End
'Begin VB.CommandButton btnNuevo
'   Caption = "Nuevo"
'   Height = 350
'   Left = 240
'   TabIndex = 15
'   Top = 5900
'   Width = 1500
'End
'Begin VB.CommandButton btnGuardar
'   Caption = "Guardar"
'   Height = 350
'   Left = 1800
'   TabIndex = 16
'   Top = 5900
'   Width = 1500
'End
'Begin VB.CommandButton btnActualizar
'   Caption = "Actualizar"
'   Height = 350
'   Left = 3360
'   TabIndex = 17
'   Top = 5900
'   Width = 1500
'End
'Begin VB.CommandButton btnResetear
'   Caption = "Resetear Clave"
'   Height = 350
'   Left = 240
'   TabIndex = 18
'   Top = 6350
'   Width = 1500
'End
'Begin VB.CommandButton btnEliminar
'   Caption = "Eliminar"
'   Height = 350
'   Left = 1800
'   TabIndex = 19
'   Top = 6350
'   Width = 1500
'End
'Begin VB.CommandButton btnSalir
'   Caption = "Salir"
'   Height = 350
'   Left = 10300
'   TabIndex = 20
'   Top = 6350
'   Width = 1500
'End
'Attribute VB_Name = "frmUsuarios"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = True
'Attribute VB_Exposed = False
Option Explicit

Private mFilaUsuario As Long

Private Sub lblTitulo_Click()

End Sub

' -------------------------------------------------------------------
' INICIALIZACIÓN
' -------------------------------------------------------------------
Private Sub UserForm_Initialize()
    ' Doble verificación de permisos (defensa en profundidad)
    If Not EsAdmin() Then
        MsgBox "Solo administradores pueden gestionar usuarios.", _
               vbExclamation, "Acceso Denegado"
        Unload Me
        Exit Sub
    End If
    
    ' Cargar roles
    Me.cboRol.AddItem ROL_ADMIN
    Me.cboRol.AddItem ROL_MEDICO
    Me.cboRol.AddItem ROL_ESTADISTICA
    Me.cboRol.AddItem ROL_CONSULTA
    
    ' Configurar ListBox
    Me.lstUsuarios.ColumnCount = 7
    Me.lstUsuarios.ColumnWidths = "50;100;220;100;60;60;150"
    
    ' Centrar
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (0.5 * Application.Width) - (0.5 * Me.Width)
    Me.Top = Application.Top + (0.5 * Application.Height) - (0.5 * Me.Height)
    
    CargarUsuarios
    LimpiarFormulario
End Sub

' -------------------------------------------------------------------
' CARGA DE LA LISTA
' -------------------------------------------------------------------
Private Sub CargarUsuarios()
    Me.lstUsuarios.Clear
    Dim arr As Variant
    arr = ListarUsuarios()
    If IsEmpty(arr) Then Exit Sub
    
    Dim i As Long
    For i = 1 To UBound(arr, 1)
        With Me.lstUsuarios
            .AddItem
            .List(.ListCount - 1, 0) = CStr(arr(i, 1)) ' ID
            .List(.ListCount - 1, 1) = CStr(arr(i, 2)) ' Usuario
            .List(.ListCount - 1, 2) = CStr(arr(i, 3)) ' Nombre
            .List(.ListCount - 1, 3) = CStr(arr(i, 4)) ' Rol
            .List(.ListCount - 1, 4) = CStr(arr(i, 5)) ' Activo
            .List(.ListCount - 1, 5) = CStr(arr(i, 6)) ' Intentos
            .List(.ListCount - 1, 6) = CStr(arr(i, 7)) ' Último acceso
        End With
    Next i
End Sub

' -------------------------------------------------------------------
' SELECCIÓN EN LA LISTA
' -------------------------------------------------------------------
Private Sub lstUsuarios_Click()
    If Me.lstUsuarios.ListIndex = -1 Then Exit Sub
    
    Dim arr As Variant: arr = ListarUsuarios()
    If IsEmpty(arr) Then Exit Sub
    
    Dim idx As Long
    idx = Me.lstUsuarios.ListIndex + 1   ' ListBox 0-based, array 1-based
    
    If idx > UBound(arr, 1) Then Exit Sub
    
    mFilaUsuario = CLng(arr(idx, 8))
    
    Me.txtID.Value = CStr(arr(idx, 1))
    Me.txtUsuario.Value = CStr(arr(idx, 2))
    Me.txtNombre.Value = CStr(arr(idx, 3))
    Me.cboRol.Value = CStr(arr(idx, 4))
    Me.chkActivo.Value = IIf(UCase$(Trim$(CStr(arr(idx, 5)))) = "SI", True, False)
    Me.txtClave.Value = ""
    
    Me.txtUsuario.Enabled = True
    Me.txtNombre.Enabled = True
    Me.cboRol.Enabled = True
    Me.chkActivo.Enabled = True
    Me.btnGuardar.Enabled = False
    Me.btnActualizar.Enabled = True
    Me.btnResetear.Enabled = True
    Me.btnEliminar.Enabled = True
End Sub

' -------------------------------------------------------------------
' NUEVO
' -------------------------------------------------------------------
Private Sub btnNuevo_Click()
    LimpiarFormulario
    Me.txtUsuario.Enabled = True
    Me.txtNombre.Enabled = True
    Me.cboRol.Enabled = True
    Me.chkActivo.Enabled = True
    Me.chkActivo.Value = True
    Me.btnGuardar.Enabled = True
    Me.txtUsuario.SetFocus
End Sub

' -------------------------------------------------------------------
' GUARDAR (INSERT)
' -------------------------------------------------------------------
Private Sub btnGuardar_Click()
    If Not ValidarCampos(True) Then Exit Sub
    
    If InsertarUsuario(Me.txtUsuario.Value, Me.txtNombre.Value, _
                       Me.cboRol.Value, Me.txtClave.Value, Me.chkActivo.Value) Then
        MsgBox "Usuario creado exitosamente.", vbInformation, "Éxito"
        CargarUsuarios
        LimpiarFormulario
    End If
End Sub

' -------------------------------------------------------------------
' ACTUALIZAR (UPDATE)
' -------------------------------------------------------------------
Private Sub btnActualizar_Click()
    If mFilaUsuario = 0 Then
        MsgBox "Seleccione un usuario de la lista.", vbExclamation: Exit Sub
    End If
    If Not ValidarCampos(False) Then Exit Sub
    
    If ActualizarUsuario(mFilaUsuario, Me.txtUsuario.Value, Me.txtNombre.Value, _
                         Me.cboRol.Value, Me.chkActivo.Value) Then
        MsgBox "Usuario actualizado correctamente.", vbInformation, "Éxito"
        CargarUsuarios
        LimpiarFormulario
    End If
End Sub

' -------------------------------------------------------------------
' RESETEAR CLAVE
' -------------------------------------------------------------------
Private Sub btnResetear_Click()
    If mFilaUsuario = 0 Then
        MsgBox "Seleccione un usuario de la lista.", vbExclamation: Exit Sub
    End If
    
    Dim clave As String: clave = Trim$(Me.txtClave.Value)
    If clave = "" Then
        MsgBox "Escriba la nueva clave en el campo 'Clave'.", vbExclamation
        Me.txtClave.SetFocus: Exit Sub
    End If
    
    If MsgBox("¿Resetear la clave del usuario '" & Me.txtUsuario.Value & "'?", _
              vbYesNo + vbQuestion, "Confirmar") = vbNo Then Exit Sub
    
    If ResetearClave(mFilaUsuario, clave) Then
        MsgBox "Clave reseteada exitosamente. El usuario queda desbloqueado y activo.", _
               vbInformation, "Éxito"
        Me.txtClave.Value = ""
        CargarUsuarios
    End If
End Sub

' -------------------------------------------------------------------
' ELIMINAR
' -------------------------------------------------------------------
Private Sub btnEliminar_Click()
    If mFilaUsuario = 0 Then
        MsgBox "Seleccione un usuario de la lista.", vbExclamation: Exit Sub
    End If
    
    If MsgBox("¿Eliminar PERMANENTEMENTE al usuario '" & Me.txtUsuario.Value & "'?" & vbCrLf & _
              "Esta acción no se puede deshacer.", _
              vbYesNo + vbCritical + vbDefaultButton2, "Confirmar eliminación") = vbNo Then Exit Sub
    
    If EliminarUsuario(mFilaUsuario) Then
        MsgBox "Usuario eliminado.", vbInformation, "Éxito"
        CargarUsuarios
        LimpiarFormulario
    End If
End Sub

' -------------------------------------------------------------------
' SALIR
' -------------------------------------------------------------------
Private Sub btnSalir_Click()
    Unload Me
End Sub

' -------------------------------------------------------------------
' VALIDAR CAMPOS
' -------------------------------------------------------------------
Private Function ValidarCampos(ByVal esNuevo As Boolean) As Boolean
    ValidarCampos = False
    
    If Trim$(Me.txtUsuario.Value) = "" Then
        MsgBox "El usuario es obligatorio.", vbExclamation, "Atención"
        Me.txtUsuario.SetFocus: Exit Function
    End If
    If Trim$(Me.txtNombre.Value) = "" Then
        MsgBox "El nombre completo es obligatorio.", vbExclamation, "Atención"
        Me.txtNombre.SetFocus: Exit Function
    End If
    If Me.cboRol.Value = "" Then
        MsgBox "Debe seleccionar un rol.", vbExclamation, "Atención"
        Me.cboRol.SetFocus: Exit Function
    End If
    If esNuevo And Trim$(Me.txtClave.Value) = "" Then
        MsgBox "La clave es obligatoria para un nuevo usuario.", vbExclamation, "Atención"
        Me.txtClave.SetFocus: Exit Function
    End If
    
    ValidarCampos = True
End Function

' -------------------------------------------------------------------
' LIMPIAR FORMULARIO
' -------------------------------------------------------------------
Private Sub LimpiarFormulario()
    mFilaUsuario = 0
    Me.txtID.Value = ""
    Me.txtUsuario.Value = ""
    Me.txtNombre.Value = ""
    Me.cboRol.Value = ""
    Me.chkActivo.Value = False
    Me.txtClave.Value = ""
    
    Me.txtUsuario.Enabled = False
    Me.txtNombre.Enabled = False
    Me.cboRol.Enabled = False
    Me.chkActivo.Enabled = False
    
    Me.btnGuardar.Enabled = False
    Me.btnActualizar.Enabled = False
    Me.btnResetear.Enabled = False
    Me.btnEliminar.Enabled = False
End Sub

