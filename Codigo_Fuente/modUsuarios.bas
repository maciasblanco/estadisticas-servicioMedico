Attribute VB_Name = "modUsuarios"
'Attribute VB_Name = "modUsuarios"
Option Explicit

' -------------------------------------------------------------------
'  MÓDULO: modUsuarios
'  CRUD de usuarios del sistema (solo ADMIN)
' -------------------------------------------------------------------

' -------------------------------------------------------------------
' 1. VERIFICAR SI UN USUARIO YA EXISTE (excluyendo opcionalmente un ID)
' -------------------------------------------------------------------
Public Function ExisteUsuario(ByVal usuario As String, _
                              Optional ByVal excluirID As Long = 0) As Boolean
    ExisteUsuario = False
    If Not ExisteHoja(HOJA_USUARIOS) Then Exit Function
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, UCOL_USUARIO).End(xlUp).Row
    If lastRow < 2 Then Exit Function
    
    Dim usuarioLimpio As String
    usuarioLimpio = UCase$(Trim$(usuario))
    
    Dim i As Long
    For i = 2 To lastRow
        If UCase$(Trim$(CStr(ws.Cells(i, UCOL_USUARIO).Value))) = usuarioLimpio Then
            If excluirID = 0 Or _
               CLng(Val(CStr(ws.Cells(i, UCOL_ID).Value))) <> excluirID Then
                ExisteUsuario = True
                Exit Function
            End If
        End If
    Next i
End Function

' -------------------------------------------------------------------
' 2. LISTAR USUARIOS (matriz 8 columnas: 7 datos + nº de fila real)
' -------------------------------------------------------------------
Public Function ListarUsuarios() As Variant
    If Not ExisteHoja(HOJA_USUARIOS) Then
        ListarUsuarios = Empty: Exit Function
    End If
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, UCOL_USUARIO).End(xlUp).Row
    If lastRow < 2 Then
        ListarUsuarios = Empty: Exit Function
    End If
    
    Dim total As Long: total = lastRow - 1
    Dim arr() As Variant
    ReDim arr(1 To total, 1 To 8)
    
    Dim i As Long, k As Long
    k = 0
    For i = 2 To lastRow
        k = k + 1
        arr(k, 1) = ws.Cells(i, UCOL_ID).Value
        arr(k, 2) = ws.Cells(i, UCOL_USUARIO).Value
        arr(k, 3) = ws.Cells(i, UCOL_NOMBRE).Value
        arr(k, 4) = ws.Cells(i, UCOL_ROL).Value
        arr(k, 5) = ws.Cells(i, UCOL_ACTIVO).Value
        arr(k, 6) = ws.Cells(i, UCOL_INTENTOS).Value
        arr(k, 7) = ws.Cells(i, UCOL_ULTIMO_ACCESO).Value
        arr(k, 8) = i   ' fila real en la hoja
    Next i
    
    ListarUsuarios = arr
End Function

' -------------------------------------------------------------------
' 3. SIGUIENTE ID DISPONIBLE
' -------------------------------------------------------------------
Public Function SiguienteIDUsuario() As Long
    SiguienteIDUsuario = 1
    If Not ExisteHoja(HOJA_USUARIOS) Then Exit Function
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, UCOL_ID).End(xlUp).Row
    If lastRow < 2 Then Exit Function
    
    Dim maxID As Long, i As Long, v As Long
    For i = 2 To lastRow
        v = CLng(Val(CStr(ws.Cells(i, UCOL_ID).Value)))
        If v > maxID Then maxID = v
    Next i
    SiguienteIDUsuario = maxID + 1
End Function

' -------------------------------------------------------------------
' 4. VALIDAR FUERZA DE CLAVE
' -------------------------------------------------------------------
Public Function ValidarClaveFuerte(ByVal clave As String, _
                                    ByRef mensaje As String) As Boolean
    ValidarClaveFuerte = False
    If Len(clave) < MIN_LONG_CLAVE Then
        mensaje = "La clave debe tener al menos " & MIN_LONG_CLAVE & " caracteres."
        Exit Function
    End If
    If Not TieneMayuscula(clave) Then
        mensaje = "La clave debe contener al menos una letra mayúscula."
        Exit Function
    End If
    If Not TieneMinuscula(clave) Then
        mensaje = "La clave debe contener al menos una letra minúscula."
        Exit Function
    End If
    If Not TieneDigito(clave) Then
        mensaje = "La clave debe contener al menos un dígito."
        Exit Function
    End If
    If Not TieneEspecial(clave) Then
        mensaje = "La clave debe contener al menos un carácter especial (!@#$%...)."
        Exit Function
    End If
    ValidarClaveFuerte = True
End Function

Private Function TieneMayuscula(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) >= "A" And Mid$(s, i, 1) <= "Z" Then TieneMayuscula = True: Exit Function
    Next
End Function
Private Function TieneMinuscula(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) >= "a" And Mid$(s, i, 1) <= "z" Then TieneMinuscula = True: Exit Function
    Next
End Function
Private Function TieneDigito(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) >= "0" And Mid$(s, i, 1) <= "9" Then TieneDigito = True: Exit Function
    Next
End Function
Private Function TieneEspecial(ByVal s As String) As Boolean
    Dim i As Long, c As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If InStr(1, "!@#$%^&*()_-+=[]{}|:;""'<>,.?/~`", c) > 0 Then
            TieneEspecial = True: Exit Function
        End If
    Next
End Function

' -------------------------------------------------------------------
' 5. INSERTAR USUARIO
' -------------------------------------------------------------------
Public Function InsertarUsuario(ByVal usuario As String, _
                                ByVal nombreCompleto As String, _
                                ByVal rol As String, _
                                ByVal clave As String, _
                                ByVal activo As Boolean) As Boolean
    InsertarUsuario = False
    If Not EsAdmin() Then
        MsgBox MSG_SIN_PERMISO, vbExclamation, "Permiso Denegado": Exit Function
    End If
    If Not ExisteHoja(HOJA_USUARIOS) Then
        MsgBox "No existe la hoja de Usuarios.", vbCritical: Exit Function
    End If
    
    usuario = UCase$(Trim$(usuario))
    nombreCompleto = Trim$(nombreCompleto)
    
    If usuario = "" Or nombreCompleto = "" Then
        MsgBox "Usuario y nombre son obligatorios.", vbExclamation: Exit Function
    End If
    If ExisteUsuario(usuario) Then
        MsgBox "El usuario '" & usuario & "' ya existe.", vbExclamation: Exit Function
    End If
    
    Dim mensaje As String
    If Not ValidarClaveFuerte(clave, mensaje) Then
        MsgBox mensaje, vbExclamation, "Clave débil": Exit Function
    End If
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    Dim fila As Long
    fila = ws.Cells(ws.Rows.count, UCOL_ID).End(xlUp).Row + 1
    If fila < 2 Then fila = 2
    
    ws.Cells(fila, UCOL_ID).Value = SiguienteIDUsuario()
    ws.Cells(fila, UCOL_USUARIO).Value = usuario
    ws.Cells(fila, UCOL_NOMBRE).Value = nombreCompleto
    ws.Cells(fila, UCOL_ROL).Value = UCase$(Trim$(rol))
    ws.Cells(fila, UCOL_HASH).Value = GenerarHash(clave)
    ws.Cells(fila, UCOL_ACTIVO).Value = IIf(activo, "SI", "NO")
    ws.Cells(fila, UCOL_INTENTOS).Value = 0
    ws.Cells(fila, UCOL_ULTIMO_ACCESO).Value = ""
    
    RegistrarHistorico ACC_CONFIG, HOJA_USUARIOS, fila, "USUARIO", "", usuario, _
                       "Usuario creado. Rol: " & rol
    InsertarUsuario = True
End Function

' -------------------------------------------------------------------
' 6. ACTUALIZAR USUARIO
' -------------------------------------------------------------------
Public Function ActualizarUsuario(ByVal fila As Long, _
                                  ByVal usuario As String, _
                                  ByVal nombreCompleto As String, _
                                  ByVal rol As String, _
                                  ByVal activo As Boolean) As Boolean
    ActualizarUsuario = False
    If Not EsAdmin() Then
        MsgBox MSG_SIN_PERMISO, vbExclamation, "Permiso Denegado": Exit Function
    End If
    If fila < 2 Then Exit Function
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    usuario = UCase$(Trim$(usuario))
    nombreCompleto = Trim$(nombreCompleto)
    
    If usuario = "" Or nombreCompleto = "" Then
        MsgBox "Usuario y nombre son obligatorios.", vbExclamation: Exit Function
    End If
    
    Dim idActual As Long
    idActual = CLng(Val(CStr(ws.Cells(fila, UCOL_ID).Value)))
    If ExisteUsuario(usuario, idActual) Then
        MsgBox "El usuario '" & usuario & "' ya existe.", vbExclamation: Exit Function
    End If
    
    Dim usuarioAnt As String, nombreAnt As String, rolAnt As String, activoAnt As String
    usuarioAnt = CStr(ws.Cells(fila, UCOL_USUARIO).Value)
    nombreAnt = CStr(ws.Cells(fila, UCOL_NOMBRE).Value)
    rolAnt = CStr(ws.Cells(fila, UCOL_ROL).Value)
    activoAnt = CStr(ws.Cells(fila, UCOL_ACTIVO).Value)
    
    ws.Cells(fila, UCOL_USUARIO).Value = usuario
    ws.Cells(fila, UCOL_NOMBRE).Value = nombreCompleto
    ws.Cells(fila, UCOL_ROL).Value = UCase$(Trim$(rol))
    ws.Cells(fila, UCOL_ACTIVO).Value = IIf(activo, "SI", "NO")
    
    If usuarioAnt <> usuario Then
        RegistrarHistorico ACC_UPDATE, HOJA_USUARIOS, fila, "USUARIO", usuarioAnt, usuario, "Cambio de usuario"
    End If
    If nombreAnt <> nombreCompleto Then
        RegistrarHistorico ACC_UPDATE, HOJA_USUARIOS, fila, "NOMBRE", nombreAnt, nombreCompleto, "Cambio de nombre"
    End If
    If UCase$(rolAnt) <> UCase$(Trim$(rol)) Then
        RegistrarHistorico ACC_UPDATE, HOJA_USUARIOS, fila, "ROL", rolAnt, UCase$(Trim$(rol)), "Cambio de rol"
    End If
    If UCase$(activoAnt) <> UCase$(IIf(activo, "SI", "NO")) Then
        RegistrarHistorico ACC_UPDATE, HOJA_USUARIOS, fila, "ACTIVO", activoAnt, IIf(activo, "SI", "NO"), "Cambio de estado"
    End If
    
    ActualizarUsuario = True
End Function

' -------------------------------------------------------------------
' 7. RESETEAR CLAVE (admin)
' -------------------------------------------------------------------
Public Function ResetearClave(ByVal fila As Long, ByVal claveNueva As String) As Boolean
    ResetearClave = False
    If Not EsAdmin() Then
        MsgBox MSG_SIN_PERMISO, vbExclamation, "Permiso Denegado": Exit Function
    End If
    If fila < 2 Then Exit Function
    
    Dim mensaje As String
    If Not ValidarClaveFuerte(claveNueva, mensaje) Then
        MsgBox mensaje, vbExclamation, "Clave débil": Exit Function
    End If
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    ws.Cells(fila, UCOL_HASH).Value = GenerarHash(claveNueva)
    ws.Cells(fila, UCOL_INTENTOS).Value = 0
    ws.Cells(fila, UCOL_ACTIVO).Value = "SI" ' reactivar si estaba bloqueado
    
    RegistrarHistorico ACC_CONFIG, HOJA_USUARIOS, fila, "CLAVE", "***", "***", _
                       "Clave reseteada por administrador"
    ResetearClave = True
End Function

' -------------------------------------------------------------------
' 8. ELIMINAR USUARIO (con validaciones de seguridad)
' -------------------------------------------------------------------
Public Function EliminarUsuario(ByVal fila As Long) As Boolean
    EliminarUsuario = False
    If Not EsAdmin() Then
        MsgBox MSG_SIN_PERMISO, vbExclamation, "Permiso Denegado": Exit Function
    End If
    If fila < 2 Then Exit Function
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets(HOJA_USUARIOS)
    Dim usuario As String
    usuario = CStr(ws.Cells(fila, UCOL_USUARIO).Value)
    
    ' No permitir eliminarse a sí mismo
    If UCase$(Trim$(usuario)) = UCase$(Trim$(gUsuarioActual)) Then
        MsgBox "No puede eliminar su propio usuario.", vbExclamation: Exit Function
    End If
    
    ' No permitir eliminar el último ADMIN activo
    If UCase$(Trim$(CStr(ws.Cells(fila, UCOL_ROL).Value))) = ROL_ADMIN Then
        Dim lastRow As Long
        lastRow = ws.Cells(ws.Rows.count, UCOL_USUARIO).End(xlUp).Row
        Dim adminsActivos As Long: adminsActivos = 0
        Dim i As Long
        For i = 2 To lastRow
            If UCase$(Trim$(CStr(ws.Cells(i, UCOL_ROL).Value))) = ROL_ADMIN And _
               UCase$(Trim$(CStr(ws.Cells(i, UCOL_ACTIVO).Value))) = "SI" Then
                adminsActivos = adminsActivos + 1
            End If
        Next i
        If adminsActivos <= 1 Then
            MsgBox "No se puede eliminar el último administrador activo.", vbExclamation
            Exit Function
        End If
    End If
    
    ws.Rows(fila).Delete
    RegistrarHistorico ACC_DELETE, HOJA_USUARIOS, fila, "USUARIO", usuario, "", _
                       "Usuario eliminado físicamente"
    EliminarUsuario = True
End Function

