Attribute VB_Name = "modAmigos"
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Metodos y propiedades del sistema de amigos.
'---------------------------------------------------------------------------------------
Option Explicit

Public Enum eFriendState
    NotFriends = 0
    Accepted = 1
    Pending = 2
    Requesting = 3
End Enum

Public Type tFriend
    ID As Long
    Name As String
    State As eFriendState
    Online As Byte
    UserIndex As Integer
End Type

Public Function GetAccountIDFromProfile(ByVal ProfileName As String) As Long
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve el accountid desde el profilename.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim Sql As String
    Dim rs As Recordset
    
    Sql = "SELECT ID_ACCOUNT " & _
            "FROM ACCOUNT_INFO " & _
            "WHERE PROFILE_NAME = '" & ProfileName & "'"
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetAccountIDFromProfile = Val(rs.Fields("ID_ACCOUNT"))
    End If
    
    Exit Function

ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetAccountIDFromProfile del Módulo modAmigos")
End Function

Public Function GetProfileName(ByVal accountId As Long) As String
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve el ProfileName desde el AccountID.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim Sql As String
    Dim rs As Recordset
    
    Sql = "SELECT PROFILE_NAME " & _
            "FROM ACCOUNT_INFO " & _
            "WHERE ID_ACCOUNT = '" & accountId & "'"
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetProfileName = rs.Fields("PROFILE_NAME")
    End If
    
    If GetProfileName = " " Then GetProfileName = vbNullString
    
    Exit Function

ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetProfileName del Módulo modAmigos")
End Function

Public Sub SaveProfileNameDB(ByVal accountId As Long, ByVal ProfileName As String)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Guarda el ProfileName de la cuenta.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim Sql As String
    
    Sql = "UPDATE ACCOUNT_INFO " & _
            "SET PROFILE_NAME = '" & ProfileName & "' " & _
            "WHERE ID_ACCOUNT = '" & accountId & "'"
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub SaveProfileNameDB del Módulo modAmigos")
End Sub

Public Sub LoadAccountFriendsDB(ByVal UserIndex As Long)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Carga los amigos de la cuenta.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim rs As Recordset
    Dim Sql As String
    Dim I As Byte
    Set rs = New Recordset
    With UserList(UserIndex)
        If .flags.ForeverAlone = 1 Then Exit Sub
        
        
        Sql = "SELECT FRIEND_ID , " & _
                    "FRIEND_NAME , " & _
                    "FRIEND_STATE " & _
                    "FROM ACCOUNT_FRIENDS " & _
                    "WHERE ID_ACCOUNT = '" & .accountId & "'"
                    
        Set rs = ExecuteSql(Sql)
            
        If Not rs.EOF Then
                        
            ReDim .Amigo(1 To Val(rs.RecordCount)) As tFriend
               
            I = 1
            
            Do While Not rs.EOF
                .Amigo(I).State = Val(rs.Fields("FRIEND_STATE"))
                If .Amigo(I).State <> eFriendState.NotFriends Then
                    .Amigo(I).ID = Val(rs.Fields("FRIEND_ID"))
                    .Amigo(I).Name = rs.Fields("FRIEND_NAME")
                End If
                I = I + 1
                rs.MoveNext
            Loop
        Else
            ReDim .Amigo(1 To 1) As tFriend
            .Amigo(1).ID = 0
            .Amigo(1).Name = vbNullString
            .Amigo(1).State = eFriendState.NotFriends
        End If
    End With
    
    Exit Sub

ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadAccountFriendsDB del Módulo modAmigos")
End Sub

Public Sub SaveAccountFriendsDB(ByVal UserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Guarda los amigos de la cuenta.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    With UserList(UserIndex)
                
        If .flags.ForeverAlone = 1 Then Exit Sub
        
        Dim Sql As String
        Dim I As Byte

        Sql = "DELETE FROM ACCOUNT_FRIENDS " & _
                "WHERE ID_ACCOUNT = '" & .accountId & "'"
        Call ExecuteSql(Sql)
        
        For I = 1 To UBound(.Amigo)
            Sql = _
                "INSERT INTO ACCOUNT_FRIENDS VALUES ('" & _
                    CStr(.accountId) & "','" & _
                    CStr(UBound(.Amigo)) & "','" & _
                    CStr(.Amigo(I).ID) & "','" & _
                    CStr(.Amigo(I).Name) & "','" & _
                    CStr(.Amigo(I).State) & "'" & _
                ")"
            Call ExecuteSql(Sql)
        Next I
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub SaveAccountFriendsDB del Módulo modAmigos")
End Sub

Public Sub SaveFriendStateDB(ByVal accountId As Long, ByVal FriendID As Long, ByVal State As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Guarda el eFriendState de un amigo.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim Sql As String
    
    Sql = "UPDATE ACCOUNT_FRIENDS " & _
            "SET FRIEND_STATE = " & State & _
            " WHERE FRIEND_ID = " & FriendID & _
            " AND ID_ACCOUNT = " & accountId
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub SaveFriendStateDB del Módulo modAmigos")
End Sub

Public Sub AcceptFriend(ByVal UserIndex As Integer, ByVal Slot As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Acepta a un amigo pendiente.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim FriendIndex As Integer
    Dim HisFIndex As Byte
    
    With UserList(UserIndex)
        If .Amigo(Slot).State <> eFriendState.Pending Then Exit Sub
        
        FriendIndex = .Amigo(Slot).UserIndex
        If FriendIndex > 0 Then
            HisFIndex = GetFriendIndex(FriendIndex, UserIndex)
            If HisFIndex = 0 Then Exit Sub
            
            .Amigo(Slot).State = eFriendState.Accepted
            .Amigo(Slot).UserIndex = FriendIndex
            UserList(FriendIndex).Amigo(HisFIndex).State = eFriendState.Accepted
            UserList(FriendIndex).Amigo(HisFIndex).UserIndex = UserIndex
            
            Call WriteConsoleMsg(UserIndex, "Hás aceptado la solicitud de amistad de " & .Amigo(Slot).Name & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteSendFriend(UserIndex, Slot, UserList(FriendIndex).ProfileName, eFriendState.Accepted)
            Call WriteConsoleMsg(FriendIndex, .Name & " ha aceptado tu solicitud de amistad.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteSendFriend(FriendIndex, HisFIndex, .ProfileName, eFriendState.Accepted)
            Call WriteRemoveFriend(UserIndex, Slot, eFriendState.Pending)
            Call WriteRemoveFriend(FriendIndex, HisFIndex, eFriendState.Requesting)
            Call WriteSetOnlineFriend(UserIndex, Slot, True)
            Call WriteSetOnlineFriend(FriendIndex, HisFIndex, True)
        Else
            .Amigo(Slot).State = eFriendState.Accepted
            
            Call SaveFriendStateDB(.Amigo(Slot).ID, .accountId, eFriendState.Accepted)
            Call SaveFriendStateDB(.accountId, .Amigo(Slot).ID, eFriendState.Accepted)
            
            Call WriteConsoleMsg(UserIndex, "Hás aceptado la solicitud de amistad de " & .Amigo(Slot).Name & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteSendFriend(UserIndex, Slot, UserList(FriendIndex).ProfileName, eFriendState.Accepted)
            Call WriteRemoveFriend(UserIndex, Slot, eFriendState.Pending)
        End If
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub AcceptFriend del Módulo modAmigos")
End Sub

Public Sub RejectFriend(ByVal UserIndex As Integer, ByVal Slot As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Rechaza una solicitud de amistad, enviada o recibida.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim FriendIndex As Integer
    Dim MyFIndex As Byte
    Dim HisFIndex As Byte
    
    With UserList(UserIndex)
        If .Amigo(Slot).State <> eFriendState.Pending And _
            .Amigo(Slot).State <> eFriendState.Requesting Then Exit Sub
        
        FriendIndex = .Amigo(Slot).UserIndex
        If FriendIndex > 0 Then
            HisFIndex = GetFriendIndex(FriendIndex, UserIndex)
            If HisFIndex = 0 Then Exit Sub
            
            Call WriteConsoleMsg(UserIndex, "Hás rechazado la solicitud de amistad de " & .Amigo(Slot).Name & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteConsoleMsg(FriendIndex, .ProfileName & " ha rechazado la solicitud de amistad.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)

            If .Amigo(Slot).State = eFriendState.Pending Then
                Call WriteRemoveFriend(UserIndex, Slot, eFriendState.Pending)
                Call WriteRemoveFriend(FriendIndex, HisFIndex, eFriendState.Requesting)
            Else
                Call WriteRemoveFriend(UserIndex, Slot, eFriendState.Requesting)
                Call WriteRemoveFriend(FriendIndex, HisFIndex, eFriendState.Pending)
            End If
            
            .Amigo(Slot).State = eFriendState.NotFriends
            .Amigo(Slot).ID = 0
            .Amigo(Slot).UserIndex = 0
            .Amigo(Slot).Name = vbNullString
            
            UserList(FriendIndex).Amigo(HisFIndex).State = eFriendState.NotFriends
            UserList(FriendIndex).Amigo(HisFIndex).ID = 0
            UserList(FriendIndex).Amigo(HisFIndex).UserIndex = 0
            UserList(FriendIndex).Amigo(HisFIndex).Name = vbNullString
            
            Call PushFriendList(UserIndex, Slot)
            Call PushFriendList(FriendIndex, HisFIndex)
        Else
            Call WriteConsoleMsg(UserIndex, "Hás rechazado la solicitud de amistad de " & .Amigo(Slot).Name & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)

            Call WriteRemoveFriend(UserIndex, Slot, eFriendState.NotFriends)
            
            .Amigo(Slot).State = eFriendState.NotFriends
            .Amigo(Slot).ID = 0
            .Amigo(Slot).UserIndex = 0
            .Amigo(Slot).Name = vbNullString
            
            Call SaveFriendStateDB(.Amigo(Slot).ID, .accountId, eFriendState.NotFriends)
            Call SaveFriendStateDB(.accountId, .Amigo(Slot).ID, eFriendState.NotFriends)
            
            Call PushFriendList(UserIndex, Slot)
        End If
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub RejectFriend del Módulo modAmigos")
End Sub

Public Sub DeleteFriend(ByVal UserIndex As Integer, ByVal Slot As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Elimina a un amigo ya aceptado.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim FriendIndex As Integer
    Dim MyFIndex As Byte
    Dim HisFIndex As Byte

    With UserList(UserIndex)
        If .Amigo(Slot).State <> eFriendState.Accepted Then Exit Sub
        
        FriendIndex = .Amigo(Slot).UserIndex
        If FriendIndex > 0 Then
            HisFIndex = GetFriendIndex(FriendIndex, UserIndex)
            If HisFIndex = 0 Then Exit Sub
            
            Call WriteConsoleMsg(UserIndex, "Hás eliminado de tu lista de amigos a " & .Amigo(Slot).Name & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteRemoveFriend(UserIndex, Slot, eFriendState.Accepted)
            Call WriteConsoleMsg(FriendIndex, .ProfileName & " te ha eliminado de su lista de amigos.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteRemoveFriend(FriendIndex, HisFIndex, eFriendState.Accepted)
            
            .Amigo(Slot).State = eFriendState.NotFriends
            .Amigo(Slot).ID = 0
            .Amigo(Slot).UserIndex = 0
            .Amigo(Slot).Name = vbNullString
            
            UserList(FriendIndex).Amigo(HisFIndex).State = eFriendState.NotFriends
            UserList(FriendIndex).Amigo(HisFIndex).ID = 0
            UserList(FriendIndex).Amigo(HisFIndex).UserIndex = 0
            UserList(FriendIndex).Amigo(HisFIndex).Name = vbNullString
            
            Call PushFriendList(UserIndex, Slot)
            Call PushFriendList(FriendIndex, HisFIndex)
        Else
            Call WriteConsoleMsg(UserIndex, "Hás eliminado de tu lista de amigos a " & .Amigo(Slot).Name & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            
            Call WriteRemoveFriend(UserIndex, Slot, eFriendState.Accepted)
            Call SaveFriendStateDB(.Amigo(Slot).ID, .accountId, eFriendState.NotFriends)
            Call SaveFriendStateDB(.accountId, .Amigo(Slot).ID, eFriendState.NotFriends)
            
            .Amigo(Slot).State = eFriendState.NotFriends
            .Amigo(Slot).ID = 0
            .Amigo(Slot).UserIndex = 0
            .Amigo(Slot).Name = vbNullString
            
            Call PushFriendList(UserIndex, Slot)
        End If
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub DeleteFriend del Módulo modAmigos")
End Sub

Public Sub AddFriend(ByVal UserIndex As Integer, ByVal FriendName As String, ByVal NameType As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Agrega un amigo desde nombre de usuario o de perfil.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim FriendIndex As Integer
    Dim FriendAccID As Long
    Dim FriendOnlineIndex As Integer
    Dim MyFIndex As Byte
    Dim HisFIndex As Byte
    Dim ProfileName As String
    
    If NameType = 0 Then
        FriendOnlineIndex = NameIndex(FriendName)
        
        If FriendOnlineIndex = 0 Then
            Call WriteConsoleMsg(UserIndex, "El usuario " & FriendName & " no se encuentra.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Exit Sub
        End If
        
        ProfileName = UserList(FriendOnlineIndex).ProfileName
        
        If ProfileName = vbNullString Then
            Call WriteConsoleMsg(UserIndex, "El usuario " & FriendName & " no ha configurado su nombre de perfil.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Exit Sub
        ElseIf ProfileName = "NO" Then
            Call WriteConsoleMsg(UserIndex, "El usuario " & FriendName & " no tiene el sistema de amigos activado, intente agregarlo con su nombre de perfil.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Exit Sub
        End If
        
        FriendAccID = UserList(FriendOnlineIndex).accountId
    Else
        FriendOnlineIndex = GetUserIndexFromProfile(FriendName)
        
        If FriendOnlineIndex > 0 Then
            FriendAccID = UserList(FriendOnlineIndex).accountId
        End If
    End If

    If ProfileName = vbNullString Then _
        ProfileName = FriendName
        
    If UCase(ProfileName) = UCase(UserList(UserIndex).ProfileName) Then
        Call WriteConsoleMsg(UserIndex, "No puedes agregar a tu propia cuenta como amigo.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
        Exit Sub
    End If
        
    If FriendAccID = 0 Then _
        FriendAccID = GetAccountIDFromProfile(ProfileName)
    
    If FriendAccID = 0 Then
        Call WriteConsoleMsg(UserIndex, "El perfil " & ProfileName & " no existe.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
        Exit Sub
    End If
    
    If IsFriendAcc(UserIndex, FriendAccID) = eFriendState.Accepted Then
        Call WriteConsoleMsg(UserIndex, "El usuario " & ProfileName & " ya está en tu lista de amigos.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
        Exit Sub
    ElseIf IsFriendAcc(UserIndex, FriendAccID) = eFriendState.Requesting Then
        Call WriteConsoleMsg(UserIndex, "Ya enviaste una solicitud a " & ProfileName & ", debes esperar su respuesta.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
        Exit Sub
    ElseIf IsFriendAcc(UserIndex, FriendAccID) = eFriendState.Pending Then
        Call WriteConsoleMsg(UserIndex, ProfileName & " ya te ha enviado una solicitud, debes aceptarla o rechazarla.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
        Exit Sub
    End If
    
    If FriendOnlineIndex > 0 Then
        FriendIndex = FriendOnlineIndex
    Else
        FriendIndex = GetUserIndexFromAccountID(FriendAccID)
    End If
    
    With UserList(UserIndex)
        If UBound(.Amigo) >= Constantes.MaxFriends Then
            Call WriteConsoleMsg(UserIndex, "No puedes tener más de " & Constantes.MaxFriends & " amigos.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Exit Sub
        End If
        If FriendIndex > 0 Then
            If UBound(UserList(FriendIndex).Amigo) >= Constantes.MaxFriends Then
                Call WriteConsoleMsg(UserIndex, ProfileName & " no puede tener más amigos.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
                Exit Sub
            End If
            
            MyFIndex = NextOpenFriend(UserIndex)
            HisFIndex = NextOpenFriend(FriendIndex)
            If MyFIndex = 0 Or HisFIndex = 0 Then Exit Sub
            
            .Amigo(MyFIndex).ID = UserList(FriendIndex).accountId
            .Amigo(MyFIndex).Name = UserList(FriendIndex).ProfileName
            .Amigo(MyFIndex).UserIndex = FriendIndex
            .Amigo(MyFIndex).State = eFriendState.Requesting
            
            UserList(FriendIndex).Amigo(HisFIndex).ID = .accountId
            UserList(FriendIndex).Amigo(HisFIndex).Name = .ProfileName
            UserList(FriendIndex).Amigo(HisFIndex).UserIndex = UserIndex
            UserList(FriendIndex).Amigo(HisFIndex).State = eFriendState.Pending
            
            Call WriteConsoleMsg(UserIndex, "Le hás enviado una solicitud de amistad a " & ProfileName & ".", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteConsoleMsg(FriendIndex, .ProfileName & " te ha enviado una solicitud de amistad.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Call WriteSendFriend(UserIndex, MyFIndex, UserList(FriendIndex).ProfileName, eFriendState.Requesting)
            Call WriteSendFriend(FriendIndex, HisFIndex, .ProfileName, eFriendState.Pending)
        Else
            Call WriteConsoleMsg(UserIndex, ProfileName & " se encuentra desconectado.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
            Exit Sub
        End If
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub AddFriend del Módulo modAmigos")
End Sub

Public Sub CheckUpdateProfileName(ByVal UserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Envia la actualizacion de nombre de perfil a todos los amigos conectados.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    
    With UserList(UserIndex)
        For I = 1 To UBound(.Amigo)
            If .Amigo(I).Online = 1 Then
                If UserList(.Amigo(I).UserIndex).flags.ForeverAlone = 0 Then
                    Call WriteUpdateProfileName(.Amigo(I).UserIndex, .ProfileName, GetFriendIndex(.Amigo(I).UserIndex, UserIndex), UserIndex)
                End If
            End If
        Next I
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub CheckUpdateProfileName del Módulo modAmigos")
End Sub

Public Function UsedProfileName(ByVal Name As String) As Boolean
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve true si el nombre de perfil ya esta siendo utilizado.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    Dim Sql As String
    Dim rs As Recordset
    
    For I = 1 To LastUser
        If UserList(I).flags.UserLogged Then
            If UserList(I).flags.ForeverAlone = 0 Then
                If UserList(I).ProfileName = Name Then
                    UsedProfileName = True
                    Exit Function
                End If
            End If
        End If
    Next I
    
    Sql = "SELECT ID_ACCOUNT FROM ACCOUNT_INFO WHERE PROFILE_NAME = '" & Name & "' LIMIT 1"
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        UsedProfileName = True
    End If
    
    Set rs = Nothing
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function UsedProfileName del Módulo modAmigos")
End Function

Public Function NextOpenFriend(ByVal UserIndex As Integer) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Siguiente slot abierto para amigo.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    
    With UserList(UserIndex)
        For I = 1 To UBound(.Amigo)
            If .Amigo(I).State = eFriendState.NotFriends Then
                NextOpenFriend = I
                Exit Function
            End If
        Next I
        
        ReDim Preserve .Amigo(1 To UBound(.Amigo) + 1) As tFriend
        NextOpenFriend = UBound(.Amigo)
    End With
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function NextOpenFriend del Módulo modAmigos")
End Function

Public Function GetFriendIndex(ByVal UserIndex As Integer, ByVal FriendIndex As Integer) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve el slot del amigo comparando AccountID.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    
    With UserList(UserIndex)
        For I = 1 To UBound(.Amigo)
            If .Amigo(I).ID = UserList(FriendIndex).accountId Then
                GetFriendIndex = I
                Exit Function
            End If
        Next I
    End With
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetFriendIndex del Módulo modAmigos")
End Function

Public Sub PushFriendList(ByVal UserIndex As Integer, ByVal Slot As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Empuja la lista de amigos para reducir espacio.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    
        With UserList(UserIndex)
            If Slot < UBound(.Amigo) Then
                For I = Slot To UBound(.Amigo) - 1
                    .Amigo(I).ID = .Amigo(I + 1).ID
                    .Amigo(I).Name = .Amigo(I + 1).Name
                    .Amigo(I).State = .Amigo(I + 1).State
                Next I
            End If
            If UBound(.Amigo) > 1 Then
                ReDim Preserve .Amigo(1 To UBound(.Amigo) - 1) As tFriend
            End If
        End With
        
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub PushFriendList del Módulo modAmigos")
End Sub

Public Sub RearrangeFriendList(ByVal UserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Reordena la lista de amigos sacando los slots vacios.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    Dim done As Boolean
    
    With UserList(UserIndex)
        If UBound(.Amigo) <= 1 Then Exit Sub
        
        Do While done = False
            For I = 1 To UBound(.Amigo)
                If .Amigo(I).State = eFriendState.NotFriends Then
                    Call PushFriendList(UserIndex, I)
                    Exit For
                End If
                If I = UBound(.Amigo) Then done = True
            Next I
        Loop
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub RearrangeFriendList del Módulo modAmigos")
End Sub

Public Sub SetOnlineFriends(ByVal UserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Envia el mensaje de que el amigo se conecto.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    Dim FriendIndex As Integer
    Dim HisFIndex As Byte
    
    With UserList(UserIndex)
        For I = 1 To UBound(.Amigo)
            FriendIndex = GetUserIndexFromAccountID(.Amigo(I).ID)
            If FriendIndex > 0 Then
                If UserList(FriendIndex).flags.UserLogged = True Then
                    If UserList(FriendIndex).accountId = .Amigo(I).ID Then
                        If UserList(FriendIndex).flags.ForeverAlone = 0 Then
                            HisFIndex = GetFriendIndex(FriendIndex, UserIndex)
                            .Amigo(I).UserIndex = FriendIndex
                            .Amigo(I).Online = 1
                            If .Amigo(I).Name <> UserList(FriendIndex).ProfileName Then
                                .Amigo(I).Name = UserList(FriendIndex).ProfileName
                                Call WriteUpdateProfileName(UserIndex, .Amigo(I).Name, I, FriendIndex)
                            End If
                            UserList(FriendIndex).Amigo(HisFIndex).UserIndex = UserIndex
                            UserList(FriendIndex).Amigo(HisFIndex).Online = 1
                            If UserList(FriendIndex).Amigo(HisFIndex).Name <> .ProfileName Then
                                UserList(FriendIndex).Amigo(HisFIndex).Name = .ProfileName
                                Call WriteUpdateProfileName(FriendIndex, .ProfileName, HisFIndex, UserIndex)
                            End If
                            If .Amigo(I).State = eFriendState.Accepted Then
                                Call WriteSetOnlineFriend(UserIndex, I, True)
                                Call WriteSetOnlineFriend(FriendIndex, HisFIndex, True)
                                Call WriteConsoleMsg(FriendIndex, .ProfileName & " se ha conectado.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
                            End If
                        End If
                    End If
                End If
            End If
        Next I
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub SetOnlineFriends del Módulo modAmigos")
End Sub

Public Sub SetOfflineFriends(ByVal UserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Envia el mensaje de que el amigo se desconecto y lo retira de las salas de chat.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Byte
    Dim HisFIndex As Byte
    Dim FriendIndex As Integer
    
    With UserList(UserIndex)
        If .flags.ForeverAlone = 1 Then Exit Sub
        
        For I = 1 To UBound(.Amigo)
            If .Amigo(I).Online = 1 Then
                If .Amigo(I).State = eFriendState.Accepted Then
                    If UserList(.Amigo(I).UserIndex).flags.ForeverAlone = 0 Then
                        FriendIndex = .Amigo(I).UserIndex
                        HisFIndex = GetFriendIndex(FriendIndex, UserIndex)
                        UserList(FriendIndex).Amigo(HisFIndex).Online = 0
                        UserList(FriendIndex).Amigo(HisFIndex).UserIndex = 0
                        Call WriteSetOnlineFriend(FriendIndex, HisFIndex, False)
                        Call WriteFriendRetires(FriendIndex, UserIndex, 0)
                        Call WriteConsoleMsg(FriendIndex, .ProfileName & " se ha desconectado.", FontTypeNames.FONTTYPE_INFO, eMessageType.Amigos)
                    End If
                End If
            End If
        Next I
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub SetOfflineFriends del Módulo modAmigos")
End Sub

Public Sub SwitchFriendOwner(ByVal UserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Si hay otro usuario de la cuenta online que no tiene el chat activo, se lo damos.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Integer
    Dim NewIndex As Integer
    
    With UserList(UserIndex)
        If .flags.ForeverAlone = 1 Then Exit Sub
        
        For I = 1 To LastUser
            If UserList(I).flags.UserLogged = True Then
                If UserList(I).accountId = .accountId Then
                    If UserList(I).flags.ForeverAlone = 1 Then
                        NewIndex = I
                        Exit For
                    End If
                End If
            End If
        Next I
        
        If NewIndex = 0 Then Exit Sub
        
        ReDim UserList(NewIndex).Amigo(1 To UBound(.Amigo)) As tFriend
        
        For I = 1 To UBound(.Amigo)
            If .Amigo(I).State <> eFriendState.NotFriends Then
                UserList(NewIndex).Amigo(I).ID = .Amigo(I).ID
                UserList(NewIndex).Amigo(I).Name = .Amigo(I).Name
                UserList(NewIndex).Amigo(I).Online = .Amigo(I).Online
                UserList(NewIndex).Amigo(I).State = .Amigo(I).State
                UserList(NewIndex).Amigo(I).UserIndex = .Amigo(I).UserIndex
                Call WriteSendFriend(NewIndex, I, .Amigo(I).Name, .Amigo(I).State)
            End If
        Next I
        
        UserList(NewIndex).flags.ForeverAlone = 0
        UserList(NewIndex).ProfileName = .ProfileName
        
        Call SetOnlineFriends(NewIndex)
        Call WriteUpdateProfileName(NewIndex, .ProfileName, 0, NewIndex)
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub SwitchFriendOwner del Módulo modAmigos")
End Sub

Public Function GetUserIndexFromProfile(ByVal ProfileName As String) As Integer
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve el UserIndex desde el ProfileName.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Integer
    
    For I = 1 To LastUser
        If UserList(I).flags.ForeverAlone = 0 Then
            If UserList(I).ProfileName = ProfileName Then
                GetUserIndexFromProfile = I
                Exit Function
            End If
        End If
    Next I
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetUserIndexFromProfile del Módulo modAmigos")
End Function

Public Function GetUserIndexFromAccountID(ByVal accountId As Long) As Integer
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve el UserIndex desde el AccountID (no tendria que estar aca pero bueno).
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Integer
    
    For I = 1 To LastUser
        If UserList(I).flags.ForeverAlone = 0 Then
            If UserList(I).accountId = accountId Then
                GetUserIndexFromAccountID = I
                Exit Function
            End If
        End If
    Next I
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetUserIndexFromAccountID del Módulo modAmigos")
End Function

Public Function IsFriendAcc(ByVal UserIndex As Integer, ByVal FriendAcc As Long) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve el estado del amigo si la cuenta es amiga de mi cuenta.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Integer
    
    With UserList(UserIndex)
        For I = 1 To UBound(.Amigo)
            If .Amigo(I).ID = FriendAcc Then
                IsFriendAcc = .Amigo(I).State
                Exit Function
            End If
        Next I
    End With
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function IsFriendAcc del Módulo modAmigos")
End Function

Public Function IsAccountOn(ByVal UserIndex As Integer) As Boolean
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 17/09/2016
' Purpose   : Devuelve True si la cuenta esta conectada.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
    Dim I As Integer
    
    For I = 1 To LastUser
        With UserList(I)
            If .flags.UserLogged = True Then
                If I <> UserIndex Then
                    If .accountId = UserList(UserIndex).accountId Then
                        IsAccountOn = True
                        Exit Function
                    End If
                End If
            End If
        End With
    Next I
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function IsAccountOn del Módulo modAmigos")
End Function


Public Function GetUserIndexFromUserId(ByVal UserId As Long) As Integer
On Error GoTo ErrHandler
    Dim i As Integer
    
    For i = 1 To LastUser
        If UserList(i).flags.ForeverAlone = 0 Then
            If UserList(i).ID = UserId Then
                GetUserIndexFromUserId = i
                Exit Function
            End If
        End If
    Next i
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetUserIndexFromUserId del Módulo modAmigos")
End Function
