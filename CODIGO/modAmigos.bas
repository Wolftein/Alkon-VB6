Attribute VB_Name = "modAmigos"
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Metodos y propiedades del sistema de amigos.
'---------------------------------------------------------------------------------------
Option Explicit

Public Type tAmigos
    FriendIndex As Byte
    FriendName As String
    Online As Boolean
End Type

Public Amigos() As tAmigos
Public AmigosPendientes() As tAmigos
Public AmigosSolicitados() As tAmigos

Public ProfileName As String

Public ActiveRoom As Byte

'Cantidad maxima de amigos por sala.
Public Const RoomMaxFriends As Byte = 30

Public AmigosNuevoMensaje As Byte

Public Function NewChatRoom() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Crea una nueva sala de chat.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(ChatRoom)
        If ChatRoom(I).UsedRoom = False Then
            NewChatRoom = I
            Exit Function
        End If
    Next I
    
    ReDim Preserve ChatRoom(1 To UBound(ChatRoom) + 1) As clsChatRoom
    NewChatRoom = UBound(ChatRoom)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NewChatRoom de modAmigos.bas")
End Function

Public Sub AddToRoomOwner(ByVal Room As Byte, ByVal FriendIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Una negrada para invitar al primer participante porque no puedo tener un array opcional como parametro.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim EmptyInt(0) As Integer
    Dim EmptyByte(0) As Byte
    Dim EmptyName(0) As String
    
    Call WriteAddToRoom(Room, FriendIndex, 0, EmptyInt, EmptyByte, EmptyName)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddToRoomOwner de modAmigos.bas")
End Sub

Public Sub AgregarAmigo(ByVal FriendIndex As Byte, ByVal FriendName As String, ByVal FriendState As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Agrega un amigo a una lista separada para cada eFriendState.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim NewIndex As Byte
    
    Select Case FriendState
        Case 1
            NewIndex = NewFriendSlot
            
            If NewIndex > 0 Then
                Amigos(NewIndex).FriendIndex = FriendIndex
                Amigos(NewIndex).FriendName = FriendName
                Call frmAmigos.LoadFriendList
            End If
        Case 2
            NewIndex = NewPendingSlot
            
            If NewIndex > 0 Then
                AmigosPendientes(NewIndex).FriendIndex = FriendIndex
                AmigosPendientes(NewIndex).FriendName = FriendName
                If frmAmigosSolicitudes.Visible = True Then
                    Call frmAmigosSolicitudes.UpdateLists
                End If
            End If
        Case 3
            NewIndex = NewRequestingSlot
            
            If NewIndex > 0 Then
                AmigosSolicitados(NewIndex).FriendIndex = FriendIndex
                AmigosSolicitados(NewIndex).FriendName = FriendName
                If frmAmigosSolicitudes.Visible = True Then
                    Call frmAmigosSolicitudes.UpdateLists
                End If
            End If
    End Select
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AgregarAmigo de modAmigos.bas")
End Sub

Public Sub RemoverAmigo(ByVal FriendIndex As Byte, ByVal FriendState As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Remueve al amigo de la lista correspondiente segun su eFriendState.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    Select Case FriendState
        Case 1
            For I = 1 To UBound(Amigos)
                If Amigos(I).FriendIndex = FriendIndex Then
                    Amigos(I).FriendIndex = 0
                    Amigos(I).FriendName = vbNullString
                    Amigos(I).Online = False
                    Call frmAmigos.LoadFriendList
                    Exit Sub
                End If
            Next I
        Case 2
            For I = 1 To UBound(AmigosPendientes)
                If AmigosPendientes(I).FriendIndex = FriendIndex Then
                    AmigosPendientes(I).FriendIndex = 0
                    AmigosPendientes(I).FriendName = vbNullString
                    If frmAmigosSolicitudes.Visible = True Then
                        Call frmAmigosSolicitudes.UpdateLists
                    End If
                    Exit Sub
                End If
            Next I
        Case 3
            For I = 1 To UBound(AmigosSolicitados)
                If AmigosSolicitados(I).FriendIndex = FriendIndex Then
                    AmigosSolicitados(I).FriendIndex = 0
                    AmigosSolicitados(I).FriendName = vbNullString
                    If frmAmigosSolicitudes.Visible = True Then
                        Call frmAmigosSolicitudes.UpdateLists
                    End If
                    Exit Sub
                End If
            Next I
    End Select
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RemoverAmigo de modAmigos.bas")
End Sub

Public Sub SetOnlineStateFriend(ByVal FriendIndex As Byte, ByVal Online As Boolean)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Setea el estado de online u offline del amigo.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim FriendListIndex As Byte
    
    For I = 1 To UBound(Amigos)
        If Amigos(I).FriendIndex = FriendIndex Then
            FriendListIndex = I
            Exit For
        End If
    Next I
    
    Amigos(FriendListIndex).Online = Online
    
    If Online = False Then
        Call FriendNameLeavesChat(Amigos(FriendListIndex).FriendName)
    End If
    
    Call frmAmigos.UpdateOnlineState(FriendListIndex, Online)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetOnlineStateFriend de modAmigos.bas")
End Sub

Public Sub UpdateFriendProfile(ByVal FriendIndex As Byte, ByVal Name As String, ByVal FriendUserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : El amigo se retira de todas las salas de chat.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim FSlot As Byte
    Dim FIndex As Byte
    
    For I = 1 To UBound(Amigos)
        If Amigos(I).FriendIndex = FriendIndex Then
            FIndex = I
            Amigos(I).FriendName = Name
            Exit For
        End If
    Next I
    
    For I = 1 To UBound(ChatRoom)
        If ChatRoom(I).UsedRoom = True Then
            For FSlot = 1 To ChatRoom(I).FriendAmount
                If ChatRoom(I).FriendIndex(FSlot) = FriendUserIndex Then
                    ChatRoom(I).SetFriendName(FSlot) = Name
                    Exit For
                End If
            Next FSlot
        End If
    Next I
    
    Call frmAmigos.UpdateFriendProfile(FIndex, Name)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateFriendProfile de modAmigos.bas")
End Sub

Public Sub FriendNameLeavesChat(ByVal FriendName As String)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : El amigo se retira de todas las salas de chat usando el nombre como identificador.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim FIndex As Byte
    Dim FAmount As Byte
    
    For I = 1 To UBound(ChatRoom)
        If ChatRoom(I).UsedRoom = True Then
            FAmount = ChatRoom(I).FriendAmount
            For FIndex = 1 To FAmount
                If FriendName = ChatRoom(I).FriendName(FIndex) Then
                    Call ChatRoom(I).FriendRetires(ChatRoom(I).FriendIndex(FIndex))
                End If
            Next FIndex
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FriendNameLeavesChat de modAmigos.bas")
End Sub

Public Sub FriendLeavesChat(ByVal FriendIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : El amigo se retira de todas las salas de chat.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim FIndex As Byte
    Dim FAmount As Byte
    
    For I = 1 To UBound(ChatRoom)
        If ChatRoom(I).UsedRoom = True Then
            FAmount = ChatRoom(I).FriendAmount
            For FIndex = 1 To FAmount
                If FIndex = ChatRoom(I).FriendIndex(FIndex) Then
                    Call ChatRoom(I).FriendRetires(FriendIndex)
                End If
            Next FIndex
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FriendLeavesChat de modAmigos.bas")
End Sub

Public Sub SendActiveChat(ByVal chat As String)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 26/09/2016
' Purpose   : Envia un mensaje a la sala activa.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim FriendAmount As Byte
    Dim FriendIndex() As Integer
    Dim FriendRoom() As Byte
    
    If ActiveRoom <= 0 Or ActiveRoom > UBound(ChatRoom) Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "No tienes ninguna sala de chat activa.", 255, 255, 255, , , , eMessageType.Friends)
        Exit Sub
    End If
    
    If ChatRoom(ActiveRoom).UsedRoom = False Or ChatRoom(ActiveRoom).Ready = False Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "No tienes ninguna sala de chat activa.", 255, 255, 255, , , , eMessageType.Friends)
        Exit Sub
    End If
    
    FriendAmount = ChatRoom(ActiveRoom).FriendAmount
    If FriendAmount = 0 Then Exit Sub
    
    ReDim FriendIndex(1 To FriendAmount) As Integer
    ReDim FriendRoom(1 To FriendAmount) As Byte
    
    For I = 1 To FriendAmount
        FriendIndex(I) = ChatRoom(ActiveRoom).FriendIndex(I)
        FriendRoom(I) = ChatRoom(ActiveRoom).FriendRoom(I)
    Next I
    
    Call ChatRoom(ActiveRoom).AddOwnChat(chat)
    Call WriteFriendChat(chat, FriendAmount, FriendIndex, FriendRoom)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendActiveChat de modAmigos.bas")
End Sub
Private Function NewFriendSlot() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un slot vacio en la lista de amigos.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(Amigos)
        If Amigos(I).FriendIndex = 0 Then
            NewFriendSlot = I
            Exit Function
        End If
    Next I
    
    ReDim Preserve Amigos(1 To UBound(Amigos) + 1) As tAmigos
    NewFriendSlot = UBound(Amigos)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NewFriendSlot de modAmigos.bas")
End Function

Private Function NewPendingSlot() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un slot vacio en la lista de amigos pendientes.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(Amigos)
        If AmigosPendientes(I).FriendIndex = 0 Then
            NewPendingSlot = I
            Exit Function
        End If
    Next I
    
    ReDim Preserve AmigosPendientes(1 To UBound(AmigosPendientes) + 1) As tAmigos
    NewPendingSlot = UBound(AmigosPendientes)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NewPendingSlot de modAmigos.bas")
End Function

Private Function NewRequestingSlot() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un slot vacio en la lista de amigos solicitados.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(Amigos)
        If AmigosSolicitados(I).FriendIndex = 0 Then
            NewRequestingSlot = I
            Exit Function
        End If
    Next I
    
    ReDim Preserve AmigosSolicitados(1 To UBound(AmigosSolicitados) + 1) As tAmigos
    NewRequestingSlot = UBound(AmigosSolicitados)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NewRequestingSlot de modAmigos.bas")
End Function

Public Function SingleChatIndex(ByVal FriendName As String) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el room de chat 1 a 1 si es que existe.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(ChatRoom)
        If ChatRoom(I).UsedRoom = True Then
            If ChatRoom(I).FriendAmount = 1 Then
                If ChatRoom(I).FriendName(1) = FriendName Then
                    SingleChatIndex = I
                    Exit Function
                End If
            End If
        End If
    Next I
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SingleChatIndex de modAmigos.bas")
End Function

Public Function GetFriendSlot(ByVal FriendIndex As Byte) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el slot que corresponda al indice de amigo indicado.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(Amigos)
        If Amigos(I).FriendIndex = FriendIndex Then
            GetFriendSlot = I
            Exit Function
        End If
    Next I
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetFriendSlot de modAmigos.bas")
End Function

