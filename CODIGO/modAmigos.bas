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

Public Function NewChatRoom() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Crea una nueva sala de chat.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    For i = 1 To UBound(ChatRoom)
        If ChatRoom(i).UsedRoom = False Then
            NewChatRoom = i
            Exit Function
        End If
    Next i
    
    ReDim Preserve ChatRoom(1 To UBound(ChatRoom) + 1) As clsChatRoom
    NewChatRoom = UBound(ChatRoom)
End Function

Public Sub AddToRoomOwner(ByVal Room As Byte, ByVal FriendIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Una negrada para invitar al primer participante porque no puedo tener un array opcional como parametro.
'---------------------------------------------------------------------------------------
    Dim EmptyInt(0) As Integer
    Dim EmptyByte(0) As Byte
    Dim EmptyName(0) As String
    
    Call WriteAddToRoom(Room, FriendIndex, 0, EmptyInt, EmptyByte, EmptyName)
End Sub

Public Sub AgregarAmigo(ByVal FriendIndex As Byte, ByVal FriendName As String, ByVal FriendState As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Agrega un amigo a una lista separada para cada eFriendState.
'---------------------------------------------------------------------------------------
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
End Sub

Public Sub RemoverAmigo(ByVal FriendIndex As Byte, ByVal FriendState As Byte)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Remueve al amigo de la lista correspondiente segun su eFriendState.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    Select Case FriendState
        Case 1
            For i = 1 To UBound(Amigos)
                If Amigos(i).FriendIndex = FriendIndex Then
                    Amigos(i).FriendIndex = 0
                    Amigos(i).FriendName = vbNullString
                    Amigos(i).Online = False
                    If frmAmigos.Visible = True Then
                        Call frmAmigos.LoadFriendList
                    End If
                    Exit Sub
                End If
            Next i
        Case 2
            For i = 1 To UBound(AmigosPendientes)
                If AmigosPendientes(i).FriendIndex = FriendIndex Then
                    AmigosPendientes(i).FriendIndex = 0
                    AmigosPendientes(i).FriendName = vbNullString
                    If frmAmigosSolicitudes.Visible = True Then
                        Call frmAmigosSolicitudes.UpdateLists
                    End If
                    Exit Sub
                End If
            Next i
        Case 3
            For i = 1 To UBound(AmigosSolicitados)
                If AmigosSolicitados(i).FriendIndex = FriendIndex Then
                    AmigosSolicitados(i).FriendIndex = 0
                    AmigosSolicitados(i).FriendName = vbNullString
                    If frmAmigosSolicitudes.Visible = True Then
                        Call frmAmigosSolicitudes.UpdateLists
                    End If
                    Exit Sub
                End If
            Next i
    End Select
    
End Sub

Public Sub SetOnlineStateFriend(ByVal FriendIndex As Byte, ByVal Online As Boolean)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Setea el estado de online u offline del amigo.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    Dim FriendListIndex As Byte
    
    For i = 1 To UBound(Amigos)
        If Amigos(i).FriendIndex = FriendIndex Then
            FriendListIndex = i
            Exit For
        End If
    Next i
    
    Amigos(FriendListIndex).Online = Online
    
    If Online = False Then
        Call FriendNameLeavesChat(Amigos(FriendListIndex).FriendName)
    End If
    
    Call frmAmigos.UpdateOnlineState(FriendListIndex, Online)
    
End Sub

Public Sub UpdateFriendProfile(ByVal FriendIndex As Byte, ByVal Name As String, ByVal FriendUserIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : El amigo se retira de todas las salas de chat.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    Dim FSlot As Byte
    Dim FIndex As Byte
    
    For i = 1 To UBound(Amigos)
        If Amigos(i).FriendIndex = FriendIndex Then
            FIndex = i
            Amigos(i).FriendName = Name
            Exit For
        End If
    Next i
    
    For i = 1 To UBound(ChatRoom)
        If ChatRoom(i).UsedRoom = True Then
            For FSlot = 1 To ChatRoom(i).FriendAmount
                If ChatRoom(i).FriendIndex(FSlot) = FriendUserIndex Then
                    ChatRoom(i).SetFriendName(FSlot) = Name
                    Exit For
                End If
            Next FSlot
        End If
    Next i
    
    Call frmAmigos.UpdateFriendProfile(FIndex, Name)
End Sub

Public Sub FriendNameLeavesChat(ByVal FriendName As String)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : El amigo se retira de todas las salas de chat usando el nombre como identificador.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    Dim FIndex As Byte
    Dim FAmount As Byte
    
    For i = 1 To UBound(ChatRoom)
        If ChatRoom(i).UsedRoom = True Then
            FAmount = ChatRoom(i).FriendAmount
            For FIndex = 1 To FAmount
                If FriendName = ChatRoom(i).FriendName(FIndex) Then
                    Call ChatRoom(i).FriendRetires(ChatRoom(i).FriendIndex(FIndex))
                End If
            Next FIndex
        End If
    Next i
End Sub

Public Sub FriendLeavesChat(ByVal FriendIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : El amigo se retira de todas las salas de chat.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    Dim FIndex As Byte
    Dim FAmount As Byte
    
    For i = 1 To UBound(ChatRoom)
        If ChatRoom(i).UsedRoom = True Then
            FAmount = ChatRoom(i).FriendAmount
            For FIndex = 1 To FAmount
                If FIndex = ChatRoom(i).FriendIndex(FIndex) Then
                    Call ChatRoom(i).FriendRetires(FriendIndex)
                End If
            Next FIndex
        End If
    Next i
End Sub

Public Sub SendActiveChat(ByVal Chat As String)
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 26/09/2016
' Purpose   : Envia un mensaje a la sala activa.
'---------------------------------------------------------------------------------------
    Dim i As Byte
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
    
    For i = 1 To FriendAmount
        FriendIndex(i) = ChatRoom(ActiveRoom).FriendIndex(i)
        FriendRoom(i) = ChatRoom(ActiveRoom).FriendRoom(i)
    Next i
    
    Call ChatRoom(ActiveRoom).AddOwnChat(Chat)
    Call WriteFriendChat(Chat, FriendAmount, FriendIndex, FriendRoom)
End Sub
Private Function NewFriendSlot() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un slot vacio en la lista de amigos.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    For i = 1 To UBound(Amigos)
        If Amigos(i).FriendIndex = 0 Then
            NewFriendSlot = i
            Exit Function
        End If
    Next i
    
    ReDim Preserve Amigos(1 To UBound(Amigos) + 1) As tAmigos
    NewFriendSlot = UBound(Amigos)
End Function

Private Function NewPendingSlot() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un slot vacio en la lista de amigos pendientes.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    For i = 1 To UBound(Amigos)
        If AmigosPendientes(i).FriendIndex = 0 Then
            NewPendingSlot = i
            Exit Function
        End If
    Next i
    
    ReDim Preserve AmigosPendientes(1 To UBound(AmigosPendientes) + 1) As tAmigos
    NewPendingSlot = UBound(AmigosPendientes)
End Function

Private Function NewRequestingSlot() As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un slot vacio en la lista de amigos solicitados.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    For i = 1 To UBound(Amigos)
        If AmigosSolicitados(i).FriendIndex = 0 Then
            NewRequestingSlot = i
            Exit Function
        End If
    Next i
    
    ReDim Preserve AmigosSolicitados(1 To UBound(AmigosSolicitados) + 1) As tAmigos
    NewRequestingSlot = UBound(AmigosSolicitados)
End Function

Public Function SingleChatIndex(ByVal FriendName As String) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el room de chat 1 a 1 si es que existe.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    For i = 1 To UBound(ChatRoom)
        If ChatRoom(i).UsedRoom = True Then
            If ChatRoom(i).FriendAmount = 1 Then
                If ChatRoom(i).FriendName(1) = FriendName Then
                    SingleChatIndex = i
                    Exit Function
                End If
            End If
        End If
    Next i
    
End Function

Public Function GetFriendSlot(ByVal FriendIndex As Byte) As Byte
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el slot que corresponda al indice de amigo indicado.
'---------------------------------------------------------------------------------------
    Dim i As Byte
    
    For i = 1 To UBound(Amigos)
        If Amigos(i).FriendIndex = FriendIndex Then
            GetFriendSlot = i
            Exit Function
        End If
    Next i
End Function

