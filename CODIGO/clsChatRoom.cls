VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsChatRoom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Maneja cada sala de chat de forma individual.
'---------------------------------------------------------------------------------------
Option Explicit

Private Declare Function SendMessage Lib "user32.dll" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Const EM_GETLINECOUNT As Long = &HBA

Private Type tFriendList
    FriendIndex As Integer
    FriendName As String
    FriendRoom As Byte
End Type

Private FriendList() As tFriendList

Private Type tChatHistory
    text As String
    red As Byte
    green As Byte
    blue As Byte
    bold As Byte
    italic As Byte
End Type

Private ChatHistory(1 To 200) As tChatHistory
Private LastHistory As Byte

Public SelectedRoom As Boolean
Public UsedRoom As Boolean
Public Ready As Boolean
Public ActiveRoom As Boolean
Public RoomName As String

Public NewMessage As Byte

Public Sub InitializeOwner(ByVal FriendName As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Inicializa la sala de chat como dueño.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  

    ReDim FriendList(1 To 1) As tFriendList
    FriendList(1).FriendName = FriendName
    UsedRoom = True
    Ready = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitializeOwner de clsChatRoom.cls")
End Sub

Public Sub Initialize(ByVal OwnerIndex As Integer, ByVal OwnerRoom As Byte, ByVal OwnerName As String, _
                        ByVal FriendAmount As Byte, ByRef FriendIndex() As Integer, _
                        ByRef FriendRoom() As Byte, ByRef FriendName() As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Inicializa la sala de chat con sus participantes.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    ReDim FriendList(1 To FriendAmount + 1) As tFriendList
    UsedRoom = True
    Ready = True
    
    FriendList(1).FriendIndex = OwnerIndex
    FriendList(1).FriendRoom = OwnerRoom
    FriendList(1).FriendName = OwnerName
    
    For I = 1 To FriendAmount
        FriendList(I + 1).FriendIndex = FriendIndex(I)
        FriendList(I + 1).FriendRoom = FriendRoom(I)
        FriendList(I + 1).FriendName = FriendName(I)
    Next I
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Initialize de clsChatRoom.cls")
End Sub

Public Sub AddOwnChat(ByVal chat As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Agrega una nueva linea de chat enviada por el cliente y la guarda en el historial.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim text As String
    
    text = ProfileName & "> " & chat
    
    If LastHistory <= 200 Then
        LastHistory = LastHistory + 1
        ChatHistory(LastHistory).text = text
        ChatHistory(LastHistory).red = 255
        ChatHistory(LastHistory).green = 255
        ChatHistory(LastHistory).blue = 255
        ChatHistory(LastHistory).bold = 0
        ChatHistory(LastHistory).italic = 0
    Else
        LastHistory = 1
        ChatHistory(1).text = text
        ChatHistory(1).red = 255
        ChatHistory(1).green = 255
        ChatHistory(1).blue = 255
        ChatHistory(1).bold = 0
        ChatHistory(1).italic = 0
        LastHistory = LastHistory + 1
    End If
    
    Call AddtoRichTextBox(frmAmigos.rtbChat, text, 255, 255, 255)
    If ActiveRoom = True Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), text, 255, 255, 255, , , , eMessageType.Friends)
    End If
    Call UpdateChat
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddOwnChat de clsChatRoom.cls")
End Sub
Public Sub AddChat(ByVal FriendIndex As Integer, ByVal chat As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Agrega una nueva linea de chat y la guarda en el historial.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim text As String
    Dim FriendListIndex As Integer
    
    FriendListIndex = GetFriendListIndex(FriendIndex)
    
    If FriendListIndex = 0 Then
        Call WriteWrongChat(FriendIndex)
        Exit Sub
    End If
    
    text = FriendList(FriendListIndex).FriendName & "> " & chat
    
    If LastHistory <= 200 Then
        LastHistory = LastHistory + 1
        ChatHistory(LastHistory).text = text
        ChatHistory(LastHistory).red = 255
        ChatHistory(LastHistory).green = 255
        ChatHistory(LastHistory).blue = 255
        ChatHistory(LastHistory).bold = 0
        ChatHistory(LastHistory).italic = 0
    Else
        LastHistory = 1
        ChatHistory(1).text = text
        ChatHistory(1).red = 255
        ChatHistory(1).green = 255
        ChatHistory(1).blue = 255
        ChatHistory(1).bold = 0
        ChatHistory(1).italic = 0
        LastHistory = LastHistory + 1
    End If
    
    If SelectedRoom = True Then _
        Call AddtoRichTextBox(frmAmigos.rtbChat, text, 255, 255, 255)
    If ActiveRoom = True Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), text, 255, 255, 255, , , , eMessageType.Friends)
    End If
    Call UpdateChat
    
    If SelectedRoom = False And ActiveRoom = False Then
        NewMessage = 1
        Call frmAmigos.LoadChatList
    End If
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddChat de clsChatRoom.cls")
End Sub

Public Sub AddMessage(ByVal MessageType As Byte, ByVal FriendName As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Agrega un mensaje de ingreso o retirada de la sala y lo guarda en el historial.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim text As String
    
    Select Case MessageType
        Case 0 'Ingresa
            text = FriendName & " ha ingresado a la sala."
        Case 1 'Retira
            text = FriendName & " se ha retirado de la sala."
    End Select
    
    If LastHistory <= 200 Then
        LastHistory = LastHistory + 1
        ChatHistory(LastHistory).text = text
        ChatHistory(LastHistory).red = 0
        ChatHistory(LastHistory).green = 200
        ChatHistory(LastHistory).blue = 100
        ChatHistory(LastHistory).bold = 1
        ChatHistory(LastHistory).italic = 1
    Else
        LastHistory = 1
        ChatHistory(1).text = text
        ChatHistory(1).red = 0
        ChatHistory(1).green = 200
        ChatHistory(1).blue = 100
        ChatHistory(1).bold = 1
        ChatHistory(1).italic = 1
        LastHistory = LastHistory + 1
    End If
    
    If SelectedRoom = True Then _
        Call AddtoRichTextBox(frmAmigos.rtbChat, text, 0, 200, 100, True, True)
    If ActiveRoom = True Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), text, 0, 200, 100, , , , eMessageType.Friends)
    End If
    Call UpdateChat
    
    If SelectedRoom = False And ActiveRoom = False Then
        NewMessage = 1
        Call frmAmigos.LoadChatList
    End If
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddMessage de clsChatRoom.cls")
End Sub

Public Sub AddFriend(ByVal FriendIndex As Integer, ByVal FriendRoom As Byte, ByVal FriendName As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Agrega un amigo a la sala.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim FIndex As Byte

    If GetFriendListIndex(FriendIndex) > 0 Then Exit Sub
    
    Ready = True
    
    FIndex = NewFriendIndex(FriendIndex)
    
    FriendList(FIndex).FriendIndex = FriendIndex
    FriendList(FIndex).FriendRoom = FriendRoom
    FriendList(FIndex).FriendName = FriendName
    
    Call AddMessage(0, FriendName)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddFriend de clsChatRoom.cls")
End Sub

Public Sub FriendRetires(ByVal FriendIndex As Integer)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Un amigo se retira de la sala.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim FriendListIndex As Byte
    Dim I As Byte
    
    FriendListIndex = GetFriendListIndex(FriendIndex)
    
    If FriendListIndex = 0 Then Exit Sub
    
    Call AddMessage(1, FriendList(FriendListIndex).FriendName)
    
    FriendList(FriendListIndex).FriendIndex = 0
    FriendList(FriendListIndex).FriendName = vbNullString
    FriendList(FriendListIndex).FriendRoom = 0
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex > 0 Then
            Exit For
        ElseIf I = UBound(FriendList) Then
            UsedRoom = False
            Ready = False
            ActiveRoom = False
            Erase ChatHistory
            Erase FriendList
            LastHistory = 0
        End If
    Next I
    
    Call frmAmigos.LoadChatList
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FriendRetires de clsChatRoom.cls")
End Sub

Public Sub LeaveChat(ByVal Room As Byte)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Me retiro de la sala y limpio el slot del array.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim FriendIndex() As Integer
    Dim FriendRoom() As Byte
    Dim I As Byte
    
    ReDim FriendIndex(1 To UBound(FriendList)) As Integer
    ReDim FriendRoom(1 To UBound(FriendList)) As Byte
    
    For I = 1 To UBound(FriendList)
        FriendIndex(I) = FriendList(I).FriendIndex
        FriendRoom(I) = FriendList(I).FriendRoom
    Next I

    Call WriteLeaveChat(Room, UBound(FriendList), FriendIndex, FriendRoom)
    
    UsedRoom = False
    ActiveRoom = False
    Ready = False
    Erase FriendList
    Erase ChatHistory
    LastHistory = 0
    
    Call frmAmigos.LoadChatList
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LeaveChat de clsChatRoom.cls")
End Sub

Public Sub UpdateChat()
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Si el texto tiene 200 o mas lineas se saca la primera.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim linecount As Long
    
    If SelectedRoom = False Then Exit Sub
    
    linecount = SendMessage(frmAmigos.rtbChat.hwnd, _
                  EM_GETLINECOUNT, 0, 0)
                  
    If linecount >= 200 Then
        frmAmigos.rtbChat.SelStart = InStr(1, frmAmigos.rtbChat.text, vbCrLf) + 1
        frmAmigos.rtbChat.SelLength = Len(frmAmigos.rtbChat.text) - frmAmigos.rtbChat.SelStart + 2
        frmAmigos.rtbChat.TextRTF = frmAmigos.rtbChat.SelRTF
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateChat de clsChatRoom.cls")
End Sub

Public Sub ShowChat()
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Vuelco el historial en el RichTextBox.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    frmAmigos.rtbChat.text = vbNullString
    For I = 1 To 200
        If ChatHistory(I).text <> vbNullString Then
            With ChatHistory(I)
                Call AddtoRichTextBox(frmAmigos.rtbChat, .text, .red, .green, .blue, .bold, .italic)
            End With
        Else
            Exit For
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowChat de clsChatRoom.cls")
End Sub

Private Function NewFriendIndex(ByVal FriendIndex As Integer) As Byte
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve un nuevo slot en la lista de participantes de la sala.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex = 0 Then
            NewFriendIndex = I
            Exit Function
        End If
    Next I
    
    ReDim Preserve FriendList(1 To UBound(FriendList) + 1)
    NewFriendIndex = UBound(FriendList)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NewFriendIndex de clsChatRoom.cls")
End Function

Private Function GetFriendListIndex(ByVal FriendIndex As Integer) As Byte
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el slot usando el UserIndex.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    If FriendIndex = 0 Then Exit Function
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex = FriendIndex Then
            GetFriendListIndex = I
            Exit Function
        End If
    Next I
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetFriendListIndex de clsChatRoom.cls")
End Function

Public Function GetFriendNameIndex(ByVal FriendName As String) As Byte
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 26/11/2016
' Purpose   : Devuelve el slot usando el FriendName.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    If FriendName = vbNullString Then Exit Function
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendName = FriendName Then
            GetFriendNameIndex = I
            Exit Function
        End If
    Next I
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetFriendNameIndex de clsChatRoom.cls")
End Function

Public Property Get FriendIndex(ByVal Index As Byte)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el UserIndex del slot.
'---------------------------------------------------------------------------------------
    FriendIndex = FriendList(Index).FriendIndex
End Property

Public Property Get FriendRoom(ByVal Index As Byte)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el Room del slot.
'---------------------------------------------------------------------------------------
    FriendRoom = FriendList(Index).FriendRoom
End Property

Public Property Get FriendName(ByVal Index As Byte)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve el ProfileName del slot.
'---------------------------------------------------------------------------------------
    FriendName = FriendList(Index).FriendName
End Property

Public Property Let SetFriendName(ByVal Index As Byte, ByVal Name As String)
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Otorga un ProfileName al slot.
'---------------------------------------------------------------------------------------
    FriendList(Index).FriendName = Name
End Property

Public Property Get FriendAmount()
'---------------------------------------------------------------------------------------
' Module    : clsChatRoom
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Devuelve la cantidad de participantes de la sala.
'---------------------------------------------------------------------------------------
    FriendAmount = UBound(FriendList)
End Property
