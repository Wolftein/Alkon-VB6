VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.ocx"
Begin VB.Form frmAmigos 
   BorderStyle     =   0  'None
   ClientHeight    =   6000
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   8895
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   400
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   593
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdProfile 
      Caption         =   "Nombre de perfil"
      Height          =   375
      Left            =   2160
      TabIndex        =   30
      Top             =   5520
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "X"
      Height          =   375
      Left            =   8400
      TabIndex        =   29
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton cmdSolicitudes 
      Caption         =   "Solicitudes"
      Height          =   375
      Left            =   1080
      TabIndex        =   28
      Top             =   5520
      Width           =   975
   End
   Begin VB.CommandButton cmdAgregar 
      Caption         =   "Agregar"
      Height          =   375
      Left            =   120
      TabIndex        =   27
      Top             =   5520
      Width           =   855
   End
   Begin VB.CommandButton cmdSalas 
      Caption         =   "Salas"
      Height          =   375
      Left            =   1920
      TabIndex        =   4
      Top             =   240
      Width           =   1575
   End
   Begin VB.CommandButton cmdAmigos 
      Caption         =   "Amigos"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   1695
   End
   Begin VB.TextBox txtSend 
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      Top             =   5520
      Width           =   5055
   End
   Begin RichTextLib.RichTextBox rtbChat 
      Height          =   4815
      Left            =   3600
      TabIndex        =   0
      Top             =   600
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   8493
      _Version        =   393217
      ReadOnly        =   -1  'True
      TextRTF         =   $"frmAmigos.frx":0000
   End
   Begin VB.Frame frameAmigos 
      Caption         =   "Amigos"
      Height          =   4695
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   3375
      Begin VB.VScrollBar scrAmigos 
         Height          =   4455
         Left            =   3000
         TabIndex        =   6
         Top             =   120
         Width           =   255
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   8
         Left            =   120
         TabIndex        =   15
         Top             =   4200
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   7
         Left            =   120
         TabIndex        =   14
         Top             =   3720
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   6
         Left            =   120
         TabIndex        =   13
         Top             =   3240
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   5
         Left            =   120
         TabIndex        =   12
         Top             =   2760
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   2280
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   1800
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   1320
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   840
         Width           =   2775
      End
      Begin VB.Label lblAmigo 
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   2775
      End
   End
   Begin VB.Frame frameSalas 
      Caption         =   "Salas"
      Height          =   4695
      Left            =   120
      TabIndex        =   16
      Top             =   720
      Visible         =   0   'False
      Width           =   3375
      Begin VB.VScrollBar scrSalas 
         Height          =   4455
         Left            =   3000
         TabIndex        =   17
         Top             =   120
         Width           =   255
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   8
         Left            =   120
         TabIndex        =   26
         Top             =   4200
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   7
         Left            =   120
         TabIndex        =   25
         Top             =   3720
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   6
         Left            =   120
         TabIndex        =   24
         Top             =   3240
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   5
         Left            =   120
         TabIndex        =   23
         Top             =   2760
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   4
         Left            =   120
         TabIndex        =   22
         Top             =   2280
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   21
         Top             =   1800
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   20
         Top             =   1320
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   840
         Width           =   2775
      End
      Begin VB.Label lblSala 
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   2775
      End
   End
   Begin VB.Label lblName 
      Alignment       =   2  'Center
      Height          =   255
      Left            =   3600
      TabIndex        =   1
      Top             =   120
      Width           =   4695
   End
   Begin VB.Menu mnuAmigos 
      Caption         =   "Amigos"
      Visible         =   0   'False
      Begin VB.Menu mnuAgregar 
         Caption         =   "Agregar a Sala"
      End
      Begin VB.Menu mnuEliminar 
         Caption         =   "Eliminar"
      End
   End
   Begin VB.Menu mnuSalas 
      Caption         =   "Salas"
      Visible         =   0   'False
      Begin VB.Menu mnuRetirare 
         Caption         =   "Retirarse"
      End
      Begin VB.Menu mnuActiva 
         Caption         =   "Sala Activa"
         Checked         =   -1  'True
      End
   End
End
Attribute VB_Name = "frmAmigos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : frmAmigos
' Author    : Anagrama
' Date      : 18/09/2016
' Purpose   : Formulario principal del sistema de amigos.
'---------------------------------------------------------------------------------------
Option Explicit

Private Type tFriendList
    FriendIndex As Byte
    FriendName As String
    Online As Boolean
End Type

Private Type tChatList
    Room As Byte
    Name As String
End Type

Private Showing As Byte
Private offset As Byte

Private SelectedRoom As Byte
Private ActualRoom As Byte
Private SelectedFriend As Byte

Private FriendList(1 To 9) As tFriendList
Private ChatList(1 To 9) As tChatList

Private Sub cmdAgregar_Click()
    frmAmigosAgregar.Show , frmAmigos
End Sub

Private Sub cmdAmigos_Click()
    If Showing = 1 Then
        frameSalas.Visible = False
        frameAmigos.Visible = True
        Showing = 0
        scrAmigos.value = 0
        Call ShowFriends(0)
    End If
End Sub

Private Sub cmdProfile_Click()
    Dim Name As String
    Dim text As String
    
    If ProfileName <> vbNullString Then
        text = "Su nombre actual es: " & ProfileName & ", ingrese un nuevo nombre de perfil."
    Else
        text = "Ingrese un nombre de perfil."
    End If
    
    Name = InputBox(text)
    
    If Len(Name) < 6 Or Len(Name) > 30 Then
        Call MsgBox("El nombre de perfil debe tener entre 6 y 30 caracteres.")
        Exit Sub
    End If
    
    If Name <> vbNullString Then
        Call WriteChangeProfileName(Name)
    End If
End Sub

Private Sub cmdSalas_Click()
    If Showing = 0 Then
        frameAmigos.Visible = False
        frameSalas.Visible = True
        Showing = 1
        Call LoadChatList
    End If
End Sub

Private Sub cmdSolicitudes_Click()
    frmAmigosSolicitudes.Show , frmAmigos
End Sub

Private Sub Command1_Click()
    Me.Visible = False
End Sub

Private Sub Form_Load()
    Dim Name As String
    
    Call LoadFriendList

    scrSalas.max = 0
    
    If ProfileName = vbNullString Then
        Name = InputBox("Ingrese un nombre de perfil.")
        
        If Name <> vbNullString Then
            If Len(Name) > 30 Or Len(Name) < 6 Then
                Call MsgBox("El nombre debe tener entre 6 y 30 caracteres.")
                Name = vbNullString
            End If
            
            If Name <> vbNullString Then
                Call WriteChangeProfileName(Name)
            End If
        End If
        Me.Visible = False
    End If
End Sub

Public Sub LoadFriendList()

    If UBound(Amigos) Mod 9 = 0 Then
        scrAmigos.max = UBound(Amigos) / 9 - 1
    Else
        scrAmigos.max = Int(UBound(Amigos) / 9)
    End If
    
    If scrAmigos.value > scrAmigos.max Then scrAmigos.value = scrAmigos.value - 1
    
    Call ShowFriends(scrAmigos.value)
End Sub

Public Sub UpdateFriendProfile(ByVal FriendIndex As Byte, ByVal Name As String)
    Dim I As Byte
    
    For I = 1 To 9
        If FriendList(I).FriendIndex = FriendIndex Then
            FriendList(I).FriendName = Name
            Exit For
        End If
    Next I
    
    If Showing = 0 Then
        Call ShowFriends(scrAmigos.value)
    Else
        Call ShowRooms(scrSalas.value)
    End If
End Sub

Public Sub UpdateOnlineState(ByVal FriendIndex As Byte, ByVal Online As Boolean)
    Dim I As Byte
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex = FriendIndex Then
            FriendList(I).Online = Online
            Exit For
        End If
    Next I
    
    If Showing = 0 Then
        Call ShowFriends(scrAmigos.value)
    End If
    
End Sub

Private Sub ShowFriends(ByVal Index As Byte)
    Dim I As Byte
    
    offset = Index * 9
    
    If Amigos(1).FriendIndex > 0 Then
        For I = 1 To 9
            If offset + I > UBound(Amigos) Then
                FriendList(I).FriendName = vbNullString
                FriendList(I).FriendIndex = 0
                FriendList(I).Online = False
                lblAmigo(I - 1).Caption = vbNullString
                lblAmigo(I - 1).BackColor = &H8000000F
            Else
                If Amigos(offset + I).FriendIndex > 0 Then
                    FriendList(I).FriendName = Amigos(offset + I).FriendName
                    FriendList(I).FriendIndex = offset + I
                    FriendList(I).Online = Amigos(offset + I).Online
                    lblAmigo(I - 1).Caption = FriendList(I).FriendName
                    If FriendList(I).Online Then
                        lblAmigo(I - 1).ForeColor = vbGreen
                        lblAmigo(I - 1).BackColor = &H8000000A
                    Else
                        lblAmigo(I - 1).ForeColor = vbRed
                        lblAmigo(I - 1).BackColor = &H8000000C
                    End If
                Else
                    FriendList(I).FriendName = vbNullString
                    FriendList(I).FriendIndex = 0
                    FriendList(I).Online = False
                    lblAmigo(I - 1).Caption = vbNullString
                    lblAmigo(I - 1).BackColor = &H8000000F
                End If
            End If
        Next I
    End If
End Sub

Public Sub LoadChatList()
    
    If UBound(ChatRoom) Mod 9 = 0 Then
        scrSalas.max = UBound(ChatRoom) / 9 - 1
    Else
        scrSalas.max = Int(UBound(ChatRoom) / 9)
    End If
    
    If scrSalas.value > scrSalas.max Then scrSalas.value = scrSalas.value - 1

    Call ShowRooms(scrSalas.value)

End Sub

Private Sub ShowRooms(ByVal Index As Byte)
    Dim I As Byte
    Dim f As Byte
    Dim RoomName As String
    
    offset = Index * 9
    
    For I = 1 To 9
        If offset + I > UBound(ChatRoom) Then
            lblSala(I - 1).Caption = vbNullString
            lblSala(I - 1).ToolTipText = vbNullString
            lblSala(I - 1).BackColor = &H8000000F
            ChatList(I).Room = 0
            ChatList(I).Name = vbNullString
        Else
            If ChatRoom(offset + I).UsedRoom = True Then
                If ChatRoom(offset + I).Ready = True Then
                    ChatList(I).Room = offset + I
                    RoomName = vbNullString
                    ChatList(I).Name = vbNullString
                    For f = 1 To ChatRoom(offset + I).FriendAmount
                        If f <= 3 Then
                            If RoomName <> vbNullString Then
                                RoomName = RoomName & ", " & ChatRoom(offset + I).FriendName(f)
                            Else
                                RoomName = ChatRoom(offset + I).FriendName(f)
                            End If
                        End If
                        If ChatList(I).Name <> vbNullString Then
                            ChatList(I).Name = ChatList(I).Name & ", " & ChatRoom(offset + I).FriendName(f)
                        Else
                            ChatList(I).Name = ChatRoom(offset + I).FriendName(f)
                        End If
                    Next f
                    If ChatRoom(offset + I).FriendAmount > 3 Then
                        RoomName = RoomName & "..."
                    End If
                    lblSala(I - 1).Caption = RoomName
                    lblSala(I - 1).ToolTipText = ChatList(I).Name
                    lblSala(I - 1).BackColor = &H8000000A
                End If
            Else
            lblSala(I - 1).Caption = vbNullString
            lblSala(I - 1).ToolTipText = vbNullString
            lblSala(I - 1).BackColor = &H8000000F
            ChatList(I).Room = 0
            ChatList(I).Name = vbNullString
            End If
        End If
    Next I

End Sub

Public Sub UpdateFriendOnline(ByVal FriendIndex As Byte, ByVal Online As Boolean)
    Dim I As Byte
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex = FriendIndex Then
            FriendList(I).Online = Online
            Call LoadFriendList
            Exit Sub
        End If
    Next I
End Sub

Private Sub lblAmigo_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Room As Byte
    Dim OldFriend As Byte
    
    OldFriend = SelectedFriend
    SelectedFriend = Index + 1
    
    If FriendList(SelectedFriend).FriendIndex = 0 Then Exit Sub
    
    If Button = 2 Then
        Call Me.PopUpMenu(mnuAmigos)
        Exit Sub
    End If

    If FriendList(SelectedFriend).Online = True Then
        lblName.Caption = FriendList(SelectedFriend).FriendName
        
        Room = SingleChatIndex(FriendList(SelectedFriend).FriendName)
        
        If Room > 0 Then
            If ActualRoom <> Room Then
                ActualRoom = Room
                Call ChatRoom(ActualRoom).ShowChat
            End If
        Else
            Room = NewChatRoom
            ActualRoom = Room
            Set ChatRoom(Room) = New clsChatRoom
            Call ChatRoom(Room).InitializeOwner(FriendList(SelectedFriend).FriendName)
            Call AddToRoomOwner(Room, Amigos(FriendList(SelectedFriend).FriendIndex).FriendIndex)
            Call ChatRoom(Room).ShowChat
        End If
    End If
End Sub

Private Sub lblSala_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If ChatList(Index + 1).Room = 0 Then Exit Sub
    
    SelectedRoom = Index + 1
    
    If Button = 2 Then
        If ActiveRoom = ChatList(SelectedRoom).Room Then
            mnuActiva.checked = True
        Else
            mnuActiva.checked = False
        End If
        Call Me.PopUpMenu(mnuSalas)
        Exit Sub
    End If

    If ActualRoom <> ChatList(Index + 1).Room Then
        ActualRoom = ChatList(Index + 1).Room
        
        If ActualRoom > UBound(ChatRoom) Then Exit Sub
        
        If ChatRoom(ActualRoom).UsedRoom = False Or _
            ChatRoom(ActualRoom).Ready = False Then Exit Sub
        
        Call ChatRoom(ChatList(ActualRoom).Room).ShowChat
        lblName.Caption = ChatList(Index + 1).Name
    End If

End Sub

Private Sub mnuAgregar_Click()
    Dim FriendIndex() As Integer
    Dim FriendRoom() As Byte
    Dim FriendName() As String
    Dim FriendAmount As Byte
    Dim Room As Byte
    Dim I As Byte
    
    If ActualRoom = 0 Then Exit Sub
    If ActualRoom > UBound(ChatRoom) Then Exit Sub
    If SelectedFriend = 0 Then Exit Sub
    If FriendList(SelectedFriend).Online = False Then Exit Sub
    
    ReDim FriendIndex(1 To 1) As Integer
    ReDim FriendRoom(1 To 1) As Byte
    ReDim FriendName(1 To 1) As String

    FriendAmount = ChatRoom(ActualRoom).FriendAmount
    
    If FriendAmount > 0 Then
        ReDim FriendIndex(1 To FriendAmount) As Integer
        ReDim FriendRoom(1 To FriendAmount) As Byte
        ReDim FriendName(1 To FriendAmount) As String
        
        For I = 1 To FriendAmount
            FriendIndex(I) = ChatRoom(ActualRoom).FriendIndex(I)
            FriendRoom(I) = ChatRoom(ActualRoom).FriendRoom(I)
            FriendName(I) = ChatRoom(ActualRoom).FriendName(I)
        Next I
    End If
    
    Call WriteAddToRoom(ActualRoom, Amigos(FriendList(SelectedFriend).FriendIndex).FriendIndex, _
                        FriendAmount, FriendIndex, FriendRoom, FriendName)
End Sub

Private Sub mnuEliminar_Click()
    If SelectedFriend = 0 Then Exit Sub
    If UBound(FriendList) < SelectedFriend Then Exit Sub
    Call WriteFriendMessage(3, FriendList(SelectedFriend).FriendName, 0, FriendList(SelectedFriend).FriendIndex)
End Sub

Private Sub mnuRetirare_Click()
    If SelectedRoom = 0 Then Exit Sub
    
    If UBound(ChatRoom) < ChatList(SelectedRoom).Room Then Exit Sub
    
    Call ChatRoom(ChatList(SelectedRoom).Room).LeaveChat(ChatList(SelectedRoom).Room)
End Sub

Private Sub mnuActiva_Click()
    If SelectedRoom = 0 Then Exit Sub
    If UBound(ChatRoom) < ChatList(SelectedRoom).Room Then Exit Sub
    
    If ActiveRoom < 1 Or ActiveRoom > UBound(ChatRoom) Then
        ActiveRoom = 0
    Else
        ChatRoom(ActiveRoom).ActiveRoom = False
    End If
    
    If ActiveRoom = ChatList(SelectedRoom).Room Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "La sala de chat ", 0, 200, 100, False, True)
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), ChatList(SelectedRoom).Name, 0, 200, 100, False, True, False)
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), " ha sido desmarcada como activa.", 0, 200, 100, False, True, False)
        ActiveRoom = 0
        Exit Sub
    End If
    
    ActiveRoom = ChatList(SelectedRoom).Room
    ChatRoom(ActiveRoom).ActiveRoom = True
    
    Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "La sala de chat ", 0, 200, 100, False, True)
    Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), ChatList(SelectedRoom).Name, 0, 200, 100, False, True, False)
    Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), " ha sido marcada como activa.", 0, 200, 100, False, True, False)
End Sub

Private Sub scrAmigos_Change()
    Call ShowFriends(scrAmigos.value)
End Sub

Private Sub scrSalas_Change()
    Call ShowRooms(scrSalas.value)
End Sub

Private Sub txtSend_Change()
    If Len(txtSend.text) > 100 Then
        Exit Sub
    Else
        'Make sure only valid chars are inserted (with Shift + Insert they can paste illegal chars)
        Dim I As Long
        Dim tempstr As String
        Dim CharAscii As Integer
        
        For I = 1 To Len(txtSend.text)
            CharAscii = Asc(mid$(txtSend.text, I, 1))
            If CharAscii >= vbKeySpace And CharAscii <= 250 Then
                tempstr = tempstr & Chr$(CharAscii)
            End If
        Next I
        
        txtSend.text = tempstr
    End If
End Sub

Private Sub txtSend_KeyUp(KeyCode As Integer, Shift As Integer)
    Dim Room As Byte
    Dim FriendIndex() As Integer
    Dim FriendRoom() As Byte
    Dim FriendAmount As Byte
    Dim I As Byte
    
    If ActualRoom = 0 Then Exit Sub
    If ChatList(ActualRoom).Room = 0 Then Exit Sub
    
    If KeyCode = vbKeyReturn Then
        Room = ChatList(ActualRoom).Room
        
        If ChatRoom(Room).UsedRoom = False Then Exit Sub
        If ChatRoom(Room).Ready = False Then Exit Sub
        
        FriendAmount = ChatRoom(Room).FriendAmount
        If FriendAmount = 0 Then Exit Sub
        
        ReDim FriendIndex(1 To FriendAmount) As Integer
        ReDim FriendRoom(1 To FriendAmount) As Byte
        
        For I = 1 To FriendAmount
            FriendIndex(I) = ChatRoom(Room).FriendIndex(I)
            FriendRoom(I) = ChatRoom(Room).FriendRoom(I)
        Next I
        
        Call ChatRoom(Room).AddOwnChat(txtSend.text)
        Call WriteFriendChat(txtSend.text, FriendAmount, FriendIndex, FriendRoom)
        txtSend.text = ""
        KeyCode = 0
    End If
End Sub
