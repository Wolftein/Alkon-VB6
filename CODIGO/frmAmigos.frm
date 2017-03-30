VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.ocx"
Begin VB.Form frmAmigos 
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9600
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   460
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.VScrollBar scrBar 
      Height          =   4335
      Left            =   3495
      TabIndex        =   3
      Top             =   1815
      Width           =   255
   End
   Begin VB.TextBox txtSend 
      BackColor       =   &H80000001&
      BorderStyle     =   0  'None
      ForeColor       =   &H8000000F&
      Height          =   375
      Left            =   4440
      TabIndex        =   2
      Top             =   6480
      Width           =   4695
   End
   Begin RichTextLib.RichTextBox rtbChat 
      Height          =   5355
      Left            =   4470
      TabIndex        =   0
      Top             =   870
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   9446
      _Version        =   393217
      BackColor       =   -2147483647
      BorderStyle     =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      TextRTF         =   $"frmAmigos.frx":0000
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   6
      Left            =   720
      TabIndex        =   18
      Top             =   5610
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   6
      Left            =   630
      Top             =   5520
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   5
      Left            =   720
      TabIndex        =   17
      Top             =   5010
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   5
      Left            =   630
      Top             =   4920
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   4
      Left            =   720
      TabIndex        =   16
      Top             =   4410
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   4
      Left            =   630
      Top             =   4320
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   3
      Left            =   720
      TabIndex        =   15
      Top             =   3795
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   3
      Left            =   630
      Top             =   3705
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   2
      Left            =   720
      TabIndex        =   14
      Top             =   3180
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   2
      Left            =   630
      Top             =   3090
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   1
      Left            =   720
      TabIndex        =   13
      Top             =   2565
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   1
      Left            =   630
      Top             =   2475
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblSala 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   465
      Index           =   0
      Left            =   720
      TabIndex        =   12
      Top             =   1935
      Visible         =   0   'False
      Width           =   2625
   End
   Begin VB.Image imgSala 
      Height          =   630
      Index           =   0
      Left            =   630
      Top             =   1845
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   6
      Left            =   1005
      TabIndex        =   11
      Top             =   5715
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   6
      Left            =   630
      Top             =   5520
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   5
      Left            =   1005
      TabIndex        =   10
      Top             =   5115
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   5
      Left            =   630
      Top             =   4920
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   4
      Left            =   1005
      TabIndex        =   9
      Top             =   4515
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   4
      Left            =   630
      Top             =   4320
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   3
      Left            =   1005
      TabIndex        =   8
      Top             =   3915
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   3
      Left            =   630
      Top             =   3705
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   2
      Left            =   1005
      TabIndex        =   7
      Top             =   3315
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   2
      Left            =   630
      Top             =   3090
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   1
      Left            =   1005
      TabIndex        =   6
      Top             =   2715
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   1
      Left            =   630
      Top             =   2475
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Label lblProfile 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000F&
      Height          =   255
      Left            =   1200
      TabIndex        =   5
      Top             =   285
      Width           =   2655
   End
   Begin VB.Label lblAmigo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Index           =   0
      Left            =   1005
      TabIndex        =   4
      Top             =   2040
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Image imgAmigo 
      Height          =   630
      Index           =   0
      Left            =   630
      Top             =   1845
      Visible         =   0   'False
      Width           =   2760
   End
   Begin VB.Image imgSalas 
      Height          =   450
      Left            =   2220
      Top             =   1125
      Width           =   1290
   End
   Begin VB.Image imgAmigos 
      Height          =   450
      Left            =   900
      Top             =   1125
      Width           =   1290
   End
   Begin VB.Image imgProfile 
      Height          =   315
      Left            =   2880
      Top             =   6525
      Width           =   1305
   End
   Begin VB.Image imgSolicitudes 
      Height          =   315
      Left            =   1560
      Top             =   6525
      Width           =   1305
   End
   Begin VB.Image imgAgregar 
      Height          =   315
      Left            =   240
      Top             =   6525
      Width           =   1305
   End
   Begin VB.Image imgSalir 
      Height          =   195
      Left            =   9255
      Top             =   150
      Width           =   195
   End
   Begin VB.Label lblName 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000F&
      Height          =   255
      Left            =   4440
      TabIndex        =   1
      Top             =   330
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

Private FriendList(1 To 7) As tFriendList
Private ChatList(1 To 7) As tChatList

Private picSala As Picture
Private picSalaSelect As Picture
Private picSalaNuevoMensaje As Picture
Private picAmigoOn As Picture
Private picAmigoOff As Picture

Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonAgregar As clsGraphicalButton
Private cBotonSolicitudes As clsGraphicalButton
Private cBotonPerfil As clsGraphicalButton
Private cBotonAmigos As clsGraphicalButton
Private cBotonSalas As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then Me.Visible = False
End Sub

Private Sub imgAgregar_Click()
    frmAmigosAgregar.Show , frmAmigos
End Sub

Private Sub imgAmigos_Click()
On Error GoTo ErrHandler
  
    If Showing = 1 Then
        Showing = 0
        scrBar.value = 0
        Call cBotonAmigos.EnableButton(False)
        Call cBotonSalas.EnableButton(True)
        Call LoadFriendList
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAmigos_Click de frmAmigos.frm")
End Sub

Private Sub imgProfile_Click()
    Call frmAmigosPerfil.Show(, Me)
End Sub

Private Sub imgSalas_Click()
On Error GoTo ErrHandler
  
    If Showing = 0 Then
        scrBar.value = 0
        Showing = 1
        Call cBotonAmigos.EnableButton(True)
        Call cBotonSalas.EnableButton(False)
        Call LoadChatList
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSalas_Click de frmAmigos.frm")
End Sub

Private Sub imgSalir_Click()
On Error GoTo ErrHandler
  
    Me.Visible = False
    frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSalir_Click de frmAmigos.frm")
End Sub

Private Sub imgSolicitudes_Click()
    Call frmAmigosSolicitudes.UpdateLists
    frmAmigosSolicitudes.Show , frmAmigos
End Sub

Private Sub Form_Load()

On Error GoTo ErrHandler
  
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaAmigos.jpg")
    
    Call LoadButtons
    
    Call LoadFriendList

    Call cBotonAmigos.EnableButton(False)
    Call cBotonSalas.EnableButton(True)
        
    scrBar.max = 0
    
    ActualRoom = 0
    SelectedRoom = 0
    ActiveRoom = 0
    
    If ProfileName = vbNullString Then
        Me.Visible = False
    End If
    
    lblProfile.Caption = ProfileName
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmAmigos.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    Set cBotonCerrar = New clsGraphicalButton
    Set cBotonAgregar = New clsGraphicalButton
    Set cBotonSolicitudes = New clsGraphicalButton
    Set cBotonPerfil = New clsGraphicalButton
    Set cBotonAmigos = New clsGraphicalButton
    Set cBotonSalas = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

    Set picSala = LoadPicture(GrhPath & "MarcoAmigoSala.jpg")
    Set picSalaSelect = LoadPicture(GrhPath & "MarcoAmigoSalaSeleccionada.jpg")
    Set picSalaNuevoMensaje = LoadPicture(GrhPath & "MarcoAmigoSalaNuevoMensaje.jpg")
    Set picAmigoOn = LoadPicture(GrhPath & "MarcoAmigoOnline.jpg")
    Set picAmigoOff = LoadPicture(GrhPath & "MarcoAmigoOffline.jpg")
    
    Call cBotonAgregar.Initialize(imgAgregar, GrhPath & "BotonAmigosAgregar.jpg", _
                                    GrhPath & "BotonAmigosAgregarRollover.jpg", _
                                    GrhPath & "BotonAmigosAgregarClick.jpg", Me)

    Call cBotonSolicitudes.Initialize(imgSolicitudes, GrhPath & "BotonAmigosSolicitudes.jpg", _
                                    GrhPath & "BotonAmigosSolicitudesRollover.jpg", _
                                    GrhPath & "BotonAmigosSolicitudesClick.jpg", Me)
                                    
    Call cBotonPerfil.Initialize(imgProfile, GrhPath & "BotonAmigosNombre.jpg", _
                                    GrhPath & "BotonAmigosNombreRollover.jpg", _
                                    GrhPath & "BotonAmigosNombreClick.jpg", Me)
                                    
    Call cBotonAmigos.Initialize(imgAmigos, GrhPath & "BotonAmigos.jpg", _
                                    GrhPath & "BotonAmigosRollover.jpg", _
                                    GrhPath & "BotonAmigosClick.jpg", Me, GrhPath & "BotonAmigosClick.jpg")
                                    
    Call cBotonSalas.Initialize(imgSalas, GrhPath & "BotonAmigosSalas.jpg", _
                                    GrhPath & "BotonAmigosSalasRollover.jpg", _
                                    GrhPath & "BotonAmigosSalasClick.jpg", Me, GrhPath & "BotonAmigosSalasClick.jpg")
                                    
    Call cBotonCerrar.Initialize(imgSalir, GrhPath & "BotonCruzSalir.jpg", _
                                    GrhPath & "BotonCruzSalirRollover.jpg", _
                                    GrhPath & "BotonCruzSalirClick.jpg", Me)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmAmigos.frm")
End Sub

Public Sub LoadFriendList()
On Error GoTo ErrHandler
  

    If UBound(Amigos) Mod 7 = 0 Then
        scrBar.max = UBound(Amigos) / 7 - 1
    Else
        scrBar.max = Int(UBound(Amigos) / 7)
    End If
    
    If scrBar.value > scrBar.max Then scrBar.value = scrBar.value - 1
    
    Call ShowFriends(scrBar.value)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadFriendList de frmAmigos.frm")
End Sub

Public Sub UpdateFriendProfile(ByVal FriendIndex As Byte, ByVal Name As String)
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To 7
        If FriendList(I).FriendIndex = FriendIndex Then
            FriendList(I).FriendName = Name
            Exit For
        End If
    Next I
    
    If Showing = 0 Then
        Call ShowFriends(scrBar.value)
    Else
        Call ShowRooms(scrBar.value)
    End If
    
    If ActualRoom > 0 Then
        lblName.Caption = ChatRoom(ActualRoom).RoomName
    End If
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateFriendProfile de frmAmigos.frm")
End Sub

Public Sub UpdateOnlineState(ByVal FriendIndex As Byte, ByVal Online As Boolean)
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex = FriendIndex Then
            FriendList(I).Online = Online
            Exit For
        End If
    Next I
    
    If Showing = 0 Then
        Call ShowFriends(scrBar.value)
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateOnlineState de frmAmigos.frm")
End Sub

Private Sub ShowFriends(ByVal Index As Byte)
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    If Showing = 1 Then Exit Sub
    
    offset = Index * 7

    For I = 1 To 7
        lblSala(I - 1).Visible = False
        imgSala(I - 1).Visible = False
        If offset + I > UBound(Amigos) Then
            FriendList(I).FriendName = vbNullString
            FriendList(I).FriendIndex = 0
            FriendList(I).Online = False
            lblAmigo(I - 1).Visible = False
            imgAmigo(I - 1).Visible = False
        Else
            If Amigos(offset + I).FriendIndex > 0 Then
                FriendList(I).FriendName = Amigos(offset + I).FriendName
                FriendList(I).FriendIndex = offset + I
                FriendList(I).Online = Amigos(offset + I).Online
                lblAmigo(I - 1).Caption = FriendList(I).FriendName
                If FriendList(I).Online Then
                    imgAmigo(I - 1).Picture = picAmigoOn
                Else
                    imgAmigo(I - 1).Picture = picAmigoOff
                End If
                lblAmigo(I - 1).Visible = True
                imgAmigo(I - 1).Visible = True
            Else
                FriendList(I).FriendName = vbNullString
                FriendList(I).FriendIndex = 0
                FriendList(I).Online = False
                lblAmigo(I - 1).Visible = False
                imgAmigo(I - 1).Visible = False
            End If
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowFriends de frmAmigos.frm")
End Sub

Public Sub LoadChatList()
On Error GoTo ErrHandler
  
    
    If UBound(ChatRoom) Mod 7 = 0 Then
        scrBar.max = UBound(ChatRoom) / 7 - 1
    Else
        scrBar.max = Int(UBound(ChatRoom) / 7)
    End If
    
    If scrBar.value > scrBar.max Then scrBar.value = scrBar.value - 1

    Call ShowRooms(scrBar.value)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadChatList de frmAmigos.frm")
End Sub

Private Sub ShowRooms(ByVal Index As Byte)
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim f As Byte
    Dim RoomName As String
    
    If Showing = 0 Then Exit Sub
    
    offset = Index * 7
    
    For I = 1 To 7
        lblAmigo(I - 1).Visible = False
        imgAmigo(I - 1).Visible = False
        If offset + I > UBound(ChatRoom) Then
            lblSala(I - 1).Caption = vbNullString
            lblSala(I - 1).ToolTipText = vbNullString
            lblSala(I - 1).Visible = False
            imgSala(I - 1).Visible = False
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
                    lblSala(I - 1).Visible = True
                    imgSala(I - 1).Visible = True
                    ChatRoom(offset + I).RoomName = RoomName
                    If ChatList(I).Room = ActualRoom Then
                        imgSala(I - 1).Picture = picSalaSelect
                    Else
                        If ChatRoom(offset + I).NewMessage > 0 Then
                            imgSala(I - 1).Picture = picSalaNuevoMensaje
                        Else
                            imgSala(I - 1).Picture = picSala
                        End If
                    End If
                End If
            Else
            lblSala(I - 1).Caption = vbNullString
            lblSala(I - 1).ToolTipText = vbNullString
            lblSala(I - 1).Visible = False
            imgSala(I - 1).Visible = False
            ChatList(I).Room = 0
            ChatList(I).Name = vbNullString
            End If
        End If
    Next I

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowRooms de frmAmigos.frm")
End Sub

Public Sub UpdateFriendOnline(ByVal FriendIndex As Byte, ByVal Online As Boolean)
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    For I = 1 To UBound(FriendList)
        If FriendList(I).FriendIndex = FriendIndex Then
            FriendList(I).Online = Online
            Call LoadFriendList
            Exit Sub
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateFriendOnline de frmAmigos.frm")
End Sub

Private Sub imgAmigo_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Room As Byte
On Error GoTo ErrHandler
  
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
                If ActualRoom > 0 Then _
                    ChatRoom(ActualRoom).SelectedRoom = False
                ActualRoom = Room
                ChatRoom(ActualRoom).SelectedRoom = True
                Call ChatRoom(ActualRoom).ShowChat
            End If
        Else
            Room = NewChatRoom
            If ActualRoom > 0 Then _
                ChatRoom(ActualRoom).SelectedRoom = False
            ActualRoom = Room
            Set ChatRoom(Room) = New clsChatRoom
            Call ChatRoom(Room).InitializeOwner(FriendList(SelectedFriend).FriendName)
            Call AddToRoomOwner(Room, Amigos(FriendList(SelectedFriend).FriendIndex).FriendIndex)
            ChatRoom(ActualRoom).SelectedRoom = True
            Call ChatRoom(Room).ShowChat
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAmigo_MouseUp de frmAmigos.frm")
End Sub

Private Sub lblAmigo_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Room As Byte
On Error GoTo ErrHandler
  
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
                If ActualRoom > 0 Then _
                    ChatRoom(ActualRoom).SelectedRoom = False
                ActualRoom = Room
                ChatRoom(ActualRoom).SelectedRoom = True
                Call ChatRoom(ActualRoom).ShowChat
            End If
        Else
            Room = NewChatRoom
            If ActualRoom > 0 Then _
                ChatRoom(ActualRoom).SelectedRoom = False
            ActualRoom = Room
            Set ChatRoom(Room) = New clsChatRoom
            Call ChatRoom(Room).InitializeOwner(FriendList(SelectedFriend).FriendName)
            Call AddToRoomOwner(Room, Amigos(FriendList(SelectedFriend).FriendIndex).FriendIndex)
            ChatRoom(ActualRoom).SelectedRoom = True
            Call ChatRoom(Room).ShowChat
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub lblAmigo_MouseUp de frmAmigos.frm")
End Sub

Private Sub imgSala_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If ChatList(Index + 1).Room = 0 Then Exit Sub
On Error GoTo ErrHandler
  
    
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
        If ChatList(Index + 1).Room > UBound(ChatRoom) Then Exit Sub
        
        If ChatRoom(ChatList(Index + 1).Room).UsedRoom = False Or _
            ChatRoom(ChatList(Index + 1).Room).Ready = False Then Exit Sub
        
        If ActualRoom > 0 Then _
            ChatRoom(ActualRoom).SelectedRoom = False
        ActualRoom = ChatList(Index + 1).Room
        ChatRoom(ActualRoom).SelectedRoom = True
        ChatRoom(ActualRoom).NewMessage = 0
        Call ShowRooms(scrBar.value)
        Call ChatRoom(ActualRoom).ShowChat
        lblName.Caption = ChatList(Index + 1).Name
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSala_MouseUp de frmAmigos.frm")
End Sub

Private Sub lblSala_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If ChatList(Index + 1).Room = 0 Then Exit Sub
On Error GoTo ErrHandler
  
    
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
        If ChatList(Index + 1).Room > UBound(ChatRoom) Then Exit Sub
        
        If ChatRoom(ChatList(Index + 1).Room).UsedRoom = False Or _
            ChatRoom(ChatList(Index + 1).Room).Ready = False Then Exit Sub
        
        If ActualRoom > 0 Then _
            ChatRoom(ActualRoom).SelectedRoom = False
        ActualRoom = ChatList(Index + 1).Room
        ChatRoom(ActualRoom).SelectedRoom = True
        ChatRoom(ActualRoom).NewMessage = 0
        Call ShowRooms(scrBar.value)
        Call ChatRoom(ActualRoom).ShowChat
        lblName.Caption = ChatList(Index + 1).Name
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub lblSala_MouseUp de frmAmigos.frm")
End Sub

Private Sub mnuAgregar_Click()
    Dim FriendIndex() As Integer
On Error GoTo ErrHandler
  
    Dim FriendRoom() As Byte
    Dim FriendName() As String
    Dim FriendAmount As Byte
    Dim Room As Byte
    Dim I As Byte
    
    If ActualRoom = 0 Then Exit Sub
    If ActualRoom > UBound(ChatRoom) Then Exit Sub
    If ChatRoom(ActualRoom).Ready = False Then Exit Sub
    If ChatRoom(ActualRoom).UsedRoom = False Then Exit Sub
    If SelectedFriend = 0 Then Exit Sub
    If FriendList(SelectedFriend).Online = False Then Exit Sub
    
    'Me fijo si ya esta en la sala.
    If ChatRoom(ActualRoom).GetFriendNameIndex(FriendList(SelectedFriend).FriendName) > 0 Then Exit Sub
    
    ReDim FriendIndex(1 To 1) As Integer
    ReDim FriendRoom(1 To 1) As Byte
    ReDim FriendName(1 To 1) As String

    FriendAmount = ChatRoom(ActualRoom).FriendAmount
    
    If FriendAmount >= RoomMaxFriends Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "La sala de chat está llena.", 0, 200, 100, False, True)
        Exit Sub
    End If
    
    If FriendAmount > 0 Then
        ReDim FriendIndex(1 To FriendAmount) As Integer
        ReDim FriendRoom(1 To FriendAmount) As Byte
        ReDim FriendName(1 To FriendAmount) As String
        
        For I = 1 To FriendAmount
            FriendIndex(I) = ChatRoom(ActualRoom).FriendIndex(I)
            FriendRoom(I) = ChatRoom(ActualRoom).FriendRoom(I)
            FriendName(I) = ChatRoom(ActualRoom).FriendName(I)
        Next I
        
        If FriendAmount = 1 Then
            Room = SingleChatIndex(FriendList(SelectedFriend).FriendName)
            
            If Room = ActualRoom Then
                Exit Sub
            End If
        End If
    End If
    
    Call WriteAddToRoom(ActualRoom, Amigos(FriendList(SelectedFriend).FriendIndex).FriendIndex, _
                        FriendAmount, FriendIndex, FriendRoom, FriendName)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub mnuAgregar_Click de frmAmigos.frm")
End Sub

Private Sub mnuEliminar_Click()
    If SelectedFriend = 0 Then Exit Sub
On Error GoTo ErrHandler
  
    If UBound(FriendList) < SelectedFriend Then Exit Sub
    Call WriteFriendMessage(3, FriendList(SelectedFriend).FriendName, 0, FriendList(SelectedFriend).FriendIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub mnuEliminar_Click de frmAmigos.frm")
End Sub

Private Sub mnuRetirare_Click()
    If SelectedRoom = 0 Then Exit Sub
On Error GoTo ErrHandler
  
    
    If UBound(ChatRoom) < ChatList(SelectedRoom).Room Then Exit Sub
    
    If ActiveRoom = ChatList(SelectedRoom).Room Then ActiveRoom = 0
    If ActualRoom = ChatList(SelectedRoom).Room Then ActualRoom = 0
    
    Call ChatRoom(ChatList(SelectedRoom).Room).LeaveChat(ChatList(SelectedRoom).Room)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub mnuRetirare_Click de frmAmigos.frm")
End Sub

Private Sub mnuActiva_Click()
    If SelectedRoom = 0 Then Exit Sub
On Error GoTo ErrHandler
  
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
    
    Call ShowRooms(scrBar.value)
    
    Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "La sala de chat ", 0, 200, 100, False, True)
    Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), ChatList(SelectedRoom).Name, 0, 200, 100, False, True, False)
    Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), " ha sido marcada como activa.", 0, 200, 100, False, True, False)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub mnuActiva_Click de frmAmigos.frm")
End Sub

Private Sub scrBar_Change()
    If Showing = 0 Then
On Error GoTo ErrHandler
  
        Call ShowFriends(scrBar.value)
    Else
        Call ShowRooms(scrBar.value)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub scrBar_Change de frmAmigos.frm")
End Sub

Private Sub txtSend_Change()
    If Len(txtSend.text) > 100 Then
On Error GoTo ErrHandler
  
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
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtSend_Change de frmAmigos.frm")
End Sub

Private Sub txtSend_KeyUp(KeyCode As Integer, Shift As Integer)
    Dim Room As Byte
On Error GoTo ErrHandler
  
    Dim FriendIndex() As Integer
    Dim FriendRoom() As Byte
    Dim FriendAmount As Byte
    Dim I As Byte
    
    If ActualRoom = 0 Then Exit Sub
    
    If KeyCode = vbKeyReturn Then
        If ChatRoom(ActualRoom).UsedRoom = False Then Exit Sub
        If ChatRoom(ActualRoom).Ready = False Then Exit Sub
        
        If LenB(txtSend.text) < 1 Then Exit Sub
        
        FriendAmount = ChatRoom(ActualRoom).FriendAmount
        If FriendAmount = 0 Then Exit Sub
        
        ReDim FriendIndex(1 To FriendAmount) As Integer
        ReDim FriendRoom(1 To FriendAmount) As Byte
        
        For I = 1 To FriendAmount
            FriendIndex(I) = ChatRoom(ActualRoom).FriendIndex(I)
            FriendRoom(I) = ChatRoom(ActualRoom).FriendRoom(I)
        Next I
        
        Call ChatRoom(ActualRoom).AddOwnChat(txtSend.text)
        Call WriteFriendChat(txtSend.text, FriendAmount, FriendIndex, FriendRoom)
        txtSend.text = ""
        KeyCode = 0
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtSend_KeyUp de frmAmigos.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub
