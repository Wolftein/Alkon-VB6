VERSION 5.00
Begin VB.Form frmDuelo3v3 
   BorderStyle     =   0  'None
   ClientHeight    =   6000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Nick5 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   35
      TabIndex        =   5
      Top             =   4750
      Width           =   2655
   End
   Begin VB.TextBox Nick4 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   35
      TabIndex        =   4
      Top             =   4290
      Width           =   2655
   End
   Begin VB.TextBox Oro 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   285
      Left            =   1280
      MaxLength       =   7
      TabIndex        =   0
      Text            =   "0"
      Top             =   800
      Width           =   2895
   End
   Begin VB.TextBox Nick1 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   35
      TabIndex        =   1
      Top             =   2260
      Width           =   2655
   End
   Begin VB.TextBox Nick2 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   35
      TabIndex        =   2
      Top             =   2780
      Width           =   2655
   End
   Begin VB.TextBox Nick3 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      MaxLength       =   35
      TabIndex        =   3
      Top             =   3800
      Width           =   2655
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Oro"
      Height          =   195
      Left            =   840
      TabIndex        =   10
      Top             =   840
      Width           =   255
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Mis no amigos"
      Height          =   195
      Left            =   360
      TabIndex        =   9
      Top             =   4320
      Width           =   1005
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Mis amigos"
      Height          =   195
      Left            =   600
      TabIndex        =   8
      Top             =   2520
      Width           =   780
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Con Resu"
      Height          =   195
      Left            =   2760
      TabIndex        =   7
      Top             =   1800
      Width           =   705
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Con Drop"
      Height          =   195
      Left            =   720
      TabIndex        =   6
      Top             =   1800
      Width           =   675
   End
   Begin VB.Image imgCerrar 
      Height          =   360
      Left            =   4120
      Top             =   0
      Width           =   360
   End
   Begin VB.Image imgRetar 
      Height          =   600
      Left            =   960
      Top             =   5200
      Width           =   2745
   End
   Begin VB.Image Drop 
      Height          =   465
      Left            =   1560
      Top             =   1680
      Width           =   450
   End
   Begin VB.Image Resu 
      Height          =   465
      Left            =   3600
      Top             =   1680
      Width           =   450
   End
   Begin VB.Shape Shape1 
      Height          =   375
      Left            =   4080
      Top             =   0
      Width           =   375
   End
   Begin VB.Shape Shape2 
      Height          =   495
      Left            =   1560
      Top             =   1680
      Width           =   495
   End
   Begin VB.Shape Shape3 
      Height          =   495
      Left            =   3600
      Top             =   1680
      Width           =   495
   End
   Begin VB.Shape Shape4 
      Height          =   615
      Left            =   960
      Top             =   5160
      Width           =   2775
   End
End
Attribute VB_Name = "frmDuelo3v3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonRetar As clsGraphicalButton
Private Dropi As Boolean
Private Resui As Boolean
Private Tic As Picture
Private Tac As Picture
Public LastButtonPressed As clsGraphicalButton

Private Sub Drop_Click()
Dropi = Not Dropi
If Dropi Then
    Drop.Picture = Tic
Else
    Drop.Picture = Tac
End If
End Sub

Private Sub Oro_Change()
On Error GoTo ErrHandler
    If Val(Oro.Text) < 0 Then
        Oro.Text = "1"
    End If
    
    If Val(Oro.Text) > 9000000 Then
        Oro.Text = "9000000"
    End If
    
    Exit Sub
    
ErrHandler:
    'If we got here the user may have pasted (Shift + Insert) a REALLY large number, causing an overflow, so we set amount back to 1
    Oro.Text = "1"
End Sub

Private Sub Resu_Click()
Resui = Not Resui
If Resui Then
    Resu.Picture = Tic
Else
    Resu.Picture = Tac
End If
End Sub

Private Sub Form_Load()
Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    Call ActivarBotones
    'Me.Picture = LoadPicture(DirGraficos & "retos_3vs3.jpg")
    'Set Tic = LoadPicture(DirGraficos & "Tic.jpg")
    'Set Tac = LoadPicture(DirGraficos & "Tac.jpg")
    Drop.Picture = Tac
    Dropi = False
    Resu.Picture = Tic
    Resui = True
End Sub

Sub ActivarBotones()
        Dim GrhPath As String
    
    GrhPath = DirGraficos

    
    Set cBotonCerrar = New clsGraphicalButton
    Set cBotonRetar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

    'Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "cerrar.jpg", _
                                    GrhPath & "cerrar_hover.jpg", _
                                    GrhPath & "cerrar_click.jpg", Me)
    'Call cBotonRetar.Initialize(imgRetar, GrhPath & "retar.jpg", _
                                    GrhPath & "retar_hover.jpg", _
                                    GrhPath & "retar_click.jpg", Me)
End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
LastButtonPressed.ToggleToNormal
End Sub

Private Sub imgCerrar_Click()
Me.Visible = False
End Sub

Private Sub imgRetar_Click()
    Nick1.Text = RTrim$(LTrim$(Nick1.Text))
    Nick2.Text = RTrim$(LTrim$(Nick2.Text))
    Nick3.Text = RTrim$(LTrim$(Nick3.Text))
    If Not Len(Nick1.Text) >= 1 Or Not Len(Nick2.Text) >= 1 Or Not Len(Nick3.Text) >= 1 Or Not Len(Nick4.Text) >= 1 Or Not Len(Nick5.Text) >= 1 Then Exit Sub
    Call WriteRetar(3, Val(Oro.Text), Dropi, Nick1.Text, Nick2.Text, Nick3.Text, Resui, Nick4.Text, Nick5.Text)
    Me.Visible = False
End Sub


