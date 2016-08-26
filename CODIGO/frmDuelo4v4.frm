VERSION 5.00
Begin VB.Form frmDuelo4v4 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6735
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Nick7 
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
      TabIndex        =   7
      Top             =   5630
      Width           =   2655
   End
   Begin VB.TextBox Nick6 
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
      TabIndex        =   6
      Top             =   5190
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
      TabIndex        =   5
      Top             =   3260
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
      TabIndex        =   4
      Top             =   2780
      Width           =   2655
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
      TabIndex        =   3
      Top             =   2260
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
      Left            =   1275
      MaxLength       =   7
      TabIndex        =   2
      Text            =   "0"
      Top             =   800
      Width           =   2895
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
      TabIndex        =   1
      Top             =   4290
      Width           =   2655
   End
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
      TabIndex        =   0
      Top             =   4750
      Width           =   2655
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Oro"
      Height          =   195
      Left            =   840
      TabIndex        =   12
      Top             =   840
      Width           =   255
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Mis no amigos"
      Height          =   195
      Left            =   480
      TabIndex        =   11
      Top             =   5040
      Width           =   1005
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Mis amigos"
      Height          =   195
      Left            =   600
      TabIndex        =   10
      Top             =   2760
      Width           =   780
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Con Resu"
      Height          =   195
      Left            =   2640
      TabIndex        =   9
      Top             =   1800
      Width           =   705
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Con Drop"
      Height          =   195
      Left            =   600
      TabIndex        =   8
      Top             =   1800
      Width           =   675
   End
   Begin VB.Image Resu 
      Height          =   465
      Left            =   3600
      Top             =   1680
      Width           =   450
   End
   Begin VB.Image Drop 
      Height          =   465
      Left            =   1560
      Top             =   1680
      Width           =   450
   End
   Begin VB.Image imgRetar 
      Height          =   600
      Left            =   960
      Top             =   6000
      Width           =   2745
   End
   Begin VB.Image imgCerrar 
      Height          =   360
      Left            =   4125
      Top             =   0
      Width           =   360
   End
   Begin VB.Shape Shape1 
      Height          =   375
      Left            =   4080
      Top             =   0
      Width           =   495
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
      Top             =   6000
      Width           =   2775
   End
End
Attribute VB_Name = "frmDuelo4v4"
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
    Nick4.Text = RTrim$(LTrim$(Nick4.Text))
    Nick5.Text = RTrim$(LTrim$(Nick5.Text))
    Nick6.Text = RTrim$(LTrim$(Nick6.Text))
    Nick7.Text = RTrim$(LTrim$(Nick7.Text))
    If Not Len(Nick1.Text) >= 1 Or Not Len(Nick2.Text) >= 1 Or _
        Not Len(Nick3.Text) >= 1 Or Not Len(Nick4.Text) >= 1 Or _
        Not Len(Nick5.Text) >= 1 Or Not Len(Nick6.Text) >= 1 Or _
        Not Len(Nick7.Text) >= 1 Then Exit Sub
    Call WriteRetar(4, Val(Oro.Text), Dropi, Nick1.Text, Nick2.Text, Nick3.Text, Resui, Nick4.Text, Nick5.Text, Nick6.Text, Nick7.Text)
    Me.Visible = False
End Sub




