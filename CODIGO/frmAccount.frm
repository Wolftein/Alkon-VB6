VERSION 5.00
Begin VB.Form frmAccount 
   BorderStyle     =   0  'None
   Caption         =   "Argentum Online"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton cmdChangePwd 
      Caption         =   "Cambiar contraseña"
      Height          =   375
      Left            =   6840
      TabIndex        =   20
      Top             =   6720
      Width           =   2055
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Salir"
      Height          =   375
      Left            =   7800
      TabIndex        =   19
      Top             =   6000
      Width           =   1095
   End
   Begin VB.CommandButton cmdKill 
      Caption         =   "BORRAR"
      Height          =   375
      Left            =   5280
      TabIndex        =   10
      Top             =   6000
      Width           =   975
   End
   Begin VB.CommandButton cmdLog 
      Caption         =   "LOGEAR"
      Enabled         =   0   'False
      Height          =   375
      Left            =   3960
      TabIndex        =   9
      Top             =   6000
      Width           =   975
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "CREAR"
      Height          =   375
      Left            =   2760
      TabIndex        =   8
      Top             =   6000
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   7
      Left            =   7800
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   7
      Top             =   4080
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   6
      Left            =   6120
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   6
      Top             =   4080
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   5
      Left            =   4440
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   5
      Top             =   4080
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   4
      Left            =   2640
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   4
      Top             =   4080
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   3
      Left            =   7920
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   3
      Top             =   2160
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   2
      Left            =   6120
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   2
      Top             =   2160
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   1
      Left            =   4440
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   1
      Top             =   2160
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   0
      Left            =   2640
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   0
      Top             =   2160
      Width           =   975
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   7
      Left            =   7920
      TabIndex        =   18
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   6
      Left            =   6120
      TabIndex        =   17
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   5
      Left            =   4440
      TabIndex        =   16
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   4
      Left            =   2640
      TabIndex        =   15
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   3
      Left            =   7920
      TabIndex        =   14
      Top             =   3360
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   2
      Left            =   6120
      TabIndex        =   13
      Top             =   3360
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   1
      Left            =   4440
      TabIndex        =   12
      Top             =   3360
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Height          =   495
      Index           =   0
      Left            =   2640
      TabIndex        =   11
      Top             =   3360
      Width           =   1335
   End
End
Attribute VB_Name = "frmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdChangePwd_Click()
    Call frmAccountChangePassword.Show(vbModal, Me)
End Sub

Public Sub cmdCreate_Click()
    If Not IntervalAllowConnection(Me, "cmdCreate_Click") Then Exit Sub
    
    Dim i As Long
    Dim bAvailableSlot As Boolean
    
    ' Look for a free slot. However, this is checked by the server.
    For i = 1 To UBound(Acc_Data.Acc_Char)
        If LenB(Acc_Data.Acc_Char(i).Char_Name) = 0 Then
            bAvailableSlot = True
            Exit For
        End If
    Next i
    
    If bAvailableSlot Then
        Call modAccount.Prepare_And_Connect(E_MODO.Dados)
        Acc_Data.Acc_Waiting_Response = True
    Else
        Call MsgBox("Has alcanzado el número máximo de personajes.", vbInformation)
    End If
End Sub

Private Sub cmdExit_Click()
    Call Form_KeyUp(vbKeyEscape, 0)
End Sub

Public Sub cmdKill_Click()
    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, "cmdKill_Click") Then Exit Sub
        Call modAccount.Prepare_And_Connect(E_MODO.AccountDeleteChar)
    End If
End Sub

Public Sub cmdLog_Click()
    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, "cmdLog_Click") Then Exit Sub
        
        ' Get user name
        UserName = Acc_Data.Acc_Char(Acc_Data.Acc_Char_Selected).Char_Name
        uName = complexNameToSimple(UserName, False)
         
        If UserName <> "" Then
            Call modAccount.Prepare_And_Connect(E_MODO.AccountLoginChar)
        End If
        
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        Me.Visible = False
        Call AccountReset
        frmConnect.Visible = True
        Call frmConnect.txtNombre.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Me.Icon = Nothing
End Sub

Private Sub picPj_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long
    
    If Acc_Data.Acc_Char_Selected <> Index + 1 Then 'And _
       'Acc_Data.Acc_Char(Index + 1).Char_Name <> vbNullString Then
       
        ' Remove previous selection, if any.
        If Acc_Data.Acc_Char_Selected > 0 Then
            Call DrawPictureBorder(Acc_Data.Acc_Char_Selected - 1, True)
        End If
        ' Update current selected char.
        Acc_Data.Acc_Char_Selected = Index + 1
        ' Set the new one.
        Call DrawPictureBorder(Index, False)
        
        cmdLog.Enabled = Acc_Data.Acc_Char(Acc_Data.Acc_Char_Selected).Char_Name <> ""

    End If
    
    If (Button = vbRightButton) Then
        EstadoLogin = E_MODO.AccountDeleteChar
    Else
        EstadoLogin = E_MODO.AccountLoginChar
    End If
End Sub

Public Sub DrawPictureBorder(ByVal nIndex As Integer, ByVal bRemove As Boolean)
'******************************************
'Author: D'Artagnan
'Date: 24/10/2014
'Draw or remove a rectangle.
'******************************************
    Dim pixelArray As clsPixelArray
    Dim crColor As Long
    Dim i As Long
    
    Set pixelArray = New clsPixelArray
    crColor = IIf(bRemove, vbBlack, vbYellow)
    
    With picPj(nIndex)
        Call pixelArray.LoadDC(.hdc, .ScaleWidth, .ScaleHeight)
        
        While i < .ScaleHeight
            ' Horizontal lines
            If i < .ScaleWidth Then
                Call pixelArray.SetPixel(i, 0, crColor)
                Call pixelArray.SetPixel(i, .ScaleHeight - 1, crColor)
            End If
            
            ' Vertical lines
            Call pixelArray.SetPixel(0, i, crColor)
            Call pixelArray.SetPixel(.ScaleWidth - 1, i, crColor)
            
            i = i + 1
        Wend
        
        Call pixelArray.Refresh(0, 0, .ScaleWidth, .ScaleHeight)
        Call .Refresh
    End With
    
    Set pixelArray = Nothing
End Sub
