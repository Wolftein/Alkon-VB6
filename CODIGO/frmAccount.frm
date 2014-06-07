VERSION 5.00
Begin VB.Form frmAccount 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Cuenta - maTih.-"
   ClientHeight    =   4485
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7650
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4485
   ScaleWidth      =   7650
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdKill 
      Caption         =   "BORRAR"
      Height          =   375
      Left            =   3120
      TabIndex        =   10
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton cmdLog 
      Caption         =   "LOGEAR"
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "CREAR"
      Height          =   375
      Left            =   600
      TabIndex        =   8
      Top             =   3960
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   7
      Left            =   5760
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   7
      Top             =   2040
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   6
      Left            =   3960
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   6
      Top             =   2040
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   5
      Left            =   2280
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   5
      Top             =   2040
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   4
      Left            =   480
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   4
      Top             =   2040
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   3
      Left            =   5760
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   3
      Top             =   120
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   2
      Left            =   3960
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   2
      Top             =   120
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   1
      Left            =   2280
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1095
      Index           =   0
      Left            =   480
      ScaleHeight     =   73
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   65
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   7
      Left            =   5760
      TabIndex        =   18
      Top             =   3240
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   6
      Left            =   3960
      TabIndex        =   17
      Top             =   3240
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   5
      Left            =   2280
      TabIndex        =   16
      Top             =   3240
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   4
      Left            =   480
      TabIndex        =   15
      Top             =   3240
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   3
      Left            =   5760
      TabIndex        =   14
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   2
      Left            =   3960
      TabIndex        =   13
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   1
      Left            =   2280
      TabIndex        =   12
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label lblInfoChar 
      BackStyle       =   0  'Transparent
      Caption         =   "Personaje"
      Height          =   495
      Index           =   0
      Left            =   480
      TabIndex        =   11
      Top             =   1320
      Width           =   1335
   End
End
Attribute VB_Name = "frmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Selected As Integer

Public Sub cmdCreate_Click()

If Not IntervalAllowConnection(Me, "cmdCreate_Click") Then Exit Sub

Call modAccount.Prepare_And_Connect(E_MODO.Dados)

Acc_Data.Acc_Waiting_Response = True

End Sub

Public Sub cmdKill_Click()

If Not IntervalAllowConnection(Me, "cmdKill_Click") Then Exit Sub

Acc_Data.Acc_Char_Selected = (Index + 1)

Call modAccount.Prepare_And_Connect(E_MODO.AccountDeleteChar)

End Sub

Public Sub cmdLog_Click()

If Not IntervalAllowConnection(Me, "cmdLog_Click") Then Exit Sub

' Get user name
Dim nLimit As Long  ' New line position
Dim sCharInfo As String

sCharInfo = lblInfoChar(Selected).Caption
nLimit = InStr(1, sCharInfo, vbNewLine)
UserName = mid(sCharInfo, 1, nLimit)
uName = complexNameToSimple(UserName, False)

Call modAccount.Set_Acc_Data_To_Login_Char(Selected)
 
Call modAccount.Prepare_And_Connect(E_MODO.AccountLoginChar)

End Sub

Private Sub picPj_Click(Index As Integer)
    Selected = Index
End Sub

Private Sub picPj_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

If (Button = vbRightButton) Then
   Acc_Data.Acc_Char_Selected = Index + 1
   
   EstadoLogin = E_MODO.AccountDeleteChar
   
Else
    Call modAccount.Set_Acc_Data_To_Login_Char(Index)
    
    EstadoLogin = E_MODO.AccountLoginChar

End If

'
'    frmMain.Socket1.HostName = CurServerIp
'    frmMain.Socket1.RemotePort = CurServerPort
'    frmMain.Socket1.Connect

End Sub
