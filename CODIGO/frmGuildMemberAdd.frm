VERSION 5.00
Begin VB.Form frmGuildMemberAdd 
   Appearance      =   0  'Flat
   BackColor       =   &H00292929&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   3015
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7500
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TxtNamePlayer 
      Height          =   495
      Left            =   1560
      TabIndex        =   1
      Top             =   780
      Width           =   3015
   End
   Begin VB.CommandButton CmdSendInvitation 
      Caption         =   "Enviar"
      Height          =   615
      Left            =   5160
      TabIndex        =   0
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000016&
      Caption         =   "Invitar a:"
      Height          =   255
      Left            =   600
      TabIndex        =   2
      Top             =   900
      Width           =   855
   End
End
Attribute VB_Name = "frmGuildMemberAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdSendInvitation_Click()
    If TxtNamePlayer.text <> "" Then
        Call WriteGuildMember(PlayerData.Guild.IdGuild, UserIndex, eMemberAction.SendInvitation, TxtNamePlayer.text)
    End If
    Exit Sub
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CloseWindow
End Sub
Private Sub CloseWindow()
On Error GoTo ErrHandler
  
    Unload Me
    If frmGuildMain.Visible Then
        Unload frmGuildMain
    End If
    If frmMain.Visible Then frmMain.SetFocus
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CloseWindow de frmGuildMemberAdd.frm")
End Sub

Private Sub Form_Load()
    Call modCustomCursors.SetFormCursorDefault(Me)
End Sub
