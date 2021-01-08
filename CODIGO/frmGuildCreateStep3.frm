VERSION 5.00
Begin VB.Form frmGuildCreateStep3 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   3705
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4515
   LinkTopic       =   "Form1"
   ScaleHeight     =   3705
   ScaleWidth      =   4515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BtnShowGuild 
      Caption         =   "Ver clan"
      Height          =   375
      Left            =   1200
      TabIndex        =   2
      Top             =   3000
      Width           =   1815
   End
   Begin VB.Label LblDetail 
      Caption         =   "Label2"
      Height          =   375
      Left            =   600
      TabIndex        =   1
      Top             =   2280
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "¡FELICITACIONES!"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1200
      TabIndex        =   0
      Top             =   1800
      Width           =   1815
   End
End
Attribute VB_Name = "frmGuildCreateStep3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BtnShowGuild_Click()
    Unload frmGuildCreateStep1
    Unload frmGuildCreateStep2
    Unload frmGuildCreateStep3
    Call frmGuildMain.ShowFull
End Sub

Private Sub Form_Load()
    LblDetail.Caption = "Creaste el clan """ & GuildCreation.Name & """"
End Sub
