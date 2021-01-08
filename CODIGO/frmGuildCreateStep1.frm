VERSION 5.00
Begin VB.Form frmGuildCreateStep1 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4110
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   ScaleHeight     =   4110
   ScaleWidth      =   4845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BtnCancel 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   3480
      Width           =   1935
   End
   Begin VB.CommandButton BtnNext 
      Caption         =   "Siguiente"
      Height          =   375
      Left            =   2640
      TabIndex        =   3
      Top             =   3480
      Width           =   1935
   End
   Begin VB.Label LblAlignDetail 
      Caption         =   "Label2"
      Height          =   1095
      Left            =   360
      TabIndex        =   2
      Top             =   1920
      Width           =   3975
   End
   Begin VB.Label LblAlign 
      Caption         =   "Alineación"
      Height          =   495
      Left            =   1200
      TabIndex        =   1
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Creación de clan"
      Height          =   375
      Left            =   960
      TabIndex        =   0
      Top             =   240
      Width           =   2295
   End
End
Attribute VB_Name = "frmGuildCreateStep1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BtnCancel_Click()
    Unload frmGuildCreateStep1
    Unload frmGuildCreateStep2
End Sub

Private Sub BtnNext_Click()
    Call frmGuildCreateStep2.Show
    Unload Me
End Sub

Private Sub Form_Load()
    'get align information
    Dim GuildToCreate As tGuildInfo
    'set default data
    
    GuildCreation = GuildToCreate
    LblAlignDetail.Caption = "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat."
End Sub

