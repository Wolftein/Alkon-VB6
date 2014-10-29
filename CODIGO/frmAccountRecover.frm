VERSION 5.00
Begin VB.Form frmAccountRecover 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Recuperar cuenta"
   ClientHeight    =   4515
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   2355
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   2355
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame f_Response 
      Caption         =   "Pregunta &y respuesta"
      Height          =   2295
      Left            =   240
      TabIndex        =   3
      Top             =   1800
      Visible         =   0   'False
      Width           =   1935
      Begin VB.CommandButton cmd_Recover_All 
         Caption         =   "Recuperar"
         Height          =   375
         Left            =   240
         TabIndex        =   7
         Top             =   1800
         Width           =   1455
      End
      Begin VB.TextBox txtResponse 
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   1200
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Respuesta:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   6
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label lblPregunta 
         BackStyle       =   0  'Transparent
         Caption         =   "Pregunta"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Frame f_Recover 
      Caption         =   "Recuperar"
      Height          =   1455
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1935
      Begin VB.CommandButton cmdRecover 
         Caption         =   "Recuperar"
         Height          =   375
         Left            =   360
         TabIndex        =   2
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtName 
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Text            =   "Nombre"
         Top             =   360
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmAccountRecover"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub cmd_Recover_All_Click()

If Not IntervalAllowConnection(Me, "cmd_Recover_All_Click") Then Exit Sub

Call modAccount.Set_Acc_Data_To_Recover(False)

Call WriteAccountRecover

End Sub

Public Sub cmdRecover_Click()

If Not IntervalAllowConnection(Me, "cmdRecover_Click") Then Exit Sub

Call modAccount.Set_Acc_Data_To_Recover(True)

Call modAccount.Prepare_And_Connect(E_MODO.AccountRecover)

End Sub
