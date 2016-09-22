VERSION 5.00
Begin VB.Form frmBancoAccPass 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Boveda"
   ClientHeight    =   1755
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   3855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   3855
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCambiar 
      Caption         =   "Cambiar contraseña"
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   1200
      Width           =   3255
   End
   Begin VB.CommandButton cmdIngresar 
      Caption         =   "Ingresar"
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   720
      Width           =   3255
   End
   Begin VB.TextBox txtPass 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1440
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Contraseña:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   975
   End
End
Attribute VB_Name = "frmBancoAccPass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCambiar_Click()
    frmBancoAccChangePass.Show , frmMain
End Sub

Private Sub cmdIngresar_Click()
    Call WriteAccBankStart(txtPass.Text)
End Sub
