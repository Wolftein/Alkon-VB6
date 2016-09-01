VERSION 5.00
Begin VB.Form frmBancoAccChangePass 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Boveda"
   ClientHeight    =   2940
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   3285
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2940
   ScaleWidth      =   3285
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCambiar 
      Caption         =   "Aceptar"
      Height          =   375
      Left            =   360
      TabIndex        =   6
      Top             =   2280
      Width           =   2535
   End
   Begin VB.TextBox txtPass2 
      Height          =   285
      Left            =   1440
      TabIndex        =   5
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox txtPass1 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Top             =   960
      Width           =   1455
   End
   Begin VB.TextBox txtToken 
      Height          =   285
      Left            =   1440
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Confirmar contraseña:"
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   1560
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Nueva contraseña:"
      Height          =   495
      Left            =   360
      TabIndex        =   2
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Token:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   615
   End
End
Attribute VB_Name = "frmBancoAccChangePass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCambiar_Click()
    If txtToken.Text = vbNullString Then
        Call MsgBox("Debe ingresar el Token.")
        Exit Sub
    End If
    
    If LenB(txtPass1.Text) > 16 Then
        Call MsgBox("La contraseña no puede tener más de 16 caracteres de largo.")
        Exit Sub
    End If
    
    If txtPass1.Text <> txtPass2.Text Then
        Call MsgBox("La confirmación es diferente a la contraseña.")
        Exit Sub
    End If
    
    Call WriteAccBankChangePass(txtToken.Text, txtPass1.Text)
    Unload Me
End Sub
