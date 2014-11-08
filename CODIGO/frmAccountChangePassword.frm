VERSION 5.00
Begin VB.Form frmAccountChangePassword 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Cambiar contraseña"
   ClientHeight    =   3330
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   3600
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   3600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtNewPassword 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   1
      Left            =   1680
      PasswordChar    =   "*"
      TabIndex        =   5
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox txtNewPassword 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   0
      Left            =   1680
      PasswordChar    =   "*"
      TabIndex        =   4
      Top             =   1080
      Width           =   1695
   End
   Begin VB.TextBox txtPassword 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1680
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   480
      Width           =   1695
   End
   Begin VB.CommandButton cmdChangePassword 
      Caption         =   "Cambiar contraseña"
      Height          =   495
      Left            =   960
      TabIndex        =   1
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Label lblConfirm 
      Caption         =   "Confirme su nueva clave."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1560
      TabIndex        =   6
      Top             =   1920
      Width           =   1935
   End
   Begin VB.Label lblNewPassword 
      Caption         =   "Nueva contraseña:"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label lblPassword 
      Caption         =   "Contraseña actual:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   1335
   End
End
Attribute VB_Name = "frmAccountChangePassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub cmdChangePassword_Click()
    If ValidInput(txtPassword.Text, txtNewPassword(0).Text, txtNewPassword(1).Text) Then
        If txtNewPassword(0).Text = txtNewPassword(1).Text Then
            ' Inverval per connection.
            If Not IntervalAllowConnection(Me, "cmdChangePassword_Click") Then Exit Sub
            
            ' Prepare data.
            Acc_Data.Acc_Password = txtPassword.Text
            Acc_Data.Acc_New_Password = txtNewPassword(0).Text
            
            ' Connect.
            Call modAccount.Prepare_And_Connect(E_MODO.AccountChangePassword)
        Else
            Call MsgBox("Las contraseñas no coinciden.")
        End If
    Else
        Call MsgBox("Complete todos los campos.")
    End If
End Sub

