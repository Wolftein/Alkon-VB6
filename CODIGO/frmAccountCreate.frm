VERSION 5.00
Begin VB.Form frmAccountCreate 
   Caption         =   " Cuentas - maTih.-"
   ClientHeight    =   5790
   ClientLeft      =   60
   ClientTop       =   495
   ClientWidth     =   2430
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   5790
   ScaleWidth      =   2430
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   360
      TabIndex        =   12
      Top             =   5280
      Width           =   1575
   End
   Begin VB.CommandButton cmd_Crear 
      Caption         =   "CREAR"
      Height          =   375
      Left            =   360
      TabIndex        =   11
      Top             =   4800
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "WACHA"
      Height          =   4455
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1935
      Begin VB.TextBox txtRespuesta 
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   4080
         Width           =   1575
      End
      Begin VB.TextBox txtPregunta 
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   3240
         Width           =   1575
      End
      Begin VB.TextBox txtEmail 
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Top             =   2400
         Width           =   1575
      End
      Begin VB.TextBox txtPassword 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   120
         PasswordChar    =   "*"
         TabIndex        =   4
         Top             =   1560
         Width           =   1575
      End
      Begin VB.TextBox txtName 
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "Respuesta"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   3720
         Width           =   855
      End
      Begin VB.Label lblPregunta 
         Caption         =   "Pregunta secreta"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   2880
         Width           =   1335
      End
      Begin VB.Label lblEmail 
         Caption         =   "Email"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   2040
         Width           =   735
      End
      Begin VB.Label lblPass 
         Caption         =   "Password"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label lblName 
         Caption         =   "Nombre"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmAccountCreate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_Crear_Click()

If ValidInput(txtName.Text, txtPassword.Text, txtEmail.Text, _
              txtPregunta.Text, txtRespuesta.Text) Then
    
    If CheckMailString(txtEmail.Text) Then
        Call modAccount.Set_Acc_Data_To_Create
        
        ' Already connected.
        Call Login
    Else
        Call MsgBox("Ingrese una dirección de correo electrónico válida.")
    End If
Else
    Call MsgBox("Complete todos los campos.")
End If

End Sub

Private Sub cmdClose_Click()
    Call frmMain.Socket1.Disconnect
    Unload Me
End Sub
