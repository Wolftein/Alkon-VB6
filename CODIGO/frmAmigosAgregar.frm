VERSION 5.00
Begin VB.Form frmAmigosAgregar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Amigos"
   ClientHeight    =   1785
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   3855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   3855
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optProfileName 
      Caption         =   "Nombre de Perfil"
      Height          =   255
      Left            =   2040
      TabIndex        =   4
      Top             =   720
      Width           =   1575
   End
   Begin VB.OptionButton optUserName 
      Caption         =   "Nombre de Usuario"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   720
      Width           =   1695
   End
   Begin VB.CommandButton cmdAgregar 
      Caption         =   "Agregar"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   3375
   End
   Begin VB.TextBox txtNombre 
      Height          =   285
      Left            =   960
      TabIndex        =   1
      Top             =   240
      Width           =   2655
   End
   Begin VB.Label Label1 
      Caption         =   "Nombre:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   615
   End
End
Attribute VB_Name = "frmAmigosAgregar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private AddType As Byte

Private Sub cmdAgregar_Click()
    If txtNombre.text = vbNullString Then
        Call MsgBox("Debes ingresar el nombre de usuario o de perfil de tu amigo.")
        Exit Sub
    End If
    Call WriteFriendMessage(0, Left(txtNombre.text, 30), AddType, 0)
End Sub

Private Sub Form_Load()
    optUserName.value = True
    optProfileName.value = False
    AddType = 0
End Sub

Private Sub optProfileName_Click()
    optUserName.value = False
    AddType = 1
End Sub

Private Sub optUserName_Click()
    optProfileName.value = False
    AddType = 0
End Sub

Private Sub txtNombre_Change()
    If Len(txtNombre.text) > 30 Then Exit Sub
End Sub
