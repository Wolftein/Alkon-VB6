VERSION 5.00
Begin VB.Form frmMascotas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4755
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4755
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picMascota 
      BackColor       =   &H00000000&
      Height          =   1455
      Index           =   2
      Left            =   5160
      ScaleHeight     =   1395
      ScaleWidth      =   1395
      TabIndex        =   4
      Top             =   840
      Width           =   1455
   End
   Begin VB.PictureBox picMascota 
      BackColor       =   &H00000000&
      Height          =   1455
      Index           =   1
      Left            =   3000
      ScaleHeight     =   1395
      ScaleWidth      =   1395
      TabIndex        =   3
      Top             =   840
      Width           =   1455
   End
   Begin VB.PictureBox picMascota 
      BackColor       =   &H00000000&
      Height          =   1455
      Index           =   0
      Left            =   840
      ScaleHeight     =   1395
      ScaleWidth      =   1395
      TabIndex        =   2
      Top             =   840
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Liberar"
      Height          =   495
      Left            =   1800
      TabIndex        =   1
      Top             =   3120
      Width           =   1695
   End
   Begin VB.CommandButton cmdSeleccionar 
      Caption         =   "Seleccionar"
      Height          =   495
      Left            =   3600
      TabIndex        =   0
      Top             =   3120
      Width           =   1575
   End
End
Attribute VB_Name = "frmMascotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PetIndex As Byte

Private Sub cmdSeleccionar_Click()
    Call WriteSelectPet(PetIndex)
End Sub

Private Sub Command1_Click()
    Call WriteReleasePet(PetIndex)
End Sub

Private Sub picMascota_Click(Index As Integer)
    PetIndex = Index + 1
End Sub
