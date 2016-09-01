VERSION 5.00
Begin VB.Form frmEsperandoDuelo 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   1485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   1485
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1 
      Caption         =   "Esperando contrincante"
      Height          =   255
      Left            =   1320
      TabIndex        =   0
      Top             =   240
      Width           =   2295
   End
   Begin VB.Image imgCancelar 
      Height          =   255
      Left            =   1320
      Top             =   820
      Width           =   2295
   End
   Begin VB.Shape Shape1 
      Height          =   255
      Left            =   1320
      Top             =   840
      Width           =   2295
   End
End
Attribute VB_Name = "frmEsperandoDuelo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private clsFormulario As clsFormMovementManager
Private BotonCancelar As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Form_Load()
    
Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    
    Call LoadButtons
    
End Sub

Private Sub LoadButtons()
    Dim GrhPath As String
    
    GrhPath = DirGraficos

    Set BotonCancelar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

    'Call BotonCancelar.Initialize(imgCancelar, GrhPath & "Boton_Retos_Cancelar_Normal.jpg", _
                                    GrhPath & "Boton_Retos_Cancelar_Hover.jpg", _
                                    GrhPath & "Boton_Retos_Cancelar_Click.jpg", Me)
    

    'Me.Picture = LoadPicture(GrhPath & "Retos_Esperando.jpg")
    Me.Icon = frmMain.Icon
End Sub

Private Sub imgCancelar_Click()
    Call WriteCancelarEspera
End Sub
