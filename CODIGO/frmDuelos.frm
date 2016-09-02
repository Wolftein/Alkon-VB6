VERSION 5.00
Begin VB.Form frmDuelos 
   BorderStyle     =   0  'None
   ClientHeight    =   2085
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2085
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Privado"
      Height          =   195
      Left            =   1920
      TabIndex        =   1
      Top             =   1200
      Width           =   540
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Publico"
      Height          =   195
      Left            =   1920
      TabIndex        =   0
      Top             =   360
      Width           =   525
   End
   Begin VB.Image img4v4 
      Height          =   375
      Left            =   3240
      Top             =   1560
      Width           =   735
   End
   Begin VB.Image imgPublico 
      Height          =   375
      Left            =   1920
      Top             =   720
      Width           =   495
   End
   Begin VB.Image img3vs3 
      Height          =   375
      Left            =   2280
      Top             =   1560
      Width           =   735
   End
   Begin VB.Image img2vs2 
      Height          =   375
      Left            =   1200
      Top             =   1560
      Width           =   855
   End
   Begin VB.Image img1vs1 
      Height          =   375
      Left            =   360
      Top             =   1560
      Width           =   615
   End
   Begin VB.Image imgCerrar 
      Height          =   360
      Left            =   4080
      Top             =   0
      Width           =   360
   End
   Begin VB.Shape Shape6 
      Height          =   375
      Left            =   4080
      Top             =   0
      Width           =   375
   End
   Begin VB.Shape Shape4 
      Height          =   375
      Left            =   3240
      Top             =   1560
      Width           =   735
   End
   Begin VB.Shape Shape3 
      Height          =   375
      Left            =   2280
      Top             =   1560
      Width           =   735
   End
   Begin VB.Shape Shape2 
      Height          =   375
      Left            =   1200
      Top             =   1560
      Width           =   855
   End
   Begin VB.Shape Shape1 
      Height          =   375
      Left            =   360
      Top             =   1560
      Width           =   615
   End
   Begin VB.Shape Shape5 
      Height          =   375
      Left            =   1920
      Top             =   720
      Width           =   495
   End
End
Attribute VB_Name = "frmDuelos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_Load()
Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    
    'Me.Picture = LoadPicture(DirGraficos & "retos_elegir.jpg")
    Call ActivarBotones
End Sub

Sub ActivarBotones()
        Dim GrhPath As String
    
    GrhPath = DirGraficos

    
    Set cBotonCerrar = New clsGraphicalButton

    Set LastButtonPressed = New clsGraphicalButton

    'Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "cerrar.jpg", _
                                    GrhPath & "cerrar_hover.jpg", _
                                    GrhPath & "cerrar_click.jpg", Me)
End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub img1vs1_Click()
    frmDuelo1v1.Show , frmMain
    Unload Me
End Sub

Private Sub img2vs2_Click()
    frmDuelo2v2.Show , frmMain
    Unload Me
End Sub

Private Sub img3vs3_Click()
    frmDuelo3v3.Show , frmMain
    Unload Me
End Sub

Private Sub img4v4_Click()
    frmDuelo4v4.Show , frmMain
    Unload Me
End Sub

Private Sub imgCerrar_Click()
    Unload Me
End Sub

Private Sub imgPublico_Click()
    Call WriteDueloPublico
    Unload Me
End Sub
