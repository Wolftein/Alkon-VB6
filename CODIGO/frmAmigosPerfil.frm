VERSION 5.00
Begin VB.Form frmAmigosPerfil 
   BorderStyle     =   0  'None
   Caption         =   "Elegir nombre de perfil"
   ClientHeight    =   1740
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4815
   LinkTopic       =   "Form1"
   ScaleHeight     =   1740
   ScaleWidth      =   4815
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtProfileName 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   1930
      TabIndex        =   0
      Top             =   705
      Width           =   2490
   End
   Begin VB.Image imgAceptar 
      Height          =   285
      Left            =   1200
      Top             =   1110
      Width           =   2505
   End
   Begin VB.Image imgCerrar 
      Height          =   195
      Left            =   4500
      Top             =   150
      Width           =   195
   End
End
Attribute VB_Name = "frmAmigosPerfil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonAceptar As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_Load()
    Set clsFormulario = New clsFormMovementManager
On Error GoTo ErrHandler
  
    clsFormulario.Initialize Me
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaAmigosCambiarPerfil.jpg")
    Call LoadButtons
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmAmigosPerfil.frm")
End Sub

Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    
    Set cBotonCerrar = New clsGraphicalButton
    Set cBotonAceptar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

    Call cBotonAceptar.Initialize(imgAceptar, GrhPath & "BotonAmigosAceptar.jpg", _
                                    GrhPath & "BotonAmigosAceptarRollover.jpg", _
                                    GrhPath & "BotonAmigosAceptarClick.jpg", Me)

    Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "BotonCruzSalir.jpg", _
                                    GrhPath & "BotonCruzSalirRollover.jpg", _
                                    GrhPath & "BotonCruzSalirClick.jpg", Me)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmAmigosPerfil.frm")
End Sub

Private Sub imgAceptar_Click()
    Dim Name As String
On Error GoTo ErrHandler
  

    Name = txtProfileName.text

    If Len(Name) < 6 Or Len(Name) > 30 Then
        Call MsgBox("El nombre de perfil debe tener entre 6 y 30 caracteres.")
        Exit Sub
    End If
    
    If Not AsciiValidos(Name) Then
        Call MsgBox("No puedes utilizar caracteres inválidos.")
        Exit Sub
    End If
    
    If Name <> vbNullString Then
        Call WriteChangeProfileName(Name)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAceptar_Click de frmAmigosPerfil.frm")
End Sub

Private Sub imgCerrar_Click()
On Error GoTo ErrHandler
  
    Unload Me
    frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCerrar_Click de frmAmigosPerfil.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub
