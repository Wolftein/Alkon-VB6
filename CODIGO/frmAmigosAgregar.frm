VERSION 5.00
Begin VB.Form frmAmigosAgregar 
   BorderStyle     =   0  'None
   Caption         =   "Amigos"
   ClientHeight    =   2250
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtNombre 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   1380
      TabIndex        =   0
      Top             =   550
      Width           =   2600
   End
   Begin VB.Image imgSalir 
      Height          =   195
      Left            =   4500
      Top             =   150
      Width           =   195
   End
   Begin VB.Image imgPerfil 
      Height          =   420
      Left            =   4080
      Top             =   960
      Width           =   420
   End
   Begin VB.Image imgUser 
      Height          =   420
      Left            =   2130
      Top             =   960
      Width           =   420
   End
   Begin VB.Image imgAgregar 
      Height          =   285
      Left            =   1320
      Top             =   1560
      Width           =   2505
   End
End
Attribute VB_Name = "frmAmigosAgregar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private AddType As Byte

Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonAgregar As clsGraphicalButton

Private Tic As Picture
Private Tac As Picture

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_Load()
    Set clsFormulario = New clsFormMovementManager
On Error GoTo ErrHandler
  
    clsFormulario.Initialize Me
    
    Set Tic = LoadPicture(DirInterfaces & SELECTED_UI & "BotonAmigosTic.jpg")
    Set Tac = LoadPicture(DirInterfaces & SELECTED_UI & "BotonAmigosTac.jpg")
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaAmigosAgregar.jpg")
    Call LoadButtons
    
    AddType = 0
    imgUser.Picture = Tac
    imgPerfil.Picture = Tic
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmAmigosAgregar.frm")
End Sub

Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    Set cBotonCerrar = New clsGraphicalButton
    Set cBotonAgregar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

    Call cBotonAgregar.Initialize(imgAgregar, GrhPath & "BotonAmigosAceptar.jpg", _
                                    GrhPath & "BotonAmigosAceptarRollover.jpg", _
                                    GrhPath & "BotonAmigosAceptarClick.jpg", Me)

    Call cBotonCerrar.Initialize(imgSalir, GrhPath & "BotonCruzSalir.jpg", _
                                    GrhPath & "BotonCruzSalirRollover.jpg", _
                                    GrhPath & "BotonCruzSalirClick.jpg", Me)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmAmigosAgregar.frm")
End Sub

Private Sub imgAgregar_Click()
    If txtNombre.text = vbNullString Then
On Error GoTo ErrHandler
  
        Call MsgBox("Debes ingresar el nombre de usuario o de perfil de tu amigo.")
        Exit Sub
    End If
    Call WriteFriendMessage(0, Left(txtNombre.text, 30), AddType, 0)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAgregar_Click de frmAmigosAgregar.frm")
End Sub

Private Sub imgPerfil_Click()
    If AddType = 1 Then Exit Sub
On Error GoTo ErrHandler
  
    
    imgPerfil.Picture = Tac
    imgUser.Picture = Tic
    AddType = 1
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgPerfil_Click de frmAmigosAgregar.frm")
End Sub

Private Sub imgSalir_Click()
    Unload Me
On Error GoTo ErrHandler
  
    frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSalir_Click de frmAmigosAgregar.frm")
End Sub

Private Sub imgUser_Click()
    If AddType = 0 Then Exit Sub
On Error GoTo ErrHandler
  
    
    imgPerfil.Picture = Tic
    imgUser.Picture = Tac
    AddType = 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgUser_Click de frmAmigosAgregar.frm")
End Sub

Private Sub txtNombre_Change()
    If Len(txtNombre.text) > 30 Then Exit Sub
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub
