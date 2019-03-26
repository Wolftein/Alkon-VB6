VERSION 5.00
Begin VB.Form frmSelectGrupo 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   2115
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2070
   LinkTopic       =   "Form1"
   ScaleHeight     =   2115
   ScaleWidth      =   2070
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Image imgCerrar 
      Height          =   210
      Left            =   1650
      Top             =   210
      Width           =   210
   End
   Begin VB.Image imgParty 
      Appearance      =   0  'Flat
      Height          =   630
      Left            =   240
      Top             =   480
      Width           =   1545
   End
   Begin VB.Image imgAmigos 
      Appearance      =   0  'Flat
      Height          =   645
      Left            =   240
      Top             =   1200
      Width           =   1545
   End
End
Attribute VB_Name = "frmSelectGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private clsFormulario As clsFormMovementManager
Private cBotonAmigos As clsGraphicalButton
Private cBotonParty As clsGraphicalButton
Private cBotonSalir As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_Load()
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
        
    Call LoadButtons
    
End Sub

Private Sub imgAmigos_Click()
    If ProfileName = "NO" Then
        Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
        Exit Sub
    End If
    
    If ProfileName <> vbNullString Then
        Call frmAmigos.Show(False, frmMain)
        'If AmigosNuevoMensaje > 0 Then Call frmMain.ToggleBotonGrupo
        AmigosNuevoMensaje = 0
    Else
        Call frmAmigosPerfil.Show(, frmMain)
    End If
    
    Unload Me
End Sub

Private Sub imgParty_Click()
    
    Call WriteRequestPartyForm
    
    Unload Me
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then Call CerrarVentana
End Sub

Private Sub CerrarVentana()
On Error GoTo ErrHandler
  
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmParty.frm")
End Sub

Private Sub imgCerrar_Click()
    Call CerrarVentana
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI
    
    Set cBotonAmigos = New clsGraphicalButton
    Set cBotonParty = New clsGraphicalButton
    Set cBotonSalir = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton
    
    Me.Picture = LoadPicture(GrhPath & "VentanaSelGrupos.jpg")
    
    Call cBotonAmigos.Initialize(imgAmigos, GrhPath & "BotonSelGrupoAmigosNormal.jpg", _
                                    GrhPath & "BotonSelGrupoAmigosRollover.jpg", _
                                    GrhPath & "BotonSelGrupoAmigosRollover.jpg", Me)
                                    
    Call cBotonParty.Initialize(imgParty, GrhPath & "BotonSelGrupoPartyNormal.jpg", _
                                    GrhPath & "BotonSelGrupoPartyRollover.jpg", _
                                    GrhPath & "BotonSelGrupoPartyNormal.jpg", Me)
                                    

    Call cBotonSalir.Initialize(imgCerrar, GrhPath & "BotonOpcionesSalir.jpg", _
                                    GrhPath & "BotonOpcionesSalirRollover.jpg", _
                                    GrhPath & "BotonOpcionesSalirClick.jpg", Me)
                                                            
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmOpciones.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub
