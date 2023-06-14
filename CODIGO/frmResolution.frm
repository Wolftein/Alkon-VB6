VERSION 5.00
Begin VB.Form frmResolution 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   1845
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6840
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmResolution.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7688
   ScaleMode       =   0  'User
   ScaleWidth      =   6840
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image imgCheck 
      Height          =   195
      Left            =   320
      Top             =   1380
      Width           =   195
   End
   Begin VB.Image imgNo 
      Height          =   330
      Left            =   5520
      Top             =   1200
      Width           =   1035
   End
   Begin VB.Image imgYes 
      Height          =   330
      Left            =   4320
      Top             =   1200
      Width           =   1035
   End
End
Attribute VB_Name = "frmResolution"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private cBotonSi As clsGraphicalButton
Private cBotonNo As clsGraphicalButton
Private cBotonCheck As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton
Public checked As Boolean
Public imgTemp As Picture

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CloseWindow
End Sub

Private Sub Form_Load()
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaResolucion.jpg")
    checked = False
On Error GoTo ErrHandler
  
    Call LoadButtons
    
    Call modCustomCursors.SetFormCursorDefault(Me)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmResolution.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String

    GrhPath = DirInterfaces & SELECTED_UI
    
    Set cBotonSi = New clsGraphicalButton
    Set cBotonNo = New clsGraphicalButton
    Set cBotonCheck = New clsGraphicalButton
    Set LastButtonPressed = New clsGraphicalButton
    
    Call cBotonSi.Initialize(imgYes, GrhPath & "BotonResolucionSi.jpg", _
                                        GrhPath & "BotonResolucionSiRollover.jpg", _
                                        GrhPath & "BotonResolucionSiClick.jpg", Me)
                                        
    Call cBotonNo.Initialize(imgNo, GrhPath & "BotonResolucionNo.jpg", _
                                        GrhPath & "BotonResolucionNoRollover.jpg", _
                                        GrhPath & "BotonResolucionNoClick.jpg", Me)
                                        
    Call cBotonSi.SoundEnabled(False)
    Call cBotonNo.SoundEnabled(False)
    Call cBotonCheck.SoundEnabled(False)
    Call LastButtonPressed.SoundEnabled(False)
                                                               
    Set imgTemp = LoadPicture(GrhPath & "BotonCheckbox.jpg")
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmResolution.frm")
End Sub

Private Sub imgCheck_Click()
    checked = Not checked
On Error GoTo ErrHandler
  
    
    If checked Then
        imgCheck.Picture = imgTemp
    Else
        Set imgCheck.Picture = Nothing
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCheck_Click de frmResolution.frm")
End Sub

Private Sub SetOption(ByVal bFullScreen As Boolean)
    'Set resolution before the loading form is displayed, therefore it will be centered.
'On Error GoTo ErrHandler
  
    If checked Then
        GameConfig.Extras.bAskForResolutionChange = False ' Next time client will not check resolution.
        GameConfig.Graphics.bUseFullScreen = bFullScreen
    End If
    
    Me.Visible = False
    Call Resolution.SetResolution(bFullScreen)
    Call StartGame
    Unload Me
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetOption de frmResolution.frm")
End Sub

Private Sub imgNo_Click()
    Call SetOption(False)
End Sub

Private Sub imgYes_Click()
    Call SetOption(True)
End Sub

Private Sub CloseWindow()
On Error GoTo ErrHandler
  
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CloseWindow de frmResolution.frm")
End Sub
