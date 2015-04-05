VERSION 5.00
Begin VB.Form frmResolution 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   1875
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6840
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1875
   ScaleWidth      =   6840
   ShowInTaskbar   =   0   'False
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
Private checked As Boolean
Public imgTemp As Picture

Private Sub Form_Load()
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaResolucion.jpg")
    checked = False
    Call LoadButtons
End Sub

Private Sub LoadButtons()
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
End Sub

Private Sub imgCheck_Click()
    checked = Not checked
    
    If checked Then
        imgCheck.Picture = imgTemp
    Else
        Set imgCheck.Picture = Nothing
    End If
End Sub

Private Sub imgNo_Click()
    'Set resolution BEFORE the loading form is displayed, therefore it will be centered.
    Call Resolution.SetResolution(False)
    Call StartGame
    Unload Me
End Sub

Private Sub imgYes_Click()
    'Set resolution BEFORE the loading form is displayed, therefore it will be centered.
    Call Resolution.SetResolution(True)
    Call StartGame
    Unload Me
End Sub
