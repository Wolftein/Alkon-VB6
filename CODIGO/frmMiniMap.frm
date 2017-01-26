VERSION 5.00
Begin VB.Form frmMiniMap 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00008000&
   BorderStyle     =   0  'None
   ClientHeight    =   3000
   ClientLeft      =   9570
   ClientTop       =   1650
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   200
   ScaleMode       =   0  'User
   ScaleWidth      =   200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Image imgSizeDecrease 
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   300
   End
   Begin VB.Image imgSizeIncrease 
      Height          =   300
      Left            =   480
      Top             =   120
      Width           =   300
   End
End
Attribute VB_Name = "frmMiniMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const GWL_EXSTYLE As Integer = (-20)
Private Const WS_EX_LAYERED As Long = &H80000
Private Const LWA_ALPHA As Long = &H2

Private Declare Function GetWindowLong _
    Lib "User32" Alias "GetWindowLongA" ( _
        ByVal hwnd As Long, _
        ByVal nCurrentSize As Long _
    ) As Long
    
Private Declare Function SetWindowLong _
    Lib "User32" Alias "SetWindowLongA" ( _
        ByVal hwnd As Long, _
        ByVal nCurrentSize As Long, _
        ByVal dwNewLong As Long _
    ) As Long
        
Private Declare Function SetLayeredWindowAttributes _
    Lib "User32" ( _
        ByVal hwnd As Long, _
        ByVal crKey As Long, _
        ByVal bAlpha As Long, _
        ByVal dwFlags As Long _
    ) As Long
        
Private FormMove As New clsFormMovementManager

Private btnSizeIncrease As clsGraphicalButton
Private btnSizeDecrease As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private nAvailableSizes(0 To 7) As Integer
Private nCurrentSize As Integer

Private Sub UpdateSize()
On Error GoTo ErrHandler
  
    Me.Width = ScaleX(nAvailableSizes(nCurrentSize), vbPixels, vbTwips)
    Me.Height = ScaleY(nAvailableSizes(nCurrentSize), vbPixels, vbTwips)
    
    Call Me.Cls
    Call MiniMapUpdateSizeModifier
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateSize de frmMiniMap.frm")
End Sub

Private Sub imgSizeDecrease_Click()
    If nCurrentSize > 0 Then
On Error GoTo ErrHandler
  
        nCurrentSize = nCurrentSize - 1
        Call UpdateSize
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSizeDecrease_Click de frmMiniMap.frm")
End Sub

Private Sub imgSizeIncrease_Click()
    If nCurrentSize < UBound(nAvailableSizes) Then
On Error GoTo ErrHandler
  
        nCurrentSize = nCurrentSize + 1
        Call UpdateSize
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSizeIncrease_Click de frmMiniMap.frm")
End Sub

Private Sub Form_Load()
    Dim sInterfacesDir As String
On Error GoTo ErrHandler
  
    
    Call SetWindowLong(Me.hwnd, GWL_EXSTYLE, GetWindowLong(Me.hwnd, GWL_EXSTYLE) Or WS_EX_LAYERED)
    Call SetLayeredWindowAttributes(Me.hwnd, 0, (90 / 100) * 255, LWA_ALPHA)
    
    Call FormMove.Initialize(Me)
    
    sInterfacesDir = DirGraficos & "Interfaces\Default\"
    
    Set btnSizeDecrease = New clsGraphicalButton
    Set btnSizeIncrease = New clsGraphicalButton
    Set LastButtonPressed = New clsGraphicalButton
    
    Call btnSizeDecrease.Initialize(imgSizeDecrease, sInterfacesDir & "MinusDisabled.bmp", _
                                    sInterfacesDir & "MinusEnabled.bmp", sInterfacesDir & "MinusEnabled.bmp", Me)
    Call btnSizeIncrease.Initialize(imgSizeIncrease, sInterfacesDir & "PlusDisabled.bmp", _
                                    sInterfacesDir & "PlusEnabled.bmp", sInterfacesDir & "PlusEnabled.bmp", Me)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmMiniMap.frm")
End Sub

Public Sub Load()
On Error GoTo ErrHandler
  
    nAvailableSizes(0) = 100
    nAvailableSizes(1) = 150
    nAvailableSizes(2) = 175
    nAvailableSizes(3) = 200
    nAvailableSizes(4) = 251
    nAvailableSizes(5) = 275
    nAvailableSizes(6) = 300
    nAvailableSizes(7) = 350
    
    nCurrentSize = 3
    Call UpdateSize
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Load de frmMiniMap.frm")
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If frmMain.Visible Then frmMain.SetFocus
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Form_Unload(Cancel As Integer)
    miniMapOpened = False
End Sub
