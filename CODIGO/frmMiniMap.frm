VERSION 5.00
Begin VB.Form frmMiniMap 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00008000&
   BorderStyle     =   0  'None
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   200
   ScaleMode       =   0  'User
   ScaleWidth      =   200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
    Lib "user32" Alias "GetWindowLongA" ( _
        ByVal hwnd As Long, _
        ByVal nCurrentSize As Long _
    ) As Long
    
Private Declare Function SetWindowLong _
    Lib "user32" Alias "SetWindowLongA" ( _
        ByVal hwnd As Long, _
        ByVal nCurrentSize As Long, _
        ByVal dwNewLong As Long _
    ) As Long
        
Private Declare Function SetLayeredWindowAttributes _
    Lib "user32" ( _
        ByVal hwnd As Long, _
        ByVal crKey As Long, _
        ByVal bAlpha As Long, _
        ByVal dwFlags As Long _
    ) As Long
        
Private FormMove As New clsFormMovementManager

Private nAvailableSizes(0 To 7) As Integer
Private nCurrentSize As Integer

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyAdd Then
        If nCurrentSize < UBound(nAvailableSizes) Then nCurrentSize = nCurrentSize + 1 Else Exit Sub
    ElseIf KeyCode = vbKeySubtract Then
        If nCurrentSize > 0 Then nCurrentSize = nCurrentSize - 1 Else Exit Sub
    End If
    
    Me.Width = ScaleX(nAvailableSizes(nCurrentSize), vbPixels, vbTwips)
    Me.Height = ScaleY(nAvailableSizes(nCurrentSize), vbPixels, vbTwips)
    
    Call MiniMapUpdateSizeModifier
End Sub

Private Sub Form_Load()
Call SetWindowLong(Me.hwnd, GWL_EXSTYLE, GetWindowLong(Me.hwnd, GWL_EXSTYLE) Or WS_EX_LAYERED)
Call SetLayeredWindowAttributes(Me.hwnd, 0, (75 / 100) * 255, LWA_ALPHA)

Call FormMove.Initialize(Me)

nAvailableSizes(0) = 100
nAvailableSizes(1) = 150
nAvailableSizes(2) = 175
nAvailableSizes(3) = 200
nAvailableSizes(4) = 251
nAvailableSizes(5) = 275
nAvailableSizes(6) = 300
nAvailableSizes(7) = 350

nCurrentSize = 3
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
If frmMain.Visible Then frmMain.SetFocus
End Sub

Private Sub Form_Unload(Cancel As Integer)
miniMapOpened = False
End Sub
