VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_NativeRender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Type DRAWTEXTPARAMS
    cbSize As Long
    iTabLength As Long
    iLeftMargin As Long
    iRightMargin As Long
    uiLengthDrawn As Long
End Type

Private Const DT_BOTTOM = &H8
Private Const DT_CALCRECT = &H400
Private Const DT_CENTER = &H1
Private Const DT_CHARSTREAM = 4          '  Flujo de caracteres, PLP
Private Const DT_DISPFILE = 6            '  Archivo de pantalla
Private Const DT_EXPANDTABS = &H40
Private Const DT_EXTERNALLEADING = &H200
Private Const DT_INTERNAL = &H1000
Private Const DT_LEFT = &H0
Private Const DT_METAFILE = 5            '  Metarchivo, VDM
Private Const DT_NOCLIP = &H100
Private Const DT_NOPREFIX = &H800
Private Const DT_PLOTTER = 0             '  Trazador gráfico de vectores
Private Const DT_RASCAMERA = 3           '  Cámara de barrido
Private Const DT_RASDISPLAY = 1          '  Pantalla de barrido
Private Const DT_RASPRINTER = 2          '  Impresora de barrido
Private Const DT_RIGHT = &H2
Private Const DT_SINGLELINE = &H20
Private Const DT_TABSTOP = &H80
Private Const DT_TOP = &H0
Private Const DT_VCENTER = &H4
Private Const DT_WORDBREAK = &H10

Private Const SRCCOPY = &HCC0020        ' (DWORD) dest = origen
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long

Private Declare Function DrawText Lib "user32" Alias "DrawTextA" (ByVal hdc As Long, ByVal lpStr As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long) As Long
Private Declare Function DrawTextEx Lib "user32" Alias "DrawTextExA" (ByVal hdc As Long, ByVal lpsz As String, ByVal N As Long, lpRect As RECT, ByVal un As Long, lpDrawTextParams As DRAWTEXTPARAMS) As Long

Private Declare Function Rectangle Lib "gdi32" (ByVal hdc As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hdc As Long, lpRect As RECT, ByVal hBrush As Long) As Long

Private Declare Function GetObjectGDI Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, ByRef lpObject As Any) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long

Private ddexUI As Cls_DDExUI

Public Sub SetDDEXUI(ByRef ddexUI_ As Cls_DDExUI)
    Set ddexUI = ddexUI_
End Sub

Public Sub DrawRectangle(ByVal hdc As Long, r As RECT)
On Error GoTo ErrHandler
    Call Rectangle(hdc, r.Left, r.Top, r.Right, r.Bottom)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawRectangle de Cls_NativeRender.cls")
End Sub

Public Sub DrawToHdc(fileNum As Long, hdc As Long, ByVal X As Integer, ByVal Y As Integer, sourceRect As RECT, Optional effect As SRRenderEffect = SRRenderEffect.None)
On Error GoTo ErrHandler
    Dim uiComponent As tDDEXUICOMPONENT
    Dim hdcUsed As Long
    
    uiComponent = ddexUI.GetUIComponentFromImage(fileNum)
    
    Select Case effect
     Case SRRenderEffect.None
        hdcUsed = uiComponent.hdc
     Case SRRenderEffect.RedScale
        hdcUsed = uiComponent.hdcRed
    End Select
    
    If hdcUsed Then
        With sourceRect
            BitBlt hdc, X, Y, .Right - .Left, .Bottom - .Top, hdcUsed, .Left, .Top, SRCCOPY
        End With
    End If
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawToHdc de Cls_NativeRender.cls")
End Sub
Public Sub DrawTextToHdc(ByRef text As String, ByVal hdc As Long, ByVal X As Integer, ByVal Y As Integer)
On Error GoTo ErrHandler
    Dim desRect As RECT
    desRect.Left = X
    desRect.Top = Y
    desRect.Bottom = Y + 12
    desRect.Right = X + 100
    Call DrawText(hdc, text, -1, desRect, DT_LEFT Or DT_TOP Or DT_NOCLIP)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawToHdc de Cls_NativeRender.cls")
End Sub



