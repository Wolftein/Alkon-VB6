VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_NativeRenderPictureBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private nativeRender As Cls_NativeRender
Public picBox As pictureBox

Public Sub Clean()
    Call picBox.Cls
End Sub

Public Sub SetNativeRender(ByRef native As Cls_NativeRender)
    Set nativeRender = native
End Sub

Public Sub SetPictureBox(ByRef pic As pictureBox)
    Set picBox = pic
End Sub

Public Sub DrawRectangle(r As RECT, ByVal color As Long)
On Error GoTo ErrHandler
    picBox.ForeColor = color
    Call nativeRender.DrawRectangle(picBox.hdc, r)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawRectangle de Cls_NativeRenderPictureBox.cls")
End Sub
Public Sub DrawImage(fileNum As Long, ByVal x As Integer, ByVal y As Integer, sourceRect As RECT, Optional effect As SRRenderEffect = SRRenderEffect.None)
On Error GoTo ErrHandler
    Call nativeRender.DrawToHdc(fileNum, picBox.hdc, x, y, sourceRect, effect)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawToHdc de Cls_NativeRenderPictureBox.cls")
End Sub
Public Sub DrawText(ByRef text As String, ByVal x As Integer, ByVal y As Integer, ByVal color As Long)
On Error GoTo ErrHandler
    picBox.ForeColor = color
    Call nativeRender.DrawTextToHdc(text, picBox.hdc, x, y)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawText de Cls_NativeRenderPictureBox.cls")
End Sub
Public Sub SetFont(fontName As String, size As Long, bold As Boolean, italic As Boolean)
On Error GoTo ErrHandler
    picBox.font = fontName
    picBox.FontSize = size
    picBox.FontBold = bold
    picBox.FontItalic = italic
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetFont de Cls_NativeRenderPictureBox.cls")
End Sub



