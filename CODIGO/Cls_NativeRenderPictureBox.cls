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
Private picBox As pictureBox

Public Sub SetNativeRender(ByRef native As Cls_NativeRender)
    Set nativeRender = native
End Sub

Public Sub SetPictureBox(ByRef pic As pictureBox)
    Set picBox = pic
End Sub

Public Sub DrawRectangle(r As RECT)
On Error GoTo ErrHandler
    Call nativeRender.DrawRectangle(picBox.hdc, r)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawRectangle de Cls_NativeRenderPictureBox.cls")
End Sub

Public Sub DrawImage(fileNum As Long, ByVal X As Integer, ByVal Y As Integer, sourceRect As RECT)
On Error GoTo ErrHandler
    Call nativeRender.DrawToHdc(fileNum, picBox.hdc, X, Y, sourceRect)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawToHdc de Cls_NativeRenderPictureBox.cls")
End Sub
Public Sub DrawText(ByRef text As String, ByVal X As Integer, ByVal Y As Integer)
On Error GoTo ErrHandler
    Call nativeRender.DrawTextToHdc(text, picBox.hdc, X, Y)
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawToHdc de Cls_NativeRenderPictureBox.cls")
End Sub



