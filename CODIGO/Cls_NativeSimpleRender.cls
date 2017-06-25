VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_NativeSimpleRender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements Cls_SimpleRenderBase

Private Render As Cls_NativeRenderPictureBox

Private currentEffect As SRRenderEffect

Private Sub Cls_SimpleRenderBase_Dispose()
End Sub

Private Sub Cls_SimpleRenderBase_Clean()
    Call Render.Clean
End Sub

Private Sub Cls_SimpleRenderBase_DrawImage(fileNum As Long, ByVal X As Integer, ByVal Y As Integer, sourceRect As DxVBLib.RECT)
    Call Render.DrawImage(fileNum, X, Y, sourceRect, currentEffect)
End Sub

Private Sub Cls_SimpleRenderBase_DrawRectangle(r As DxVBLib.RECT, color As Long)
    Call Render.DrawRectangle(r, color)
End Sub

Private Sub Cls_SimpleRenderBase_DrawText(text As String, ByVal X As Integer, ByVal Y As Integer, color As Long)
    Call Render.DrawText(text, X, Y, color)
End Sub

Private Sub Cls_SimpleRenderBase_Present()

End Sub

Private Sub Cls_SimpleRenderBase_SetFont(fontName As String, size As Long, bold As Boolean, italic As Boolean)
    Call Render.SetFont(fontName, size, bold, italic)
End Sub

Private Sub Cls_SimpleRenderBase_SetRenderEffect(effect As SRRenderEffect)
    currentEffect = effect
End Sub

Public Sub Init(ByRef nativeRenderPictureBox As Cls_NativeRenderPictureBox)
    Set Render = nativeRenderPictureBox
    currentEffect = SRRenderEffect.None
End Sub
