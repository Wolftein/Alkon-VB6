VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_SimpleRenderBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Clean the buffer
Public Sub Clean()
End Sub
'Show the buffer in target
Public Sub Present()
End Sub
Public Sub DrawRectangle(r As RECT, color As Long)
End Sub
Public Sub SetRenderEffect(effect As SRRenderEffect)
End Sub
Public Sub DrawImage(fileNum As Long, ByVal X As Integer, ByVal Y As Integer, sourceRect As RECT)
End Sub
Public Sub DrawText(ByRef text As String, ByVal X As Integer, ByVal Y As Integer, color As Long)
End Sub
Public Sub SetFont(fontName As String, size As Long, bold As Boolean, italic As Boolean)
End Sub
Public Sub Dispose()
End Sub
