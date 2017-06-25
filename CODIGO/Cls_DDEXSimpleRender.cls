VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_DDEXSimpleRender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements Cls_SimpleRenderBase
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private DDex As Cls_DDEx
Private defaultFont As tFuente

Private Sub Cls_SimpleRenderBase_Clean()
    Call DDex.LimpiarPantalla
End Sub

Private Sub Cls_SimpleRenderBase_Dispose()
    Call DDex.Termina
End Sub

Private Sub Cls_SimpleRenderBase_DrawImage(fileNum As Long, ByVal X As Integer, ByVal Y As Integer, sourceRect As DxVBLib.RECT)
    Call DDex.DBGrafico(fileNum, X, Y, sourceRect)
End Sub

Private Function ColorLongToDDEXColor(color As Long) As tDDEXRGBA
    Dim ctmp As tDDEXRGBA
    
    CopyMemory ctmp, color, 4
    ColorLongToDDEXColor.a = 255
    ColorLongToDDEXColor.r = ctmp.b
    ColorLongToDDEXColor.g = ctmp.g
    ColorLongToDDEXColor.b = ctmp.r
End Function

Private Sub Cls_SimpleRenderBase_DrawRectangle(r As DxVBLib.RECT, color As Long)
    Call DDex.DbCaja(r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top, DDEXColors.White)
End Sub

Private Sub Cls_SimpleRenderBase_DrawText(text As String, ByVal X As Integer, ByVal Y As Integer, color As Long)
    Call DDex.DBTexto(text, X, Y, ColorLongToDDEXColor(color), defaultFont)
End Sub

Private Sub Cls_SimpleRenderBase_Present()
    Call DDex.MostrarPantalla
End Sub
'WARN this function make font!
Private Sub Cls_SimpleRenderBase_SetFont(fontName As String, size As Long, bold As Boolean, italic As Boolean)
    defaultFont = ModDDEX.CreateFontInDDEX(DDex, fontName, size, bold, italic, 255, 255, 255, 255)
End Sub

Private Sub Cls_SimpleRenderBase_SetRenderEffect(effect As SRRenderEffect)
    Select Case effect
        Case SRRenderEffect.None
            Call DDex.SetDrawEffect(RENDER_EFFECTS.None)
        Case SRRenderEffect.RedScale
            Call DDex.SetDrawEffect(RENDER_EFFECTS.RedScale)
    End Select
End Sub

Public Sub Init(ByRef ddex_ As Cls_DDEx)
    Set DDex = ddex_
End Sub

