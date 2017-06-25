Attribute VB_Name = "Mod_SimpleRender"
Option Explicit

Public Enum SRRenderEffect
    None
    RedScale
End Enum

Public ddexSimpleRenderFactory As Cls_DDEXSimpleRenderFactory

Public simpleRenderFactory As Cls_SimpleRenderFactory

Public Sub InitSimpleRender()
    Set ddexSimpleRenderFactory = New Cls_DDEXSimpleRenderFactory
    Call ddexSimpleRenderFactory.Init(ClientSetup.ddexSelectedPlugin, ddexConfig, "Graficos")
End Sub
