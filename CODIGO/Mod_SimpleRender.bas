Attribute VB_Name = "Mod_SimpleRender"
Option Explicit

Public Enum SRRenderEffect
    None
    RedScale
End Enum

Public ddexSimpleRenderFactory As Cls_DDEXSimpleRenderFactory
Public nativeSimpleRenderFactory As Cls_NativeSimpleRenderFactory

Public simpleRenderFactory As Cls_SimpleRenderFactory

Public Sub InitSimpleRender()
    Set ddexSimpleRenderFactory = New Cls_DDEXSimpleRenderFactory
    Call ddexSimpleRenderFactory.Init(ClientSetup.ddexSelectedPlugin, ddexConfig, "Graficos")
    
    Set nativeSimpleRenderFactory = New Cls_NativeSimpleRenderFactory
    Call nativeSimpleRenderFactory.Init(MainNativeRender)
    Set simpleRenderFactory = ddexSimpleRenderFactory
    'Set simpleRenderFactory = nativeSimpleRenderFactory
End Sub
