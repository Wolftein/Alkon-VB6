Attribute VB_Name = "Mod_SimpleRender"
Option Explicit

Public Enum SRRenderEffect
    None
    RedScale
End Enum

Public ddexSimpleRenderFactory As Cls_DDEXSimpleRenderFactory
Public nativeSimpleRenderFactory As Cls_NativeSimpleRenderFactory

Public simpleRenderFactory As Cls_SimpleRenderFactory

Private factoryConfig As String

Private Const RenderFactoryKey As String = "RenderFactory"
Private Const SimpleRenderConfigKey As String = "SimpleRender"

Public Sub SimpleRenderReadConfig(ByRef config As clsIniManager)
On Error GoTo ErrHandler
    
    factoryConfig = LCase(config.GetValue(SimpleRenderConfigKey, RenderFactoryKey))
    
Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SimpleRenderReadConfig de mod_SimpleRender.bas")
End Sub

Public Sub InitSimpleRender()
    Set ddexSimpleRenderFactory = New Cls_DDEXSimpleRenderFactory
    Call ddexSimpleRenderFactory.init(GameConfig.Graphics.ddexSelectedPlugin, ddexConfig, "Graficos")
    
    Set nativeSimpleRenderFactory = New Cls_NativeSimpleRenderFactory
    Call nativeSimpleRenderFactory.init(MainNativeRender)
    
    Select Case factoryConfig
        Case "native"
            Set simpleRenderFactory = nativeSimpleRenderFactory
        Case "ddex"
            Set simpleRenderFactory = ddexSimpleRenderFactory
        Case Else
            Set simpleRenderFactory = nativeSimpleRenderFactory
    End Select

End Sub
