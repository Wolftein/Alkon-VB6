VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_DDEXSimpleRenderFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements Cls_SimpleRenderFactory

Private ddexConfig As DDEXCFG

Private graphicFolder As String

Private ddexPlugin As String
Friend Sub Init(ddexPlugin_ As String, ByRef ddexConfig_ As DDEXCFG, graphicFolder_ As String)
    ddexPlugin = ddexPlugin_
    ddexConfig = ddexConfig_
    graphicFolder = graphicFolder_
End Sub
'TODO don't make default font
Private Function Cls_SimpleRenderFactory_Make(ByRef pic As pictureBox) As Cls_SimpleRenderBase
    Dim DDex  As Cls_DDEx
    Dim DDEXSimpleRender As Cls_DDEXSimpleRender
    Dim font As tFuente
    
    Set DDex = New Cls_DDEx
    Call DDex.InitFromPlugin(ddexPlugin, pic.hwnd, graphicFolder, ddexConfig)
    DDex.SetGetBytes AddressOf DDEXProxyGetBytes
    font = ModDDEX.CreateFontInDDEX(DDex, "Verdana", 7, True, False, 255, 255, 255, 255)
    
    Set DDEXSimpleRender = New Cls_DDEXSimpleRender
    Call DDEXSimpleRender.Init(DDex)
    
    Set Cls_SimpleRenderFactory_Make = DDEXSimpleRender
End Function
