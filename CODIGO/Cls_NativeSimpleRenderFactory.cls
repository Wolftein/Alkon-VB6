VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_NativeSimpleRenderFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements Cls_SimpleRenderFactory

Private nativeRender As Cls_NativeRender

Public Sub Init(ByRef nativeRender_ As Cls_NativeRender)
    Set nativeRender = nativeRender_
End Sub
Private Function Cls_SimpleRenderFactory_Make(pic As pictureBox) As Cls_SimpleRenderBase
    Dim native As Cls_NativeSimpleRender
    pic.AutoRedraw = True
    Dim nativeRenderPictureBox As Cls_NativeRenderPictureBox
    
    Set native = New Cls_NativeSimpleRender
    
    Set nativeRenderPictureBox = New Cls_NativeRenderPictureBox
    
    Call nativeRenderPictureBox.SetNativeRender(nativeRender)
    
    Call nativeRenderPictureBox.SetPictureBox(pic)
    
    Call native.Init(nativeRenderPictureBox)
    
    Set Cls_SimpleRenderFactory_Make = native
End Function
