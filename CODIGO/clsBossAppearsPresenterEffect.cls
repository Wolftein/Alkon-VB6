VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BossAppearsPresenterEffect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IPresenterEffect

Private active As Boolean

Private duration As Long

Private animation As Cls_DDEXColorAnimation

Private BossText As String

Public Property Let IPresenterEffect_SetArgs(ByVal Args)
    BossText = Args
End Property

Public Sub IPresenterEffect_Disable()
    MainDDEX.RemoveScreenEffect SHAKE
    active = False
End Sub

Public Sub IPresenterEffect_Init()
    active = False
    Set animation = New Cls_DDEXColorAnimation
    animation.Init DDEXRGBA(1, 1, 1, 1), DDEXRGBA(1, 1, 1, 1), 1000, False
    duration = 3000
End Sub

Public Sub IPresenterEffect_Render()
    If Not active Then
        Exit Sub
    End If
    
    If animation.IsComplete Then
        IPresenterEffect_Disable
    End If
    animation.Tick
End Sub

Public Sub IPresenterEffect_Enabled()

    Call MapBannerShow(BossText, 1000)
    
    animation.Configure DDEXRGBA(1, 1, 1, 1), DDEXRGBA(1, 1, 1, 1), duration, False
    animation.Start
    
    MainDDEX.SetScreenEffect SHAKE
    active = True
End Sub
