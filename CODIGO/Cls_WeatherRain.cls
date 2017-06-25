VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_WeatherRain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IWeatherEffect

Private Const BlopMax = 100

Private blops(BlopMax) As Cls_FakeParticle

Private Sub Class_Initialize()
    Dim I As Integer
    
    For I = 0 To BlopMax - 1
        Set blops(I) = New Cls_FakeParticle
        BlopConfigure blops(I)
    Next I
    
End Sub

Private Sub BlopConfigure(ByRef blop As Cls_FakeParticle)
    Dim r As RECT
    Dim c As tDDEXRGBA
    c = DDEXColors.blue
    r.Bottom = 10
    r.Right = 8
    
    'Call blop.ConfigureFull(IIf((Rnd * 2) = 1, 22043, 22040), r, c, (Rnd * 700), (Rnd * 100) - 100, _
    0, ((Rnd * 12.1) + 1#), 0)
    
    Call blop.ConfigureFull(IIf((Rnd * 2) = 1, 35557, 35558), r, c, (Rnd * 700), (Rnd * 100) - 100, _
    -2#, ((Rnd * 12.1) + 1#), 0)
End Sub

Private Sub BlopDraw(ByRef blop As Cls_FakeParticle, ByRef DDex As Cls_DDEx)
    Call blop.Draw(DDex)
End Sub

Private Sub BlopTick(ByRef blop As Cls_FakeParticle)
    Call blop.Tick
End Sub

Private Sub IWeatherEffect_Draw(DDex As Cls_DDEx, underRoof As Boolean)
    Dim I As Integer
    For I = 0 To BlopMax - 1
        Call BlopDraw(blops(I), DDex)
    Next I
End Sub

Private Sub IWeatherEffect_Reset()
    Dim I As Integer
    
    For I = 0 To BlopMax - 1
        BlopConfigure blops(I)
    Next I
End Sub

Private Sub IWeatherEffect_SoundEffect(underRoof As Boolean)
End Sub

Private Sub IWeatherEffect_Tick()
    Dim I As Integer
    For I = 0 To BlopMax - 1
        BlopTick blops(I)
        
        If blops(I).x <= -10 Or blops(I).y > 700 Then
            BlopConfigure blops(I)
        End If
        
    Next I
End Sub

