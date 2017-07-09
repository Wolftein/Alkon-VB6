VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_WeatherRainWithThunders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IWeatherEffect

Private Const BlopMax = 300

Private blops(BlopMax) As Cls_FakeParticle
Private color As tDDEXRGBA
Private mainRect As RECT
Private interval As Cls_IntervalGTC

Private Sub Class_Initialize()
    Dim I As Integer
    
    For I = 0 To BlopMax - 1
        Set blops(I) = New Cls_FakeParticle
        BlopConfigure blops(I)
    Next I
    color = ModDDEX.DDEXRGBA(200, 255, 255, 255)
    mainRect.Bottom = 8
    mainRect.Right = 8
    Set interval = New Cls_IntervalGTC
    
    'minimal time to show thunder
    interval.init 3000
End Sub

Private Sub BlopConfigure(ByRef blop As Cls_FakeParticle)
    Call blop.ConfigureFull(35556, mainRect, color, (Rnd * 1000) - 300, (Rnd * 500) - 600, _
    -(Rnd * 0.5), ((Rnd * 2.1) + 5#), 0)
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
    
    Dim flashEffect As tDDEXEFFECTVALUES
    
    flashEffect.r = 255
    flashEffect.g = 255
    flashEffect.a = 255
    flashEffect.b = 255
    
    If interval.Puedo Then
        If Rnd * 100 > 98 Then
            MainDDEX.SetScreenEffectWithValues PRESENT_EFFECTS.FLASH, flashEffect
            If Rnd * 10 > 5 Then
                Audio.PlayWave "t1.wav"
            Else
                Audio.PlayWave "t2.wav"
            End If
        Else
            MainDDEX.SetScreenEffect
        End If
    End If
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
        
        If blops(I).X <= -10 Or blops(I).Y > 700 Then
            BlopConfigure blops(I)
        End If
        
    Next I
End Sub

