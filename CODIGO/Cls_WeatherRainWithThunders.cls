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

Private Enum ThunderState
    WaitingThunder
    Thunder
    Sound
    WaitingOff
    ThunderOff
End Enum
Private State As ThunderState
Private blops(BlopMax) As Cls_FakeParticle
Private color As tDDEXRGBA
Private mainRect As RECT
Private Interval As Cls_IntervalGTC
Private Const waitingThunderTime As Integer = 2000
Private Const waitingThunderTimeOffset As Integer = 7000
Private Const waitingThunderOffTime As Integer = 300
Private Const soundDelay As Integer = 600

Private OffsetCounterX As Single

Private Sub Class_Initialize()
    Dim I As Integer
    
    For I = 0 To BlopMax - 1
        Set blops(I) = New Cls_FakeParticle
        BlopConfigure blops(I)
    Next I
    color = ModDDEX.DDEXRGBA(200, 255, 255, 255)
    mainRect.Bottom = 8
    mainRect.Right = 8
    Set Interval = New Cls_IntervalGTC
    
    'minimal time to show thunder
    Interval.Init waitingThunderTime + (Rnd * waitingThunderTimeOffset)
    State = WaitingThunder
End Sub

Private Sub BlopConfigure(ByRef blop As Cls_FakeParticle)
    Call blop.ConfigureFull(35556, mainRect, color, (Rnd * 1000) - 300, (Rnd * 500) - 600, _
    -(Rnd * 0.5), ((Rnd * 2.1) + 5#), 0)
End Sub

Private Sub BlopDraw(ByRef blop As Cls_FakeParticle, ByRef DDex As Cls_DDEx)
    Call blop.DrawWithOffset(DDex, OffsetCounterX, 0)
End Sub

Private Sub BlopTick(ByRef blop As Cls_FakeParticle)
    Call blop.Tick
End Sub

Private Sub IWeatherEffect_Draw(DDex As Cls_DDEx, underRoof As Boolean)
    Dim I As Integer
    
    If UserMoving Then
        '****** Move screen Left and Right if needed ******
        If AddtoUserPos.x <> 0 Then
            OffsetCounterX = OffsetCounterX - ScrollPixelsPerFrameX * AddtoUserPos.x * timerTicksPerFrame
            If Abs(OffsetCounterX) >= Abs(TilePixelWidth * AddtoUserPos.x) Then
                OffsetCounterX = 0
            End If
        End If
    Else
        OffsetCounterX = 0
    End If
    
    For I = 0 To BlopMax - 1
        Call BlopDraw(blops(I), DDex)
    Next I
    
    Dim flashEffect As tDDEXEFFECTVALUES
    
    flashEffect.r = 355
    flashEffect.g = 355
    flashEffect.a = 355
    flashEffect.b = 355
    
    Select Case State
        Case ThunderState.ThunderOff
            MainDDEX.SetScreenEffect
            State = ThunderState.WaitingThunder
            Interval.Init waitingThunderTime + (Rnd * waitingThunderTimeOffset)
        Case ThunderState.WaitingOff
            If Interval.Puedo Then
                State = ThunderState.ThunderOff
            End If
        Case ThunderState.Sound
            If Rnd * 10 > 5 Then
                Audio.PlayWave "t1.wav"
            Else
                Audio.PlayWave "t2.wav"
            End If
            State = ThunderState.WaitingOff
            Interval.Init waitingThunderOffTime
        Case ThunderState.Thunder
                MainDDEX.SetScreenEffectWithValues PRESENT_EFFECTS.FLASH, flashEffect
                State = ThunderState.Sound
                Interval.Init soundDelay
        Case ThunderState.WaitingThunder
            If Interval.Puedo Then
                State = ThunderState.Thunder
            End If
    End Select
End Sub

Private Sub IWeatherEffect_Reset()
    Dim I As Integer

    For I = 0 To BlopMax - 1
        BlopConfigure blops(I)
    Next I
    State = WaitingThunder
    Interval.Init waitingThunderTime + (Rnd * waitingThunderTimeOffset)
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

