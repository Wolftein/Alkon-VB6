VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_WeatherSnow"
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

Private borderAlpha As Cls_DDEXColorAnimation

Private OffsetCounterX As Single

Private Sub Class_Initialize()
    Dim I As Integer
    Set borderAlpha = New Cls_DDEXColorAnimation
    borderAlpha.Init DDEXRGBA(0, 255, 255, 255), DDEXRGBA(120, 255, 255, 255), 10000, False
    borderAlpha.Start
    For I = 0 To BlopMax - 1
        Set blops(I) = New Cls_FakeParticle
        BlopConfigure blops(I)
    Next I
    color = ModDDEX.DDEXRGBA(255, 255, 255, 255)
    mainRect.Bottom = 8
    mainRect.Right = 8
End Sub

Private Sub BlopConfigure(ByRef blop As Cls_FakeParticle)
    Call blop.ConfigureFull(35555, mainRect, color, (Rnd * 1000) - 300, (Rnd * 500) - 600, _
    (Rnd * 0.3), ((Rnd * 2.1)) + 1#, 0.5)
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
    
    Dim r As RECT
    r.Bottom = 32
    r.Right = 600
    
    Dim c As tDDEXRGBA
    c = DDEXRGBA(borderAlpha.GetColor().r, 255, 255, 255)
    DDex.DBEx 35559, r, 0, 400, c, 0
End Sub

Private Sub IWeatherEffect_Reset()
    Dim I As Integer
    
    For I = 0 To BlopMax - 1
        BlopConfigure blops(I)
    Next I
    borderAlpha.Configure DDEXRGBA(0, 0, 255, 255), DDEXRGBA(120, 120, 255, 255), 10000, False
    borderAlpha.Start
End Sub

Private Sub IWeatherEffect_SoundEffect(underRoof As Boolean)
End Sub

Private Sub IWeatherEffect_Tick()
    Dim I As Integer
    For I = 0 To BlopMax - 1
        BlopTick blops(I)
        
        If blops(I).x <= -10 Or blops(I).y > 700 Then
            BlopConfigure blops(I)
        Else
            If (Rnd * 1000) >= 980 Then
                blops(I).ForceX = -blops(I).ForceX
            End If
        End If
        
    Next I
    borderAlpha.Tick
End Sub

