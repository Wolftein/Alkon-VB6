VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_WeatherStaticRain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IWeatherEffect
Private rainTicks As Long
Private frameIndex As Integer
Private rainRect(8) As RECT

Private Sub Class_Initialize()
    rainRect(0).Top = 0:      rainRect(1).Top = 0:      rainRect(2).Top = 0:      rainRect(3).Top = 0
    rainRect(0).Left = 0:     rainRect(1).Left = 128:   rainRect(2).Left = 256:   rainRect(3).Left = 384
    rainRect(0).Right = 128:  rainRect(1).Right = 256:  rainRect(2).Right = 384:  rainRect(3).Right = 512
    rainRect(0).Bottom = 128: rainRect(1).Bottom = 128: rainRect(2).Bottom = 128: rainRect(3).Bottom = 128
    
    rainRect(4).Top = 128:    rainRect(5).Top = 128:    rainRect(6).Top = 128:    rainRect(7).Top = 128
    rainRect(4).Left = 0:     rainRect(5).Left = 128:   rainRect(6).Left = 256:   rainRect(7).Left = 384
    rainRect(4).Right = 128:  rainRect(5).Right = 256:  rainRect(6).Right = 384:  rainRect(7).Right = 512
    rainRect(4).Bottom = 256: rainRect(5).Bottom = 256: rainRect(6).Bottom = 256: rainRect(7).Bottom = 256
  
End Sub

Private Sub IWeatherEffect_Draw(DDex As Cls_DDEx, underRoof As Boolean)
'If bLluvia(UserMap) = 1 Then
        'If bRain Then
            'Figure out what frame to draw
            Dim y As Integer
            Dim x As Integer
            
            For y = 0 To 4
                For x = 0 To 4
                    Call DDex.DBGrafico(15168, y * 128, x * 128, rainRect(frameIndex))
                Next x
            Next y
       ' End If
   ' End If
    
End Sub

Private Sub IWeatherEffect_Reset()
    
End Sub

Private Sub IWeatherEffect_SoundEffect(underRoof As Boolean)
End Sub

Private Sub IWeatherEffect_Tick()
    If rainTicks < DirectX.TickCount - 50 Then
        frameIndex = frameIndex + 1
        If frameIndex > 7 Then frameIndex = 0
        rainTicks = DirectX.TickCount
    End If
End Sub
