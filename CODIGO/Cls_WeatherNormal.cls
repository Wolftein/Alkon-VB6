VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_WeatherNormal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IWeatherEffect

Private Sub IWeatherEffect_Draw(DDex As Cls_DDEx, underRoof As Boolean)
End Sub

Private Sub IWeatherEffect_Reset()
End Sub

Private Sub IWeatherEffect_SoundEffect(underRoof As Boolean)
End Sub

Private Sub IWeatherEffect_Tick()
End Sub
