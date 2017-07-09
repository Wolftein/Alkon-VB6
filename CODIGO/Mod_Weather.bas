Attribute VB_Name = "Mod_Weather"
Option Explicit

Public Enum WEATHER_EFFECTS
    Normal = 0
    RAIN
    RAIN_WITH_THUNDERS
    SNOW
    Custom
    ENUM_SIZE 'Este tiene que ser siempre el ultimo
End Enum

Public Weathers(WEATHER_EFFECTS.ENUM_SIZE) As IWeatherEffect
Public currentWeather As IWeatherEffect

Private useStaticRain As Boolean
Private Const useStaticRainKey As String = "UseStaticRain"
Private Const WeatherConfigKey As String = "Weather"

Public Sub WeatherReadConfig(ByRef config As clsIniManager)
On Error GoTo ErrHandler
  
    useStaticRain = True
    useStaticRain = CBool(config.GetValue(WeatherConfigKey, useStaticRainKey))
    
Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WeatherReadConfig de Mod_Weather.bas")
End Sub

Public Sub InitWeather()
    Set Weathers(WEATHER_EFFECTS.Normal) = New Cls_WeatherNormal
    
    If useStaticRain Then
        Set Weathers(WEATHER_EFFECTS.RAIN) = New Cls_WeatherStaticRain
    Else
        Set Weathers(WEATHER_EFFECTS.RAIN) = New Cls_WeatherRain
    End If
    
    Set Weathers(WEATHER_EFFECTS.RAIN_WITH_THUNDERS) = New Cls_WeatherRainWithThunders
    Set Weathers(WEATHER_EFFECTS.SNOW) = New Cls_WeatherSnow
    
    Call ResetWeather
End Sub
Public Sub SetWeather(effect As WEATHER_EFFECTS)
    Set currentWeather = Weathers(effect)
    Call currentWeather.Reset
End Sub

Public Sub ResetWeather()
    Call SetWeather(WEATHER_EFFECTS.Normal)
End Sub

