Attribute VB_Name = "Mod_Weather"
Option Explicit

Public Enum WEATHER_EFFECTS
    Normal = 0
    RAIN
    Custom
    ENUM_SIZE 'Este tiene que ser siempre el ultimo
End Enum

Public Weathers(WEATHER_EFFECTS.ENUM_SIZE) As IWeatherEffect
Public currentWeather As IWeatherEffect

Public Sub InitWeather()
    Set Weathers(WEATHER_EFFECTS.Normal) = New Cls_WeatherNormal
    
    'Set Weathers(WEATHER_EFFECTS.RAIN) = New Cls_WeatherRain
    Set Weathers(WEATHER_EFFECTS.RAIN) = New Cls_WeatherStaticRain
    Call ResetWeather
End Sub
Public Sub SetWeather(effect As WEATHER_EFFECTS)
    Set currentWeather = Weathers(effect)
    Call currentWeather.Reset
End Sub

Public Sub ResetWeather()
    Call SetWeather(WEATHER_EFFECTS.Normal)
End Sub

