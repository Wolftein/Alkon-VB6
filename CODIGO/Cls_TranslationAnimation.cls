VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_TranslationAnimation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IAnimation

Private colorAnimation As Cls_DDEXColorAnimation
Private XStep As Single
Private YStep As Single
Private startPosition As Position
Private currentPosition As Position
Private endPosition As Position
Private grh As grh
Private grhIndex As Integer
Private duration As Integer
Private startColor As tDDEXRGBA
Private endColor As tDDEXRGBA
Private startTicks As Long
Private complete As Boolean
Private center As Boolean
Friend Sub Init(ByVal grhIndex_ As Integer, startPosition_ As Position, endPosition_ As Position, _
 ByVal duration_ As Integer, startColor_ As tDDEXRGBA, endColor_ As tDDEXRGBA, Optional center_ As Boolean = False)
    
    grhIndex = grhIndex_
    startPosition = startPosition_
    endPosition = endPosition_
    duration = duration_
    startColor = startColor_
    endColor = endColor_

    XStep = Abs(startPosition.x - endPosition.x) / duration
    
    YStep = Abs(startPosition.y - endPosition.y) / duration
    
    If startPosition.x > endPosition.x Then
        XStep = -XStep
    End If
    
    If startPosition.y > endPosition.y Then
        YStep = -YStep
    End If
    
    currentPosition = startPosition
    
    Mod_TileEngine.InitGrh grh, grhIndex
    complete = False
    center = center_
    colorAnimation.Init startColor, endColor, duration, False
End Sub


Private Sub Class_Initialize()
    Set colorAnimation = New Cls_DDEXColorAnimation
End Sub

Private Sub IAnimation_Draw(ByVal x As Integer, ByVal y As Integer)
    Mod_TileEngine.DrawGrh grh, x + currentPosition.x, y + currentPosition.y, center, 1, colorAnimation.GetColor()
End Sub

Private Property Get IAnimation_IsComplete() As Boolean
    IAnimation_IsComplete = complete
End Property

Private Sub IAnimation_Start(ByVal ticks As Long)
    startTicks = ticks
    colorAnimation.StartWithTicks ticks
    
End Sub

Private Sub IAnimation_Tick(ByVal ticks As Long)
    Dim steps As Single
    
    colorAnimation.TickWithTicks ticks
    
    If ticks >= (startTicks + duration) Then
        currentPosition = endPosition
        complete = True
    Else
        steps = ticks - startTicks
        currentPosition.x = startPosition.x + (XStep * steps)
        currentPosition.y = startPosition.y + (YStep * steps)
    End If
End Sub
