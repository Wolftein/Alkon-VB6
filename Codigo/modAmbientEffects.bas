Attribute VB_Name = "modAmbientEffects"
Option Explicit


Public Sub LoadLightTransitions()
On Error GoTo ErrHandler:

    Dim strFileName As String
    Dim tmpColor() As String
    Dim I As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    Call Leer.Initialize(DatPath & "LightTransitions.dat")
    
    ' Load default transition
    tmpColor = Split(Leer.GetValue("INIT", "DefaultTransitionRGB"), ",")
    
    With CurrentLightTransition
        .TransitionRGB.Red = tmpColor(0)
        .TransitionRGB.Green = tmpColor(1)
        .TransitionRGB.Blue = tmpColor(2)
        .transitionStarted = True
        .duration = 100
    End With
    
    DefaultLight = CurrentLightTransition
    
    'DefaultLight = CurrentLightTransition
    
    ' Load the list of defined transitions
    LightTransitionsCount = Val(Leer.GetValue("INIT", "Transitions"))
    If LightTransitionsCount > 0 Then
        ReDim LightTransitions(1 To LightTransitionsCount)
        
        For I = 1 To LightTransitionsCount
            With LightTransitions(I)
                tmpColor = Split(Leer.GetValue("Transition" & I, "TransitionRGB"), ",")
                .TransitionRGB.Red = tmpColor(0)
                .TransitionRGB.Green = tmpColor(1)
                .TransitionRGB.Blue = tmpColor(2)
                
                .StartHour = Val(Leer.GetValue("Transition" & I, "StartHour"))
                .duration = Val(Leer.GetValue("Transition" & I, "Duration"))
            End With
        Next I
    
    End If
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error en LoadLightTransitions: " & Err.Number & ": " & Err.Description)
End Sub

Public Sub DoLightTransitions()
On Error GoTo ErrHandler:

    Dim I As Integer
    Dim currentHour As Integer
    Dim transitionFound As Boolean
    transitionFound = False
    Dim selectedIntermediateTransition As Integer
    
    For I = 1 To LightTransitionsCount
        currentHour = Hour(Now)
        
        With LightTransitions(I)
            If currentHour >= .StartHour Then
                selectedIntermediateTransition = I
            End If
        
            ' If we reached the time and the transition hasn't started yet
            If currentHour = .StartHour Then
                If Not .transitionStarted Then
                    Call CleanStartedLights
                    .transitionStarted = True
                    CurrentLightTransition = LightTransitions(I)
                    transitionFound = True
                    Call SendTransitionToUsers(LightTransitions(I))
                    Exit For
                End If
            End If
        End With
    Next I
    
    If Not transitionFound Then
        If Not LightTransitions(selectedIntermediateTransition).transitionStarted Then
            Call CleanStartedLights
            CurrentLightTransition = LightTransitions(selectedIntermediateTransition)
            LightTransitions(selectedIntermediateTransition).transitionStarted = True
            Call SendTransitionToUsers(LightTransitions(selectedIntermediateTransition))
        End If
    End If

    Exit Sub
    
ErrHandler:
    Call LogError("Error en DoLightTransitions: " & Err.Number & ": " & Err.Description)
End Sub

Public Sub CleanStartedLights()
On Error GoTo ErrHandler
  
    Dim I As Integer
    For I = 1 To LightTransitionsCount
        LightTransitions(I).transitionStarted = False
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CleanStartedLights de modAmbientEffects.bas")
End Sub


Public Sub SendCurrentLightToUser(ByRef transition As tLightTransition, ByVal UserIndex As Integer)
   ' Only send the daylight effect if the user is not in a dungeon.
    ' Dungeons will have a different illumination not controlled by the ambient system.
On Error GoTo ErrHandler
  
    
    'TODO: Get the correct way to retrieve the CURRENT (login transition) transition
    If MapInfo(UserList(UserIndex).Pos.Map).Zona <> zone_dungeon Then
        Call WriteStartLightTransition(UserIndex, transition, transition.duration)
        'Call WriteConsoleMsg(UserIndex, "Cambio de luz", FONTTYPE_CONSE)
        'Call FlushBuffer(UserIndex)
    Else
        Call WriteStartLightTransition(UserIndex, DefaultLight, DefaultLight.duration)
       'Call WriteConsoleMsg(UserIndex, "Cambio de luz", FONTTYPE_CONSE)
        'Call FlushBuffer(UserIndex)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendCurrentLightToUser de modAmbientEffects.bas")
End Sub



Public Sub SendTransitionToUsers(ByRef transition As tLightTransition)

On Error GoTo ErrHandler:
    
    Dim I As Integer
    
    Dim startFromTick As Long
    Dim currMs As Long
    currMs = GetMillisecondsFromCurrentHour()

    ' We should start the transition based on the amount of time elapsed from the start hour
    ' Otherwhise, set the transition to start from the end.
    If currMs < transition.duration Then
        startFromTick = currMs
    Else
        startFromTick = transition.duration
    End If
    
    For I = 1 To LastUser
        ' Only send the daylight effect if the user is not in a dungeon.
        ' Dungeons will have a different illumination not controlled by the ambient system.
        If UserList(I).flags.UserLogged Then
            If MapInfo(UserList(I).Pos.Map).Zona <> zone_dungeon Then

                Call WriteStartLightTransition(I, transition, startFromTick)
                'Call WriteConsoleMsg(I, "Cambio de luz", FONTTYPE_CONSE)
                'Call FlushBuffer(I)
            End If
        End If

    Next I

    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendTransitionToUsers: " & Err.Number & ": " & Err.Description)
End Sub
