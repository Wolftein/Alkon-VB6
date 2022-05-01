Attribute VB_Name = "modQuests"
Public Const QUEST_OVERHEADICON As Integer = 25152

Public Function UserGuildHasQuest() As Boolean
On Error GoTo ErrHandler
    
  If UserGuild.CurrentQuest.Id = 0 Then
    UserGuildHasQuest = False
    Exit Function
  End If
  
  UserGuildHasQuest = True
Exit Function
ErrHandler:
     Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UserGuildHasQuest de modQuests.bas")
End Function

Public Function IsQuestNpc(ByVal NpcNumber As Integer) As Boolean
On Error GoTo ErrHandler
    
    Dim I As Integer
    
    If NpcNumber = 0 Then
        IsQuestNpc = False
        Exit Function
    End If
        
    If UserGuildHasQuest() Then
        If NpcNumber = UserGuild.CurrentQuest.CurrentStage.TalkNpc Then
            IsQuestNpc = True
            Exit Function
        End If
        
        If UserGuild.CurrentQuest.CurrentStage.ObjsCollectQuantity > 0 Then
            For I = 1 To UserGuild.CurrentQuest.CurrentStage.ObjsCollectQuantity
                If UserGuild.CurrentQuest.CurrentStage.ObjsCollect(I).NpcIndex = NpcNumber Then
                    IsQuestNpc = True
                    Exit Function
                End If
            Next I
        End If
    End If

    IsQuestNpc = False
Exit Function
ErrHandler:
     Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub IsQuestNpc de modQuests.bas")
End Function

Public Function GetPendingDescription() As String
On Error GoTo ErrHandler
    
    Dim Mensaje As String
    Dim I As Integer
    
    Mensaje = "Para finalizar la misión necesitas aún "
    
    If UserGuild.CurrentQuest.CurrentStage.StageIsCompleted Then
        GetPendingDescription = "Has completado todos los objetivos de esta misión."
        Exit Function
    End If
    
    With UserGuild.CurrentQuest.CurrentStage
    
        If .NpcsKillsQuantity > 0 Then
            For I = 1 To .NpcsKillsQuantity
                If .NpcKill(I).QuestQty > .NpcKill(I).CurrentQty Then
                    Mensaje = Mensaje & "matar " & _
                        (.NpcKill(I).QuestQty - .NpcKill(I).CurrentQty) & " " & _
                         .NpcKill(I).Name
                End If
            Next I
        End If
        
        If .ObjsCollectQuantity > 0 Then
            'WIP
        End If
    
    End With
    
    GetPendingDescription = Mensaje
    Exit Function
ErrHandler:
     Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetPendingDescription de modQuests.bas")
End Function
