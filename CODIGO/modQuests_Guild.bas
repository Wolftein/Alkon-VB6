Attribute VB_Name = "modQuests_Guild"
'Public Type tQuestObj
'    ObjIndex As Integer
'    Name As String
'    QuestQty As Long
'    CurrentQty As Long
'    NpcIndex As Integer
'End Type
'
'Public Type tQuestNpc
'    NpcIndex As Integer
'    Name As String
'    QuestQty As Integer
'    CurrentQty As Integer
'    desc As String
'End Type
'
'Public Type tQuestFrags
'    Army As Integer
'    Ciuda As Integer
'    Legion As Integer
'    Criminal As Integer
'    Neutral As Integer
'End Type
'
'Public Type tQuestReward
'    Gold As Long
'    Exp As Long
'    ObjQty As Integer
'    Objs() As tQuestObj
'End Type
'
'Public Type tQuestStage
'    StageIsCompleted As Boolean
'    ObjsCollectQuantity As Integer
'    ObjsCollect() As tQuestObj
'
'    NpcsKillsQuantity As Integer
'    NpcKill() As tQuestNpc
'
'    Rewards As tQuestReward
'    QuestFrags As tQuestFrags
'    CurrentFrags As tQuestFrags
'
'    StageNumber As Integer
'    TalkNpc As Integer
'
'End Type
'
'Public Type tQuest
'    Id          As Integer
'    Title       As String
'    Number      As Integer
'    Description As String
'    StagesQty As Byte
'    CurrentStage As tQuestStage
'    StartedDate As Date
'    Time As Integer
'End Type



' used
Public Function UserGuildHasQuest() As Boolean
On Error GoTo ErrHandler
    
  If PlayerData.Guild.Quest.Id = 0 Then
    UserGuildHasQuest = False
    Exit Function
  End If
  
  UserGuildHasQuest = True
Exit Function
ErrHandler:
     Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UserGuildHasQuest de modQuests.bas")
End Function

' Used
Public Function IsQuestNpc(ByVal NpcNumber As Integer) As Boolean
On Error GoTo ErrHandler
    
    Dim I As Integer
    
    If NpcNumber = 0 Then
        IsQuestNpc = False
        Exit Function
    End If
    
    If Not UserGuildHasQuest() Then
        IsQuestNpc = False
        Exit Function
    End If

    With GameMetadata.GuildQuests(PlayerData.Guild.Quest.Id).Stages(PlayerData.Guild.Quest.CurrentStage)
        If NpcNumber = .EndNpc.NpcIndex Then
            IsQuestNpc = True
            Exit Function
        End If
        
        If .ObjsCollectQuantity > 0 Then
            For I = 1 To .ObjsCollectQuantity
                If .ObjsCollect(I).NpcIndex = NpcNumber Then
                    IsQuestNpc = True
                    Exit Function
                End If
            Next I
        End If
    End With
    
    IsQuestNpc = False
Exit Function
ErrHandler:
     Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub IsQuestNpc de modQuests.bas")
End Function

