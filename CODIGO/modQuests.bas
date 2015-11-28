Attribute VB_Name = "modQuests"
#If NewQuest = 1 Then

Option Explicit

Public Type tQuestSkills
    Skill As Byte
    Amount As Byte
End Type

Public Type tQuestRewards
    RewardGLD As Long
    RewardEXP As Long
    
    RewardSkills As Byte
    RewardSkill() As tQuestSkills
    
    RewardOBJs As Byte
    RewardOBJ() As Obj
End Type

Private Type tQuestStat
    Amount As Long
    Obtained As Long
End Type

Private Type tRequirementInfo
    Index As Integer
    Name As String
    Stat As tQuestStat
End Type

Private Type tStage
    ' Stage info
    Index As Integer
    Name As String
    Desc As String
    
    ' Requirements
    RequiredObjs As Byte
    RequiredObj() As tRequirementInfo
    
    RequiredNpcs As Byte
    RequiredNpc() As tRequirementInfo
    
    RequiredPk As tQuestStat
    RequiredCitizens As tQuestStat
    RequiredArmys As tQuestStat
    RequiredChaos As tQuestStat
    
    Time As tQuestStat
    
    NpcDestIndex As Integer
    NpcDest As String
End Type


Private Type tQuest

    Number As Integer
    Nombre As String
    Desc As String
    
    ' Requisitos
    RequiredLevelMin As Byte
    RequiredLevelMax As Byte
    RequiredStatus As Byte
    RequiredQuest As String
    RequiredRace As Byte
    RequiredClass As Byte
    RequiredGender As Byte
    RequiredFaction As Byte

    ' Limitaciones
    ForbiddenQuest As String
    ForbiddenRace As Byte
    ForbiddenClass As Byte

    Time As Long
    Repeatable As Byte
    
    ' Recompensas
    Rewards As tQuestRewards
    
    Stages() As tStage
End Type

Public Type tQuestNPCs
    NpcNumber As Integer
    Name As String
    IsQuestNPC As Boolean
End Type


Public NPCList() As tQuestNPCs
Public QuestList() As tQuest

Public Sub LoadQuestNPCData()
    Dim i As Integer
    Dim CantNPC As Integer
    Dim sMain As String
    Dim sPath As String

    ' Npcs.dat
    Dim clsQuestNPC As clsIniManager
    Set clsQuestNPC = New clsIniManager
    
    sPath = App.path & DAT_PATH & "NPCS.DAT"
    
    CantNPC = CLng(Val(clsQuestNPC.GetValue("INIT", "NumNPCs")))
    ReDim NPCList(1 To CantNPC)
    For i = 1 To CantNPC
        sMain = "NPC" & i
        NPCList(i).NpcNumber = i
        NPCList(i).Name = clsQuestNPC.GetValue("INIT", "NumNPCs")
        NPCList(i).IsQuestNPC = False
    Next i
    
End Sub

Public Sub LoadQuestData()
    Dim i As Integer
    Dim CantQuests As Integer
    Dim sMain As String
    Dim sPath As String
    Dim sMainQuest As String
     ' Npcs.dat
    Dim clsQuests As clsIniManager
    Set clsQuests = New clsIniManager
    
    sPath = App.path & DAT_PATH & "QUESTS.DAT"
    CantQuests = CLng(Val(clsQuests.GetValue("INIT", "NumQuests")))
    
    ReDim QuestList(1 To CantQuests)
    
    For i = 1 To CantQuests
        sMainQuest = "QUEST" & i
        'With NpcQuestList(i)
'            .Number = QuestIndex
'            .Nombre = clsQuests.GetValue(sMainQuest, "Name")
'            .Desc = clsQuests.GetValue(sMainQuest, "Desc")
'
'            .RequiredLevelMin = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredLevelMin")))
'            .RequiredLevelMax = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredLevelMax")))
'
'            .RequiredStatus = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredStatus")))
'            .RequiredRace = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredRace")))
'            .RequiredClass = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredClass")))
'            .RequiredGender = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredGender")))
'            .RequiredFaction = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredFaction")))
'
'            .ForbiddenRace = CByte(Val(clsQuests.GetValue(sMainQuest, "ForbiddenRace")))
'            .ForbiddenClass = CByte(Val(clsQuests.GetValue(sMainQuest, "ForbiddenClass")))
'
'            iTemp = CInt(Val(clsQuests.GetValue(sMainQuest, "RequiredQuest")))
'            If iTemp <> 0 Then
'                .RequiredQuest = clsQuests.GetValue("QUEST" & iTemp, "Nombre")
'            End If
'
'            iTemp = CInt(Val(clsQuests.GetValue(sMainQuest, "ForbiddenQuest")))
'            If iTemp <> 0 Then
'                .ForbiddenQuest = clsQuests.GetValue("QUEST" & iTemp, "Nombre")
'            End If
'
'            .Repeatable = CByte(Val(clsQuests.GetValue(sMainQuest, "Repeatable")))
'
'            .Time = CLng(Val(clsQuests.GetValue(sMainQuest, "Time")))
'
'            With .Rewards
'                .RewardEXP = CLng(Val(clsQuests.GetValue(sMainQuest, "RewardEXP")))
'                .RewardGLD = CLng(Val(clsQuests.GetValue(sMainQuest, "RewardGLD")))
'
'                .RewardOBJs = CByte(Val(clsQuests.GetValue(sMainQuest, "RewardOBJs")))
'                If .RewardOBJs <> 0 Then
'
'                    ReDim .RewardOBJ(1 To .RewardOBJs)
'                    For lCounter = 1 To .RewardOBJs
'                        sTemp = clsQuests.GetValue(sMainQuest, "RewardOBJ" & lCounter)
'
'                        .RewardOBJ(lCounter).ObjIndex = CInt(Val(ReadField(1, sTemp, 45)))
'                        .RewardOBJ(lCounter).Amount = CInt(Val(ReadField(2, sTemp, 45)))
'                    Next lCounter
'                End If
'
'                .RewardSkills = CByte(Val(clsQuests.GetValue(sMainQuest, "RewardSkills")))
'                If .RewardSkills <> 0 Then
'
'                    ReDim .RewardSkill(1 To .RewardSkills)
'                    For lCounter = 1 To .RewardSkills
'                        sTemp = clsQuests.GetValue(sMainQuest, "RewardSkill" & lCounter)
'
'                        .RewardSkill(lCounter).Skill = CByte(Val(ReadField(1, sTemp, 45)))
'                        .RewardSkill(lCounter).Amount = CByte(Val(ReadField(2, sTemp, 45)))
'                    Next lCounter
'                End If
'
'            End With
'        End With

    Next i
    
End Sub


Private Function IsQuestNPC() As Boolean
    

End Function

#End If
