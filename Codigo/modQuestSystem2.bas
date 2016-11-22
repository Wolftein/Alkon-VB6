Attribute VB_Name = "modQuestSystem2"
#If NewQuest = 1 Then

Public Enum eQuestUpdateInfo
    ieNpCs
    ieCitizens
    iePks
    ieArmies
    ieChaos
    ieQuestTime
    ieStageTime
End Enum

Option Explicit


Public Sub LoadQuestData()
On Error GoTo ErrHandler
  
    Dim i As Integer
    Dim CantQuests As Integer
    Dim sMain As String
    Dim sPath As String
    Dim sMainQuest As String
    Dim iTemp As Integer
     ' Npcs.dat
    Dim clsQuests As clsIniManager
    Set clsQuests = New clsIniManager
    Dim lCounter As Integer
    Dim sTemp As String
    
    sPath = DatPath & "QUESTS.DAT"
    Call clsQuests.Initialize(sPath)
    CantQuests = CLng(Val(clsQuests.GetValue("INIT", "NumQuests")))
    If CantQuests = 0 Then
        Exit Sub
    End If
    ReDim QuestList(1 To CantQuests)
    
    For i = 1 To CantQuests
        sMainQuest = "QUEST" & i
        With QuestList(i)
            .Number = i
            .Nombre = clsQuests.GetValue(sMainQuest, "Name")
            .desc = clsQuests.GetValue(sMainQuest, "Desc")

            .NpcOrig = CLng(Val(clsQuests.GetValue(sMainQuest, "NpcOrig")))
            
            If .NpcOrig < UBound(NpcData) Then
                NpcData(.NpcOrig).NumQuests = NpcData(.NpcOrig).NumQuests + 1
            End If

            .RequiredLevelMin = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredLevelMin")))
            .RequiredLevelMax = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredLevelMax")))

            .RequiredStatus = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredStatus")))
            .RequiredRace = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredRace")))
            .RequiredClass = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredClass")))
            .RequiredGender = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredGender")))
            .RequiredFaction = CByte(Val(clsQuests.GetValue(sMainQuest, "RequiredFaction")))

            .ForbiddenRace = CByte(Val(clsQuests.GetValue(sMainQuest, "ForbiddenRace")))
            .ForbiddenClass = CByte(Val(clsQuests.GetValue(sMainQuest, "ForbiddenClass")))

            iTemp = CInt(Val(clsQuests.GetValue(sMainQuest, "RequiredQuest")))
            If iTemp <> 0 Then
                .RequiredQuest = clsQuests.GetValue("QUEST" & iTemp, "Nombre")
            End If

            iTemp = CInt(Val(clsQuests.GetValue(sMainQuest, "ForbiddenQuest")))
            If iTemp <> 0 Then
                .ForbiddenQuest = clsQuests.GetValue("QUEST" & iTemp, "Nombre")
            End If

            .Repeatable = CByte(Val(clsQuests.GetValue(sMainQuest, "Repeatable")))

            .Time = CLng(Val(clsQuests.GetValue(sMainQuest, "Time")))

            With .Rewards
                .RewardEXP = CLng(Val(clsQuests.GetValue(sMainQuest, "RewardEXP")))
                .RewardGLD = CLng(Val(clsQuests.GetValue(sMainQuest, "RewardGLD")))

                .RewardOBJs = CByte(Val(clsQuests.GetValue(sMainQuest, "RewardOBJs")))
                If .RewardOBJs <> 0 Then

                    ReDim .RewardOBJ(1 To .RewardOBJs)

                    For lCounter = 1 To .RewardOBJs
                        sTemp = clsQuests.GetValue(sMainQuest, "RewardOBJ" & lCounter)

                        .RewardOBJ(lCounter).ObjIndex = CInt(Val(ReadField(1, sTemp, 45)))
                        .RewardOBJ(lCounter).Amount = CInt(Val(ReadField(2, sTemp, 45)))
                    Next lCounter
                End If

                .RewardSkills = CByte(Val(clsQuests.GetValue(sMainQuest, "RewardSkills")))
                If .RewardSkills <> 0 Then

                    ReDim .RewardSkill(1 To .RewardSkills)
                    For lCounter = 1 To .RewardSkills
                        sTemp = clsQuests.GetValue(sMainQuest, "RewardSkill" & lCounter)

                        .RewardSkill(lCounter).skill = CByte(Val(ReadField(1, sTemp, 45)))
                        .RewardSkill(lCounter).Amount = CByte(Val(ReadField(2, sTemp, 45)))
                    Next lCounter
                End If

            End With
            
            ' Load stages
            Dim j As Integer
            Dim stageName As String
            .NumStages = CInt(Val(clsQuests.GetValue(sMainQuest, "NumStages")))
            
            If .NumStages > 0 Then
                ReDim .Stages(1 To .NumStages)
                
                For j = 1 To .NumStages
                    stageName = sMainQuest & "-S" & CStr(j)
                    
                    With .Stages(j)
                        .Name = ""
                        .desc = ""
                        .index = j
                        .NpcDest = CInt(Val(clsQuests.GetValue(stageName, "NpcDest")))
                        .Time.Amount = CInt(Val(clsQuests.GetValue(stageName, "Time")))

                        If .NpcDest < UBound(NpcData) Then
                            NpcData(.NpcDest).NumQuests = NpcData(.NpcDest).NumQuests + 1
                        End If

                        ' Object Requirements
                        .RequiredObjs = CInt(Val(clsQuests.GetValue(stageName, "RequiredOBJs")))
                        If .RequiredObjs > 0 Then
                            ReDim .RequiredObj(1 To .RequiredObjs)
                            'Dim lCounter As Integer
                            
                            For lCounter = 1 To .RequiredObjs
                                sTemp = clsQuests.GetValue(stageName, "RequiredOBJ" & lCounter)
        
                                .RequiredObj(lCounter).ObjIndex = CInt(Val(ReadField(1, sTemp, 45)))
                                .RequiredObj(lCounter).Amount = CInt(Val(ReadField(2, sTemp, 45)))
                            Next lCounter
                        End If
                        
                        ' NPC Requirements
                        .RequiredNpcs = CInt(Val(clsQuests.GetValue(stageName, "RequiredNpcs")))
                        If .RequiredNpcs > 0 Then
                            ReDim .RequiredNpc(1 To .RequiredNpcs)
                            'Dim lCounter As Integer
                            
                            For lCounter = 1 To .RequiredNpcs
                                sTemp = clsQuests.GetValue(stageName, "RequiredNPC" & lCounter)
        
                                .RequiredNpc(lCounter).index = CInt(Val(ReadField(1, sTemp, 45)))
                                .RequiredNpc(lCounter).cant = CInt(Val(ReadField(2, sTemp, 45)))
                            Next lCounter
                        End If
                        
                        
                        ' Rewards
                        .Rewards.RewardEXP = CLng(Val(clsQuests.GetValue(stageName, "RewardEXP")))
                        .Rewards.RewardGLD = CLng(Val(clsQuests.GetValue(stageName, "RewardGLD")))
                        
                        ' Object rewards
                        .Rewards.RewardOBJs = CInt(Val(clsQuests.GetValue(stageName, "RewardOBJs")))
                        If .Rewards.RewardOBJs > 0 Then
                            ReDim .Rewards.RewardOBJ(1 To .Rewards.RewardOBJs)
                            'Dim lCounter As Integer
                            
                            
                            For lCounter = 1 To .Rewards.RewardOBJs
                                sTemp = clsQuests.GetValue(stageName, "RewardOBJ" & lCounter)
        
                                .Rewards.RewardOBJ(lCounter).ObjIndex = CInt(Val(ReadField(1, sTemp, 45)))
                                .Rewards.RewardOBJ(lCounter).Amount = CInt(Val(ReadField(2, sTemp, 45)))
                            Next lCounter
                        End If
                        
                    End With
                    
                Next j
            End If

        End With

    Next i
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadQuestData de modQuestSystem2.bas")
End Sub

Public Function IsQuestNpcDestination(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Boolean
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Returns quest inventory slot if found given npcs index in any current quest stage.
'**************************************************************
On Error GoTo ErrHandler
  

    Dim QuestSlot As Long
    Dim QuestIndex As Integer
    Dim StageSlot As Integer
    
    With UserList(UserIndex).QuestStats
        QuestIndex = .Quest.QuestIndex
        
        If QuestIndex = 0 Then
            Exit Function
        End If
        
        StageSlot = .Quest.CurrentStage
        
        If QuestList(QuestIndex).NumStages < .Quest.CurrentStage Then
            StageSlot = QuestList(QuestIndex).NumStages
        End If
        
        ' Is the npcdest?
        If QuestList(QuestIndex).Stages(StageSlot).NpcDest = Npclist(NpcIndex).Numero Then
            IsQuestNpcDestination = True
            Exit Function
        End If
        
    End With

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsQuestNpcDestination de modQuestSystem2.bas")
End Function

#End If

