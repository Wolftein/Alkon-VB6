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

Private Type tQuestRequirementInfo
    Index As Integer
    Cant As Integer
End Type

Private Type tStage
    ' Stage info
    Index As Integer
    Name As String
    Desc As String
    
    ' Requirements
    RequiredObjs As Byte
    RequiredObj() As tQuestRequirementInfo
    
    RequiredNpcs As Byte
    RequiredNpc() As tQuestRequirementInfo
    
    RequiredPk As tQuestStat
    RequiredCitizens As tQuestStat
    RequiredArmys As tQuestStat
    RequiredChaos As tQuestStat
    
    Time As tQuestStat
    
    NpcDestIndex As Integer
    NpcDest As String
    NpcOrigIndex As Integer
    
    ' Recompensas
    Rewards As tQuestRewards
End Type


Private Type tQuest

    Number As Integer
    Nombre As String
    Desc As String
    
    NpcOrig As Long
    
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
    
    ' Stages
    NumStages As Integer
    Stages() As tStage
    
End Type

Public Type tQuestNPCs
    QuestsPresentAmount As Integer
    QuestsPresent() As Integer
End Type

Public QuestNPCList() As tQuestNPCs
Public QuestList() As tQuest
Public UserActiveQuest As Integer
Public UserActiveStage As Integer

Public Sub loadQuestNPCData2()
On Error GoTo ErrHandler
  
    Dim I As Integer
    Dim CantNPC As Integer
    Dim sMain As String
    Dim sPath As String

    ' Npcs.dat
    Dim clsQuestNPC As clsIniManager
    Set clsQuestNPC = New clsIniManager
    
    sPath = App.path & DAT_PATH & "NPCS.DAT"
    
    CantNPC = CLng(Val(clsQuestNPC.GetValue("INIT", "NumNPCs")))
    ReDim NPCList(1 To CantNPC)
    For I = 1 To CantNPC
        sMain = "NPC" & I
        NPCList(I).NpcNumber = I
        NPCList(I).Name = clsQuestNPC.GetValue("INIT", "NumNPCs")
        NPCList(I).IsQuestNPC = False
    Next I
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub loadQuestNPCData2 de modQuests.bas")
End Sub

Public Sub LoadQuestData()
On Error GoTo ErrHandler
  
    Dim I As Integer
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
    
    sPath = App.path & DAT_PATH & "QUESTS.DAT"
    Call clsQuests.Initialize(sPath)
    CantQuests = CLng(Val(clsQuests.GetValue("INIT", "NumQuests")))
    If CantQuests = 0 Then
        Exit Sub
    End If
    ReDim QuestList(1 To CantQuests)
    
    For I = 1 To CantQuests
        sMainQuest = "QUEST" & I
        With QuestList(I)
            .Number = I
            .Nombre = clsQuests.GetValue(sMainQuest, "Name")
            .Desc = clsQuests.GetValue(sMainQuest, "Desc")

            .NpcOrig = CLng(Val(clsQuests.GetValue(sMainQuest, "NpcOrig")))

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

                        .RewardSkill(lCounter).Skill = CByte(Val(ReadField(1, sTemp, 45)))
                        .RewardSkill(lCounter).Amount = CByte(Val(ReadField(2, sTemp, 45)))
                    Next lCounter
                End If

            End With
            
            ' Load stages
            Dim J As Integer
            Dim stageName As String
            .NumStages = CInt(Val(clsQuests.GetValue(sMainQuest, "NumStages")))
            
            If .NumStages > 0 Then
                ReDim .Stages(1 To .NumStages)
                
                For J = 1 To .NumStages
                    stageName = sMainQuest & "-S" & CStr(J)
                    
                    With .Stages(J)
                        .Index = J
                        .Name = clsQuests.GetValue(stageName, "Name")
                        .Desc = clsQuests.GetValue(stageName, "Desc")
                        .NpcDest = CInt(Val(clsQuests.GetValue(stageName, "NpcDest")))
                        .Time.Amount = CInt(Val(clsQuests.GetValue(stageName, "Time")))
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
                        
                        ' NPC Requirements
                        .RequiredNpcs = CInt(Val(clsQuests.GetValue(stageName, "RequiredNpcs")))
                        If .RequiredNpcs > 0 Then
                            ReDim .RequiredNpc(1 To .RequiredNpcs)
                            'Dim lCounter As Integer
                            
                            For lCounter = 1 To .RequiredNpcs
                                sTemp = clsQuests.GetValue(stageName, "RequiredNPC" & lCounter)
        
                                .RequiredNpc(lCounter).Index = CInt(Val(ReadField(1, sTemp, 45)))
                                .RequiredNpc(lCounter).Cant = CInt(Val(ReadField(2, sTemp, 45)))
                            Next lCounter
                        End If
                        
                        ' Object Requirements
                        .RequiredObjs = CInt(Val(clsQuests.GetValue(stageName, "RequiredOBJs")))
                        If .RequiredObjs > 0 Then
                            ReDim .RequiredObj(1 To .RequiredObjs)
                            'Dim lCounter As Integer
                            For lCounter = 1 To .RequiredObjs
                                sTemp = clsQuests.GetValue(stageName, "RequiredOBJ" & lCounter)
        
                                .RequiredObj(lCounter).Index = CInt(Val(ReadField(1, sTemp, 45)))
                                .RequiredObj(lCounter).Cant = CInt(Val(ReadField(2, sTemp, 45)))
                            Next lCounter
                        End If
                        
                    End With
                    
                Next J
            End If

        End With

    Next I
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadQuestData de modQuests.bas")
End Sub

Public Function IsQuestDone(ByVal QuestNumber As Integer) As Boolean
On Error GoTo ErrHandler
  
    Dim I As Integer
    IsQuestDone = False
    
    For I = 1 To UBound(UserCompletedQuests)
        If UserCompletedQuests(I) = QuestNumber Then
            IsQuestDone = True
        End If
    Next I
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IsQuestDone de modQuests.bas")
End Function

Public Function CanTakeQuest(ByVal QuestNumber As Integer) As Boolean
On Error GoTo ErrHandler
  
    CanTakeQuest = True
    
    With modQuests.QuestList(QuestNumber)
            
        If charlist(MapData(frmMain.tx, frmMain.tY).CharIndex).NpcNumber <> .NpcOrig Then
            CanTakeQuest = False
        End If
        
        If UserLvl < .RequiredLevelMin And UserLvl > .RequiredLevelMax Then
            CanTakeQuest = False
        End If
        
        If .RequiredClass <> 0 And UserClase <> .RequiredClass Then
            CanTakeQuest = False
        End If
        
        If .RequiredGender <> 0 And .RequiredGender <> UserSexo Then
            CanTakeQuest = False
        End If
        
        If .RequiredRace <> 0 And .RequiredRace <> UserRaza Then
            CanTakeQuest = False
        End If
        
        'If .RequiredStatus <> 0 And .RequiredStatus <> IIf(UserIsCriminal, 2, 1) Then
        '    CanTakeQuest = False
        'End If
        
        'If .RequiredQuest <> 0 And Not IsQuestDone(QuestNumber) Then
        '    CanTakeQuest = False
        'End If
    
    End With
    
    Debug.Print "CanTakeQuest " & CStr(QuestNumber) & ": " & CStr(CanTakeQuest)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanTakeQuest de modQuests.bas")
End Function


Function UserIsCriminal() As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim l As Long
    
    With UserReputacion
        l = (-.AsesinoRep) + _
            (-.BandidoRep) + _
            .BurguesRep + _
            (-.LadronesRep) + _
            .NobleRep + _
            .PlebeRep
        l = l / 6
        UserIsCriminal = (l < 0)
    End With

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function UserIsCriminal de modQuests.bas")
End Function

Public Sub loadQuestNPCData()
On Error GoTo ErrHandler
  
    Dim sPath As String
    Dim iCantNpcs As Long
    Dim I As Long
    
    sPath = App.path & DAT_PATH & "NPCs.DAT"
    Call clsNpcs.Initialize(sPath)
    iCantNpcs = CLng(Val(clsQuests.GetValue("INIT", "NumQuests")))
        
    ' Load NPCs
    If iCantNpcs > 0 Then
        ReDim QuestNPCList(1 To iCantNpcs)
    End If
    
    ' Fill the NPCs with quests
    For I = 1 To UBound(QuestList)
        'if (QuestList(I).NpcOrig
    Next I
        
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub loadQuestNPCData de modQuests.bas")
End Sub


Public Sub ClearQuestSlot(ByVal slot As Byte)
'***************************************************
'Autor: ZaMa
'Last modified: 26/01/2011 by ZaMa
'Cleans the whole quest slot.
'***************************************************
    'With QuestList(slot)
        '.Index = 0
        '.Name = vbNullString
        '.Desc = vbNullString
        '.NumStages = 0
        '.Time.Amount = 0
        '.Time.Obtained = 0
        'Erase .Stages
    'End With
  
End Sub

#End If
