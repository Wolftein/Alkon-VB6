Attribute VB_Name = "modQuest"
#If NewQuest = 0 Then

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

Private Type tUserQuest
    ' Quest info
    Index As Integer
    Name As String
    Desc As String
    Time As tQuestStat
    
    ' Stages
    NumStages As Integer
    Stages() As tStage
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

Public NumNpcQuests As Long



Public Const MAX_USER_QUESTS As Integer = 5

Private Type tQuestStat
    Amount As Long
    Obtained As Long
End Type

Private Type tRequirementInfo
    Index As Integer
    Name As String
    Stat As tQuestStat
End Type



Public QuestList(1 To MAX_USER_QUESTS) As tUserQuest



'NPCs DAT. This is mostly used for in quest system. TODO: Nightw
Public Type tNPCQuestData
    NpcNumber As Integer
    NpcName As String
    Quest As tQuest
End Type

'Public NpcList() As tNPCData


Public Enum eQuestUpdateInfo
    ieNpCs
    ieCitizens
    iePks
    ieArmies
    ieChaos
    ieQuestTime
    ieStageTime
End Enum

Public Sub ClearQuestSlot(ByVal Slot As Byte)
'***************************************************
'Autor: ZaMa
'Last modified: 26/01/2011 by ZaMa
'Cleans the whole quest slot.
'***************************************************
On Error GoTo ErrHandler
  
    With QuestList(Slot)
        .Index = 0
        .Name = vbNullString
        .Desc = vbNullString
        .NumStages = 0
        .Time.Amount = 0
        .Time.Obtained = 0
        Erase .Stages
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub ClearQuestSlot de modQuest.bas")
End Sub

Public Sub UpdateStagesObjProgress(ByVal ObjIndex As Integer, ByRef ObjName As String, ByVal NormalItem As Boolean)
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Checks all active quests and update the obtained amount of required items in all inventories.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Amount As Long
    Dim QuestSlot As Long
    Dim ItemCOunter As Long
    
    If NormalItem Then
        Amount = ObjInventoryAmount(ObjIndex)
    Else
        Amount = ObjQuestInventoryAmount(ObjIndex)
    End If
    
    ' Search in all available quest
    For QuestSlot = 1 To MAX_USER_QUESTS
        With QuestList(QuestSlot)
            If .NumStages <> 0 Then
                With .Stages(.NumStages)
                    If .RequiredObjs <> 0 Then
                        For ItemCOunter = 1 To .RequiredObjs
                            If .RequiredObj(ItemCOunter).Name = ObjName Then
                                .RequiredObj(ItemCOunter).Stat.Obtained = Amount
                                
                                If MirandoPanelQuest Then
                                    Call frmQuests.CheckUpdateNeeded(QuestSlot)
                                End If
                            End If
                        Next ItemCOunter
                    End If
                End With
            End If
        End With
    Next QuestSlot
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateStagesObjProgress de modQuest.bas")
End Sub

Private Function ObjInventoryAmount(ByVal ObjIndex As Integer) As Long
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Returns then amount of given item in normal inventory.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Long
    Dim Amount As Long
    
    With Inventario
        For Slot = 1 To MAX_INVENTORY_SLOTS
            If .ObjIndex(Slot) = ObjIndex Then
                Amount = Amount + .Amount(Slot)
            End If
        Next Slot
    End With
    
    ObjInventoryAmount = Amount
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ObjInventoryAmount de modQuest.bas")
End Function

Private Function ObjQuestInventoryAmount(ByVal ObjIndex As Integer) As Long
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Returns then amount of given item in quest inventory.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Long
    Dim Amount As Long
    
    With InvQuest
        For Slot = 1 To MAX_QUESTINVENTORY_SLOTS
            If .ObjIndex(Slot) = ObjIndex Then
                Amount = Amount + .Amount(Slot)
            End If
        Next Slot
    End With
    
    ObjQuestInventoryAmount = Amount

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ObjQuestInventoryAmount de modQuest.bas")
End Function




#End If
