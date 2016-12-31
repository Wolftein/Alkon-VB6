Attribute VB_Name = "modQuestSystem"
'This program is free software; you can redistribute it and/or modify
'it under the terms of the Affero General Public License;
'either version 1 of the License, or any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'Affero General Public License for more details.
'
'You should have received a copy of the Affero General Public License
'along with this program; if not, you can find it at http://www.affero.org/oagpl.html
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
Option Explicit

'Constantes de las quests
'Máxima cantidad de quests que puede tener un usuario al mismo tiempo.
Public Const MAX_USER_QUESTS As Byte = 5
Public Const MAX_QUEST_NPC_KILLS As Byte = 5

'Public Function HasQuest(ByVal UserIndex As Integer, ByVal QuestNumber As Integer) As Byte
''***************************************************
'Autor: Amraphen
'Last modified: 27/01/2010 by Amraphen
'Devuelve el slot de UserQuests en que tiene la quest QuestNumber. En caso contrario devuelve 0.
'***************************************************
'
'    Dim QuestCounter As Long''

'    For QuestCounter = 1 To MAX_USER_QUESTS
'        If UserList(UserIndex).QuestStats.Quests(QuestCounter).QuestIndex = QuestNumber Then
'            HasQuest = QuestCounter
'            Exit Function
'        End If
'    Next QuestCounter
'
'End Function

'Public Function FreeQuestSlot(ByVal UserIndex As Integer) As Byte
''***************************************************
''Autor: Amraphen
''Last modified: 27/01/2010 by Amraphen
''Devuelve el próximo slot de quest libre.
''***************************************************
'
'    Dim QuestCounter As Long
'
'    For QuestCounter = 1 To MAX_USER_QUESTS
'        If UserList(UserIndex).QuestStats.Quest.QuestIndex = 0 Then
'            FreeQuestSlot = QuestCounter
'            Exit Function
'        End If
'    Next QuestCounter
'
'End Function

Public Function FinishStage(ByVal UserIndex As Integer, ByVal StageNumber As Integer, _
    ByVal QuestSlot As Byte, ByRef sMotive As String) As Boolean
'***************************************************
'Autor: Amraphen
'Last modified: 31/05/2015 by D'Artagnan
'Maneja el evento de terminar una etapa.
'20/01/2011: ZaMa - Now quest items are taken and put into quest invent, and normal ones into user inv.
'20/01/2011: ZaMa - Now checks available space in both inventories.
'25/01/2011: ZaMa - Added frags validations.
'26/04/2012: Lex - Si está muerto no puede finalizar el stage.
'31/05/2015: D'Artagnan - Added the spell reward type.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Counter As Long
    Dim NpcIndex As Integer
    Dim ObjIndex As Integer
    Dim RequiredObjs As Byte
    
    NpcIndex = UserList(UserIndex).flags.TargetNPC
    
    If UserList(UserIndex).flags.Muerto = 1 Then
        Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!!", FontTypeNames.FONTTYPE_INFO)
        Exit Function
    End If
    
    'Comprueba que no se haya pasado del tiempo límite
    Call AddQuestTime(UserIndex, QuestSlot)
    If UserList(UserIndex).QuestStats.Quest.QuestIndex = 0 Then Exit Function
        
    With QuestList(UserList(UserIndex).QuestStats.Quest.QuestIndex).Stages(StageNumber)
        'Comprobamos que tenga los objetos.
        RequiredObjs = .RequiredObjs
        If RequiredObjs <> 0 Then
            For Counter = 1 To RequiredObjs
                If Not TieneObjetosQuest(UserIndex, .RequiredObj(Counter).ObjIndex, .RequiredObj(Counter).Amount) Then
                    sMotive = "No has conseguido todos los objetos pedidos."
                    Exit Function
                End If
            Next Counter
        End If
        
        'Comprobamos que haya matado todas las criaturas.
        If .RequiredNpcs <> 0 Then
            For Counter = 1 To .RequiredNpcs
                If .RequiredNpc(Counter).cant > UserList(UserIndex).QuestStats.Quest.NPCsKilled(Counter) Then
                    sMotive = "No has matado todas las criaturas pedidos."
                    Exit Function
                End If
            Next Counter
        End If
        
        Dim Frags As tFrags
        Frags = UserList(UserIndex).QuestStats.Quest.Frags
        
        ' Required Citizens
        If .RequiredCitizens.Amount < Frags.NumCitizens Then
            sMotive = "No has eliminado todos las ciudadanos pedidos."
            Exit Function
        End If
        
        ' Required Pks
        If .RequiredPk.Amount < Frags.NumPks Then
            sMotive = "No has eliminado todos los criminales pedidos."
            Exit Function
        End If
        
        ' Required Citizens
        If .RequiredArmys.Amount < Frags.NumArmies Then
            sMotive = "No has eliminado todos los armadas pedidos."
            Exit Function
        End If
        
        ' Required Citizens
        If .RequiredChaos.Amount < Frags.NumChaos Then
            sMotive = "No has eliminado todos los legionarios pedidos."
            Exit Function
        End If
        
        ' Check available space (in both inventories).
        If .Rewards.RewardOBJs <> 0 Then
            Dim NumQuestItems As Long
            Dim NumItems As Long
        
            For Counter = 1 To .Rewards.RewardOBJs
                ObjIndex = .Rewards.RewardOBJ(Counter).ObjIndex
                If ObjData(ObjIndex).ItemQuest = 1 Then
                    NumQuestItems = NumQuestItems + 1
                Else
                    NumItems = NumItems + 1
                End If
            Next Counter
        
            ' Normal inventory
            If NumItems <> 0 Then
                If FreeInventorySlots(UserIndex) < NumItems Then
                    sMotive = "No tienes suficiente espacio en el inventario para recibir la recompensa!"
                    Exit Function
                End If
            End If
            ' Quest inventory
            If NumQuestItems <> 0 Then
                If FreeQuestInventorySlots(UserIndex) < NumQuestItems Then
                    sMotive = "No tienes suficiente espacio en el inventario de quest para recibir la recompensa!"
                    Exit Function
                End If
            End If
        End If
       
        'If .Rewards.RewardSpells > 0 Then
        '    For Counter = 1 To .Rewards.RewardSpells
        '        If AddSpellByIndex(UserIndex, .Rewards.RewardSpell(Counter)) Then
        '            Call WriteConsoleMsg(UserIndex, "¡Has obtenido un hechizo como recompensa!", _
        '                                 FontTypeNames.FONTTYPE_INFO)
        '        End If
        '    Next Counter
        'End If
   
        'Si la etapa pedía objetos, se los saca al personaje.
        If RequiredObjs <> 0 Then
            For Counter = 1 To RequiredObjs
                ObjIndex = .RequiredObj(Counter).ObjIndex
        
                If ObjData(ObjIndex).ItemQuest = 1 Then
                    Call QuitarObjetosQuest(UserIndex, ObjIndex, .RequiredObj(Counter).Amount)
                Else
                    Call QuitarObjetos(ObjIndex, .RequiredObj(Counter).Amount, UserIndex)
                End If
            Next Counter
        End If
        
        'Se entrega la experiencia.
        With .Rewards
            If .RewardEXP <> 0 Then
                UserList(UserIndex).Stats.Exp = UserList(UserIndex).Stats.Exp + .RewardEXP
                Call WriteConsoleMsg(UserIndex, "Has ganado " & .RewardEXP & " puntos de experiencia como recompensa.", FontTypeNames.FONTTYPE_INFO)
                'Actualizamos el personaje
                Call CheckUserLevel(UserIndex)
            End If
            
            'Se entrega el oro.
            If .RewardGLD <> 0 Then
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + .RewardGLD
                Call WriteConsoleMsg(UserIndex, "Has ganado " & .RewardGLD & " monedas de oro como recompensa.", FontTypeNames.FONTTYPE_INFO)
                Call WriteUpdateGold(UserIndex)
            End If
            
            'Se asignan los skills
            If .RewardSkills <> 0 Then
                Dim skill As Byte
                Dim Points As Integer
                For Counter = 1 To .RewardSkills
                
                    skill = .RewardSkill(Counter).skill
                    Points = .RewardSkill(Counter).Amount
                    
                    If skill <> 0 Then
                        With UserList(UserIndex).Stats
                            Call AddNaturalSkills(UserIndex, skill, Points)
                            Call CheckEluSkill(UserIndex, skill, True)
                        End With
                        
                        Call WriteConsoleMsg(UserIndex, "Has adquirido " & Points & " puntos en el skill " & _
                            SkillsNames(skill) & ".", FontTypeNames.FONTTYPE_INFO)
                        
                    End If
                Next Counter
            End If
            
            'Si hay recompensa de objetos, se entregan.
            If .RewardOBJs <> 0 Then
                For Counter = 1 To .RewardOBJs
                
                    ObjIndex = .RewardOBJ(Counter).ObjIndex
                    ' Quest items go to quest inv
                    If ObjData(ObjIndex).ItemQuest = 1 Then
                        ' Add quest item and update client
                        Call PutIntoQuestInv(UserIndex, .RewardOBJ(Counter).ObjIndex, .RewardOBJ(Counter).Amount)
                    Else
                        ' Add normal item and update client
                        Call MeterItemEnInventario(UserIndex, .RewardOBJ(Counter))
                    End If
                    
                    Call WriteConsoleMsg(UserIndex, "Has recibido " & .RewardOBJ(Counter).Amount & " " & _
                        ObjData(ObjIndex).Name & " como recompensa.", FontTypeNames.FONTTYPE_INFO)
                        
                Next Counter
            End If
        End With
        
        'Timed stage?
        If .Time.Amount <> 0 Then
            ' Check if other timed quest/stage still remain active
            UserList(UserIndex).flags.CountQuestTime = HasQuestTimeLimit(UserIndex)
        End If
        
        FinishStage = True
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function FinishStage de modQuestSystem.bas")
End Function

Public Sub FinishQuest(ByVal UserIndex As Integer, ByVal QuestSlot As Byte)
'***************************************************
'Autor: ZaMa
'Last modified: 20/11/2011
'Finaliza la quest, entrega recompensas y limpia el slot.
'20/11/2011: ZaMa - Now quest items are taken and put into quest invent, and normal ones into user inv.
'20/11/2011: ZaMa - Now checks available space in both inventories.
'26/04/2012: Lex - Si está muerto no puede finalizar la quest.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Counter As Long
    Dim NpcIndex As Integer
    Dim QuestIndex As Integer
    Dim ObjIndex As Integer
    
    If UserList(UserIndex).flags.Muerto = 1 Then
        Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!!", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    'Comprueba que no se haya pasado del tiempo límite
    Call AddQuestTime(UserIndex, QuestSlot)
    If UserList(UserIndex).QuestStats.Quest.QuestIndex = 0 Then Exit Sub
    
    NpcIndex = UserList(UserIndex).flags.TargetNPC
    QuestIndex = UserList(UserIndex).QuestStats.Quest.QuestIndex
        
    With QuestList(QuestIndex).Rewards
        
        'Check available space (in both inventories).
        If .RewardOBJs <> 0 Then
            
            Dim NumQuestItems As Long
            Dim NumItems As Long
            
            For Counter = 1 To .RewardOBJs
                ObjIndex = .RewardOBJ(Counter).ObjIndex
                If ObjData(ObjIndex).ItemQuest = 1 Then
                    NumQuestItems = NumQuestItems + 1
                Else
                    NumItems = NumItems + 1
                End If
            Next Counter
            
            ' Normal inventory
            If NumItems <> 0 Then
                If FreeInventorySlots(UserIndex) < NumItems Then
                    Call WriteConsoleMsg(UserIndex, "No tienes suficiente espacio en el inventario para recibir " & _
                        "la recompensa. Vuelve cuando hayas hecho más espacio.", FontTypeNames.FONTTYPE_TALK)
                    Exit Sub
                End If
            End If
            ' Quest inventory
            If NumQuestItems <> 0 Then
                If FreeQuestInventorySlots(UserIndex) < NumQuestItems Then
                    Call WriteConsoleMsg(UserIndex, "No tienes suficiente espacio en el inventario de quest para recibir " & _
                        "la recompensa. Vuelve cuando hayas hecho más espacio.", FontTypeNames.FONTTYPE_TALK)
                    Exit Sub
                End If
            End If
        End If

        'Se entrega la experiencia.
        If .RewardEXP <> 0 Then
            UserList(UserIndex).Stats.Exp = UserList(UserIndex).Stats.Exp + .RewardEXP
            Call WriteConsoleMsg(UserIndex, "Has ganado " & .RewardEXP & " puntos de experiencia como recompensa.", FontTypeNames.FONTTYPE_INFO)
            'Actualizamos el personaje
            Call CheckUserLevel(UserIndex)
        End If
        
        'Se entrega el oro.
        If .RewardGLD <> 0 Then
            UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + .RewardGLD
            Call WriteConsoleMsg(UserIndex, "Has ganado " & .RewardGLD & " monedas de oro como recompensa.", FontTypeNames.FONTTYPE_INFO)
            Call WriteUpdateGold(UserIndex)
        End If
        
        'Se asignan los skills
        If .RewardSkills <> 0 Then
            Dim skill As Byte
            Dim Points As Integer
            For Counter = 1 To .RewardSkills
            
                skill = .RewardSkill(Counter).skill
                Points = .RewardSkill(Counter).Amount
                
                If skill <> 0 Then
                    With UserList(UserIndex).Stats
                        Call AddNaturalSkills(UserIndex, skill, Points)
                        
                        Call CheckEluSkill(UserIndex, skill, True)
                    End With
                    
                    Call WriteConsoleMsg(UserIndex, "Has adquirido " & Points & " puntos en el skill " & _
                        SkillsNames(skill) & ".", FontTypeNames.FONTTYPE_INFO)
                    
                End If
            Next Counter
        End If
        
        'Si hay recompensa de objetos, se entregan.
        If .RewardOBJs <> 0 Then
            For Counter = 1 To .RewardOBJs
                
                ObjIndex = .RewardOBJ(Counter).ObjIndex
                ' Quest items go to quest inv
                If ObjData(ObjIndex).ItemQuest = 1 Then
                    ' Add quest item and update client
                    Call PutIntoQuestInv(UserIndex, .RewardOBJ(Counter).ObjIndex, .RewardOBJ(Counter).Amount)
                Else
                     ' Add normal item and update client
                    Call MeterItemEnInventario(UserIndex, .RewardOBJ(Counter))
                End If
                
                Call WriteConsoleMsg(UserIndex, "Has recibido " & .RewardOBJ(Counter).Amount & " " & _
                    ObjData(ObjIndex).Name & " como recompensa.", FontTypeNames.FONTTYPE_INFO)

            Next Counter
        End If
    End With
    
    ' Se agrega como hecha si no es repetible
    If QuestList(QuestIndex).Repeatable = 0 Then
        Call AddDoneQuest(UserIndex, QuestIndex)
    End If
    
    ' Limpia slot
    Call CleanQuestSlot(UserIndex, QuestSlot, True, True)
    
    ' Timed quest?
    If QuestList(QuestIndex).Time <> 0 Then
        ' Check if other timed quest/stage still remain active
        UserList(UserIndex).flags.CountQuestTime = HasQuestTimeLimit(UserIndex)
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub FinishQuest de modQuestSystem.bas")
End Sub

Public Sub AddDoneQuest(ByVal UserIndex As Integer, ByVal QuestIndex As Integer)
'***************************************************
'Autor: Amraphen
'Last modified: 28/01/2010 by Amraphen
'Agrega la quest QuestIndex a la lista de quests hechas.
'***************************************************
On Error GoTo ErrHandler
  
    With UserList(UserIndex).QuestStats
        .NumQuestsDone = .NumQuestsDone + 1
        ReDim Preserve .QuestsDone(1 To .NumQuestsDone)
        .QuestsDone(.NumQuestsDone) = QuestIndex

#If USE_DB = 1 Then
        Call SaveUserQuestRecordDB(UserList(UserIndex).ID, QuestIndex)
#End If

    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddDoneQuest de modQuestSystem.bas")
End Sub

Public Function UserDoneQuest(ByVal UserIndex As Integer, ByVal QuestIndex As Integer) As Boolean
'***************************************************
'Autor: Amraphen
'Last modified: 28/01/2010 by Amraphen
'Verifica si el usuario hizo la quest QuestIndex.
'***************************************************
On Error GoTo ErrHandler
  

    Dim QuestCounter As Long
    
    With UserList(UserIndex).QuestStats
        If .NumQuestsDone <> 0 Then
            For QuestCounter = 1 To .NumQuestsDone
                If .QuestsDone(QuestCounter) = QuestIndex Then
                    UserDoneQuest = True
                    Exit Function
                End If
            Next QuestCounter
        End If
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function UserDoneQuest de modQuestSystem.bas")
End Function

Public Sub CleanQuestSlot(ByVal UserIndex As Integer, ByVal QuestSlot As Integer, _
    ByVal EraseQuestDetails As Boolean, ByVal UpdateClient As Boolean)
'***************************************************
'Autor: Amraphen
'Last modified: 28/01/2010 by Amraphen
'Limpia un slot de quest de un usuario.
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex).QuestStats.Quest
        If .QuestIndex <> 0 Then
            
            Dim Counter As Long
            For Counter = 1 To MAX_QUEST_NPC_KILLS
                .NPCsKilled(Counter) = 0
            Next Counter
            
            With .Frags
                .NumCitizens = 0
                .NumPks = 0
                .NumArmies = 0
                .NumChaos = 0
            End With
            
            .StageTime = 0
            .StageTimeLimit = 0
            
            If EraseQuestDetails Then
                .QuestIndex = 0
                .CurrentStage = 0
                .QuestTime = 0
                .QuestTimeLimit = 0
            End If
            
            If UpdateClient Then Call WriteClearQuestSlot(UserIndex, QuestSlot)
            
        End If
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CleanQuestSlot de modQuestSystem.bas")
End Sub

Public Sub ResetQuestStats(ByVal UserIndex As Integer)
'***************************************************
'Autor: Amraphen
'Last modified: 28/01/2010 by Amraphen
'Limpia todos los QuestStats de un usuario
'***************************************************
On Error GoTo ErrHandler
  

    Dim Counter As Long
    
    For Counter = 1 To MAX_USER_QUESTS
        'TODO: NIGHTW, RESTAURAR
        'Call CleanQuestSlot(UserIndex, Counter, True, False)
    Next Counter
    
    With UserList(UserIndex).QuestStats
    
        For Counter = 1 To MAX_QUEST_INVENTORY_SLOTS
            .QuestInvent(Counter).Amount = 0
            .QuestInvent(Counter).ObjIndex = 0
        Next Counter
        .NumInvItems = 0
        .NumQuestsDone = 0
        Erase .QuestsDone
        
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub ResetQuestStats de modQuestSystem.bas")
End Sub

Public Sub LoadQuests()
'***************************************************
'Autor: Amraphen
'Last modified: 31/05/2015 by D'Artagnan
'Carga el archivo QUESTS.DAT en el array QuestList.
'06/01/2011: ZaMa - Added several Properties.
'31/05/2015: D'Artagnan - Added the spell reward type.
'***************************************************
On Error GoTo ErrorHandler

    Dim Reader As clsIniManager
    Dim NumQuests As Integer
    Dim NumStages As Integer
    Dim tmpStr As String
    Dim QuestCounter As Long
    Dim StageCounter As Long
    Dim Counter As Long
    Exit Sub
    'Cargamos el clsIniReader en memoria
    Set Reader = New clsIniManager
    
    'Lo inicializamos para el archivo QUESTS.DAT
    Call Reader.Initialize(DatPath & "QUESTS.DAT")
    
    'Redimensionamos el array
    NumQuests = Val(Reader.GetValue("INIT", "NumQuests"))
    ReDim QuestList(1 To NumQuests)
    
    'Cargamos las quests
    For QuestCounter = 1 To NumQuests
        With QuestList(QuestCounter)
            ' GENERAL PROPERTIES
            .Nombre = Reader.GetValue("QUEST" & QuestCounter, "Nombre")
            .desc = Reader.GetValue("QUEST" & QuestCounter, "Desc")
            
            .Repeatable = Val(Reader.GetValue("QUEST" & QuestCounter, "Repeatable"))
            
            ' REQUIREMENTS
            .RequiredLevelMin = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredLevelMin"))
            .RequiredLevelMax = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredLevelMax"))
            .RequiredStatus = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredStatus"))
            .RequiredQuest = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredQuest"))
            .RequiredRace = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredRace"))
            .RequiredClass = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredClass"))
            .RequiredGender = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredGender"))
            .RequiredFaction = Val(Reader.GetValue("QUEST" & QuestCounter, "RequiredFaction"))
            
            ' LIMITATIONS
            .ForbiddenQuest = Val(Reader.GetValue("QUEST" & QuestCounter, "ForbiddenQuest"))
            .ForbiddenRace = Val(Reader.GetValue("QUEST" & QuestCounter, "ForbiddenRace"))
            .ForbiddenClass = Val(Reader.GetValue("QUEST" & QuestCounter, "ForbiddenClass"))

            .Time = Val(Reader.GetValue("QUEST" & QuestCounter, "Time"))
            
            ' FINAL REWARDS
            With .Rewards
                ' Gold and exp
                .RewardGLD = Val(Reader.GetValue("QUEST" & QuestCounter, "RewardGLD"))
                
                .RewardEXP = Val(Reader.GetValue("QUEST" & QuestCounter, "RewardEXP"))

                ' Skills
                .RewardSkills = Val(Reader.GetValue("QUEST" & QuestCounter, "RewardSkills"))
                If .RewardSkills > 0 Then
                    ReDim .RewardSkill(1 To .RewardSkills)
                    For Counter = 1 To .RewardSkills
                        tmpStr = Reader.GetValue("QUEST" & QuestCounter, "RewardSkill" & Counter)
                        
                        .RewardSkill(Counter).skill = Val(ReadField(1, tmpStr, 45))
                        .RewardSkill(Counter).Amount = Val(ReadField(2, tmpStr, 45))
                    Next Counter
                End If
                
                ' Objects
                .RewardOBJs = Val(Reader.GetValue("QUEST" & QuestCounter, "RewardOBJs"))
                If .RewardOBJs > 0 Then
                    ReDim .RewardOBJ(1 To .RewardOBJs)
                    For Counter = 1 To .RewardOBJs
                        tmpStr = Reader.GetValue("QUEST" & QuestCounter, "RewardOBJ" & Counter)
                        
                        .RewardOBJ(Counter).ObjIndex = Val(ReadField(1, tmpStr, 45))
                        .RewardOBJ(Counter).Amount = Val(ReadField(2, tmpStr, 45))
                    Next Counter
                End If
                
                ' Spells
                '.RewardSpells = Val(Reader.GetValue("QUEST" & QuestCounter, "RewardSpells"))
                'If .RewardSpells > 0 Then
                '    ReDim .RewardSpell(1 To .RewardSpells)
                '    For Counter = 1 To .RewardSpells
                '        .RewardSpell(Counter) = Val(Reader.GetValue("QUEST" & QuestCounter, "RewardSpell" & Counter))
                '    Next Counter
                'End If
            End With
            
            
            ' STAGES
            .NumStages = Val(Reader.GetValue("QUEST" & QuestCounter, "NumStages"))
            If .NumStages > 0 Then
                ReDim .Stages(1 To .NumStages)
                For Counter = 1 To .NumStages
                    '.Stages(Counter) = Val(Reader.GetValue("QUEST" & QuestCounter, "Stage" & Counter))
                    Call LoadStage(QuestCounter, Counter)
                Next Counter
            End If
        End With
    Next QuestCounter

    Set Reader = Nothing

Exit Sub
                    
ErrorHandler:
    MsgBox "Error cargando el archivo QUESTS.DAT.", vbOKOnly + vbCritical
End Sub

Public Sub LoadQuestStats(ByVal UserIndex As Integer, ByRef UserFile As clsIniManager)
'***************************************************
'Autor: Amraphen
'Last modified: 25/01/2011 by ZaMa
'Carga las QuestStats del usuario.
'25/01/2011: ZaMa - Change dat format loading and now loads frags.
' TODO: Nightw - FIX THIS SHIT! IT IS USING CHARFILES!!!!
'***************************************************
On Error GoTo ErrHandler
  

    Dim QuestCounter As Long
    Dim QuestIndex As Integer
    Dim StageIndex As Integer
    Dim StageSlot As Byte
    Dim Counter As Long
    Dim tmpStr As String
    Dim tmpInt As Integer
    Dim tmpLng As Long
    
    For QuestCounter = 1 To MAX_USER_QUESTS
        With UserList(UserIndex).QuestStats.Quest
            tmpStr = UserFile.GetValue("QUESTS", "Q" & QuestCounter)
            
            QuestIndex = Val(ReadField(1, tmpStr, 45))
            .QuestIndex = QuestIndex
            If QuestIndex <> 0 Then
                
                StageSlot = Val(ReadField(2, tmpStr, 45))
                .CurrentStage = StageSlot
                
                ' Already fullfill stage requirements (quest reward pending)
                If StageSlot > QuestList(QuestIndex).NumStages Then
                    StageSlot = QuestList(QuestIndex).NumStages
                End If
                
                ' Send client quest data
                Call WriteChangeQuestSlotInfo(UserIndex, QuestCounter, QuestIndex, StageSlot)
                
                StageIndex = StageSlot
                
                Dim RequiredNpcs As Byte
                RequiredNpcs = QuestList(QuestIndex).Stages(StageSlot).RequiredNpcs
                
                If RequiredNpcs <> 0 Then
                    
                    For Counter = 1 To MAX_QUEST_NPC_KILLS
                        tmpInt = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "NPC" & Counter))
                        
                        If tmpInt <> 0 Then
                            .NPCsKilled(Counter) = tmpInt
                            ' Send data to client
                            'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, ieNpCs, tmpInt, CByte(Counter))
                        End If
                    Next Counter
                End If
                
                With .Frags
                    tmpInt = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "CIU"))
                    If tmpInt <> 0 Then
                        .NumCitizens = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, ieCitizens, tmpInt)
                    End If
                    
                    tmpInt = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "PK"))
                    If tmpInt <> 0 Then
                        .NumPks = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, iePks, tmpInt)
                    End If
                        
                    tmpInt = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "ARMY"))
                    If tmpInt <> 0 Then
                        .NumArmies = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, ieArmies, tmpInt)
                    End If
                        
                    tmpInt = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "CAOS"))
                    If tmpInt <> 0 Then
                        .NumChaos = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, ieChaos, tmpInt)
                    End If
                End With
                
                ' Load Time
                tmpLng = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "STIME"))
                If tmpLng <> 0 Then
                    .StageTime = tmpLng
                    ' Send data to client
                    'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, ieStageTime, tmpLng)
                End If
                
                tmpLng = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "QTIME"))
                If tmpLng <> 0 Then
                    .QuestTime = tmpLng
                    ' Send data to client
                    'Call WriteUpdateStageSlotProgress(UserIndex, QuestCounter, ieQuestTime, tmpLng)
                End If

                ' Load Time Limit
                .StageTimeLimit = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "SLIMTIME"))
                .QuestTimeLimit = Val(UserFile.GetValue("QUESTS", "Q" & QuestCounter & "QLIMTIME"))
                
                If .StageTimeLimit <> 0 Or .QuestTimeLimit <> 0 Then
                    UserList(UserIndex).flags.CountQuestTime = True
                End If
                
            End If
        End With
    Next QuestCounter
    
    With UserList(UserIndex).QuestStats
        tmpStr = UserFile.GetValue("QUESTS", "QuestsDone")
        
        Dim NumQuestsDone As Integer
        NumQuestsDone = Val(ReadField(1, tmpStr, 45))
        .NumQuestsDone = NumQuestsDone
        
        If NumQuestsDone <> 0 Then
            ReDim .QuestsDone(1 To NumQuestsDone)
            For QuestCounter = 1 To NumQuestsDone
                tmpStr = UserFile.GetValue("QUESTS", "QuestDone" & QuestCounter)
                .QuestsDone(QuestCounter) = tmpStr
            Next QuestCounter
        End If
        
        ' Load Quest Inventory
        For Counter = 1 To MAX_QUEST_INVENTORY_SLOTS
            tmpStr = UserFile.GetValue("QuestInventory", "Obj" & Counter)
            
            ' Little fix for chars who doesn't support the format yet
            If tmpStr <> "" Then
                .QuestInvent(Counter).ObjIndex = Val(ReadField(1, tmpStr, 45))
                .QuestInvent(Counter).Amount = Val(ReadField(2, tmpStr, 45))
            End If
        Next Counter
        
    '    Call UpdateUserQuestInv(True, UserIndex, 0)

    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadQuestStats de modQuestSystem.bas")
End Sub

Public Sub SaveQuestStats(ByVal UserIndex As Integer, ByRef Manager As clsIniManager)
'***************************************************
'Autor: Amraphen
'Last modified: 25/01/2011 by ZaMa
'Guarda las QuestStats del usuario.
'09/01/2011: ZaMa - Now saves quest inventory.
'25/01/2011: ZaMa - Change dat format saving and now saves frags.
'25/01/2011: ZaMa - Now saves quest/stage elapsed time.
'21/04/2012: Lex - Se graba quest finalizada en charfile si no es repetible
' TODO: Nightw - Fix this shit! IS USING INIS TO STORE THE QUEST STATS.
'***************************************************
On Error GoTo ErrHandler
  

    Dim QuestCounter As Long
    Dim Counter As Long
    Dim tmpStr As String
    Dim QuestEnd As Boolean
    
    'Se escriben las quests con el formato: "<QuestIndex>-<CurrentStage>-<NPCsKilled>"
    For QuestCounter = 1 To MAX_USER_QUESTS
        With UserList(UserIndex).QuestStats.Quest
            
            tmpStr = CStr(.QuestIndex)
            
            If .QuestIndex <> 0 Then
                
                ' Save quest index and current stage
                tmpStr = tmpStr & "-" & CStr(.CurrentStage)
                Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter, tmpStr)
                
                Dim RequiredNpcs As Byte
                RequiredNpcs = QuestList(.QuestIndex).Stages(.CurrentStage).RequiredNpcs
                
                ' Save killed npcs
                If RequiredNpcs <> 0 Then
                    ' Save Number of killed Npcs
                    For Counter = 1 To RequiredNpcs
                        Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "NPC" & Counter, CStr(.NPCsKilled(Counter)))
                    Next Counter
                End If
                
                ' Save Frags
                With .Frags
                    ' Citizens
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "CIU", CStr(.NumCitizens))
                    ' Pks
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "PK", CStr(.NumPks))
                    ' Armies
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "ARMY", CStr(.NumArmies))
                    ' Chaos
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "CAOS", CStr(.NumChaos))
                End With
                               
                ' Save Time if has quest or stage time limit
                If .QuestTimeLimit <> 0 Or .StageTimeLimit <> 0 Then
                    'Se actualiza el tiempo transcurrido en las quests con tiempo límite
                    Call AddQuestTime(UserIndex, QuestCounter)
                   
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "STIME", CStr(.StageTime))
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "QTIME", CStr(.QuestTime))
                    ' Save this in order to avoid dat changes
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "SLIMTIME", CStr(.StageTimeLimit))
                    Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter & "QLIMTIME", CStr(.QuestTimeLimit))
                End If
            Else
                ' Empty slot
                Call Manager.ChangeValue("QUESTS", "Q" & QuestCounter, tmpStr)
            End If
            
        End With
    Next QuestCounter
    
    'Las quests ya hechas se escriben con el formato: "<QuestsDone>-<QuestDone1>-<QuestDone2>-<QuestDone3>-<...>"
    With UserList(UserIndex).QuestStats
        tmpStr = .NumQuestsDone
        
        If .NumQuestsDone Then
            Call Manager.ChangeValue("QUESTS", "QuestsDone", tmpStr)
            For QuestCounter = 1 To .NumQuestsDone
                ' Se graba si no es repetible
                tmpStr = .QuestsDone(QuestCounter)
                If QuestList(tmpStr).Repeatable = 0 Then
                    Call Manager.ChangeValue("QUESTS", "QuestDone" & QuestCounter, tmpStr)
                End If
            Next QuestCounter
        End If
        
                
        ' Save Quest Inventory
        For Counter = 1 To MAX_QUEST_INVENTORY_SLOTS
            tmpStr = .QuestInvent(Counter).ObjIndex & "-" & .QuestInvent(Counter).Amount
            Call Manager.ChangeValue("QuestInventory", "Obj" & Counter, tmpStr)
        Next Counter
        
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveQuestStats de modQuestSystem.bas")
End Sub

Public Sub LoadStageInfo(ByVal UserIndex As Integer, ByVal QuestSlot As Byte, ByVal StageNumber As Integer)
'***************************************************
'Autor: ZaMa
'Last modified: 25/01/2011
'Carga la info de la etapa de la quest en el usuario.
'25/01/2011: ZaMa - Added time validations.
'***************************************************
On Error GoTo ErrHandler
  
     
    With QuestList(UserList(UserIndex).QuestStats.Quest.QuestIndex).Stages(StageNumber)
        If .Time.Amount <> 0 Then
            UserList(UserIndex).QuestStats.Quest.StageTimeLimit = .Time.Amount
            UserList(UserIndex).flags.CountQuestTime = True
        End If
        
        UserList(UserIndex).QuestStats.Quest.StageTimeLimit = .Time.Amount
        UserList(UserIndex).QuestStats.Quest.StageTime = 0
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadStageInfo de modQuestSystem.bas")
End Sub

Public Function CanTakeQuest(ByVal UserIndex As Integer, ByVal QuestNumber As Integer, _
    ByRef sMotive As String) As Boolean
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011
'Chequea si el usuario puede realizar la quest.
'29/01/2011: ZaMa - Ahora valida si ya esta haciendo la quest.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' La esta haciendo?
    'If HasQuest(UserIndex, QuestNumber) <> 0 Then
    If UserList(UserIndex).QuestStats.Quest.QuestIndex > 0 Then
        If QuestList(UserList(UserIndex).QuestStats.Quest.QuestIndex).Number = QuestNumber Then
            sMotive = "Ya estas haciendo esta misión."
            Exit Function
        End If
    End If
    
    'El personaje ya hizo la quest?
    If QuestList(QuestNumber).Repeatable = 0 Then
        If UserDoneQuest(UserIndex, QuestNumber) Then
            sMotive = "Ya has hecho esta misión una vez."
            Exit Function
        End If
    End If
    
    With UserList(UserIndex)
        ' Enough Level?
        Dim level As Byte
        level = .Stats.ELV
        If level < QuestList(QuestNumber).RequiredLevelMin And QuestList(QuestNumber).RequiredLevelMin <> 0 Then
            sMotive = "Debes ser por lo menos nivel " & QuestList(QuestNumber).RequiredLevelMin & _
                " para emprender esta misión."
            Exit Function
            
        ElseIf level > QuestList(QuestNumber).RequiredLevelMax And QuestList(QuestNumber).RequiredLevelMax <> 0 Then
            sMotive = "Solo los que posean un nivel inferior a " & QuestList(QuestNumber).RequiredLevelMax & _
                " pueden emprender esta misión."
            Exit Function
        End If

        ' Valid Status?
        Dim RequiredStatus As Byte
        RequiredStatus = QuestList(QuestNumber).RequiredStatus
        If RequiredStatus <> 0 Then
            ' 1= Ciuda; 2= Crimi
            If RequiredStatus = 1 Then
                If criminal(UserIndex) Then
                     sMotive = "Tu status no te permite realizar esta misión."
                     Exit Function
                End If
            Else
                If Not criminal(UserIndex) Then
                     sMotive = "Tu status no te permite realizar esta misión."
                     Exit Function
                End If
            End If
        End If
        
        ' Has done previous required quest?
        Dim RequiredQuest As Integer
        RequiredQuest = CLng(Val(QuestList(QuestNumber).RequiredQuest))
        If RequiredQuest <> 0 Then
            If Not UserDoneQuest(UserIndex, RequiredQuest) Then
                sMotive = "Aún no has completado la misión """ & QuestList(RequiredQuest).Nombre & """."
                Exit Function
            End If
        End If
        
        ' Valid Race?
        Dim RequiredRace As Byte
        RequiredRace = QuestList(QuestNumber).RequiredRace
        If RequiredRace <> 0 Then
            If .raza <> RequiredRace Then
                sMotive = "Tu raza no es apta para realizar esta misión"
                Exit Function
            End If
        End If
        
        ' Valid class?
        Dim RequiredClass As Byte
        RequiredClass = QuestList(QuestNumber).RequiredClass
        If RequiredClass <> 0 Then
            If .clase <> RequiredClass Then
                sMotive = "Tu clase no es apta para realizar esta misión"
                Exit Function
            End If
        End If
    
        ' Valid gender?
        Dim RequiredGender As Byte
        RequiredGender = QuestList(QuestNumber).RequiredGender
        If RequiredGender <> 0 Then
            If .Genero <> RequiredGender Then
                sMotive = "Tu género no es apto para realizar esta misión"
                Exit Function
            End If
        End If
        
        ' Valid faction?
        Dim RequiredFaction As Byte
        RequiredFaction = QuestList(QuestNumber).RequiredFaction
        If RequiredFaction <> 0 Then
            ' 1= Armada; 2= Caos
            If RequiredFaction = 1 Then
                If Not esArmada(UserIndex) Then
                     sMotive = "Esta misión puede ser llevada a cabo solo por miembros del ejército real."
                     Exit Function
                End If
            Else
                If Not esCaos(UserIndex) Then
                     sMotive = "Esta misión puede ser llevada a cabo solo por miembros del ejército del mal."
                     Exit Function
                End If
            End If
        End If
        
        ' Has done previous forbidden quest?
        Dim ForbiddenQuest As Integer
        ForbiddenQuest = Val(QuestList(QuestNumber).ForbiddenQuest)
        If ForbiddenQuest <> 0 Then
            If UserDoneQuest(UserIndex, ForbiddenQuest) Then
                sMotive = "No puedes realizar esta misión por haber realizado la misión """ & QuestList(ForbiddenQuest).Nombre & """."
                Exit Function
            End If
        End If
        
        ' Has forbidden Race?
        Dim ForbiddenRace As Byte
        ForbiddenRace = QuestList(QuestNumber).ForbiddenRace
        If ForbiddenRace <> 0 Then
            If .raza = ForbiddenRace Then
                sMotive = "Tu raza no es apta para realizar esta misión"
                Exit Function
            End If
        End If
        
        ' Has forbidden class?
        Dim ForbiddenClass As Byte
        ForbiddenClass = QuestList(QuestNumber).ForbiddenClass
        If ForbiddenClass <> 0 Then
            If .clase = ForbiddenClass Then
                sMotive = "Tu clase no es apta para realizar esta misión"
                Exit Function
            End If
        End If
        
    End With

    CanTakeQuest = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanTakeQuest de modQuestSystem.bas")
End Function

Private Function TieneObjetosQuest(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, _
    ByVal Amount As Long) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 20/01/2011
'Checks if has the required items in quest inventory.
'20/01/2011: ZaMa - Now check in both inventories according to item type.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Long
    Dim Total As Long
    
    With UserList(UserIndex)
        
        ' If is a quest item, then search in quest inventory
        If ObjData(ObjIndex).ItemQuest = 1 Then
    
            For Slot = 1 To MAX_QUEST_INVENTORY_SLOTS
                With .QuestStats.QuestInvent(Slot)
                    ' Same item?
                    If .ObjIndex = ObjIndex Then
                        Total = Total + .Amount
                        
                        ' Enough items?
                        If Amount <= Total Then
                            TieneObjetosQuest = True
                            Exit Function
                        End If
                    End If
                End With
            Next Slot
        
        ' Search in normal user inventory
        Else
        
            For Slot = 1 To .CurrentInventorySlots
                With .Invent.Object(Slot)
                    If .ObjIndex = ObjIndex Then
                        Total = Total + .Amount
                        
                        If Amount <= Total Then
                            TieneObjetosQuest = True
                            Exit Function
                        End If
                    End If
                End With
                
            Next Slot
        End If
    End With
        
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function TieneObjetosQuest de modQuestSystem.bas")
End Function

Public Sub QuitarObjetosQuest(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, _
    ByVal Amount As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 09/01/2011
'Takes given item amount from quest inventory.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Long
    
    With UserList(UserIndex)
        For Slot = 1 To .CurrentInventorySlots
        
            With .QuestStats.QuestInvent(Slot)
                If .ObjIndex = ItemIndex Then
                    
                    .Amount = .Amount - Amount
                    If .Amount <= 0 Then
                        Amount = Abs(.Amount)
                        .Amount = 0
                        .ObjIndex = 0
                    Else
                        Amount = 0
                    End If
                    
                    Call UpdateUserQuestInv(False, UserIndex, Slot)
                    
                    If Amount = 0 Then Exit Sub
                End If
            End With
            
        Next Slot
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub QuitarObjetosQuest de modQuestSystem.bas")
End Sub

Public Sub UpdateUserQuestInv(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 20/01/11
'
'***************************************************

On Error GoTo Errhandler

    Dim Counter As Long
    
    With UserList(UserIndex).QuestStats

        If Not UpdateAll Then
            ' Update selected slot
            Call WriteChangeQuestInventorySlot(UserIndex, Slot)
        Else
            ' Update all slots
            For Counter = 1 To MAX_QUEST_INVENTORY_SLOTS
                Call WriteChangeQuestInventorySlot(UserIndex, Counter)
            Next Counter
        End If
        
    End With
    
    Exit Sub

Errhandler:
    Call LogError("Error en UpdateUserQuestInv. Error " & Err.Number & " : " & Err.Description)
End Sub

Public Function PutIntoQuestInv(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, _
    ByVal Amount As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 20/01/11
'
'***************************************************

On Error GoTo Errhandler

    Dim Counter As Long
    
    With UserList(UserIndex).QuestStats
        
        ' Search for same item slot
        For Counter = 1 To MAX_QUEST_INVENTORY_SLOTS
            ' Same item?
            If .QuestInvent(Counter).ObjIndex = ObjIndex Then
                ' Is there space?
                If .QuestInvent(Counter).Amount + Amount <= MAX_INVENTORY_OBJS Then
                    Exit For
                End If
            End If
        Next Counter
        
        ' Couldn't find same item
        If Counter > MAX_QUEST_INVENTORY_SLOTS Then
            ' Search for free item slot
            For Counter = 1 To MAX_QUEST_INVENTORY_SLOTS
                ' Is empty?
                If .QuestInvent(Counter).ObjIndex = 0 Then
                    Exit For
                End If
            Next Counter
            
            ' Couldn't find free slot
            If Counter > MAX_QUEST_INVENTORY_SLOTS Then
                Call WriteConsoleMsg(UserIndex, "No puedes cargar más objetos de quest.", FontTypeNames.FONTTYPE_FIGHT)
                Exit Function
            End If
        End If
        
        ' Put the item in the found slot
        .QuestInvent(Counter).Amount = .QuestInvent(Counter).Amount + Amount
        .QuestInvent(Counter).ObjIndex = ObjIndex
    End With
           
    ' Update quest inv
    Call UpdateUserQuestInv(False, UserIndex, CByte(Counter))
    
    PutIntoQuestInv = True
    
    Exit Function
    
Errhandler:
    Call LogError("Error en PutIntoQuestInv. Error " & Err.Number & " : " & Err.Description)
End Function

Public Function FreeQuestInventorySlots(ByVal UserIndex As Integer) As Integer
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Returns quest inventory free slots.
'**************************************************************
On Error GoTo ErrHandler
  
    With UserList(UserIndex).QuestStats
        FreeQuestInventorySlots = MAX_QUEST_INVENTORY_SLOTS - .NumInvItems
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function FreeQuestInventorySlots de modQuestSystem.bas")
End Function

Public Function IsAnyNpcDest(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Byte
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
    
        If QuestList(QuestIndex).NumStages < .Quest.CurrentStage Then
            StageSlot = QuestList(QuestIndex).NumStages
        End If
        ' Is the npcdest?
        If QuestList(QuestIndex).Stages(StageSlot).NpcDest = Npclist(NpcIndex).Numero Then
            IsAnyNpcDest = CByte(QuestSlot)
            Exit Function
        End If
        
        
        'For QuestSlot = 1 To MAX_USER_QUESTS
        '    ' Valid quest?
        '    QuestIndex = .Quests(QuestSlot).QuestIndex
        '    If QuestIndex <> 0 Then
        '        StageSlot = .Quests(QuestSlot).CurrentStage
        '
        '        ' This happens when quest reward couldn't be given, so npcdest is in numStages - 1
        '        If QuestList(QuestIndex).NumStages < StageSlot Then
        '            StageSlot = QuestList(QuestIndex).NumStages
        '        End If
        '
        '        ' Is the npcdest?
        '        If StagesList(QuestList(QuestIndex).Stages(StageSlot)).NpcDest = Npclist(NpcIndex).Numero Then
        '            IsAnyNpcDest = CByte(QuestSlot)
        '            Exit Function
        '        End If
        '    End If
        'Next QuestSlot
    End With

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsAnyNpcDest de modQuestSystem.bas")
End Function

Public Sub AddQuestCitizenFrag(ByVal UserIndex As Integer)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Adds a citizen frag in every stage which require it.
'**************************************************************
On Error GoTo ErrHandler
  

    Dim QuestSlot As Long
    Dim StageIndex As Integer
    
    With UserList(UserIndex).QuestStats.Quest
        If .CurrentStage <> 0 Then
            If QuestList(.QuestIndex).Stages(.CurrentStage).RequiredCitizens.Amount > 0 Then
                .Frags.NumCitizens = .Frags.NumCitizens + 1
                'Call WriteUpdateStageSlotProgress(UserIndex, QuestSlot, ieCitizens, .Frags.NumCitizens)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddQuestCitizenFrag de modQuestSystem.bas")
End Sub

Public Sub AddQuestPkFrag(ByVal UserIndex As Integer)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Adds a pk frag in every stage which require it.
'**************************************************************
On Error GoTo ErrHandler
  

    Dim QuestSlot As Long
    Dim StageIndex As Integer
    
    With UserList(UserIndex).QuestStats.Quest
        If .CurrentStage <> 0 Then
            If QuestList(.QuestIndex).Stages(.CurrentStage).RequiredPk.Amount > 0 Then
                .Frags.NumPks = .Frags.NumPks + 1
                'Call WriteUpdateStageSlotProgress(UserIndex, QuestSlot, iePks, .Frags.NumPks)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddQuestPkFrag de modQuestSystem.bas")
End Sub

Public Sub AddQuestArmyFrag(ByVal UserIndex As Integer)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Adds an army frag in every stage which require it.
'**************************************************************
On Error GoTo ErrHandler
  

    Dim QuestSlot As Long
    Dim StageIndex As Integer
    
    With UserList(UserIndex).QuestStats.Quest
        If .CurrentStage <> 0 Then
            If QuestList(.QuestIndex).Stages(.CurrentStage).RequiredArmys.Amount > 0 Then
                .Frags.NumArmies = .Frags.NumArmies + 1
                'Call WriteUpdateStageSlotProgress(UserIndex, QuestSlot, ieArmies, .Frags.NumArmies)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddQuestArmyFrag de modQuestSystem.bas")
End Sub

Public Sub AddQuestChaosFrag(ByVal UserIndex As Integer)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Adds a chaos frag in every stage which require it.
'**************************************************************
On Error GoTo ErrHandler
  

    Dim QuestSlot As Long
    Dim StageIndex As Integer
    
    With UserList(UserIndex).QuestStats.Quest
        If .CurrentStage <> 0 Then
            If QuestList(.QuestIndex).Stages(.CurrentStage).RequiredChaos.Amount > 0 Then
                .Frags.NumChaos = .Frags.NumChaos + 1
                'Call WriteUpdateStageSlotProgress(UserIndex, QuestSlot, ieChaos, .Frags.NumChaos)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddQuestChaosFrag de modQuestSystem.bas")
End Sub

Public Function HasQuestTimeLimit(ByVal UserIndex As Integer) As Boolean
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Returns true if user has taken either a timed quest or stage.
'**************************************************************
On Error GoTo ErrHandler
  
    
    Dim QuestSlot As Long
    With UserList(UserIndex).QuestStats
        'For QuestSlot = 1 To MAX_USER_QUESTS
            With .Quest
                If .QuestTimeLimit <> 0 Or .StageTimeLimit <> 0 Then
                    HasQuestTimeLimit = True
                End If
            End With
        'Next QuestSlot
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasQuestTimeLimit de modQuestSystem.bas")
End Function

Public Sub AddQuestTime(ByVal UserIndex As Integer, ByVal QuestIndex As Long)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 20/01/2011
'Adds elapsed time to every quest or stage which needs it. Besides, checks for quest timeout.
'28/04/2012: Lex - Modificaciones para conteo de tiempo
'**************************************************************
On Error GoTo ErrHandler
  
    
    Dim QuestEnd As Boolean
    Dim TempDate As Date
    Dim ElapsedTime As Long
    
    With UserList(UserIndex).QuestStats.Quest
    
        'Si la aceptó la quest o pasó de stage en la logueada actual cuenta desde ese momento
        If .QuestTimeLimit > 0 Or .StageTimeLimit > 0 Then
            If .StageTime = 0 Or .QuestTime = 0 Then
                TempDate = Now - .AceptedQuestTime
            'Sino cuenta desde que logueó
            Else
                TempDate = Now - UserList(UserIndex).LogOnTime
            End If
            ElapsedTime = (Abs(Day(TempDate) - 30) * 24 * 3600) + Hour(TempDate) * 3600 + Minute(TempDate) * 60 + Second(TempDate)
        End If
    
        ' Adds and check quest time
        .QuestTime = .QuestTime + ElapsedTime
                    
        If .QuestTime > .QuestTimeLimit Then QuestEnd = True
                
        ' If the quest didn't end, check for stage time.
        If Not QuestEnd And .StageTimeLimit <> 0 Then
            .StageTime = .StageTime + ElapsedTime
                     
            If .StageTime > .StageTimeLimit Then QuestEnd = True
        End If
                
        ' Quest Timeout?
        If QuestEnd Then
            Call WriteConsoleMsg(UserIndex, "¡¡¡Has fallado la misión " & _
                 QuestList(.QuestIndex).Nombre & ", el tiempo se agotó!!!", FontTypeNames.FONTTYPE_SERVER)
                    'Remove quest.
            Call CleanQuestSlot(UserIndex, QuestIndex, True, True)
                    
            ' Check if other timed quest still remains active
            UserList(UserIndex).flags.CountQuestTime = HasQuestTimeLimit(UserIndex)
        End If
                
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddQuestTime de modQuestSystem.bas")
End Sub

Public Sub CheckStageProgress(ByVal UserIndex As Integer, ByVal QuestSlot As Byte, Optional ByVal NpcIndex As Integer = 0)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 29/01/2011
'Determines wether user has fullfiled requiered conditions or not.
'**************************************************************
On Error GoTo ErrHandler
  
    
    With UserList(UserIndex)
        Dim QuestIndex As Integer
        QuestIndex = .QuestStats.Quest.QuestIndex
                
        Dim CurrentStage As Byte
        CurrentStage = .QuestStats.Quest.CurrentStage
    
        ' Completo las etapas pero no pudo recibir la recompensa de la quest antes
        If CurrentStage > QuestList(QuestIndex).NumStages Then
            Call FinishQuest(UserIndex, QuestSlot)
        
        ' Check if stage is finished
        Else
            Dim StageIndex As Integer
            'StageIndex = QuestList(QuestIndex).Stages(CurrentStage)
            
            Dim sMotive As String
            
            ' Finalizo la etapa?
            If FinishStage(UserIndex, CurrentStage, QuestSlot, sMotive) Then
                CurrentStage = CurrentStage + 1
                .QuestStats.Quest.CurrentStage = CurrentStage
                
                ' Hay una siguiente etapa?
                If QuestList(QuestIndex).NumStages >= CurrentStage Then
                    'StageIndex = QuestList(QuestIndex).Stages(CurrentStage)
                    Call LoadStageInfo(UserIndex, QuestSlot, CurrentStage)
                    Call WriteChangeQuestSlotInfo(UserIndex, QuestSlot, QuestIndex, CurrentStage)
                ' Finalizo la quest
                Else
                    Call FinishQuest(UserIndex, QuestSlot)
                End If
                
            ' No la finalizó
            Else
                ' Talk npc?
                If NpcIndex <> 0 Then
                    Call WriteChatOverHead(UserIndex, sMotive, Npclist(NpcIndex).Char.CharIndex, vbWhite)
                Else
                    Call WriteConsoleMsg(UserIndex, sMotive, FontTypeNames.FONTTYPE_TALK)
                End If
            End If
        End If
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CheckStageProgress de modQuestSystem.bas")
End Sub


Public Sub LoadStage(ByVal QuestNumber As Integer, ByVal StageNumber As Integer)
On Error GoTo ErrHandler
  
    Dim Reader As clsIniManager
    Dim tmpStr As String
    Dim Counter As Integer
    'Cargamos el clsIniReader en memoria
    Set Reader = New clsIniManager
    
    'Lo inicializamos para el archivo QUESTS.DAT
    Call Reader.Initialize(DatPath & "QUESTS.DAT")
    
    With QuestList(QuestNumber).Stages(StageNumber)
        Dim stageTitle As String
        stageTitle = "QUEST" & QuestNumber & "-S" & StageNumber
        
        .desc = Reader.GetValue(stageTitle, "Desc")
        
        .NpcDest = Val(Reader.GetValue(stageTitle, "NPCDest"))
        
        ' if 0 => No time needed
        .Time.Amount = Val(Reader.GetValue(stageTitle, "TimeLimit"))
        
        ' REQUERIMIENTOS / OBJETIVOS
        ' Objetos
        .RequiredObjs = Val(Reader.GetValue(stageTitle, "RequiredOBJs"))
        If .RequiredObjs > 0 Then
            ReDim .RequiredObj(1 To .RequiredObjs)
            For Counter = 1 To .RequiredObjs
                tmpStr = Reader.GetValue(stageTitle, "RequiredOBJ" & Counter)
                
                .RequiredObj(Counter).ObjIndex = Val(ReadField(1, tmpStr, 45))
                .RequiredObj(Counter).Amount = Val(ReadField(2, tmpStr, 45))
            Next Counter
        End If
        
        ' Npcs
        .RequiredNpcs = Val(Reader.GetValue(stageTitle, "RequiredNPCs"))
        If .RequiredNpcs > 0 Then
            ReDim .RequiredNpc(1 To .RequiredNpcs)
            For Counter = 1 To .RequiredNpcs
                tmpStr = Reader.GetValue(stageTitle, "RequiredNPC" & Counter)
                
                .RequiredNpc(Counter).index = Val(ReadField(1, tmpStr, 45))
                .RequiredNpc(Counter).cant = Val(ReadField(2, tmpStr, 45))
                '.RequiredNpc(Counter).DropQuestObjIndex = Val(ReadField(3, tmpStr, 45))
                '.RequiredNpc(Counter).DropProbability = Val(ReadField(4, tmpStr, 45))
            Next Counter
        End If
        
        ' Frags
        .RequiredPk.Amount = Val(Reader.GetValue(stageTitle, "RequiredPk"))
        .RequiredCitizens.Amount = Val(Reader.GetValue(stageTitle, "RequiredCitizens"))
        .RequiredArmys.Amount = Val(Reader.GetValue(stageTitle, "RequiredArmys"))
        .RequiredChaos.Amount = Val(Reader.GetValue(stageTitle, "RequiredChaos"))

        ' if 0 => No time needed
        .Time.Amount = Val(Reader.GetValue(stageTitle, "Time"))
        
        ' RECOMPENSAS
        With .Rewards
            ' Gold and exp
            .RewardGLD = Val(Reader.GetValue(stageTitle, "RewardGLD"))
            .RewardEXP = Val(Reader.GetValue(stageTitle, "RewardEXP"))

            ' Skills
            .RewardSkills = Val(Reader.GetValue(stageTitle, "RewardSkills"))
            If .RewardSkills > 0 Then
                ReDim .RewardSkill(1 To .RewardSkills)
                For Counter = 1 To .RewardSkills
                    tmpStr = Reader.GetValue(stageTitle, "RewardSkill" & Counter)
                    
                    .RewardSkill(Counter).skill = Val(ReadField(1, tmpStr, 45))
                    .RewardSkill(Counter).Amount = Val(ReadField(2, tmpStr, 45))
                Next Counter
            End If
            
            ' Objetos
            .RewardOBJs = Val(Reader.GetValue(stageTitle, "RewardOBJs"))
            If .RewardOBJs > 0 Then
                ReDim .RewardOBJ(1 To .RewardOBJs)
                For Counter = 1 To .RewardOBJs
                    tmpStr = Reader.GetValue(stageTitle, "RewardOBJ" & Counter)
                    
                    .RewardOBJ(Counter).ObjIndex = Val(ReadField(1, tmpStr, 45))
                    .RewardOBJ(Counter).Amount = Val(ReadField(2, tmpStr, 45))
                Next Counter
            End If
        End With
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadStage de modQuestSystem.bas")
End Sub


Public Sub CheckQuestNPCKill(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
On Error GoTo ErrHandler
  
    Dim QuestCounter As Long
    Dim Counter As Long
    Dim QuestIndex As Integer
    Dim StageIndex As Integer
    Dim RequiredNpcs As Integer
    Dim MiNPC As npc
    
    'TODO: Quests
    
    With UserList(UserIndex).QuestStats.Quest
                
        QuestIndex = .QuestIndex
        If QuestIndex <> 0 Then
            
            MiNPC = Npclist(NpcIndex)
            
            StageIndex = QuestList(QuestIndex).Stages(.CurrentStage).index
            RequiredNpcs = QuestList(QuestIndex).Stages(.CurrentStage).RequiredNpcs
            
            If RequiredNpcs <> 0 Then
                For Counter = 1 To RequiredNpcs
                    ' Same npc?
                    
                    Dim RequiredNpc As tQuestNpc
                    RequiredNpc.NpcIndex = QuestList(QuestIndex).Stages(.CurrentStage).RequiredNpc(Counter).index
                        
                    If RequiredNpc.NpcIndex = MiNPC.Numero Then
                        ' Need to kill?
                    
                        'if (QuestList(.QuestIndex).Stages(.CurrentStage).requirednpc
                        If RequiredNpc.Amount <> 0 Then
                            ' Any remaining?
                            If RequiredNpc.Amount > .NPCsKilled(Counter) Then
                                ' Increment
                                .NPCsKilled(Counter) = .NPCsKilled(Counter) + 1
                                
                                ' Update client
                                'Call WriteUpdateStageSlotProgress(UserIndex, CByte(QuestCounter), _
                                '    ieNpCs, .NPCsKilled(Counter), CByte(Counter))
                            End If
                            
                        ' Need to loot
                        Else
                            Dim QuestObjIndex As Integer
                            QuestObjIndex = RequiredNpc.DropQuestObjIndex
                            ' Drops something?
                            If QuestObjIndex <> 0 Then
                                
                                Dim iProb As Integer
                                iProb = RandomNumber(1, 100)
                                
                                If iProb <= RequiredNpc.DropProbability Then
                                    Call PutIntoQuestInv(UserIndex, QuestObjIndex, 1)
                                    Call WriteConsoleMsg(UserIndex, "Has obtenido 1 " & ObjData(QuestObjIndex).Name & ".", FontTypeNames.FONTTYPE_INFO)
                                End If
                            End If
                        End If
                    End If
                Next Counter
            End If
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CheckQuestNPCKill de modQuestSystem.bas")
End Sub
