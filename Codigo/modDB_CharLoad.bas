Attribute VB_Name = "modDB_CharLoad"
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


Public Sub LoadCharFromDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Loads general char info from DB
'***************************************************
On Error GoTo ErrHandler
  
       
    Dim rs As Recordset
    Dim Cmd As ADODB.Command
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_LoadChar"
    
    Cmd.Parameters.Append Cmd.CreateParameter("userID", adInteger, adParamInput, 1, UserID)
    
    Set rs = ExecuteSqlCommand(Cmd)
   
    With UserList(UserIndex)
        If Not rs.EOF Then
        
            'UserID = CLng(rs.Fields("ID_USER"))
            .ID = UserId
            .Guild.IdGuild = CLng(rs.Fields("GUILD_ID"))
            
            ' USER_FACTION
            With .Faccion
                .ArmadaReal = CByte(rs.Fields("ARMY"))
                .FuerzasCaos = CByte(rs.Fields("CHAOS"))
                .CiudadanosMatados = CLng(rs.Fields("CITY_KILLED"))
                .CriminalesMatados = CLng(rs.Fields("CRI_KILLED"))
                .RecibioArmaduraCaos = CByte(rs.Fields("CHAOS_ARMOUR_GIVEN"))
                .RecibioArmaduraReal = CByte(rs.Fields("ARMY_ARMOUR_GIVEN"))
                .RecibioExpInicialCaos = CByte(rs.Fields("CHAOS_EXP_GIVEN"))
                .RecibioExpInicialReal = CByte(rs.Fields("ARMY_EXP_GIVEN"))
                .RecompensasCaos = CLng(rs.Fields("CHAOS_REWARD_GIVEN"))
                .RecompensasReal = CLng(rs.Fields("ARMY_REWARD_GIVEN"))
                .Reenlistadas = CByte(rs.Fields("NUM_SIGNS"))
                .NivelIngreso = CInt(rs.Fields("SIGNING_LEVEL"))
                
                If Not IsNull(rs.Fields("SIGNING_DATE")) Then
                    .FechaIngreso = CDate(rs.Fields("SIGNING_DATE"))
                Else
                    .FechaIngreso = 0
                End If
                
                .MatadosIngreso = CInt(rs.Fields("SIGNING_KILLED"))
                .NextRecompensa = CInt(rs.Fields("NEXT_REWARD"))
            End With
            
            ' USER_FLAGS
            With .flags
                .Muerto = CByte(rs.Fields("MUERTO"))
                .Escondido = CByte(rs.Fields("ESCONDIDO"))
                
                .Hambre = CByte(rs.Fields("HAMBRE"))
                .Sed = CByte(rs.Fields("SED"))
                .Desnudo = CByte(rs.Fields("DESNUDO"))
                .Navegando = CByte(rs.Fields("NAVEGANDO"))
                .Envenenado = CByte(rs.Fields("ENVENENADO"))
                .Paralizado = CByte(rs.Fields("PARALIZADO"))
                
                'Matrix
                .lastMap = CInt(rs.Fields("LAST_MAP"))
                
                If CByte(rs.Fields("ROYAL_COUNCIL")) <> 0 Then _
                    .Privilegios = .Privilegios Or PlayerType.RoyalCouncil
                
                If CByte(rs.Fields("CHAOS_COUNCIL")) <> 0 Then _
                    .Privilegios = .Privilegios Or PlayerType.ChaosCouncil
                    
                .LastTamedPet = CInt(rs.Fields("LAST_TAMED_PET"))
            End With
            
            If .flags.Paralizado = 1 Then
                .Counters.Paralisis = IntervaloParalizado
            End If
            
            ' Remaining time in jail
            .Counters.Pena = CLng(rs.Fields("PUNISHMENT"))
            
            ' Current ban
            If Not IsNull(rs.Fields("ID_BAN_PUNISHMENT")) Then
                .Punishment.ID = CLng(rs.Fields("ID_BAN_PUNISHMENT"))
                .Punishment.Punisher = rs.Fields("PUNISHED_BY")
                .Punishment.Reason = rs.Fields("PUNISHMENT_REASON")
                .Punishment.EndDate = CDate(rs.Fields("PUNISHMENT_END_DATE"))
            End If
            
            .Genero = CByte(rs.Fields("GENDER"))
            .clase = CByte(rs.Fields("CLASS"))
            .raza = CByte(rs.Fields("RACE"))
            .Hogar = CByte(rs.Fields("HOME"))
            .Char.heading = CInt(rs.Fields("HEADING"))
            
            If .Char.heading > 4 Then
                .Char.heading = SOUTH
            End If
            
            ' Trainning Data
            .trainningData.trainningTime = CLng(rs.Fields("TRAINNING_TIME"))
            .trainningData.startTick = GetTickCount()
        
            With .OrigChar
                .head = CInt(rs.Fields("HEAD"))
                .body = CInt(rs.Fields("BODY"))
                .WeaponAnim = CInt(rs.Fields("WEAPON_ANIM"))
                .ShieldAnim = CInt(rs.Fields("SHIELD_ANIM"))
                .CascoAnim = CInt(rs.Fields("HELMET_ANIM"))
                
                .heading = CInt(rs.Fields("HEADING"))
                
                If .heading > 4 Then
                    .heading = SOUTH
                End If
            End With
            
#If ConUpTime Then
            .UpTime = CLng(rs.Fields("UP_TIME"))
#End If
            
            If .flags.Muerto = 0 Then
                .Char = .OrigChar
            Else
                .Char.body = ConstantesGRH.CuerpoMuerto
                .Char.head = ConstantesGRH.CabezaMuerto
                .Char.WeaponAnim = ConstantesGRH.NingunArma
                .Char.ShieldAnim = ConstantesGRH.NingunEscudo
                .Char.CascoAnim = ConstantesGRH.NingunCasco
            End If
            
            .desc = CStr(rs.Fields("DESCRIP"))
            
            Dim sPos As String
            sPos = CStr(rs.Fields("LAST_POS"))
            .Pos.Map = CInt(ReadField(1, sPos, 45))
            .Pos.X = CInt(ReadField(2, sPos, 45))
            .Pos.Y = CInt(ReadField(3, sPos, 45))
            
            .Guild.IdGuild = CInt(rs.Fields("GUILD_ID"))
            .AspiranteA = CInt(rs.Fields("REQUESTING_GUILD"))
            
            Dim sGuildRejectDetail As String
            
            'TODO GUILD remove that
            ' Sends message and update
            Dim Reason As String
            Reason = CStr(rs.Fields("GUILD_REJECT_DETAIL"))
            If Len(Reason) > 0 Then
                Call WriteShowMessageBox(UserIndex, "Tu solicitud de ingreso al clan ha sido rechazada. El clan te explica que: " & Reason)
                Call UpdateCharInfo("GUILD_REJECT_DETAIL", CStr(rs.Fields("NAME")), "")
            End If
            
            ' Reputacion
            With .Reputacion
                .AsesinoRep = CLng(rs.Fields("ASSASIN"))
                .BandidoRep = CLng(rs.Fields("BANDIT"))
                .BurguesRep = CLng(rs.Fields("BOURGEOIS"))
                .LadronesRep = CLng(rs.Fields("THIEF"))
                .NobleRep = CLng(rs.Fields("NOBLE"))
                .PlebeRep = CLng(rs.Fields("RABBLE"))
                .Promedio = GetPromedioReputacion(.NobleRep, .BurguesRep, .PlebeRep, .LadronesRep, .BandidoRep, .AsesinoRep)
            End With

            'Obtiene el indice-objeto del arma
            .Invent.WeaponEqpSlot = CByte(rs.Fields("WEAPON_SLOT"))
            
            'Obtiene el indice-objeto del armadura
            .Invent.ArmourEqpSlot = CByte(rs.Fields("ARMOUR_SLOT"))
            
            'Obtiene el indice-objeto del escudo
            .Invent.EscudoEqpSlot = CByte(rs.Fields("SHIELD_SLOT"))
            
            'Obtiene el indice-objeto del casco
            .Invent.CascoEqpSlot = CByte(rs.Fields("HELMET_SLOT"))
            
            'Obtiene el indice-objeto barco
            .Invent.BarcoSlot = CByte(rs.Fields("BOAT_SLOT"))
            
            'Obtiene el indice-objeto municion
            .Invent.MunicionEqpSlot = CByte(rs.Fields("MUNITION_SLOT"))
            
            'Obtiene el indice-objeto anilo
            .Invent.AnilloEqpSlot = CByte(rs.Fields("RING_SLOT"))
            
            .Invent.MochilaEqpSlot = CByte(rs.Fields("SACKPACK_SLOT"))
            
    
            ' STATS
            With .Stats
                .GLD = CLng(rs.Fields("ORO"))
                .Banco = CLng(rs.Fields("ORO_BANCO"))
                
                ' HP should be re-calculated on every load (done outside this function) as the character can have a mastery assigned
                .MaxHp = CInt(rs.Fields("HP_MAX"))
                .MinHp = CInt(rs.Fields("HP_MIN"))
                
                .MaxSta = CInt(rs.Fields("STAMINA_MAX"))
                .MinSta = CInt(rs.Fields("STAMINA_MIN"))
                
                .MaxMan = CInt(rs.Fields("MANA_MAX"))
                .MinMAN = CInt(rs.Fields("MANA_MIN"))
                
                .MaxAGU = CByte(rs.Fields("AGUA_MAX"))
                .MinAGU = CByte(rs.Fields("AGUA_MIN"))
                
                .MaxHam = CByte(rs.Fields("HAMBRE_MAX"))
                .MinHam = CByte(rs.Fields("HAMBRE_MIN"))
                
                .SkillPts = CInt(rs.Fields("SKILLS"))
                
                .Exp = CDbl(rs.Fields("EXP"))
                .ELU = CLng(rs.Fields("EXP_NEXT"))
                .ELV = CByte(rs.Fields("NIVEL"))
                
                .UsuariosMatados = CLng(rs.Fields("USERS_KILLED"))
                .NPCsMuertos = CLng(rs.Fields("NPCS_KILLED"))
                .MasteryPoints = CInt(rs.Fields("MASTERY_POINTS"))
                
                .DuelosGanados = CLng(rs.Fields("DUELOS_GANADOS"))
                .DuelosPerdidos = CLng(rs.Fields("DUELOS_PERDIDOS"))
                .OroDuelos = CLng(rs.Fields("ORO_DUELOS"))
                
                ' ATTRIBUTES
                .UserAtributos(eAtributos.Fuerza) = CByte(rs.Fields("STRENGHT"))
                .UserAtributosBackUP(eAtributos.Fuerza) = .UserAtributos(eAtributos.Fuerza)
                
                .UserAtributos(eAtributos.Agilidad) = CByte(rs.Fields("DEXERITY"))
                .UserAtributosBackUP(eAtributos.Agilidad) = .UserAtributos(eAtributos.Agilidad)
                
                .UserAtributos(eAtributos.Inteligencia) = CByte(rs.Fields("INTELLIGENCE"))
                .UserAtributosBackUP(eAtributos.Inteligencia) = .UserAtributos(eAtributos.Inteligencia)
                
                .UserAtributos(eAtributos.Carisma) = CByte(rs.Fields("CHARISM"))
                .UserAtributosBackUP(eAtributos.Carisma) = .UserAtributos(eAtributos.Carisma)
                
                .UserAtributos(eAtributos.Constitucion) = CByte(rs.Fields("HEALTH"))
                .UserAtributosBackUP(eAtributos.Constitucion) = .UserAtributos(eAtributos.Constitucion)
            End With
        End If
        
        ' If the user is banned, skip loading the rest of the tables,
        ' as they're not going to be returned by the stored procedure
        If .Punishment.ID <> 0 Then Exit Sub
           
    End With
    
    ' Load the inventory and assign the right properties in the user's Invent.
    Set rs = rs.NextRecordset()
    Call LoadUserInventoryDB(UserIndex, rs)
    
    With UserList(UserIndex)
        If .Invent.WeaponEqpSlot > 0 Then
            .Invent.WeaponEqpObjIndex = .Invent.Object(.Invent.WeaponEqpSlot).ObjIndex
        End If

        If .Invent.ArmourEqpSlot > 0 Then
            .Invent.ArmourEqpObjIndex = .Invent.Object(.Invent.ArmourEqpSlot).ObjIndex
            .flags.Desnudo = 0
        Else
            .flags.Desnudo = 1
        End If
        
        If .Invent.EscudoEqpSlot > 0 Then
            .Invent.EscudoEqpObjIndex = .Invent.Object(.Invent.EscudoEqpSlot).ObjIndex
        End If
    
        If .Invent.CascoEqpSlot > 0 Then
            .Invent.CascoEqpObjIndex = .Invent.Object(.Invent.CascoEqpSlot).ObjIndex
        End If
    
        If .Invent.BarcoSlot > 0 Then
            .Invent.BarcoObjIndex = .Invent.Object(.Invent.BarcoSlot).ObjIndex
        End If
    
        If .Invent.MunicionEqpSlot > 0 Then
            .Invent.MunicionEqpObjIndex = .Invent.Object(.Invent.MunicionEqpSlot).ObjIndex
        End If
    
        If .Invent.AnilloEqpSlot > 0 Then
            .Invent.AnilloEqpObjIndex = .Invent.Object(.Invent.AnilloEqpSlot).ObjIndex
        End If
    
        If .Invent.MochilaEqpSlot > 0 Then
            .Invent.MochilaEqpObjIndex = .Invent.Object(.Invent.MochilaEqpSlot).ObjIndex
        End If
    End With
    
    Set rs = rs.NextRecordset()
    
    Dim Slot As Byte
    
    With UserList(UserIndex).BancoInvent
        While Not rs.EOF
            
            .NroItems = .NroItems + 1
            
            Slot = CByte(rs.Fields("SLOT"))
            .Object(Slot).ObjIndex = CInt(rs.Fields("OBJ_INDEX"))
            .Object(Slot).Amount = CInt(rs.Fields("AMOUNT"))
            
            rs.MoveNext
        Wend
    End With
    
    
    Set rs = rs.NextRecordset()
    
    With UserList(UserIndex).Stats
        While Not rs.EOF
            
            Slot = CByte(rs.Fields("SLOT"))
            .UserHechizos(Slot) = CInt(rs.Fields("SPELL_INDEX"))
            
            rs.MoveNext
        Wend
    End With
    
    
    Set rs = rs.NextRecordset()
    
    Dim skill As Byte
    
    With UserList(UserIndex).Stats
        While Not rs.EOF
            
            skill = CByte(rs.Fields("SKILL"))
            
            Call ZeroSkills(UserIndex, skill)
            Call AddNaturalSkills(UserIndex, skill, CByte(rs.Fields("NATURAL_AMOUNT")))
            Call AddAssignedSkills(UserIndex, skill, CByte(rs.Fields("ASSIGNED_AMOUNT")))
            
            .EluSkills(skill) = CLng(rs.Fields("SKILL_EXP_NEXT_LEVEL"))
            .ExpSkills(skill) = CLng(rs.Fields("SKILL_EXP"))
            
            rs.MoveNext
        Wend
    End With
    
    
    Set rs = rs.NextRecordset()
    
    
    With UserList(UserIndex)
        If (Classes(.clase).ClassMods.MaxTammedPets > 0) Then
            ReDim .TammedPets(1 To Classes(.clase).ClassMods.MaxTammedPets) As tPet
        End If
        
        If (Classes(.clase).ClassMods.MaxInvokedPets > 0) Then
            ReDim .InvokedPets(1 To Classes(.clase).ClassMods.MaxInvokedPets) As tPet
        End If
    
        .TammedPetsCount = 0
        .InvokedPetsCount = 0
    
        While Not rs.EOF
            
            .TammedPetsCount = .TammedPetsCount + 1
            
            Slot = CByte(rs.Fields("NUM_PET"))
            .TammedPets(Slot).NpcIndex = CInt(rs.Fields("NPC_INDEX"))
            .TammedPets(Slot).NpcNumber = CInt(rs.Fields("NPC_TYPE"))
            .TammedPets(Slot).RemainingLife = CInt(rs.Fields("NPC_LIFE"))
            
            rs.MoveNext
        Wend
    End With
    
    
    Set rs = rs.NextRecordset()
    With UserList(UserIndex).Stats
        While Not rs.EOF
            
            Slot = CByte(rs.Fields("SLOT"))
            .UserPassives(Slot).ID = CInt(rs.Fields("ID_PASSIVE"))
            
            rs.MoveNext
        Wend
    End With
    
    

    ' Quests
    Set rs = rs.NextRecordset()
    Call LoadUserQuestInfoDB(UserIndex, rs)
    
    Set rs = rs.NextRecordset()
    Call LoadUserQuestInventoryDB(UserIndex, rs)
    
    Set rs = rs.NextRecordset()
    Call LoadUserQuestRecordDB(UserIndex, rs)
    
    Set rs = rs.NextRecordset()
    Call LoadUserMasteriesDB(UserIndex, rs)
    
    
    ' Finish, close the connection and release the objects
    rs.Close
    Set rs = Nothing
    Set Cmd = Nothing
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadCharFromDB de modDB_CharLoad.bas")
End Sub

Private Sub LoadUserInventoryDB(ByVal UserIndex As Integer, ByRef rs As Recordset)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads user inventory info from DB
'***************************************************
On Error GoTo ErrHandler
    Dim Slot As Byte
    
    With UserList(UserIndex).Invent
        While Not rs.EOF
            
            .NroItems = .NroItems + 1
            
            Slot = CByte(rs.Fields("SLOT"))
            .Object(Slot).ObjIndex = CInt(rs.Fields("OBJ_INDEX"))
            .Object(Slot).Amount = CInt(rs.Fields("AMOUNT"))
            .Object(Slot).Equipped = CByte(rs.Fields("EQUIPPED"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserInventoryDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserBankDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads user bank inventory info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SLOT, " & _
            "OBJ_INDEX, " & _
            "AMOUNT " & _
        "FROM " & _
            "USER_BANK " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim Slot As Byte
    
    With UserList(UserIndex).BancoInvent
        While Not rs.EOF
            
            .NroItems = .NroItems + 1
            
            Slot = CByte(rs.Fields("SLOT"))
            .Object(Slot).ObjIndex = CInt(rs.Fields("OBJ_INDEX"))
            .Object(Slot).Amount = CInt(rs.Fields("AMOUNT"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserBankDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserSpellsDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads user spells info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SLOT, " & _
            "SPELL_INDEX " & _
        "FROM " & _
            "USER_SPELLS " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim Slot As Byte
    
    With UserList(UserIndex).Stats
        While Not rs.EOF
            
            Slot = CByte(rs.Fields("SLOT"))
            .UserHechizos(Slot) = CInt(rs.Fields("SPELL_INDEX"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserSpellsDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserSkillsDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads user skills info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SKILL, " & _
            "NATURAL_AMOUNT, " & _
            "ASSIGNED_AMOUNT, " & _
            "SKILL_EXP_NEXT_LEVEL, " & _
            "SKILL_EXP " & _
        "FROM " & _
            "USER_SKILLS " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim skill As Byte
    
    With UserList(UserIndex).Stats
        While Not rs.EOF
            
            skill = CByte(rs.Fields("SKILL"))
            
            Call ZeroSkills(UserIndex, skill)
            Call AddNaturalSkills(UserIndex, skill, CByte(rs.Fields("NATURAL_AMOUNT")))
            Call AddAssignedSkills(UserIndex, skill, CByte(rs.Fields("ASSIGNED_AMOUNT")))
            
            .EluSkills(skill) = CLng(rs.Fields("SKILL_EXP_NEXT_LEVEL"))
            .ExpSkills(skill) = CLng(rs.Fields("SKILL_EXP"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserSkillsDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserPetsDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads user pets info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "NUM_PET, " & _
            "NPC_INDEX, " & _
            "NPC_TYPE, " & _
            "NPC_LIFE " & _
        "FROM " & _
            "USER_PETS " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim Slot As Byte
    
    With UserList(UserIndex)
        While Not rs.EOF
            
            .TammedPetsCount = .TammedPetsCount + 1
            
            Slot = CByte(rs.Fields("NUM_PET"))
            .TammedPets(Slot).NpcIndex = CInt(rs.Fields("NPC_INDEX"))
            .TammedPets(Slot).NpcNumber = CInt(rs.Fields("NPC_TYPE"))
            .TammedPets(Slot).RemainingLife = CInt(rs.Fields("NPC_LIFE"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserPetsDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserMessagesDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 12/09/2012
'Loads user private messages from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "MSG_INDEX, " & _
            "MESSAGE, " & _
            "UNREAD " & _
        "FROM " & _
            "USER_MESSAGES " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' " & _
        "ORDER BY MSG_INDEX "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim Slot As Byte
    
    With UserList(UserIndex)
        While Not rs.EOF
            
            .UltimoMensaje = CByte(rs.Fields("MSG_INDEX"))
            With .Mensajes(.UltimoMensaje)
                .Contenido = CStr(rs.Fields("MESSAGE"))
                .Contenido = (CByte(rs.Fields("UNREAD")) = 1)
            End With
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserMessagesDB de modDB_CharLoad.bas")
End Sub

'Public Sub LoadUserQuestInfoDB(ByVal UserIndex As Integer, ByVal UserId As Long)
Public Sub LoadUserQuestInfoDB(ByVal UserIndex As Integer, ByRef rs As Recordset)
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Loads user quest info from DB
'***************************************************
On Error GoTo ErrHandler

    Dim Slot As Byte
    
    Dim QuestIndex As Integer
    Dim StageIndex As Integer
    Dim StageSlot As Integer
    Dim Counter As Long
    Dim tmpStr As String
    Dim tmpInt As Integer
    Dim tmpLng As Long
    
    While Not rs.EOF
        
        'Slot = CByte(Rs.Fields("SLOT"))
        With UserList(UserIndex).QuestStats.Quest 'For now, leave this as the only stage as we will be handling only 1 quest at the same time
            
            QuestIndex = CInt(rs.Fields("QUEST_ID"))
            .QuestIndex = QuestIndex
            If QuestIndex <> 0 Then
                
                StageSlot = CInt(rs.Fields("STAGE_ID"))
                .CurrentStage = StageSlot
                
                ' Already fullfill stage requirements (quest reward pending)
                If StageSlot > QuestList(QuestIndex).NumStages Then
                    StageSlot = QuestList(QuestIndex).NumStages
                End If
                
                ' Send client quest data
                'Call WriteChangeQuestSlotInfo(UserIndex, Slot, QuestIndex, StageSlot)
                
                StageIndex = QuestList(QuestIndex).Stages(StageSlot).index
                
                Dim RequiredNpcs As Byte
                RequiredNpcs = QuestList(QuestIndex).Stages(StageSlot).RequiredNpcs
                
                If RequiredNpcs <> 0 Then
                    For Counter = 1 To MAX_QUEST_NPC_KILLS
                        tmpInt = CInt(rs.Fields("NPC_KILLED" & Counter))
                        
                        If tmpInt <> 0 Then
                            .NPCsKilled(Counter) = tmpInt
                            ' Send data to client
                            'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.ieNpCs, tmpInt, CByte(Counter))
                        End If
                    Next Counter
                End If
                
                With .Frags
                    tmpInt = CInt(rs.Fields("CITIZENS_KILLED"))
                    If tmpInt <> 0 Then
                        .NumCitizens = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.ieCitizens, tmpInt)
                    End If
                    
                    tmpInt = CInt(rs.Fields("PKS_KILLED"))
                    If tmpInt <> 0 Then
                        .NumPks = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.iePks, tmpInt)
                    End If
                        
                    tmpInt = CInt(rs.Fields("ARMIES_KILLED"))
                    If tmpInt <> 0 Then
                        .NumArmies = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.ieArmies, tmpInt)
                    End If
                        
                    tmpInt = CInt(rs.Fields("CHAOS_KILLED"))
                    If tmpInt <> 0 Then
                        .NumChaos = tmpInt
                        ' Send data to client
                        'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.ieChaos, tmpInt)
                    End If
                End With
                
                ' Load Time
                tmpLng = CLng(rs.Fields("QUEST_TIME"))
                If tmpLng <> 0 Then
                    .QuestTime = tmpLng
                    ' Send data to client
                    'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.ieStageTime, tmpLng)
                End If
                
                tmpLng = CLng(rs.Fields("STAGE_TIME"))
                If tmpLng <> 0 Then
                    .QuestTime = tmpLng
                    ' Send data to client
                    'Call WriteUpdateStageSlotProgress(UserIndex, Slot, eQuestUpdateInfo.ieQuestTime, tmpLng)
                End If

                ' Load Time Limit
                .StageTimeLimit = CLng(rs.Fields("STAGE_TIME_LIMIT"))
                .QuestTimeLimit = CLng(rs.Fields("QUEST_TIME_LIMIT"))
                
                If .StageTimeLimit <> 0 Or .QuestTimeLimit <> 0 Then
                    UserList(UserIndex).flags.CountQuestTime = True
                End If
                
            End If
        End With
        
        rs.MoveNext
    Wend
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserQuestInfoDB de modDB_CharLoad.bas")
End Sub
Public Sub LoadUserQuestInventoryDB(ByVal UserIndex As Integer, ByRef rs As Recordset)
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Loads user quest inventory info from DB
'***************************************************
On Error GoTo ErrHandler
    
    Dim Slot As Byte
   
    With UserList(UserIndex).QuestStats
        While Not rs.EOF
            
            .NumInvItems = .NumInvItems + 1
            
            Slot = CByte(rs.Fields("SLOT"))
            .QuestInvent(Slot).ObjIndex = CInt(rs.Fields("OBJ_INDEX"))
            .QuestInvent(Slot).Amount = CInt(rs.Fields("AMOUNT"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserQuestInventoryDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserQuestRecordDB(ByVal UserIndex As Integer, ByRef rs As Recordset)
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Loads user quest history info from DB
'***************************************************
On Error GoTo ErrHandler
    
    Dim NumQuestsDone As Integer
    With rs
        While Not .EOF
            
            NumQuestsDone = NumQuestsDone + 1
            ReDim Preserve UserList(UserIndex).QuestStats.QuestsDone(1 To NumQuestsDone)
            UserList(UserIndex).QuestStats.QuestsDone(NumQuestsDone) = CInt(.Fields("QUEST_ID"))
            
            .MoveNext
        Wend
    End With
    UserList(UserIndex).QuestStats.NumQuestsDone = NumQuestsDone
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserQuestRecordDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserPassivesDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 21/04/2015
'Loads user passive skills info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_PASSIVE " & _
            ",SLOT " & _
        "FROM " & _
            "USER_PASSIVE_SPELLS " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim Slot As Byte
    
    With UserList(UserIndex).Stats
        While Not rs.EOF
            
            Slot = CByte(rs.Fields("SLOT"))
            .UserPassives(Slot).ID = CInt(rs.Fields("ID_PASSIVE"))
            
            rs.MoveNext
        Wend
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserPassivesDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserMasteriesDB(ByVal UserIndex As Integer, ByRef rs As Recordset)
On Error GoTo ErrHandler
    
    With UserList(UserIndex)
    
        If Classes(.clase).MasteryGroupsQty <= 0 Then Exit Sub
  
        .Masteries.GroupsQty = Classes(.clase).MasteryGroupsQty
        
        Erase .Masteries.Groups
        
        ReDim .Masteries.Groups(1 To .Masteries.GroupsQty)
        .Masteries.GroupsQty = .Masteries.GroupsQty
        
        If rs.RecordCount = 0 Then
            Exit Sub
        End If
        
        Dim TmpGroups() As String
        ReDim TmpGroups(1 To .Masteries.GroupsQty)
        
        Dim I As Integer
        Dim J As Integer
        Dim CurrentGroup As Integer
        Dim SplittedMasteriesTmp() As String
        Dim StrUnsplittedMasteries As String
        I = 1
        While Not rs.EOF
            CurrentGroup = CInt(rs.Fields("ID_MASTERY_GROUP"))
            If CurrentGroup <= UBound(TmpGroups) Then
                StrUnsplittedMasteries = rs.Fields("MASTERIES")
                                        
                SplittedMasteriesTmp = Split(StrUnsplittedMasteries, ",")
                
                .Masteries.Groups(CurrentGroup).GroupId = CurrentGroup
                .Masteries.Groups(CurrentGroup).MasteriesQty = UBound(SplittedMasteriesTmp) + 1 ' Split uses base 0 for arrays
                
                ReDim .Masteries.Groups(CurrentGroup).Masteries(1 To .Masteries.Groups(CurrentGroup).MasteriesQty)
                 
                For J = 1 To .Masteries.Groups(CurrentGroup).MasteriesQty
                    .Masteries.Groups(CurrentGroup).Masteries(J).ID = SplittedMasteriesTmp(J - 1)
                    
                    Call AssignMasteryPropertiesToUser(UserIndex, .Masteries.Groups(CurrentGroup).Masteries(J).ID)
                Next J
                
            End If
            
            rs.MoveNext
        Wend
        
        Exit Sub
        
        For I = 1 To UBound(.Masteries.Groups)
            If TmpGroups(I) <> vbNullString Then
                SplittedMasteriesTmp = Split(TmpGroups(I), ",")
                
                .Masteries.Groups(I).MasteriesQty = UBound(SplittedMasteriesTmp) + 1 ' Split uses base 0 for arrays
                
                ReDim .Masteries.Groups(I).Masteries(1 To .Masteries.Groups(I).MasteriesQty)
                
                For J = 1 To .Masteries.Groups(I).MasteriesQty
                    .Masteries.Groups(I).Masteries(J).ID = SplittedMasteriesTmp(J - 1)

                    Call AssignMasteryPropertiesToUser(UserIndex, .Masteries.Groups(I).Masteries(J).ID)
                Next J
            Else
                .Masteries.Groups(I).MasteriesQty = 0
            End If
        Next I
    
    End With

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserMasteriesDB de modDB_CharLoad.bas")
End Sub
