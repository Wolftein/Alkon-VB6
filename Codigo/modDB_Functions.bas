Attribute VB_Name = "modDB_Functions"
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

Public Sub UpdateDBCode(ByRef Descrip As String, ByVal NumUpdate As Integer)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Updates DB codes
'***************************************************
    
    Dim Sql As String
    Sql = _
        "UPDATE CODES SET " & _
            "CODE = '" & CStr(NumUpdate) & "' " & _
        "WHERE DESCRIP ='" & Descrip & "' "
        
    Call ExecuteSql(Sql)
End Sub

Public Sub SaveUserDB(ByVal UserIndex As Integer, ByVal SaveTimeOnline As Boolean, _
    ByVal NewChar As Boolean, ByRef Password As String)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user to DB
'***************************************************

On Error GoTo ErrHandler

    With UserList(UserIndex)
    
        'ESTO TIENE QUE EVITAR ESE BUGAZO QUE NO SE POR QUE GRABA USUARIOS NULOS
        'clase=0 es el error, porq el enum empieza de 1!!
        If .clase = 0 Or .Stats.ELV = 0 Then
            Call LogCriticEvent("Estoy intentando guardar un usuario nulo de nombre: " & .Name)
            Exit Sub
        End If
        
        ' Remove mimic
        If .flags.Mimetizado <> 0 Then Call EndMimic(UserIndex, False, False)
        
        ' Info
        Call SaveUserInfoDB(UserIndex, NewChar, SaveTimeOnline, Password)
        ' Flags
        Call SaveUserFlagsDB(UserIndex, .ID, NewChar)
        ' Stats
        Call SaveUserStatsDB(UserIndex, .ID, NewChar)
        ' Factions
        Call SaveUserFactionsDB(UserIndex, .ID, NewChar)
        ' Skills
        Call SaveUserSkillsDB(UserIndex, .ID, NewChar)
        ' Quest
        'FALTA_DB: Call SaveUserQuestDB(UserIndex, .ID, NewChar)
        ' Bank
        Call SaveUserBankDB(UserIndex, .ID, NewChar)
        ' Inventory
        Call SaveUserInventoryDB(UserIndex, .ID, NewChar)
        ' Spells
        Call SaveUserSpellsDB(UserIndex, .ID, NewChar)
        ' Pets
        Call SaveUserPetsDB(UserIndex, .ID, NewChar)
        ' Reputation
        Call SaveUserReputationDB(UserIndex, .ID, NewChar)
        ' Attributes
        Call SaveUserAttributesDB(UserIndex, NewChar)
        
        If Not NewChar Then
            ' Private Messages
            Call SaveUserPrivateMsjDB(UserIndex, .ID)
        End If
        
        'Devuelve el head de muerto
        If .flags.Muerto = 1 Then .Char.Head = iCabezaMuerto
    End With
    
    Exit Sub

ErrHandler:
    Call LogError("Error en SaveUserDB. Error" & Err.Description)
End Sub

Private Sub SaveUserFlagsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user flags into DB
'***************************************************

    With UserList(UserIndex).flags
                
        Dim Sql As String
        
        If NewChar Then
            Sql = _
                "INSERT INTO USER_FLAGS VALUES ('" & _
                    CStr(ID) & "','" & _
                    CStr(.Muerto) & "','" & _
                    CStr(.Escondido) & "','" & _
                    CStr(.Hambre) & "','" & _
                    CStr(.Sed) & "','" & _
                    CStr(.Desnudo) & "','" & _
                    CStr(.Ban) & "','" & _
                    CStr(.Navegando) & "','" & _
                    CStr(.Envenenado) & "','" & _
                    CStr(.Paralizado) & "','" & _
                    CStr(.lastMap) & "' " & _
                ")"
        Else
            Sql = _
                "UPDATE USER_FLAGS SET " & _
                    "MUERTO = '" & CStr(.Muerto) & "', " & _
                    "ESCONDIDO = '" & CStr(.Escondido) & "', " & _
                    "HAMBRE = '" & CStr(.Hambre) & "', " & _
                    "SED = '" & CStr(.Sed) & "', " & _
                    "DESNUDO = '" & CStr(.Desnudo) & "', " & _
                    "BAN = '" & CStr(.Ban) & "', " & _
                    "NAVEGANDO = '" & CStr(.Navegando) & "', " & _
                    "ENVENENADO = '" & CStr(.Envenenado) & "', " & _
                    "PARALIZADO = '" & CStr(.Paralizado) & "', " & _
                    "LAST_MAP = '" & CStr(.lastMap) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
End Sub

Private Sub SaveUserStatsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user stats into DB
'***************************************************

    With UserList(UserIndex).Stats
                
        Dim Sql As String
       
        If NewChar Then
            Sql = _
                "INSERT INTO USER_STATS VALUES ('" & _
                    CStr(ID) & "','" & _
                    CStr(.GLD) & "','" & _
                    CStr(.Banco) & "','" & _
                    CStr(.MaxHp) & "','" & _
                    CStr(.MinHp) & "','" & _
                    CStr(.MaxSta) & "','" & _
                    CStr(.MinSta) & "','" & _
                    CStr(.MaxMAN) & "','" & _
                    CStr(.MinMAN) & "','" & _
                    CStr(.MaxHit) & "','" & _
                    CStr(.MinHit) & "','" & _
                    CStr(.MaxAGU) & "','" & _
                    CStr(.MinAGU) & "','" & _
                    CStr(.MaxHam) & "','" & _
                    CStr(.MinHam) & "','" & _
                    CStr(.SkillPts) & "','" & _
                    CStr(.Exp) & "','" & _
                    CStr(.ELV) & "','" & _
                    CStr(.ELU) & "','" & _
                    CStr(.UsuariosMatados) & "','" & _
                    CStr(.NPCsMuertos) & "','" & _
                    CStr(.PlayerPoints) & "' " & _
                ")"
        Else
            Sql = _
                "UPDATE USER_STATS SET " & _
                    "ORO = '" & CStr(.GLD) & "', " & _
                    "ORO_BANCO = '" & CStr(.Banco) & "', " & _
                    "HP_MAX = '" & CStr(.MaxHp) & "', " & _
                    "HP_MIN = '" & CStr(.MinHp) & "', " & _
                    "STAMINA_MAX = '" & CStr(.MaxSta) & "', " & _
                    "STAMINA_MIN = '" & CStr(.MinSta) & "', " & _
                    "MANA_MAX = '" & CStr(.MaxMAN) & "', " & _
                    "MANA_MIN = '" & CStr(.MinMAN) & "', " & _
                    "HIT_MAX = '" & CStr(.MaxHit) & "', " & _
                    "HIT_MIN = '" & CStr(.MinHit) & "', " & _
                    "AGUA_MAX = '" & CStr(.MaxAGU) & "', " & _
                    "AGUA_MIN = '" & CStr(.MinAGU) & "', " & _
                    "HAMBRE_MAX = '" & CStr(.MaxHam) & "', " & _
                    "HAMBRE_MIN = '" & CStr(.MinHam) & "', " & _
                    "SKILLS = '" & CStr(.SkillPts) & "', " & _
                    "EXP = '" & CStr(.Exp) & "', " & _
                    "NIVEL = '" & CStr(.ELV) & "', " & _
                    "EXP_NEXT = '" & CStr(.ELU) & "', " & _
                    "USERS_KILLED = '" & CStr(.UsuariosMatados) & "', " & _
                    "NPCS_KILLED = '" & CStr(.NPCsMuertos) & "', " & _
                    "PLAYER_POINTS = '" & CStr(.PlayerPoints) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
End Sub

Private Sub SaveUserFactionsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user factions into DB
'***************************************************

    With UserList(UserIndex).Faccion
                
        Dim Sql As String
        
        If NewChar Then
            Sql = _
                "INSERT INTO USER_FACTION VALUES ('" & _
                    CStr(ID) & "','" & _
                    CStr(.ArmadaReal) & "','" & _
                    CStr(.FuerzasCaos) & "','" & _
                    CStr(.CiudadanosMatados) & "','" & _
                    CStr(.CriminalesMatados) & "','" & _
                    CStr(.RecibioArmaduraCaos) & "','" & _
                    CStr(.RecibioArmaduraReal) & "','" & _
                    CStr(.RecibioExpInicialCaos) & "','" & _
                    CStr(.RecibioExpInicialReal) & "','" & _
                    CStr(.RecompensasCaos) & "','" & _
                    CStr(.RecompensasReal) & "','" & _
                    CStr(.Reenlistadas) & "','" & _
                    CStr(.NivelIngreso) & "','" & _
                    .FechaIngreso & "','" & _
                    CStr(.MatadosIngreso) & "','" & _
                    CStr(.NextRecompensa) & "','" & _
                    CStr(IIf(UserList(UserIndex).flags.Privilegios And PlayerType.RoyalCouncil, "1", "0")) & "','" & _
                    CStr(IIf(UserList(UserIndex).flags.Privilegios And PlayerType.ChaosCouncil, "1", "0")) & "', " & _
                    "'' " & _
                ")"
        Else
            Sql = _
                "UPDATE USER_FACTION SET " & _
                    "ARMY = '" & CStr(.ArmadaReal) & "', " & _
                    "CHAOS = '" & CStr(.FuerzasCaos) & "', " & _
                    "CITY_KILLED = '" & CStr(.CiudadanosMatados) & "', " & _
                    "CRI_KILLED = '" & CStr(.CriminalesMatados) & "', " & _
                    "CHAOS_ARMOUR_GIVEN = '" & CStr(.RecibioArmaduraCaos) & "', " & _
                    "ARMY_ARMOUR_GIVEN = '" & CStr(.RecibioArmaduraReal) & "', " & _
                    "CHAOS_EXP_GIVEN = '" & CStr(.RecibioExpInicialCaos) & "', " & _
                    "ARMY_EXP_GIVEN = '" & CStr(.RecibioExpInicialReal) & "', " & _
                    "CHAOS_REWARD_GIVEN = '" & CStr(.RecompensasCaos) & "', " & _
                    "ARMY_REWARD_GIVEN = '" & CStr(.RecompensasReal) & "', " & _
                    "NUM_SIGNS = '" & CStr(.Reenlistadas) & "', " & _
                    "SIGNING_LEVEL = '" & CStr(.NivelIngreso) & "', " & _
                    "SIGNING_DATE = '" & CStr(.FechaIngreso) & "', " & _
                    "SIGNING_KILLED = '" & CStr(.MatadosIngreso) & "', " & _
                    "NEXT_REWARD = '" & CStr(.NextRecompensa) & "', " & _
                    "ROYAL_COUNCIL = '" & CStr(IIf(UserList(UserIndex).flags.Privilegios And PlayerType.RoyalCouncil, "1", "0")) & "', " & _
                    "CHAOS_COUNCIL = '" & CStr(IIf(UserList(UserIndex).flags.Privilegios And PlayerType.ChaosCouncil, "1", "0")) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
End Sub

Private Sub SaveUserInventoryDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user inventory into DB
'***************************************************

    With UserList(UserIndex).Invent
        
        Dim Sql As String
        
        ' Delete previous
        If Not NewChar Then
            Sql = _
                "DELETE FROM USER_INVENTORY " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
                
            Call ExecuteSql(Sql)
        End If
        
        ' Store actual
        Dim Slot As Long
        For Slot = 1 To MAX_INVENTORY_SLOTS
            
            With .Object(Slot)
                If .ObjIndex <> 0 Then
                    Sql = _
                        "INSERT INTO USER_INVENTORY VALUES ('" & _
                            CStr(ID) & "','" & _
                            CStr(Slot) & "','" & _
                            CStr(.ObjIndex) & "','" & _
                            CStr(.Amount) & "','" & _
                            CStr(.Equipped) & "' " & _
                        ")"
                    
                    Call ExecuteSql(Sql)
                End If
            End With
        Next Slot
    End With
End Sub

Private Sub SaveUserBankDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user bank inventory into DB
'***************************************************

    With UserList(UserIndex).BancoInvent
        
        Dim Sql As String
        
        ' Delete previous
        If Not NewChar Then
            Sql = _
                "DELETE FROM USER_BANK " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
                
            Call ExecuteSql(Sql)
        End If
        
        ' Store actual
        Dim Slot As Long
        For Slot = 1 To MAX_BANCOINVENTORY_SLOTS
            
            With .Object(Slot)
                If .ObjIndex <> 0 Then
                    Sql = _
                        "INSERT INTO USER_BANK VALUES ('" & _
                            CStr(ID) & "','" & _
                            CStr(Slot) & "','" & _
                            CStr(.ObjIndex) & "','" & _
                            CStr(.Amount) & "' " & _
                        ")"
                    
                    Call ExecuteSql(Sql)
                End If
            End With
        Next Slot
    End With
End Sub

Private Sub SaveUserSpellsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user spells into DB
'***************************************************

    With UserList(UserIndex).Stats
        
        Dim Sql As String
        
        ' Delete previous
        If Not NewChar Then
            Sql = _
                "DELETE FROM USER_SPELLS " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
                
            Call ExecuteSql(Sql)
        End If
        
        ' Store actual
        Dim Slot As Long
        For Slot = 1 To MAXUSERHECHIZOS
            If .UserHechizos(Slot) <> 0 Then
                Sql = _
                    "INSERT INTO USER_SPELLS VALUES ('" & _
                        CStr(ID) & "','" & _
                        CStr(Slot) & "','" & _
                        CStr(.UserHechizos(Slot)) & "' " & _
                    ")"
                
                Call ExecuteSql(Sql)
            End If
        Next Slot
    End With
End Sub

Private Sub SaveUserSkillsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user skills into DB
'***************************************************

    With UserList(UserIndex).Stats
        
        Dim Sql As String
        
        ' Delete previous
        If Not NewChar Then
            Sql = _
                "DELETE FROM USER_SKILLS " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
                
            Call ExecuteSql(Sql)
        End If
        
        ' Store actual
        Dim Skill As Long
        For Skill = 1 To NUMSKILLS
            If (.UserSkills(Skill) <> 0) Or (.ExpSkills(Skill) <> 0) Then
                Sql = _
                    "INSERT INTO USER_SKILLS VALUES ('" & _
                        CStr(ID) & "','" & _
                        CStr(Skill) & "','" & _
                        CStr(.UserSkills(Skill)) & "','" & _
                        CStr(.EluSkills(Skill)) & "','" & _
                        CStr(.ExpSkills(Skill)) & "' " & _
                    ")"
                
                Call ExecuteSql(Sql)
            End If
        Next Skill
    End With
End Sub

Private Sub SaveUserPetsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user pets into DB
'***************************************************

    With UserList(UserIndex)
        
        Dim Sql As String
        
        ' Delete previous
        If Not NewChar Then
            Sql = _
                "DELETE FROM USER_PETS " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
                
            Call ExecuteSql(Sql)
        End If
        
        ' Store actual
        Dim index As Long
        Dim StorePet As Boolean
        For index = 1 To MAXMASCOTAS
            
            StorePet = False
            If (.MascotasIndex(index) <> 0) Then
                ' Don't save summons
                StorePet = (Npclist(.MascotasIndex(index)).Contadores.TiempoExistencia = 0)
            ElseIf (.MascotasType(index) <> 0) Then
                StorePet = True
            End If
            
            If StorePet Then
                Sql = _
                    "INSERT INTO USER_PETS VALUES ('" & _
                        CStr(ID) & "','" & _
                        CStr(index) & "','" & _
                        CStr(.MascotasType(index)) & "','" & _
                        CStr(.MascotasLife(index)) & "' " & _
                    ")"
                    
                Call ExecuteSql(Sql)
            End If
        Next index
    End With
End Sub

Private Sub SaveUserReputationDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user reputation into DB
'***************************************************

    With UserList(UserIndex).Reputacion
                
        Dim Sql As String
        
        If NewChar Then
            Sql = _
                "INSERT INTO USER_REPUTATION VALUES ('" & _
                    CStr(ID) & "','" & _
                    CStr(.AsesinoRep) & "','" & _
                    CStr(.BandidoRep) & "','" & _
                    CStr(.BurguesRep) & "','" & _
                    CStr(.LadronesRep) & "','" & _
                    CStr(.NobleRep) & "','" & _
                    CStr(.PlebeRep) & "' " & _
                ")"
        Else
            Sql = _
                "UPDATE USER_REPUTATION SET " & _
                    "ASSASIN ='" & CStr(.AsesinoRep) & "', " & _
                    "BANDIT ='" & CStr(.BandidoRep) & "', " & _
                    "BOURGEOIS ='" & CStr(.BurguesRep) & "', " & _
                    "THIEF ='" & CStr(.LadronesRep) & "', " & _
                    "NOBLE ='" & CStr(.NobleRep) & "', " & _
                    "RABBLE ='" & CStr(.PlebeRep) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
End Sub

Private Sub SaveUserInfoDB(ByVal UserIndex As Integer, ByVal NewChar As Boolean, _
    ByVal SaveTimeOnline As Boolean, ByRef Password As String)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user info into DB
'***************************************************
    
    With UserList(UserIndex)
    
#If ConUpTime Then
        If SaveTimeOnline Then
            Dim TempDate As Date
            TempDate = Now - .LogOnTime
            .LogOnTime = Now
            .UpTime = .UpTime + (Abs(Day(TempDate) - 30) * 24 * 3600) + Hour(TempDate) * 3600 + Minute(TempDate) * 60 + Second(TempDate)
        End If
#End If

        Dim Sql As String

        If NewChar Then
            Sql = _
                "INSERT INTO USER_INFO VALUES ('" & _
                    "0','" & _
                    .Name & "','" & _
                    .email & "','" & _
                    Password & "','" & _
                    CStr(.Genero) & "','" & _
                    CStr(.raza) & "','" & _
                    CStr(.clase) & "','" & _
                    CStr(.Hogar) & "','" & _
                    .desc & "','" & _
                    CStr(.Counters.Pena) & "','" & _
                    CStr(.Counters.AsignedSkills) & "','" & _
                    CStr(.Char.heading) & "','" & _
                    CStr(.OrigChar.Head) & "','" & _
                    CStr(.Char.body) & "','" & _
                    CStr(.Char.WeaponAnim) & "','" & _
                    CStr(.Char.ShieldAnim) & "','" & _
                    CStr(.Char.CascoAnim) & "','" & _
                    CStr(.UpTime) & "','" & _
                    CStr(.ip) & "','" & _
                    CStr(.Pos.Map & "-" & .Pos.X & "-" & .Pos.Y) & "','"
            Sql = Sql & _
                    CStr(.Invent.WeaponEqpSlot) & "','" & _
                    CStr(.Invent.ArmourEqpSlot) & "','" & _
                    CStr(.Invent.CascoEqpSlot) & "','" & _
                    CStr(.Invent.EscudoEqpSlot) & "','" & _
                    CStr(.Invent.BarcoSlot) & "','" & _
                    CStr(.Invent.MunicionEqpSlot) & "','" & _
                    CStr(.Invent.MochilaEqpSlot) & "','" & _
                    CStr(.Invent.AnilloEqpSlot) & "','" & _
                    CStr(.GuildIndex) & "','" & _
                    "0" & "', '" & _
                    "" & "', '" & _
                    "0" & "', '" & _
                    "1" & "', '" & _
                    "0" & "' " & _
                ")"
        Else
            Sql = _
                "UPDATE USER_INFO SET " & _
                    "NAME ='" & .Name & "', " & _
                    "EMAIL ='" & .email & "', " & _
                    "GENDER ='" & CStr(.Genero) & "', " & _
                    "RACE ='" & CStr(.raza) & "', " & _
                    "CLASS ='" & CStr(.clase) & "', " & _
                    "HOME ='" & CStr(.Hogar) & "', " & _
                    "DESCRIP ='" & .desc & "', " & _
                    "PUNISHMENT ='" & CStr(.Counters.Pena) & "', " & _
                    "SKILLS_ASSIGNED ='" & CStr(.Counters.AsignedSkills) & "', " & _
                    "HEADING ='" & CStr(.Char.heading) & "', " & _
                    "HEAD ='" & CStr(.OrigChar.Head) & "', "
                    
            If .flags.Muerto = 0 Then
                If .Char.body <> 0 Then
                    Sql = Sql & _
                        "BODY ='" & CStr(.Char.body) & "', "
                End If
            End If
                    
            Sql = Sql & _
                    "WEAPON_ANIM ='" & CStr(.Char.WeaponAnim) & "', " & _
                    "SHIELD_ANIM ='" & CStr(.Char.ShieldAnim) & "', " & _
                    "HELMET_ANIM ='" & CStr(.Char.CascoAnim) & "', " & _
                    "UP_TIME ='" & CStr(.UpTime) & "', " & _
                    "LAST_IP ='" & CStr(.ip) & "', " & _
                    "LAST_POS ='" & CStr(.Pos.Map & "-" & .Pos.X & "-" & .Pos.Y) & "', " & _
                    "WEAPON_SLOT ='" & CStr(.Invent.WeaponEqpSlot) & "', " & _
                    "ARMOUR_SLOT ='" & CStr(.Invent.ArmourEqpSlot) & "', " & _
                    "HELMET_SLOT ='" & CStr(.Invent.CascoEqpSlot) & "', " & _
                    "SHIELD_SLOT ='" & CStr(.Invent.EscudoEqpSlot) & "', " & _
                    "BOAT_SLOT ='" & CStr(.Invent.BarcoSlot) & "', " & _
                    "MUNITION_SLOT ='" & CStr(.Invent.MunicionEqpSlot) & "', " & _
                    "SACKPACK_SLOT ='" & CStr(.Invent.MochilaEqpSlot) & "', " & _
                    "RING_SLOT ='" & CStr(.Invent.AnilloEqpSlot) & "', " & _
                    "TRAINNING_TIME ='" & CStr(.trainningData.trainningTime) & "', " & _
                    "GUILD_INDEX ='" & CStr(.GuildIndex) & "', " & _
                    "REQUESTING_GUILD ='" & CStr(.AspiranteA) & "', " & _
                    "BANNED ='" & CStr(.flags.Ban) & "' " & _
                "WHERE ID_USER = '" & CStr(.ID) & "' "
        End If

        Call ExecuteSql(Sql)
        
        ' Retrieve user_id
        If NewChar Then
            Sql = _
                "SELECT MAX(ID_USER) FROM USER_INFO LIMIT 1 "
                
            Dim Rs As Recordset
            Set Rs = ExecuteSql(Sql)
            
            .ID = CLng(Rs.Fields(0))
        End If
    End With
End Sub

Private Sub SaveUserAttributesDB(ByVal UserIndex As Integer, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user Attributes into DB
'***************************************************
    With UserList(UserIndex)
                
        Dim Sql As String
        
        If NewChar Then
            Sql = _
                "INSERT INTO USER_ATTRIBUTES VALUES ('" & _
                    CStr(.ID) & "','" & _
                    CStr(.Stats.UserAtributos(eAtributos.Fuerza)) & "','" & _
                    CStr(.Stats.UserAtributos(eAtributos.Agilidad)) & "','" & _
                    CStr(.Stats.UserAtributos(eAtributos.Inteligencia)) & "','" & _
                    CStr(.Stats.UserAtributos(eAtributos.Carisma)) & "','" & _
                    CStr(.Stats.UserAtributos(eAtributos.Constitucion)) & "' " & _
                ")"
        Else
            
            If Not .flags.TomoPocion Then
                Sql = _
                    "UPDATE USER_ATTRIBUTES SET " & _
                        "STRENGHT ='" & CStr(.Stats.UserAtributos(eAtributos.Fuerza)) & "'," & _
                        "DEXERITY ='" & CStr(.Stats.UserAtributos(eAtributos.Agilidad)) & "'," & _
                        "INTELLIGENCE ='" & CStr(.Stats.UserAtributos(eAtributos.Inteligencia)) & "'," & _
                        "CHARISM ='" & CStr(.Stats.UserAtributos(eAtributos.Carisma)) & "'," & _
                        "HEALTH ='" & CStr(.Stats.UserAtributos(eAtributos.Constitucion)) & "' " & _
                    "WHERE ID_USER = '" & CStr(.ID) & "' "
            Else
                Sql = _
                    "UPDATE USER_ATTRIBUTES SET " & _
                        "STRENGHT ='" & CStr(.Stats.UserAtributosBackUP(eAtributos.Fuerza)) & "'," & _
                        "DEXERITY ='" & CStr(.Stats.UserAtributosBackUP(eAtributos.Agilidad)) & "'," & _
                        "INTELLIGENCE ='" & CStr(.Stats.UserAtributosBackUP(eAtributos.Inteligencia)) & "'," & _
                        "CHARISM ='" & CStr(.Stats.UserAtributosBackUP(eAtributos.Carisma)) & "'," & _
                        "HEALTH ='" & CStr(.Stats.UserAtributosBackUP(eAtributos.Constitucion)) & "' " & _
                    "WHERE ID_USER = '" & CStr(.ID) & "' "
            End If
        End If
        
        Call ExecuteSql(Sql)
    End With
End Sub

Private Sub SaveUserPrivateMsjDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 14/09/2012
'Last Modification: -
'Saves user private messaje into DB
'***************************************************

    With UserList(UserIndex)
        
        Dim Sql As String
        
        ' Delete previous
        Call DeleteUserPrivateMsjDB(UserID, 0)
        
        ' Store actual
        Dim Slot As Long
        Dim CurrentSlot As Byte
        For Slot = 1 To MAX_PRIVATE_MESSAGES
            
            With .Mensajes(Slot)
                If LenB(.Contenido) <> 0 Then
                    CurrentSlot = CurrentSlot + 1
                    
                    Sql = _
                        "INSERT INTO USER_MESSAGES VALUES ('" & _
                            CStr(UserID) & "','" & _
                            CStr(CurrentSlot) & "','" & _
                            CStr(.Contenido) & "','" & _
                            CStr(IIf(.Nuevo, 1, 0)) & "' " & _
                        ")"
                    
                    Call ExecuteSql(Sql)
                
                End If
            End With
        Next Slot
    End With
End Sub

Public Sub DeleteUserPrivateMsjDB(ByVal UserID As Long, ByVal MpIndex As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 14/09/2012
'Last Modification: -
'Deletes user private messaje from DB and reorder index.
'***************************************************
        
    Dim Sql As String
    
    ' Delete previous
    Sql = _
        "DELETE FROM USER_MESSAGES " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    If MpIndex <> 0 Then
        Sql = Sql & _
            "AND MSG_INDEX = '" & CStr(MpIndex) & "' "
    End If
    
    Call ExecuteSql(Sql)
    
    ' Reorder (Not necesary if it's last one)
    If MpIndex <> 0 And MpIndex <> MAX_PRIVATE_MESSAGES Then
        Sql = _
            "UPDATE " & _
                "USER_MESSAGES " & _
            "SET " & _
                "MSG_INDEX = MSG_INDEX - 1 " & _
            "WHERE ID_USER = '" & CStr(UserID) & "' " & _
                "AND MSG_INDEX > '" & CStr(MpIndex) & "' "
                
        Call ExecuteSql(Sql)
    End If
End Sub

Public Sub SaveCriticEventDB(ByRef sEvent As String)
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Saves critic event in DB.
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO CRITIC_EVENTS VALUES ('" & _
            "0" & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "', " & _
            sEvent & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description)
End Sub

Public Sub SaveUserConnectEventDB(ByRef UserName As String, ByVal UserIndex As Integer, ByRef sEvent As String, _
    ByRef UserIP As String)
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Saves user connection/disconnection event in DB.
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO USER_CONECTIONS VALUES ('" & _
            "0" & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "', '" & _
            UserName & "', '" & _
            CStr(UserIndex) & "', '" & _
            sEvent & "', '" & _
            UserIP & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description)
End Sub

Public Function GetCharInfo(ByRef UserName As String, ByRef UserID As Long, _
    ByRef Password As String, ByRef Banned As Boolean) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Get main user info from DB. Returns false if no user name matches.
'***************************************************
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_USER, " & _
            "BANNED, " & _
            "PASSWORD " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE UPPER(NAME) = '" & UCase$(UserName) & "' "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    With Rs
        If Not .EOF Then
            UserID = CLng(.Fields("ID_USER"))
            Password = CStr(.Fields("PASSWORD"))
            Banned = (CByte(.Fields("BANNED")) = 1)
            
            GetCharInfo = True
        End If
    End With
End Function

Public Sub SetUserLoggedStateDB(ByVal UserID As Long, ByVal State As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Sets user logged state.
'***************************************************
    Dim Sql As String
    Sql = _
        "UPDATE USER_INFO SET " & _
            "LOGGED = '" & CStr(State) & "' " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
        
    Call ExecuteSql(Sql)
    
End Sub

Public Function GetUserID(ByRef sUserName As String) As Long
'***************************************************
'Author: ZaMa
'Creation Date: 07/09/2012
'Last Modification: -
'Returns user DB ID
'***************************************************
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_USER " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE UPPER(NAME) ='" & UCase$(Left$(sUserName, 20)) & "' "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    If Not Rs.EOF Then
        GetUserID = CLng(Rs.Fields("ID_USER"))
    End If
End Function

Public Function GetUserPass(ByRef sUserName As String) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns user DB Pass
'***************************************************
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "PASSWORD " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE UPPER(NAME) ='" & UCase$(sUserName) & "' "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    If Not Rs.EOF Then
        GetUserPass = CLng(Rs.Fields("PASSWORD"))
    End If
End Function

Public Function GetCharData(ByRef sTable As String, ByRef sField As String, _
    ByVal UserID As Long) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field
'***************************************************
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sField & " " & _
        "FROM " & _
            sTable & " " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    If Not Rs.EOF Then
        GetCharData = CStr(Rs.Fields(sField))
    End If
End Function

Public Function GetUserNameData(ByRef sTable As String, ByRef sField As String, _
    ByRef UserName As String) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field with user name.
'***************************************************
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sField & " " & _
        "FROM " & _
            sTable & " " & _
        "WHERE UPPER(NAME) ='" & UCase$(UserName) & "' "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    If Not Rs.EOF Then
        GetUserNameData = CStr(Rs.Fields(sField))
    End If
End Function

Public Function GetCharDataWithName(ByRef sTable As String, ByRef sField As String, _
    ByRef UserName As String) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field
'***************************************************
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sTable & "." & sField & " " & _
        "FROM " & _
            sTable & ", " & _
            "USER_INFO " & _
        "WHERE USER_INFO.ID_USER = " & sTable & ".ID_USER " & _
            "AND UPPER(USER_INFO.NAME) = '" & UCase$(UserName) & "' "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    If Not Rs.EOF Then
        GetCharDataWithName = CStr(Rs.Fields(sField))
    End If
End Function

Public Sub UpdateCharData(ByRef sTable As String, ByRef sField As String, _
    ByVal UserID As Long, ByRef sNewValue As String, Optional ByVal UseQuotes As Boolean = True)
'***************************************************
'Author: ZaMa
'Creation Date: 07/09/2012
'Last Modification: -
'Updates a char field
'***************************************************
    
    Dim sValue As String
    If UseQuotes Then
        sValue = "'" & sNewValue & "'"
    Else
        sValue = sNewValue
    End If
    
    Dim Sql As String
    Sql = _
        "UPDATE " & sTable & " SET " & _
            sField & " = " & sValue & " " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
        
    Call ExecuteSql(Sql)
End Sub

Public Sub UpdateCharInfo(ByRef sField As String, _
    ByRef sUserName As String, ByRef sNewValue As String)
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Updates a char field of user_info table
'***************************************************
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_INFO SET " & _
            sField & " = '" & sNewValue & "' " & _
        "WHERE UPPER(NAME) ='" & UCase$(sUserName) & "' "
        
    Call ExecuteSql(Sql)
End Sub

Public Sub UpdateCharSkills(ByVal UserID As Long, ByVal Skill As Byte, _
    ByVal SkillAmount As Byte, ByVal EluSkills As Long, ByVal ExpSkills As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Updates a char given skill
'***************************************************
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_SKILLS SET " & _
            "AMOUNT = '" & CStr(SkillAmount) & "', " & _
            "SKILL_EXP_NEXT_LEVEL = '" & CStr(EluSkills) & "', " & _
            "SKILL_EXP = '" & CStr(ExpSkills) & "' " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' " & _
            "AND SKILL ='" & CStr(Skill) & "' "
        
    Call ExecuteSql(Sql)
    
End Sub

Public Sub AddPunishmentDB(ByVal UserID As Long, ByRef PunisherName As String, ByRef Description As String)
'***************************************************
'Author: ZaMa
'Creation Date: 11/08/2012
'Last Modification: -
'Saves user punishment into DB
'***************************************************
                
    Dim Sql As String
    Sql = _
        "INSERT INTO USER_PUNISHMENT VALUES ('" & _
            "0','" & _
            CStr(UserID) & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "','" & _
            PunisherName & "','" & _
            Left$(Description, 100) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
End Sub

Public Sub ExpellFromCouncilDB(ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Expells user from royal and chaos council
'***************************************************
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_FACTION SET " & _
            "ROYAL_COUNCIL = '0', " & _
            "CHAOS_COUNCIL = '0' " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
        
    Call ExecuteSql(Sql)
    
End Sub

Public Sub SendUserPunishments(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Sends user punishments list
'***************************************************

    Dim Sql As String
    Sql = _
        "SELECT " & _
            "PUNISHER_NAME, " & _
            "EVENT_DATE, " & _
            "EVENT_TIME, " & _
            "DESCRIP " & _
        "FROM " & _
            "USER_PUNISHMENT " & _
        "WHERE " & _
            "ID_USER = '" & CStr(UserID) & "' " & _
        "ORDER BY " & _
            "ID_PUNISHMENT "
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    Dim NumPunishment As Integer
    With Rs
        While Not .EOF
            
            NumPunishment = NumPunishment + 1
            Call WriteConsoleMsg(UserIndex, _
                NumPunishment & " - " & CStr(.Fields("PUNISHER_NAME")) & ": " & _
                CStr(.Fields("DESCRIP")) & " " & _
                Format(.Fields("EVENT_DATE"), "dd/mm/yyyy") & " " & _
                CStr(.Fields("EVENT_TIME")), FontTypeNames.FONTTYPE_INFO)
        
            .MoveNext
        Wend
    End With
    
    If NumPunishment = 0 Then
        Call WriteConsoleMsg(UserIndex, "Sin prontuario..", FontTypeNames.FONTTYPE_INFO)
    End If
End Sub

Public Function GetUserPunishmentDB(ByVal UserID As Long, ByVal PunishmentIndex As Byte, ByRef PunishmentDescrip As String) As Long
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Returns user punishment ID and descrip
'***************************************************
    
    ' Invalid Index
    If PunishmentIndex <= 0 Then Exit Function
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_PUNISHMENT, " & _
            "DESCRIP " & _
        "FROM " & _
            "USER_PUNISHMENT " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' " & _
        "ORDER BY " & _
            "ID_PUNISHMENT " & _
        "LIMIT 1 " & _
        "OFFSET " & CStr(PunishmentIndex - 1)
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    If Not Rs.EOF Then
        PunishmentDescrip = CStr(Rs.Fields("DESCRIP"))
        GetUserPunishmentDB = CLng(Rs.Fields("ID_PUNISHMENT"))
    End If
    
End Function

Public Sub UpdateUserPunishmentDB(ByVal UserID As Long, ByVal PunishmentID As Long, ByRef NewPunishmentDescrip As String)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Updates user punishment index descrip.
'***************************************************

    Dim Sql As String
    Sql = _
        "UPDATE " & _
            "USER_PUNISHMENT " & _
        "SET " & _
            "DESCRIP ='" & Left$(NewPunishmentDescrip, 100) & "' " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' " & _
            "AND ID_PUNISHMENT ='" & CStr(PunishmentID) & "' "

    Call ExecuteSql(Sql)
End Sub

Public Sub UpdateUserNameDB(ByVal UserID As Long, ByRef newName As String, ByVal BanFlag As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Updates user's name set ban flag.
'***************************************************

    Dim Sql As String
    Sql = _
        "UPDATE " & _
            "USER_INFO " & _
        "SET " & _
            "NAME ='" & Left$(newName, 20) & "', " & _
            "BANNED ='" & CStr(BanFlag) & "' " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' "

    Call ExecuteSql(Sql)

End Sub

Public Sub ExpellUserFromFactionDB(ByVal UserID As Long, ByRef FactionField As String, ByRef Expeller As String, _
    ByRef sNumSigns As String)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Expells user from given faction.
'***************************************************

    Dim Sql As String
    Sql = _
        "UPDATE " & _
            "USER_FACTION " & _
        "SET " & _
            FactionField & "= '0', " & _
            "NUM_SIGNS = " & sNumSigns & ", " & _
            "EXPELLER = " & Expeller & " " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' "

    Call ExecuteSql(Sql)

End Sub

Public Sub SendUserMessagesDB(ByVal UserIndex As Integer, ByVal UserID As Long, _
    ByRef UserName As String, ByVal MpIndex As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 13/09/2012
'Last Modification: -
'Sends given user private messages
'***************************************************
    
    ' Invalid Index
    If MpIndex < 0 Or MpIndex > MAX_PRIVATE_MESSAGES Then Exit Sub
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "MESSAGE, " & _
            "MSG_INDEX, " & _
            "UNREAD " & _
        "FROM " & _
            "USER_MESSAGES " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' "
    
    If MpIndex <> 0 Then
        Sql = Sql & _
            "AND INDEX = '" & CStr(MpIndex) & "' "
    Else
        Sql = Sql & _
            "ORDER BY " & _
                "INDEX "
    End If
        
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    Call WriteConsoleMsg(UserIndex, "Mensajes privados de " & UserName & ":", FontTypeNames.FONTTYPE_INFOBOLD)
    
    With Rs
        
        If .EOF Then
            If MpIndex = 0 Then
                Call WriteConsoleMsg(UserIndex, "El usuario " & UserName & " no tiene mensajes privados.", FontTypeNames.FONTTYPE_INFO)
            Else
                Call EnviarMensaje(UserIndex, MpIndex, "VACIO", False)
            End If
        Else
            While Not Rs.EOF
                Call EnviarMensaje(UserIndex, CByte(Rs.Fields("INDEX")), _
                    CStr(Rs.Fields("MESSAGE")), CByte(Rs.Fields("UNREAD")) = 1)
                    
                .MoveNext
            Wend
        End If
    End With
End Sub

Public Sub AddUserPrivateMsjDB(ByVal UserID As Long, ByRef Message As String)
'***************************************************
'Author: ZaMa
'Creation Date: 13/09/2012
'Last Modification: -
'Adds private messages to given user, If exceeds limit, deletes first one and reorders.
'***************************************************
    
    ' Last index
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "MAX(INDEX) AS LAST_INDEX " & _
        "FROM " & _
            "USER_MESSAGES " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
            
            
    Dim Rs As Recordset
    Set Rs = ExecuteSql(Sql)
    
    Dim MpIndex As Byte
    If Not Rs.EOF Then
         MpIndex = CByte(Rs.Fields("LAST_INDEX"))
    End If
    
    ' Delete the first
    If MpIndex = MAX_PRIVATE_MESSAGES Then
        Call DeleteUserPrivateMsjDB(UserID, 1)
    Else
        MpIndex = MpIndex + 1
    End If
    
    Sql = _
        "INSERT INTO USER_MESSAGES VALUES ('" & _
            CStr(UserID) & "','" & _
            CStr(MpIndex) & "','" & _
            Left$(Message, 100) & "','" & _
            "1' " & _
        ")"
        
    Call ExecuteSql(Sql)
    
End Sub

Public Sub SaveErrorDB(ByRef sError As String)
'***************************************************
'Author: ZaMa
'Creation Date: 29/10/2012
'Last Modification: -
'Saves error in DB.
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO ERRORES VALUES ('" & _
            "0" & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "', " & _
            sError & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description)
End Sub

Public Sub SaveStatictisDB(ByVal UserID As Long, ByRef sDescrip As String)
'***************************************************
'Author: ZaMa
'Creation Date: 11/10/2012
'Last Modification: -
'Saves statictics in DB.
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO STATICTICS VALUES ('" & _
            "0" & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "', " & _
            CStr(UserID) & "', " & _
            sDescrip & "' " & _
        ")"
    
    Call ExecuteSql(Sql)

    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description)
End Sub

Public Sub UpdateCharGuildRequest(ByRef sUserName As String, ByRef sRejectDetail As String)
'***************************************************
'Author: ZaMa
'Creation Date: 15/10/2012
'Last Modification: -
'Updates a char guild request info.
'***************************************************
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_INFO SET " & _
            "GUILD_REJECT_DETAIL = '" & sRejectDetail & "', " & _
            "REQUESTING_GUILD = '0' " & _
        "WHERE UPPER(NAME) ='" & UCase$(sUserName) & "' "
        
    Call ExecuteSql(Sql)
End Sub

Public Sub SaveUserBanDetailDB(ByVal UserID As Long, ByRef sBanedBy As String, ByRef sDetail As String)
'***************************************************
'Author: ZaMa
'Creation Date: 17/10/2012
'Last Modification: -
'Saves user ban detail in DB.
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO STATICTICS VALUES ('" & _
            "0" & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "', " & _
            CStr(UserID) & "', " & _
            Left$(sBanedBy, 30) & "' " & _
            Left$(sDetail, 50) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)

    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description)
End Sub

