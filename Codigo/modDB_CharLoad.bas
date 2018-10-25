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

Public Sub LoadUserInfoDBOld(ByVal UserIndex As Integer, ByRef Name As String, ByRef UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads general char info from DB
'***************************************************
On Error GoTo ErrHandler
  
#If USE_DB = 1 Then
    Dim Sql As String
                     
    Sql = _
        "SELECT " & _
            "UINF.ID_USER, " & _
            "UINF.NAME, " & _
            "UINF.GENDER, " & _
            "UINF.EMAIL, " & _
            "UINF.RACE, " & _
            "UINF.CLASS, " & _
            "UINF.HOME, " & _
            "UINF.DESCRIP, " & _
            "UINF.PUNISHMENT, " & _
            "UINF.HEADING, " & _
            "UINF.HEAD, " & _
            "UINF.BODY, " & _
            "UINF.WEAPON_ANIM, " & _
            "UINF.SHIELD_ANIM, " & _
            "UINF.HELMET_ANIM, " & _
            "UINF.UP_TIME, " & _
            "UINF.LAST_POS, " & _
            "UINF.WEAPON_SLOT, " & _
            "UINF.ARMOUR_SLOT, " & _
            "UINF.HELMET_SLOT, "
    Sql = Sql & _
            "UINF.SHIELD_SLOT, " & _
            "UINF.BOAT_SLOT, " & _
            "UINF.MUNITION_SLOT, " & _
            "UINF.SACKPACK_SLOT, " & _
            "UINF.RING_SLOT, " & _
            "UINF.TRAINNING_TIME, " & _
            "USTAT.ORO," & _
            "USTAT.ORO_BANCO," & _
            "USTAT.HP_MAX," & _
            "USTAT.HP_MIN," & _
            "USTAT.STAMINA_MAX," & _
            "USTAT.STAMINA_MIN," & _
            "USTAT.MANA_MAX," & _
            "USTAT.MANA_MIN," & _
            "USTAT.HIT_MAX," & _
            "USTAT.HIT_MIN,"
    Sql = Sql & _
            "USTAT.AGUA_MAX," & _
            "USTAT.AGUA_MIN," & _
            "USTAT.HAMBRE_MAX," & _
            "USTAT.HAMBRE_MIN," & _
            "USTAT.SKILLS," & _
            "USTAT.EXP," & _
            "USTAT.NIVEL," & _
            "USTAT.EXP_NEXT," & _
            "USTAT.USERS_KILLED, " & _
            "USTAT.NPCS_KILLED, " & _
            "USTAT.MASTERY_POINTS, " & _
            "USTAT.DUELOS_GANADOS, " & _
            "USTAT.DUELOS_PERDIDOS, " & _
            "USTAT.ORO_DUELOS, " & _
            "UINF.GUILD_INDEX, " & _
            "UINF.REQUESTING_GUILD, " & _
            "UINF.GUILD_REJECT_DETAIL, "
    Sql = Sql & _
            "UFLAG.MUERTO, " & _
            "UFLAG.ESCONDIDO, " & _
            "UFLAG.HAMBRE, " & _
            "UFLAG.SED, " & _
            "UFLAG.DESNUDO, " & _
            "UFLAG.BAN, " & _
            "UFLAG.NAVEGANDO, " & _
            "UFLAG.ENVENENADO, " & _
            "UFLAG.PARALIZADO, " & _
            "UFLAG.LAST_MAP, " & _
            "UFLAG.LAST_TAMED_PET, "
    Sql = Sql & _
            "UATTR.STRENGHT, " & _
            "UATTR.DEXERITY, " & _
            "UATTR.INTELLIGENCE, " & _
            "UATTR.CHARISM, " & _
            "UATTR.HEALTH, "
    Sql = Sql & _
            "UREP.ASSASIN, " & _
            "UREP.BANDIT, " & _
            "UREP.BOURGEOIS, " & _
            "UREP.THIEF, " & _
            "UREP.NOBLE, " & _
            "UREP.RABBLE, "
    Sql = Sql & _
            "UFACT.ARMY, " & _
            "UFACT.CHAOS, " & _
            "UFACT.CITY_KILLED, " & _
            "UFACT.CRI_KILLED, " & _
            "UFACT.CHAOS_ARMOUR_GIVEN, " & _
            "UFACT.ARMY_ARMOUR_GIVEN, " & _
            "UFACT.CHAOS_EXP_GIVEN, " & _
            "UFACT.ARMY_EXP_GIVEN, " & _
            "UFACT.CHAOS_REWARD_GIVEN, " & _
            "UFACT.ARMY_REWARD_GIVEN, " & _
            "UFACT.NUM_SIGNS, " & _
            "UFACT.SIGNING_LEVEL, " & _
            "UFACT.SIGNING_DATE, " & _
            "UFACT.SIGNING_KILLED, " & _
            "UFACT.NEXT_REWARD, " & _
            "UFACT.ROYAL_COUNCIL, " & _
            "UFACT.CHAOS_COUNCIL "
    Sql = Sql & _
            "FROM USER_INFO UINF " & _
            "INNER JOIN USER_STATS USTAT " & _
                "ON UINF.ID_USER = USTAT.ID_USER " & _
            "INNER JOIN USER_FLAGS UFLAG " & _
                "ON UINF.ID_USER = UFLAG.ID_USER " & _
            "INNER JOIN USER_ATTRIBUTES UATTR " & _
                "ON UINF.ID_USER = UATTR.ID_USER " & _
            "INNER JOIN USER_REPUTATION UREP " & _
                "ON UINF.ID_USER = UREP.ID_USER " & _
            "INNER JOIN USER_FACTION UFACT " & _
                "ON UINF.ID_USER = UFACT.ID_USER " & _
            "WHERE UINF.NAME = '" & Name & "'"


    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
   
    With UserList(UserIndex)
        If Not rs.EOF Then
        
            UserID = CLng(rs.Fields("ID_USER"))
            .ID = UserID
            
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
                .FechaIngreso = CStr(rs.Fields("SIGNING_DATE"))
                .MatadosIngreso = CInt(rs.Fields("SIGNING_KILLED"))
                .NextRecompensa = CInt(rs.Fields("NEXT_REWARD"))
            End With
            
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
            
            .Counters.Pena = CLng(rs.Fields("PUNISHMENT"))
            
            .Email = CStr(rs.Fields("EMAIL"))
            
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
            .trainningData.startTick = (GetTickCount() And &H7FFFFFFF)
        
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
            
            .GuildIndex = CInt(rs.Fields("GUILD_INDEX"))
            .AspiranteA = CInt(rs.Fields("REQUESTING_GUILD"))
            
            Dim sGuildRejectDetail As String
            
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
            
            Call LoadUserInventoryDB(UserIndex, UserID)

            'Obtiene el indice-objeto del arma
            .Invent.WeaponEqpSlot = CByte(rs.Fields("WEAPON_SLOT"))
            If .Invent.WeaponEqpSlot > 0 Then
                .Invent.WeaponEqpObjIndex = .Invent.Object(.Invent.WeaponEqpSlot).ObjIndex
            End If

            'Obtiene el indice-objeto del armadura
            .Invent.ArmourEqpSlot = CByte(rs.Fields("ARMOUR_SLOT"))
            If .Invent.ArmourEqpSlot > 0 Then
                .Invent.ArmourEqpObjIndex = .Invent.Object(.Invent.ArmourEqpSlot).ObjIndex
                .flags.Desnudo = 0
            Else
                .flags.Desnudo = 1
            End If

            'Obtiene el indice-objeto del escudo
            .Invent.EscudoEqpSlot = CByte(rs.Fields("SHIELD_SLOT"))
            If .Invent.EscudoEqpSlot > 0 Then
                .Invent.EscudoEqpObjIndex = .Invent.Object(.Invent.EscudoEqpSlot).ObjIndex
            End If

            'Obtiene el indice-objeto del casco
            .Invent.CascoEqpSlot = CByte(rs.Fields("HELMET_SLOT"))
            If .Invent.CascoEqpSlot > 0 Then
                .Invent.CascoEqpObjIndex = .Invent.Object(.Invent.CascoEqpSlot).ObjIndex
            End If

            'Obtiene el indice-objeto barco
            .Invent.BarcoSlot = CByte(rs.Fields("BOAT_SLOT"))
            If .Invent.BarcoSlot > 0 Then
                .Invent.BarcoObjIndex = .Invent.Object(.Invent.BarcoSlot).ObjIndex
            End If

            'Obtiene el indice-objeto municion
            .Invent.MunicionEqpSlot = CByte(rs.Fields("MUNITION_SLOT"))
            If .Invent.MunicionEqpSlot > 0 Then
                .Invent.MunicionEqpObjIndex = .Invent.Object(.Invent.MunicionEqpSlot).ObjIndex
            End If

            '[Alejo]
            'Obtiene el indice-objeto anilo
            .Invent.AnilloEqpSlot = CByte(rs.Fields("RING_SLOT"))
            If .Invent.AnilloEqpSlot > 0 Then
                .Invent.AnilloEqpObjIndex = .Invent.Object(.Invent.AnilloEqpSlot).ObjIndex
            End If

            .Invent.MochilaEqpSlot = CByte(rs.Fields("SACKPACK_SLOT"))
            If .Invent.MochilaEqpSlot > 0 Then
                .Invent.MochilaEqpObjIndex = .Invent.Object(.Invent.MochilaEqpSlot).ObjIndex
            End If
    
            ' STATS
            With .Stats
                .GLD = CLng(rs.Fields("ORO"))
                .Banco = CLng(rs.Fields("ORO_BANCO"))
                
                .MaxHp = CInt(rs.Fields("HP_MAX"))
                .MinHp = CInt(rs.Fields("HP_MIN"))
                
                .MaxSta = CInt(rs.Fields("STAMINA_MAX"))
                .MinSta = CInt(rs.Fields("STAMINA_MIN"))
                
                .MaxMan = CInt(rs.Fields("MANA_MAX"))
                .MinMAN = CInt(rs.Fields("MANA_MIN"))
                
                .MaxHit = CInt(rs.Fields("HIT_MAX"))
                .MinHit = CInt(rs.Fields("HIT_MIN"))
                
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
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserInfoDB de modDB_CharLoad.bas")
End Sub

Public Sub LoadUserInfoDB(ByVal UserIndex As Integer, ByRef UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads general char info from DB
'
'Author: IglorioN
'Last Modification: 09/09/2018
'Replaced multiple functions and query's with an stored procedure containing all of them.
'***************************************************
On Error GoTo ErrHandler
  
       
    Dim rs As Recordset
    Dim Cmd As ADODB.Command
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_loadchar"
    
    Cmd.Parameters.Append Cmd.CreateParameter("userID", adInteger, adParamInput, 1, UserID)
    
    Set rs = ExecuteSqlCommand(Cmd)
   
    With UserList(UserIndex)
        If Not rs.EOF Then
        
            'UserID = CLng(rs.Fields("ID_USER"))
            .ID = UserID
            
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
                .FechaIngreso = CStr(rs.Fields("SIGNING_DATE"))
                .MatadosIngreso = CInt(rs.Fields("SIGNING_KILLED"))
                .NextRecompensa = CInt(rs.Fields("NEXT_REWARD"))
            End With
            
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
            
            .Counters.Pena = CLng(rs.Fields("PUNISHMENT"))
            
            .Email = CStr(rs.Fields("EMAIL"))
            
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
            .trainningData.startTick = (GetTickCount() And &H7FFFFFFF)
        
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
            
            .GuildIndex = CInt(rs.Fields("GUILD_INDEX"))
            .AspiranteA = CInt(rs.Fields("REQUESTING_GUILD"))
            
            Dim sGuildRejectDetail As String
            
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
            
            Call LoadUserInventoryDB(UserIndex, UserID)

            'Obtiene el indice-objeto del arma
            .Invent.WeaponEqpSlot = CByte(rs.Fields("WEAPON_SLOT"))
            If .Invent.WeaponEqpSlot > 0 Then
                .Invent.WeaponEqpObjIndex = .Invent.Object(.Invent.WeaponEqpSlot).ObjIndex
            End If

            'Obtiene el indice-objeto del armadura
            .Invent.ArmourEqpSlot = CByte(rs.Fields("ARMOUR_SLOT"))
            If .Invent.ArmourEqpSlot > 0 Then
                .Invent.ArmourEqpObjIndex = .Invent.Object(.Invent.ArmourEqpSlot).ObjIndex
                .flags.Desnudo = 0
            Else
                .flags.Desnudo = 1
            End If

            'Obtiene el indice-objeto del escudo
            .Invent.EscudoEqpSlot = CByte(rs.Fields("SHIELD_SLOT"))
            If .Invent.EscudoEqpSlot > 0 Then
                .Invent.EscudoEqpObjIndex = .Invent.Object(.Invent.EscudoEqpSlot).ObjIndex
            End If

            'Obtiene el indice-objeto del casco
            .Invent.CascoEqpSlot = CByte(rs.Fields("HELMET_SLOT"))
            If .Invent.CascoEqpSlot > 0 Then
                .Invent.CascoEqpObjIndex = .Invent.Object(.Invent.CascoEqpSlot).ObjIndex
            End If

            'Obtiene el indice-objeto barco
            .Invent.BarcoSlot = CByte(rs.Fields("BOAT_SLOT"))
            If .Invent.BarcoSlot > 0 Then
                .Invent.BarcoObjIndex = .Invent.Object(.Invent.BarcoSlot).ObjIndex
            End If

            'Obtiene el indice-objeto municion
            .Invent.MunicionEqpSlot = CByte(rs.Fields("MUNITION_SLOT"))
            If .Invent.MunicionEqpSlot > 0 Then
                .Invent.MunicionEqpObjIndex = .Invent.Object(.Invent.MunicionEqpSlot).ObjIndex
            End If

            '[Alejo]
            'Obtiene el indice-objeto anilo
            .Invent.AnilloEqpSlot = CByte(rs.Fields("RING_SLOT"))
            If .Invent.AnilloEqpSlot > 0 Then
                .Invent.AnilloEqpObjIndex = .Invent.Object(.Invent.AnilloEqpSlot).ObjIndex
            End If

            .Invent.MochilaEqpSlot = CByte(rs.Fields("SACKPACK_SLOT"))
            If .Invent.MochilaEqpSlot > 0 Then
                .Invent.MochilaEqpObjIndex = .Invent.Object(.Invent.MochilaEqpSlot).ObjIndex
            End If
    
            ' STATS
            With .Stats
                .GLD = CLng(rs.Fields("ORO"))
                .Banco = CLng(rs.Fields("ORO_BANCO"))
                
                .MaxHp = CInt(rs.Fields("HP_MAX"))
                .MinHp = CInt(rs.Fields("HP_MIN"))
                
                .MaxSta = CInt(rs.Fields("STAMINA_MAX"))
                .MinSta = CInt(rs.Fields("STAMINA_MIN"))
                
                .MaxMan = CInt(rs.Fields("MANA_MAX"))
                .MinMAN = CInt(rs.Fields("MANA_MIN"))
                
                .MaxHit = CInt(rs.Fields("HIT_MAX"))
                .MinHit = CInt(rs.Fields("HIT_MIN"))
                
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
    
    rs.Close
    Set rs = Nothing
    Set Cmd = Nothing
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserInfoDB de modDB_CharLoad.bas")
End Sub

Private Sub LoadUserInventoryDB(ByVal UserIndex As Integer, ByVal userID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 25/08/2012
'Loads user inventory info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SLOT, " & _
            "OBJ_INDEX, " & _
            "AMOUNT, " & _
            "EQUIPPED " & _
        "FROM " & _
            "USER_INVENTORY " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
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

Public Sub LoadUserQuestInfoDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Loads user quest info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SLOT, " & _
            "QUEST_ID, " & _
            "STAGE_ID, " & _
            "QUEST_TIME, " & _
            "STAGE_TIME, " & _
            "QUEST_TIME_LIMIT, " & _
            "STAGE_TIME_LIMIT, " & _
            "CITIZENS_KILLED, " & _
            "PKS_KILLED, " & _
            "ARMIES_KILLED, " & _
            "CHAOS_KILLED, " & _
            "NPC_KILLED1, " & _
            "NPC_KILLED2, " & _
            "NPC_KILLED3, " & _
            "NPC_KILLED4, " & _
            "NPC_KILLED5, " & _
            "DATE_TIME " & _
        "FROM " & _
            "USER_QUEST_INFO " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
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
Public Sub LoadUserQuestInventoryDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Loads user quest inventory info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SLOT, " & _
            "OBJ_INDEX, " & _
            "AMOUNT " & _
        "FROM " & _
            "USER_QUEST_INVENTORY " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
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

Public Sub LoadUserQuestRecordDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Loads user quest history info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "QUEST_ID " & _
        "FROM " & _
            "USER_QUEST_RECORD " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)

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

#End If ' USE_DB
