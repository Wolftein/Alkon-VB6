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
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE CODES SET " & _
            "CODE = '" & CStr(NumUpdate) & "' " & _
        "WHERE DESCRIP ='" & Descrip & "' "
        
    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateDBCode de modDB_Functions.bas")
End Sub

Public Sub ImportStruct(ByVal actualVersion As Integer, ByVal newVersion As Integer)
On Error GoTo ErrHandler
  
    Dim I As Integer
    
    For I = actualVersion To newVersion
    
    Next I
    
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ImportStruct de modDB_Functions.bas")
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
        ' Quest info
        'Call SaveUserQuestInfoDB(UserIndex, .ID, NewChar)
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
        ' Account Bank
        Call SaveAccountBankDB(UserIndex, NewChar)
        ' Friends
        If .flags.ForeverAlone = 0 Then 'No se guarda nada si no estoy usando el sistema de chat
            Call SaveAccountFriendsDB(UserIndex)
            ' Profile Name
            Call SaveProfileNameDB(.accountId, .ProfileName)
        End If
        
        If Not NewChar Then
            ' Private Messages
            Call SaveUserPrivateMsjDB(UserIndex, .ID)
            ' Quest inventory
            Call SaveUserQuestInventoryDB(UserIndex, .ID)
        End If
        
        'Devuelve el head de muerto
        If .flags.Muerto = 1 Then .Char.head = ConstantesGRH.CabezaMuerto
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
On Error GoTo ErrHandler:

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
                    CStr(.lastMap) & "','" & _
                    CStr(.LastTamedPet) & "'" & _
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
                    "LAST_MAP = '" & CStr(.lastMap) & "', " & _
                    "LAST_TAMED_PET = '" & CStr(.LastTamedPet) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
    
    Exit Sub
    
ErrHandler:
    LogError ("Error en SaveUserInfoDB: " & Err.Description)
End Sub

Private Sub SaveUserStatsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user stats into DB
'***************************************************
On Error GoTo ErrHandler:

    With UserList(UserIndex).Stats
                
        Dim Sql As String
       
        If NewChar Then
            Sql = _
                "INSERT INTO USER_STATS VALUES ('" & _
                    CStr(ID) & "','" & _
                    CStr(.GLD) & "','" & _
                    CStr(.Banco) & "','" & _
                    CStr(.MaxHp) & "','" & CStr(.MinHp) & "','" & _
                    CStr(.MaxSta) & "','" & CStr(.MinSta) & "','" & _
                    CStr(.MaxMan) & "','" & CStr(.MinMAN) & "','" & _
                    CStr(.MaxHit) & "','" & CStr(.MinHit) & "','" & _
                    CStr(.MaxAGU) & "','" & CStr(.MinAGU) & "','" & _
                    CStr(.MaxHam) & "','" & CStr(.MinHam) & "','" & _
                    CStr(.SkillPts) & "','" & _
                    CStr(.Exp) & "','" & _
                    CStr(.ELV) & "','" & _
                    CStr(.ELU) & "','" & _
                    CStr(.UsuariosMatados) & "','" & _
                    CStr(.NPCsMuertos) & "','" & _
                    CStr(.PlayerPoints) & "','" & CStr(.MasteryPoints) & "','" & _
                    CStr(.DuelosGanados) & "','" & CStr(.DuelosPerdidos) & "','" & _
                    CStr(.OroDuelos) & "'" & _
                ")"
        Else
            Sql = _
                "UPDATE USER_STATS SET " & _
                    "ORO = '" & CStr(.GLD) & "', " & _
                    "ORO_BANCO = '" & CStr(.Banco) & "', " & _
                    "HP_MAX = '" & CStr(.MaxHp) & "', " & "HP_MIN = '" & CStr(.MinHp) & "', " & _
                    "STAMINA_MAX = '" & CStr(.MaxSta) & "', " & "STAMINA_MIN = '" & CStr(.MinSta) & "', " & _
                    "MANA_MAX = '" & CStr(.MaxMan) & "', " & "MANA_MIN = '" & CStr(.MinMAN) & "', " & _
                    "HIT_MAX = '" & CStr(.MaxHit) & "', " & "HIT_MIN = '" & CStr(.MinHit) & "', " & _
                    "AGUA_MAX = '" & CStr(.MaxAGU) & "', " & "AGUA_MIN = '" & CStr(.MinAGU) & "', " & _
                    "HAMBRE_MAX = '" & CStr(.MaxHam) & "', " & "HAMBRE_MIN = '" & CStr(.MinHam) & "', " & _
                    "SKILLS = '" & CStr(.SkillPts) & "', " & _
                    "EXP = '" & CStr(.Exp) & "', " & _
                    "NIVEL = '" & CStr(.ELV) & "', " & _
                    "EXP_NEXT = '" & CStr(.ELU) & "', " & _
                    "USERS_KILLED = '" & CStr(.UsuariosMatados) & "', " & _
                    "NPCS_KILLED = '" & CStr(.NPCsMuertos) & "', " & _
                    "PLAYER_POINTS = '" & CStr(.PlayerPoints) & "', " & "MASTERY_POINTS = '" & CStr(.MasteryPoints) & "', " & _
                    "DUELOS_GANADOS = '" & CStr(.DuelosGanados) & "', " & "DUELOS_PERDIDOS = '" & CStr(.DuelosPerdidos) & "', " & _
                    "ORO_DUELOS = '" & CStr(.OroDuelos) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserStatsDB: " & Err.Description)
End Sub

Private Sub SaveUserFactionsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user factions into DB
'***************************************************
On Error GoTo ErrHandler:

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
                    CStr(.NivelIngreso) & "'," & _
                    "NULL,'" & _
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
                    "SIGNING_DATE = " & IIf(.FechaIngreso = 0, "NULL", "'" & Format$(.FechaIngreso, "yyyy-mm-dd h:mm:ss") & "'") & "," & _
                    "SIGNING_KILLED = '" & CStr(.MatadosIngreso) & "', " & _
                    "NEXT_REWARD = '" & CStr(.NextRecompensa) & "', " & _
                    "ROYAL_COUNCIL = '" & CStr(IIf(UserList(UserIndex).flags.Privilegios And PlayerType.RoyalCouncil, "1", "0")) & "', " & _
                    "CHAOS_COUNCIL = '" & CStr(IIf(UserList(UserIndex).flags.Privilegios And PlayerType.ChaosCouncil, "1", "0")) & "' " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
        End If
        
        Call ExecuteSql(Sql)
    End With
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserFactionsDB: " & Err.Description)
End Sub

Private Sub SaveUserInventoryDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user inventory into DB
'***************************************************
On Error GoTo ErrHandler:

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
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserInventoryDB: " & Err.Description)
End Sub

Private Sub SaveUserBankDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user bank inventory into DB
'***************************************************
On Error GoTo ErrHandler:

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
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserBankDB: " & Err.Description)
End Sub

Private Sub SaveUserSpellsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user spells into DB
'***************************************************
On Error GoTo ErrHandler:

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
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserSpellsDB: " & Err.Description)
End Sub

Private Sub SaveUserSkillsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user skills into DB
'***************************************************
On Error GoTo ErrHandler:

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
        Dim skill As Long
        For skill = 1 To NUMSKILLS
            If (GetSkills(UserIndex, skill) <> 0) Or (.ExpSkills(skill) <> 0) Or (.EluSkills(skill) <> 0) Then

                Sql = _
                    "INSERT INTO USER_SKILLS VALUES ('" & _
                        CStr(ID) & "','" & _
                        CStr(skill) & "','" & _
                        CStr(GetNaturalSkills(UserIndex, skill)) & "','" & _
                        CStr(GetAssignedSkills(UserIndex, skill)) & "','" & _
                        CStr(.EluSkills(skill)) & "','" & _
                        CStr(.ExpSkills(skill)) & "' " & _
                    ")"
                
                Call ExecuteSql(Sql)
            End If
        Next skill
    End With
    Exit Sub
    
ErrHandler:
    LogError ("Error en SaveUserSkillsDB: " & Err.Description)
End Sub

Private Sub SaveUserPetsDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user pets into DB
'***************************************************
On Error GoTo ErrHandler:

    With UserList(UserIndex)
        
        Dim Sql As String
        
        ' Delete previous
        If Not NewChar Then
            Sql = _
                "DELETE FROM USER_PETS " & _
                "WHERE ID_USER = '" & CStr(ID) & "' "
                
            Call ExecuteSql(Sql)
        
        
            ' Store actual
            Dim index As Long
            Dim StorePet As Boolean
            For index = 1 To ConstantesBalance.MaxMascotas
                
                StorePet = False
                If (.TammedPets(index).NpcIndex <> 0) Then
                    ' Don't save summons
                    StorePet = (Npclist(.TammedPets(index).NpcIndex).Contadores.TiempoExistencia = 0)
                ElseIf (.TammedPets(index).NpcNumber <> 0) Then
                    StorePet = True
                End If
                
                ' TODO: Eliminar NpcIndex de la db, no tiene sentido la columna
                If StorePet Then
                    Sql = _
                        "INSERT INTO USER_PETS VALUES ('" & _
                            CStr(ID) & "','" & _
                            CStr(index) & "','" & _
                            "0','" & _
                            CStr(.TammedPets(index).NpcNumber) & "','" & _
                            CStr(.TammedPets(index).RemainingLife) & "' " & _
                        ")"
                        
                    Call ExecuteSql(Sql)
                End If
            Next index
            
        End If
    End With
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserPetsDB: " & Err.Description)
End Sub

Private Sub SaveUserReputationDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user reputation into DB
'***************************************************

On Error GoTo ErrHandler:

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
    
    Exit Sub
    
ErrHandler:
    LogError ("Error en SaveUserReputationDB: " & Err.Description)
End Sub

Private Sub SaveUserInfoDB(ByVal UserIndex As Integer, ByVal NewChar As Boolean, _
    ByVal SaveTimeOnline As Boolean, ByRef Password As String)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user info into DB
'***************************************************
On Error GoTo ErrHandler:

    With UserList(UserIndex)
    
#If ConUpTime Then
        If SaveTimeOnline Then
            Dim TempDate As Date
            TempDate = Now - .LogOnTime
            .LogOnTime = Now
            .UpTime = .UpTime + (Abs(Day(TempDate) - 30) * 24 * 3600) + Hour(TempDate) * 3600 + minute(TempDate) * 60 + second(TempDate)
        End If
#End If

        Dim Sql As String
        
        ' Remove the extra characters from all the fields.
        .Name = Left(.Name, 30)
        .Email = Left(.Email, 50)
        Password = Left(Password, 32)
        .desc = Left(.desc, 50)
        

        If NewChar Then
            Sql = _
                "INSERT INTO USER_INFO VALUES ('" & _
                    "0','" & _
                    .Name & "','" & _
                    .Email & "','" & _
                    Password & "','" & _
                    CStr(.Genero) & "','" & _
                    CStr(.raza) & "','" & _
                    CStr(.clase) & "','" & _
                    CStr(.Hogar) & "','" & _
                    .desc & "','" & _
                    CStr(.Counters.Pena) & "','" & _
                    CStr(.Char.heading) & "','" & _
                    CStr(.OrigChar.head) & "','" & _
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
                    CStr(.Invent.AnilloEqpSlot) & "'," & _
                    "0,'" & _
                    "0" & "', '" & _
                    "" & "', '" & _
                    "0" & "', " & _
                    "NULL,'" & _
                    "1" & "', '" & _
                    "0" & "', '" & _
                    CStr(.accountId) & "', " & _
                    "0" & _
                ")"
        Else
            Sql = _
                "UPDATE USER_INFO SET " & _
                    "NAME ='" & .Name & "', " & _
                    "EMAIL ='" & .Email & "', " & _
                    "GENDER ='" & CStr(.Genero) & "', " & _
                    "RACE ='" & CStr(.raza) & "', " & _
                    "CLASS ='" & CStr(.clase) & "', " & _
                    "HOME ='" & CStr(.Hogar) & "', " & _
                    "DESCRIP ='" & .desc & "', " & _
                    "PUNISHMENT ='" & CStr(.Counters.Pena) & "', " & _
                    "HEADING ='" & CStr(.Char.heading) & "', " & _
                    "HEAD ='" & CStr(.OrigChar.head) & "', "
                    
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
                
            Dim rs As Recordset
            Set rs = ExecuteSql(Sql)
            
            .ID = CLng(rs.Fields(0))
        End If
    End With
    Exit Sub
    
ErrHandler:
    LogError ("Error en SaveUserInfoDB: " & Err.Description)
End Sub

Private Sub SaveUserAttributesDB(ByVal UserIndex As Integer, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user Attributes into DB
'***************************************************

On Error GoTo ErrHandler:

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
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserAttributesDB: " & Err.Description)
    
End Sub

Private Sub SaveUserPrivateMsjDB(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 14/09/2012
'Last Modification: -
'Saves user private messaje into DB
'***************************************************
On Error GoTo ErrHandler:

    With UserList(UserIndex)
        
        Dim Sql As String
        
        ' Delete previous
        Call DeleteUserPrivateMsjDB(UserID, 0)
        
        ' Store actual
        Dim Slot As Long
        Dim CurrentSlot As Byte
        For Slot = 1 To Constantes.MaxPrivateMessages
            
            With .Mensajes(Slot)
                .Contenido = Left(.Contenido, 100)
            
                If LenB(.Contenido) <> 0 Then
                    CurrentSlot = CurrentSlot + 1
                    
                    Sql = _
                        "INSERT INTO USER_MESSAGES VALUES ('" & _
                            CStr(UserID) & "','" & _
                            CStr(CurrentSlot) & "','" & _
                            EscapeString(Left$(CStr(.Contenido), 100)) & "','" & _
                            CStr(IIf(.Nuevo, 1, 0)) & "' " & _
                        ")"
                    
                    Call ExecuteSql(Sql)
                
                End If
            End With
        Next Slot
    End With
    Exit Sub
    
ErrHandler:
    LogError ("Error en SaveUserPrivateMsjDB: " & Err.Description)
End Sub

Public Sub DeleteUserPrivateMsjDB(ByVal UserID As Long, ByVal MpIndex As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 14/09/2012
'Last Modification: -
'Deletes user private messaje from DB and reorder index.
'***************************************************
On Error GoTo ErrHandler
  
        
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
    If MpIndex <> 0 And MpIndex <> Constantes.MaxPrivateMessages Then
        Sql = _
            "UPDATE " & _
                "USER_MESSAGES " & _
            "SET " & _
                "MSG_INDEX = MSG_INDEX - 1 " & _
            "WHERE ID_USER = '" & CStr(UserID) & "' " & _
                "AND MSG_INDEX > '" & CStr(MpIndex) & "' "
                
        Call ExecuteSql(Sql)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DeleteUserPrivateMsjDB de modDB_Functions.bas")
End Sub

Public Sub SaveCriticEventDB(ByRef sEvent As String)
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Saves critic event in DB.
'***************************************************
On Error GoTo ErrHandler

    sEvent = Left(sEvent, 100)

    Dim Sql As String
    Sql = _
        "INSERT INTO CRITIC_EVENTS VALUES ('" & _
            "0" & "','" & _
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "','" & _
            sEvent & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
End Sub

Public Sub SaveUserConnectEventDB(ByRef UserName As String, ByVal UserID As Long, ByRef sEvent As String, _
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
        "INSERT INTO USER_CONECTIONS (CONN_DATE,USER_NAME,USER_INDEX,DESCRIP,IP) VALUES ('" & _
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "','" & _
            Left$(UserName, 20) & "', '" & _
            CStr(UserID) & "', '" & _
            Left$(sEvent, 50) & "', '" & _
            Left$(UserIP, 15) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
End Sub

Public Function GetCharInfoByCharId(ByRef UserID As Long, _
    ByRef Password As String, ByRef Banned As Boolean) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Get main user info from DB. Returns false if no user name matches.
'***************************************************
On Error GoTo ErrHandler
  
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_USER, " & _
            "BANNED, " & _
            "PASSWORD " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE ID_USER = '" & UserID & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    With rs
        If Not .EOF Then
            Password = CStr(.Fields("PASSWORD"))
            Banned = (CByte(.Fields("BANNED")) = 1)
            
            GetCharInfoByCharId = True
        End If
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetCharInfoByCharId de modDB_Functions.bas")
End Function

Public Function GetCharInfo(ByRef UserName As String, ByRef UserID As Long, _
    ByRef Password As String, ByRef Banned As Boolean) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Get main user info from DB. Returns false if no user name matches.
'***************************************************
On Error GoTo ErrHandler
  
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_USER, " & _
            "BANNED, " & _
            "PASSWORD " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE NAME = '" & UserName & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    With rs
        If Not .EOF Then
            UserID = CLng(.Fields("ID_USER"))
            Password = CStr(.Fields("PASSWORD"))
            Banned = (CByte(.Fields("BANNED")) = 1)
            
            GetCharInfo = True
        End If
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetCharInfo de modDB_Functions.bas")
End Function

Public Sub SetUserLoggedStateDB(ByVal UserID As Long, ByVal State As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 29/08/2012
'Last Modification: -
'Sets user logged state.
'***************************************************
On Error GoTo ErrHandler
  
    Dim Sql As String
    Sql = _
        "UPDATE USER_INFO SET " & _
            "LOGGED = '" & CStr(State) & "' " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
        
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetUserLoggedStateDB de modDB_Functions.bas")
End Sub

Public Function GetUserID(ByRef sUserName As String) As Long
'***************************************************
'Author: ZaMa
'Creation Date: 07/09/2012
'Last Modification: -
'Returns user DB ID
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_USER " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE NAME ='" & Left$(sUserName, 30) & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetUserID = CLng(rs.Fields("ID_USER"))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetUserID de modDB_Functions.bas")
End Function

Public Function GetUserPass(ByRef sUserName As String) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns user DB Pass
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "PASSWORD " & _
        "FROM " & _
            "USER_INFO " & _
        "WHERE UPPER(NAME) ='" & UCase$(sUserName) & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetUserPass = rs.Fields("PASSWORD")
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetUserPass de modDB_Functions.bas")
End Function

Public Function GetCharData(ByRef sTable As String, ByRef sField As String, _
    ByVal UserID As Long) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sField & " " & _
        "FROM " & _
            sTable & " " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetCharData = CStr(rs.Fields(sField))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetCharData de modDB_Functions.bas")
End Function

Public Function GetUserNameDataByID(ByRef sTable As String, ByRef sField As String, _
    ByRef UserID As Long) As String
'***************************************************
'Author: Nightw
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field by userID
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sField & " " & _
        "FROM " & _
            sTable & " " & _
        "WHERE ID_USER = " & CStr(UserID)
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetUserNameDataByID = CStr(rs.Fields(sField))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetUserNameDataByID de modDB_Functions.bas")
End Function

Public Function GetUserNameData(ByRef sTable As String, ByRef sField As String, _
    ByRef UserName As String) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field with user name.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sField & " " & _
        "FROM " & _
            sTable & " " & _
        "WHERE NAME = '" & UserName & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetUserNameData = CStr(rs.Fields(sField))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetUserNameData de modDB_Functions.bas")
End Function



Public Function GetCharDataWithName(ByRef sTable As String, ByRef sField As String, _
    ByRef UserName As String) As String
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Returns a char field
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            sTable & "." & sField & " " & _
        "FROM " & sTable & _
        " INNER JOIN USER_INFO UI " & _
            " ON UI.ID_USER = " & sTable & ".ID_USER" & _
        " WHERE UI.NAME = '" & UserName & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        GetCharDataWithName = CStr(rs.Fields(sField))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetCharDataWithName de modDB_Functions.bas")
End Function

Public Sub UpdateCharData(ByRef sTable As String, ByRef sField As String, _
    ByVal UserID As Long, ByRef sNewValue As String, Optional ByVal UseQuotes As Boolean = True)
'***************************************************
'Author: ZaMa
'Creation Date: 07/09/2012
'Last Modification: -
'Updates a char field
'***************************************************
On Error GoTo ErrHandler
  
    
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
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateCharData de modDB_Functions.bas")
End Sub

Public Sub UpdateCharInfo(ByRef sField As String, _
    ByRef sUserName As String, ByRef sNewValue As String)
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Updates a char field of user_info table
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_INFO SET " & _
            sField & " = '" & sNewValue & "' " & _
        "WHERE NAME = '" & sUserName & "' "
        
    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateCharInfo de modDB_Functions.bas")
End Sub

Public Sub UpdateCharSkills(ByVal UserID As Long, ByVal skill As Byte, _
    ByVal NaturalAmount As Byte, ByVal AssignedAmount As Byte, ByVal EluSkills As Long, ByVal ExpSkills As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 08/09/2012
'Last Modification: -
'Updates a char given skill
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_SKILLS SET " & _
            "NATURAL_AMOUNT = '" & CStr(NaturalAmount) & "', " & _
            "ASSIGNED_AMOUNT = '" & CStr(AssignedAmount) & "', " & _
            "SKILL_EXP_NEXT_LEVEL = '" & CStr(EluSkills) & "', " & _
            "SKILL_EXP = '" & CStr(ExpSkills) & "' " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' " & _
            "AND SKILL ='" & CStr(skill) & "' "
        
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateCharSkills de modDB_Functions.bas")
End Sub

Public Function GetPunishmentEndDate(ByVal UserID As Long, ByVal punishmentType As Long) As tPunishmentType
'***************************************************
'Author: Nightw
'Creation Date: 10/09/2014
'Last Modification: 04/04/2015
'Get the amount of time that applies to a specific punishment
'04/04/2015: D'Artagnan - Allow unlimited jail time.
'***************************************************
On Error GoTo ErrHandler
  
    Dim EndDate As Date
    Dim pAmount As Integer
    Dim Sql As String
    Dim rs As Recordset
    
    ' Get the amount of punishment of the same previously applied to the user
    Sql = "SELECT COUNT(1) as COUNT FROM USER_PUNISHMENT WHERE ID_PUNISHMENT_TYPE = " & CStr(punishmentType) & " AND ID_USER = " & CStr(UserID)
    
    Set rs = ExecuteSql(Sql)
    If Not rs.EOF Then
        pAmount = CInt(rs.Fields("COUNT").value)
    End If
     
     
    ' Get the punishment rules that applies to the next round
    Sql = "SELECT * FROM PUNISHMENT_TYPE_RULES TR " & _
            " INNER JOIN PUNISHMENT_TYPE T ON TR.ID_PUNISHMENT_TYPE = T.ID " & _
            " Where ID_PUNISHMENT_TYPE = " & CStr(punishmentType) & _
            " AND PUNISHMENT_COUNT > " & CStr(pAmount) & _
            " AND ENABLED = 1" & _
            " ORDER BY PUNISHMENT_COUNT LIMIT 1"
    Set rs = ExecuteSql(Sql)
    If Not rs.EOF Then
        
        'yyyy Year
        'q Quarter
        'M Month
        'y   Day of year
        'd Day
        'W Weekday
        'ww Week
        'H Hour
        'N Minute
        'S Second
        
        Dim retPunishment As tPunishmentType
        
        With retPunishment
            .ID = CInt(rs.Fields("ID").value)
            .BaseType = rs.Fields("BASE_TYPE").value
            .Name = rs.Fields("DESCRIPTION").value
            
            .AddBan = CBool(rs.Fields("ADD_BAN").value)
            .AddJail = CBool(rs.Fields("ADD_JAIL").value)
            .NextPunishment = CInt(rs.Fields("NEXT_PUNISHMENT_ID").value)
            
            ReDim .Rules(0)
            .Rules(0).Count = CInt(rs.Fields("PUNISHMENT_COUNT").value)
            .Rules(0).severity = CInt(rs.Fields("PUNISHMENT_SEVERITY").value)
            
            Select Case CStr(rs.Fields("BASE_TYPE").value)
                Case PUNISHMENT_SUBTYPE_JAIL ' Jail
                    If rs.Fields("PUNISHMENT_SEVERITY").value >= 999 Then
                        .EndDate = DateValue("01/01/2050")
                    ' Jail might be unlimited.
                    ElseIf rs.Fields("PUNISHMENT_SEVERITY").value > 0 Then
                        .EndDate = DateAdd("N", rs.Fields("PUNISHMENT_SEVERITY").value, Now)
                    End If
                Case PUNISHMENT_SUBTYPE_BAN ' Ban
                    If rs.Fields("PUNISHMENT_SEVERITY").value >= 999 Then
                        .EndDate = DateValue("01/01/2050")
                    Else
                        .EndDate = DateAdd("d", rs.Fields("PUNISHMENT_SEVERITY").value, Now)
                    End If
            End Select
            
        End With

        Debug.Print retPunishment.EndDate

    End If
    
    GetPunishmentEndDate = retPunishment 'Return

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetPunishmentEndDate de modDB_Functions.bas")
End Function

Public Sub AddPunishmentDB2(ByVal UserID As Long, ByRef PunisherName As String, ByRef Description As String)
'***************************************************
'Author: ZaMa
'Creation Date: 11/08/2012
'Last Modification: -
'Saves user punishment into DB
'***************************************************
On Error GoTo ErrHandler
  
    Exit Sub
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
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddPunishmentDB2 de modDB_Functions.bas")
End Sub

Public Function GetPunishmentTypes(ByVal BaseType As Byte)
On Error GoTo ErrHandler
  
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetPunishmentTypes de modDB_Functions.bas")
End Function

Public Sub AddPunishmentDB(ByVal UserID As Long, ByVal punisherID As Long, ByVal punishmentType As Integer, ByRef EndDate As Date, ByRef Reason As String, ByRef AdminNotes As String)
'***************************************************
'Author: Nightw
'Creation Date: 18/09/2014
'Last Modification: Added some missing values because schema was changed
'Saves user punishment into DB and returns the ID of the
'***************************************************
On Error GoTo ErrHandler
  
                
    Dim Sql As String
        
    Sql = _
    "INSERT INTO USER_PUNISHMENT VALUES (0," & _
            CStr(UserID) & "," & _
            CStr(punisherID) & "," & _
            CStr(punishmentType) & ",'" & _
            FormatDateDB(Now) & "','" & _
            FormatDateDB(EndDate) & "','" & _
            EscapeString(Left$(Reason, 255)) & "','" & _
            EscapeString(Left$(AdminNotes, 255)) & "'" & _
            ")"
            
    
    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddPunishmentDB de modDB_Functions.bas")
End Sub

Public Sub AdjustPunishmentEndDate(ByVal punishmentID As Long, ByRef EndDate As Date)
'***************************************************
'Author: Nightw
'Creation Date: 04/01/2015
'Adjust the end date for a given punishmentID
'***************************************************
On Error GoTo ErrHandler
  
                
    Dim Sql As String
        
    Sql = _
    "UPDATE USER_PUNISHMENT " & _
    "SET END_DATE = '" & Format(EndDate, "yyyy-mm-dd ttttt") & "' " & _
    "WHERE ID_PUNISHMENT = " & punishmentID
    
    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AdjustPunishmentEndDate de modDB_Functions.bas")
End Sub



Public Function GetLastPunishmentApplied(ByVal UserID As Long)
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Dim rsQuery As ADODB.Recordset
        
    Sql = _
        "SELECT ID_PUNISHMENT " & _
        "FROM USER_PUNISHMENT " & _
        "Where ID_USER = " & CStr(UserID) & _
        " ORDER BY ID_PUNISHMENT DESC " & _
        "LIMIT 0, 1 "
        
        
    Set rsQuery = ExecuteSql(Sql)
    
    If Not rsQuery.EOF Then
        GetLastPunishmentApplied = CInt(rsQuery.Fields("ID_PUNISHMENT").value)
    End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetLastPunishmentApplied de modDB_Functions.bas")
End Function


Public Sub ExpellFromCouncilDB(ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Expells user from royal and chaos council
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_FACTION SET " & _
            "ROYAL_COUNCIL = '0', " & _
            "CHAOS_COUNCIL = '0' " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
        
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ExpellFromCouncilDB de modDB_Functions.bas")
End Sub

Public Sub SendUserPunishments(ByVal UserIndex As Integer, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: 8/12/2014
'Sends user punishments list
' 8/12/2014 - Nightw: Some changes to the way we retreive the punishment list.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    
    Sql = "SELECT  PT.DESCRIPTION, " & _
                "UP.REASON, " & _
                "CASE WHEN ISNULL(UI.`NAME`) THEN '@SYSTEM@' ELSE UI.`NAME` END AS PUNISHER_NAME, " & _
                "UP.EVENT_DATE, " & _
                "UP.END_DATE " & _
                "FROM USER_PUNISHMENT UP " & _
                "LEFT JOIN USER_INFO UI " & _
                "    ON UP.ID_PUNISHER = UI.ID_USER " & _
                "INNER JOIN PUNISHMENT_TYPE PT " & _
                "    ON PT.ID = UP.ID_PUNISHMENT_TYPE " & _
                "WHERE UP.ID_USER = " & CStr(UserID) & _
                " ORDER BY ID_PUNISHMENT"
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim NumPunishment As Integer
    With rs
        While Not .EOF
            
            NumPunishment = NumPunishment + 1
            Call WriteConsoleMsg(UserIndex, _
                NumPunishment & " - " & CStr(.Fields("PUNISHER_NAME")) & ": " & _
                CStr(.Fields("DESCRIPTION")) & " (" & _
                CStr(.Fields("REASON")) & ") - " & _
                CStr(.Fields("EVENT_DATE")) & " - " & _
                CStr(.Fields("END_DATE")), FontTypeNames.FONTTYPE_INFO)
        
            .MoveNext
        Wend
    End With
    
    If NumPunishment = 0 Then
        Call WriteConsoleMsg(UserIndex, "Sin prontuario..", FontTypeNames.FONTTYPE_INFO)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserPunishments de modDB_Functions.bas")
End Sub

Public Function GetUserPunishmentDB(ByVal UserID As Long, ByVal PunishmentIndex As Byte, ByRef PunishmentDescrip As String) As Long
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Returns user punishment ID and descrip
'***************************************************
On Error GoTo ErrHandler
  
    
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
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        PunishmentDescrip = CStr(rs.Fields("DESCRIP"))
        GetUserPunishmentDB = CLng(rs.Fields("ID_PUNISHMENT"))
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetUserPunishmentDB de modDB_Functions.bas")
End Function

Public Sub UpdateUserPunishmentDB(ByVal UserID As Long, ByVal punishmentID As Long, ByRef NewPunishmentDescrip As String)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Updates user punishment index descrip.
'***************************************************
On Error GoTo ErrHandler
  
    Exit Sub
    Dim Sql As String
    Sql = _
        "UPDATE " & _
            "USER_PUNISHMENT " & _
        "SET " & _
            "DESCRIP ='" & Left$(NewPunishmentDescrip, 100) & "' " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' " & _
            "AND ID_PUNISHMENT ='" & CStr(punishmentID) & "' "

    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateUserPunishmentDB de modDB_Functions.bas")
End Sub

Public Sub UpdateUserNameDB(ByVal UserID As Long, ByRef newName As String)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Updates user's name.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "UPDATE " & _
            "USER_INFO " & _
        "SET " & _
            "NAME ='" & Left$(newName, 30) & "' " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' "

    Call ExecuteSql(Sql)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateUserNameDB de modDB_Functions.bas")
End Sub

Public Sub ExpellUserFromFactionDB(ByVal UserID As Long, ByRef FactionField As String, ByRef Expeller As String, _
    ByRef sNumSigns As String)
'***************************************************
'Author: ZaMa
'Creation Date: 12/09/2012
'Last Modification: -
'Expells user from given faction.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "UPDATE " & _
            "USER_FACTION " & _
        "SET " & _
            FactionField & "= '0', " & _
            "NUM_SIGNS = " & sNumSigns & ", " & _
            "EXPELLER = '" & Expeller & "' " & _
        "WHERE " & _
            "ID_USER ='" & CStr(UserID) & "' "

    Call ExecuteSql(Sql)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ExpellUserFromFactionDB de modDB_Functions.bas")
End Sub

Public Sub SendUserMessagesDB(ByVal UserIndex As Integer, ByVal UserID As Long, _
    ByRef UserName As String, ByVal MpIndex As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 13/09/2012
'Last Modification: -
'Sends given user private messages
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Invalid Index
    If MpIndex < 0 Or MpIndex > Constantes.MaxPrivateMessages Then Exit Sub
    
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
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Call WriteConsoleMsg(UserIndex, "Mensajes privados de " & UserName & ":", FontTypeNames.FONTTYPE_INFOBOLD)
    
    With rs
        
        If .EOF Then
            If MpIndex = 0 Then
                Call WriteConsoleMsg(UserIndex, "El usuario " & UserName & " no tiene mensajes privados.", FontTypeNames.FONTTYPE_INFO)
            Else
                Call EnviarMensaje(UserIndex, MpIndex, "VACIO", False)
            End If
        Else
            While Not rs.EOF
                Call EnviarMensaje(UserIndex, CByte(rs.Fields("INDEX")), _
                    CStr(rs.Fields("MESSAGE")), CByte(rs.Fields("UNREAD")) = 1)
                    
                .MoveNext
            Wend
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserMessagesDB de modDB_Functions.bas")
End Sub

Public Sub AddUserPrivateMsjDB(ByVal UserID As Long, ByRef message As String)
'***************************************************
'Author: ZaMa
'Creation Date: 13/09/2012
'Last Modification: -
'Adds private messages to given user, If exceeds limit, deletes first one and reorders.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Last index
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "MAX(INDEX) AS LAST_INDEX " & _
        "FROM " & _
            "USER_MESSAGES " & _
        "WHERE ID_USER ='" & CStr(UserID) & "' "
            
            
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim MpIndex As Byte
    If Not rs.EOF Then
         MpIndex = CByte(rs.Fields("LAST_INDEX"))
    End If
    
    ' Delete the first
    If MpIndex = Constantes.MaxPrivateMessages Then
        Call DeleteUserPrivateMsjDB(UserID, 1)
    Else
        MpIndex = MpIndex + 1
    End If
    
    Sql = _
        "INSERT INTO USER_MESSAGES VALUES ('" & _
            CStr(UserID) & "','" & _
            CStr(MpIndex) & "','" & _
            EscapeString(Left$(message, 100)) & "','" & _
            "1' " & _
        ")"
        
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddUserPrivateMsjDB de modDB_Functions.bas")
End Sub

Public Sub SaveErrorDB(ByRef sError As String)
'***************************************************
'Author: ZaMa
'Creation Date: 29/10/2012
'Last Modification: -
'Saves error in DB.
'***************************************************
On Error GoTo ErrHandler

    sError = Left(sError, 10000)
    
    Dim Sql As String
    Sql = _
        "INSERT INTO ERRORES VALUES ('" & _
            "0" & "','" & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "', '" & _
            sError & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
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
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "','" & _
            CStr(UserID) & "','" & _
            Left$(sDescrip, 100) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)

    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
End Sub

Public Sub UpdateCharGuildRequest(ByRef sUserName As String, ByRef sRejectDetail As String)
'***************************************************
'Author: ZaMa
'Creation Date: 15/10/2012
'Last Modification: -
'Updates a char guild request info.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE USER_INFO SET " & _
            "GUILD_REJECT_DETAIL = '" & sRejectDetail & "', " & _
            "REQUESTING_GUILD = '0' " & _
        "WHERE UPPER(NAME) ='" & UCase$(sUserName) & "' "
        
    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateCharGuildRequest de modDB_Functions.bas")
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
        "INSERT INTO USER_BAN_DETAIL VALUES ('" & _
            "0" & "','" & _
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "','" & _
            CStr(UserID) & "','" & _
            Left$(sBanedBy, 30) & "','" & _
            Left$(sDetail, 50) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)

    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
End Sub

Public Sub SendUserIps(ByVal UserIndex As Integer, ByVal UserID As Long, ByRef UserName As String)
'***************************************************
'Author: ZaMa
'Creation Date: 14/01/2014
'Last Modification: -
'Sends user top 5 ips
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "SELECT " & _
            "CONN_DATE, " & _
            "CONN_TIME, " & _
            "IP " & _
        "FROM " & _
            "USER_CONECTIONS " & _
        "WHERE " & _
            "USER_INDEX = '" & CStr(UserID) & "' " & _
            "AND IP <> '' " & _
        "ORDER BY " & _
            "ID_EVENT DESC " & _
        "LIMIT 5 "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim iCounter As Integer
    
    Dim sLista As String
    sLista = "Las ultimas IPs con las que " & UserName & " se conectó son:"
    With rs
        While Not .EOF
            
            iCounter = iCounter + 1

            sLista = sLista & vbCrLf & _
                iCounter & " - " & CStr(rs.Fields("IP")) & " - " & _
                    CStr(rs.Fields("CONN_DATE")) & " " & _
                    CStr(rs.Fields("CONN_TIME"))
            
            .MoveNext
        Wend
    End With
    
    If iCounter = 0 Then
        sLista = sLista & vbCrLf & _
            "Sin Lista.."
    End If
    
    Call WriteConsoleMsg(UserIndex, sLista, FontTypeNames.FONTTYPE_INFO)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserIps de modDB_Functions.bas")
End Sub

Public Sub SendUserStatsDB(ByVal UserIndex As Integer, ByRef UserName As String)
'***************************************************
'Author: Zama
'Last Modification: 15/10/2014
'
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim UserID As Long
    UserID = GetUserID(UserName)
    
    If UserID = 0 Then
        Call WriteConsoleMsg(UserIndex, "Pj Inexistente", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "USER_STATS.NIVEL," & _
            "USER_STATS.EXP," & _
            "USER_STATS.EXP_NEXT," & _
            "USER_STATS.HP_MAX," & _
            "USER_STATS.HP_MIN," & _
            "USER_STATS.STAMINA_MAX," & _
            "USER_STATS.STAMINA_MIN," & _
            "USER_STATS.MANA_MAX," & _
            "USER_STATS.MANA_MIN," & _
            "USER_STATS.HIT_MAX," & _
            "USER_STATS.HIT_MIN,"
                
   Sql = Sql & _
            "USER_STATS.ORO," & _
            "USER_ATTRIBUTES.STRENGHT, " & _
            "USER_ATTRIBUTES.DEXERITY, " & _
            "USER_ATTRIBUTES.INTELLIGENCE, " & _
            "USER_ATTRIBUTES.CHARISM, " & _
            "USER_ATTRIBUTES.HEALTH, " & _
            "USER_INFO.UP_TIME " & _
        "FROM " & _
            "USER_STATS, " & _
            "USER_INFO, " & _
            "USER_ATTRIBUTES " & _
        "WHERE " & _
            "USER_INFO.ID_USER = '" & CStr(UserID) & "' " & _
            "AND USER_STATS.ID_USER = USER_INFO.ID_USER " & _
            "AND USER_ATTRIBUTES.ID_USER = USER_INFO.ID_USER "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Call WriteConsoleMsg(UserIndex, "Estadísticas de: " & UserName, FontTypeNames.FONTTYPE_INFO)
    
    If Not rs.EOF Then
        Call WriteConsoleMsg(UserIndex, "Nivel: " & CStr(rs.Fields("NIVEL")) & _
            "  EXP: " & CStr(rs.Fields("EXP")) & _
            "/" & CStr(rs.Fields("EXP_NEXT")), FontTypeNames.FONTTYPE_INFO)
        Call WriteConsoleMsg(UserIndex, "Energía: " & CStr(rs.Fields("STAMINA_MIN")) & _
            "/" & CStr(rs.Fields("STAMINA_MAX")), FontTypeNames.FONTTYPE_INFO)
        Call WriteConsoleMsg(UserIndex, "Salud: " & CStr(rs.Fields("HP_MIN")) & _
            "/" & CStr(rs.Fields("HP_MAX")) & _
            "  Maná: " & CStr(rs.Fields("MANA_MIN")) & _
            "/" & CStr(rs.Fields("MANA_MAX")), FontTypeNames.FONTTYPE_INFO)
        
        Call WriteConsoleMsg(UserIndex, "Menor Golpe/Mayor Golpe: " & _
            CStr(rs.Fields("HIT_MIN")) & _
            "/" & CStr(rs.Fields("HIT_MAX")), FontTypeNames.FONTTYPE_INFO)
        
        Call WriteConsoleMsg(UserIndex, "Oro: " & CStr(rs.Fields("ORO")), FontTypeNames.FONTTYPE_INFO)
        
#If ConUpTime Then
        Dim TempSecs As Long
        Dim TempStr As String
        TempSecs = Val(rs.Fields("UP_TIME"))
        TempStr = (TempSecs \ 86400) & " Días, " & ((TempSecs Mod 86400) \ 3600) & " Horas, " & ((TempSecs Mod 86400) Mod 3600) \ 60 & " Minutos, " & (((TempSecs Mod 86400) Mod 3600) Mod 60) & " Segundos."
        Call WriteConsoleMsg(UserIndex, "Tiempo Logeado: " & TempStr, FontTypeNames.FONTTYPE_INFO)
#End If
        
        Call WriteConsoleMsg(UserIndex, "Dados: " & _
            CStr(rs.Fields("STRENGHT")) & ", " & _
            CStr(rs.Fields("DEXERITY")) & ", " & _
            CStr(rs.Fields("INTELLIGENCE")) & ", " & _
            CStr(rs.Fields("CHARISM")) & ", " & _
            CStr(rs.Fields("HEALTH")), FontTypeNames.FONTTYPE_INFO)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserStatsDB de modDB_Functions.bas")
End Sub

Public Sub SendUserSkillsDB(ByVal UserIndex As Integer, ByRef UserName As String)
'***************************************************
'Author: Zama
'Last Modification: 15/10/2014
'
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim UserID As Long
    UserID = GetUserID(UserName)
    
    If UserID = 0 Then
        Call WriteConsoleMsg(UserIndex, "Pj Inexistente", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "SKILL, " & _
            "NATURAL_AMOUNT, " & _
            "ASSIGNED_AMOUNT " & _
        "FROM " & _
            "USER_SKILLS " & _
        "WHERE " & _
            "ID_USER = '" & CStr(UserID) & "' " & _
        "ORDER BY " & _
            "SKILL ASC "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim sMensaje As String
    While Not rs.EOF
        
        sMensaje = sMensaje & _
            "CHAR>" & SkillsNames(CInt(rs.Fields("SKILL"))) & " = " & _
                CStr(CByte(rs.Fields("NATURAL_AMOUNT")) + CByte(rs.Fields("ASSIGNED_AMOUNT"))) & vbCrLf
        rs.MoveNext
    Wend
    
    ' Libres
    Sql = _
        "SELECT " & _
            "SKILLS " & _
        "FROM " & _
            "USER_STATS " & _
        "WHERE " & _
            "ID_USER = '" & CStr(UserID) & "' "
        
    Set rs = ExecuteSql(Sql)
    If Not rs.EOF Then
        sMensaje = sMensaje & _
            "CHAR> Libres: " & CStr(rs.Fields("SKILLS"))
    End If
    
    Call WriteConsoleMsg(UserIndex, sMensaje, FontTypeNames.FONTTYPE_INFO)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserSkillsDB de modDB_Functions.bas")
End Sub

Public Sub SendUserMiniStatsDB(ByVal UserIndex As Integer, ByRef UserName As String)
'***************************************************
'Author: Zama
'Last Modification: 15/10/2014
'Shows the users Stats when the user is offline.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim UserID As Long
    UserID = GetUserID(UserName)
    
    If UserID = 0 Then
        Call WriteConsoleMsg(UserIndex, "El usuario no existe: " & UserName, FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    Dim Sql As String

    Sql = "SELECT " & _
                        "US.USERS_KILLED, " & _
                        "US.NPCS_KILLED, " & _
                        "UF.CITY_KILLED, " & _
                        "UF.CRI_KILLED, " & _
                        "UF.ARMY, " & _
                        "UF.CHAOS, " & _
                        "UF.CHAOS_EXP_GIVEN, " & _
                        "UF.ARMY_EXP_GIVEN, " & _
                        "UF.NUM_SIGNS, " & _
                        "UF.SIGNING_LEVEL, " & _
                        "UF.SIGNING_DATE, " & _
                        "UF.SIGNING_KILLED, " & _
                        "UR.ASSASIN, " & _
                        "UR.BANDIT, " & _
                        "UR.NOBLE, "

    Sql = Sql & _
                        "UI.GUILD_INDEX, " & _
                        "UI.PUNISHMENT, " & _
                        "UI.CLASS, " & _
                        "UI.RACE, " & _
                        "UI.BANNED, " & _
                        "UPUNISHER.`NAME` AS BANNED_BY, " & _
                        "PTYPE.DESCRIPTION AS PUNISHMENT_DESC, " & _
                        "UPUNISH.Reason AS PUNISHMENT_REASON " & _
            "FROM USER_INFO  UI " & _
            "INNER JOIN USER_STATS US " & _
                "ON UI.ID_USER = US.ID_USER " & _
            "INNER JOIN USER_FACTION UF " & _
                "ON UI.ID_USER = UF.ID_USER " & _
            "INNER JOIN USER_REPUTATION UR " & _
                "ON UI.ID_USER = UR.ID_USER " & _
            "INNER JOIN USER_FLAGS UFLAGS " & _
                "ON UI.ID_USER = UFLAGS.ID_USER " & _
            "LEFT JOIN USER_PUNISHMENT UPUNISH " & _
                "ON UI.ID_BAN_PUNISHMENT = UPUNISH.ID_PUNISHMENT " & _
            "LEFT JOIN PUNISHMENT_TYPE PTYPE " & _
                "ON UPUNISH.ID_PUNISHMENT_TYPE = PTYPE.ID " & _
            "LEFT JOIN USER_INFO UPUNISHER " & _
                "ON UPUNISH.ID_PUNISHER = UPUNISHER.ID_USER " & _
            "WHERE UI.ID_USER = " & UserID

    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
        
    With rs
        If Not .EOF Then
            
            Call WriteConsoleMsg(UserIndex, "Usuario: " & UserName, FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "Ciudadanos matados: " & Val(.Fields("CITY_KILLED")) & _
                " CriminalesMatados: " & Val(.Fields("CRI_KILLED")) & _
                " usuarios matados: " & Val(.Fields("USERS_KILLED")), FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "NPCs muertos: " & Val(.Fields("NPCS_KILLED")), FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "Clase: " & ListaClases(Val(.Fields("CLASS"))), FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "Raza: " & ListaRazas(Val(.Fields("RACE"))), FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "Pena: " & Val(.Fields("PUNISHMENT")), FontTypeNames.FONTTYPE_INFO)
            
            Dim sFechaIngreso As String
            
            If Not IsNull(.Fields("SIGNING_DATE")) Then
                sFechaIngreso = Format$(CDate(.Fields("SIGNING_DATE")), "yyyy-mm-dd h:mm:ss")
            Else
                sFechaIngreso = "No ingresó a ninguna Facción"
            End If
            
            Dim sNivelIngreso As String
            sNivelIngreso = CStr(Val(.Fields("SIGNING_LEVEL")))
            
            Dim sReenlistadas As String
            sReenlistadas = CStr(Val(.Fields("NUM_SIGNS")))
            
            If Val(.Fields("ARMY")) = 1 Then
                Call WriteConsoleMsg(UserIndex, "Ejército real desde: " & sFechaIngreso, FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(UserIndex, "Ingresó en nivel: " & sNivelIngreso & " con " & _
                    CStr(Val(.Fields("SIGNING_KILLED"))) & " ciudadanos matados.", FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(UserIndex, "Veces que ingresó: " & sReenlistadas, FontTypeNames.FONTTYPE_INFO)
            
            ElseIf Val(.Fields("CHAOS")) = 1 Then
                Call WriteConsoleMsg(UserIndex, "Legión oscura desde: " & sFechaIngreso, FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(UserIndex, "Ingresó en nivel: " & sNivelIngreso, FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(UserIndex, "Veces que ingresó: " & sReenlistadas, FontTypeNames.FONTTYPE_INFO)
            
            ElseIf Val(.Fields("ARMY_EXP_GIVEN")) = 1 Then
                Call WriteConsoleMsg(UserIndex, "Fue ejército real", FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(UserIndex, "Veces que ingresó: " & sReenlistadas, FontTypeNames.FONTTYPE_INFO)
            
            ElseIf Val(.Fields("CHAOS_EXP_GIVEN")) = 1 Then
                Call WriteConsoleMsg(UserIndex, "Fue legión oscura", FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(UserIndex, "Veces que ingresó: " & sReenlistadas, FontTypeNames.FONTTYPE_INFO)
            End If
        
            
            Call WriteConsoleMsg(UserIndex, "Asesino: " & Val(.Fields("ASSASIN")), FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "Noble: " & Val(.Fields("NOBLE")), FontTypeNames.FONTTYPE_INFO)
            Call WriteConsoleMsg(UserIndex, "Bandido: " & Val(.Fields("BANDIT")), FontTypeNames.FONTTYPE_INFO)
            
            Dim GuildID As Long
            GuildID = Val(.Fields("GUILD_INDEX"))
            If GuildID <> 0 Then
                Call WriteConsoleMsg(UserIndex, "Clan: " & modGuilds.GuildSpecialName(GuildID), FontTypeNames.FONTTYPE_INFO)
            End If
            
            Dim Ban As Byte
            Ban = Val(.Fields("BANNED"))
            Call WriteConsoleMsg(UserIndex, "Ban: " & Ban, FontTypeNames.FONTTYPE_INFO)
            
            If Ban = 1 Then
                Dim bannedBy As String
                Dim desc As String
                Dim Reason As String
                ' if rs.fields.item("rsField").value & "" = "" then
                If Not (.Fields("BANNED_BY").value & "" = "") Then
                    bannedBy = CStr(.Fields("BANNED_BY"))
                End If
                If Not (.Fields("PUNISHMENT_DESC").value & "" = "") Then
                    desc = CStr(.Fields("PUNISHMENT_DESC"))
                End If
                If Not (.Fields("PUNISHMENT_REASON").value & "" = "") Then
                    Reason = CStr(.Fields("PUNISHMENT_REASON"))
                End If
                
                Call WriteConsoleMsg(UserIndex, "Ban por: " & bannedBy & _
                    " - Motivo: " & desc & " (" & Reason & ")", FontTypeNames.FONTTYPE_INFO)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserMiniStatsDB de modDB_Functions.bas")
End Sub

Public Sub SendCharsDetailsDB(ByVal UserIndex As Integer, ByVal UserID As Long, ByRef UserName As String)
'***************************************************
'Author: Zama
'Last Modification: 05/08/2014
'05/08/2014 thesword: send current guild requests after previous requests
'Sends given user id char data to requesting userindex.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Exists?
    If UserID = 0 Then
        Call WriteConsoleMsg(UserIndex, "El usuario " & UserName & " no existe.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "USER_INFO.RACE, " & _
            "USER_INFO.CLASS, " & _
            "USER_INFO.GENDER, " & _
            "USER_STATS.NIVEL, " & _
            "USER_STATS.ORO, " & _
            "USER_STATS.ORO_BANCO, " & _
            "USER_REPUTATION.NOBLE, " & _
            "USER_REPUTATION.BOURGEOIS, " & _
            "USER_REPUTATION.RABBLE, " & _
            "USER_REPUTATION.THIEF, " & _
            "USER_REPUTATION.BANDIT, " & _
            "USER_REPUTATION.ASSASIN, " & _
            "USER_FACTION.CITY_KILLED, " & _
            "USER_FACTION.CRI_KILLED, " & _
            "USER_INFO.GUILD_INDEX, " & _
            "USER_FACTION.ARMY, " & _
            "USER_FACTION.CHAOS, " & _
            "USER_FACTION.CITY_KILLED, " & _
            "USER_FACTION.CRI_KILLED, " & _
            "USER_STATS.PLAYER_POINTS "

    Sql = Sql & _
        "FROM " & _
            "USER_STATS, " & _
            "USER_FACTION, " & _
            "USER_REPUTATION, " & _
            "USER_INFO " & _
        "WHERE " & _
            "USER_INFO.ID_USER = '" & CStr(UserID) & "' " & _
            "AND USER_STATS.ID_USER = USER_INFO.ID_USER " & _
            "AND USER_FACTION.ID_USER = USER_INFO.ID_USER " & _
            "AND USER_REPUTATION.ID_USER = USER_INFO.ID_USER "
        
    
    'Get previous guilds
    Dim PrevGuildsList As String
    PrevGuildsList = GetPrevGuildsListDB(UserID)
    If Len(PrevGuildsList) > 400 Then PrevGuildsList = ".." & Right$(PrevGuildsList, 400)
    
    'Get previous petitions
    Dim PrevPetitionsList As String
    PrevGuildsList = GetPrevPetitionsListDB(UserID)
    If Len(PrevPetitionsList) > 400 Then PrevPetitionsList = ".." & Right$(PrevPetitionsList, 400)
    
    'Get current guild requests
    Dim CurrentPetitionsList As String
    CurrentPetitionsList = GetCurrentPetitionsListDB(UserID)
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
        
    With rs
        If Not .EOF Then
        
            Dim GuildID As Long
            GuildID = CInt(.Fields("GUILD_INDEX"))
            
            Dim GuildName As String
            If ValidGuild(GuildID) Then
                GuildName = "<" & modGuilds.GuildSpecialName(GuildID) & ">"
            Else
                GuildName = "Ninguno"
            End If
            
            Dim lReputacion As Long
            lReputacion = GetPromedioReputacion( _
                CLng(.Fields("NOBLE")), _
                CLng(.Fields("BOURGEOIS")), _
                CLng(.Fields("RABBLE")), _
                CLng(.Fields("THIEF")), _
                CLng(.Fields("BANDIT")), _
                CLng(.Fields("ASSASIN")))
            
            Call Protocol.WriteCharacterInfo(UserIndex, UserName, _
                CInt(.Fields("RACE")), _
                CInt(.Fields("CLASS")), _
                CInt(.Fields("GENDER")), _
                CByte(.Fields("NIVEL")), _
                CLng(.Fields("ORO")), _
                CLng(.Fields("ORO_BANCO")), _
                lReputacion, _
                PrevPetitionsList, _
                GuildName, _
                PrevGuildsList, _
                CurrentPetitionsList, _
                CByte(.Fields("ARMY")) = 1, _
                CByte(.Fields("CHAOS")) = 1, _
                CLng(.Fields("CITY_KILLED")), _
                CLng(.Fields("CRI_KILLED")), _
                CLng(.Fields("PLAYER_POINTS")))
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendCharsDetailsDB de modDB_Functions.bas")
End Sub

Public Function GetApplicantInfoDB(ByRef UserName As String, ByVal GuildIndex As Integer, _
    ByRef lReputacion As Long, ByRef Nivel As Integer, ByRef IsArmy As Boolean, ByRef IsChaos As Boolean) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 17/01/2011
'Return needed info byref to determine wether a char can stay or not in a clan from db.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "USER_STATS.NIVEL, " & _
            "USER_REPUTATION.NOBLE, " & _
            "USER_REPUTATION.BOURGEOIS, " & _
            "USER_REPUTATION.RABBLE, " & _
            "USER_REPUTATION.THIEF, " & _
            "USER_REPUTATION.BANDIT, " & _
            "USER_REPUTATION.ASSASIN, " & _
            "USER_FACTION.ARMY, " & _
            "USER_FACTION.CHAOS "

    Sql = Sql & _
        "FROM " & _
            "USER_INFO, " & _
            "USER_STATS, " & _
            "USER_FACTION, " & _
            "USER_REPUTATION " & _
        "WHERE " & _
            "UPPER(USER_INFO.NAME) ='" & UCase$(Left$(UserName, 30)) & "' " & _
            "AND USER_STATS.ID_USER = USER_INFO.ID_USER " & _
            "AND USER_FACTION.ID_USER = USER_INFO.ID_USER " & _
            "AND USER_REPUTATION.ID_USER = USER_INFO.ID_USER "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
        
    With rs
        If .EOF Then Exit Function
 
        lReputacion = GetPromedioReputacion( _
            CLng(.Fields("NOBLE")), _
            CLng(.Fields("BOURGEOIS")), _
            CLng(.Fields("RABBLE")), _
            CLng(.Fields("THIEF")), _
            CLng(.Fields("BANDIT")), _
            CLng(.Fields("ASSASIN")))
        
        Nivel = CInt(.Fields("NIVEL"))
        IsArmy = CByte(.Fields("ARMY")) <> 0
        IsChaos = CByte(.Fields("CHAOS")) <> 0
    End With
    
    GetApplicantInfoDB = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetApplicantInfoDB de modDB_Functions.bas")
End Function

Public Sub SendUserInvTxtFromDB(ByVal UserIndex As Integer, ByVal UserID As Long, ByRef UserName As String)
'***************************************************
'Author: Zama
'Last Modification: 17/10/2014
'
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
        "WHERE ID_USER = '" & CStr(UserID) & "' " & _
            "ORDER BY SLOT ASC "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Call WriteConsoleMsg(UserIndex, "Items en inventario de " & UserName, FontTypeNames.FONTTYPE_INFO)
    
    Dim sMensaje As String
    Dim lNumItems As Long
    Dim ObjIndex As Integer
    With rs
        While Not .EOF

            ObjIndex = CInt(.Fields("OBJ_INDEX"))
            If ObjIndex > 0 Then
                sMensaje = _
                    "Objeto " & CStr(.Fields("SLOT")) & _
                    "> " & ObjData(ObjIndex).Name & _
                    " Cantidad:" & Val(.Fields("AMOUNT"))
                
                If CInt(.Fields("EQUIPPED")) = 1 Then
                    sMensaje = sMensaje & " (E)"
                End If
                
                Call WriteConsoleMsg(UserIndex, sMensaje, FontTypeNames.FONTTYPE_INFO)
                lNumItems = lNumItems + 1
            End If
            
            .MoveNext
        Wend
    End With
    
    Call WriteConsoleMsg(UserIndex, "Tiene " & CStr(lNumItems) & " objetos.", FontTypeNames.FONTTYPE_INFO)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserInvTxtFromDB de modDB_Functions.bas")
End Sub

Public Sub SendUserBovedaTxtFromDB(ByVal UserIndex As Integer, ByVal UserID As Long, ByRef UserName As String)
'***************************************************
'Author: Zama
'Last Modification: 17/10/2014
'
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
        "WHERE ID_USER = '" & CStr(UserID) & "' " & _
            "ORDER BY SLOT ASC "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Call WriteConsoleMsg(UserIndex, "Items en bóveda de " & UserName, FontTypeNames.FONTTYPE_INFO)
    
    Dim sMensaje As String
    Dim lNumItems As Long
    Dim ObjIndex As Integer
    With rs
        While Not .EOF

            ObjIndex = CInt(.Fields("OBJ_INDEX"))
            If ObjIndex > 0 Then
                sMensaje = _
                    "Objeto " & CStr(.Fields("SLOT")) & _
                    "> " & ObjData(ObjIndex).Name & _
                    " Cantidad:" & Val(.Fields("AMOUNT"))
                
                Call WriteConsoleMsg(UserIndex, sMensaje, FontTypeNames.FONTTYPE_INFO)
                lNumItems = lNumItems + 1
            End If
            
            .MoveNext
        Wend
    End With
    
    Call WriteConsoleMsg(UserIndex, "Tiene " & CStr(lNumItems) & " objetos.", FontTypeNames.FONTTYPE_INFO)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserBovedaTxtFromDB de modDB_Functions.bas")
End Sub


Public Sub ResetUserFactionDB(ByVal UserID As Long)
'***************************************************
'Author: Zama
'Last Modification: 18/10/2014
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "UPDATE USER_FACTION SET " & _
            "ARMY = '0', " & _
            "CHAOS = '0', " & _
            "CITY_KILLED = '0', " & _
            "CRI_KILLED = '0', " & _
            "CHAOS_ARMOUR_GIVEN = '0', " & _
            "ARMY_ARMOUR_GIVEN = '0', " & _
            "CHAOS_EXP_GIVEN = '0', " & _
            "ARMY_EXP_GIVEN = '0', " & _
            "CHAOS_REWARD_GIVEN = '0', " & _
            "ARMY_REWARD_GIVEN = '0', " & _
            "NUM_SIGNS = '0', " & _
            "SIGNING_LEVEL = '0', " & _
            "SIGNING_DATE = '', " & _
            "SIGNING_KILLED = '0', " & _
            "NEXT_REWARD = '0', " & _
            "ROYAL_COUNCIL = '0', " & _
            "CHAOS_COUNCIL = '0' " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
        
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ResetUserFactionDB de modDB_Functions.bas")
End Sub

Private Sub SaveUserQuestInventoryDB(ByVal UserIndex As Integer, ByVal ID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 18/01/2014
'Last Modification: -
'Saves user quest inventory into DB
'***************************************************
On Error GoTo ErrHandler:

    With UserList(UserIndex).QuestStats
        
        Dim Sql As String
        Sql = _
            "DELETE FROM USER_QUEST_INVENTORY " & _
            "WHERE ID_USER = '" & CStr(ID) & "' "
            
        Call ExecuteSql(Sql)
        
        ' Store actual
        Dim Slot As Long
        For Slot = 1 To MAX_QUEST_INVENTORY_SLOTS
            
            With .QuestInvent(Slot)
                If .ObjIndex <> 0 Then
                    Sql = _
                        "INSERT INTO USER_QUEST_INVENTORY VALUES ('" & _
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
    
    Exit Sub
ErrHandler:
    LogError ("Error en SaveUserQuestInventoryDB: " & Err.Description)
End Sub

Private Sub SaveUserQuestInfoDB(ByVal UserIndex As Integer, ByVal ID As Long, ByVal NewChar As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Saves user reputation into DB
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Delete previous
    Dim Sql As String
    If Not NewChar Then
        Sql = _
            "DELETE FROM USER_QUEST_INFO " & _
            "WHERE ID_USER = '" & CStr(ID) & "' "
            
        Call ExecuteSql(Sql)
    End If
    
    Dim QuestCounter As Long
    Dim QuestEnd As Boolean

     With UserList(UserIndex).QuestStats.Quest
         
         If .QuestIndex <> 0 Then

             ' Save Time if has quest or stage time limit
             If .QuestTimeLimit <> 0 Or .StageTimeLimit <> 0 Then
                 'Se actualiza el tiempo transcurrido en las quests con tiempo límite
                 Call AddQuestTime(UserIndex, QuestCounter)
             End If
             
             Sql = _
                 "INSERT INTO USER_QUEST_INFO VALUES ('" & _
                     CStr(ID) & "','" & _
                     CStr(QuestCounter) & "','" & _
                     CStr(.QuestIndex) & "','" & _
                     CStr(.CurrentStage) & "','" & _
                     CStr(.QuestTime) & "','" & _
                     CStr(.StageTime) & "','" & _
                     CStr(.QuestTimeLimit) & "','" & _
                     CStr(.StageTimeLimit) & "','" & _
                     CStr(.Frags.NumCitizens) & "','" & _
                     CStr(.Frags.NumPks) & "','" & _
                     CStr(.Frags.NumArmies) & "','" & _
                     CStr(.Frags.NumChaos) & "','" & _
                     CStr(.NPCsKilled(1)) & "','" & _
                     CStr(.NPCsKilled(2)) & "','" & _
                     CStr(.NPCsKilled(3)) & "','" & _
                     CStr(.NPCsKilled(4)) & "','" & _
                     CStr(.NPCsKilled(5)) & "','" & _
                     Format$(.AceptedQuestTime, "yyyy-mm-dd h:mm:ss") & "'" & _
                 ")"
                 
             Call ExecuteSql(Sql)
         End If
         
     End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveUserQuestInfoDB de modDB_Functions.bas")
End Sub

Public Sub SaveUserQuestRecordDB(ByVal ID As Long, ByVal QuestID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 18/01/2014
'Last Modification: -
'Saves user quest history into DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "INSERT INTO USER_QUEST_RECORD VALUES ('" & _
            CStr(ID) & "','" & _
            CStr(QuestID) & "','" & _
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "'" & _
        ")"
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveUserQuestRecordDB de modDB_Functions.bas")
End Sub

Public Function GetPrevGuildsListDB(ByVal UserID As Long) As String
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'REturns user previous guild history info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "GUILD_ID " & _
        "FROM " & _
            "USER_GUILD_RECORD " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)

    Dim GuildList As String
    With rs
        While Not .EOF
            
            GuildList = GuildList & _
                modGuilds.GuildName(CInt(.Fields("GUILD_ID"))) & ", "
            
            .MoveNext
        Wend
    End With
    
    If Len(GuildList) > 0 Then
        GuildList = Left$(GuildList, Len(GuildList) - 2)
    End If
    
    GetPrevGuildsListDB = GuildList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetPrevGuildsListDB de modDB_Functions.bas")
End Function

Public Function GetPrevPetitionsListDB(ByVal UserID As Long) As String
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'REturns user previous guild history info from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "GUILD_ID " & _
        "FROM " & _
            "USER_GUILD_PETITIONS_RECORD " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)

    Dim GuildList As String
    With rs
        While Not .EOF
            
            GuildList = GuildList & _
                modGuilds.GuildName(CInt(.Fields("GUILD_ID"))) & ", "
            
            .MoveNext
        Wend
    End With
    
    If Len(GuildList) > 0 Then
        GuildList = Left$(GuildList, Len(GuildList) - 2)
    End If
    
    GetPrevPetitionsListDB = GuildList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetPrevPetitionsListDB de modDB_Functions.bas")
End Function

Public Function GetCurrentPetitionsListDB(ByVal UserID As Long) As String
'***************************************************
'Author: thesword
'Last Modification: 05/08/2014
'Returns user current active guild requests
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_GUILD " & _
        "FROM " & _
            "GUILD_REQUEST " & _
        "WHERE ID_USER = '" & CStr(UserID) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)

    Dim GuildList As String
    With rs
        While Not .EOF
            
            GuildList = GuildList & _
                modGuilds.GuildName(CInt(.Fields("ID_GUILD"))) & ", "
            
            .MoveNext
        Wend
    End With
    
    If Len(GuildList) > 0 Then
        GuildList = Left$(GuildList, Len(GuildList) - 2)
    End If
    
    GetCurrentPetitionsListDB = GuildList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetCurrentPetitionsListDB de modDB_Functions.bas")
End Function

Public Sub SaveUserVoteDB(ByVal ID As Long, ByVal PollID As Long, ByVal PollOption As Integer, _
    ByRef Email As String)
'***************************************************
'Author: ZaMa
'Creation Date: 18/01/2014
'Last Modification: -
'Saves user poll vote into DB
'***************************************************
On Error GoTo ErrHandler
  
    Email = Left(Email, 50)
    
    Dim Sql As String
    Sql = _
        "INSERT INTO USER_POLLS (ID_USER,POLL_ID,POLL_OPTION,EMAIL,EVENT_DATE) VALUES ('" & _
            CStr(ID) & "','" & _
            CStr(PollID) & "','" & _
            CStr(PollOption) & "','" & _
            EscapeString(Left$(Email, 50)) & "','" & _
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "'" & _
        ")"
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveUserVoteDB de modDB_Functions.bas")
End Sub

Public Sub GetUserPollInfo(ByVal UserID As Long, ByVal PollID As Integer, _
    ByRef UserEmail As String, ByRef YaVoto As Boolean, ByRef YaVotoMail As Boolean)
On Error GoTo ErrHandler
  
    
'***************************************************
'Author: ZaMa
'Last Modification: 18/01/2014
'Returns user previous guild history info from DB
'***************************************************
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_USER, " & _
            "UPPER(EMAIL) AS EMAIL " & _
        "FROM " & _
            "USER_POLLS " & _
        "WHERE POLL_ID = '" & CStr(PollID) & "' " & _
            "AND (" & _
                "ID_USER = '" & CStr(UserID) & "' " & _
                "OR UPPER(EMAIL) = '" & UCase$(UserEmail) & "' " & _
            ") "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)

    With rs
        While Not .EOF
            
            YaVoto = YaVoto Or (CLng(.Fields("ID_USER")) = UserID)
            YaVotoMail = YaVotoMail Or (CStr(.Fields("EMAIL")) = UCase$(UserEmail))
            
            .MoveNext
        Wend
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetUserPollInfo de modDB_Functions.bas")
End Sub

Public Function SaveAccountInfoDB(ByRef accountId As Long, ByRef sName As String, ByRef sEmail As String, _
    ByRef sPassword As String, ByRef sSecretQuestion As String, ByRef sAnswer As String, _
    ByVal activationStatus As eAccountStatus) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 24/01/2014
'Last Modification: -
'Saves account info in DB.
'***************************************************
On Error GoTo ErrHandler
    
    Dim Sql As String
    
    sName = Left(sName, 30)
    sEmail = Left(sEmail, 50)
    sPassword = Left(sPassword, 32)
    sSecretQuestion = Left(sSecretQuestion, 50)
    sAnswer = Left(sAnswer, 50)
    
    Sql = _
        "INSERT INTO ACCOUNT_INFO " & _
        "(NAME," & _
        "EMAIL," & _
        "PASSWORD," & _
        "SECRET_QUESTION," & _
        "ANSWER," & _
        "STATUS," & _
        "BAN_DETAIL," & _
        "CREATION_DATE," & _
        "PROFILE_NAME," & _
        "BANK_GOLD," & _
        "BANK_PASSWORD) "

Sql = Sql & _
        "VALUES ('" & _
            sName & "','" & _
            sEmail & "','" & _
            sPassword & "','" & _
            sSecretQuestion & "','" & _
            EscapeString(sAnswer) & "','" & _
            CStr(activationStatus) & "','" & _
            vbNullString & "','" & _
            Format$(Now, "yyyy-mm-dd h:mm:ss") & "','" & _
            vbNullString & "'," & _
            "0,'" & _
            vbNullString & "'" & _
        ")"
    
    Call ExecuteSql(Sql)
    
    ' Retrieve ID_ACCOUNT
    Sql = "SELECT LAST_INSERT_ID()"
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    accountId = CLng(rs.Fields(0))
    
    SaveAccountInfoDB = True
    
    Exit Function
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
End Function

Public Sub SaveAccountCharShareDB(ByVal OwnerAccountID As Long, ByVal SharedAccountID As Long, ByVal UserID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 24/01/2014
'Last Modification: -
'Saves account char sharing info in DB.
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO ACCOUNT_CHAR_SHARE VALUES ('" & _
            CStr(OwnerAccountID) & "','" & _
            CStr(SharedAccountID) & "', " & _
            CStr(UserID) & "', " & _
            Format(Date, "yyyy-mm-dd") & "','" & _
            CStr(Time) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    Exit Sub
    
ErrHandler:
    Call LogErrorDB(Err.Description, Sql)
End Sub

Public Function GetAccountID(ByRef sAccountName As String, Optional ByRef sPassword As String, _
    Optional ByRef sEmail As String, Optional ByRef sSecretQuestion As String, Optional ByRef sAnswer As String, _
    Optional ByRef iStatus As Integer, Optional ByRef sBanDetail As String) As Long
'***************************************************
'Author: ZaMa
'Creation Date: 24/01/2014
'Last Modification: -
'Returns account DB ID. Optionally, returns byref other info.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_ACCOUNT, " & _
            "PASSWORD, " & _
            "SECRET_QUESTION, " & _
            "ANSWER, " & _
            "STATUS, " & _
            "BAN_DETAIL, " & _
            "EMAIL " & _
        "FROM " & _
            "ACCOUNT_INFO " & _
        "WHERE NAME ='" & Left$(sAccountName, 30) & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    With rs
        If Not .EOF Then
            sPassword = CStr(.Fields("PASSWORD"))
            sSecretQuestion = CStr(.Fields("SECRET_QUESTION"))
            sAnswer = CStr(.Fields("ANSWER"))
            iStatus = CInt(.Fields("STATUS"))
            sBanDetail = CStr(.Fields("BAN_DETAIL"))
            sEmail = CStr(.Fields("EMAIL"))
            
            GetAccountID = CLng(.Fields("ID_ACCOUNT"))
        End If
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountID de modDB_Functions.bas")
End Function

Public Function GetAccountData(ByRef sField As String, _
    ByVal accountId As Long) As String
'***************************************************
'Author: ZaMa
'Creation Date: 24/01/2014
'Last Modification: -
'Returns an account field
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "SELECT " & _
            sField & " " & _
        "FROM " & _
            "ACCOUNT_INFO " & _
        "WHERE ID_ACCOUNT ='" & CStr(accountId) & "' "

    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)

    If Not rs.EOF Then
        GetAccountData = CStr(rs.Fields(sField))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountData de modDB_Functions.bas")
End Function

Public Function AccountEmailExists(ByRef sEmail As String) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 24/01/2014
'Last Modification: -
'Returns True if account email exists
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_ACCOUNT " & _
        "FROM " & _
            "ACCOUNT_INFO " & _
        "WHERE EMAIL ='" & sEmail & "' "
        
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If rs.EOF Then Exit Function
       
    AccountEmailExists = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountEmailExists de modDB_Functions.bas")
End Function

Public Sub UpdateAccountMail(ByVal nAccountID As Long, ByRef sMail As String)
'***************************************************
'Author: D'Artagnan
'Date: 05/01/2015
'Update the account email.
'***************************************************
On Error GoTo ErrHandler
  

    sMail = Left(sMail, 50)

    Call ExecuteSql("UPDATE ACCOUNT_INFO SET EMAIL = '" & sMail & _
                    "' WHERE ID_ACCOUNT = '" & CStr(nAccountID) & "'")
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateAccountMail de modDB_Functions.bas")
End Sub

Public Sub UpdateCharPassword(ByRef UserName As String, ByRef sNewPassword As String)
'***************************************************
'Author: ZaMa
'Creation Date: 25/01/2014
'Last Modification: -
'Updates account password.
'***************************************************
On Error GoTo ErrHandler
  

    sNewPassword = Left(sNewPassword, 32)
    
    Dim Sql As String
    Sql = _
        "UPDATE " & _
    "ACCOUNT_INFO " & _
    "SET PASSWORD = '" & sNewPassword & "' " & _
    "WHERE ID_ACCOUNT = " & GetAccountIDByUserID(GetUserID(UserName))

    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateCharPassword de modDB_Functions.bas")
End Sub

Public Sub UpdateAccountPassword(ByVal accountId As Long, ByRef sNewPassword As String, ByVal fromMd5Password As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 25/01/2014
'Last Modification: -
'Updates account password.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String

    ' If the password we are going to save is not in MD5 format
    ' we need to hash the string. Let's do it in the database directly.
    If fromMd5Password = False Then
        Sql = _
            "UPDATE " & _
                "ACCOUNT_INFO " & _
            "SET PASSWORD = UPPER(MD5('" & sNewPassword & "')) " & _
            "WHERE ID_ACCOUNT ='" & CStr(accountId) & "' "
    Else
        sNewPassword = Left(sNewPassword, 32)
        
        Sql = _
        "UPDATE " & _
            "ACCOUNT_INFO " & _
        "SET PASSWORD = '" & sNewPassword & "' " & _
        "WHERE ID_ACCOUNT ='" & CStr(accountId) & "' "
    End If
    
        
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateAccountPassword de modDB_Functions.bas")
End Sub

Public Sub GetBanDetails(ByVal nUserID As Long, ByRef sAdminName As String, ByRef sDesc As String, ByRef dEndDate As Date)
'***************************************************
'Author: D'Artagnan
'Last Modification: 07/12/2014
'26/03/2012: Nightw -  Changed the way we retrieve the punishment information
'Retrieve punisher name and description.
'07/12/2014: Changed the rsQuery.RecordCount to use the rsQuery.EOF and removed some garbage code.
'***************************************************
On Error GoTo ErrHandler
  
    Dim rsQuery As Recordset

    Dim str As String
    str = "SELECT IFNULL(UIP.NAME, '') as NAME, IFNULL(PT.Description, '') as DESCRIPTION, IFNULL(UP.END_DATE, '2025-12-30 00:00:00') AS END_DATE " & _
                                "FROM USER_INFO UI " & _
                                "LEFT JOIN USER_PUNISHMENT UP " & _
                                "   ON UI.ID_BAN_PUNISHMENT = UP.ID_PUNISHMENT " & _
                                "LEFT JOIN PUNISHMENT_TYPE PT " & _
                                "   ON UP.ID_PUNISHMENT_TYPE = PT.ID " & _
                                "LEFT JOIN USER_INFO UIP " & _
                                "   ON UIP.ID_USER = UP.ID_PUNISHER " & _
                                "WHERE UI.ID_USER = " & nUserID
                                
    Set rsQuery = ExecuteSql(str)
    
   If Not rsQuery.EOF > 0 Then
                
        sAdminName = CStr(rsQuery.Fields("NAME"))
        sDesc = CStr(rsQuery.Fields("DESCRIPTION"))
        dEndDate = CDate(rsQuery.Fields("END_DATE"))
        
        If sDesc = vbNullString Then
            sDesc = "desconocido."
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetBanDetails de modDB_Functions.bas")
End Sub

Public Sub GetPunishmentTypeCount()
'***************************************************
'Author: Nightw
'Last Modification: 01/09/2014
'Retrieve punishment types
'***************************************************
On Error GoTo ErrHandler
  
    Dim JailCount As Integer
    Dim BanCount As Integer
    Dim I As Integer, j As Integer
    I = 0
    j = 0
    
    Dim rsQuery As Recordset
    Set rsQuery = ExecuteSql("SELECT (SELECT COUNT(1) " & _
                            "FROM PUNISHMENT_TYPE " & _
                            "WHERE BASE_TYPE = 1) as JAIL,(SELECT COUNT(1) " & _
                            "FROM PUNISHMENT_TYPE " & _
                            "WHERE BASE_TYPE = 2) as BAN")
    
    
    If Not rsQuery.EOF Then
        JailCount = rsQuery.Fields("JAIL")
        BanCount = rsQuery.Fields("BAN")
    End If
    
    
    ReDim listBanTypes(BanCount)
    ReDim listJailTypes(JailCount)
    
    
    Call GetPunishmentListByType(PUNISHMENT_SUBTYPE_BAN, listBanTypes)
    Call GetPunishmentListByType(PUNISHMENT_SUBTYPE_JAIL, listJailTypes)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetPunishmentTypeCount de modDB_Functions.bas")
End Sub

'***************************************************
'Author: Nightw
'Last Modification: 01/09/2014
'Get a a list of punishments by type
'***************************************************
Public Sub GetPunishmentListByType(ByVal punishmentType As Integer, ByRef PunishmentList() As tPunishmentType)
    Dim I As Integer, j As Integer
    I = 0
    j = 0
    Dim rsQuery As Recordset
    Set rsQuery = ExecuteSql("SELECT * FROM PUNISHMENT_TYPE WHERE ENABLED = 1 AND BASE_TYPE = " & CStr(punishmentType))
                            
    While Not rsQuery.EOF
        With PunishmentList(I)
            .ID = rsQuery.Fields("ID")
            
            .Name = rsQuery.Fields("DESCRIPTION")
            .BaseType = PUNISHMENT_SUBTYPE_BAN
            ReDim .Rules(0)
        End With
        I = I + 1
        rsQuery.MoveNext
    Wend
    
    I = 0
    j = 0

    Set rsQuery = ExecuteSql("SELECT * FROM PUNISHMENT_TYPE_RULES WHERE PUNISHMENT_TYPE_RULES.ID_PUNISHMENT_TYPE IN (SELECT ID FROM PUNISHMENT_TYPE WHERE BASE_TYPE = " & CStr(punishmentType) & ")")
                    
    While Not rsQuery.EOF
        For I = 0 To UBound(PunishmentList) - 1

            If PunishmentList(I).ID = rsQuery.Fields("ID_PUNISHMENT_TYPE") Then
                On Error Resume Next
                j = UBound(PunishmentList(I).Rules) + 1
                On Error GoTo Err:

                ReDim Preserve PunishmentList(I).Rules(j)
                PunishmentList(I).Rules(j).Count = rsQuery.Fields("PUNISHMENT_COUNT")
                PunishmentList(I).Rules(j).severity = rsQuery.Fields("PUNISHMENT_SEVERITY")

            End If
        Next I
        rsQuery.MoveNext
    Wend

    Exit Sub
Err:
End Sub

Public Function FormatDateDB(ByVal value As Date) As String
'***************************************************
'Author: D'Artagnan
'Last Modification: 05/02/2015
'Just for dates consistency.
'***************************************************
On Error GoTo ErrHandler
  
    FormatDateDB = Format(value, "yyyy-mm-dd hh:mm:ss")
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function FormatDateDB de modDB_Functions.bas")
End Function

Public Sub SaveUserPassiveDB(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells)
On Error GoTo ErrHandler
  
    Dim strQuery As String
    Dim rsQuery As Recordset
    strQuery = "INSERT INTO USER_PASSIVE_SPELLS (ID_USER, ID_PASSIVE, SLOT) VALUES (" & UserList(UserIndex).ID & _
                "," & Passive & "," & Passive & ")"
    
    Set rsQuery = ExecuteSql(strQuery)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveUserPassiveDB de modDB_Functions.bas")
End Sub
