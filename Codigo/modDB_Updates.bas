Attribute VB_Name = "modDB_Updates"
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

Private Const TABLE_NOT_EXISTS As Long = -2147217865

Public Sub CheckDbUpdates()
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Verifies if there's any update to apply
'***************************************************
On Error GoTo ErrHandler
  

    'Load last UpdateCode
    Dim UpdateCode As Integer
    UpdateCode = NextUpdateCode
    
    ' Apply DB updates
    Dim LastUpdateCode As Integer
    LastUpdateCode = ApplyUpdate(UpdateCode)
    
    ' Update code
    If LastUpdateCode > UpdateCode Then
        Call UpdateDBCode("UPDATE_CODE", LastUpdateCode)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CheckDbUpdates de modDB_Updates.bas")
End Sub

Private Function ApplyUpdate(ByVal NumUpdate As Integer) As Integer
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Applies several db updates
'***************************************************
On Error GoTo ErrHandler
    
    Dim sql As String
    
    Select Case NumUpdate
        
        Case 2
            ' TABLE: ACCOUNT_INFO
            sql = _
                "CREATE TABLE ACCOUNT_INFO (" & _
                    "ID_ACCOUNT INT(10) AUTO_INCREMENT, " & _
                    "NAME VARCHAR(30), " & _
                    "EMAIL VARCHAR(50), " & _
                    "PASSWORD VARCHAR(32), " & _
                    "SECRET_QUESTION VARCHAR(50), " & _
                    "ANSWER VARCHAR(50), " & _
                    "ACTIVATION_CODE INT(10), " & _
                    "STATUS TINYINT, " & _
                    "BAN_DETAIL VARCHAR(100), " & _
                    "CREATION_DATE DATE, " & _
                    "CREATION_TIME VARCHAR(20), " & _
                    "PROFILE_NAME VARCHAR(30), " & _
                    "PRIMARY KEY (ID_ACCOUNT)" & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
            ' TABLE: ACCOUNT_CHAR_SHARE
            sql = _
                "CREATE TABLE ACCOUNT_CHAR_SHARE (" & _
                    "ID_ACCOUNT_OWNER INT(10), " & _
                    "ID_ACCOUNT_SHARED INT(10), " & _
                    "ID_USER INT(10), " & _
                    "SHARE_DATE DATE, " & _
                    "SHARE_TIME VARCHAR(20), " & _
                    "PRIMARY KEY (ID_ACCOUNT_SHARED, ID_USER)" & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
            sql = _
                "ALTER TABLE USER_INFO ADD (" & _
                    "ID_ACCOUNT INT(10) " & _
                ")"
                
            Call ExecuteSql(sql)
            
             ' Next update
            ApplyUpdate = ApplyUpdate(NumUpdate + 1)
            
        Case 1
            
            ' TABLE: USER_QUEST_RECORD
            sql = _
                "CREATE TABLE USER_QUEST_RECORD (" & _
                    "ID_USER INT(10), " & _
                    "QUEST_ID MEDIUMINT, " & _
                    "DATE_TIME VARCHAR(30) " & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
            ' TABLE: USER_QUEST_INFO
            sql = _
                "CREATE TABLE USER_QUEST_INFO (" & _
                    "ID_USER INT(10), " & _
                    "SLOT TINYINT, " & _
                    "QUEST_ID MEDIUMINT, " & _
                    "STAGE_ID MEDIUMINT, " & _
                    "QUEST_TIME MEDIUMINT, " & _
                    "STAGE_TIME MEDIUMINT, " & _
                    "QUEST_TIME_LIMIT MEDIUMINT, " & _
                    "STAGE_TIME_LIMIT MEDIUMINT, " & _
                    "CITIZENS_KILLED MEDIUMINT, " & _
                    "PKS_KILLED MEDIUMINT, " & _
                    "ARMIES_KILLED MEDIUMINT, " & _
                    "CHAOS_KILLED MEDIUMINT, " & _
                    "NPC_KILLED1 MEDIUMINT, " & _
                    "NPC_KILLED2 MEDIUMINT, " & _
                    "NPC_KILLED3 MEDIUMINT, " & _
                    "NPC_KILLED4 MEDIUMINT, " & _
                    "NPC_KILLED5 MEDIUMINT, " & _
                    "DATE_TIME VARCHAR(30) " & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
            ' TABLE: USER_GUILD_RECORD
            sql = _
                "CREATE TABLE USER_GUILD_RECORD (" & _
                    "ID_USER INT(10), " & _
                    "GUILD_ID MEDIUMINT, " & _
                    "DATE_TIME VARCHAR(30), " & _
                    "PRIMARY KEY (ID_USER, GUILD_ID)" & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
            ' TABLE: USER_GUILD_PETITIONS_RECORD
            sql = _
                "CREATE TABLE USER_GUILD_PETITIONS_RECORD (" & _
                    "ID_USER INT(10), " & _
                    "GUILD_ID MEDIUMINT, " & _
                    "DATE_TIME VARCHAR(30), " & _
                    "PRIMARY KEY (ID_USER, GUILD_ID)" & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
            ' TABLE: USER_POLLS
            sql = _
                "CREATE TABLE USER_POLLS (" & _
                    "ID_USER INT(10), " & _
                    "POLL_ID MEDIUMINT, " & _
                    "POLL_OPTION TINYINT, " & _
                    "EMAIL VARCHAR(50), " & _
                    "DATE_TIME VARCHAR(30), " & _
                    "PRIMARY KEY (ID_USER, POLL_ID)" & _
                ")" & _
                "ENGINE=InnoDB "
                
            Call ExecuteSql(sql)
            
             ' Next update
            ApplyUpdate = ApplyUpdate(NumUpdate + 1)
            
        ' Default config
        Case 0
            CreateInitialTables
            
            ' Next update
            ApplyUpdate = ApplyUpdate(NumUpdate + 1)
            
        Case Else
            ApplyUpdate = NumUpdate
    End Select
        
    Exit Function
ErrHandler:
    Call MsgBox("Error en la actualización " & NumUpdate & "! " & vbCrLf & _
        "Error " & Err.Description, vbCritical)
End Function

Private Function NextUpdateCode() As Integer
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Verifies if there's any update to apply
'***************************************************
On Error GoTo ErrHandler

    Dim sql As String
    sql = _
        "SELECT CODE " & _
        "FROM CODES " & _
        "WHERE DESCRIP = 'UPDATE_CODE' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(sql)
    
    NextUpdateCode = CInt(rs.Fields("CODE"))
    
    Set rs = Nothing
    
    Exit Function
ErrHandler:
    ' If first time, table is created in update number 0
    If Err.Number <> TABLE_NOT_EXISTS Then
        Err.Raise Err.Number, Err.source, Err.Description, Err.HelpFile, Err.HelpContext
    End If

End Function

Private Sub CreateInitialTables()
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: 04/06/2014 (D'Artagnan)
'Initial tables/values
'04/06/2014: D'Artagnan - Increased 'DESCRIP' field size in the errors table.
'***************************************************
On Error GoTo ErrHandler
  

    Dim sql As String
    
    ' TABLE: CODES
    sql = _
        "CREATE TABLE CODES (" & _
            "DESCRIP VARCHAR(20)," & _
            "CODE SMALLINT " & _
        ")"
        
    Call ExecuteSql(sql)
    
    ' INSERT: Default update code value
    sql = _
        "INSERT INTO CODES (DESCRIP, CODE) VALUES ('UPDATE_CODE', '0')"
    
    Call ExecuteSql(sql)
    
    ' TABLE: USER_INFO
    sql = _
        "CREATE TABLE USER_INFO (" & _
            "ID_USER INT(10) AUTO_INCREMENT, " & _
            "NAME VARCHAR(30), " & _
            "EMAIL VARCHAR(50), " & _
            "PASSWORD VARCHAR(32), " & _
            "GENDER TINYINT, " & _
            "RACE TINYINT, " & _
            "CLASS TINYINT, " & _
            "HOME TINYINT, " & _
            "DESCRIP VARCHAR(50), " & _
            "PUNISHMENT TINYINT, " & _
            "HEADING TINYINT, " & _
            "HEAD MEDIUMINT, " & _
            "BODY MEDIUMINT, " & _
            "WEAPON_ANIM MEDIUMINT, " & _
            "SHIELD_ANIM MEDIUMINT, " & _
            "HELMET_ANIM MEDIUMINT, " & _
            "UP_TIME INT, " & _
            "LAST_IP VARCHAR(20), "
    sql = sql & _
            "LAST_POS VARCHAR(11), " & _
            "WEAPON_SLOT TINYINT, " & _
            "ARMOUR_SLOT TINYINT, " & _
            "HELMET_SLOT TINYINT, " & _
            "SHIELD_SLOT TINYINT, " & _
            "BOAT_SLOT TINYINT, " & _
            "MUNITION_SLOT TINYINT, " & _
            "SACKPACK_SLOT TINYINT, " & _
            "RING_SLOT TINYINT, " & _
            "GUILD_INDEX MEDIUMINT, " & _
            "REQUESTING_GUILD MEDIUMINT, " & _
            "GUILD_REJECT_DETAIL VARCHAR(100), " & _
            "BANNED TINYINT, " & _
            "LOGGED TINYINT, " & _
            "TRAINNING_TIME INT, " & _
            "PRIMARY KEY(ID_USER) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_FLAGS
    sql = _
        "CREATE TABLE USER_FLAGS(" & _
            "ID_USER INT(10), " & _
            "MUERTO TINYINT, " & _
            "ESCONDIDO TINYINT, " & _
            "HAMBRE TINYINT UNSIGNED, " & _
            "SED TINYINT UNSIGNED, " & _
            "DESNUDO TINYINT, " & _
            "BAN TINYINT, " & _
            "NAVEGANDO TINYINT, " & _
            "ENVENENADO TINYINT, " & _
            "PARALIZADO TINYINT, " & _
            "LAST_MAP SMALLINT " & _
            ")" & _
        "ENGINE=InnoDB "

    Call ExecuteSql(sql)

    ' TABLE: USER_STATS
    sql = _
        "CREATE TABLE USER_STATS (" & _
            "ID_USER INT(10), " & _
            "ORO INT, " & _
            "ORO_BANCO INT, " & _
            "HP_MAX SMALLINT, " & _
            "HP_MIN SMALLINT, " & _
            "STAMINA_MAX SMALLINT, " & _
            "STAMINA_MIN SMALLINT, " & _
            "MANA_MAX SMALLINT, " & _
            "MANA_MIN SMALLINT, " & _
            "HIT_MAX SMALLINT, " & _
            "HIT_MIN SMALLINT, " & _
            "AGUA_MAX SMALLINT, " & _
            "AGUA_MIN SMALLINT, " & _
            "HAMBRE_MAX SMALLINT, " & _
            "HAMBRE_MIN SMALLINT, " & _
            "SKILLS SMALLINT, " & _
            "EXP INT, "
    sql = sql & _
            "NIVEL TINYINT, " & _
            "EXP_NEXT INT, " & _
            "USERS_KILLED MEDIUMINT, " & _
            "NPCS_KILLED MEDIUMINT, " & _
            "PLAYER_POINTS INT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_FACTION
    sql = _
        "CREATE TABLE USER_FACTION (" & _
            "ID_USER INT(10), " & _
            "ARMY TINYINT, " & _
            "CHAOS TINYINT, " & _
            "CITY_KILLED MEDIUMINT, " & _
            "CRI_KILLED MEDIUMINT, " & _
            "CHAOS_ARMOUR_GIVEN TINYINT, " & _
            "ARMY_ARMOUR_GIVEN TINYINT, " & _
            "CHAOS_EXP_GIVEN TINYINT, " & _
            "ARMY_EXP_GIVEN TINYINT, " & _
            "CHAOS_REWARD_GIVEN TINYINT, " & _
            "ARMY_REWARD_GIVEN TINYINT, " & _
            "NUM_SIGNS TINYINT, " & _
            "SIGNING_LEVEL TINYINT, " & _
            "SIGNING_DATE VARCHAR(30), " & _
            "SIGNING_KILLED MEDIUMINT, " & _
            "NEXT_REWARD INT, " & _
            "ROYAL_COUNCIL TINYINT, " & _
            "CHAOS_COUNCIL TINYINT, " & _
            "EXPELLER VARCHAR(20) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_INVENTORY
    sql = _
        "CREATE TABLE USER_INVENTORY (" & _
            "ID_USER INT(10), " & _
            "SLOT TINYINT, " & _
            "OBJ_INDEX MEDIUMINT, " & _
            "AMOUNT MEDIUMINT, " & _
            "EQUIPPED TINYINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_BANK
    sql = _
        "CREATE TABLE USER_BANK (" & _
            "ID_USER INT(10), " & _
            "SLOT TINYINT, " & _
            "OBJ_INDEX MEDIUMINT, " & _
            "AMOUNT MEDIUMINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_SPELLS
    sql = _
        "CREATE TABLE USER_SPELLS (" & _
            "ID_USER INT(10), " & _
            "SLOT TINYINT, " & _
            "SPELL_INDEX MEDIUMINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_SKILLS
    sql = _
        "CREATE TABLE USER_SKILLS (" & _
            "ID_USER INT(10), " & _
            "SKILL TINYINT, " & _
            "NATURAL_AMOUNT TINYINT, " & _
            "ASSIGNED_AMOUNT TINYINT, " & _
            "SKILL_EXP_NEXT_LEVEL MEDIUMINT, " & _
            "SKILL_EXP MEDIUMINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_PETS
    sql = _
        "CREATE TABLE USER_PETS (" & _
            "ID_USER INT(10), " & _
            "NUM_PET TINYINT, " & _
            "NPC_INDEX MEDIUMINT, " & _
            "NPC_TYPE MEDIUMINT, " & _
            "NPC_LIFE MEDIUMINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_ATTRIBUTES
    sql = _
        "CREATE TABLE USER_ATTRIBUTES (" & _
            "ID_USER INT(10), " & _
            "STRENGHT TINYINT, " & _
            "DEXERITY TINYINT, " & _
            "INTELLIGENCE TINYINT, " & _
            "CHARISM TINYINT, " & _
            "HEALTH TINYINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    
    ' TABLE: USER_REPUTATION
    sql = _
        "CREATE TABLE USER_REPUTATION (" & _
            "ID_USER INT(10), " & _
            "ASSASIN MEDIUMINT, " & _
            "BANDIT MEDIUMINT, " & _
            "BOURGEOIS MEDIUMINT, " & _
            "THIEF MEDIUMINT, " & _
            "NOBLE MEDIUMINT, " & _
            "RABBLE MEDIUMINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: CRITIC_EVENTS
    sql = _
        "CREATE TABLE CRITIC_EVENTS (" & _
            "ID_EVENT INT(10) AUTO_INCREMENT, " & _
            "EVENT_DATE DATE, " & _
            "EVENT_TIME VARCHAR(20), " & _
            "DESCRIP VARCHAR(100), " & _
            "PRIMARY KEY(ID_EVENT) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_CONECTIONS
    sql = _
        "CREATE TABLE USER_CONECTIONS (" & _
            "ID_EVENT INT(20) AUTO_INCREMENT, " & _
            "CONN_DATE DATE, " & _
            "CONN_TIME VARCHAR(20), " & _
            "USER_NAME VARCHAR(20), " & _
            "USER_INDEX INT(5), " & _
            "DESCRIP VARCHAR(50), " & _
            "IP VARCHAR(15), " & _
            "PRIMARY KEY(ID_EVENT) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_PUNISHMENT
    sql = _
        "CREATE TABLE USER_PUNISHMENT (" & _
            "ID_PUNISHMENT INT(10) AUTO_INCREMENT, " & _
            "ID_USER INT(10), " & _
            "EVENT_DATE DATE, " & _
            "EVENT_TIME VARCHAR(20), " & _
            "PUNISHER_NAME VARCHAR(20), " & _
            "DESCRIP VARCHAR(100), " & _
            "PRIMARY KEY(ID_PUNISHMENT) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_MESSAGES
    sql = _
        "CREATE TABLE USER_MESSAGES (" & _
            "ID_USER INT(10), " & _
            "MSG_INDEX SMALLINT, " & _
            "MESSAGE VARCHAR(100), " & _
            "UNREAD SMALLINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_INFO
    sql = _
        "CREATE TABLE GUILD_INFO (" & _
            "ID_GUILD INT(10) NOT NULL AUTO_INCREMENT, " & _
            "NAME VARCHAR(30), " & _
            "SPECIAL_NAME VARCHAR(30), " & _
            "FOUNDER_ID INT(10), " & _
            "LEADER_ID INT(10), " & _
            "DESCRIPTION VARCHAR(100), " & _
            "ANTIFACTIONS TINYINT, " & _
            "ALIGNEMENT TINYINT, " & _
            "NEWS VARCHAR(100), " & _
            "CREATION_DATE DATE, " & _
            "WEB VARCHAR(30), " & _
            "ELECTIONS_OPENED TINYINT, " & _
            "ELECTIONS_END_DATE DATE, " & _
            "POINTS INT(10), " & _
            "LEVEL INT(3), " & _
            "APROVAL_POINTS INT(6), " & _
            "PRIMARY KEY(ID_GUILD) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_CODEX
    sql = _
        "CREATE TABLE GUILD_CODEX (" & _
            "ID_GUILD INT(10), " & _
            "CODEX_INDEX TINYINT, " & _
            "CODEX VARCHAR(30) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_MEMBER
    sql = _
        "CREATE TABLE GUILD_MEMBER (" & _
            "ID_MEMBER INT(10) AUTO_INCREMENT, " & _
            "ID_GUILD INT(10), " & _
            "ID_USER INT(10), PRIMARY KEY(ID_MEMBER, ID_GUILD) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_REQUEST
    sql = _
        "CREATE TABLE GUILD_REQUEST (" & _
            "ID_REQUEST INT(10) AUTO_INCREMENT, " & _
            "ID_GUILD INT(10), " & _
            "ID_USER INT(10), " & _
            "REQUEST_DETAIL VARCHAR(100), PRIMARY KEY(ID_REQUEST, ID_GUILD)  " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_RELATION
    sql = _
        "CREATE TABLE GUILD_RELATION (" & _
            "ID_GUILD INT(10), " & _
            "ID_GUILD_RELATION INT(10), " & _
            "RELATION TINYINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_PROPOSAL
    sql = _
        "CREATE TABLE GUILD_PROPOSAL (" & _
            "ID_GUILD INT(10), " & _
            "ID_GUILD_PROPOSAL INT(10), " & _
            "PROPOSAL_DETAIL VARCHAR (100), " & _
            "RELATION TINYINT " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: GUILD_VOTATION
    sql = _
        "CREATE TABLE GUILD_VOTATION (" & _
            "ID_GUILD INT(10), " & _
            "ID_USER INT(10), " & _
            "ID_VOTED_USER INT(10) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: ERRORES
    sql = _
        "CREATE TABLE ERRORES (" & _
            "ID_ERROR INT(10) AUTO_INCREMENT, " & _
            "EVENT_DATE DATE, " & _
            "EVENT_TIME VARCHAR(20), " & _
            "DESCRIP VARCHAR(200), " & _
            "PRIMARY KEY(ID_ERROR) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: STATICTICS
    sql = _
        "CREATE TABLE STATICTICS (" & _
            "ID_STATICTIC INT(10) AUTO_INCREMENT, " & _
            "EVENT_DATE DATE, " & _
            "EVENT_TIME VARCHAR(20), " & _
            "ID_USER INT(10), " & _
            "DESCRIP VARCHAR(100), " & _
            "PRIMARY KEY(ID_STATICTIC) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
     ' TABLE: USER_BAN_DETAIL
    sql = _
        "CREATE TABLE USER_BAN_DETAIL (" & _
            "ID_BAN INT(10) AUTO_INCREMENT, " & _
            "EVENT_DATE DATE, " & _
            "EVENT_TIME VARCHAR(20), " & _
            "ID_USER INT(10), " & _
            "BANED_BY VARCHAR(30), " & _
            "DETAIL VARCHAR(50), " & _
            "PRIMARY KEY(ID_BAN) " & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)
    
    ' TABLE: USER_QUEST_INVENTORY
    sql = _
        "CREATE TABLE USER_QUEST_INVENTORY (" & _
            "ID_USER INT(10), " & _
            "SLOT TINYINT, " & _
            "OBJ_INDEX MEDIUMINT, " & _
            "AMOUNT MEDIUMINT, " & _
            "PRIMARY KEY (ID_USER, SLOT)" & _
        ")" & _
        "ENGINE=InnoDB "
        
    Call ExecuteSql(sql)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CreateInitialTables de modDB_Updates.bas")
End Sub

Public Sub RunStartupSQL()
'***************************************************
'Author: D'Artagnan
'Last Modification: 28/03/2015
'Execute startup SQL code located in SQL/struct/ and SQL/data/.
'***************************************************
    On Error GoTo ErrHandler
    
    Dim nLocalVersion As Integer
    Dim nRemoteVersion As Integer  ' Database version.
    Dim sBuffer As String
    Dim rsQuery As Recordset
    Dim I As Long
    Dim sSQLPath As String
    Dim sStructPath As String
    Dim sDataPath As String
    Dim sFileName As String
    Dim bInsert As Boolean
    
    sSQLPath = App.Path & "\SQL\"
    sStructPath = sSQLPath & "struct\"
    sDataPath = sSQLPath & "data\"
    
    ' Read local version.
    Open sSQLPath & "last_version.txt" For Input As #1
    Line Input #1, sBuffer
    Close #1
    
    ' Remove unnecessary spaces before converting.
    nLocalVersion = CInt(Trim$(sBuffer))
    
    ' Get remote version.
    Set rsQuery = ExecuteSql("SELECT CODE FROM CODES WHERE DESCRIP='last_version'")
    If Not rsQuery.EOF Then
        nRemoteVersion = CInt(rsQuery.Fields(0))
    Else
        nRemoteVersion = 0
        bInsert = True
    End If
    Set rsQuery = Nothing
    
    If nLocalVersion > nRemoteVersion Then
        For I = nRemoteVersion + 1 To nLocalVersion
            ' Struct.
            sFileName = sStructPath & I & ".sql"
            If FileExist(sFileName, vbArchive) Then
                Call ExecuteSQLScript(sFileName)
            End If
            
            ' Data.
            sFileName = sDataPath & I & ".sql"
            If FileExist(sFileName, vbArchive) Then
                Call ExecuteSQLScript(sFileName)
            End If
            
            ' Update last version to current version.
            Call ExecuteSql( _
                IIf( _
                    bInsert, _
                    "INSERT INTO CODES VALUES ('last_version', " & CStr(nLocalVersion) & ")", _
                    "UPDATE CODES SET CODE=" & CStr(nLocalVersion) & " WHERE DESCRIP='last_version'" _
                ) _
            )
        Next I
    End If
    
    Exit Sub
    
ErrHandler:
    Call MsgBox(Err.Number & ": " & Err.Description, vbCritical, _
                "Error while running startup SQL" & IIf(LenB(sFileName) > 0, " (" & sFileName & ")", "") & ".")
End Sub
