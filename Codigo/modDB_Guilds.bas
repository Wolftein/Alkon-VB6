Attribute VB_Name = "modGuild_DB"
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

Public Function CreateGuildFromDB(ByVal GuildName As String, ByVal LeaderId As Long, ByVal alignment As Integer) As Integer
On Error GoTo ErrHandler
  
       
    Dim Rs As Recordset
    Dim Cmd As ADODB.Command
    Dim Size As Integer, GuildIndex As Integer
    
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_CreateGuild"
    
    Cmd.Parameters.Append Cmd.CreateParameter("GuildName", DataTypeEnum.adBSTR, ParameterDirectionEnum.adParamInput, 1, GuildName)
    Cmd.Parameters.Append Cmd.CreateParameter("LeaderId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, LeaderId)
    Cmd.Parameters.Append Cmd.CreateParameter("Alignment", DataTypeEnum.adTinyInt, ParameterDirectionEnum.adParamInput, 1, alignment)
    
    
    Set Rs = ExecuteSqlCommand(Cmd)
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then
        CreateGuildFromDB = -1
        Exit Function
    End If
    
    GuildIndex = GuildLastIndex() + 1
    
    ReDim Preserve GuildList(1 To GuildIndex) As GuildType
    
    Call LoadGuildFromRS(GuildIndex, Rs)

    Rs.Close
    Set Rs = Nothing
    Set Cmd = Nothing
    
    CreateGuildFromDB = GuildIndex
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CreateGuildFromDB de modDB_Guild.bas")
End Function

Public Sub LoadGuildDB(ByVal GuildIndex As Integer, ByVal GuildId As Long)
'***************************************************
'Author:
'Last Modification: 17/09/2020
'Loads Guild info info from DB
'***************************************************
On Error GoTo ErrHandler
  
    Dim Rs As Recordset
    Dim Cmd As ADODB.Command
    
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_LoadGuild"
    
    Cmd.Parameters.Append Cmd.CreateParameter("GuildId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, GuildId)
        
    Set Rs = ExecuteSqlCommand(Cmd)
    
    Call LoadGuildFromRS(GuildIndex, Rs)
    
    Rs.Close
    Set Rs = Nothing
    Set Cmd = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildDB de modDB_Guild.bas")
End Sub
    
Public Sub LoadGuildFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)

On Error GoTo ErrHandler


    With GuildList(GuildIndex)
        If Not Rs.EOF Then
            'guild info
            .Name = CStr(Rs.Fields("NAME"))
            .Alignment = CInt(Rs.Fields("ALIGNMENT"))
            .IdLeader = CLng(Rs.Fields("ID_LEADER"))
            .IdRightHand = CLng(IIf(IsNull(Rs.Fields("ID_RIGHTHAND")), 0, Rs.Fields("ID_RIGHTHAND")))
            .MemberCount = CInt(Rs.Fields("MEMBER_COUNT"))
            .ContributionAvailable = CLng(Rs.Fields("CONTRIBUTION_EARNED"))
            .ContributionEarned = CLng(Rs.Fields("CONTRIBUTION_AVAILABLE"))
            .CreationTime = CDate(Rs.Fields("CREATION_DATE"))
            .Description = CStr(Rs.Fields("DESCRIPTION"))
            .IdCurrentQuest = CInt(IIf(IsNull(Rs.Fields("ID_CURRENT_QUEST")), 0, Rs.Fields("ID_CURRENT_QUEST")))
            .IdGuild = CLng(Rs.Fields("ID_GUILD"))
            .QuestStartedDate = CDate(IIf(IsNull(Rs.Fields("QUEST_STARTED_DATE")), 0, Rs.Fields("QUEST_STARTED_DATE")))
            .Status = CInt(Rs.Fields("STATUS"))
            .BankGold = CLng(Rs.Fields("BANK_GOLD"))
            .IdDefaultRole = CLng(Rs.Fields("ID_ROLE_NEW_MEMBERS"))
            
            'members
            Set Rs = Rs.NextRecordset()
            Call LoadGuildMembersFromRS(GuildIndex, Rs)
            
            'roles TODO: load permissions
            Set Rs = Rs.NextRecordset()
            Call LoadGuildRolesFromRS(GuildIndex, Rs)
            
            'role permission
            Set Rs = Rs.NextRecordset()
            Call LoadGuildRolesPermissionFromRS(GuildIndex, Rs)
            
            'bank
            Set Rs = Rs.NextRecordset()
            Call LoadGuildBankFromRS(GuildIndex, Rs)
            
            'quest
            Set Rs = Rs.NextRecordset()
            Call LoadGuildQuestCompletedFromRS(GuildIndex, Rs)
            
            'upgrade
            Set Rs = Rs.NextRecordset()
            Call LoadGuildUpgradeFromRS(GuildIndex, Rs)
    
        End If
    End With

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildFromRS de modDB_Guild.bas")
End Sub

Public Sub LoadGuildMembersFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)

On Error GoTo ErrHandler

    Dim I, Size As Integer
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    I = 1
    ReDim Preserve GuildList(GuildIndex).Members(1 To Size) As GuildMemberType
    
    
    While Not Rs.EOF
        With GuildList(GuildIndex).Members(I)
            .IdUser = CLng(Rs.Fields("ID_USER"))
            .NameUser = CStr(Rs.Fields("NAME"))
            .ContributionEarner = CLng(Rs.Fields("CONTRIBUTION_EARNED"))
            .JoinDate = CDate(Rs.Fields("JOIN_DATE"))
            .IdRole = CInt(Rs.Fields("ID_ROLE"))
            .RoleAssignedBy = CLng(Rs.Fields("ROLE_ASSIGNED_BY"))
            
            .IsDirty = False

            I = I + 1
            Rs.MoveNext
        End With
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildMembersFromRS de modDB_Guild.bas")
End Sub
    
Public Sub InitializeGuildRolePermissions(ByVal GuildIndex As Integer, ByVal RoleIndex As Integer)
    Dim J As Integer
    With GuildList(GuildIndex).Roles(RoleIndex)
        ReDim Preserve .RolePermission(1 To UBound(PermissionConfig)) As PermissionType
        
        For J = 1 To UBound(PermissionConfig)
            .PermissionCount = 0
            .RolePermission(J).IdPermission = PermissionConfig(J).IdPermission
            .RolePermission(J).IsEnabled = False
            .RolePermission(J).Key = PermissionConfig(J).Key
            .RolePermission(J).PermissionName = PermissionConfig(J).PermissionName
        Next J
    End With
End Sub

Public Sub LoadGuildRolesFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)

On Error GoTo ErrHandler
    
    Dim I As Integer
    Dim J As Integer
    Dim Size As Integer
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    ReDim Preserve GuildList(GuildIndex).Roles(1 To Size) As GuildRoleType
    
    I = 1
    While Not Rs.EOF
        With GuildList(GuildIndex).Roles(I)
            .IdRole = CInt(Rs.Fields("ID_ROLE"))
            .RoleName = CStr(Rs.Fields("ROLE_NAME"))
            .IsDeleteable = CByte(Rs.Fields("DELETABLE"))
            
            Call InitializeGuildRolePermissions(GuildIndex, I)
            
            .IsDirty = False
            
            I = I + 1
            Rs.MoveNext
        End With
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildRolesFromRS de modDB_Guild.bas")
End Sub

Public Sub LoadGuildPermissionDB()

On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Dim Rs As Recordset
    Dim I, Size As Integer

    Sql = _
        "SELECT " & _
            "ID_PERMISSION, " & _
            "GUILD_PERMISSION.KEY, " & _
            "PERMISSION_NAME " & _
        "FROM " & _
            "GUILD_PERMISSION "
    
    Set Rs = ExecuteSql(Sql)
        
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    
    ReDim Preserve PermissionConfig(1 To Size) As PermissionType
    I = 1
    While Not Rs.EOF
        With PermissionConfig(I)
                .IdPermission = CLng(Rs.Fields("ID_PERMISSION"))
                .Key = CStr(Rs.Fields("KEY"))
                .PermissionName = CStr(Rs.Fields("PERMISSION_NAME"))
        End With
        I = I + 1
        Rs.MoveNext
    Wend
    
    Rs.Close
    Set Rs = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildPermissionDB de modDB_Guild.bas")
End Sub

Function SizeRS(ByRef Rs As Recordset) As Integer

On Error GoTo ErrHandler
  
    If Rs.EOF Then
      SizeRS = 0
    Else
      Rs.MoveLast
      SizeRS = Rs.RecordCount
      Rs.MoveFirst
    End If
    
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SizeRS de modDB_Guild.bas")
End Function


Function GuildIdListDB() As Recordset

On Error GoTo ErrHandler
    
    Dim Sql As String
    Dim Rs As Recordset

    Sql = _
        "SELECT " & _
            "ID_GUILD " & _
        "FROM " & _
            "GUILD_INFO "
    
    Set GuildIdListDB = ExecuteSql(Sql)
    
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildIdListDB de modDB_Guild.bas")
End Function

Public Sub LoadGuildBankFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)

On Error GoTo ErrHandler

    Dim I, Size As Integer
    

    ReDim Preserve GuildList(GuildIndex).Bank(1 To GuildConfiguration.BankSlotQty) As GuildBankType
    
    I = 1
    While Not Rs.EOF
        With GuildList(GuildIndex).Bank(I)
            .Slot = CInt(Rs.Fields("SLOT"))
            .IdObject = CInt(Rs.Fields("ID_OBJ"))
            .Amount = CInt(Rs.Fields("AMOUNT"))
            .Box = CInt(Rs.Fields("ID_BANKBOX"))
            
            I = I + 1
            Rs.MoveNext
        End With
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildBankFromRS de modDB_Guild.bas")
End Sub
    
Public Sub LoadGuildQuestCompletedFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)

On Error GoTo ErrHandler

    Dim I, Size As Integer
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    ReDim Preserve GuildList(GuildIndex).QuestCompleted(1 To Size) As GuildQuestCompletedType
    
    I = 1
    While Not Rs.EOF
        With GuildList(GuildIndex).QuestCompleted(I)
            .IdContribution = CLng(Rs.Fields("ID_CONTRIBUTION"))
            .IdQuest = CInt(Rs.Fields("ID_QUEST"))
            .CompletedDate = CDate(Rs.Fields("COMPLETED_DATE"))
            .MembersContributed = CLng(Rs.Fields("MEMBERS_CONTRIBUTED"))
            .ContributionGained = CLng(Rs.Fields("CONTRIBUTION_GAINED"))
            
            I = I + 1
            Rs.MoveNext
        End With
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildQuestCompletedFromRS de modDB_Guild.bas")
End Sub

Public Sub LoadGuildUpgradeFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)

On Error GoTo ErrHandler

    Dim I, Size As Integer
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    ReDim Preserve GuildList(GuildIndex).Upgrades(1 To Size) As GuildUpgradeType
    
    I = 1
    While Not Rs.EOF
        With GuildList(GuildIndex).Upgrades(I)
            .IdUpgrade = CLng(Rs.Fields("ID_UPGRADE"))
            .UpgradeLevel = CInt(Rs.Fields("UPGRADE_LEVEL"))
            .UpgradeDate = CInt(Rs.Fields("UPGRADE_DATE"))
            .UpgradeBy = CInt(Rs.Fields("UPGRADE_BY"))
            .IsEnabled = CBool(Rs.Fields("ENABLED"))
            
            I = I + 1
            Rs.MoveNext
        End With
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildUpgradeFromRS de modDB_Guild.bas")
End Sub
Function LoadRolePermissionQuery(ByVal RoleId As Integer) As Recordset

On Error GoTo ErrHandler
  
    Dim Sql As String
    Dim Rs As Recordset

    Sql = _
        "SELECT " & _
            "ID_ROLE, " & _
            "ID_PERMISSION " & _
        "FROM " & _
            "GUILD_ROLE_PERMISSION " & _
        "WHERE ID_ROLE = '" & CStr(RoleId) & "' "
    
    Set LoadRolePermissionQuery = ExecuteSql(Sql)
    
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function LoadRolePermissionQuery de modDB_Guild.bas")
End Function


Public Sub LoadGuildRolesPermissionFromRS(ByVal GuildIndex As Integer, ByRef Rs As Recordset)
    
On Error GoTo ErrHandler
    
    Dim I, J, Size As Integer
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    I = 1
    While Not Rs.EOF
        With GuildList(GuildIndex)
            For J = 1 To UBound(.Roles)
                If .Roles(J).IdRole = CInt(Rs.Fields("ID_ROLE")) Then
                    .Roles(J).RolePermission(CInt(Rs.Fields("ID_PERMISSION"))).IsEnabled = True
                    .Roles(J).RolePermission(CInt(Rs.Fields("ID_PERMISSION"))).Key = Rs.Fields("KEY")
                    .Roles(J).PermissionCount = .Roles(J).PermissionCount + 1
                End If
            Next J
            .IsDirty = False
            
            I = I + 1
            Rs.MoveNext
        End With
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildRolesPermissionFromRS de modDB_Guild.bas")
End Sub

Public Function GuildLastIndex() As Integer

On Error GoTo ErrHandler

    If ((Not GuildList) = -1) Then
        GuildLastIndex = 0
    Else
        GuildLastIndex = UBound(GuildList)
    End If

  Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GuildLastIndex de modGuild_Functions.bas")
End Function

Public Sub GuildMemberAddDB(ByVal GuildId As Integer, ByVal MemberRequestId As Long, ByVal TargetRequestId As Long, ByVal RolMemberId As Integer)
On Error GoTo ErrHandler
    
    Dim Rs As Recordset
    Dim Size As Integer
    Dim GuildIndex As Integer
    Dim Cmd As ADODB.Command
    
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_GuildMemberAdd"
    
    Cmd.Parameters.Append Cmd.CreateParameter("GuildId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, GuildId)
    Cmd.Parameters.Append Cmd.CreateParameter("MemberRequestId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, MemberRequestId)
    Cmd.Parameters.Append Cmd.CreateParameter("TargetRequestId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, TargetRequestId)
    Cmd.Parameters.Append Cmd.CreateParameter("RolMemberId", DataTypeEnum.adTinyInt, ParameterDirectionEnum.adParamInput, 1, RolMemberId)
    
    Set Rs = ExecuteSqlCommand(Cmd)
    
    Size = SizeRS(Rs)
    
    If Size = 0 Then Exit Sub
    
    GuildIndex = GuildIndexOf(GuildId)
    
    Size = UBound(GuildList(GuildIndex).Members) + 1
    
    ReDim Preserve GuildList(GuildIndex).Members(1 To Size) As GuildMemberType
    
    GuildList(GuildIndex).MemberCount = Size
    
    With GuildList(GuildIndex).Members(Size)
        .IdUser = CLng(Rs.Fields("ID_USER"))
        .NameUser = CStr(Rs.Fields("NAME"))
        .ContributionEarner = CLng(Rs.Fields("CONTRIBUTION_EARNED"))
        .JoinDate = CDate(Rs.Fields("JOIN_DATE"))
        .IdRole = CInt(Rs.Fields("ID_ROLE"))
        .RoleAssignedBy = CLng(Rs.Fields("ROLE_ASSIGNED_BY"))
        
        .IsDirty = False
    End With
    
    Rs.Close
    
    Set Rs = Nothing
    Set Cmd = Nothing
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberAddDB de modDB_Guild.bas")
End Sub

Public Sub GuildMemberUpdateDB(ByVal GuildId As Integer, ByVal MemberRequestId As Long, ByVal TargetRequestId As Long, ByVal RolMemberId As Integer, ByVal Contribution As Integer)
On Error GoTo ErrHandler
       
    Dim Rs As Recordset
    Dim Cmd As ADODB.Command
    Dim GuildIndex As Integer
    
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_GuildMemberUpdate"
    
    Cmd.Parameters.Append Cmd.CreateParameter("GuildId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, GuildId)
    Cmd.Parameters.Append Cmd.CreateParameter("MemberRequestId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, MemberRequestId)
    Cmd.Parameters.Append Cmd.CreateParameter("TargetRequestId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, TargetRequestId)
    Cmd.Parameters.Append Cmd.CreateParameter("RolMemberId", DataTypeEnum.adTinyInt, ParameterDirectionEnum.adParamInput, 1, RolMemberId)
    Cmd.Parameters.Append Cmd.CreateParameter("Contribution", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, Contribution)
    
    Set Rs = ExecuteSqlCommand(Cmd)
    
    Set Rs = Nothing
    Set Cmd = Nothing
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberUpdateDB de modDB_Guild.bas")
End Sub

Public Sub GuildMemberDeleteDB(ByVal GuildId As Integer, ByVal TargetRequestId As Long)
On Error GoTo ErrHandler
       
    Dim Rs As Recordset
    Dim Cmd As ADODB.Command
    Dim GuildIndex As Integer
    
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_GuildMemberDelete"
    
    Cmd.Parameters.Append Cmd.CreateParameter("GuildId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, GuildId)
    Cmd.Parameters.Append Cmd.CreateParameter("TargetRequestId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, TargetRequestId)
    
    Set Rs = ExecuteSqlCommand(Cmd)
    
    Set Rs = Nothing
    Set Cmd = Nothing
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberDeleteDB de modDB_Guild.bas")
End Sub

Public Sub SaveGuildBankDB(ByVal GuildIndex As Integer)
On Error GoTo ErrHandler:

    Dim query As String
    Dim Slot As Long
    Dim Box As Integer

    Box = 1 ' until the logic of the boxes is done

    With GuildList(GuildIndex)
        query = _
            "DELETE FROM GUILD_BANK " & _
            "WHERE ID_GUILD='" & .IdGuild & "' AND  ID_BANKBOX= '" & CStr(Box) & "' "
            
        Call ExecuteSql(query)
        
        ' Save the Guild Gold and password
        query = "UPDATE GUILD_INFO SET BANK_GOLD = " & CStr(.BankGold) & _
                " WHERE ID_GUILD = " & CStr(.IdGuild)

        Call ExecuteSql(query)

        ' Save the Guild Bank items
        For Slot = 1 To GuildConfiguration.BankSlotQty
                If .Bank(Slot).IdObject <> 0 Then
                    query = _
                        "INSERT INTO GUILD_BANK (ID_GUILD, SLOT, ID_BANKBOX, ID_OBJ, AMOUNT) VALUES ('" & _
                            CStr(.IdGuild) & "','" & _
                            CStr(Slot) & "','" & _
                            CStr(Box) & "','" & _
                            CStr(.Bank(Slot).IdObject) & "','" & _
                            CStr(.Bank(Slot).Amount) & "' " & _
                        ")"
                    
                    Call ExecuteSql(query)
                End If
        Next Slot
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SaveGuildBankDB de modGuild_Functions.bas")
End Sub

Public Sub ModifyRoleFromDB(ByVal RoleId As Integer, ByVal RoleName As String, ByVal Permissions As String)
    On Error GoTo ErrHandler
      
    Dim Cmd As ADODB.Command
    
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_ModifyRole"

    Cmd.Parameters.Append Cmd.CreateParameter("RoleId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, RoleId)
    Cmd.Parameters.Append Cmd.CreateParameter("RoleName", DataTypeEnum.adBSTR, ParameterDirectionEnum.adParamInput, 1, RoleName)
    Cmd.Parameters.Append Cmd.CreateParameter("Permissions", DataTypeEnum.adBSTR, ParameterDirectionEnum.adParamInput, 1, Permissions)
        
    Call ExecuteSqlCommand(Cmd)
    
    Set Cmd = Nothing
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ModifyRoleFromDB de modGuild_DB.bas")
End Sub

Public Function CreateRoleFromDB(ByVal GuildId As Integer, ByVal RoleName As String, ByVal Permissions As String) As Integer
    On Error GoTo ErrHandler
      
    Dim Cmd As ADODB.Command
    Dim Rs As ADODB.Recordset
    Dim Size As Integer
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_CreateRole"

    Cmd.Parameters.Append Cmd.CreateParameter("GuildId", DataTypeEnum.adInteger, ParameterDirectionEnum.adParamInput, 1, GuildId)
    Cmd.Parameters.Append Cmd.CreateParameter("RoleName", DataTypeEnum.adBSTR, ParameterDirectionEnum.adParamInput, 1, RoleName)
    Cmd.Parameters.Append Cmd.CreateParameter("Permissions", DataTypeEnum.adBSTR, ParameterDirectionEnum.adParamInput, 1, Permissions)
        
    Set Rs = ExecuteSqlCommand(Cmd)
    Size = SizeRS(Rs)
    
    If Size = 0 Then
        CreateRoleFromDB = -1
        Exit Function
    End If
    
    CreateRoleFromDB = CInt(Rs.Fields("ID_ROLE"))

    Rs.Close
    Set Rs = Nothing
    Set Cmd = Nothing
    
    Exit Function
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ModifyRoleFromDB de modGuild_DB.bas")
End Function

Public Sub LoadRolePermissionsFromDB(ByVal GuildId As Integer, ByVal RoleId As String)
    On Error GoTo ErrHandler

    Dim Sql As String
    Dim Rs As Recordset
    Dim I As Integer
    Dim Size As Integer
    Dim GuildIndex As Integer
    
    GuildIndex = GuildIndexOf(GuildId)

    Sql = "" & _
        "SELECT " & _
            "GUILD_ROLE_PERMISSION.ID_ROLE, " & _
            "GUILD_ROLE_PERMISSION.ID_PERMISSION, " & _
            "GUILD_PERMISSION.KEY " & _
        "FROM GUILD_ROLE_PERMISSION " & _
            "INNER JOIN GUILD_PERMISSION ON GUILD_PERMISSION.ID_PERMISSION = GUILD_ROLE_PERMISSION.ID_PERMISSION " & _
        "WHERE GUILD_ROLE_PERMISSION.ID_ROLE = " & RoleId
        
    Set Rs = ExecuteSql(Sql)
    Size = SizeRS(Rs)
    If Size = 0 Then Exit Sub
    Call LoadGuildRolesPermissionFromRS(GuildIndex, Rs)
        
    Rs.Close
    Set Rs = Nothing

    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function LoadRoleFromDB de modGuild_DB.bas")

End Sub


Public Sub AssignRoleFromDB(ByVal UserIdAssigner As Long, ByVal GuildId As Integer, ByVal TargetUserId As Long, ByVal RoleId As Integer)
    On Error GoTo ErrHandler

    Dim Sql As String
    Dim I As Integer
    
    Sql = "" & _
            "UPDATE GUILD_MEMBER " & _
            "  SET ID_ROLE = " & RoleId & _
            ", ROLE_ASSIGNED_BY = " & UserIdAssigner & _
            " WHERE ID_USER = " & TargetUserId & _
            " AND ID_GUILD = " & GuildId

    Call ExecuteSql(Sql)
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AssignRoleFromDB de modGuild_DB.bas")

End Sub

Public Sub UpdateGuildLeadership(ByVal GuildId As Integer, ByVal LeaderId As Long, ByVal RightHand As Long)
    On Error GoTo ErrHandler

    Dim Sql As String
    Dim I As Integer
    
    Sql = "" & _
            "UPDATE GUILD_INFO " & _
            "  SET ID_LEADER = " & LeaderId & _
            ", ID_RIGHTHAND = " & RightHand & _
            " WHERE ID_GUILD = " & GuildId

    Call ExecuteSql(Sql)
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AssignRoleFromDB de modGuild_DB.bas")

End Sub


