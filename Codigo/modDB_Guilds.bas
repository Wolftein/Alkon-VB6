Attribute VB_Name = "modDB_Guilds"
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

#If USE_DB = 1 Then

Public Sub SaveGuildInfoDB(ByRef GuildIndex As Long, _
    ByVal FounderID As Long, _
    ByRef sDescription As String, _
    ByRef sGuildName As String, _
    ByRef sURL As String, _
    ByVal alignment As ALINEACION_GUILD, _
    ByRef sNews As String, _
    ByRef GuildSpecialName As String, _
    ByVal GuildPoints As Long, _
    ByVal level As Byte, _
    ByVal AprovalPoints As Long, _
    ByVal GuildSize As Integer)
'***************************************************
'Author: ZaMa
'Creation Date: 29/09/2012
'Last Modification: -
'Saves guild info into DB
'***************************************************
On Error GoTo ErrHandler
  
            
    Dim Sql As String
    Sql = _
        "INSERT INTO GUILD_INFO VALUES ('" & _
            "0','" & _
            Left$(sGuildName, 30) & "','" & _
            Replace$(Left$(GuildSpecialName, 30), "'", "\'") & "','" & _
            CStr(FounderID) & "','" & _
            CStr(FounderID) & "','" & _
            Left$(sDescription, 100) & "','" & _
            "0','" & _
            CStr(alignment) & "','" & _
            Left$(sNews, 100) & "','" & _
            Format$(Date, "yyyy-mm-dd") & "','" & _
            Left$(sURL, 30) & "','" & _
            "0', '" & _
            Format$(Date, "yyyy-mm-dd") & "','" & _
            CStr(GuildPoints) & "','" & _
            CStr(level) & "','" & _
            CStr(AprovalPoints) & "','" & _
            CStr(GuildSize) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveGuildInfoDB de modDB_Guilds.bas")
End Sub

Public Sub UpdateGuildInfoFieldDB(ByVal GuildIndex As Integer, ByRef sField As String, ByRef sNewValue As String)
'***************************************************
'Author: ZaMa
'Creation Date: 29/09/2012
'Last Modification: -
'Updates guild info field from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE GUILD_INFO SET " & _
            sField & " = '" & sNewValue & "' " & _
        "WHERE ID_GUILD = '" & CStr(GuildIndex) & "' "
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateGuildInfoFieldDB de modDB_Guilds.bas")
End Sub

Public Sub SaveGuildCodexDB(ByVal GuildID As Long, ByVal CodexIndex As Integer, _
    ByRef sCodex As String, ByVal NewGuild As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 29/09/2012
'Last Modification: -
'Saves guild codex into DB
'***************************************************
On Error GoTo ErrHandler
  

                
    Dim Sql As String
    
    If NewGuild Then
        Sql = _
            "INSERT INTO GUILD_CODEX VALUES ('" & _
                CStr(GuildID) & "','" & _
                CStr(CodexIndex) & "','" & _
                Left$(sCodex, 30) & "' " & _
            ")"
    Else
        Sql = _
            "UPDATE GUILD_CODEX SET " & _
                "CODEX ='" & Left$(sCodex, 30) & "' " & _
            "WHERE ID_GUILD = '" & CStr(GuildID) & "' " & _
                "AND CODEX_INDEX = '" & CStr(CodexIndex) & "' "
    End If
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveGuildCodexDB de modDB_Guilds.bas")
End Sub

Public Sub SaveGuildMemberDB(ByRef MemberID As Long, ByVal GuildID As Long, ByVal userID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Saves guild member into DB
'***************************************************
On Error GoTo ErrHandler
  
                
    Dim Sql As String
    Sql = _
        "INSERT INTO GUILD_MEMBER VALUES ('" & _
            "0','" & _
            CStr(GuildID) & "','" & _
            CStr(userID) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
    ' Get Member ID
    Sql = _
        "SELECT " & _
            "MAX(ID_MEMBER) " & _
        "FROM " & _
            "GUILD_MEMBER "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    MemberID = CLng(rs.Fields(0))
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveGuildMemberDB de modDB_Guilds.bas")
End Sub

Public Sub SaveGuildRequestDB(ByVal GuildID As Long, ByVal userID As Long, ByRef RequestDetail As String)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Saves guild request into DB
'***************************************************
On Error GoTo ErrHandler
  

                
    Dim Sql As String
    
    Sql = _
        "INSERT INTO GUILD_REQUEST VALUES ('" & _
            "0','" & _
            CStr(GuildID) & "','" & _
            CStr(userID) & "','" & _
            Left$(EscapeString(RequestDetail), 100) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveGuildRequestDB de modDB_Guilds.bas")
End Sub

Public Sub SaveGuildRelationDB(ByVal GuildID As Long, ByVal OtherGuildID As Long, _
    ByVal iRelation As Integer, ByVal NewGuild As Boolean)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Saves guild relation into DB
'***************************************************
On Error GoTo ErrHandler
  

                
    Dim Sql As String
    
    If NewGuild Then
        Sql = _
            "INSERT INTO GUILD_RELATION VALUES ('" & _
                CStr(GuildID) & "','" & _
                CStr(OtherGuildID) & "','" & _
                CStr(iRelation) & "' " & _
            ")"
    Else
        Sql = _
            "UPDATE GUILD_RELATION SET " & _
                "RELATION ='" & CStr(iRelation) & "' " & _
            "WHERE ID_GUILD = '" & CStr(GuildID) & "' " & _
                "AND ID_GUILD_RELATION = '" & CStr(OtherGuildID) & "' "
    End If
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveGuildRelationDB de modDB_Guilds.bas")
End Sub

Public Sub SaveGuildProposalDB(ByVal GuildID As Long, ByVal ProposalGuildID As Long, _
    ByRef ProposalDetail As String, ByVal iRelation As Integer)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Saves guild proposal into DB
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Delete previous (if exists)
    Call RemoveGuildProposalDB(GuildID, ProposalGuildID)
    
    Dim Sql As String
    Sql = _
        "INSERT INTO GUILD_PROPOSAL VALUES ('" & _
            CStr(GuildID) & "','" & _
            CStr(ProposalGuildID) & "','" & _
            Left$(ProposalDetail, 100) & "','" & _
            CStr(iRelation) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveGuildProposalDB de modDB_Guilds.bas")
End Sub

Public Sub RemoveGuildProposalDB(ByVal GuildID As Long, ByVal ProposalGuildID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Removes guild proposal from DB
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Delete previous (if exists)
    Dim Sql As String
    Sql = _
        "DELETE FROM " & _
            "GUILD_PROPOSAL " & _
        "WHERE ID_GUILD = '" & CStr(GuildID) & "' " & _
            "AND ID_GUILD_PROPOSAL = '" & CStr(ProposalGuildID) & "' "
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveGuildProposalDB de modDB_Guilds.bas")
End Sub

Public Function IsGuildMemberDB(ByRef Name As String, ByVal GuildIndex As Integer, _
    ByRef userID As Long) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Returns true and UserID if userName is a guild member.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "SELECT " & _
            "USER_INFO.ID_USER " & _
        "FROM " & _
            "USER_INFO, " & _
            "GUILD_MEMBER " & _
        "WHERE UPPER(USER_INFO.NAME) ='" & Name & "' " & _
            "AND USER_INFO.ID_USER = GUILD_MEMBER.ID_USER " & _
            "AND GUILD_MEMBER.ID_GUILD ='" & CStr(GuildIndex) & "' "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        userID = CLng(rs.Fields("ID_USER"))
        IsGuildMemberDB = True
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsGuildMemberDB de modDB_Guilds.bas")
End Function

Public Sub ExpellGuildMemberDB(ByVal GuildIndex As Integer, ByVal userID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Removes guild member from DB.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "DELETE FROM " & _
            "GUILD_MEMBER " & _
        "WHERE ID_USER ='" & CStr(userID) & "' " & _
            "AND ID_GUILD ='" & CStr(GuildIndex) & "' "
    
    Call ExecuteSql(Sql)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub ExpellGuildMemberDB de modDB_Guilds.bas")
End Sub

Public Function IsGuildApplicantDB(ByRef Name As String, ByVal GuildIndex As Integer, _
    ByRef userID As Long) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Returns true and UserID if userName is a guild applicant.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    'Sql = _
    '    "SELECT " & _
    '        "USER_INFO.ID_USER " & _
    '    "FROM " & _
    '        "USER_INFO, " & _
    '        "GUILD_REQUEST " & _
    '    "WHERE UPPER(USER_INFO.NAME) ='" & Name & "' " & _
    '        "AND USER_INFO.ID_USER = GUILD_REQUEST.ID_USER " & _
    '        "AND GUILD_REQUEST.ID_GUILD ='" & CStr(GuildIndex) & "' "
            
            
    Sql = "SELECT * " & _
            "FROM USER_INFO UI " & _
            "INNER JOIN GUILD_REQUEST GR " & _
                "ON UI.ID_USER = GR.ID_USER " & _
            "WHERE UI.NAME = '" & Name & "' " & _
                "AND GR.ID_GUILD = " & CStr(GuildIndex)

    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        userID = CLng(rs.Fields("ID_USER"))
        IsGuildApplicantDB = True
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsGuildApplicantDB de modDB_Guilds.bas")
End Function

Public Sub RemoveOlderGuildRequestDB(ByVal userID As Long)
'***************************************************
'Author: Nightw
'Creation Date: 21/02/2016
'Last Modification: -
'If there's more than 10 guild requests, then remove the older one.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "SELECT ID_REQUEST FROM GUILD_REQUEST WHERE ID_USER = '" & userID & "' ORDER BY ID_REQUEST DESC LIMIT " & MAXGUILDREQUESTS
      

    Call ExecuteSql(Sql)
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    Dim numRequests As Integer
    Dim lastRequest As Long
    numRequests = 0
    
    With rs
        'If .RecordCount = 10 Then
            While Not .EOF
                numRequests = numRequests + 1
                lastRequest = CLng(.Fields("ID_REQUEST"))
                
                rs.MoveNext
            Wend
        'End If
        
    End With
    
    If numRequests >= MAXGUILDREQUESTS And lastRequest > 0 Then
        Sql = _
            "DELETE FROM GUILD_REQUEST WHERE ID_REQUEST <= '" & CStr(lastRequest) & "' AND ID_USER = '" & userID & "'"
        
        Call ExecuteSql(Sql)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveOlderGuildRequestDB de modDB_Guilds.bas")
End Sub

Public Sub RemoveGuildRequestDB(ByVal GuildIndex As Integer, ByVal userID As Long, Optional ByVal fromAllGuilds As Boolean = False)
'***************************************************
'Author: ZaMa
'Creation Date: 09/10/2012
'Last Modification: -
'Removes guild request from DB.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "DELETE FROM " & _
            "GUILD_REQUEST " & _
        "WHERE ID_USER ='" & CStr(userID) & "' "
        
        If Not fromAllGuilds Then
            Sql = Sql & "AND ID_GUILD ='" & CStr(GuildIndex) & "' "
        End If

        Call ExecuteSql(Sql)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveGuildRequestDB de modDB_Guilds.bas")
End Sub

Public Function GetMaxGuilID() As Long
'***************************************************
'Author: ZaMa
'Creation Date: 10/10/2012
'Last Modification: -
'REturns max guildIndex
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "MAX(ID_GUILD) " & _
        "FROM " & _
            "GUILD_INFO "
            
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        If Not IsNull(rs.Fields(0)) Then
            GetMaxGuilID = CLng(rs.Fields(0))
        End If
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetMaxGuilID de modDB_Guilds.bas")
End Function


Public Function GetGuildRequestsByUserID(ByVal UserIndex As Integer) As Long
'***************************************************
'Author: thesword
'Creation Date: 03/08/2014
'Last Modification: -
'Returns current count of guild request by val user
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "COUNT(ID_GUILD) " & _
        "FROM " & _
            "GUILD_REQUEST " & _
        "WHERE ID_USER = '" & CStr(UserIndex) & "' "
            
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    If Not rs.EOF Then
        If Not IsNull(rs.Fields(0)) Then
            GetGuildRequestsByUserID = CLng(rs.Fields(0))
        End If
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetGuildRequestsByUserID de modDB_Guilds.bas")
End Function

Public Sub OpenGuildElectionsDB(ByVal GuildIndex As Integer, ByRef GuildElectionsEndDate As String)
'***************************************************
'Author: ZaMa
'Creation Date: 15/10/2012
'Last Modification: -
'Opens Guilds elections.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Sql As String
    Sql = _
        "UPDATE GUILD_INFO SET " & _
            "ELECTIONS_END_DATE = '" & Format$(GuildElectionsEndDate, "yyyy-mm-dd") & "', " & _
            "ELECTIONS_OPENED = '1' " & _
        "WHERE ID_GUILD = '" & CStr(GuildIndex) & "' "
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub OpenGuildElectionsDB de modDB_Guilds.bas")
End Sub

Public Sub SaveMemberVotationDB(ByVal GuildIndex As Integer, ByVal userID As Long, ByVal VotedID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 15/10/2012
'Last Modification: -
'Saves member vote.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Sql As String
    Sql = _
        "INSERT INTO GUILD_VOTATION VALUES ('" & _
            CStr(GuildIndex) & "','" & _
            CStr(userID) & "','" & _
            CStr(VotedID) & "' " & _
        ")"
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SaveMemberVotationDB de modDB_Guilds.bas")
End Sub

Public Sub RemoveGuildVotationsDB(ByVal GuildID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 15/10/2012
'Last Modification: -
'Removes guild votations form DB
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Delete all votations
    Dim Sql As String
    Sql = _
        "DELETE FROM " & _
            "GUILD_VOTATION " & _
        "WHERE ID_GUILD = '" & CStr(GuildID) & "' "
    
    Call ExecuteSql(Sql)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveGuildVotationsDB de modDB_Guilds.bas")
End Sub

Public Sub SaveUserGuildRecordDB(ByVal ID As Long, ByVal GuildID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 18/01/2014
'Last Modification: -
'Saves user guild history into DB
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO USER_GUILD_RECORD VALUES ('" & _
            CStr(ID) & "','" & _
            CStr(GuildID) & "','" & _
            CStr(CStr(Date) & " " & Time$) & "' " & _
        ")"
ErrHandler:
' Por si ya había estado en el clan (?)
End Sub

Public Sub SaveUserGuildPetitionRecordDB(ByVal ID As Long, ByVal GuildID As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 18/01/2014
'Last Modification: -
'Saves user guild petitions history into DB
' TODO: Fix this, that is not calling anything
'***************************************************
On Error GoTo ErrHandler

    Dim Sql As String
    Sql = _
        "INSERT INTO USER_GUILD_PETITIONS_RECORD VALUES ('" & _
            CStr(ID) & "','" & _
            CStr(GuildID) & "','" & _
            CStr(CStr(Date) & " " & Time$) & "' " & _
        ")"
ErrHandler:
' Por si ya había estado en el clan (?)
End Sub

#End If
