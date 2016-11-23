VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsGuildManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'**************************************************************
' clsGuildManager.cls
'
'**************************************************************

'**************************************************************************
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
'**************************************************************************

Option Explicit

' Constants
Private Const SEPARATOR As String * 1 = vbNullChar

' Members info
Private Type tMember
    MemberID As Long
    userID As Long
    UserName As String
    
    HasVoted As Boolean
    VotedName As String
    VotedID As Long
End Type

Private Members() As tMember
Private TotalMembers As Integer
Private sMemberList As String

' Applicants info
Private Type tApplicant
    userID As Long
    UserName As String
    RequestDetail As String
End Type
Private Applicants() As tApplicant
Private TotalApplicants As Integer
Private sApplicantList As String

' Proposals info
Private Type tProposal
    GuildName As String
    Proposal As Integer
    ProposalDetail As String
    HasProposal As Boolean
End Type
Private Proposals() As tProposal
Private sPeaceProposalList As String
Private sAllianceProposalList As String

' Flags
Private Creating As Boolean
Private Loading As Boolean

' Basic guild info
Private GuildIndex As Integer
Private GuildName As String
Private GuildSpecialName As String
Private GuildAlignment As ALINEACION_GUILD
Private GuildFounder As String
Private GuildLeader As String
Private GuildCodex(1 To 8) As String
Private GuildDescription As String
Private GuildNews As String
Private GuildURL As String
Private GuildAntifactions As Integer
Private guildMembers As Integer
Private GuildFoundationDate As String
Private GuildSize As Integer

'FALTA_CLANES: Falta usar esto
Private GuildPoints As Long
Private GuildAprovalPoints As Long
Private GuildLevel As Byte
Private GuildMaxMembers As Byte

Private GuildNumWorkers As Integer
Private GuildNumPks As Integer
Private GuildNumCitizens As Integer
Private GuildNumChaos As Integer

' Other info
Private NumAplications As Integer
Private GuildElectionsOpened As Boolean
Private NumVotes As Integer
Private GuildElectionsEndDate As String

' Members online
Private OnlineMembers() As Integer
Private NumOnline As Integer

' Admins online
Private OnlineAdmins() As Integer
Private NumAdminOnline As Integer

#If USE_DB <> 1 Then
' Files Paths
Private RelationsFiles As String
Private MembersFile As String
Private ProposalsFile As String
Private RequestsFile As String
Private VotationsFile As String
#End If

' Relations with other guilds
Private Type tRelations
    Relation As RELACIONES_GUILD
    GuildName As String
End Type
Private Relations() As tRelations
Private sAllyGuildList As String
Private sWarGuildList As String

' Number of Peace proposals
Private NumPeaceProposals As Integer
' Number of Alliance proposals
Private NumAllianceProposals As Integer
' Num of guilds in war
Private NumEnemyGuilds As Integer
' Num of Ally guilds
Private NumAllyGuilds As Integer

Private Sub Class_Initialize()
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Resets general arrays and vars
'***************************************************
On Error GoTo ErrHandler
  
    
    Erase Relations
    Erase Proposals
    Erase Members
    Erase Applicants
    
    NumEnemyGuilds = 0
    NumAllyGuilds = 0
    NumPeaceProposals = 0
    NumAllianceProposals = 0
    guildMembers = 0
    TotalMembers = 0
    TotalApplicants = 0
    GuildSize = 0
    
    sMemberList = vbNullString
    sApplicantList = vbNullString
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Class_Initialize de clsGuildManager.cls")
End Sub

#If USE_DB = 1 Then
Public Sub Initilize(ByVal index As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 02/01/2015 (D'Artagnan)
'Initialize guild's basic info.
'02/01/2015: D'Artagnan - Load the amount of guild members.
'***************************************************
On Error GoTo ErrHandler
  
    
    GuildIndex = index
    guildMembers = GetGuildMembers(GuildIndex)
    
    ' Load Relations and Proposals
    ReDim Relations(1 To NroClanes) As tRelations
    ReDim Proposals(1 To NroClanes) As tProposal
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Initilize de clsGuildManager.cls")
End Sub
    
#Else
Public Sub Initilize(ByVal index As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Initialize guild's basic info.
'***************************************************
On Error GoTo ErrHandler
  

    Dim ClanIndex As Long
    Dim CodexIndex As Long
    Dim ProposalType As RELACIONES_GUILD
    
    ' Store basic info
    GuildIndex = index
    GuildName = GetVar(GUILDINFOFILE, "GUILD" & index, "GuildName")
    GuildSpecialName = GetVar(GUILDINFOFILE, "GUILD" & index, "GuildSpecialName")
    GuildAlignment = String2Alineacion(GetVar(GUILDINFOFILE, "GUILD" & index, "Alineacion"))
    GuildFounder = GetVar(GUILDINFOFILE, "GUILD" & index, "Founder")
    GuildLeader = GetVar(GUILDINFOFILE, "GUILD" & index, "Leader")
    
    ' Files paths
    LoadPaths
    
    For CodexIndex = 1 To 8
        GuildCodex(CodexIndex) = GetVar(GUILDINFOFILE, "GUILD" & index, "Codex" & CodexIndex)
    Next CodexIndex
    
    GuildDescription = GetVar(GUILDINFOFILE, "GUILD" & index, "Desc")
    GuildNews = GetVar(GUILDINFOFILE, "GUILD" & index, "GuildNews")
    GuildURL = GetVar(GUILDINFOFILE, "GUILD" & index, "URL")
    GuildAntifactions = Val(GetVar(GUILDINFOFILE, "GUILD" & index, "Antifaccion"))
    guildMembers = Val(GetVar(MembersFile, "INIT", "NroMembers"))
    
    NumAplications = Val(GetVar(RequestsFile, "INIT", "CantSolicitudes"))
    GuildElectionsOpened = (GetVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesAbiertas") = "1")
    If GuildElectionsOpened Then
        NumVotes = Val(GetVar(VotationsFile, "INIT", "NumVotos"))
        ElectionsEndDate = Trim$(GetVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesFinalizan"))
    End If
    
    ' Load Relations and Proposals
    ReDim Relations(1 To NroClanes) As tRelations
    ReDim Proposals(1 To NroClanes) As tProposal
    
    For ClanIndex = 1 To NroClanes
    
        ' Relations
        Relations(ClanIndex).Relation = String2Relacion(GetVar(RelationsFiles, "RELACIONES", CStr(ClanIndex)))
        If Relations(ClanIndex).Relation = RELACIONES_GUILD.GUERRA Then
            NumEnemyGuilds = NumEnemyGuilds + 1
        ElseIf Relations(ClanIndex).Relation = RELACIONES_GUILD.ALIADOS Then
            NumAllyGuilds = NumAllyGuilds + 1
        End If
        
        ' Pending Proposal?
        If Trim$(GetVar(ProposalsFile, CStr(ClanIndex), "Pendiente")) = "1" Then
            ProposalType = String2Relacion(Trim$(GetVar(ProposalsFile, CStr(ClanIndex), "Tipo")))
            Proposals(ClanIndex).Proposal = ProposalType
            
            ' Increment the counter
            If ProposalType = RELACIONES_GUILD.PAZ Then
                NumPeaceProposals = NumPeaceProposals + 1
            ElseIf ProposalType = RELACIONES_GUILD.ALIADOS Then
                NumAllianceProposals = NumAllianceProposals + 1
            End If
            
        ' If no proposal, then default is "-2" (-1 is for war)
        Else
            Proposals(ClanIndex).Proposal = -2
        End If
        
    Next ClanIndex
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Initilize de clsGuildManager.cls")
End Sub
#End If

Public Sub CreateGuild(ByVal index As Integer, ByRef NewFounderName As String, _
    ByRef newGuildName As String, ByRef newGuildSpecialName As String)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Stores and initializes new clan info.
'***************************************************
On Error GoTo ErrHandler
  

    Dim ClanIndex As Long

    ' Store data
    GuildIndex = index
    GuildName = UCase$(newGuildName)
    GuildSpecialName = newGuildSpecialName
    GuildFounder = NewFounderName
    
#If USE_DB <> 1 Then
    ' Files paths
    LoadPaths
#End If

    ' Load default Relations and Proposals
    ReDim Relations(1 To NroClanes) As tRelations
    ReDim Proposals(1 To NroClanes) As tProposal
    
    For ClanIndex = 1 To NroClanes
        ' No propositions
        Proposals(ClanIndex).Proposal = -2
    Next ClanIndex
    
#If USE_DB <> 1 Then
    ' Store data in files
    Call WriteVar(GUILDINFOFILE, "INIT", "NroGuilds", NroClanes)

    Call WriteVar(GUILDINFOFILE, "GUILD" & index, "Founder", GuildFounder)
    Call WriteVar(GUILDINFOFILE, "GUILD" & index, "GuildName", GuildName)
    Call WriteVar(GUILDINFOFILE, "GUILD" & index, "GuildSpecialName", newGuildSpecialName)
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CreateGuild de clsGuildManager.cls")
End Sub

#If USE_DB <> 1 Then
Private Sub LoadPaths()
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Load used files paths info.
'***************************************************
On Error GoTo ErrHandler
  

    RelationsFiles = GUILDPATH & GuildName & "-relaciones.rel"
    MembersFile = GUILDPATH & GuildName & "-members.mem"
    ProposalsFile = GUILDPATH & GuildName & "-Propositions.pro"
    RequestsFile = GUILDPATH & GuildName & "-solicitudes.sol"
    VotationsFile = GUILDPATH & GuildName & "-votaciones.vot"

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadPaths de clsGuildManager.cls")
End Sub
#End If

Public Property Get Name() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's name.
'***************************************************
    Name = GuildName
End Property

Public Property Get SpecialName() As String
'***************************************************
'Author: Lex!
'Last Modification: 25/03/2012
'Returns guild's special name.
'***************************************************
    SpecialName = GuildSpecialName
End Property

Public Property Let Name(ByRef newGuildName As String)
'***************************************************
'Author: Lex!
'Last Modification: 14/05/2012
'Setea GuildName
'***************************************************
    GuildName = newGuildName
End Property

Public Property Let SpecialName(newGuildSpecialName As String)
'***************************************************
'Author: Lex!
'Last Modification: 14/05/2012
'Setea GuildSpecialName
'***************************************************
    GuildSpecialName = newGuildSpecialName
End Property

Public Property Get NumMembers() As String
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns number of guild's members.
'***************************************************
    NumMembers = guildMembers
End Property

Public Property Get alignment() As ALINEACION_GUILD
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Alignment.
'***************************************************
    alignment = GuildAlignment
End Property

Public Property Let alignment(ByVal NewAlignment As ALINEACION_GUILD)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Alignment.
'***************************************************
    GuildAlignment = NewAlignment
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "ALIGNEMENT", CStr(NewAlignment))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Alineacion", Alineacion2String(NewAlignment))
#End If

End Property

Public Property Get Points() As Long
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Returns guild's Points.
'***************************************************
    Points = GuildPoints
End Property

Public Property Let Points(ByVal NewPoints As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Sets and saves guild's Points.
'***************************************************
    GuildPoints = NewPoints
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "POINTS", CStr(GuildPoints))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Points", CStr(GuildPoints))
#End If

End Property

Public Property Get AprovalPoints() As Long
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Returns guild's Aproval Points.
'***************************************************
    AprovalPoints = GuildAprovalPoints
End Property

Public Property Let AprovalPoints(ByVal NewAprovalPoints As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Sets and saves guild's Aproval Points.
'***************************************************
    GuildAprovalPoints = NewAprovalPoints
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "APROVAL_POINTS", CStr(GuildAprovalPoints))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "AprovalPoints", CStr(GuildAprovalPoints))
#End If

End Property

Public Property Get level() As Byte
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Returns guild's Level.
'***************************************************
    level = GuildLevel
End Property

Public Property Let level(ByVal NewLevel As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Sets and saves guild's Level.
'***************************************************
    GuildLevel = NewLevel
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "LEVEL", CStr(GuildLevel))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Level", CStr(GuildLevel))
#End If

End Property

Public Property Get FoundationDate() As String
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns guild's Foundation Date.
'***************************************************
    FoundationDate = GuildFoundationDate
End Property

Public Property Let FoundationDate(ByVal NewFoundationDate As String)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Sets and saves guild's Foundation Date.
'***************************************************
    GuildFoundationDate = NewFoundationDate
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "CREATION_DATE", Format$(NewFoundationDate, "yyyy-mm-dd"))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Date", NewFoundationDate)
#End If

End Property

Public Property Get Founder() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Founder.
'***************************************************
    Founder = GuildFounder
End Property

Public Property Let Founder(ByRef FounderName As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Founder.
'***************************************************
    GuildFounder = FounderName
End Property

Public Property Get leader() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Leader.
'***************************************************
    leader = GuildLeader
End Property

Public Sub SetLeader(ByRef Name As String, ByVal LeaderID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Leader.
'***************************************************
On Error GoTo ErrHandler
  
    GuildLeader = Name
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "LEADER_ID", CStr(LeaderID))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Leader", Name)
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetLeader de clsGuildManager.cls")
End Sub

Public Property Get Description() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Description.
'***************************************************
    Description = GuildDescription
End Property

Public Property Let Description(ByVal NewDescription As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Description.
'***************************************************
    Call ReplaceInvalidChars(NewDescription)
    GuildDescription = Left$(NewDescription, DESC_LENGTH)
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "DESCRIPTION", NewDescription)
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Desc", GuildDescription)
#End If

End Property

Public Property Get News() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's News.
'***************************************************
    News = GuildNews
End Property

Public Property Let News(ByVal NewGuildNews As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's News.
'***************************************************
    GuildNews = Left$(NewGuildNews, NEWS_LENGTH)
    Call ReplaceInvalidChars(GuildNews)
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "NEWS", NewGuildNews)
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "GuildNews", GuildNews)
#End If

End Property

Public Property Get URL() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's URL.
'***************************************************
    URL = GuildURL
End Property

Public Property Let URL(ByVal NewURL As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's URL.
'***************************************************
    GuildURL = Left$(NewURL, URL_LENGTH)
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "WEB", NewURL)
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "URL", GuildURL)
#End If

End Property

Public Property Get Antifactions() As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Antifactions.
'***************************************************
    Antifactions = GuildAntifactions
End Property

Public Property Let Antifactions(ByVal NewAntifactions As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Antifactions.
'***************************************************
    GuildAntifactions = NewAntifactions

#If USE_DB = 1 Then
    If Not Loading Then _
        Call UpdateGuildInfoFieldDB(GuildIndex, "ANTIFACTIONS", CStr(NewAntifactions))
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Antifaccion", NewAntifactions)
#End If

End Property

Public Function GetCodex(ByVal index As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Codex.
'***************************************************
On Error GoTo ErrHandler
  
    GetCodex = GuildCodex(index)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetCodex de clsGuildManager.cls")
End Function

Public Function GetCodexListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/03/2011
'Returns guild's Codex list.
'***************************************************
On Error GoTo ErrHandler
  
    Dim index As Long
    Dim CodexList As String
    
    For index = 1 To CANTIDADMAXIMACODEX
        CodexList = CodexList & GuildCodex(index) & SEPARATOR
    Next index
    
    If Len(CodexList) > 1 Then _
        CodexList = Left$(CodexList, Len(CodexList) - 1)
            
    GetCodexListString = CodexList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetCodexListString de clsGuildManager.cls")
End Function

Public Sub SetCodex(ByVal index As Integer, ByVal NewCodex As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Codex.
'***************************************************
On Error GoTo ErrHandler
  
    Call ReplaceInvalidChars(NewCodex)
    GuildCodex(index) = Left$(NewCodex, CODEX_LENGTH)
    
#If USE_DB = 1 Then
    If Not Loading Then _
        Call SaveGuildCodexDB(GuildIndex, index, NewCodex, Creating)
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Codex" & index, GuildCodex(index))
#End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetCodex de clsGuildManager.cls")
End Sub

Public Property Get Applications() As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns guild's Applications.
'***************************************************
    Applications = NumAplications
End Property

Public Property Let Applications(ByVal NewNumAplications As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Sets and saves guild's Applications.
'***************************************************
    NumAplications = NewNumAplications

#If USE_DB <> 1 Then
    Call WriteVar(RequestsFile, "INIT", "CantSolicitudes", NewNumAplications)
#End If

End Property

Public Property Let CreatingGuild(ByVal IsCreatingGuild As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 29/09/2012
'Sets creating guild flag
'***************************************************
    Creating = IsCreatingGuild
End Property

Public Property Let LoadingGuild(ByVal IsLoadingGuild As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Sets loading guild flag
'***************************************************
    Loading = IsLoadingGuild
End Property

Public Function GetMemberList() As String()
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Returns the member list.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim index As Long
    Dim MemberList() As String

#If USE_DB = 1 Then
    ReDim MemberList(1 To TotalMembers)
    
    For index = 1 To TotalMembers
        MemberList(index) = Members(index).UserName
    Next index
#Else
    ReDim MemberList(1 To guildMembers)
    
    For index = 1 To guildMembers
        MemberList(index) = UCase$(GetVar(MembersFile, "Members", "Member" & index))
    Next index
#End If

    GetMemberList = MemberList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetMemberList de clsGuildManager.cls")
End Function

Public Function GetMemberListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the member list.
'***************************************************
On Error GoTo ErrHandler
  
    Dim MemberList As String
    MemberList = vbNullString
    Dim I As Integer
    For I = 1 To UBound(Members)
        MemberList = MemberList & Members(I).UserName & IIf(I < UBound(Members), SEPARATOR & " ", "")
    Next I
    
    GetMemberListString = MemberList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetMemberListString de clsGuildManager.cls")
End Function

Public Function GetOnlineMemberListString(ByVal IgnoreUserIndex As Integer, _
    ByVal Privileges As PlayerType) As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns the online member list.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim index As Long
    Dim MemberList As String
    Dim UserIndex As Integer
    
    For index = 1 To NumOnline
        
        UserIndex = OnlineMembers(index)
        If UserIndex <> 0 Then
            If UserIndex <> IgnoreUserIndex And (UserList(UserIndex).flags.Privilegios And Privileges) Then
                MemberList = MemberList & UserList(UserIndex).Name & ","
            End If
        End If
        
    Next index
    
    If Len(MemberList) > 0 Then
        MemberList = Left$(MemberList, Len(MemberList) - 1)
    End If
    
    GetOnlineMemberListString = MemberList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetOnlineMemberListString de clsGuildManager.cls")
End Function

Public Function GetOnlineMemberIndexList(ByRef MemberList() As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the online member index list by reference, and the number of online members.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim index As Long
    Dim UserIndex As Integer
    
    If NumOnline = 0 Then Exit Function
    ReDim MemberList(1 To NumOnline) As Integer
    Dim CurrentIndex As Integer
    
    For index = 1 To NumOnline
        
        UserIndex = OnlineMembers(index)
        If UserIndex <> 0 Then
            CurrentIndex = CurrentIndex + 1
            MemberList(CurrentIndex) = UserIndex
        End If
        
    Next index
    
    If CurrentIndex > 0 Then ReDim Preserve MemberList(1 To CurrentIndex) As Integer
    
    GetOnlineMemberIndexList = CurrentIndex
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetOnlineMemberIndexList de clsGuildManager.cls")
End Function

Public Function GetOnlineAdminIndexList(ByRef AdminList() As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the online admin index list by reference, and the number of online admins.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim index As Long
    Dim UserIndex As Integer
    
    Dim CurrentIndex As Integer
    
    For index = 1 To NumAdminOnline
        
        UserIndex = OnlineAdmins(index)
        If UserIndex <> 0 Then
            CurrentIndex = CurrentIndex + 1
            AdminList(CurrentIndex) = UserIndex
        End If
        
    Next index
    
    If CurrentIndex > 0 Then ReDim Preserve AdminList(1 To CurrentIndex) As Integer
    
    GetOnlineAdminIndexList = CurrentIndex
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetOnlineAdminIndexList de clsGuildManager.cls")
End Function

Public Function IsMember(ByRef Name As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns true if user is member of the guild.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim index As Long
    Name = UCase$(Name)
    
#If USE_DB = 1 Then
    For index = 1 To TotalMembers
        If UCase$(Members(index).UserName) = Name Then
#Else
    
    For index = 1 To guildMembers
        If UCase$(GetVar(MembersFile, "Members", "Member" & index)) = Name Then
#End If
            IsMember = True
            Exit Function
        End If
    Next index


  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsMember de clsGuildManager.cls")
End Function

Public Sub AddOnlineMember(ByVal UserIndex As Integer, Optional ByVal Silent As Boolean = False)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Adds a member to the current online member list and sends message to other members.
'***************************************************
On Error GoTo ErrHandler
  

    Dim FoundSlot As Boolean
    Dim index As Long
    
    ' Somebody online?
    If NumOnline <> 0 Then
        ' Search for empty places in array
        For index = 1 To UBound(OnlineMembers)
            ' Empty slot?
            If OnlineMembers(index) = 0 Then
                ' Store it
                OnlineMembers(index) = UserIndex
                FoundSlot = True
                Exit For
            End If
        Next index
    End If

    ' Increment online members
    NumOnline = NumOnline + 1

    ' Resize array and store index
    If Not FoundSlot Then
        ReDim Preserve OnlineMembers(1 To NumOnline)
        OnlineMembers(NumOnline) = UserIndex
    End If

    With UserList(UserIndex)
        ' Send message to other members (if not admin)
        If (.flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios)) = 0 Then
            ' only send the information if not a silent login
            If Silent = False Then
                Call SendData(SendTarget.ToDiosesYclan, .GuildIndex, PrepareMessageGuildChat(.Name & " se ha conectado."))
            End If
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddOnlineMember de clsGuildManager.cls")
End Sub

Public Sub RemoveOnlineMember(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Removes a member from the current online member list and sends message to other members.
'15/08/2016: Anagrama - Ahora pushea la lista al deslogear un user.
'***************************************************
On Error GoTo ErrHandler
  

    Dim index As Long
    Dim I As Long
    
    ' Search for userindex in array
    For index = 1 To UBound(OnlineMembers)
        ' Found?
        If OnlineMembers(index) = UserIndex Then

            If index < UBound(OnlineMembers) Then
                For I = index To UBound(OnlineMembers) - 1
                    OnlineMembers(I) = OnlineMembers(I + 1)
                Next I
            Else
                ' Remove it
                OnlineMembers(index) = 0
            End If
            
            ' Decrease online members
            NumOnline = NumOnline - 1
            If NumOnline > 0 Then ReDim Preserve OnlineMembers(1 To NumOnline)
    
            With UserList(UserIndex)
                 ' Send message to other members (if not admin)
                If (.flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios)) = 0 Then
                    Call SendData(SendTarget.ToDiosesYclan, .GuildIndex, PrepareMessageGuildChat(.Name & " se ha desconectado."))
                End If
            End With
            
            Exit For
        End If
    Next index
    

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveOnlineMember de clsGuildManager.cls")
End Sub

Public Sub AddMember(ByVal MemberID As Long, ByVal userID As Long, ByRef UserName As String)
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Adds member info to the guild.
'***************************************************
On Error GoTo ErrHandler
  

    TotalMembers = TotalMembers + 1
    ReDim Preserve Members(1 To TotalMembers)
    
    With Members(TotalMembers)
        .MemberID = MemberID
        .userID = userID
        .UserName = UserName
        
        ' Update list
        If LenB(sMemberList) <> 0 Then sMemberList = sMemberList & SEPARATOR
        sMemberList = sMemberList & UserName
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddMember de clsGuildManager.cls")
End Sub

Public Sub AddNewMember(ByRef Name As String)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Adds a new member to the guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Path As String
    
#If USE_DB = 1 Then
    Dim userID As Long
    userID = GetUserID(Name)
    
    If userID <> 0 Then
        
        ' Update char Guild Index
        Call UpdateCharData("USER_INFO", "GUILD_INDEX", userID, CStr(GuildIndex))
        Dim MemberID As Long
        Call SaveGuildMemberDB(MemberID, GuildIndex, userID)
        
        ' Increment number of guild members
        guildMembers = guildMembers + 1
        
        ' Store info
        Call AddMember(MemberID, userID, Name)
    End If
#Else
    
    Path = CharPath & Name & ".chr"
    
    If FileExist(Path) Then
        ' Update char info
        Call WriteVar(Path, "GUILD", "GUILDINDEX", CStr(GuildIndex))
        Call WriteVar(Path, "GUILD", "AspiranteA", "0")
        
        ' Increment number of guild members
        guildMembers = guildMembers + 1
        
        ' Update Gukld Member Info
        Call WriteVar(MembersFile, "INIT", "NroMembers", CStr(guildMembers))
        Call WriteVar(MembersFile, "Members", "Member" & CStr(guildMembers), Name)
    End If
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddNewMember de clsGuildManager.cls")
End Sub

Public Sub ExpelMember(ByRef Name As String)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Expels a member from the guild and reorders the member list.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    ' Is guild member and exists?
    Dim userID As Long
    If IsGuildMemberDB(Name, GuildIndex, userID) Then
        ' Remove user guildIndex
        Call UpdateCharInfo("GUILD_INDEX", Name, "0")
        ' Remove from guild
        Call ExpellGuildMemberDB(GuildIndex, userID)
        ' Update member count
        guildMembers = guildMembers - 1
        ' Remove it
        Call RemoveMember(userID)
        ' Save history
        Call SaveUserGuildRecordDB(userID, GuildIndex)
    End If
#Else
    Dim Path As String
    Dim index As Long
    Dim MemberName As String
    Dim Reorder As Boolean
    
    Name = UCase$(Name)
    Path = CharPath & Name & ".chr"
    
    If FileExist(Path) Then
        
        ' Search for expelled member name in file, and reorder the member list
        For index = 1 To guildMembers
            
            MemberName = UCase$(Trim$(GetVar(MembersFile, "Members", "Member" & index)))
        
            If MemberName = Name Then
                ' Remove data from char and start reording
                
                Call WriteVar(CharPath & Name & ".chr", "GUILD", "GuildIndex", vbNullString)
                Reorder = True
                
            ElseIf Reorder Then
                ' Switch place to previous slot
                Call WriteVar(MembersFile, "Members", "Member" & index - 1, MemberName)
            End If
        
        Next index
        
        ' Was a member?
        If Reorder Then
        
            ' Update last slot
            Call WriteVar(MembersFile, "Members", "Member" & guildMembers, vbNullString)
            
            ' Update member count
            guildMembers = guildMembers - 1
            Call WriteVar(MembersFile, "INIT", "NroMembers", guildMembers)
            
            ' Update previous clan history log
            Dim PreviousClanList As String
            PreviousClanList = GetVar(CharPath & Name & ".chr", "GUILD", "Miembro")
            ' Add it if not exists
            If Not (InStr(1, PreviousClanList, GuildName, vbTextCompare) <> 0) Then
                
                If LenB(PreviousClanList) <> 0 Then
                    PreviousClanList = PreviousClanList & ","
                End If
                
                PreviousClanList = PreviousClanList & GuildName
                
                Call WriteVar(CharPath & Name & ".chr", "GUILD", "Miembro", PreviousClanList)
            End If
            
        End If
        
    End If
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub ExpelMember de clsGuildManager.cls")
End Sub

Private Sub RemoveMember(ByVal userID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Removes member from in-class stored data.
'***************************************************
On Error GoTo ErrHandler
  
    Dim index As Long
    Dim Reorder As Boolean
    
    ' Search for expelled member UserID, and reorder the member list
    For index = 1 To TotalMembers
    
        If Members(index).userID = userID Then
            Reorder = True
            
        ElseIf Reorder Then
        
            ' Switch place to previous slot
            Members(index - 1).userID = Members(index).userID
            Members(index - 1).MemberID = Members(index).MemberID
            Members(index - 1).UserName = Members(index).UserName
        End If
    Next index
    
    TotalMembers = TotalMembers - 1
    If TotalMembers = 0 Then
        Erase Members
    Else
        ReDim Preserve Members(1 To TotalMembers)
    End If
    
    ' Update list
    Call UpdateMemberListString
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveMember de clsGuildManager.cls")
End Sub

Private Sub UpdateMemberListString()
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Updates member list.
'***************************************************
On Error GoTo ErrHandler
  
    sMemberList = vbNullString
    
    Dim index As Long
    For index = 1 To TotalMembers
        If LenB(sMemberList) <> 0 Then sMemberList = sMemberList & SEPARATOR
        sMemberList = sMemberList & Members(index).UserName
    Next index
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateMemberListString de clsGuildManager.cls")
End Sub

Public Sub AddNewGuildRelation()
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Resize arrays and store default data related to other guilds.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Relations
    ReDim Preserve Relations(1 To NroClanes) As tRelations
    Relations(NroClanes).Relation = RELACIONES_GUILD.PAZ

#If USE_DB = 1 Then
    Call SaveGuildRelationDB(GuildIndex, NroClanes, RELACIONES_GUILD.PAZ, True)
#End If

    ' Proposals
    ReDim Preserve Proposals(1 To NroClanes) As tProposal
    Proposals(NroClanes).Proposal = -2

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddNewGuildRelation de clsGuildManager.cls")
End Sub

'#############
' APPLICATIONS
'#############

Public Function GetApplicantsListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns applicants ApplicantsList.
'***************************************************
On Error GoTo ErrHandler
  

    Dim ApplicantsList As String

#If USE_DB = 1 Then
    ApplicantsList = sApplicantList
#Else
    ' Get applicants names
    Dim ApplicantIndex As Long
    For ApplicantIndex = 1 To NumAplications
    
        If LenB(ApplicantsList) <> 0 Then ApplicantsList = ApplicantsList & SEPARATOR
        ApplicantsList = ApplicantsList & _
            GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name")
            
    Next ApplicantIndex
#End If

    GetApplicantsListString = ApplicantsList
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetApplicantsListString de clsGuildManager.cls")
End Function

Public Function GetApplicantIndex(ByRef Name As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns applicant Index in file.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim ApplicantIndex As Long
    
    Name = UCase$(Name)
    
#If USE_DB = 1 Then
    For ApplicantIndex = 1 To TotalApplicants
        If UCase$(Applicants(ApplicantIndex).UserName) = Name Then
#Else
    ' Search in file
    For ApplicantIndex = 1 To MAXASPIRANTES
        If UCase$(Trim$(GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name"))) = Name Then
#End If
            GetApplicantIndex = ApplicantIndex
            Exit Function
        End If
    Next ApplicantIndex
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetApplicantIndex de clsGuildManager.cls")
End Function

Public Sub AddApplicant(ByVal userID As Long, ByRef Name As String, ByRef Petition As String)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Adds an applicant to the requests file.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Remove the old applicants and make space for another one.
    Call RemoveOlderGuildRequestDB(userID)
    
    Dim ApplicantIndex As Integer

    ' Add an application
    Me.Applications = Me.Applications + 1
    
    If Me.Applications <= MAXASPIRANTES Then
    
#If USE_DB = 1 Then
        Call SaveGuildRequestDB(GuildIndex, userID, Petition)
        ' Update class data
        Call AddApplicantData(userID, Name, Petition)
#Else
        ' Add it to the char and guild info
        For ApplicantIndex = 1 To MAXASPIRANTES
            If GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name") = vbNullString Then
                Call WriteVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name", Name)
                Call WriteVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Detalle", IIf(Trim$(Petition) = vbNullString, "Petition vacia", Petition))
                Call WriteVar(RequestsFile, "INIT", "CantSolicitudes", Me.Applications)
                Call WriteVar(CharPath & Name & ".chr", "GUILD", "ASPIRANTEA", GuildIndex)
                Exit Sub
            End If
        Next ApplicantIndex
        
#End If
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddApplicant de clsGuildManager.cls")
End Sub

Public Sub AddApplicantData(ByVal userID As Long, ByRef UserName As String, ByRef RequestDetail As String)
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Adds applicant data into class.
'***************************************************
On Error GoTo ErrHandler
  
    
    TotalApplicants = TotalApplicants + 1
    ReDim Preserve Applicants(1 To TotalApplicants)
    
    With Applicants(TotalApplicants)
        .userID = userID
        .UserName = UserName
        .RequestDetail = RequestDetail
        
        ' Update list
        If LenB(sApplicantList) <> 0 Then sApplicantList = sApplicantList & SEPARATOR
        sApplicantList = sApplicantList & UserName
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddApplicantData de clsGuildManager.cls")
End Sub


Public Sub RemoveApplicant(ByRef Name As String, ByVal ApplicantIndex As Integer, Optional ByVal deleteFromAllGuilds As Boolean = False)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Removes an applicant.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Requests As String
    
#If USE_DB = 1 Then
    
    ' Is applicant?
    Dim userID As Long
    If IsGuildApplicantDB(Name, GuildIndex, userID) Then
        ' Remove request
        Call RemoveGuildRequestDB(GuildIndex, userID)
        ' Remove class info
        Call RemoveApplicantData(userID)
        ' Save story
        Call SaveUserGuildPetitionRecordDB(userID, GuildIndex)
        ' Remove an application
        Me.Applications = Me.Applications - 1
    End If
#Else
    ' Remove an application
    Me.Applications = Me.Applications - 1


    ' Remove application from char
    Call WriteVar(CharPath & Name & ".chr", "GUILD", "ASPIRANTEA", "0")
    
    ' Add old request to char (if not exists)
    Requests = GetVar(CharPath & Name & ".chr", "GUILD", "Pedidos")
    If Not InStr(1, Requests, GuildName, vbTextCompare) > 0 Then
        
        If LenB(Requests) <> 0 Then
            Requests = Requests & ","
        End If
        
        Requests = Requests & GuildName
        Call WriteVar(CharPath & Name & ".chr", "GUILD", "Pedidos", Requests)
        
    End If
    
    ' Remove data from requests file
    Call WriteVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name", vbNullString)
    Call WriteVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Detalle", vbNullString)
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveApplicant de clsGuildManager.cls")
End Sub

Public Sub RemoveApplicantData(ByVal userID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Removes applicant data from class.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim index As Long
    Dim Reorder As Boolean
    
    ' Search for expelled Applicant UserID, and reorder the member list
    For index = 1 To TotalApplicants
    
        If Applicants(index).userID = userID Then
            Reorder = True
            
        ElseIf Reorder Then
        
            ' Switch place to previous slot
            Applicants(index - 1).userID = Applicants(index).userID
            Applicants(index - 1).RequestDetail = Applicants(index).RequestDetail
            Applicants(index - 1).UserName = Applicants(index).UserName
        End If
    Next index
    
    TotalApplicants = TotalApplicants - 1
    If TotalApplicants = 0 Then
        Erase Applicants
    Else
        ReDim Preserve Applicants(1 To TotalApplicants)
    End If
    
    ' Update list
    Call UpdateApplicantListString
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveApplicantData de clsGuildManager.cls")
End Sub

Private Sub UpdateApplicantListString()
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Updates applicants list.
'***************************************************
On Error GoTo ErrHandler
  
    sApplicantList = vbNullString
    
    Dim index As Long
    For index = 1 To TotalApplicants
        If LenB(sApplicantList) <> 0 Then sApplicantList = sApplicantList & SEPARATOR
        sApplicantList = sApplicantList & Applicants(index).UserName
    Next index
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateApplicantListString de clsGuildManager.cls")
End Sub

Public Sub SetRejectDetails(ByRef Name As String, ByRef Details As String)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Stores reject data datails in rejected charfile.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    Call UpdateCharGuildRequest(Name, Details)
#Else
    Call WriteVar(CharPath & Name & ".chr", "GUILD", "MotivoRechazo", Details)
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetRejectDetails de clsGuildManager.cls")
End Sub

Public Function GetApplicantRequest(ByVal ApplicantIndex As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns applicant request.
'***************************************************
On Error GoTo ErrHandler
  
#If USE_DB = 1 Then
    GetApplicantRequest = Applicants(ApplicantIndex).RequestDetail
#Else
    GetApplicantRequest = GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Detalle")
#End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetApplicantRequest de clsGuildManager.cls")
End Function


'##########
' ELECTIONS
'##########

Public Property Get ElectionsOpened() As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns true if elections are opened.
'***************************************************
    ElectionsOpened = GuildElectionsOpened
End Property

Public Property Let ElectionsOpened(ByVal Opened As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Stores elections state.
'***************************************************
    GuildElectionsOpened = Opened
End Property

Public Property Let ElectionsEndDate(ByRef EndDate As String)
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Stores guild's election end date.
'***************************************************
    GuildElectionsEndDate = EndDate
End Property

Public Sub OpenElections()
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Opens elections.
'***************************************************
On Error GoTo ErrHandler
  
    
    GuildElectionsOpened = True
    GuildElectionsEndDate = CStr(DateAdd("d", 1, Now))
    NumVotes = 0
    
#If USE_DB = 1 Then
    Call OpenGuildElectionsDB(GuildIndex, GuildElectionsEndDate)
#Else
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesAbiertas", "1")
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesFinalizan", GuildElectionsEndDate)
    Call WriteVar(VotationsFile, "INIT", "NumVotos", "0")
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub OpenElections de clsGuildManager.cls")
End Sub

Public Sub AddVote(ByRef VoterName As String, ByRef VotedName As String, ByVal userID As Long, _
    ByVal VotedID As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Adds a vote.
'***************************************************
On Error GoTo ErrHandler
  

    NumVotes = NumVotes + 1

#If USE_DB = 1 Then
    Dim MemberIndex As Long
    
    ' Search for index
    For MemberIndex = 1 To TotalMembers
        If Members(MemberIndex).userID = userID Then Exit For
    Next MemberIndex
    
    If MemberIndex <= TotalMembers Then
    
        With Members(MemberIndex)
            .HasVoted = True
            .VotedName = VotedName
            .VotedID = VotedID
            
            If Not Loading Then _
                Call SaveMemberVotationDB(GuildIndex, .userID, VotedID)
        End With
    End If
#Else
    Call WriteVar(VotationsFile, "VOTOS", VoterName, VotedName)
    Call WriteVar(VotationsFile, "INIT", "NumVotos", CStr(NumVotes))
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddVote de clsGuildManager.cls")
End Sub

Public Function HasVoted(ByRef Voter As String, ByVal VoterID As Long) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Checks if required user has voted.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    
    Dim index As Long
    For index = 1 To TotalMembers
        If Members(index).userID = VoterID Then
            HasVoted = Members(index).HasVoted
            Exit Function
        End If
    Next index
#Else
    HasVoted = ((LenB(Trim$(GetVar(VotationsFile, "VOTOS", Voter)))) <> 0)
#End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasVoted de clsGuildManager.cls")
End Function

Public Function CheckElections() As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Checks votes and chooses a new leader.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim EndDate As Date
    
    Dim WinnerName As String
    Dim NumWinners As Integer
    
    If Not ElectionsOpened Then Exit Function
    If Not CBool(CDate(GuildElectionsEndDate)) Then Exit Function
    
    EndDate = CDate(GuildElectionsEndDate)
    
    ' Already finished?
    If EndDate < Now Then
        ' Count Votes
        WinnerName = CountVotes(NumWinners)

        If NumWinners > 1 Then
            'empate en la votacion
            Me.News = "*Empate en la votación. " & WinnerName & " con " & NumWinners & " votos ganaron las elecciones del clan."
        
        ElseIf NumWinners = 1 Then
        
            ' If it's member then wins elections, else nobody does
            Dim userID As Long
#If USE_DB = 1 Then
            If IsGuildMemberDB(WinnerName, GuildIndex, userID) Then
#Else
            If IsMember(WinnerName) Then
#End If
                Me.News = "*" & WinnerName & " ganó la elección del clan*"
                Call Me.SetLeader(WinnerName, userID)
                CheckElections = True
            Else
                Me.News = "*" & WinnerName & " ganó la elección del clan pero abandonó las filas por lo que la votación queda desierta*"
            End If
        Else
            Me.News = "*El período de votación se cerró sin votos*"
        End If
        
        Call CloseElections
        
    End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CheckElections de clsGuildManager.cls")
End Function

Private Function CountVotes(ByRef NumWinners As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Counts members votes.
'***************************************************
On Error GoTo ErrHandler
    
    Dim VotedName As String
    Dim MemberName As String
    Dim MemberIndex As Long
    Dim Dictionary As diccionario

    ' Stores key and value (count votes)
    Set Dictionary = New diccionario
   
#If USE_DB = 1 Then
    For MemberIndex = 1 To TotalMembers
        
        If Members(MemberIndex).VotedID <> 0 Then
            VotedName = Members(MemberIndex).VotedName
#Else
    For MemberIndex = 1 To guildMembers
        ' Voter
        MemberName = GetVar(MembersFile, "MEMBERS", "Member" & MemberIndex)
        ' Voted
        VotedName = GetVar(VotationsFile, "VOTOS", MemberName)

        ' If vote someone, add vote
        If LenB(VotedName) <> 0 Then
#End If
            Call Dictionary.AddKey(VotedName)
        End If
        
    Next MemberIndex

    ' Determines who the winners were and how many votes they had.
    CountVotes = Dictionary.MaxKeyValue(NumWinners)

    Set Dictionary = Nothing
    
    Exit Function

ErrHandler:
    LogError ("Error en CountVotes. Error: " & Err.Number & " - " & Err.Description)
    If Not Dictionary Is Nothing Then Set Dictionary = Nothing
End Function

Private Sub CloseElections()
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Closes elections.
'***************************************************
On Error GoTo ErrHandler
  

    GuildElectionsOpened = False
    
#If USE_DB = 1 Then
    ' Close Elections
    Call UpdateGuildInfoFieldDB(GuildIndex, "ELECTIONS_OPENED", "0")
    ' Remove all votes
    Call RemoveGuildVotationsDB(GuildIndex)
#Else
    GuildElectionsEndDate = vbNullString
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesAbiertas", "0")
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesFinalizan", GuildElectionsEndDate)
    Call Kill(VotationsFile)
#End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CloseElections de clsGuildManager.cls")
End Sub


'##########
' RELATIONS
'##########

Public Property Get PeaceProposals() As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns guild's peace proposals.
'***************************************************
    PeaceProposals = NumPeaceProposals
End Property

Public Property Get AllianceProposals() As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns guild's alliance proposals.
'***************************************************
    AllianceProposals = NumAllianceProposals
End Property

Public Property Get Enemies() As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns the number of guild's enemies.
'***************************************************
    Enemies = NumEnemyGuilds
End Property

Public Property Get Allies() As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns the number of guild's allies.
'***************************************************
    Allies = NumAllyGuilds
End Property

Public Function GetRelation(ByVal OtherGuildIndex As Integer) As RELACIONES_GUILD
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns the relation with other guild.
'***************************************************
On Error GoTo ErrHandler
  
    GetRelation = Relations(OtherGuildIndex).Relation
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetRelation de clsGuildManager.cls")
End Function

Public Function GetAllyGuildListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 17/10/2012
'Returns allied guilds ApplicantsList.
'***************************************************
On Error GoTo ErrHandler
  

    GetAllyGuildListString = sAllyGuildList
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetAllyGuildListString de clsGuildManager.cls")
End Function

Public Function GetWarGuildListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 17/10/2012
'Returns in war guilds ApplicantsList.
'***************************************************
On Error GoTo ErrHandler
  

    GetWarGuildListString = sWarGuildList
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetWarGuildListString de clsGuildManager.cls")
End Function

Public Sub SetRelacion(ByVal OtherGuildIndex As Integer, ByVal Relation As RELACIONES_GUILD, _
    ByRef RelationGuildName As String, ByVal Initial As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Sets a relation with other guild.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Update counters if not initial
    If Not Initial Then
        ' Decrease counter of old relation
        If Relations(OtherGuildIndex).Relation = RELACIONES_GUILD.ALIADOS Then
            NumAllyGuilds = NumAllyGuilds - 1
        ElseIf Relations(OtherGuildIndex).Relation = RELACIONES_GUILD.GUERRA Then
            NumEnemyGuilds = NumEnemyGuilds - 1
        End If
    End If
    
   
    ' Set new relation
    Relations(OtherGuildIndex).Relation = Relation
    Relations(OtherGuildIndex).GuildName = RelationGuildName
    
#If USE_DB = 1 Then
    If Not Loading Or (Loading And Relation <> PAZ) Then _
        Call SaveGuildRelationDB(GuildIndex, OtherGuildIndex, Relation, False)
#Else
    Call WriteVar(RelationsFiles, "RELACIONES", OtherGuildIndex, Relacion2String(Relation))
#End If

    ' Increase counter of new relation
    If Relation = RELACIONES_GUILD.ALIADOS Then
        NumAllyGuilds = NumAllyGuilds + 1
        
#If USE_DB = 1 Then
        If Initial Then
            If NumAllyGuilds > 1 Then sAllyGuildList = sAllyGuildList & SEPARATOR
            sAllyGuildList = sAllyGuildList & RelationGuildName
        End If
#End If

    ElseIf Relation = RELACIONES_GUILD.GUERRA Then
        NumEnemyGuilds = NumEnemyGuilds + 1
        
#If USE_DB = 1 Then
        If Initial Then
            If NumEnemyGuilds > 1 Then sWarGuildList = sWarGuildList & SEPARATOR
            sWarGuildList = sWarGuildList & RelationGuildName
        End If
#End If
    End If
    
#If USE_DB = 1 Then
    If Not Initial Then UpdateRelationsGuildListString
#End If

    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetRelacion de clsGuildManager.cls")
End Sub

Private Sub UpdateRelationsGuildListString()
'***************************************************
'Author: ZaMa
'Last Modification: 17/10/2012
'Updates relations Guild list.
'***************************************************
On Error GoTo ErrHandler
  
    sAllyGuildList = vbNullString
    sWarGuildList = vbNullString
    
    Dim index As Long
    For index = 1 To NroClanes
        If Relations(index).Relation = RELACIONES_GUILD.ALIADOS Then
            If LenB(sAllyGuildList) <> 0 Then sAllyGuildList = sAllyGuildList & SEPARATOR
            sAllyGuildList = sAllyGuildList & Relations(index).GuildName
        ElseIf Relations(index).Relation = RELACIONES_GUILD.GUERRA Then
            If LenB(sWarGuildList) <> 0 Then sWarGuildList = sWarGuildList & SEPARATOR
            sWarGuildList = sWarGuildList & Relations(index).GuildName
        End If
    Next index
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateRelationsGuildListString de clsGuildManager.cls")
End Sub

Public Sub SetProposal(ByRef OtherGuildName As String, _
    ByVal Relation As RELACIONES_GUILD, ByVal OtherGuildIndex As Integer, ByRef Detail As String)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Sets a relation proposal.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    If Not Loading Then _
        Call SaveGuildProposalDB(GuildIndex, OtherGuildIndex, Detail, Relation)
        
    ' Update list
    If Relation = RELACIONES_GUILD.ALIADOS Then
        If LenB(sAllianceProposalList) <> 0 Then sAllianceProposalList = sAllianceProposalList & SEPARATOR
        sAllianceProposalList = sAllianceProposalList & OtherGuildName
    ElseIf Relation = RELACIONES_GUILD.PAZ Then
        If LenB(sPeaceProposalList) <> 0 Then sPeaceProposalList = sPeaceProposalList & SEPARATOR
        sPeaceProposalList = sPeaceProposalList & OtherGuildName
    End If
#Else
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Detalle", Detail)
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Tipo", Relacion2String(Relation))
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Pendiente", "1")
#End If
    
    
    With Proposals(OtherGuildIndex)
        .GuildName = OtherGuildName
        .Proposal = Relation
        .ProposalDetail = Detail
        .HasProposal = True
    End With
    
    ' Update proposals counters
    If Relation = RELACIONES_GUILD.ALIADOS Then
        NumAllianceProposals = NumAllianceProposals + 1
    ElseIf Relation = RELACIONES_GUILD.PAZ Then
        NumPeaceProposals = NumPeaceProposals + 1
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetProposal de clsGuildManager.cls")
End Sub

Public Sub RemoveProposal(ByVal OtherGuildIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Removes a relation proposal.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Clear proposal
    Proposals(OtherGuildIndex).Proposal = -2
    Proposals(OtherGuildIndex).ProposalDetail = vbNullString
    Proposals(OtherGuildIndex).HasProposal = False
    
#If USE_DB = 1 Then
    Call RemoveGuildProposalDB(GuildIndex, OtherGuildIndex)
    ' Update list
    Call UpdateProposalListString
#Else
    ' Remove it from files
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Detalle", vbNullString)
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Pendiente", "0")
    
    ' Decrese proposals counters
    If Proposals(OtherGuildIndex).Proposal = RELACIONES_GUILD.ALIADOS Then
        NumAllianceProposals = NumAllianceProposals - 1
    ElseIf Proposals(OtherGuildIndex).Proposal = RELACIONES_GUILD.PAZ Then
        NumPeaceProposals = NumPeaceProposals - 1
    End If
#End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveProposal de clsGuildManager.cls")
End Sub

Private Sub UpdateProposalListString()
'***************************************************
'Author: ZaMa
'Last Modification: 15/10/2012
'Updates proposal list.
'***************************************************
On Error GoTo ErrHandler
  
    sAllianceProposalList = vbNullString
    sPeaceProposalList = vbNullString
    
    Dim index As Long
    For index = 1 To NroClanes
        If Proposals(index).HasProposal Then
            If Proposals(index).Proposal = RELACIONES_GUILD.ALIADOS Then
                If LenB(sAllianceProposalList) <> 0 Then sAllianceProposalList = sAllianceProposalList & SEPARATOR
                sAllianceProposalList = sAllianceProposalList & Proposals(index).GuildName
            ElseIf Proposals(index).Proposal = RELACIONES_GUILD.PAZ Then
                If LenB(sPeaceProposalList) <> 0 Then sPeaceProposalList = sPeaceProposalList & SEPARATOR
                sPeaceProposalList = sPeaceProposalList & Proposals(index).GuildName
            End If
        End If
    Next index

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateProposalListString de clsGuildManager.cls")
End Sub

Public Function GetProposal(ByVal OtherGuildIndex As Integer, ByRef Relation As RELACIONES_GUILD) As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns proposal type and detail.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    GetProposal = Proposals(OtherGuildIndex).ProposalDetail
#Else
    GetProposal = GetVar(ProposalsFile, CStr(OtherGuildIndex), "Detalle")
    
#End If

    Relation = Proposals(OtherGuildIndex).Proposal

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetProposal de clsGuildManager.cls")
End Function

Public Function HasProposal(ByVal OtherGuildIndex As Integer, ByVal ProposalType As RELACIONES_GUILD) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns true if there's any pending proposal.
'***************************************************
On Error GoTo ErrHandler
  
    If OtherGuildIndex > 0 Then
        HasProposal = (Proposals(OtherGuildIndex).Proposal = ProposalType)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasProposal de clsGuildManager.cls")
End Function

Public Function GetProposalGuildList(ByRef GuildList() As Integer, _
    ByVal ProposalType As RELACIONES_GUILD) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns proposal Guild List
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Long
    Dim CurrentGuild As Integer
    
    ReDim GuildList(1 To NroClanes)
    
    For GuildIndex = 1 To NroClanes
        
        If Proposals(GuildIndex).Proposal = ProposalType Then
            CurrentGuild = CurrentGuild + 1
            GuildList(CurrentGuild) = GuildIndex
        End If
    
    Next GuildIndex
    
    If CurrentGuild > 0 Then ReDim Preserve GuildList(1 To CurrentGuild)
    
    GetProposalGuildList = CurrentGuild
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetProposalGuildList de clsGuildManager.cls")
End Function

Public Function GetProposalListString(ByVal ProposalType As RELACIONES_GUILD) As String
'***************************************************
'Author: ZaMa
'Last Modification: 15/10/2012
'Returns the proposal list.
'***************************************************
On Error GoTo ErrHandler
  
    
    If ProposalType = RELACIONES_GUILD.ALIADOS Then
        GetProposalListString = sAllianceProposalList
    ElseIf ProposalType = RELACIONES_GUILD.PAZ Then
        GetProposalListString = sPeaceProposalList
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetProposalListString de clsGuildManager.cls")
End Function


'###############
' ADMINISTRATIVE
'###############

Public Sub AddOnlineAdmin(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Adds an admin to the current online admin list.
'***************************************************
On Error GoTo ErrHandler
  

    Dim FoundSlot As Boolean
    Dim index As Long
    
    ' Somebody online?
    If NumAdminOnline <> 0 Then
        ' Search for empty places in array
        For index = 1 To UBound(OnlineAdmins)
            ' Empty slot?
            If OnlineAdmins(index) = 0 Then
                ' Store it
                OnlineAdmins(index) = UserIndex
                FoundSlot = True
                Exit For
            End If
        Next index
    End If

    ' Increment online members
    NumAdminOnline = NumAdminOnline + 1

    ' Resize array and store index
    If Not FoundSlot Then
        ReDim Preserve OnlineAdmins(1 To NumAdminOnline)
        OnlineAdmins(NumAdminOnline) = UserIndex
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddOnlineAdmin de clsGuildManager.cls")
End Sub

Public Sub RemoveOnlineAdmin(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Removes an Admin from the current online Admin list.
'***************************************************
On Error GoTo ErrHandler
  

    Dim index As Long
    
    ' Search for userindex in array
    For index = 1 To UBound(OnlineAdmins)
        ' Found?
        If OnlineAdmins(index) = UserIndex Then
            ' Remove it
            OnlineAdmins(index) = 0
            Exit For
        End If
    Next index
    
    ' Decrease online members
    NumAdminOnline = NumAdminOnline - 1

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveOnlineAdmin de clsGuildManager.cls")
End Sub

Public Property Get GetNumOnline() As Integer
'***************************************************
'Autor: Lex!
'Last Modification: 15/05/12
'Devuelve miembros online del clan
'***************************************************
    GetNumOnline = NumOnline
End Property

Public Property Get GetOnlineMembers(ByVal index As Integer) As Integer
'***************************************************
'Autor: Lex!
'Last Modification: 15/05/12
'Devuelve índice del miembro del clan
'***************************************************
    GetOnlineMembers = OnlineMembers(index)
End Property

Public Function HasPk() As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 27/10/2012
'Returns True when guild has at least one pk (not chaos)
'***************************************************
On Error GoTo ErrHandler
  
    HasPk = (GuildNumPks <> 0)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasPk de clsGuildManager.cls")
End Function

Public Function HasCitizen() As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 27/10/2012
'Returns True when guild has at least one Citizen (not army)
'***************************************************
On Error GoTo ErrHandler
  
    HasCitizen = (GuildNumCitizens <> 0)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasCitizen de clsGuildManager.cls")
End Function

Public Function HasChaos() As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 27/10/2012
'Returns True when guild has at least one chaos
'***************************************************
On Error GoTo ErrHandler
  
    HasChaos = (GuildNumChaos <> 0)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasChaos de clsGuildManager.cls")
End Function

Public Function GetTotalMembers() As Integer
'***************************************************
'Autor: Nightw
'Last Modification: 22/01/2016
'Returns The members quantity
'***************************************************
On Error GoTo ErrHandler
  
    GetTotalMembers = TotalMembers
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetTotalMembers de clsGuildManager.cls")
End Function

Public Function AllowNewMembers() As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 27/10/2012
'Returns True when there are free slots available for new members
'***************************************************
On Error GoTo ErrHandler
  
    AllowNewMembers = (TotalMembers < (GuildLevel * 7) + 1)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AllowNewMembers de clsGuildManager.cls")
End Function

Public Sub SetGuildName(ByRef newGuildName As String)
'***************************************************
'Author: Lex!
'Last Modification: 14/05/2012
'Setea GuildName
'***************************************************
On Error GoTo ErrHandler
  
    GuildName = newGuildName

#If USE_DB = 1 Then
    Call UpdateGuildInfoFieldDB(GuildIndex, "NAME", newGuildName)
#Else
    RelationsFiles = GUILDPATH & GuildName & "-relaciones.rel"
    MembersFile = GUILDPATH & GuildName & "-members.mem"
    ProposalsFile = GUILDPATH & GuildName & "-propositions.pro"
    RequestsFile = GUILDPATH & GuildName & "-solicitudes.sol"
    VotationsFile = GUILDPATH & GuildName & "-votaciones.vot"
#End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetGuildName de clsGuildManager.cls")
End Sub

Public Sub Give_range(ByRef Nombre As String, ByVal Range As Byte)
'***************************************************
'Last Modification: 12/03/2014
'Guild range - Rango 1: Apto para negociar desafios
'***************************************************
On Error GoTo ErrHandler
  

    Dim ruta    As String

    ruta = CharPath & Nombre & ".chr"

    If FileExist(ruta) Then
        Call WriteVar(ruta, "GUILD", "RANGE", Range)
    End If
    
    If NameIndex(Nombre) > 0 Then
        UserList(NameIndex(Nombre)).GuildRange = Range
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Give_range de clsGuildManager.cls")
End Sub

Public Property Let SetGuildSize(ByVal Size As Integer)
    GuildSize = Size
End Property

Public Property Get GetGuildSize() As Integer
    GetGuildSize = GuildSize
End Property

Public Sub AugmentGuildSize(ByVal Size As Byte)
On Error GoTo ErrHandler
  
    GuildSize = GuildSize + Size
    
    If GuildSize > Constantes.MaxGuildMembers Then
        GuildSize = Constantes.MaxGuildMembers
    End If
    
    If Not Loading Then _
            Call UpdateGuildInfoFieldDB(GuildIndex, "GUILD_SIZE", CStr(GuildSize))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AugmentGuildSize de clsGuildManager.cls")
End Sub
