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
Private GuildMembers As Integer
Private GuildFoundationDate As String

'TODO_CLANES: Falta usar esto
Private GuildPoints As Long

' Other info
Private NumAplications As Integer
Private GuildElectionsOpened As Boolean
Private NumVotes As Integer
Private ElectionsEndDate As String

' Members online
Private OnlineMembers() As Integer
Private NumOnline As Integer

' Admins online
Private OnlineAdmins() As Integer
Private NumAdminOnline As Integer

' Files Paths
Private RelationsFiles As String
Private MembersFile As String
Private ProposalsFile As String
Private RequestsFile As String
Private VotationsFile As String

' Relations with other guilds
Private Relations() As RELACIONES_GUILD

' Proposals from other guilds
Private proposals() As Integer
' Number of Peace proposals
Private NumPeaceProposals As Integer
' Number of Alliance proposals
Private NumAllianceProposals As Integer
' Num of guilds in war
Private NumEnemyGuilds As Integer
' Num of Ally guilds
Private NumAllyGuilds As Integer

Public Sub Initilize(ByVal index As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Initialize guild's basic info.
'***************************************************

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
    GuildMembers = Val(GetVar(MembersFile, "INIT", "NroMembers"))
    
    NumAplications = Val(GetVar(RequestsFile, "INIT", "CantSolicitudes"))
    GuildElectionsOpened = (GetVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesAbiertas") = "1")
    If GuildElectionsOpened Then
        NumVotes = Val(GetVar(VotationsFile, "INIT", "NumVotos"))
        ElectionsEndDate = Trim$(GetVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesFinalizan"))
    End If
    
    ' Load Relations and Proposals
    ReDim Relations(1 To NroClanes) As RELACIONES_GUILD
    ReDim proposals(1 To NroClanes) As Integer
    
    For ClanIndex = 1 To NroClanes
    
        ' Relations
        Relations(ClanIndex) = String2Relacion(GetVar(RelationsFiles, "RELACIONES", CStr(ClanIndex)))
        If Relations(ClanIndex) = RELACIONES_GUILD.GUERRA Then
            NumEnemyGuilds = NumEnemyGuilds + 1
        ElseIf Relations(ClanIndex) = RELACIONES_GUILD.ALIADOS Then
            NumAllyGuilds = NumAllyGuilds + 1
        End If
        
        ' Pending Proposal?
        If Trim$(GetVar(ProposalsFile, CStr(ClanIndex), "Pendiente")) = "1" Then
            ProposalType = String2Relacion(Trim$(GetVar(ProposalsFile, CStr(ClanIndex), "Tipo")))
            proposals(ClanIndex) = ProposalType
            
            ' Increment the counter
            If ProposalType = RELACIONES_GUILD.PAZ Then
                NumPeaceProposals = NumPeaceProposals + 1
            ElseIf ProposalType = RELACIONES_GUILD.ALIADOS Then
                NumAllianceProposals = NumAllianceProposals + 1
            End If
            
        ' If no proposal, then default is "-2" (-1 is for war)
        Else
            proposals(ClanIndex) = -2
        End If
        
    Next ClanIndex
    
End Sub

Public Sub CreateGuild(ByVal index As Integer, ByRef NewFounderName As String, _
    ByRef newGuildName As String, ByRef newGuildSpecialName As String)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Stores and initializes new clan info.
'***************************************************

    Dim ClanIndex As Long

    ' Store data
    GuildIndex = index
    GuildName = UCase$(newGuildName)
    GuildSpecialName = newGuildSpecialName
    GuildFounder = NewFounderName
    
    ' Files paths
    LoadPaths

    ' Load default Relations and Proposals
    ReDim Relations(1 To NroClanes) As RELACIONES_GUILD
    ReDim proposals(1 To NroClanes) As Integer
    
    For ClanIndex = 1 To NroClanes
        ' No propositions
        proposals(ClanIndex) = -2
    Next ClanIndex
    
    ' Store data in files
    Call WriteVar(GUILDINFOFILE, "INIT", "NroGuilds", NroClanes)

    Call WriteVar(GUILDINFOFILE, "GUILD" & index, "Founder", GuildFounder)
    Call WriteVar(GUILDINFOFILE, "GUILD" & index, "GuildName", GuildName)
    Call WriteVar(GUILDINFOFILE, "GUILD" & index, "GuildSpecialName", newGuildSpecialName)
    
End Sub

Private Sub LoadPaths()
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Load used files paths info.
'***************************************************

    RelationsFiles = GUILDPATH & GuildName & "-relaciones.rel"
    MembersFile = GUILDPATH & GuildName & "-members.mem"
    ProposalsFile = GUILDPATH & GuildName & "-Propositions.pro"
    RequestsFile = GUILDPATH & GuildName & "-solicitudes.sol"
    VotationsFile = GUILDPATH & GuildName & "-votaciones.vot"

End Sub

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

Public Sub SetGuildName(ByRef newGuildName As String)
'***************************************************
'Author: Lex!
'Last Modification: 14/05/2012
'Setea GuildName
'***************************************************
    GuildName = newGuildName
End Sub

Public Sub SetGuildSpecialName(newGuildSpecialName As String)
'***************************************************
'Author: Lex!
'Last Modification: 14/05/2012
'Setea GuildSpecialName
'***************************************************
    GuildSpecialName = newGuildSpecialName
End Sub

Public Property Get NumMembers() As String
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns number of guild's members.
'***************************************************
    NumMembers = GuildMembers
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
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Alineacion", Alineacion2String(NewAlignment))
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
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Date", NewFoundationDate)
End Property

Public Property Get Founder() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Founder.
'***************************************************
    Founder = GuildFounder
End Property

Public Property Get leader() As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Leader.
'***************************************************
    leader = GuildLeader
End Property

Public Property Let leader(ByVal Name As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Leader.
'***************************************************
    GuildLeader = Name
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Leader", Name)
End Property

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
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Desc", GuildDescription)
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
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "GuildNews", GuildNews)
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
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "URL", GuildURL)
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
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Antifaccion", NewAntifactions)
End Property

Public Function GetCodex(ByVal index As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Returns guild's Codex.
'***************************************************
    GetCodex = GuildCodex(index)
End Function

Public Function GetCodexListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/03/2011
'Returns guild's Codex list.
'***************************************************
    Dim index As Long
    Dim CodexList As String
    
    For index = 1 To CANTIDADMAXIMACODEX
        CodexList = CodexList & GuildCodex(index) & SEPARATOR
    Next index
    
    If Len(CodexList) > 1 Then _
            CodexList = Left$(CodexList, Len(CodexList) - 1)
            
    GetCodexListString = CodexList
End Function

Public Sub SetCodex(ByVal index As Integer, ByVal NewCodex As String)
'***************************************************
'Author: ZaMa
'Last Modification: 06/11/2010
'Sets and saves guild's Codex.
'***************************************************
    Call ReplaceInvalidChars(NewCodex)
    GuildCodex(index) = Left$(NewCodex, CODEX_LENGTH)
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "Codex" & index, GuildCodex(index))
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
    Call WriteVar(RequestsFile, "INIT", "CantSolicitudes", NewNumAplications)
End Property

Public Function GetMemberList() As String()
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Returns the member list.
'***************************************************
    
    Dim index As Long
    Dim MemberList() As String
    ReDim MemberList(1 To GuildMembers)
    
    For index = 1 To GuildMembers
        MemberList(index) = UCase$(GetVar(MembersFile, "Members", "Member" & index))
    Next index
    
    GetMemberList = MemberList
    
End Function

Public Function GetMemberListString() As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the member list.
'***************************************************
    
    Dim index As Long
    Dim MemberList As String
    
    For index = 1 To GuildMembers
        MemberList = MemberList & UCase$(GetVar(MembersFile, "Members", "Member" & index)) & SEPARATOR
    Next index
    
    If Len(MemberList) Then _
            MemberList = Left$(MemberList, Len(MemberList) - 1)
    
    GetMemberListString = MemberList
    
End Function

Public Function GetOnlineMemberListString(ByVal IgnoreUserIndex As Integer, _
    ByVal Privileges As PlayerType) As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns the online member list.
'***************************************************
    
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
    
End Function

Public Function GetOnlineMemberIndexList(ByRef MemberList() As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the online member index list by reference, and the number of online members.
'***************************************************
    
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
    
End Function

Public Function GetOnlineAdminIndexList(ByRef AdminList() As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the online admin index list by reference, and the number of online admins.
'***************************************************
    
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
    
End Function

Public Function IsMember(ByRef Name As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns true if user is member of the guild.
'***************************************************

    Dim index As Long
    
    Name = UCase$(Name)
    
    For index = 1 To GuildMembers
        If UCase$(GetVar(MembersFile, "Members", "Member" & index)) = Name Then
            IsMember = True
            Exit Function
        End If
    Next index

End Function

Public Sub AddOnlineMember(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Adds a member to the current online member list and sends message to other members.
'***************************************************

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
            Call SendData(SendTarget.ToDiosesYclan, .GuildIndex, PrepareMessageGuildChat(.Name & " se ha conectado."))
        End If
    End With

End Sub

Public Sub RemoveOnlineMember(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Removes a member from the current online member list and sends message to other members.
'***************************************************

    Dim index As Long
    
    ' Search for userindex in array
    For index = 1 To UBound(OnlineMembers)
        ' Found?
        If OnlineMembers(index) = UserIndex Then
            ' Remove it
            OnlineMembers(index) = 0
            
            With UserList(UserIndex)
                 ' Send message to other members (if not admin)
                If (.flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios)) = 0 Then
                    Call SendData(SendTarget.ToDiosesYclan, .GuildIndex, PrepareMessageGuildChat(.Name & " se ha desconectado."))
                End If
            End With
            
            Exit For
        End If
    
    Next index
    
    ' Decrease online members
    NumOnline = NumOnline - 1

End Sub

Public Sub AddNewMember(ByRef Name As String)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Adds a new member to the guild.
'***************************************************

    Dim Path As String
    
    Path = CharPath & Name & ".chr"
    
    If FileExist(Path) Then
        ' Update char info
        Call WriteVar(Path, "GUILD", "GUILDINDEX", CStr(GuildIndex))
        Call WriteVar(Path, "GUILD", "AspiranteA", "0")
        
        ' Increment number of guild members
        GuildMembers = GuildMembers + 1
        
        ' Update Gukld Member Info
        Call WriteVar(MembersFile, "INIT", "NroMembers", CStr(GuildMembers))
        Call WriteVar(MembersFile, "Members", "Member" & CStr(GuildMembers), Name)
    End If
    
End Sub

Public Sub ExpelMember(ByRef Name As String)
'***************************************************
'Author: ZaMa
'Last Modification: 07/11/2010
'Expels a member from the guild and reorders the member list.
'***************************************************

    Dim Path As String
    Dim index As Long
    Dim MemberName As String
    Dim Reorder As Boolean
    
    Name = UCase$(Name)
    Path = CharPath & Name & ".chr"
    
    If FileExist(Path) Then
        
        ' Search for expelled member name in file, and reorder the member list
        For index = 1 To GuildMembers
            
            MemberName = UCase$(Trim$(GetVar(MembersFile, "Members", "Member" & index)))
        
            If MemberName = Name Then
                ' Remove data from char and start reording
                'FALTA_DB:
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
            Call WriteVar(MembersFile, "Members", "Member" & GuildMembers, vbNullString)
            
            ' Update member count
            GuildMembers = GuildMembers - 1
            Call WriteVar(MembersFile, "INIT", "NroMembers", GuildMembers)
            
            ' Update previous clan history log
            Dim PreviousClanList As String
            PreviousClanList = GetVar(CharPath & Name & ".chr", "GUILD", "Miembro")
            ' Add it if not exists
            If Not (InStr(1, PreviousClanList, GuildName, vbTextCompare) <> 0) Then
                
                If LenB(PreviousClanList) <> 0 Then
                    PreviousClanList = PreviousClanList & ","
                End If
                
                PreviousClanList = PreviousClanList & GuildName
                'FALTA_DB:
                Call WriteVar(CharPath & Name & ".chr", "GUILD", "Miembro", PreviousClanList)
            End If
            
        End If
        
    End If
    
End Sub

Public Sub AddNewGuildRelation()
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Resize arrays and store default data related to other guilds.
'***************************************************
    
    ' Relations
    ReDim Preserve Relations(1 To NroClanes) As RELACIONES_GUILD
    Relations(NroClanes) = RELACIONES_GUILD.PAZ
    
    ' Proposals
    ReDim Preserve proposals(1 To NroClanes) As Integer
    proposals(NroClanes) = -2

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

    Dim ApplicantsList As String
    Dim ApplicantIndex As Long
    
    ' Get applicants names
    For ApplicantIndex = 1 To NumAplications
    
        If LenB(ApplicantsList) <> 0 Then ApplicantsList = ApplicantsList & SEPARATOR
        ApplicantsList = ApplicantsList & _
            GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name")
            
    Next ApplicantIndex
    
    GetApplicantsListString = ApplicantsList
    
End Function

Public Function GetApplicantIndex(ByRef Name As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns applicant Index in file.
'***************************************************
    
    Dim ApplicantIndex As Long
    
    Name = UCase$(Name)
    
    ' Search in file
    For ApplicantIndex = 1 To MAXASPIRANTES
        If UCase$(Trim$(GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Name"))) = Name Then
            GetApplicantIndex = ApplicantIndex
            Exit Function
        End If
    Next ApplicantIndex
    
End Function

Public Sub AddApplicant(ByRef Name As String, ByRef Petition As String)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Adds an applicant to the requests file.
'***************************************************
    
    Dim ApplicantIndex As Integer

    ' Add an application
    Me.Applications = Me.Applications + 1
'FALTA_DB:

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
    
End Sub

Public Sub RemoveApplicant(ByRef Name As String, ByVal ApplicantIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Removes an applicant.
'***************************************************

    Dim Requests As String
    
    ' Remove an application
    Me.Applications = Me.Applications - 1
'FALTA_DB:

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
    
End Sub

Public Sub SetRejectDetails(ByRef Name As String, ByRef Details As String)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Stores reject data datails in rejected charfile.
'***************************************************
'FALTA_DB:
    Call WriteVar(CharPath & Name & ".chr", "GUILD", "MotivoRechazo", Details)
End Sub

Public Function GetApplicantRequest(ByVal ApplicantIndex As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns applicant request.
'***************************************************
    GetApplicantRequest = GetVar(RequestsFile, "SOLICITUD" & ApplicantIndex, "Detalle")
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

Public Sub OpenElections()
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Opens elections.
'***************************************************
    
    GuildElectionsOpened = True
    ElectionsEndDate = CStr(DateAdd("d", 1, Now))
    NumVotes = 0
    
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesAbiertas", "1")
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesFinalizan", ElectionsEndDate)
    Call WriteVar(VotationsFile, "INIT", "NumVotos", "0")
    
End Sub

Public Sub AddVote(ByRef Voter As String, ByRef Voted As String)
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Adds a vote.
'***************************************************

    NumVotes = NumVotes + 1

    Call WriteVar(VotationsFile, "VOTOS", Voter, Voted)
    Call WriteVar(VotationsFile, "INIT", "NumVotos", CStr(NumVotes))
    
End Sub

Public Function HasVoted(ByRef Voter As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Checks if required user has voted.
'***************************************************
    HasVoted = ((LenB(Trim$(GetVar(VotationsFile, "VOTOS", Voter)))) <> 0)
End Function

Public Function CheckElections() As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Checks votes and chooses a new leader.
'***************************************************
    
    Dim EndDate As Date
    
    Dim WinnerName As String
    Dim NumWinners As Integer

    If ElectionsEndDate = vbNullString Then Exit Function

    EndDate = CDate(ElectionsEndDate)
    
    ' Already finished?
    If EndDate < Now Then
        ' Count Votes
        WinnerName = CountVotes(NumWinners)

        If NumWinners > 1 Then
            'empate en la votacion
            Me.News = "*Empate en la votación. " & WinnerName & " con " & NumWinners & " votos ganaron las elecciones del clan."
        
        ElseIf NumWinners = 1 Then
        
            ' If it's member then wins elections, else nobody does
            If IsMember(WinnerName) Then
                Me.News = "*" & WinnerName & " ganó la elección del clan*"
                Me.leader = WinnerName
                CheckElections = True
            Else
                Me.News = "*" & WinnerName & " ganó la elección del clan pero abandonó las filas por lo que la votación queda desierta*"
            End If
        Else
            Me.News = "*El período de votación se cerró sin votos*"
        End If
        
        Call CloseElections
        
    End If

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
    
    For MemberIndex = 1 To GuildMembers
        
        ' Voter
        MemberName = GetVar(MembersFile, "MEMBERS", "Member" & MemberIndex)
        ' Voted
        VotedName = GetVar(VotationsFile, "VOTOS", MemberName)
        
        ' If vote someone, add vote
        If LenB(VotedName) <> 0 Then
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

    GuildElectionsOpened = False
    ElectionsEndDate = vbNullString
    
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesAbiertas", "0")
    Call WriteVar(GUILDINFOFILE, "GUILD" & GuildIndex, "EleccionesFinalizan", ElectionsEndDate)
    Call Kill(VotationsFile)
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
    GetRelation = Relations(OtherGuildIndex)
End Function

Public Sub SetRelacion(ByVal GuildIndex As Integer, ByVal Relation As RELACIONES_GUILD, _
    ByVal Initial As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Sets a relation with other guild.
'***************************************************
    
    ' Update counters if not initial
    If Not Initial Then
        ' Decrease counter of old relation
        If Relations(GuildIndex) = RELACIONES_GUILD.ALIADOS Then
            NumAllyGuilds = NumAllyGuilds - 1
        ElseIf Relations(GuildIndex) = RELACIONES_GUILD.GUERRA Then
            NumEnemyGuilds = NumEnemyGuilds - 1
        End If
    End If
    
    ' Set new relation
    Relations(GuildIndex) = Relation
    Call WriteVar(RelationsFiles, "RELACIONES", GuildIndex, Relacion2String(Relation))
    
    ' Increase counter of new relation
    If Relation = RELACIONES_GUILD.ALIADOS Then
        NumAllyGuilds = NumAllyGuilds + 1
    ElseIf Relation = RELACIONES_GUILD.GUERRA Then
        NumEnemyGuilds = NumEnemyGuilds + 1
    End If
    
End Sub

Public Sub SetProposal(ByVal Relation As RELACIONES_GUILD, ByVal OtherGuildIndex As Integer, ByRef Detail As String)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Sets a relation proposal.
'***************************************************

    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Detalle", Detail)
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Tipo", Relacion2String(Relation))
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Pendiente", "1")
    
    proposals(OtherGuildIndex) = Relation
    
    ' Update proposals counters
    If Relation = RELACIONES_GUILD.ALIADOS Then
        NumAllianceProposals = NumAllianceProposals + 1
    ElseIf Relation = RELACIONES_GUILD.PAZ Then
        NumPeaceProposals = NumPeaceProposals + 1
    End If
    
End Sub

Public Sub RemoveProposal(ByVal OtherGuildIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Removes a relation proposal.
'***************************************************

    ' Remove it from files
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Detalle", vbNullString)
    Call WriteVar(ProposalsFile, CStr(OtherGuildIndex), "Pendiente", "0")
    
    ' Decrese proposals counters
    If proposals(OtherGuildIndex) = RELACIONES_GUILD.ALIADOS Then
        NumAllianceProposals = NumAllianceProposals - 1
    ElseIf proposals(OtherGuildIndex) = RELACIONES_GUILD.PAZ Then
        NumPeaceProposals = NumPeaceProposals - 1
    End If
    
    ' Clear proposal
    proposals(OtherGuildIndex) = -2
        
End Sub

Public Function GetProposal(ByVal OtherGuildIndex As Integer, ByRef Relation As RELACIONES_GUILD) As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns proposal type and detail.
'***************************************************
    GetProposal = GetVar(ProposalsFile, CStr(OtherGuildIndex), "Detalle")
    Relation = proposals(OtherGuildIndex)
End Function

Public Function HasProposal(ByVal OtherGuildIndex As Integer, ByVal ProposalType As RELACIONES_GUILD) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns true if there's any pending proposal.
'***************************************************
    If OtherGuildIndex > 0 Then
        HasProposal = (proposals(OtherGuildIndex) = ProposalType)
    End If
End Function

Public Function GetProposalGuildList(ByRef GuildList() As Integer, _
    ByVal ProposalType As RELACIONES_GUILD) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns proposal Guild List
'***************************************************

    Dim GuildIndex As Long
    Dim CurrentGuild As Integer
    
    ReDim GuildList(1 To NroClanes)
    
    For GuildIndex = 1 To NroClanes
        
        If proposals(GuildIndex) = ProposalType Then
            CurrentGuild = CurrentGuild + 1
            GuildList(CurrentGuild) = GuildIndex
        End If
    
    Next GuildIndex
    
    If CurrentGuild > 0 Then ReDim Preserve GuildList(1 To CurrentGuild)
    
    GetProposalGuildList = CurrentGuild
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

End Sub

Public Sub RemoveOnlineAdmin(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Removes an Admin from the current online Admin list.
'***************************************************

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
