Attribute VB_Name = "modGuilds"
'**************************************************************
' modGuilds.bas
'
' Implemented by Mariano Barrou (El Oso)
' Rewritten by ZaMa. Also apply DB.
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

'guilds nueva version. Hecho por el oso, eliminando los problemas
'de sincronizacion con los datos en el HD... entre varios otros
'º¬

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'DECLARACIOENS PUBLICAS CONCERNIENTES AL JUEGO
'Y CONFIGURACION DEL SISTEMA DE CLANES
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

' Not used in DB
#If USE_DB <> 1 Then
Public GUILDINFOFILE As String
'archivo .\guilds\guildinfo.ini o similar

Public GUILDPATH As String
' Guild foulder path
#End If

''thesword
Public Const MAXGUILDREQUESTS As Byte = 5
' The maximum number of guild requests.

Private Const MAX_GUILDS As Integer = 1000
'cantidad maxima de guilds en el servidor

Public NroClanes As Integer
'cantidad actual de clanes en el servidor

Public Guilds(1 To MAX_GUILDS) As clsGuildManager
'array global de guilds, se indexa por userlist().guildindex

Public Const CANTIDADMAXIMACODEX As Byte = 8
'cantidad maxima de codecs que se pueden definir

Public Const MAXASPIRANTES As Byte = 10
'cantidad maxima de aspirantes que puede tener un clan acumulados a la vez

'MAX AMOUNT OF USER MEMBERS
Private Const MaxGuildMembers As Byte = 20

Private Const MAXANTIFACCION As Byte = 5
'puntos maximos de antifaccion que un clan tolera antes de ser cambiada su alineacion

Private Const DEFAULT_APROVAL_POINTS As Byte = 50
' AP iniciales otorgados al fundar clan.

Private Const GUILD_LEVEL_MAX As Byte = 7
' Máximo nivel que puede alcanzar un clan

Private Const SEPARATOR As String * 1 = vbNullChar

' Contains a list of guild names (separated by SEPARATOR)
Public GuildNameList As String

Public Const REQUIRED_GUILD_ITEM As Integer = 1161
Public Const REQUIRED_GUILD_ITEM_CANT As Integer = 50

' Constants
Public Const NEWS_LENGTH = 100
Public Const DESC_LENGTH = 100
Public Const CODEX_LENGTH = 30
Public Const URL_LENGTH = 30

Private DefaultRelation() As RELACIONES_GUILD
Private AprovalPoints() As Integer

Public Enum ALINEACION_GUILD
    LEGION = 1
    ieCriminal = 2
    NEUTRO = 3
    CIUDA = 4
    Armada = 5
    MASTER = 6
End Enum
'alineaciones permitidas

Public Enum SONIDOS_GUILD
    SND_CREACIONCLAN = 44
    SND_ACEPTADOCLAN = 43
    SND_DECLAREWAR = 45
End Enum
'numero de .wav del cliente

Public Enum RELACIONES_GUILD
    GUERRA = -1
    PAZ = 0
    ALIADOS = 1
End Enum
'estado entre clanes

Public Sub LoadGuilds(Optional ByVal ReloadOnlineMembers As Boolean = False)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    Call LoadGuildsDB
    
    If ReloadOnlineMembers Then
        Dim I As Integer
            For I = 1 To UBound(UserList)
                If UserList(I).ID > 0 And UserList(I).GuildIndex > 0 Then
                    Call Guilds(UserList(I).GuildIndex).AddOnlineMember(I, True)
                End If
                
            Next I
    End If
    
#Else
    Dim CantClanes As String
    Dim GuildIndex As Integer
    
    GUILDPATH = App.Path & "\GUILDS\"
    GUILDINFOFILE = GUILDPATH & "GuildsInfo.inf"

    CantClanes = GetVar(GUILDINFOFILE, "INIT", "nroGuilds")
    
    If IsNumeric(CantClanes) Then
        NroClanes = CInt(CantClanes)
    Else
        NroClanes = 0
    End If
    
    For GuildIndex = 1 To NroClanes
    
        Set Guilds(GuildIndex) = New clsGuildManager
        Call Guilds(GuildIndex).Initilize(GuildIndex)
    
    Next GuildIndex
#End If

    ' Prepare it now once (and edited with some events, but don't have to prepare it every time)
    Call PrepareGuildList
    
    ' Store default values
    Call LoadDefaultRelations
    ' Store Aproval Points
    Call LoadAprovalPoints
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadGuilds de modGuilds.bas")
End Sub

#If USE_DB = 1 Then
Public Sub LoadGuildsDB()
'***************************************************
'Author: ZaMa
'Last Modification: 10/10/2012
'Loads guilds info from DB
'***************************************************
    
    On Error GoTo ErrHandler
    
    NroClanes = GetMaxGuilID()
    If NroClanes = 0 Then Exit Sub
    
    ' GENERAL INFO
    Dim Sql As String
    Sql = _
        "SELECT " & _
            "ID_GUILD, " & _
            "NAME, " & _
            "SPECIAL_NAME, " & _
            "FOUNDER_ID, " & _
            "LEADER_ID, " & _
            "DESCRIPTION, " & _
            "ANTIFACTIONS, " & _
            "ALIGNEMENT, " & _
            "NEWS, " & _
            "CREATION_DATE, " & _
            "WEB, " & _
            "ELECTIONS_OPENED, " & _
            "ELECTIONS_END_DATE, " & _
            "POINTS, " & _
            "LEVEL, " & _
            "APROVAL_POINTS, " & _
            "GUILD_SIZE " & _
        "FROM " & _
            "GUILD_INFO " & _
        "ORDER BY " & _
            "ID_GUILD ASC "
    
    Dim rs As Recordset
    Set rs = ExecuteSql(Sql)
    
    Dim GuildIndex As Integer
    
    While Not rs.EOF
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Set Guilds(GuildIndex) = New clsGuildManager
        
        With Guilds(GuildIndex)
            .LoadingGuild = True
            
            Call .Initilize(GuildIndex)
            
            .Name = CStr(rs.Fields("NAME"))
            .SpecialName = CStr(rs.Fields("SPECIAL_NAME"))
            .Founder = GetCharData("USER_INFO", "NAME", CLng(rs.Fields("FOUNDER_ID")))
            .SetLeader GetCharData("USER_INFO", "NAME", CLng(rs.Fields("LEADER_ID"))), 0
            .Description = CStr(rs.Fields("DESCRIPTION"))
            .Antifactions = CInt(rs.Fields("ANTIFACTIONS"))
            .alignment = CInt(rs.Fields("ALIGNEMENT"))
            .News = CStr(rs.Fields("NEWS"))
            .FoundationDate = CStr(rs.Fields("CREATION_DATE"))
            .URL = CStr(rs.Fields("WEB"))
            .ElectionsOpened = CInt(rs.Fields("ELECTIONS_OPENED"))
            .ElectionsEndDate = CStr(rs.Fields("ELECTIONS_END_DATE"))
            .Points = CLng(rs.Fields("POINTS"))
            .level = CByte(rs.Fields("LEVEL"))
            .AprovalPoints = CLng(rs.Fields("APROVAL_POINTS"))
            .SetGuildSize = CLng(rs.Fields("GUILD_SIZE"))
            
            .LoadingGuild = False
        End With
        
        rs.MoveNext
    Wend
    
    ' CODEX
    Sql = _
        "SELECT " & _
            "ID_GUILD, " & _
            "CODEX_INDEX, " & _
            "CODEX " & _
        "FROM " & _
            "GUILD_CODEX " & _
        "ORDER BY " & _
            "ID_GUILD ASC "
    
    Set rs = ExecuteSql(Sql)
    
    While Not rs.EOF
    
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Guilds(GuildIndex).LoadingGuild = True
        Call Guilds(GuildIndex).SetCodex(CInt(rs.Fields("CODEX_INDEX")), CStr(rs.Fields("CODEX"))) '' error
        Guilds(GuildIndex).LoadingGuild = False
        
        rs.MoveNext
    Wend
    
    ' MEMBERS
    Sql = _
        "SELECT " & _
            "GUILD_MEMBER.ID_MEMBER, " & _
            "GUILD_MEMBER.ID_GUILD, " & _
            "GUILD_MEMBER.ID_USER, " & _
            "USER_INFO.NAME " & _
        "FROM " & _
            "GUILD_MEMBER, " & _
            "USER_INFO " & _
        "WHERE GUILD_MEMBER.ID_USER = USER_INFO.ID_USER " & _
        "ORDER BY " & _
            "GUILD_MEMBER.ID_GUILD ASC, " & _
            "GUILD_MEMBER.ID_MEMBER ASC "
    
    Set rs = ExecuteSql(Sql)
    
    While Not rs.EOF
    
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Call Guilds(GuildIndex).AddMember(CLng(rs.Fields("ID_MEMBER")), _
            CLng(rs.Fields("ID_USER")), CStr(rs.Fields("NAME")))
        
        rs.MoveNext
    Wend
    
    ' RELATIONS
    Sql = _
        "SELECT " & _
            "GUILD_RELATION.ID_GUILD, " & _
            "GUILD_RELATION.ID_GUILD_RELATION, " & _
            "GUILD_RELATION.RELATION, " & _
            "GUILD_INFO.NAME " & _
        "FROM " & _
            "GUILD_RELATION, " & _
            "GUILD_INFO " & _
        "WHERE GUILD_RELATION.ID_GUILD_RELATION = GUILD_INFO.ID_GUILD " & _
        "ORDER BY " & _
            "ID_GUILD ASC "
    
    Set rs = ExecuteSql(Sql)
    
    While Not rs.EOF
    
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Guilds(GuildIndex).LoadingGuild = True
        Call Guilds(GuildIndex).SetRelacion(CInt(rs.Fields("ID_GUILD_RELATION")), _
            CInt(rs.Fields("RELATION")), _
            CStr(rs.Fields("NAME")), True)
        Guilds(GuildIndex).LoadingGuild = False
        
        rs.MoveNext
    Wend
    
    ' PROPOSALS
    Sql = _
        "SELECT " & _
            "GUILD_PROPOSAL.ID_GUILD, " & _
            "GUILD_PROPOSAL.ID_GUILD_PROPOSAL, " & _
            "GUILD_PROPOSAL.PROPOSAL_DETAIL, " & _
            "GUILD_PROPOSAL.RELATION, " & _
            "GUILD_INFO.NAME " & _
        "FROM " & _
            "GUILD_PROPOSAL, " & _
            "GUILD_INFO " & _
        "WHERE GUILD_PROPOSAL.ID_GUILD_PROPOSAL = GUILD_INFO.ID_GUILD " & _
        "ORDER BY " & _
            "ID_GUILD ASC "
    
    Set rs = ExecuteSql(Sql)
    
    While Not rs.EOF
    
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Guilds(GuildIndex).LoadingGuild = True
        Call Guilds(GuildIndex).SetProposal(CStr(rs.Fields("NAME")), _
            CInt(rs.Fields("RELATION")), _
            CInt(rs.Fields("ID_GUILD_PROPOSAL")), _
            CStr(rs.Fields("PROPOSAL_DETAIL")))
        Guilds(GuildIndex).LoadingGuild = False
        
        rs.MoveNext
    Wend
    
    ' GUILD_REQUEST
    Sql = _
        "SELECT " & _
            "GUILD_REQUEST.ID_GUILD, " & _
            "GUILD_REQUEST.ID_USER, " & _
            "GUILD_REQUEST.REQUEST_DETAIL, " & _
            "USER_INFO.NAME " & _
        "FROM " & _
            "GUILD_REQUEST, " & _
            "USER_INFO " & _
        "WHERE GUILD_REQUEST.ID_USER = USER_INFO.ID_USER " & _
        "ORDER BY " & _
            "GUILD_REQUEST.ID_GUILD ASC, " & _
            "GUILD_REQUEST.ID_REQUEST ASC "
    
    Set rs = ExecuteSql(Sql)
    
    While Not rs.EOF
    
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Call Guilds(GuildIndex).AddApplicantData(CLng(rs.Fields("ID_USER")), _
            CStr(rs.Fields("NAME")), CStr(rs.Fields("REQUEST_DETAIL")))
        
        Guilds(GuildIndex).Applications = Guilds(GuildIndex).Applications + 1
        
        rs.MoveNext
    Wend
    
    ' VOTATION
    Sql = _
        "SELECT " & _
            "GUILD_VOTATION.ID_GUILD, " & _
            "GUILD_VOTATION.ID_USER, " & _
            "GUILD_VOTATION.ID_VOTED_USER, " & _
            "USER_INFO.NAME " & _
        "FROM " & _
            "GUILD_VOTATION, " & _
            "USER_INFO " & _
        "WHERE GUILD_VOTATION.ID_VOTED_USER = USER_INFO.ID_USER " & _
        "ORDER BY " & _
            "GUILD_VOTATION.ID_GUILD ASC "
    
    Set rs = ExecuteSql(Sql)
    
    While Not rs.EOF
    
        GuildIndex = CInt(rs.Fields("ID_GUILD"))
        
        Guilds(GuildIndex).LoadingGuild = True
        Call Guilds(GuildIndex).AddVote("", _
            CStr(rs.Fields("NAME")), CLng(rs.Fields("ID_USER")), CStr(rs.Fields("ID_VOTED_USER")))
        Guilds(GuildIndex).LoadingGuild = True
        
        rs.MoveNext
    Wend
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error number " & Err.Number & ". " & Err.Description)

End Sub
#End If ' USE_DB

Private Sub LoadDefaultRelations()
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Loads guilds default relations
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Peace = 0
    ReDim DefaultRelation(1 To 6, 1 To 6) As RELACIONES_GUILD
    
    ' Default war
    DefaultRelation(ALINEACION_GUILD.LEGION, ALINEACION_GUILD.Armada) = RELACIONES_GUILD.GUERRA
    DefaultRelation(ALINEACION_GUILD.Armada, ALINEACION_GUILD.LEGION) = RELACIONES_GUILD.GUERRA
    
    DefaultRelation(ALINEACION_GUILD.ieCriminal, ALINEACION_GUILD.Armada) = RELACIONES_GUILD.GUERRA
    DefaultRelation(ALINEACION_GUILD.Armada, ALINEACION_GUILD.ieCriminal) = RELACIONES_GUILD.GUERRA
    
    DefaultRelation(ALINEACION_GUILD.LEGION, ALINEACION_GUILD.CIUDA) = RELACIONES_GUILD.GUERRA
    DefaultRelation(ALINEACION_GUILD.CIUDA, ALINEACION_GUILD.LEGION) = RELACIONES_GUILD.GUERRA
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadDefaultRelations de modGuilds.bas")
End Sub

Private Sub LoadAprovalPoints()
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Loads new members aproval points.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Define the first 50 levels (then applies a formula)
    ReDim AprovalPoints(1 To 50)
    
    Dim level As Long
    For level = 1 To 50
        AprovalPoints(level) = Int(level * 0.75)
    Next level
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadAprovalPoints de modGuilds.bas")
End Sub

Public Function String2Alineacion(ByRef sAlineacion As String) As ALINEACION_GUILD
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Select Case sAlineacion
        Case "Neutral"
            String2Alineacion = ALINEACION_GUILD.NEUTRO
        Case "Del Mal"
            String2Alineacion = ALINEACION_GUILD.LEGION
        Case "Real"
            String2Alineacion = ALINEACION_GUILD.Armada
        Case "Game Masters"
            String2Alineacion = ALINEACION_GUILD.MASTER
        Case "Legal"
            String2Alineacion = ALINEACION_GUILD.CIUDA
        Case "Criminal"
            String2Alineacion = ALINEACION_GUILD.ieCriminal
    End Select
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function String2Alineacion de modGuilds.bas")
End Function

Public Function Alineacion2String(ByVal Alineacion As ALINEACION_GUILD) As String
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Select Case Alineacion
        Case ALINEACION_GUILD.NEUTRO
            Alineacion2String = "Neutral"
        Case ALINEACION_GUILD.LEGION
            Alineacion2String = "Del Mal"
        Case ALINEACION_GUILD.Armada
            Alineacion2String = "Real"
        Case ALINEACION_GUILD.MASTER
            Alineacion2String = "Game Masters"
        Case ALINEACION_GUILD.CIUDA
            Alineacion2String = "Legal"
        Case ALINEACION_GUILD.ieCriminal
            Alineacion2String = "Criminal"
    End Select
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function Alineacion2String de modGuilds.bas")
End Function

Public Function String2Relacion(ByVal Relacion As String) As RELACIONES_GUILD
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Select Case UCase$(Trim$(Relacion))
    
        Case vbNullString, "P"
            String2Relacion = RELACIONES_GUILD.PAZ
        Case "G"
            String2Relacion = RELACIONES_GUILD.GUERRA
        Case "A"
            String2Relacion = RELACIONES_GUILD.ALIADOS
        Case Else
            String2Relacion = RELACIONES_GUILD.PAZ
    End Select
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function String2Relacion de modGuilds.bas")
End Function

Public Function Relacion2String(ByVal Relation As RELACIONES_GUILD) As String
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Select Case Relation
        Case RELACIONES_GUILD.ALIADOS
            Relacion2String = "A"
        Case RELACIONES_GUILD.GUERRA
            Relacion2String = "G"
        Case RELACIONES_GUILD.PAZ
            Relacion2String = "P"
    End Select
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function Relacion2String de modGuilds.bas")
End Function

Public Function FundateNewGuild(ByVal FounderIndex As Integer, ByRef Description As String, _
    ByRef GuildName As String, ByRef URL As String, ByRef codex() As String, _
    ByVal alignment As ALINEACION_GUILD, ByRef GuildSpecialName As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 05/08/2014
'13/11/2010 - ZaMa: Adapted to new clsGuildManager + Code Improvements.
'05/08/2014 - thesword: Delete user guild request after creating a guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Long
    Dim CodexIndex As Long
    Dim FounderName As String
    
    'FALTA_CLANES: Ver que hacer con esto GuildSpecialName
    
    ' Validate guild fundation
    If Not CanCreateGuild(FounderIndex, alignment) Then Exit Function

    ' Validate Guild Name
    If Not ValidGuildName(GuildName) Then
        Call WriteConsoleMsg(FounderIndex, "Nombre de clan inválido.", FontTypeNames.FONTTYPE_GUILD)
        Exit Function
    End If
    
    If ExistsGuildName(GuildName) Then
        Call WriteConsoleMsg(FounderIndex, "Ya existe un clan con ese nombre.", FontTypeNames.FONTTYPE_GUILD)
        Exit Function
    End If

    ' Initialize foundation
    If NroClanes < MAX_GUILDS Then
    
        ' Remove the items needed to create the guild
        Call QuitarObjetos(ConstantesItems.RequiredGuildItem, ConstantesItems.RequiredGuildItemCant, FounderIndex)
    
        NroClanes = NroClanes + 1
        GuildIndex = NroClanes
        FounderName = UCase$(UserList(FounderIndex).Name)
        ' Custom Constructor
        Set Guilds(NroClanes) = New clsGuildManager
        
        With Guilds(NroClanes)
            .CreatingGuild = True
            
            ' Create guild
            Call .CreateGuild(NroClanes, FounderName, GuildName, GuildSpecialName)
            
            ' Store general guild data
            .FoundationDate = CStr(Date)
            .Antifactions = 0
            
            .Description = Description
            .News = "Clan creado con alineación: " & Alineacion2String(alignment)
            
            'delete user guild requests
            Call RemoveApplicantFromEverywhere(FounderName)
            
            Call .SetLeader(FounderName, UserList(FounderIndex).ID)
            
            .URL = URL
            .alignment = alignment
            
            .level = 1
            .AprovalPoints = DEFAULT_APROVAL_POINTS
            
            ' TODO: Nightw - SRSLY? ARE WE GOING TO ISNERT GUILD+1 ROWS INTO THE DB???? NO WAY!
            ' Set initial Relations
            'Call SetInitialRelations(GuildIndex)
            
            UserList(FounderIndex).GuildIndex = NroClanes
            
            .SetGuildSize = Constantes.MinGuildMembers
#If USE_DB = 1 Then
            Call SaveGuildInfoDB(GuildIndex, UserList(FounderIndex).ID, Description, GuildName, _
                URL, alignment, .News, GuildSpecialName, 0, 1, DEFAULT_APROVAL_POINTS, Constantes.MinGuildMembers)
#End If

            ' Add and connect the founder to the guild
            Call .AddNewMember(FounderName)

            Call .AddOnlineMember(FounderIndex)
            
            For CodexIndex = 1 To UBound(codex()) + 1
                Call .SetCodex(CodexIndex, codex(CodexIndex - 1))
            Next CodexIndex
            
            .CreatingGuild = False
        End With
    Else
        Call WriteConsoleMsg(FounderIndex, "No hay más slots para fundar clanes. Consulte a un administrador.", FontTypeNames.FONTTYPE_GUILD)
        Exit Function
    End If
    
    ' Add new guild name to the current guild list.
    Call AddToGuildList(GuildSpecialName)
    
    FundateNewGuild = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function FundateNewGuild de modGuilds.bas")
End Function
Private Sub SetInitialRelations(ByVal GuildIndex As Integer)
'***************************************************
'Autor: ZaMa
'Last Modification: 18/03/2011
'Set initial Relations according to guils alignment
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim alignment As ALINEACION_GUILD
    alignment = Guilds(GuildIndex).alignment
    
    Dim Relation As Integer
    
    Dim index As Long
    With Guilds(GuildIndex)
        For index = 1 To NroClanes - 1
            Relation = DefaultRelation(alignment, Guilds(index).alignment)
            
            Call .SetRelacion(index, Relation, Guilds(index).Name, True)
            
            'Call Guilds(index).AddNewGuildRelation
            Call Guilds(index).SetRelacion(GuildIndex, Relation, Guilds(GuildIndex).Name, True)
        Next index
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetInitialRelations de modGuilds.bas")
End Sub

Public Function CanCreateGuild(ByVal FounderIndex As Integer, ByVal alignment As ALINEACION_GUILD) As Boolean
'***************************************************
'Autor: Unknown
'Last Modification: 27/11/2009
'Returns true if can Found a guild
'27/11/2009: ZaMa - Ahora valida si ya fundo clan o no.
'***************************************************
On Error GoTo ErrHandler
  
    
    With UserList(FounderIndex)
    
        If .GuildIndex > 0 Then
            Call WriteConsoleMsg(FounderIndex, "Ya perteneces a un clan, no puedes fundar otro.", FontTypeNames.FONTTYPE_GUILD)
            Exit Function
        End If
        
        If .Stats.ELV < 25 Then
            Call WriteConsoleMsg(FounderIndex, "Para fundar un clan debes ser nivel 25 o mayor.", FontTypeNames.FONTTYPE_GUILD)
            Exit Function
        End If
        
        Dim haveRequiredItem As Boolean
        Dim LoopI As Integer
        haveRequiredItem = False
        
        For LoopI = 1 To MAX_INVENTORY_SLOTS
            If .Invent.Object(LoopI).ObjIndex = ConstantesItems.RequiredGuildItem And .Invent.Object(LoopI).Amount >= ConstantesItems.RequiredGuildItemCant Then
               haveRequiredItem = True
            End If
        Next LoopI
        
        If Not haveRequiredItem Then
            Call WriteConsoleMsg(FounderIndex, "Para fundar un clan necesitas obtener " & ConstantesItems.RequiredGuildItemCant & " papiros de la Sabiduría.", FontTypeNames.FONTTYPE_GUILD)
            Exit Function
        End If
        
        Select Case alignment
            Case ALINEACION_GUILD.Armada
                If .Faccion.ArmadaReal <> 1 Then
                    Call WriteConsoleMsg(FounderIndex, "Para fundar un clan real debes ser miembro del ejército real.", FontTypeNames.FONTTYPE_GUILD)
                    Exit Function
                End If
                
            Case ALINEACION_GUILD.CIUDA
                If criminal(FounderIndex) Then
                    Call WriteConsoleMsg(FounderIndex, "Para fundar un clan de ciudadanos no debes ser criminal.", FontTypeNames.FONTTYPE_GUILD)
                    Exit Function
                End If
                
            Case ALINEACION_GUILD.ieCriminal
                If Not criminal(FounderIndex) Then
                    Call WriteConsoleMsg(FounderIndex, "Para fundar un clan de criminales no debes ser ciudadano.", FontTypeNames.FONTTYPE_GUILD)
                    Exit Function
                End If
                
            Case ALINEACION_GUILD.LEGION
                If .Faccion.FuerzasCaos <> 1 Then
                    Call WriteConsoleMsg(FounderIndex, "Para fundar un clan del mal debes pertenecer a la legión oscura.", FontTypeNames.FONTTYPE_GUILD)
                    Exit Function
                End If
                
            Case ALINEACION_GUILD.MASTER
                If .flags.Privilegios And (PlayerType.User Or PlayerType.Consejero Or PlayerType.SemiDios) Then
                    Call WriteConsoleMsg(FounderIndex, "Para fundar un clan sin alineación debes ser un dios.", FontTypeNames.FONTTYPE_GUILD)
                    Exit Function
                End If
                
            Case ALINEACION_GUILD.NEUTRO
                If .Faccion.ArmadaReal <> 0 Or .Faccion.FuerzasCaos <> 0 Then
                    Call WriteConsoleMsg(FounderIndex, "Para fundar un clan neutro no debes pertenecer a ninguna facción.", FontTypeNames.FONTTYPE_GUILD)
                    Exit Function
                End If
                
        End Select
    
    End With
    
    CanCreateGuild = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanCreateGuild de modGuilds.bas")
End Function

Private Function ValidGuildName(ByVal GuildName As String) As Boolean
'***************************************************
'Author: Unknown & ZaMa
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim AsciiChar As Byte
    Dim index As Long
    
    If GuildName = vbNullString Then Exit Function
    
    GuildName = LCase$(GuildName)
    
    For index = 1 To Len(GuildName)
    
        AsciiChar = Asc(mid$(GuildName, index, 1))
    
        ' Invalid?
        If (AsciiChar < 97 Or AsciiChar > 122) And (AsciiChar <> 255) And (AsciiChar <> 32) Then
            Exit Function
        End If
        
    Next index
    
    ValidGuildName = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ValidGuildName de modGuilds.bas")
End Function

Private Function ExistsGuildName(ByVal GuildName As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/11/2010
'Returns True if guild's name is in use.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Long

    GuildName = UCase$(GuildName)

    For GuildIndex = 1 To NroClanes
        
        If (UCase$(Guilds(GuildIndex).Name) = GuildName) Then
            ExistsGuildName = True
            Exit Function
        End If
    
    Next GuildIndex

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ExistsGuildName de modGuilds.bas")
End Function

Public Sub ReplaceInvalidChars(ByRef Text As String)
'***************************************************
'Author: Unknown
'Last Modification: 14/11/2010
'Removes invalid chars from a given string.
'***************************************************
On Error GoTo ErrHandler
  
    If InStrB(Text, Chr$(13)) <> 0 Then Text = Replace(Text, Chr$(13), vbNullString)
    If InStrB(Text, Chr$(10)) <> 0 Then Text = Replace(Text, Chr$(10), vbNullString)
    If InStrB(Text, "¬") <> 0 Then Text = Replace(Text, "¬", vbNullString)  'morgo usaba esto como "separador"
     
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub ReplaceInvalidChars de modGuilds.bas")
End Sub

Public Function ValidGuild(ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns true if it's a valid guild index.
'***************************************************
On Error GoTo ErrHandler
  
    ValidGuild = (GuildIndex > 0 And GuildIndex <= NroClanes)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ValidGuild de modGuilds.bas")
End Function

Public Function IsLeader(ByVal UserIndex As Integer, ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns true if it's the guild's leader.
'***************************************************
On Error GoTo ErrHandler
  
    IsLeader = (UCase$(Guilds(GuildIndex).leader) = UCase$(UserList(UserIndex).Name))
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsLeader de modGuilds.bas")
End Function

Public Function IsLeaderName(ByRef UserName As String, ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 14/03/2011
'Returns true if it's the guild's leader's name.
'***************************************************
On Error GoTo ErrHandler
  
    IsLeaderName = (UCase$(Guilds(GuildIndex).leader) = UCase$(UserName))
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsLeaderName de modGuilds.bas")
End Function

Public Function UserHasFoundedAlready(ByVal userID As Long) As Boolean
'***************************************************
'Author: Nightw
'Last Modification: 16/05/2015
'Returns true if the user has been a founder already
'***************************************************
On Error GoTo ErrHandler
  
     Dim rsQuery As Recordset
    
    Set rsQuery = ExecuteSql("SELECT 1 FROM GUILD_INFO  WHERE FOUNDER_ID = " & str(userID))
    
    UserHasFoundedAlready = Not rsQuery.EOF

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function UserHasFoundedAlready de modGuilds.bas")
End Function

Public Function IsFounderName(ByRef UserName As String, ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 07/01/2015 (D'Artagnan)
'Returns true if it's the guild's founder's name.
'07/01/2015: D'Artagnan - Use users IDs instead of names.
'***************************************************
On Error GoTo ErrHandler
  
    Dim rsQuery As Recordset
    
    Set rsQuery = ExecuteSql("SELECT FOUNDER_ID FROM GUILD_INFO WHERE ID_GUILD=" & str(GuildIndex))
    
    If Not rsQuery.EOF Then
        IsFounderName = (CInt(rsQuery.Fields(0)) = GetUserID(UserName))
    Else
        Call LogError("IsFounderName(): FOUNDER_ID not found. UserName: " & UserName & ". GuildIndex: " & _
                      str(GuildIndex) & ".")
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsFounderName de modGuilds.bas")
End Function

Public Sub PrepareGuildList()
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Makes a string with guild's names, separated by SEPARATOR.
'Avoids having to prepare it every time someone ask for it.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Long
    
    ' Clear string
    GuildNameList = vbNullString
    
    ' Prepare guild name's list
    For GuildIndex = 1 To NroClanes
         GuildNameList = GuildNameList & Guilds(GuildIndex).SpecialName & SEPARATOR
    Next GuildIndex
    
    If Len(GuildNameList) Then _
        GuildNameList = Left$(GuildNameList, Len(GuildNameList) - 1)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub PrepareGuildList de modGuilds.bas")
End Sub

Public Function PreviousGuildPetition(ByVal nUserIndex As Integer, ByVal nGuildID As Integer) As Boolean
'***************************************************
'Author: D'Artagnan
'Last Modification: 28/11/2014
'Return True if there's a pending petition related with
'the specified guild. False otherwise.
'***************************************************
On Error GoTo ErrHandler
  
    Dim asCurrentPetitions() As String
    Dim sGuildName As String
    Dim I As Long
    
    asCurrentPetitions = Split(GetCurrentPetitionsListDB(UserList(nUserIndex).ID), ", ")
    sGuildName = GuildName(nGuildID)
    
    For I = 0 To UBound(asCurrentPetitions)
        If sGuildName = asCurrentPetitions(I) Then
            PreviousGuildPetition = True
            Exit Function
        End If
    Next I
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function PreviousGuildPetition de modGuilds.bas")
End Function


Public Sub AddToGuildList(ByRef GuildName As String)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Adds a guild to the current guild list.
'***************************************************
On Error GoTo ErrHandler
  
    If LenB(GuildNameList) <> 0 Then GuildNameList = GuildNameList & SEPARATOR
    GuildNameList = GuildNameList & GuildName
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddToGuildList de modGuilds.bas")
End Sub

Public Sub UpdateWebSite(ByVal UserIndex As Integer, ByRef Web As String)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Updates the guild url website of the given guild.
'***************************************************
On Error GoTo ErrHandler
  

    ' Valid guild?
    Dim GuildIndex As Integer
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then Exit Sub
    
    ' Only leader can change url
    If Not IsLeader(UserIndex, GuildIndex) Then Exit Sub
    
    ' Update Url
    Guilds(GuildIndex).URL = Web
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateWebSite de modGuilds.bas")
End Sub

Public Sub UpdateCodexAndDesc(ByVal UserIndex As Integer, ByRef Description As String, ByRef codex() As String, _
    ByVal GuildIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Updates guild's codex and description.
'***************************************************
On Error GoTo ErrHandler
  

    Dim CodexIndex As Long
    
    ' Valid Guild?
    If Not ValidGuild(GuildIndex) Then Exit Sub
    
    ' Only leader can change this
    If Not IsLeader(UserIndex, GuildIndex) Then Exit Sub
    
    With Guilds(GuildIndex)
        .Description = Description
        
        For CodexIndex = 0 To UBound(codex())
            Call .SetCodex(CodexIndex + 1, codex(CodexIndex))
        Next CodexIndex
        
        For CodexIndex = CodexIndex To CANTIDADMAXIMACODEX - 1
            Call .SetCodex(CodexIndex + 1, vbNullString)
        Next CodexIndex
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateCodexAndDesc de modGuilds.bas")
End Sub

Public Sub UpdateGuildNews(ByVal UserIndex As Integer, ByRef News As String)
'***************************************************
'Author: Unknown & ZaMa
'Last Modification: 14/11/2010
'21/02/2010: ZaMa - Ahora le avisa a los miembros que cambio el guildnews.
'***************************************************
On Error GoTo ErrHandler
  

    ' Valid Guild?
    Dim GuildIndex As Integer
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then Exit Sub
    
    ' Only leader can change this
    If Not IsLeader(UserIndex, GuildIndex) Then Exit Sub
    
    ' Update GuildNews
    Guilds(GuildIndex).News = News
    
    ' Send message to guild members
    Call SendData(SendTarget.ToDiosesYclan, GuildIndex, _
        PrepareMessageGuildChat(UserList(UserIndex).Name & " ha actualizado las noticias del clan!"))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub UpdateGuildNews de modGuilds.bas")
End Sub

Public Sub SendGuildNews(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Sends guild news to member.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim GuildCounter As Long
    
    ' Valid guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then Exit Sub

    Dim AlliesList As String
    Dim EnemiesList As String
    
    Dim Relation As RELACIONES_GUILD
    
    With Guilds(GuildIndex)
    
#If USE_DB = 1 Then
        EnemiesList = .GetWarGuildListString
        AlliesList = .GetAllyGuildListString
#Else
        ' Get number of enemies
        If .Enemies <> 0 Then
            ReDim Enemies(1 To .Enemies) As String
        Else
            ReDim Enemies(0)
        End If
        
        ' Get number of allies
        If .Allies <> 0 Then
            ReDim Allies(1 To .Allies) As String
        Else
            ReDim Allies(0)
        End If
        
        ' Search for guild's relations
        For GuildCounter = 1 To NroClanes
        
            Relation = .GetRelation(GuildCounter)
        
            If Relation = RELACIONES_GUILD.GUERRA Then
                EnemiesList = EnemiesList & Guilds(GuildCounter).SpecialName & SEPARATOR
                
            ElseIf Relation = RELACIONES_GUILD.ALIADOS Then
                AlliesList = AlliesList & Guilds(GuildCounter).SpecialName & SEPARATOR
            End If
            
            If Len(AlliesList) Then AlliesList = Left$(AlliesList, Len(AlliesList) - 1)
            If Len(EnemiesList) Then EnemiesList = Left$(EnemiesList, Len(EnemiesList) - 1)
            
        Next GuildCounter
#End If

        Call WriteGuildNews(UserIndex, .News, EnemiesList, AlliesList)
    
        If .ElectionsOpened Then
            Call WriteConsoleMsg(UserIndex, "Hoy es la votación para elegir un nuevo líder para el clan.", FontTypeNames.FONTTYPE_GUILD)
            Call WriteConsoleMsg(UserIndex, "La elección durará 24 horas, se puede votar a cualquier miembro del clan.", FontTypeNames.FONTTYPE_GUILD)
            Call WriteConsoleMsg(UserIndex, "Para votar escribe /VOTO NICKNAME.", FontTypeNames.FONTTYPE_GUILD)
            Call WriteConsoleMsg(UserIndex, "Sólo se computará un voto por miembro. Tu voto no puede ser cambiado.", FontTypeNames.FONTTYPE_GUILD)
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SendGuildNews de modGuilds.bas")
End Sub

Public Function GetOnlineMembers(ByVal UserIndex As Integer, ByVal GuildIndex As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Returns the list of online members. Don't send admins names to lower rank admins or users.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Privileges As PlayerType

    ' Valid guild?
    If Not ValidGuild(GuildIndex) Then Exit Function

    Privileges = PlayerType.User Or PlayerType.Consejero Or PlayerType.SemiDios
    
    ' Solo dioses pueden ver otros dioses online
    If UserList(UserIndex).flags.Privilegios And (PlayerType.Dios Or PlayerType.Admin) Then
        Privileges = Privileges Or PlayerType.Dios Or PlayerType.Admin
    End If
    
    GetOnlineMembers = Guilds(GuildIndex).GetOnlineMemberListString(UserIndex, Privileges)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetOnlineMembers de modGuilds.bas")
End Function

Public Sub CheckGuildsElections()
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'***************************************************

On Error GoTo ErrHandler

    Dim GuildIndex As Long

    Call SendData(SendTarget.ToAll, 0, _
        PrepareMessageConsoleMsg("Servidor> Revisando elecciones", FontTypeNames.FONTTYPE_SERVER))
    
    For GuildIndex = 1 To NroClanes
        
        If Not Guilds(GuildIndex) Is Nothing Then
        
            With Guilds(GuildIndex)
                ' Anybody won?
                If .CheckElections Then
                
                    Call SendData(SendTarget.ToAll, 0, _
                        PrepareMessageConsoleMsg("Servidor> " & .leader & _
                        " es el nuevo líder de " & .SpecialName & ".", FontTypeNames.FONTTYPE_SERVER))
                End If
            End With
            
        End If
        
NextGuild:
    Next GuildIndex
    
    Call SendData(SendTarget.ToAll, 0, _
        PrepareMessageConsoleMsg("Servidor> Elecciones revisadas.", FontTypeNames.FONTTYPE_SERVER))
    
    Exit Sub

ErrHandler:
    Call LogError("CheckGuildsElections: " & Err.Number & " - " & Err.Description)
    Resume NextGuild
End Sub

Public Sub SendGuildLeaderInfo(ByVal UserIndex As Integer)
'***************************************************
'Autor: Mariano Barrou (El Oso)
'Last Modification: 12/03/2011
'Las Modified By: ZaMa
'12/03/2011: ZaMa - Optimizations.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim MemberList As String
    Dim ApplicantsList As String

    With UserList(UserIndex)
    
        GuildIndex = .GuildIndex
        
        ' If has no guild
        If Not ValidGuild(GuildIndex) Then
            'Send the guild list instead
            Call WriteGuildList(UserIndex)
            Exit Sub
        End If
        
        MemberList = Guilds(GuildIndex).GetMemberListString()
        
        If Not IsLeader(UserIndex, GuildIndex) Then
            'Send the guild list instead
            Call WriteGuildMemberInfo(UserIndex, MemberList)
            Exit Sub
        End If
        
        ApplicantsList = Guilds(GuildIndex).GetApplicantsListString
        
        Call WriteGuildLeaderInfo(UserIndex, MemberList, Guilds(GuildIndex).News, ApplicantsList)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SendGuildLeaderInfo de modGuilds.bas")
End Sub

Public Function GuildAlignmentString(ByVal GuildIndex As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the guild's string alignment
'***************************************************
On Error GoTo ErrHandler
  
    GuildAlignmentString = Alineacion2String(Guilds(GuildIndex).alignment)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GuildAlignmentString de modGuilds.bas")
End Function

Public Function GuildIndexByName(ByVal GuildName As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the the guild's index by guildname
'***************************************************
On Error GoTo ErrHandler
  
    GuildName = UCase(GuildName)
    
    Dim I As Integer
    For I = 1 To modGuilds.NroClanes
        If UCase(modGuilds.Guilds(I).Name) = GuildName Then
            GuildIndexByName = I
            Exit Function
        End If
    Next I

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GuildIndexByName de modGuilds.bas")
End Function

Public Function GuildName(ByVal GuildIndex As Integer) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the guild's name.
'***************************************************
On Error GoTo ErrHandler
  
    GuildName = Guilds(GuildIndex).Name
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GuildName de modGuilds.bas")
End Function

Public Sub SendToDiosesYclan(ByVal GuildIndex As Integer, ByRef sndData As String)
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Sends given data to all online members and admins of the given guild.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Send to members
    Call SendToGuildMembers(GuildIndex, sndData)
    ' Send to admins
    Call SendToOnlineAdmins(GuildIndex, sndData)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SendToDiosesYclan de modGuilds.bas")
End Sub

Public Sub SendToGuildMembers(ByVal GuildIndex As Integer, ByRef sndData As String)
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Sends given data to all online members of the given guild.
'***************************************************
On Error GoTo ErrHandler

    Dim OnlineMembers() As Integer
    Dim NumOnlineMembers As Integer
    
    NumOnlineMembers = Guilds(GuildIndex).GetOnlineMemberIndexList(OnlineMembers)
    
    Dim index As Long
    Dim UserIndex As Integer
    
    For index = 1 To NumOnlineMembers
        UserIndex = OnlineMembers(index)
        
        If (UserList(UserIndex).ConnID <> -1) Then
            Call EnviarDatosASlot(UserIndex, sndData)
        End If
    Next index
        
    Exit Sub
    
ErrHandler:
End Sub

Private Sub SendToOnlineAdmins(ByVal GuildIndex As Integer, ByRef sndData As String)
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Sends given data to all online members of the given guild.
'***************************************************
On Error GoTo ErrHandler

    Dim OnlineAdmins() As Integer
    Dim NumOnlineAdmins As Integer
    
    NumOnlineAdmins = Guilds(GuildIndex).GetOnlineAdminIndexList(OnlineAdmins)
    
    Dim index As Long
    Dim UserIndex As Integer
    
    For index = 1 To NumOnlineAdmins
        UserIndex = OnlineAdmins(index)
        
        If (UserList(UserIndex).ConnID <> -1) Then
            Call EnviarDatosASlot(UserIndex, sndData)
        End If
    Next index
    
    Exit Sub
    
ErrHandler:
End Sub

Public Function GetGuildIndex(ByRef GuildName As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns the guild index of the given guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Long

    GuildName = Trim$(UCase$(complexNameToSimple(GuildName, True)))
    For GuildIndex = 1 To NroClanes
        If UCase$(Guilds(GuildIndex).Name) = GuildName Then
            GetGuildIndex = GuildIndex
            Exit Function
        End If
    Next GuildIndex

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetGuildIndex de modGuilds.bas")
End Function

Public Function AcceptAllianceProposal(ByVal UserIndex As Integer, _
    ByRef ProposalGuildName As String, ByRef refError As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'User's guild accept an alliance proposal from an enemy guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim ProposalGuildIndex As Integer

    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Guild leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Valid proposal guild name?
    If Trim$(ProposalGuildName) = vbNullString Then
        refError = "No has seleccionado ningún clan."
        Exit Function
    End If

    ' Valid proposal guild?
    ProposalGuildIndex = GetGuildIndex(ProposalGuildName)
    If Not ValidGuild(ProposalGuildIndex) Then
        Call LogError("AcceptAllianceProposal: " & GuildIndex & " acepta de " & ProposalGuildName)
        refError = "Inconsistencia en el sistema de clanes. Avise a un administrador (Índice fuera de rango)."
        Exit Function
    End If

    ' Are they in war?
    If Guilds(GuildIndex).GetRelation(ProposalGuildIndex) <> RELACIONES_GUILD.PAZ Then
        refError = "No estás en paz con el clan, solo puedes aceptar propuesas de alianzas con alguien que estes en paz."
        Exit Function
    End If
    
    ' Is there any peace proposal pending?
    If Not Guilds(GuildIndex).HasProposal(ProposalGuildIndex, RELACIONES_GUILD.ALIADOS) Then
        refError = "No hay ninguna propuesta de alianza para aceptar."
        Exit Function
    End If
    
    ' Member status permits peace?
    If Not CanMakePeace(ProposalGuildIndex, GuildIndex) Then
        refError = "No puedes aliarte con ese clan."
        Exit Function
    End If
    
    ' Remove proposals
    Call Guilds(GuildIndex).RemoveProposal(ProposalGuildIndex)
    Call Guilds(ProposalGuildIndex).RemoveProposal(GuildIndex)
    ' Modify guild's relation
    Call Guilds(GuildIndex).SetRelacion(ProposalGuildIndex, RELACIONES_GUILD.ALIADOS, Guilds(ProposalGuildIndex).Name, False)
    Call Guilds(ProposalGuildIndex).SetRelacion(GuildIndex, RELACIONES_GUILD.ALIADOS, Guilds(GuildIndex).Name, False)
    
    AcceptAllianceProposal = ProposalGuildIndex
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AcceptAllianceProposal de modGuilds.bas")
End Function

Public Function AcceptPeaceProposal(ByVal UserIndex As Integer, _
    ByRef ProposalGuildName As String, ByRef refError As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'User's guild accept a peace proposal from an enemy guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim ProposalGuildIndex As Integer

    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Guild leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Valid proposal guild name?
    If Trim$(ProposalGuildName) = vbNullString Then
        refError = "No has seleccionado ningún clan."
        Exit Function
    End If

    ' Valid proposal guild?
    ProposalGuildIndex = GetGuildIndex(ProposalGuildName)
    If Not ValidGuild(ProposalGuildIndex) Then
        Call LogError("AcceptPeaceProposal: " & GuildIndex & " acepta de " & ProposalGuildName)
        refError = "Inconsistencia en el sistema de clanes. Avise a un administrador (Índice fuera de rango)."
        Exit Function
    End If

    ' Are they in war?
    If Guilds(GuildIndex).GetRelation(ProposalGuildIndex) <> RELACIONES_GUILD.GUERRA Then
        refError = "No estás en guerra con ese clan."
        Exit Function
    End If
    
    ' Is there any peace proposal pending?
    If Not Guilds(GuildIndex).HasProposal(ProposalGuildIndex, RELACIONES_GUILD.PAZ) Then
        refError = "No hay ninguna propuesta de paz para aceptar."
        Exit Function
    End If
    
    ' Member status permits peace?
    If Not CanMakePeace(ProposalGuildIndex, GuildIndex) Then
        refError = "No puedes estar en paz con ese clan."
        Exit Function
    End If
    
    ' Remove proposals
    Call Guilds(GuildIndex).RemoveProposal(ProposalGuildIndex)
    Call Guilds(ProposalGuildIndex).RemoveProposal(GuildIndex)
    ' Modify guild's relation
    Call Guilds(GuildIndex).SetRelacion(ProposalGuildIndex, RELACIONES_GUILD.PAZ, Guilds(ProposalGuildIndex).Name, False)
    Call Guilds(ProposalGuildIndex).SetRelacion(GuildIndex, RELACIONES_GUILD.PAZ, Guilds(GuildIndex).Name, False)
    
    AcceptPeaceProposal = ProposalGuildIndex
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AcceptPeaceProposal de modGuilds.bas")
End Function

Public Function DeclareWar(ByVal UserIndex As Integer, _
    ByRef OtherGuildName As String, ByRef refError As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'User's guild accept a peace proposal from an enemy guild.
'***************************************************
On Error GoTo Err:

    ' TODO: Nightw - FIX GUILD RELATIONS
    Exit Function
    Dim GuildIndex As Integer
    Dim OtherGuildIndex As Integer

    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Guild leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Valid proposal guild name?
    If Trim$(OtherGuildName) = vbNullString Then
        refError = "No has seleccionado ningún clan."
        Exit Function
    End If

    ' Valid proposal guild?
    OtherGuildIndex = GetGuildIndex(OtherGuildName)
    If Not ValidGuild(OtherGuildIndex) Then
        Call LogError("DeclareWar: " & GuildIndex & " provoca guerra con " & OtherGuildName)
        refError = "Inconsistencia en el sistema de clanes. Avise a un administrador (Índice fuera de rango)."
        Exit Function
    End If

    ' Same guild?
    If GuildIndex = OtherGuildIndex Then
        refError = "No puedes declarar la guerra a tu mismo clan."
        Exit Function
    End If

    ' Are they in war?
    If Guilds(GuildIndex).GetRelation(OtherGuildIndex) = RELACIONES_GUILD.GUERRA Then
        refError = "Tu clan ya está en guerra con " & OtherGuildName & "."
        Exit Function
    End If
    
    ' Alignment permits declare war?
    If Not CanDeclareWar(GuildIndex, OtherGuildIndex) Then
        refError = "La alineación de tu clan no permite estar en guerra con " & OtherGuildName & "."
        Exit Function
    End If
    
    ' Remove proposals
    Call Guilds(GuildIndex).RemoveProposal(OtherGuildIndex)
    Call Guilds(OtherGuildIndex).RemoveProposal(GuildIndex)
    ' Modify guild's relation
    Call Guilds(GuildIndex).SetRelacion(OtherGuildIndex, RELACIONES_GUILD.GUERRA, Guilds(OtherGuildIndex).Name, False)
    Call Guilds(OtherGuildIndex).SetRelacion(GuildIndex, RELACIONES_GUILD.GUERRA, Guilds(GuildIndex).Name, False)
    
    DeclareWar = OtherGuildIndex
    
    Exit Function
    
Err:
    Call LogError(Err.Description)
End Function

Public Function RejectAllianceProposal(ByVal UserIndex As Integer, _
    ByRef ProposalGuildName As String, ByRef refError As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'User's guild rejects an alliance proposal from other guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim ProposalGuildIndex As Integer

    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Guild leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Valid proposal guild name?
    If Trim$(ProposalGuildName) = vbNullString Then
        refError = "No has seleccionado ningún clan."
        Exit Function
    End If

    ' Valid proposal guild?
    ProposalGuildIndex = GetGuildIndex(ProposalGuildName)
    If Not ValidGuild(ProposalGuildIndex) Then
        Call LogError("RejectAllianceProposal: " & GuildIndex & " rechaza de " & ProposalGuildName)
        refError = "Inconsistencia en el sistema de clanes. Avise a un administrador (Índice fuera de rango)."
        Exit Function
    End If
    
    ' Is there any alliance proposal pending?
    If Not Guilds(GuildIndex).HasProposal(ProposalGuildIndex, RELACIONES_GUILD.ALIADOS) Then
        refError = "No hay ninguna propuesta de alianza para rechazar."
        Exit Function
    End If

    ' Remove proposal
    Call Guilds(GuildIndex).RemoveProposal(ProposalGuildIndex)
    
    ' Update Proposal Guild news
    Guilds(ProposalGuildIndex).News = Guilds(GuildIndex).SpecialName & _
        " ha rechazado nuestra propuesta de alianza. " & Guilds(ProposalGuildIndex).News
    
    RejectAllianceProposal = ProposalGuildIndex

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function RejectAllianceProposal de modGuilds.bas")
End Function

Public Function RejectPeaceProposal(ByVal UserIndex As Integer, _
    ByRef ProposalGuildName As String, ByRef refError As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'User's guild rejects a peace proposal from other guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim ProposalGuildIndex As Integer

    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Guild leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Valid proposal guild name?
    If Trim$(ProposalGuildName) = vbNullString Then
        refError = "No has seleccionado ningún clan."
        Exit Function
    End If

    ' Valid proposal guild?
    ProposalGuildIndex = GetGuildIndex(ProposalGuildName)
    If Not ValidGuild(ProposalGuildIndex) Then
        Call LogError("RejectPeaceProposal: " & GuildIndex & " rechaza de " & ProposalGuildName)
        refError = "Inconsistencia en el sistema de clanes. Avise a un administrador (Índice fuera de rango)."
        Exit Function
    End If
    
    ' Is there any alliance peace pending?
    If Not Guilds(GuildIndex).HasProposal(ProposalGuildIndex, RELACIONES_GUILD.PAZ) Then
        refError = "No hay ninguna propuesta de paz para rechazar."
        Exit Function
    End If

    ' Remove proposal
    Call Guilds(GuildIndex).RemoveProposal(ProposalGuildIndex)
    
    ' Update Proposal Guild news
    Guilds(ProposalGuildIndex).News = Guilds(GuildIndex).SpecialName & _
        " ha rechazado nuestra propuesta de paz. & Guilds(ProposalGuildIndex).News"
    
    RejectPeaceProposal = ProposalGuildIndex

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function RejectPeaceProposal de modGuilds.bas")
End Function

Public Function MakeGuildProposal(ByVal UserIndex As Integer, ByRef OtherGuildName As String, _
    ByVal ProposalType As RELACIONES_GUILD, ByRef Detail As String, ByRef refError As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Makes a proposal to other guild.
'***************************************************
On Error GoTo ErrHandler
  
    
    Exit Function
    'TODO: Nightw - FIX RELATIONS
    
    Dim OtherGuildIndex As Integer
    Dim GuildIndex As Integer
    
    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Is leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Same guild?
    OtherGuildIndex = GetGuildIndex(OtherGuildName)
    If OtherGuildIndex = GuildIndex Then
        refError = "No puedes declarar relaciones con tu propio clan."
        Exit Function
    End If
    
    ' Valid other guild?
    If Not ValidGuild(OtherGuildIndex) Then
        refError = "El sistema de clanes esta inconsistente, el otro clan no existe."
        Exit Function
    End If
    
    ' Already has a proposal of that type?
    If Guilds(OtherGuildIndex).HasProposal(GuildIndex, ProposalType) Then
        refError = "Ya hay propuesta de " & Relacion2String(ProposalType) & " con " & OtherGuildName
        Exit Function
    End If
    
    ' Valid proposal type according to current relation?
    If ProposalType = RELACIONES_GUILD.PAZ Then
        
        ' Alignment permits propose peace?
        If Not CanMakePeace(GuildIndex, OtherGuildIndex) Then
            refError = "No puedes solicitar paz con un clan con alineación opuesta."
            Exit Function
        End If
    
        If Guilds(GuildIndex).GetRelation(OtherGuildIndex) <> RELACIONES_GUILD.GUERRA Then
            refError = "No estás en guerra con " & OtherGuildName
            Exit Function
        End If
        
    ElseIf ProposalType = RELACIONES_GUILD.GUERRA Then
        ' No war proposals are made yet
        
    ElseIf ProposalType = RELACIONES_GUILD.ALIADOS Then
        
        ' Alignment permits propose alliance?
        If Not CanMakeAlliance(GuildIndex, OtherGuildIndex) Then
            refError = "No puedes solicitar alianza con un clan con alineación opuesta."
            Exit Function
        End If
        
        If Guilds(GuildIndex).GetRelation(OtherGuildIndex) <> RELACIONES_GUILD.PAZ Then
            refError = "Para solicitar alianza no debes estar ni aliado ni en guerra con " & OtherGuildName
            Exit Function
        End If
    End If
    
    Call Guilds(OtherGuildIndex).SetProposal(Guilds(GuildIndex).Name, ProposalType, GuildIndex, Detail)
    
    MakeGuildProposal = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function MakeGuildProposal de modGuilds.bas")
End Function

Public Function GetProposalDetail(ByVal UserIndex As Integer, ByRef OtherGuildName As String, _
    ByVal ProposalType As RELACIONES_GUILD, ByRef refError As String) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns proposal details.
'***************************************************
On Error GoTo ErrHandler
  

    Dim OtherGuildIndex As Integer
    Dim GuildIndex As Integer
    
    refError = vbNullString
    
    ' Has a guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Is leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Porposal exists?
    OtherGuildIndex = GetGuildIndex(OtherGuildName)
    If Not Guilds(GuildIndex).HasProposal(OtherGuildIndex, ProposalType) Then
        refError = "No existe la propuesta solicitada."
        Exit Function
    End If
    
    GetProposalDetail = Guilds(GuildIndex).GetProposal(OtherGuildIndex, ProposalType)
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetProposalDetail de modGuilds.bas")
End Function

Public Function GetApplicantDetail(ByVal UserIndex As Integer, ByRef Name As String, _
    ByRef refError As String) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns Applicant details.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim ApplicantIndex As Integer

    ' Has a guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Is leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ApplicantIndex = Guilds(GuildIndex).GetApplicantIndex(Name)
    If ApplicantIndex > 0 Then
        GetApplicantDetail = Guilds(GuildIndex).GetApplicantRequest(ApplicantIndex)
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetApplicantDetail de modGuilds.bas")
End Function

Public Function GetApplicantRejectDetail(ByRef ApplicantName As String) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns Applicant Reject Detail.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Remove invalid chars
    If InStrB(ApplicantName, "\") <> 0 Then ApplicantName = Replace(ApplicantName, "\", "")
    If InStrB(ApplicantName, "/") <> 0 Then ApplicantName = Replace(ApplicantName, "/", "")
    If InStrB(ApplicantName, ".") <> 0 Then ApplicantName = Replace(ApplicantName, ".", "")

    ' Get detail and clear it from char
    GetApplicantRejectDetail = GetVar(CharPath & ApplicantName & ".chr", "GUILD", "MotivoRechazo")

    Call WriteVar(CharPath & ApplicantName & ".chr", "GUILD", "MotivoRechazo", vbNullString)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetApplicantRejectDetail de modGuilds.bas")
End Function

Public Function GetProposalsList(ByVal UserIndex As Integer, ByVal ProposalType As RELACIONES_GUILD) As String
'***************************************************
'Author: ZaMa
'Last Modification: 12/03/2011
'Returns Proposals List.
'***************************************************
On Error GoTo ErrHandler
  


    Dim GuildIndex  As Integer
    Dim index As Long
    Dim GuildList() As Integer
    Dim NumProposals As Integer
    Dim Proposals As String
    
    GuildIndex = UserList(UserIndex).GuildIndex
    
    If Not ValidGuild(GuildIndex) Then Exit Function
    
#If USE_DB = 1 Then
    GetProposalsList = Guilds(GuildIndex).GetProposalListString(ProposalType)
#Else
    NumProposals = Guilds(GuildIndex).GetProposalGuildList(GuildList, ProposalType)
    
    For index = 1 To NumProposals
        Proposals = Proposals & Guilds(GuildList(index)).SpecialName & SEPARATOR
    Next index
    
    If Len(Proposals) > 0 Then
        Proposals = Left$(Proposals, Len(Proposals) - 1)
    End If
    
    GetProposalsList = Proposals
#End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetProposalsList de modGuilds.bas")
End Function

Public Function AcceptApplicant(ByVal UserIndex As Integer, ByRef ApplicantName As String, _
    ByRef refError As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 03/08/2014
'Accepts or rejects a new applicant.
'03/08/2014 thesword: delete user guild requests when accepted in a guild
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim NumApplicant As Integer
    Dim ApplicantIndex As Integer
    
    ' Has a guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No eres miembro de ningún clan."
        Exit Function
    End If
    
    ' Is leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    'Check if there's more than 10 members.
    If Guilds(GuildIndex).GetTotalMembers() >= Guilds(GuildIndex).GetGuildSize Then
        refError = "Tu clan no puede aceptar más miembros."
        Exit Function
    End If
        
    '' Can accept anymore?
    'If Not Guilds(GuildIndex).AllowNewMembers Then
    '    refError = "No puedes aceptar mas miembros. Intenta incrementar el nivel del clan."
    '    Exit Function
    'End If
    
    ' Is applicant?
    NumApplicant = Guilds(GuildIndex).GetApplicantIndex(ApplicantName)
    If NumApplicant = 0 Then
        refError = "El usuario no es aspirante al clan."
        Exit Function
    End If
    
    Dim UserLevel As Byte
    
    ' Online?
    ApplicantIndex = NameIndex(ApplicantName)
    If ApplicantIndex > 0 Then
        ' Pj Online
        If Not CanStayInGuild(ApplicantIndex, GuildIndex) Then
        
            refError = ApplicantName & " no puede entrar a un clan de alineación " & _
                Alineacion2String(Guilds(GuildIndex).alignment)
            Call Guilds(GuildIndex).RemoveApplicant(ApplicantName, NumApplicant)
            
            Exit Function
            
        ElseIf Not UserList(ApplicantIndex).GuildIndex = 0 Then
            refError = ApplicantName & " ya es parte de otro clan."
            Call Guilds(GuildIndex).RemoveApplicant(ApplicantName, NumApplicant)
            
            Exit Function
        End If
        
        UserLevel = UserList(ApplicantIndex).Stats.ELV
    Else
        ' Pj Offline
        If Not CanStayInGuildChar(ApplicantName, GuildIndex) Then
            refError = ApplicantName & " no puede entrar a un clan de alineación " & _
                Alineacion2String(Guilds(GuildIndex).alignment)
            Call Guilds(GuildIndex).RemoveApplicant(ApplicantName, NumApplicant)
            
            Exit Function
            
        ElseIf GetGuildIndexFromChar(ApplicantName) Then
            refError = ApplicantName & " ya es parte de otro clan."
            Call Guilds(GuildIndex).RemoveApplicant(ApplicantName, NumApplicant)
            
            Exit Function
        End If
        
#If USE_DB = 1 Then
        UserLevel = CByte(Val(GetCharDataWithName("USER_STATS", "NIVEL", ApplicantName)))
#Else
        UserLevel = CByte(Val(GetVar(CharPath & ApplicantName & ".chr", "STATS", "ELV")))
#End If
    End If
    
    ' Has enough APs?
    Dim NeededAP As Integer
    NeededAP = GetAprovalPoints(UserLevel)
    
    If Guilds(GuildIndex).AprovalPoints < NeededAP Then
        refError = "No tienes sufientes puntos para aceptar a " & ApplicantName & ", necesitas: " & NeededAP & "."
        Exit Function
    End If

    Call RemoveApplicantFromEverywhere(ApplicantName)
    
    Call Guilds(GuildIndex).AddNewMember(ApplicantName)
    
    ' If player is online, update tag
    If ApplicantIndex > 0 Then
        UserList(ApplicantIndex).AspiranteA = 0
        Call RefreshCharStatus(ApplicantIndex, False)
#If USE_DB = 1 Then
    Else
        Call UpdateCharInfo("REQUESTING_GUILD", ApplicantName, "0")
#End If
    End If
    
    AcceptApplicant = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AcceptApplicant de modGuilds.bas")
End Function

Private Function CanStayInGuild(ByVal UserIndex As Integer, ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/03/2011
'Checks wether a user can stay or not in a clan.
'***************************************************
On Error GoTo ErrHandler
  

    Dim CanStay As Boolean

    With UserList(UserIndex)
        If Not IsLeader(UserIndex, GuildIndex) Then
        
        End If
        Select Case Guilds(GuildIndex).alignment
            ' Armada
            Case ALINEACION_GUILD.Armada
            
                CanStay = Not criminal(UserIndex) And _
                        IIf(.Stats.ELV >= 25, .Faccion.ArmadaReal <> 0, True)
            ' Legion
            Case ALINEACION_GUILD.LEGION
                CanStay = criminal(UserIndex) And _
                        IIf(.Stats.ELV >= 25, .Faccion.FuerzasCaos <> 0, True)
            ' Neutro
            Case ALINEACION_GUILD.NEUTRO
                CanStay = .Faccion.ArmadaReal = 0 And _
                          .Faccion.FuerzasCaos = 0

            ' Ciuda
            Case ALINEACION_GUILD.CIUDA
                CanStay = Not criminal(UserIndex)
            
            ' Criminal
            Case ALINEACION_GUILD.ieCriminal
                CanStay = criminal(UserIndex)
            
            ' Admin
            Case Else
                CanStay = True
        End Select
    End With
    
    CanStayInGuild = CanStay
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanStayInGuild de modGuilds.bas")
End Function

Private Function CanStayInGuildChar(ByRef UserName As String, ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/03/2011
'Checks wether a char can stay or not in a clan.
'***************************************************
On Error GoTo ErrHandler
  

    Dim CanStay As Boolean
    Dim lReputacion As Long
    Dim Nivel As Integer
    Dim IsArmy As Boolean
    Dim IsChaos As Boolean
    
    ' Remove invalid chars
    If InStrB(UserName, "\") <> 0 Then UserName = Replace(UserName, "\", vbNullString)
    If InStrB(UserName, "/") <> 0 Then UserName = Replace(UserName, "/", vbNullString)
    If InStrB(UserName, ".") <> 0 Then UserName = Replace(UserName, ".", vbNullString)
    
#If USE_DB = 1 Then
    ' Get relevant info from DB
    If Not GetApplicantInfoDB(UserName, GuildIndex, lReputacion, Nivel, IsArmy, IsChaos) Then Exit Function
#Else
    Dim UserCharPath As String
    UserCharPath = CharPath & UserName & ".chr"
    
    ' Char exists?
    If Not FileExist(UserCharPath) Then Exit Function
    
    lReputacion = Val(GetVar(UserCharPath, "REP", "Reputation"))
    Nivel = Val(GetVar(UserCharPath, "Stats", "ELV"))
    IsArmy = CByte(GetVar(UserCharPath, "Facciones", "EjercitoReal")) <> 0
    IsChaos = CByte(GetVar(UserCharPath, "Facciones", "EjercitoCaos")) <> 0
#End If

    Select Case Guilds(GuildIndex).alignment
    
        ' Armada
        Case ALINEACION_GUILD.Armada
            ' Good lReputacion?
            If lReputacion >= 0 Then
                If Nivel >= 25 Then
                    CanStay = IsArmy
                Else
                    CanStay = True
                End If
            End If
        
        ' Legion
        Case ALINEACION_GUILD.LEGION
            If lReputacion < 0 Then
                If Nivel >= 25 Then
                    CanStay = IsChaos
                Else
                    CanStay = True
                End If
            End If
            
        ' Ciuda
        Case ALINEACION_GUILD.CIUDA
            CanStay = (lReputacion >= 0)
            
        ' Criminal
        Case ALINEACION_GUILD.ieCriminal
            CanStay = (lReputacion < 0)
            
        ' Neutro
        Case ALINEACION_GUILD.NEUTRO
            CanStay = (Not IsArmy And Not IsChaos)
            
        ' Admin
        Case Else
            CanStay = True
    End Select

    CanStayInGuildChar = CanStay

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanStayInGuildChar de modGuilds.bas")
End Function

Private Function GetGuildIndexFromChar(ByRef UserName As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 13/03/2011
'Returns the guildindex of the given user char.
'***************************************************
On Error GoTo ErrHandler
  

    ' Remove invalid chars
    If InStrB(UserName, "\") <> 0 Then UserName = Replace(UserName, "\", vbNullString)
    If InStrB(UserName, "/") <> 0 Then UserName = Replace(UserName, "/", vbNullString)
    If InStrB(UserName, ".") <> 0 Then UserName = Replace(UserName, ".", vbNullString)

#If USE_DB = 1 Then
    GetGuildIndexFromChar = Val(GetUserNameData("USER_INFO", "GUILD_INDEX", UserName))
#Else
    GetGuildIndexFromChar = Val(GetVar(CharPath & UserName & ".chr", "GUILD", "GUILDINDEX"))
#End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetGuildIndexFromChar de modGuilds.bas")
End Function

Public Function GetGuildMembers(ByVal nGuildIndex As Integer) As Integer
'***************************************************
'Author: D'Artagnan
'Last Modification: 02/01/2015
'Return the amount of guild members.
'***************************************************
On Error GoTo ErrHandler
  
    Dim rsQuery As ADODB.Recordset
    
    Set rsQuery = ExecuteSql( _
        "SELECT COUNT(1) FROM GUILD_MEMBER WHERE ID_GUILD=" & nGuildIndex)
    
    GetGuildMembers = CInt(rsQuery.Fields(0))
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetGuildMembers de modGuilds.bas")
End Function

Public Function GetGuildMembersNames(ByVal nGuildIndex As Integer) As String
'***************************************************
'Author: D'Artagnan
'Last Modification: 30/05/2015
'Return the names of guild members.
'***************************************************
On Error GoTo ErrHandler
  
    GetGuildMembersNames = Guilds(nGuildIndex).GetMemberListString()
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetGuildMembersNames de modGuilds.bas")
End Function

Public Function ExpellGuildMember(ByVal Expulsador As Integer, ByVal ExpelldUser As String) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 13/03/2011
'Expells a user from guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim UserIndex As Integer
    Dim GuildIndex As Integer

    UserIndex = NameIndex(ExpelldUser)
    
    'pj online
    If UserIndex > 0 Then
        ' Valid Guild?
        GuildIndex = UserList(UserIndex).GuildIndex
        If ValidGuild(GuildIndex) Then
            ' Can leave?
            If CanLeaveGuild(ExpelldUser, GuildIndex, Expulsador) Then
                
                Call Guilds(GuildIndex).RemoveOnlineMember(UserIndex)
                Call Guilds(GuildIndex).ExpelMember(ExpelldUser)
                Call LogClanes(ExpelldUser & " ha sido expulsado de " & _
                    Guilds(GuildIndex).SpecialName & " Expulsador = " & Expulsador)
                
                UserList(UserIndex).GuildIndex = 0
                Call RefreshCharStatus(UserIndex, False)
                ExpellGuildMember = GuildIndex
            End If
        End If
        
    'pj offline
    Else
        ' Valid Guild?
        GuildIndex = GetGuildIndexFromChar(ExpelldUser)
        If ValidGuild(GuildIndex) Then
            ' Can leave?
            If CanLeaveGuild(ExpelldUser, GuildIndex, Expulsador) Then
                Call Guilds(GuildIndex).ExpelMember(ExpelldUser)
                Call LogClanes(ExpelldUser & " ha sido expulsado de " & _
                    Guilds(GuildIndex).SpecialName & " Expulsador = " & Expulsador)
                    
                ExpellGuildMember = GuildIndex
            End If
        End If
    End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ExpellGuildMember de modGuilds.bas")
End Function

Public Function CanLeaveGuild(ByRef ExpelledUser As String, ByVal GuildIndex As Integer, _
    ByVal Expeller As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/03/2011
'Checks if expeller can expel user, and expelled user isn't the guild leader.
'***************************************************
On Error GoTo ErrHandler
  

    If GuildIndex = 0 Then Exit Function
    
    ' -1 indicates system expultion, then no more validations are required.
    If Expeller = -1 Then
        CanLeaveGuild = True
        Exit Function
    End If

    ' Admins can expell members
    If UserList(Expeller).flags.Privilegios And PlayerType.User Then
        ' Only guild leader can expell other members
        If Not IsLeader(Expeller, GuildIndex) Then
            ' May be user desition to leave the guild
            If UCase$(UserList(Expeller).Name) <> UCase$(ExpelledUser) Then
                ' Expeller invalid
                Exit Function
            End If
        End If
    End If

    ' Leader can't leave the guild.
    CanLeaveGuild = UCase$(Guilds(GuildIndex).leader) <> UCase$(ExpelledUser)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanLeaveGuild de modGuilds.bas")
End Function

Public Function ConnectGuildMember(ByVal UserIndex As Integer, ByVal GuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 13/03/2011
'Connects a member to the given guild after checking if member fullfils requirements.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Conected As Boolean


    ' Valid Guild?
    If Not ValidGuild(GuildIndex) Then Exit Function

    If CanStayInGuild(UserIndex, GuildIndex) Then
        Conected = True
    Else
        Conected = CheckGuildAlignmentChange(UserIndex, False)
    End If
    
    If Conected Then
        Call Guilds(GuildIndex).AddOnlineMember(UserIndex)
        UserList(UserIndex).GuildIndex = GuildIndex
    End If

    ConnectGuildMember = Conected

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ConnectGuildMember de modGuilds.bas")
End Function

Public Function CheckGuildAlignmentChange(ByVal UserIndex As Integer, _
    ByVal CheckCanStay As Boolean) As Boolean
'***************************************************
'Author:  ZaMa
'Last Modification: 14/03/2011
'Checks if Guild Alignment Changes. Returns true if no change is made.
'***************************************************
On Error GoTo ErrHandler
  

    Dim NewAlignment As Boolean
    Dim GuildIndex As Integer
    
    CheckGuildAlignmentChange = CheckMemberStat(UserIndex, True, NewAlignment, CheckCanStay)
    
    GuildIndex = UserList(UserIndex).GuildIndex

    If Guilds(GuildIndex).alignment <> NEUTRO And NewAlignment Then
        Guilds(GuildIndex).News = Guilds(GuildIndex).News & "El clan tiene nueva alineación."
        Guilds(GuildIndex).alignment = NEUTRO
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CheckGuildAlignmentChange de modGuilds.bas")
End Function

Public Sub DisconnectGuildMember(ByVal UserIndex As Integer, ByVal GuildIndex As Integer)
'***************************************************
'Author: Unknown (orginal version) & ZaMa
'Last Modification: 14/03/2011
'Disconnects Guild's Member.
'***************************************************
On Error GoTo ErrHandler
  

    ' Valid guilds?
    If Not ValidGuild(GuildIndex) Then Exit Sub
    ' Disconnect
    Call Guilds(GuildIndex).RemoveOnlineMember(UserIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub DisconnectGuildMember de modGuilds.bas")
End Sub

Public Function CheckMemberStat(ByVal UserIndex As Integer, ByVal AddAntifaction As Boolean, _
    ByRef ChangeAlignment As Boolean, Optional ByVal CheckCanStay As Boolean = True) As Boolean
'***************************************************
'Autor: Unknown (orginal version) & ZaMa
'Last Modification: 14/03/2011
'25/03/2009: ZaMa - Desequipo los items faccionarios que tenga el funda al abandonar la faccion
'14/12/2009: ZaMa - La alineacion del clan depende del lider
'14/02/2010: ZaMa - Ya no es necesario saber si el lider cambia, ya que no puede cambiar.
'14/03/2011: ZaMa - Rewritten. Now rank lowers once to neutral if user is leader.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex  As Integer
    Dim CanStay As Boolean
    Dim NumRanksToLower As Byte
    
    ' Valid Guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then Exit Function

    ' Avoid double check
    If CheckCanStay Then
        CanStay = CanStayInGuild(UserIndex, GuildIndex)
    Else
        CanStay = False
    End If
    
    ChangeAlignment = False
    
    With Guilds(GuildIndex)
    
        ' Can't stay anymore in guild
        If Not CanStay Then
        
            ' Leader?
            If IsLeader(UserIndex, GuildIndex) Then
            
                'Check the faction and expel from it if its the leader
                
                If UserList(UserIndex).Faccion.ArmadaReal <> 0 Then
                    Call ExpulsarFaccionReal(UserIndex)
                    UserList(UserIndex).Faccion.Reenlistadas = UserList(UserIndex).Faccion.Reenlistadas - 1
                ElseIf UserList(UserIndex).Faccion.FuerzasCaos <> 0 Then
                    Call ExpulsarFaccionCaos(UserIndex)
                    UserList(UserIndex).Faccion.Reenlistadas = UserList(UserIndex).Faccion.Reenlistadas - 1
                End If
                
               CheckMemberStat = True
    
                ' Army guild?
                If .alignment = ALINEACION_GUILD.Armada Then
                    ' Leader criminal? => Lower 2 ranks
                    If criminal(UserIndex) Then
                        NumRanksToLower = 2
                    
                    ' Leader is citizen (not army) => Lower 1 rank
                    Else
                        NumRanksToLower = 1
                    End If
                
                ' Chaos guild?
                ElseIf .alignment = ALINEACION_GUILD.LEGION Then
                    ' Leader citizen? => Lower 2 ranks
                    If Not criminal(UserIndex) Then
                        NumRanksToLower = 2
                    
                    ' Leader is criminal (not chaos)=> Lower 1 rank
                    Else
                        NumRanksToLower = 1
                    End If
                    
                ' No faction, lowers only 1 rank
                Else
                    NumRanksToLower = 1
                End If
                
                ' Force to lower rank
                ChangeAlignment = True
                
                ' Log
                Call LogClanes(UserList(UserIndex).Name & ", líder de " & .SpecialName & _
                    " hizo bajar " & NumRanksToLower & " rangos la alienación de su clan.")
    
            ' Member
            Else
                ' Add Antifaction
                If AddAntifaction Then .Antifactions = .Antifactions + 1
    
                ' Reach the limit? => Change alignment
                ChangeAlignment = (.Antifactions = MAXANTIFACCION)
    
                ' Logs
                Call LogClanes(UserList(UserIndex).Name & " de " & .Name & " es expulsado en validar permanencia.")
                Call LogClanes(UserList(UserIndex).Name & " de " & .Name & _
                    IIf(ChangeAlignment, " SI ", " NO ") & "provoca cambio de alineación. " & _
                    "MAXANT:" & ChangeAlignment)
                
                ' Lower only 1 rank
                NumRanksToLower = 1
                
                ' Expell member
                Call ExpellGuildMember(-1, UserList(UserIndex).Name)
            End If
        
            ' Max antifactions limit reached => Change Alignment
            If ChangeAlignment Then
            
                Dim OldAlignment As ALINEACION_GUILD
                Dim NewAlignment As ALINEACION_GUILD
                OldAlignment = .alignment
                NewAlignment = LowerRank(GuildIndex, NumRanksToLower)
                
                ' Update alignment
                .alignment = NewAlignment
                
                ' If neutral, remove all factonary
                If NewAlignment = ALINEACION_GUILD.NEUTRO Then
                    Call ExpellFactionaryMembers(GuildIndex, _
                        OldAlignment = ALINEACION_GUILD.Armada Or OldAlignment = ALINEACION_GUILD.CIUDA)
                End If
                
                ' Reset counter
                .Antifactions = 0
                
            End If
        
        ' Can stay in guild
        Else
            CheckMemberStat = True
        End If
        
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CheckMemberStat de modGuilds.bas")
End Function

Public Sub ExpellFactionaryMembers(ByVal GuildIndex As Integer, ByVal ExpellArmies As Boolean)
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011 (ZaMa)
'Remove all factonary members except for the leader, who is expelled from faction.
'***************************************************
On Error GoTo Err:
    Dim FactionKey As String
    Dim guildMembers() As String
    Dim MemberIndex As Long
    Dim MemberName As String
    Dim Expell As Boolean
    Dim UserIndex As Integer
    Dim Reenlistadas As Integer
    
    FactionKey = IIf(ExpellArmies, "EjercitoReal", "EjercitoCaos")
    
    ' Members info
    guildMembers = Guilds(GuildIndex).GetMemberList()
    
    For MemberIndex = 1 To Guilds(GuildIndex).NumMembers
        
        ' Member Name & index
        MemberName = guildMembers(MemberIndex)
        UserIndex = NameIndex(MemberName)
        
        ' Expell only factionary members
        If UserIndex > 0 Then
            If ExpellArmies Then
                Expell = (UserList(UserIndex).Faccion.ArmadaReal = 1)
            Else
                Expell = (UserList(UserIndex).Faccion.FuerzasCaos = 1)
            End If
        Else
            Expell = True
        End If
        
        ' Expell?
        If Expell Then
            ' Leader?
            If IsLeaderName(MemberName, GuildIndex) Then
                ' Online?
                If UserIndex > 0 Then
                    With UserList(UserIndex)
                        ' Expell him from faction. Doen't count as a renlist.
                        If .Faccion.ArmadaReal <> 0 Then
                            Call ExpulsarFaccionReal(UserIndex)
                            .Faccion.Reenlistadas = .Faccion.Reenlistadas - 1
                            
                        ElseIf .Faccion.FuerzasCaos <> 0 Then
                            Call ExpulsarFaccionCaos(UserIndex)
                            .Faccion.Reenlistadas = .Faccion.Reenlistadas - 1
                        End If
                    End With
                    
                ' Offline
                Else
                    ' Expell him from faction. Doen't count as a renlist.
#If USE_DB = 1 Then
                    Dim userID As Long
                    userID = GetUserID(MemberName)
                    
                    If userID <> 0 Then
                        Call ExpellUserFromFactionDB(userID, _
                            CStr(IIf(ExpellArmies, "ARMY", "CHAOS")), "GuildLeader", _
                            "IF(NUM_SIGNS>0, NUM_SIGNS-1, '0')")
#Else

                    If FileExist(CharPath & MemberName & ".chr") Then
                        Call WriteVar(CharPath & MemberName & ".chr", "FACCIONES", FactionKey, 0)
                        Reenlistadas = Val(GetVar(CharPath & MemberName & ".chr", "FACCIONES", "Reenlistadas"))
                        Call WriteVar(CharPath & MemberName & ".chr", "FACCIONES", "Reenlistadas", _
                                IIf(Reenlistadas > 1, Reenlistadas - 1, Reenlistadas))
#End If
                    End If
                End If
                
            ' Normal member
            Else
                Call ExpellGuildMember(-1, MemberName)
            End If
        End If
    Next MemberIndex
    Exit Sub
Err:
    Debug.Print Err.Description
End Sub

Private Function LowerRank(ByVal GuildIndex As Integer, ByVal NumRanksToLower As Byte) As ALINEACION_GUILD
'***************************************************
'Autor: ZaMa
'Last Modification: 27/11/2009
'Reduce el grado de la alineacion a partir de la alineacion dada
'***************************************************
On Error GoTo ErrHandler
  
    Select Case Guilds(GuildIndex).alignment
        Case ALINEACION_GUILD.Armada
            If NumRanksToLower = 1 Then
                LowerRank = ALINEACION_GUILD.CIUDA
            Else
                LowerRank = ALINEACION_GUILD.NEUTRO
            End If
            
        Case ALINEACION_GUILD.LEGION
            If NumRanksToLower = 1 Then
                LowerRank = ALINEACION_GUILD.ieCriminal
            Else
                LowerRank = ALINEACION_GUILD.NEUTRO
            End If
            
        Case Else
            LowerRank = ALINEACION_GUILD.NEUTRO
    End Select

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function LowerRank de modGuilds.bas")
End Function

Public Function RejectApplicant(ByVal UserIndex As Integer, ByRef ApplicantName As String, _
    ByRef refError As String) As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011
'Rejects Applicant
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer
    Dim NumApplicant As Integer

    ' Valid guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "No perteneces a ningún clan"
        Exit Function
    End If

    ' Valid applicant index?
    NumApplicant = Guilds(GuildIndex).GetApplicantIndex(ApplicantName)
    If NumApplicant = 0 Then
        refError = ApplicantName & " no es aspirante a tu clan."
        Exit Function
    End If

    Call Guilds(GuildIndex).RemoveApplicant(ApplicantName, NumApplicant)
    refError = "Fue rechazada tu solicitud de ingreso a " & Guilds(GuildIndex).SpecialName
    RejectApplicant = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function RejectApplicant de modGuilds.bas")
End Function

Public Sub RejectApplicantChar(ByRef ApplicantName As String, ByVal GuildIndex As Integer, _
    ByRef Details As String)
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011
'Rejects Applicant Char.
'***************************************************
On Error GoTo ErrHandler
  

' Avoid duplicate validations
#If USE_DB <> 1 Then
    ' Remove invalid chars
    If InStrB(ApplicantName, "\") <> 0 Then ApplicantName = Replace(ApplicantName, "\", "")
    If InStrB(ApplicantName, "/") <> 0 Then ApplicantName = Replace(ApplicantName, "/", "")
    If InStrB(ApplicantName, ".") <> 0 Then ApplicantName = Replace(ApplicantName, ".", "")
#End If

    Call Guilds(GuildIndex).SetRejectDetails(ApplicantName, Details)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RejectApplicantChar de modGuilds.bas")
End Sub

Public Sub SendCharsDetails(ByVal UserIndex As Integer, ByRef charName As String)
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011
'Sends char details.
'***************************************************
On Error GoTo ErrHandler

    Dim GuildIndex As Integer
    Dim NumApplicant As Integer
    Dim GuildName As String
    Dim PrevGuildsList As String
    Dim GuildActual As Integer
    
    ' Valid guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        Call Protocol.WriteConsoleMsg(UserIndex, "No perteneces a ningún clan.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    ' Leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        Call Protocol.WriteConsoleMsg(UserIndex, "No eres el líder de tu clan.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    ' Remove invalid chars
    charName = UCase$(charName)
    If InStrB(charName, "\") <> 0 Then charName = Replace$(charName, "\", vbNullString)
    If InStrB(charName, "/") <> 0 Then charName = Replace$(charName, "/", vbNullString)
    If InStrB(charName, ".") <> 0 Then charName = Replace$(charName, ".", vbNullString)
    
    With Guilds(GuildIndex)
        
        ' Is applicant?
        NumApplicant = .GetApplicantIndex(charName)
        If NumApplicant = 0 Then
            ' Is member?
            If Not .IsMember(charName) Then
                Call Protocol.WriteConsoleMsg(UserIndex, "El personaje no es ni aspirante ni miembro del clan.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        End If
    End With
    
    Dim userID As Long
    userID = GetUserID(charName)
    
    Call SendCharsDetailsDB(UserIndex, userID, charName)

    Exit Sub
    
ErrHandler:

    If userID = 0 Then
        Call LogError("El usuario " & UserList(UserIndex).Name & " (" & UserIndex & _
                    " ) ha pedido los detalles del personaje " & charName & " que no se encuentra." & _
                    "Solicitud eliminada.")
On Error Resume Next
        If NumApplicant > 0 Then Call Guilds(GuildIndex).RemoveApplicant(charName, NumApplicant)
 
    Else
        Call LogError("[" & Err.Number & "] " & Err.Description & " En la rutina SendCharsDetails, por el usuario " & _
                    UserList(UserIndex).Name & " (" & UserIndex & " ), pidiendo información sobre el personaje " & charName)
    End If
End Sub

Public Function OpenElections(ByVal UserIndex As Integer, ByRef refError As String) As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011
'Opens elections.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer

    ' Valid guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "Tú no perteneces a ningún clan."
        Exit Function
    End If
    
    ' Is leader?
    If Not IsLeader(UserIndex, GuildIndex) Then
        refError = "No eres el líder de tu clan."
        Exit Function
    End If
    
    ' Elections are opened?
    If Guilds(GuildIndex).ElectionsOpened Then
        refError = "Las elecciones ya están abiertas."
        Exit Function
    End If
    
    OpenElections = True
    Call Guilds(GuildIndex).OpenElections
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function OpenElections de modGuilds.bas")
End Function

Public Function AddApplicantRequest(ByVal UserIndex As Integer, ByRef GuildName As String, _
    ByRef request As String, ByRef refError As String) As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 28/11/2014
'03/08/2014 thesword: removed part where old application was removed and added condition if max current guild request been reached
'Adds a new applicant request and removes any previous requests done.
'Not removing previous requests anymore
'28/11/2014: D'Artagnan - Only one petition per guild.
'***************************************************
On Error GoTo ErrHandler
  

    Dim OldRequestGuildIndex As Integer
    Dim OldApplicantIndex As Integer
    Dim NewGuildIndex As Integer
    Dim UserName As String
    
    ' Is in a guild?
    If ValidGuild(UserList(UserIndex).GuildIndex) Then
        refError = "Ya perteneces a un clan, debes salir del mismo antes de solicitar ingresar a otro."
        Exit Function
    End If
    
    ' Newbie?
    If EsNewbie(UserIndex) Then
        refError = "Los newbies no tienen derecho a entrar a un clan."
        Exit Function
    End If

    ' Valid guild?
    NewGuildIndex = GetGuildIndex(GuildName)
    If Not ValidGuild(NewGuildIndex) Then
        refError = "Ese clan no existe, avise a un administrador."
        Exit Function
    End If
    
    ' Can join?
    If Not CanStayInGuild(UserIndex, NewGuildIndex) Then
        refError = "Tú no puedes entrar a un clan de alineación " & Alineacion2String(Guilds(NewGuildIndex).alignment)
        Exit Function
    End If

    ' Is there applicants free slots?
    If Guilds(NewGuildIndex).Applications >= MAXASPIRANTES Then
        refError = "El clan tiene demasiados aspirantes. Contáctate con un miembro para que procese las solicitudes."
        Exit Function
    End If

    ' Is there already max number of guild requests? thesword
    'If GetGuildRequestsByUserID(UserList(UserIndex).ID) >= MAXGUILDREQUESTS Then
    '    refError = "Alcanzaste el máximo numero de solicitudes."
    '    Exit Function
    'End If
        
    ' Only one petition per guild.
    If PreviousGuildPetition(UserIndex, NewGuildIndex) Then
        refError = "Ya tienes una petición pendiente para este clan."
        Exit Function
    End If
    
    UserName = UserList(UserIndex).Name
    ' Add applicant's request
    Call Guilds(NewGuildIndex).AddApplicant(UserList(UserIndex).ID, UserName, request)
    UserList(UserIndex).AspiranteA = NewGuildIndex
    
    AddApplicantRequest = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AddApplicantRequest de modGuilds.bas")
End Function

Public Sub SendGuildDetails(ByVal UserIndex As Integer, ByRef GuildName As String)
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011
'Sends guild's details.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer

    ' Valid guild?
    GuildIndex = GetGuildIndex(GuildName)
    If Not ValidGuild(GuildIndex) Then Exit Sub
    
    With Guilds(GuildIndex)
        
        Call Protocol.WriteGuildDetails(UserIndex, GuildName, .Founder, .FoundationDate, .leader, _
            .URL, CStr(.NumMembers) & "/" & CStr(.GetGuildSize), .ElectionsOpened, Alineacion2String(.alignment), _
            .Enemies, .Allies, .Antifactions & "/" & CStr(MAXANTIFACCION), _
            .GetCodexListString, .Description)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SendGuildDetails de modGuilds.bas")
End Sub

Public Function AddUserVote(ByVal UserIndex As Integer, _
    ByRef VotedName As String, ByRef refError As String) As Boolean
'***************************************************
'Autor: ZaMa
'Last Modification: 14/03/2011
'Sends guild's details.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer

    ' Valid guild?
    GuildIndex = UserList(UserIndex).GuildIndex
    If Not ValidGuild(GuildIndex) Then
        refError = "Tú no perteneces a ningún clan."
        Exit Function
    End If

    With Guilds(GuildIndex)
        ' Elections are opened?
        If Not .ElectionsOpened Then
            refError = "No hay elecciones abiertas en tu clan."
            Exit Function
        End If
        
        ' Voted user is member?
        If Not .IsMember(VotedName) Then
            refError = VotedName & " no pertenece al clan."
            Exit Function
        End If
        
        ' Has voted?
        If .HasVoted(UserList(UserIndex).Name, UserList(UserIndex).ID) Then
            refError = "Ya has votado, no puedes cambiar tu voto."
            Exit Function
        End If
        
        Dim VoterID As Long
#If USE_DB = 1 Then
        VoterID = GetUserID(VotedName)
#End If

        ' Add vote
        Call .AddVote(UserList(UserIndex).Name, VotedName, UserList(UserIndex).ID, VoterID)
        AddUserVote = True
    End With

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AddUserVote de modGuilds.bas")
End Function

Public Function AddAdminToGuild(ByVal UserIndex As Integer, ByVal GuildName As String) As Integer
'***************************************************
'Autor: ZaMa
'Last Modification: 27/11/2009
'Adds an admin to the given guild, letting him to listen to members chat.
'***************************************************
On Error GoTo ErrHandler
  

    Dim GuildIndex As Integer

    ' Valid Guild?
    GuildIndex = GetGuildIndex(GuildName)
    If ValidGuild(GuildIndex) Then
        If UserList(UserIndex).EscucheClan <> 0 Then
            If UserList(UserIndex).EscucheClan = GuildIndex Then
                'Already listening to them...
                Call WriteConsoleMsg(UserIndex, "Conectado a : " & GuildName, FontTypeNames.FONTTYPE_GUILD)
                AddAdminToGuild = GuildIndex
                Exit Function
            Else
                'Quit listening to previous guild!!
                Call WriteConsoleMsg(UserIndex, "Dejas de escuchar a : " & _
                    Guilds(UserList(UserIndex).EscucheClan).Name, FontTypeNames.FONTTYPE_GUILD)
                Call Guilds(UserList(UserIndex).EscucheClan).RemoveOnlineAdmin(UserIndex)
            End If
        End If
        
        ' Connects to guild
        Call Guilds(GuildIndex).AddOnlineAdmin(UserIndex)
        Call WriteConsoleMsg(UserIndex, "Conectado a : " & GuildName, FontTypeNames.FONTTYPE_GUILD)
        AddAdminToGuild = GuildIndex
        UserList(UserIndex).EscucheClan = GuildIndex
    Else
        Call WriteConsoleMsg(UserIndex, "Error, el clan no existe.", FontTypeNames.FONTTYPE_GUILD)
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function AddAdminToGuild de modGuilds.bas")
End Function

Public Sub RemoveAdminFromGuild(ByVal UserIndex As Integer, ByVal GuildIndex As Integer)
'***************************************************
'Autor: ZaMa
'Last Modification: 27/11/2009
'Removes an admin from the given guild.
'***************************************************
On Error GoTo ErrHandler
  
    UserList(UserIndex).EscucheClan = 0
    
    If Not ValidGuild(GuildIndex) Then Exit Sub
    Call Guilds(GuildIndex).RemoveOnlineAdmin(UserIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveAdminFromGuild de modGuilds.bas")
End Sub

Public Sub RemoveApplicantFromEverywhere(ByRef ApplicantName As String)
'***************************************************
'Autor: thesword
'Last Modification: 03/08/2014
'Removes an user from every guild application
'***************************************************
On Error GoTo ErrHandler
  
Dim NumApplicant As Integer
Dim I As Integer

 ' Is applicant?
    Dim userID As Long
    userID = GetUserID(ApplicantName)
    'If IsGuildApplicantDB(Name, GuildIndex, UserID) Then
        ' Remove request
    Call RemoveGuildRequestDB(0, userID, True)
        ' Remove class info
        'Call RemoveApplicantData(UserID)
        ' Save story
        'Call SaveUserGuildPetitionRecordDB(UserID, GuildIndex)
        ' Remove an application
        'Me.Applications = Me.Applications - 1
    'End If

    For I = 1 To NroClanes
        NumApplicant = Guilds(I).GetApplicantIndex(ApplicantName)
        If NumApplicant <> 0 Then
            Call Guilds(I).RemoveApplicantData(userID)
            Guilds(I).Applications = Guilds(I).Applications - 1
        End If
    Next
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RemoveApplicantFromEverywhere de modGuilds.bas")
End Sub

Private Function CanDeclareWar(ByVal GuildIndex As Integer, ByVal OtherGuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Determinaes wheter boths guils can be in war.
'***************************************************

    Dim CanDeclare As Boolean
    
    Dim OtherAlignment As ALINEACION_GUILD
    OtherAlignment = Guilds(OtherGuildIndex).alignment
    
    Select Case Guilds(GuildIndex).alignment
    
        ' Permit (Army,Citizen) vs (Pk, Neutral(with pks) or Chaos)
        Case ALINEACION_GUILD.Armada, ALINEACION_GUILD.CIUDA
            
            If OtherAlignment = ALINEACION_GUILD.ieCriminal Then
                CanDeclare = True
                
            ElseIf OtherAlignment = ALINEACION_GUILD.LEGION Then
                CanDeclare = True
                
            ElseIf OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                CanDeclare = Guilds(OtherGuildIndex).HasPk
            End If
        
        ' Permit chaos vs all but chaos or criminal with chaos
        Case ALINEACION_GUILD.LEGION
            
            If (OtherAlignment <> ALINEACION_GUILD.LEGION) Then
                If (OtherAlignment = ALINEACION_GUILD.ieCriminal) Then
                    CanDeclare = Not Guilds(OtherGuildIndex).HasChaos
                Else
                    CanDeclare = True
                End If
            End If
            
        ' Permit criminal vs all but chaos and criminal with chaos
        Case ALINEACION_GUILD.ieCriminal
            
            If (OtherAlignment = ALINEACION_GUILD.LEGION) Then
                CanDeclare = Not Guilds(GuildIndex).HasChaos
                
            ElseIf (OtherAlignment = ALINEACION_GUILD.ieCriminal) Then
                CanDeclare = (Not Guilds(OtherGuildIndex).HasChaos) And _
                             (Not Guilds(GuildIndex).HasChaos)
            Else
                CanDeclare = True
            End If
            
        Case ALINEACION_GUILD.NEUTRO
             CanDeclare = (Not Guilds(OtherGuildIndex).HasCitizen) Or _
                          (Not Guilds(GuildIndex).HasCitizen)
    End Select
    
    CanDeclareWar = CanDeclare
    
End Function

Private Function CanMakeAlliance(ByVal GuildIndex As Integer, ByVal OtherGuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 28/10/2012
'Determinaes wheter boths guils can change be allies.
'***************************************************
On Error GoTo ErrHandler
  

    Dim CanMake As Boolean
    
    Dim OtherAlignment As ALINEACION_GUILD
    OtherAlignment = Guilds(OtherGuildIndex).alignment
    
    Select Case Guilds(GuildIndex).alignment
    
        ' Army, Citizen
        Case ALINEACION_GUILD.Armada, ALINEACION_GUILD.CIUDA
            
            ' Army, Citizen with Neutral (only citizen)
            If OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                CanMake = Not Guilds(GuildIndex).HasPk
            
            ' Army, Citizen with Army, Citizen
            Else
                CanMake = ((OtherAlignment = ALINEACION_GUILD.Armada) Or _
                           (OtherAlignment = ALINEACION_GUILD.CIUDA))
            End If
            
        ' Criminal
        Case ALINEACION_GUILD.ieCriminal
            
            ' Criminal with Criminal
            If OtherAlignment = ALINEACION_GUILD.ieCriminal Then
                CanMake = True
            
            ' Criminal (only chaos) with chaos
            ElseIf OtherAlignment = ALINEACION_GUILD.LEGION Then
                CanMake = Not Guilds(GuildIndex).HasPk
                
            ' Criminal with neutral (only pks)
            ElseIf OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                CanMake = Not Guilds(OtherGuildIndex).HasCitizen
            End If
            
        ' Chaos
        Case ALINEACION_GUILD.LEGION
            
            ' Chaos with Chaos
            If OtherAlignment = ALINEACION_GUILD.LEGION Then
                CanMake = True
              
            ' Chaos with criminal (only chaos)
            ElseIf OtherAlignment = ALINEACION_GUILD.ieCriminal Then
                CanMake = Not Guilds(OtherGuildIndex).HasPk
            End If
            
        ' Neutral
        Case ALINEACION_GUILD.NEUTRO
            ' Only citizen
            If Not Guilds(GuildIndex).HasPk Then
                
                ' Neutral (Only citizen) with Neutral (Only citizen)
                If OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                    CanMake = Not Guilds(OtherGuildIndex).HasPk
                
                ' Neutral (Only citizen) with citizen
                Else
                    CanMake = (OtherAlignment = ALINEACION_GUILD.CIUDA)
                End If
            
            ' Only Pks
            ElseIf Not Guilds(GuildIndex).HasCitizen Then
            
                ' Neutral (Only Pks) with Neutral (Only Pks)
                If OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                    CanMake = Not Guilds(OtherGuildIndex).HasCitizen
                
                ' Neutral (Only Pks) with criminal
                Else
                    CanMake = (OtherAlignment = ALINEACION_GUILD.ieCriminal)
                End If
            End If
    End Select
    
    CanMakeAlliance = CanMake
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanMakeAlliance de modGuilds.bas")
End Function

Private Function CanMakePeace(ByVal GuildIndex As Integer, ByVal OtherGuildIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 28/10/2012
'Determinaes wheter boths guils can change make peace.
'***************************************************
On Error GoTo ErrHandler
  

    Dim CanMake As Boolean
    
    Dim OtherAlignment As ALINEACION_GUILD
    OtherAlignment = Guilds(OtherGuildIndex).alignment
    
    Select Case Guilds(GuildIndex).alignment
    
        ' Army, Citizen
        Case ALINEACION_GUILD.Armada, ALINEACION_GUILD.CIUDA
            
            ' Army, Citizen with Neutral (only citizen)
            If OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                CanMake = Not Guilds(OtherGuildIndex).HasPk
            
            ' Army, Citizen with Army, Citizen
            Else
                CanMake = ((OtherAlignment = ALINEACION_GUILD.Armada) Or _
                           (OtherAlignment = ALINEACION_GUILD.CIUDA))
            End If
            
        ' Criminal, Chaos
        Case ALINEACION_GUILD.ieCriminal, ALINEACION_GUILD.LEGION
            
            ' Criminal, Chaos with neutral (only pks)
            If OtherAlignment = ALINEACION_GUILD.NEUTRO Then
                CanMake = Not Guilds(OtherGuildIndex).HasCitizen
                
            ' Criminal, Chaos with Criminal, Chaos
            Else
                CanMake = ((OtherAlignment = ALINEACION_GUILD.ieCriminal) Or _
                           (OtherAlignment = ALINEACION_GUILD.LEGION))
            End If
            
        ' Neutral
        Case ALINEACION_GUILD.NEUTRO
                           
            ' Only citizen
            If Not Guilds(GuildIndex).HasPk Then
                
                ' Neutral(Only citizen) with Neutral, Citizen, Army
                CanMake = ((OtherAlignment <> ALINEACION_GUILD.ieCriminal) And _
                           (OtherAlignment <> ALINEACION_GUILD.LEGION))
            
            ' Only Pks
            ElseIf Not Guilds(GuildIndex).HasCitizen Then
                
                ' Neutral(Only pks) with Neutral, Criminal, Chaos
                CanMake = ((OtherAlignment <> ALINEACION_GUILD.CIUDA) And _
                           (OtherAlignment <> ALINEACION_GUILD.Armada))
            End If
    End Select
    
    CanMakePeace = CanMake
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanMakePeace de modGuilds.bas")
End Function

Public Function GuildSpecialName(ByVal GuildIndex As Integer) As String
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
    If Not ValidGuild(GuildIndex) Then Exit Function
    GuildSpecialName = Guilds(GuildIndex).SpecialName
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GuildSpecialName de modGuilds.bas")
End Function

Public Sub SetNewGuildName(ByVal GuildIndex As Integer, ByRef newGuildName As String)
'***************************************************
'Author: Lex!
'Last Modification: 15/05/2012
'Va a la clase de guilds para setear GuildName nuevo
'***************************************************
On Error GoTo ErrHandler
  
    Guilds(GuildIndex).Name = newGuildName
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetNewGuildName de modGuilds.bas")
End Sub

Public Sub SetNewGuildSpecialName(ByVal GuildIndex As Integer, ByRef newGuildSpecialName As String)
'***************************************************
'Author: Lex!
'Last Modification: 15/05/2012
'Va a la clase de guilds para setear GuildSpecialName nuevo
'***************************************************
On Error GoTo ErrHandler
  
    Guilds(GuildIndex).SpecialName = newGuildSpecialName
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetNewGuildSpecialName de modGuilds.bas")
End Sub

Public Function NumOnlineGuild(ByVal GuildIndex As Integer) As Integer
'***************************************************
'Author: Lex!
'Last Modification: 15/05/2012
'Obtiene cantidad de miembros online del clan
'***************************************************
On Error GoTo ErrHandler
  

    NumOnlineGuild = Guilds(GuildIndex).GetNumOnline

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function NumOnlineGuild de modGuilds.bas")
End Function

Public Function OnlineMembersGuild(ByVal GuildIndex As Integer, ByVal index As Integer) As Integer
'***************************************************
'Author: Lex!
'Last Modification: 15/05/2012
'Obtiene índice del miembro del clan
'***************************************************
On Error GoTo ErrHandler
  

    OnlineMembersGuild = Guilds(GuildIndex).GetOnlineMembers(index)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function OnlineMembersGuild de modGuilds.bas")
End Function

Public Sub AddGuildPointsDeath(ByVal KillerUserIndex As Integer, ByVal KilledUserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Sets guilds points after killing a player.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Valid guild index? If not, doesn't count.
    Dim KillerGuildIndex As Integer
    KillerGuildIndex = UserList(KillerUserIndex).GuildIndex
    If Not ValidGuild(KillerGuildIndex) Then Exit Sub
    
    Dim KilledGuildIndex As Integer
    KilledGuildIndex = UserList(KilledUserIndex).GuildIndex
    If Not ValidGuild(KilledGuildIndex) Then Exit Sub
    
    ' Doesn't affect members of the same guild
    If KillerGuildIndex = KilledGuildIndex Then Exit Sub
    
    ' Guild Relation
    Dim GuildRelation As RELACIONES_GUILD
    GuildRelation = Guilds(KillerGuildIndex).GetRelation(KilledGuildIndex)
    
    Dim Bonus As Single
    If GuildRelation = RELACIONES_GUILD.ALIADOS Then
        'Doesn't count
        Exit Sub
        
    ElseIf GuildRelation = RELACIONES_GUILD.PAZ Then
        Bonus = 0.5
    
    ElseIf GuildRelation = RELACIONES_GUILD.GUERRA Then
        
        If esCaos(KillerUserIndex) And esArmada(KilledUserIndex) Then
            Bonus = 2
            
        ElseIf esArmada(KillerUserIndex) And esCaos(KilledUserIndex) Then
            Bonus = 2
        Else
            Bonus = 1
        End If
        
    End If
        
    ' Default Points * bonus
    Dim Points As Integer
    Points = GetGuildPoints(KillerGuildIndex, KilledGuildIndex) * Bonus
    
    ' Update Points
    Guilds(KillerGuildIndex).Points = Guilds(KillerGuildIndex).Points + Points
    Guilds(KilledGuildIndex).Points = Guilds(KilledGuildIndex).Points - Points
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddGuildPointsDeath de modGuilds.bas")
End Sub

Public Sub AddGuildPointsHelp(ByVal HelperUserIndex As Integer, ByVal HelpedUserIndex As Integer, ByVal LowSupport As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Sets guilds points after helping a player.
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Valid guild index? If not, doesn't count.
    Dim HelperGuildIndex As Integer
    HelperGuildIndex = UserList(HelperUserIndex).GuildIndex
    If Not ValidGuild(HelperGuildIndex) Then Exit Sub
    
    Dim HelpedGuildIndex As Integer
    HelpedGuildIndex = UserList(HelpedUserIndex).GuildIndex
    If Not ValidGuild(HelpedGuildIndex) Then Exit Sub
    
    ' Doesn't affect members of the same guild
    If HelperGuildIndex = HelpedGuildIndex Then Exit Sub
    
    ' Guild Relation
    Dim GuildRelation As RELACIONES_GUILD
    GuildRelation = Guilds(HelperGuildIndex).GetRelation(HelpedGuildIndex)
    
    ' Only affects to guilds supporting enemies
    If GuildRelation <> RELACIONES_GUILD.GUERRA Then Exit Sub
    
    Dim Bonus As Single
    If LowSupport Then
        Bonus = 1
    Else
        Bonus = 3
    End If
        
    ' Default Points * bonus
    Dim Points As Integer
    Points = GetGuildPoints(HelperGuildIndex, HelpedGuildIndex) * Bonus
    
    ' Update Points
    Guilds(HelperGuildIndex).Points = Guilds(HelperGuildIndex).Points - Points
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub AddGuildPointsHelp de modGuilds.bas")
End Sub

Private Function GetGuildPoints(ByVal GuildIndexWin As Integer, ByVal GuildIndexLose As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Calculates guild points
'***************************************************
On Error GoTo ErrHandler
  

    ' Current points
    Dim WinPoints As Long
    WinPoints = Guilds(GuildIndexWin).Points
    
    Dim LosePoints As Long
    LosePoints = Guilds(GuildIndexLose).Points
    
    Dim MinPoints As Long
    MinPoints = MinimoLong(Abs(LosePoints), Abs(WinPoints))
    If MinPoints = 0 Then MinPoints = 1
    
    GetGuildPoints = MaximoLong(MinimoLong(15 + 15 * (LosePoints - WinPoints) / MinPoints, 30), 0)
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetGuildPoints de modGuilds.bas")
End Function


Public Sub BanGuild(ByVal GuildIndex As Integer, ByVal punisherID As Long)
'***************************************************
'Author: Nightw
'Last Modification: 12/12/2014
'Ban the entire guild, including the founder.
'***************************************************
On Error GoTo ErrHandler
  

    Dim strQuery As String
    Dim rs As Recordset
    Dim MemberName As String
    Dim userID As Long
    Dim tIndex As Integer
    Dim EndDate As Date
    
    strQuery = "SELECT  ID_USER, " & _
                        "NAME " & _
                "FROM USER_INFO UI " & _
                "WHERE UI.GUILD_INDEX = " & GuildIndex

    Set rs = ExecuteSql(strQuery)
    
    
    EndDate = DateAdd("yyyy", 500, Now)
    
    While Not rs.EOF
        userID = CInt(rs.Fields("ID_USER"))
        MemberName = CStr(rs.Fields("NAME"))
        
        tIndex = NameIndex(MemberName)
    
        ' Modify this function to use the right one
        'Call AddPunishmentDB2(userId, LCase$(.Name), "BAN AL CLAN: " & GuildName)
        
        Call AddPunishmentDB(userID, punisherID, PunishmentStaticIds.PermanentBan, EndDate, "BAN CLAN", "Personaje baneado automáticamente por el comando /BANCLAN.")
        
        ' Set the ID of the punishment that correspond to the ban applied to the user.
        Call UpdateCharInfo("ID_BAN_PUNISHMENT", MemberName, GetLastPunishmentApplied(userID))
    
        ' Save a log for the action
        Call LogBan(MemberName, "Adm. del servidor", "Clan Banned")
            
        ' Is the user online?
        If tIndex > 0 Then
            
            userID = UserList(tIndex).ID
            UserList(tIndex).flags.Ban = 1
            
            ' Close the connection. This operation will also save the Ban flag in the database
            Call CloseSocket(tIndex)
        End If
        
        
        'Call SendData(SendTarget.ToAll, 0, PrepareMessageConsoleMsg("   " & member & "<" & GuildName & "> ha sido expulsado del servidor.", FontTypeNames.FONTTYPE_FIGHT))
               
        rs.MoveNext
    Wend
    
    ' Lets update all the BAN flag of all the chars. We include the previous assigned one, just in case.
    strQuery = "UPDATE USER_INFO SET BANNED = 1 " & _
                "WHERE GUILD_INDEX = " & GuildIndex

    Set rs = ExecuteSql(strQuery)
  

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub BanGuild de modGuilds.bas")
End Sub

Private Function GetAprovalPoints(ByVal UserLevel As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 27/10/2012
'Returns needed aproval points to accept new member.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim AprovalPoint As Integer
    If UserLevel < 51 Then
        AprovalPoint = AprovalPoints(UserLevel)
    Else
        AprovalPoint = Int(UserLevel * 0.75)
    End If
    
    GetAprovalPoints = AprovalPoint
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetAprovalPoints de modGuilds.bas")
End Function


