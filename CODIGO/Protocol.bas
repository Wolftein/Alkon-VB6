Attribute VB_Name = "Protocol"
'**************************************************************
' Protocol.bas - Handles all incoming / outgoing messages for client-server communications.
' Uses a binary protocol designed by myself.
'
' Designed and implemented by Juan Martín Sotuyo Dodero (Maraxus)
' (juansotuyo@gmail.com)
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

''
'Handles all incoming / outgoing packets for client - server communications
'The binary prtocol here used was designed by Juan Martín Sotuyo Dodero.
'This is the first time it's used in Alkon, though the second time it's coded.
'This implementation has several enhacements from the first design.
'
' @file     Protocol.bas
' @author   Juan Martín Sotuyo Dodero (Maraxus) juansotuyo@gmail.com
' @version  1.0.0
' @date     20060517

Option Explicit

''
' TODO : /BANIP y /UNBANIP ya no trabajan con nicks. Esto lo puede mentir en forma local el cliente con un paquete a NickToIp

''
'When we have a list of strings, we use this to separate them and prevent
'having too many string lengths in the queue. Yes, each string is NULL-terminated :P
Private Const SEPARATOR As String * 1 = vbNullChar

Public Const CustomPath As String = "\INIT\custom.dat"

Public AdminMsg As Byte
Public InfoMsg As Byte
Public GuildMsg As Byte
Public PartyMsg As Byte
Public CombateMsg As Byte
Public TrabajoMsg As Byte
Public AmigosMsg As Byte

Public Enum eMessageType
    None = -1
    Info = 0
    Admin = 1
    Guild = 2
    Party = 3
    combate = 4
    Trabajo = 5
    m_MOTD = 6
    Friends = 7
End Enum

Public Enum eConsoleType
    General '0
    Acciones
    Agrupaciones
    Custom
    Friends
    last '4 (Used for redim)
End Enum

Private Type tFont
    red As Byte
    green As Byte
    blue As Byte
    bold As Boolean
    italic As Boolean
End Type

Private Enum ServerPacketID
    logged                  ' LOGGED
    RemoveDialogs           ' QTDL
    RemoveCharDialog        ' QDL
    NavigateToggle          ' NAVEG
    Disconnect              ' FINOK
    CommerceEnd             ' FINCOMOK
    BankEnd                 ' FINBANOK
    CommerceInit            ' INITCOM
    BankInit                ' INITBANCO
    UserCommerceInit        ' INITCOMUSU
    UserCommerceEnd         ' FINCOMUSUOK
    UserOfferConfirm
    CommerceChat
    ShowBlacksmithForm      ' SFH
    ShowCarpenterForm       ' SFC
    UpdateSta               ' ASS
    UpdateMana              ' ASM
    UpdateHP                ' ASH
    UpdateGold              ' ASG
    UpdateBankGold
    UpdateExp               ' ASE
    UpdateChallenge
    UpdateChallengeStat
    ChangeMap               ' CM
    PosUpdate               ' PU
    ChatOverHead            ' ||
    ConsoleMsg              ' || - Beware!! its the same as above, but it was properly splitted
    GuildChat               ' |+
    ShowMessageBox          ' !!
    UserIndexInServer       ' IU
    UserCharIndexInServer   ' IP
    CharacterCreate         ' CC
    CharacterRemove         ' BP
    CharacterChangeNick
    CharacterMove           ' MP, +, * and _ '
    CharacterAttackMovement
    ForceCharMove
    CharacterChange         ' CP
    ObjectCreate            ' HO
    ObjectDelete            ' BO
    BlockPosition           ' BQ
    PlayMIDI                ' TM
    PlayWave                ' TW
    guildList               ' GL
    AreaChanged             ' CA
    PauseToggle             ' BKW
    RainToggle              ' LLU
    CreateFX                ' CFX
    UpdateUserStats         ' EST
    WorkRequestTarget       ' T01
    ChangeInventorySlot     ' CSI
    ChangeBankSlot          ' SBO
    ChangeSpellSlot         ' SHS
    Atributes               ' ATR
    BlacksmithWeapons       ' LAH
    BlacksmithArmors        ' LAR
    CarpenterObjects        ' OBR
    RestOK                  ' DOK
    ErrorMsg                ' ERR
    Blind                   ' CEGU
    Dumb                    ' DUMB
    ShowSignal              ' MCAR
    ChangeNPCInventorySlot  ' NPCI
    UpdateHungerAndThirst   ' EHYS
    Fame                    ' FAMA
    MiniStats               ' MEST
    LevelUp                 ' SUNI
    AddForumMsg             ' FMSG
    ShowForumForm           ' MFOR
    SetInvisible            ' NOVER
    MeditateToggle          ' MEDOK
    BlindNoMore             ' NSEGUE
    DumbNoMore              ' NESTUP
    SendSkills              ' SKILLS
    TrainerCreatureList     ' LSTCRI
    guildNews               ' GUILDNE
    OfferDetails            ' PEACEDE & ALLIEDE
    AlianceProposalsList    ' ALLIEPR
    PeaceProposalsList      ' PEACEPR
    CharacterInfo           ' CHRINFO
    GuildLeaderInfo         ' LEADERI
    GuildMemberInfo
    GuildDetails            ' CLANDET
    ShowGuildFundationForm  ' SHOWFUN
    ParalizeOK              ' PARADOK
    ShowUserRequest         ' PETICIO
    TradeOK                 ' TRANSOK
    BankOK                  ' BANCOOK
    ChangeUserTradeSlot     ' COMUSUINV
    SendNight               ' NOC
    Pong
    UpdateTagAndStatus
    
    'GM messages
    SpawnList               ' SPL
    ShowSOSForm             ' MSOS
    ShowMOTDEditionForm     ' ZMOTD
    ShowGMPanelForm         ' ABPANEL
    UserNameList            ' LISTUSU
    ShowDenounces
    RecordList
    RecordDetails
    
    ShowGuildAlign
    ShowPartyForm
    UpdateStrenghtAndDexterity
    UpdateStrenght
    UpdateDexterity
    AddSlots
    MultiMessage
    StopWorking
    CancelOfferItem
    ShowMenu
    StrDextRunningOut
    ChatPersonalizado

    ' Quest
    ShowNpcQuestList
    ShowQuestProgress
    ChangeQuestInventorySlot
    ChangeQuestSlotInfo
    UpdateStageSlotProgress
    ClearQuestSlot
    OpenQuestPanel
    
    ' Tournament
    TournamentCompetitorList
    TournamentConfig
    
    ' Account
    AccountRemoveChar
    AccountShow
    AccountPersonaje
    AccountQuestion
    
    'Punishment
    PunishmentTypeList
    
    LoginScreenShow
    CloseForm
    EnableBerserker
    StartLightTransition
    
    ' Duelos
    Retar
    MensajeDuelo
    OkDueloPublico
    
    'Boveda de cuenta
    AccBankChangeSlot
    AccBankInit
    AccBankUpdateGold
    AccBankEnd
    AccBankRequestPass
    
    'Amigos
    SendFriend
    RemoveFriend
    SetOnlineFriend
    SendFriendChat
    FriendRetires
    FriendEnters
    SendRoom
    UpdateProfileName
    
    StartPresentEffect
    
    BlacksmithUpgrades
    CarpenterUpgrades
        
    SendPetSelection
    SendPetList
        
    'Put new packets before this one. LastServerPacketId should be the last element of the enum
    LastServerPacketId
End Enum

'The last existing client packet id.
Private LAST_CLIENT_PACKET_ID As Byte

Private Enum ClientPacketID
    LoginExistingChar       'OLOGIN
    LoginNewChar            'NLOGIN
    Talk                    ';
    Yell                    '-
    Whisper                 '\
    Walk                    'M
    RequestPositionUpdate   'RPU
    Attack                  'AT
    PickUp                  'AG
    SafeToggle              '/SEG & SEG  (SEG's behaviour has to be coded in the client)
    ResuscitationSafeToggle
    RequestGuildLeaderInfo  'GLINFO
    RequestSkills           'ESKI
    RequestStadictis
    CommerceEnd             'FINCOM
    UserCommerceEnd         'FINCOMUSU
    UserCommerceConfirm
    CommerceChat
    BankEnd                 'FINBAN
    UserCommerceOk          'COMUSUOK
    UserCommerceReject      'COMUSUNO
    Drop                    'TI
    DropXY                  'TIXY
    CastSpell               'LH
    LeftClick               'LC
    DoubleClick             'RC
    Work                    'UK
    UseSpellMacro           'UMH
    UseItem                 'USA
    CraftBlacksmith         'CNS
    CraftCarpenter          'CNC
    WorkLeftClick           'WLC
    CreateNewGuild          'CIG
    SpellInfo               'INFS
    EquipItem               'EQUI
    ChangeHeading           'CHEA
    ModifySkills            'SKSE
    Train                   'ENTR
    CommerceBuy             'COMP
    BankExtractItem         'RETI
    CommerceSell            'VEND
    BankDeposit             'DEPO
    ForumPost               'DEMSG
    MoveSpell               'DESPHE
    MoveBank
    ClanCodexUpdate         'DESCOD
    UserCommerceOffer       'OFRECER
    GuildAcceptPeace        'ACEPPEAT
    GuildRejectAlliance     'RECPALIA
    GuildRejectPeace        'RECPPEAT
    GuildAcceptAlliance     'ACEPALIA
    GuildOfferPeace         'PEACEOFF
    GuildOfferAlliance      'ALLIEOFF
    GuildAllianceDetails    'ALLIEDET
    GuildPeaceDetails       'PEACEDET
    GuildRequestJoinerInfo  'ENVCOMEN
    GuildAlliancePropList   'ENVALPRO
    GuildPeacePropList      'ENVPROPP
    GuildDeclareWar         'DECGUERR
    GuildNewWebsite         'NEWWEBSI
    GuildAcceptNewMember    'ACEPTARI
    GuildRejectNewMember    'RECHAZAR
    GuildKickMember         'ECHARCLA
    GuildUpdateNews         'ACTGNEWS
    GuildMemberInfo         '1HRINFO<
    GuildOpenElections      'ABREELEC
    GuildRequestMembership  'SOLICITUD
    GuildRequestDetails     'CLANDETAILS
    Online                  '/ONLINE
    Quit                    '/SALIR
    GuildLeave              '/SALIRCLAN
    RequestAccountState     '/BALANCE
    PetStand                '/QUIETO
    PetFollow               '/ACOMPAÑAR
    ReleasePet              '/LIBERAR
    TrainList               '/ENTRENAR
    Rest                    '/DESCANSAR
    Meditate                '/MEDITAR
    Resucitate              '/RESUCITAR
    Heal                    '/CURAR
    Help                    '/AYUDA
    RequestStats            '/EST
    CommerceStart           '/COMERCIAR
    BankStart               '/BOVEDA
    Enlist                  '/ENLISTAR
    Information             '/INFORMACION
    Reward                  '/RECOMPENSA
    RequestMOTD             '/MOTD
    UpTime                  '/UPTIME
    PartyLeave              '/SALIRPARTY
    PartyCreate             '/CREARPARTY
    PartyJoin               '/PARTY
    Inquiry                 '/ENCUESTA ( with no params )
    GuildMessage            '/CMSG
    PartyMessage            '/PMSG
    CentinelReport          '/CENTINELA
    GuildOnline             '/ONLINECLAN
    PartyOnline             '/ONLINEPARTY
    CouncilMessage          '/BMSG
    RoleMasterRequest       '/ROL
    GMRequest               '/GM
    bugReport               '/_BUG
    ChangeDescription       '/DESC
    GuildVote               '/VOTO
    Punishments             '/PENAS
    Gamble                  '/APOSTAR
    InquiryVote             '/ENCUESTA ( with parameters )
    LeaveFaction            '/RETIRAR ( with no arguments )
    BankExtractGold         '/RETIRAR ( with arguments )
    BankDepositGold         '/DEPOSITAR
    Denounce                '/DENUNCIAR
    GuildFundate            '/FUNDARCLAN
    GuildFundation
    PartyKick               '/ECHARPARTY
    PartySetLeader          '/PARTYLIDER
    PartyAcceptMember       '/ACCEPTPARTY
    Ping                    '/PING
    
    RequestPartyForm
    ItemUpgrade
    GMCommands
    InitCrafting
    Home
    ShowGuildNews
    ShareNpc                '/COMPARTIRNPC
    StopSharingNpc          '/NOCOMPARTIRNPC
    Consultation
    moveItem                'Drag and drop
    RightClick
    
    PMDeleteList
    PMList
    
    MenuAction

        ' Quest
    Quest                   '/QUEST
    QuestAccept
    QuestAbandon
    OpenQuestPanel
    RequestQuestReward
    
    'TODO_TORNEO
    Participar              '/PARTICIPAR
    
    ' Account
    AccountLogin
    AccountLoginChar
    AccountCreateChar
    AccountCreate
    AccountDeleteChar
    AccountRecover
    AccountChangePassword
    
    'Desafio
    Guild_desafio
    Chat_desafio
    Cancel_desafio
    Accept_desafio
    Enviardatos_desafio
    
    'Punishments
    RequestPunishmentList
    
    RequestPacketSaving
    
    ' Duelos
    Retar
    Duelos
    AceptarDuelo
    RechazarDuelo
    CancelarElDuelo
    DueloPublico
    CancelarEspera
    
    'Boveda de cuenta
    AccBankExtractItem
    AccBankDepositItem
    AccBankExtractGold
    AccBankDepositGold
    AccBankStart
    AccBankEnd
    AccBankChangePass
    
    'Amigos
    FriendMessage
    FriendChat
    AddToRoom
    SendOwnRoom
    LeaveChat
    WrongChat
    ChangeProfileName
    
    CraftItem
    SelectPet
    RequestPetSelection
    
    'Put new packets before this one. LastClientPacketId should be the last element of the enum
    LastClientPacketId
End Enum

Public Enum FontTypeNames
    FONTTYPE_TALK
    FONTTYPE_FIGHT
    FONTTYPE_WARNING
    FONTTYPE_INFO
    FONTTYPE_INFOBOLD
    FONTTYPE_EJECUCION
    FONTTYPE_PARTY
    FONTTYPE_VENENO
    FONTTYPE_GUILD
    FONTTYPE_SERVER
    FONTTYPE_GUILDMSG
    FONTTYPE_CONSEJO
    FONTTYPE_CONSEJOCAOS
    FONTTYPE_CONSEJOVesA
    FONTTYPE_CONSEJOCAOSVesA
    FONTTYPE_CENTINELA
    FONTTYPE_GMMSG
    FONTTYPE_GM
    FONTTYPE_CITIZEN
    FONTTYPE_CONSE
    FONTTYPE_DIOS
    FONTTYPE_NPCNAME
End Enum

Public FontTypes(21) As tFont

''
' Initializes the fonts array

Public Sub InitFonts()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    With FontTypes(FontTypeNames.FONTTYPE_TALK)
        .red = 255
        .green = 255
        .blue = 255
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_FIGHT)
        .red = 255
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_WARNING)
        .red = 32
        .green = 51
        .blue = 223
        .bold = 1
        .italic = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_INFO)
        .red = 65
        .green = 190
        .blue = 156
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_INFOBOLD)
        .red = 65
        .green = 190
        .blue = 156
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_EJECUCION)
        .red = 130
        .green = 130
        .blue = 130
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_PARTY)
        .red = 255
        .green = 180
        .blue = 250
    End With
    
    FontTypes(FontTypeNames.FONTTYPE_VENENO).green = 255
    
    With FontTypes(FontTypeNames.FONTTYPE_GUILD)
        .red = 255
        .green = 255
        .blue = 255
        .bold = 1
    End With
    
    FontTypes(FontTypeNames.FONTTYPE_SERVER).green = 185
    
    With FontTypes(FontTypeNames.FONTTYPE_GUILDMSG)
        .red = 228
        .green = 199
        .blue = 27
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CONSEJO)
        .red = 130
        .green = 130
        .blue = 255
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CONSEJOCAOS)
        .red = 255
        .green = 60
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CONSEJOVesA)
        .green = 200
        .blue = 255
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CONSEJOCAOSVesA)
        .red = 255
        .green = 50
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CENTINELA)
        .green = 255
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_GMMSG)
        .red = 255
        .green = 255
        .blue = 255
        .italic = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_GM)
        .red = 30
        .green = 255
        .blue = 30
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CITIZEN)
        .blue = 200
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_CONSE)
        .red = 30
        .green = 150
        .blue = 30
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_DIOS)
        .red = 250
        .green = 250
        .blue = 150
        .bold = 1
    End With
    
    With FontTypes(FontTypeNames.FONTTYPE_NPCNAME)
        .red = 182
        .green = 169
        .blue = 81
        .bold = 1
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitFonts de Protocol.bas")
End Sub

''
' Handles incoming data.

Public Sub HandleIncomingData()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
On Error Resume Next

    Dim Packet As Byte

    Packet = incomingData.PeekByte()
    Debug.Print "Srv Paquete: " & Packet
    
    Select Case Packet
        Case ServerPacketID.logged                  ' LOGGED
            Call HandleLogged
        
        Case ServerPacketID.RemoveDialogs           ' QTDL
            Call HandleRemoveDialogs
        
        Case ServerPacketID.RemoveCharDialog        ' QDL
            Call HandleRemoveCharDialog
        
        Case ServerPacketID.NavigateToggle          ' NAVEG
            Call HandleNavigateToggle
        
        Case ServerPacketID.Disconnect              ' FINOK
            Call HandleDisconnect
        
        Case ServerPacketID.CommerceEnd             ' FINCOMOK
            Call HandleCommerceEnd
            
        Case ServerPacketID.CommerceChat
            Call HandleCommerceChat
        
        Case ServerPacketID.BankEnd                 ' FINBANOK
            Call HandleBankEnd
        
        Case ServerPacketID.CommerceInit            ' INITCOM
            Call HandleCommerceInit
        
        Case ServerPacketID.BankInit                ' INITBANCO
            Call HandleBankInit
        
        Case ServerPacketID.UserCommerceInit        ' INITCOMUSU
            Call HandleUserCommerceInit
        
        Case ServerPacketID.UserCommerceEnd         ' FINCOMUSUOK
            Call HandleUserCommerceEnd
            
        Case ServerPacketID.UserOfferConfirm
            Call HandleUserOfferConfirm
        
        Case ServerPacketID.ShowBlacksmithForm      ' SFH
            Call HandleShowBlacksmithForm
        
        Case ServerPacketID.ShowCarpenterForm       ' SFC
            Call HandleShowCarpenterForm
        
        Case ServerPacketID.UpdateSta               ' ASS
            Call HandleUpdateSta
        
        Case ServerPacketID.UpdateMana              ' ASM
            Call HandleUpdateMana
        
        Case ServerPacketID.UpdateHP                ' ASH
            Call HandleUpdateHP
        
        Case ServerPacketID.UpdateGold              ' ASG
            Call HandleUpdateGold
            
        Case ServerPacketID.UpdateBankGold
            Call HandleUpdateBankGold

        Case ServerPacketID.UpdateExp               ' ASE
            Call HandleUpdateExp
        
        Case ServerPacketID.UpdateChallenge
            Call HandleUpdateChallenge
            
        Case ServerPacketID.UpdateChallengeStat
            Call HandleUpdateChallengeStat
            
        Case ServerPacketID.ChangeMap               ' CM
            Call HandleChangeMap
        
        Case ServerPacketID.PosUpdate               ' PU
            Call HandlePosUpdate
        
        Case ServerPacketID.ChatOverHead            ' ||
            Call HandleChatOverHead
        
        Case ServerPacketID.ConsoleMsg              ' || - Beware!! its the same as above, but it was properly splitted
            Call HandleConsoleMessage
        
        Case ServerPacketID.GuildChat               ' |+
            Call HandleGuildChat
        
        Case ServerPacketID.ShowMessageBox          ' !!
            Call HandleShowMessageBox
        
        Case ServerPacketID.UserIndexInServer       ' IU
            Call HandleUserIndexInServer
        
        Case ServerPacketID.UserCharIndexInServer   ' IP
            Call HandleUserCharIndexInServer
        
        Case ServerPacketID.CharacterCreate         ' CC
            Call HandleCharacterCreate
        
        Case ServerPacketID.CharacterRemove         ' BP
            Call HandleCharacterRemove
        
        Case ServerPacketID.CharacterChangeNick
            Call HandleCharacterChangeNick
            
        Case ServerPacketID.CharacterMove           ' MP, +, * and _ '
            Call HandleCharacterMove
        
        Case ServerPacketID.CharacterAttackMovement
            Call HandleCharacterAttackMovement
            
        Case ServerPacketID.ForceCharMove
            Call HandleForceCharMove
        
        Case ServerPacketID.CharacterChange         ' CP
            Call HandleCharacterChange
        
        Case ServerPacketID.ObjectCreate            ' HO
            Call HandleObjectCreate
        
        Case ServerPacketID.ObjectDelete            ' BO
            Call HandleObjectDelete
        
        Case ServerPacketID.BlockPosition           ' BQ
            Call HandleBlockPosition
        
        Case ServerPacketID.PlayMIDI                ' TM
            Call HandlePlayMIDI
        
        Case ServerPacketID.PlayWave                ' TW
            Call HandlePlayWave
        
        Case ServerPacketID.guildList               ' GL
            Call HandleGuildList
        
        Case ServerPacketID.AreaChanged             ' CA
            Call HandleAreaChanged
        
        Case ServerPacketID.PauseToggle             ' BKW
            Call HandlePauseToggle
        
        Case ServerPacketID.RainToggle              ' LLU
            Call HandleRainToggle
        
        Case ServerPacketID.CreateFX                ' CFX
            Call HandleCreateFX
        
        Case ServerPacketID.UpdateUserStats         ' EST
            Call HandleUpdateUserStats
        
        Case ServerPacketID.WorkRequestTarget       ' T01
            Call HandleWorkRequestTarget
        
        Case ServerPacketID.ChangeInventorySlot     ' CSI
            Call HandleChangeInventorySlot
        
        Case ServerPacketID.ChangeBankSlot          ' SBO
            Call HandleChangeBankSlot
        
        Case ServerPacketID.ChangeSpellSlot         ' SHS
            Call HandleChangeSpellSlot
        
        Case ServerPacketID.Atributes               ' ATR
            Call HandleAtributes
        
        Case ServerPacketID.BlacksmithWeapons       ' LAH
            Call HandleBlacksmithWeapons
        
        Case ServerPacketID.BlacksmithArmors        ' LAR
            Call HandleBlacksmithArmors
        
        Case ServerPacketID.CarpenterObjects        ' OBR
            Call HandleCarpenterObjects
        
        Case ServerPacketID.RestOK                  ' DOK
            Call HandleRestOK
        
        Case ServerPacketID.ErrorMsg                ' ERR
            Call HandleErrorMessage
        
        Case ServerPacketID.Blind                   ' CEGU
            Call HandleBlind
        
        Case ServerPacketID.Dumb                    ' DUMB
            Call HandleDumb
        
        Case ServerPacketID.ShowSignal              ' MCAR
            Call HandleShowSignal
        
        Case ServerPacketID.ChangeNPCInventorySlot  ' NPCI
            Call HandleChangeNPCInventorySlot
        
        Case ServerPacketID.UpdateHungerAndThirst   ' EHYS
            Call HandleUpdateHungerAndThirst
        
        Case ServerPacketID.Fame                    ' FAMA
            Call HandleFame
        
        Case ServerPacketID.MiniStats               ' MEST
            Call HandleMiniStats
        
        Case ServerPacketID.LevelUp                 ' SUNI
            Call HandleLevelUp
        
        Case ServerPacketID.AddForumMsg             ' FMSG
            Call HandleAddForumMessage
        
        Case ServerPacketID.ShowForumForm           ' MFOR
            Call HandleShowForumForm
        
        Case ServerPacketID.SetInvisible            ' NOVER
            Call HandleSetInvisible
        
        Case ServerPacketID.MeditateToggle          ' MEDOK
            Call HandleMeditateToggle
        
        Case ServerPacketID.BlindNoMore             ' NSEGUE
            Call HandleBlindNoMore
        
        Case ServerPacketID.DumbNoMore              ' NESTUP
            Call HandleDumbNoMore
        
        Case ServerPacketID.SendSkills              ' SKILLS
            Call HandleSendSkills
        
        Case ServerPacketID.TrainerCreatureList     ' LSTCRI
            Call HandleTrainerCreatureList
        
        Case ServerPacketID.guildNews               ' GUILDNE
            Call HandleGuildNews
        
        Case ServerPacketID.OfferDetails            ' PEACEDE and ALLIEDE
            Call HandleOfferDetails
        
        Case ServerPacketID.AlianceProposalsList    ' ALLIEPR
            Call HandleAlianceProposalsList
        
        Case ServerPacketID.PeaceProposalsList      ' PEACEPR
            Call HandlePeaceProposalsList
        
        Case ServerPacketID.CharacterInfo           ' CHRINFO
            Call HandleCharacterInfo
        
        Case ServerPacketID.GuildLeaderInfo         ' LEADERI
            Call HandleGuildLeaderInfo
        
        Case ServerPacketID.GuildDetails            ' CLANDET
            Call HandleGuildDetails
        
        Case ServerPacketID.ShowGuildFundationForm  ' SHOWFUN
            Call HandleShowGuildFundationForm
        
        Case ServerPacketID.ParalizeOK              ' PARADOK
            Call HandleParalizeOK
        
        Case ServerPacketID.ShowUserRequest         ' PETICIO
            Call HandleShowUserRequest
        
        Case ServerPacketID.TradeOK                 ' TRANSOK
            Call HandleTradeOK
        
        Case ServerPacketID.BankOK                  ' BANCOOK
            Call HandleBankOK
        
        Case ServerPacketID.ChangeUserTradeSlot     ' COMUSUINV
            Call HandleChangeUserTradeSlot
            
        Case ServerPacketID.SendNight               ' NOC
            Call HandleSendNight
        
        Case ServerPacketID.Pong
            Call HandlePong
        
        Case ServerPacketID.UpdateTagAndStatus
            Call HandleUpdateTagAndStatus
        
        Case ServerPacketID.GuildMemberInfo
            Call HandleGuildMemberInfo
            
        Case ServerPacketID.ShowNpcQuestList
            Call HandleShowNpcQuestList
        
        Case ServerPacketID.ShowQuestProgress
            Call HandleShowQuestProgress
        
        Case ServerPacketID.ChangeQuestInventorySlot
            Call HandleChangeQuestInventorySlot
            
        Case ServerPacketID.ChangeQuestSlotInfo
            'Call HandleChangeQuestSlotInfo
        
        Case ServerPacketID.UpdateStageSlotProgress
            'Call HandleUpdateStageSlotProgress
            
        Case ServerPacketID.ClearQuestSlot
            'Call HandleClearQuestSlot
        
        Case ServerPacketID.OpenQuestPanel
            'Call HandleOpenQuestPanel
        
        '*******************
        'GM messages
        '*******************
        Case ServerPacketID.SpawnList               ' SPL
            Call HandleSpawnList
        
        Case ServerPacketID.ShowSOSForm             ' RSOS and MSOS
            Call HandleShowSOSForm
            
        Case ServerPacketID.ShowDenounces
            Call HandleShowDenounces
            
        Case ServerPacketID.RecordDetails
            Call HandleRecordDetails
            
        Case ServerPacketID.RecordList
            Call HandleRecordList
            
        Case ServerPacketID.ShowMOTDEditionForm     ' ZMOTD
            Call HandleShowMOTDEditionForm
        
        Case ServerPacketID.ShowGMPanelForm         ' ABPANEL
            Call HandleShowGMPanelForm
        
        Case ServerPacketID.UserNameList            ' LISTUSU
            Call HandleUserNameList
            
        Case ServerPacketID.ShowGuildAlign
            Call HandleShowGuildAlign
        
        Case ServerPacketID.ShowPartyForm
            Call HandleShowPartyForm
        
        Case ServerPacketID.UpdateStrenghtAndDexterity
            Call HandleUpdateStrenghtAndDexterity
            
        Case ServerPacketID.UpdateStrenght
            Call HandleUpdateStrenght
            
        Case ServerPacketID.UpdateDexterity
            Call HandleUpdateDexterity
            
        Case ServerPacketID.AddSlots
            Call HandleAddSlots

        Case ServerPacketID.MultiMessage
            Call HandleMultiMessage
        
        Case ServerPacketID.StopWorking
            Call HandleStopWorking
            
        Case ServerPacketID.CancelOfferItem
            Call HandleCancelOfferItem
            
        Case ServerPacketID.ShowMenu
            Call HandleShowMenu
            
        Case ServerPacketID.StrDextRunningOut
            Call HandleStrDextRunningOut
            
        Case ServerPacketID.ChatPersonalizado
            Call HandleChatPersonalizado

        Case ServerPacketID.TournamentCompetitorList
            Call HandleTournamentCompetitorList
            
        Case ServerPacketID.TournamentConfig
            Call HandleTournamentConfig
        
        Case ServerPacketID.AccountRemoveChar
            Call HandleAccountRemoveChar
        
        Case ServerPacketID.AccountShow
            Call HandleAccountShow
       
        Case ServerPacketID.AccountPersonaje
            Call HandleAccountPersonaje
       
        Case ServerPacketID.AccountQuestion
            Call HandleAccountQuestion
        
        Case ServerPacketID.PunishmentTypeList
            Call HandleGetPunishmentTypeList
            
        Case ServerPacketID.LoginScreenShow
            Call HandleShowLoginScreen
        
        Case ServerPacketID.CloseForm
            Call HandleCloseForm
            
        Case ServerPacketID.EnableBerserker
            Call HandleEnableBerserker
            
        Case ServerPacketID.StartLightTransition
            Call HandleStartLightTransition
                
            
        Case ServerPacketID.OkDueloPublico
            Call HandleOkDueloPublico
            
        Case ServerPacketID.MensajeDuelo
            Call HandleMensajeDuelo
            
        Case ServerPacketID.Retar
            Call HandleRetar
            
        Case ServerPacketID.AccBankChangeSlot
            Call HandleAccBankChangeSlot
            
        Case ServerPacketID.AccBankInit
            Call HandleAccBankInit
            
        Case ServerPacketID.AccBankUpdateGold
            Call HandleAccBankUpdateGold
            
        Case ServerPacketID.AccBankEnd
            Call HandleAccBankEnd
            
        Case ServerPacketID.AccBankRequestPass
            Call HandleAccBankRequestPass
            
        Case ServerPacketID.SendFriend
            Call HandleSendFriend
            
        Case ServerPacketID.RemoveFriend
            Call HandleRemoveFriend
            
        Case ServerPacketID.SetOnlineFriend
            Call HandleSetOnlineFriend
            
        Case ServerPacketID.SendFriendChat
            Call HandleSendFriendChat
            
        Case ServerPacketID.FriendRetires
            Call HandleFriendRetires
            
        Case ServerPacketID.FriendEnters
            Call HandleFriendEnters
            
        Case ServerPacketID.SendRoom
            Call HandleSendRoom
            
        Case ServerPacketID.UpdateProfileName
            Call HandleUpdateProfileName
        
        Case ServerPacketID.StartPresentEffect
            Call HandleStartPresentEffect

        Case ServerPacketID.BlacksmithUpgrades
            Call HandleBlacksmithUpgrades
            
        Case ServerPacketID.CarpenterUpgrades
            Call HandleCarpenterUpgrades
            
        Case ServerPacketID.SendPetList
            Call HandleSendPetList
            
#If SeguridadAlkon Then
        Case Else
            Call HandleIncomingDataEx
#Else
        Case Else
            'ERROR : Abort!
            Exit Sub
#End If
    End Select
    
    #If SeguridadAlkon Then
        Call SockReady
    #End If
    
    
    'Done with this packet, move on to next one
    If incomingData.Length > 0 And Err.Number <> incomingData.NotEnoughDataErrCode Then
        Err.Clear
        Call HandleIncomingData
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleIncomingData de Protocol.bas")
End Sub
Public Sub HandleStartPresentEffect()
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim effectByte As Byte
    Dim effect As PresenterEffectsEnum
    Dim BossText As String
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    effectByte = incomingData.ReadByte

    If effectByte < PresenterEffectsEnum.ENUMSIZE Then
        effect = effectByte
        If effect = PresenterEffectsEnum.BossAppears Then
            If incomingData.Length < 2 Then
                Err.Raise incomingData.NotEnoughDataErrCode
                Exit Sub
            End If
            BossText = incomingData.ReadASCIIString
            EnablePresenterEffect effect, BossText
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleStartPresentEffect de Protocol.bas")
End Sub
Public Sub HandleMultiMessage()
'***************************************************
'Author: Unknown
'Last Modification: 11/16/2010
' 09/28/2010: C4b3z0n - Ahora se le saco la "," a los minutos de distancia del /hogar, ya que a veces quedaba "12,5 minutos y 30segundos"
' 09/21/2010: C4b3z0n - Now the fragshooter operates taking the screen after the change of killed charindex to ghost only if target charindex is visible to the client, else it will take screenshot like before.
' 11/16/2010: Amraphen - Recoded how the FragShooter works.
'***************************************************
On Error GoTo ErrHandler
  
    Dim BodyPart As Byte
    Dim Daño As Integer
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim buffer As New clsByteQueue
 
'Copia el buffer.
Call buffer.CopyBuffer(incomingData)
  
  
With buffer
    Call .ReadByte
    
    Select Case .ReadByte
        Case eMessages.DontSeeAnything
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_NO_VES_NADA_INTERESANTE, 65, 190, 156, False, False, True, eMessageType.Info)
        
        Case eMessages.NPCSwing
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_CRIATURA_FALLA_GOLPE, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.NPCKillUser
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_CRIATURA_MATADO, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.BlockedWithShieldUser
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_RECHAZO_ATAQUE_ESCUDO, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.BlockedWithShieldOther
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_USUARIO_RECHAZO_ATAQUE_ESCUDO, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.UserSwing
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_FALLADO_GOLPE, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.SafeModeOn
            Call frmMain.ControlSM(eSMType.sSafemode, True)
        
        Case eMessages.SafeModeOff
            Call frmMain.ControlSM(eSMType.sSafemode, False)
        
        Case eMessages.ResuscitationSafeOff
            Call frmMain.ControlSM(eSMType.sResucitation, False)
         
        Case eMessages.ResuscitationSafeOn
            Call frmMain.ControlSM(eSMType.sResucitation, True)
        
        Case eMessages.NobilityLost
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PIERDE_NOBLEZA, 255, 0, 0, False, False, True, eMessageType.Info)
        
        Case eMessages.CantUseWhileMeditating
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_USAR_MEDITANDO, 255, 0, 0, False, False, True, eMessageType.Info)
        
        Case eMessages.NPCHitUser
            Select Case .ReadByte()
                Case bCabeza
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_CABEZA & CStr(.ReadInteger()) & "!!", 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bBrazoIzquierdo
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_BRAZO_IZQ & CStr(.ReadInteger()) & "!!", 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bBrazoDerecho
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_BRAZO_DER & CStr(.ReadInteger()) & "!!", 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bPiernaIzquierda
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_PIERNA_IZQ & CStr(.ReadInteger()) & "!!", 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bPiernaDerecha
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_PIERNA_DER & CStr(.ReadInteger()) & "!!", 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bTorso
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_TORSO & CStr(.ReadInteger() & "!!"), 255, 0, 0, True, False, True, eMessageType.combate)
            End Select
        
        Case eMessages.UserHitNPC
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_GOLPE_CRIATURA_1 & CStr(.ReadLong()) & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.UserAttackedSwing
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & charlist(.ReadInteger()).Nombre & MENSAJE_ATAQUE_FALLO, 255, 0, 0, True, False, True, eMessageType.combate)
        
        Case eMessages.UserHittedByUser
            Dim AttackerName As String
            
            AttackerName = GetRawName(charlist(.ReadInteger()).Nombre)
            BodyPart = .ReadByte()
            Daño = .ReadInteger()
            
            Select Case BodyPart
                Case bCabeza
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & AttackerName & MENSAJE_RECIVE_IMPACTO_CABEZA & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bBrazoIzquierdo
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & AttackerName & MENSAJE_RECIVE_IMPACTO_BRAZO_IZQ & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bBrazoDerecho
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & AttackerName & MENSAJE_RECIVE_IMPACTO_BRAZO_DER & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bPiernaIzquierda
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & AttackerName & MENSAJE_RECIVE_IMPACTO_PIERNA_IZQ & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bPiernaDerecha
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & AttackerName & MENSAJE_RECIVE_IMPACTO_PIERNA_DER & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bTorso
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_1 & AttackerName & MENSAJE_RECIVE_IMPACTO_TORSO & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
            End Select
        
        Case eMessages.UserHittedUser

            Dim VictimName As String
            
            VictimName = GetRawName(charlist(.ReadInteger()).Nombre)
            BodyPart = .ReadByte()
            Daño = .ReadInteger()
            
            Select Case BodyPart
                Case bCabeza
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PRODUCE_IMPACTO_1 & VictimName & MENSAJE_PRODUCE_IMPACTO_CABEZA & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bBrazoIzquierdo
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PRODUCE_IMPACTO_1 & VictimName & MENSAJE_PRODUCE_IMPACTO_BRAZO_IZQ & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bBrazoDerecho
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PRODUCE_IMPACTO_1 & VictimName & MENSAJE_PRODUCE_IMPACTO_BRAZO_DER & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bPiernaIzquierda
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PRODUCE_IMPACTO_1 & VictimName & MENSAJE_PRODUCE_IMPACTO_PIERNA_IZQ & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bPiernaDerecha
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PRODUCE_IMPACTO_1 & VictimName & MENSAJE_PRODUCE_IMPACTO_PIERNA_DER & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
                
                Case bTorso
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_PRODUCE_IMPACTO_1 & VictimName & MENSAJE_PRODUCE_IMPACTO_TORSO & Daño & MENSAJE_2, 255, 0, 0, True, False, True, eMessageType.combate)
            End Select
        
        Case eMessages.WorkRequestTarget
            UsingSkill = .ReadByte()
            
            frmMain.MousePointer = 2
            
            Select Case UsingSkill
                Case Magia
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_MAGIA, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
                
                Case Pesca
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_PESCA, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
                
                Case Robar
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_ROBAR, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
                
                Case Talar
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_TALAR, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
                
                Case Mineria
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_MINERIA, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
                
                Case FundirMetal
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_FUNDIRMETAL, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
                
                Case Proyectiles
                    If Autorun_Activado Then
                        CancelAutorun
                    End If
                    Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_PROYECTILES, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
            End Select

        Case eMessages.HaveKilledUser
            Dim KilledUser As Integer
            Dim ELV As Long
            
            KilledUser = .ReadInteger
            ELV = .ReadLong
            
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_HAS_MATADO_A & charlist(KilledUser).Nombre & MENSAJE_22, 255, 0, 0, True, False, True, eMessageType.combate)
            Call AddtoRichTextBox(frmMain.RecTxt(0), charlist(KilledUser).Nombre & MENSAJE_ERA_NIVEL & ELV & ".", 255, 0, 0, True, False, True, eMessageType.combate)
 
            'Sacamos un screenshot si está activado el FragShooter:
            If GameConfig.FragShooter.bShootWhenKill And GameConfig.FragShooter.bEnabled Then
                If ELV > GameConfig.FragShooter.EnemyLevelGreaterThan Then
                    FragShooterNickname = charlist(KilledUser).Nombre
                    FragShooterKilledSomeone = True
                    
                    FragShooterCapturePending = True
                End If
            End If
            
        Case eMessages.UserKill
            Dim KillerUser As Integer
            
            KillerUser = .ReadInteger
            
            Call ShowConsoleMsg(charlist(KillerUser).Nombre & MENSAJE_TE_HA_MATADO, 255, 0, 0, True, False)
            
            'Sacamos un screenshot si está activado el FragShooter:
            If GameConfig.FragShooter.bShootWhenDied And GameConfig.FragShooter.bEnabled Then
                FragShooterNickname = charlist(KillerUser).Nombre
                FragShooterKilledSomeone = False
                
                FragShooterCapturePending = True
            End If
                
        Case eMessages.EarnExp
            'Call ShowConsoleMsg(MENSAJE_HAS_GANADO_EXPE_1 & .ReadLong & MENSAJE_HAS_GANADO_EXPE_2, 255, 0, 0, True, False)
        
        Case eMessages.GoHome
            Dim Distance As Byte
            Dim Hogar As String
            Dim Tiempo As Integer
            Dim msg As String
            
            Distance = .ReadByte
            Tiempo = .ReadInteger
            Hogar = .ReadASCIIString
            
            If Tiempo >= 60 Then
                If Tiempo Mod 60 = 0 Then
                    msg = Tiempo / 60 & " minuto" & IIf(Tiempo = 60, ".", "s.")
                Else
                    msg = CInt(Tiempo \ 60) & " minuto" & IIf(Tiempo = 60, "s", "") & " y " & Tiempo Mod 60 & " segundos."  'Agregado el CInt() asi el número no es con , [C4b3z0n - 09/28/2010]
                End If
            Else
                msg = Tiempo & " segundos."
            End If
            
            Call ShowConsoleMsg("Te encuentras a " & Distance & " mapa" & IIf(Distance = 1, "", "s") & " de la " & Hogar & ", este viaje durará " & msg, 255, 0, 0, True)
            Traveling = True
        
        Case eMessages.FinishHome
            Call ShowConsoleMsg(MENSAJE_HOGAR, 255, 255, 255)
            Traveling = False
        
        Case eMessages.CancelGoHome
            Call ShowConsoleMsg(MENSAJE_HOGAR_CANCEL, 255, 0, 0, True)
            Traveling = False
    End Select
        Call incomingData.CopyBuffer(buffer)
End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleMultiMessage de Protocol.bas")
End Sub



''
' Handles the Logged message.

Private Sub HandleLogged()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 20/06/2014 (D'Artagnan)
'20/06/2014: D'Artagnan - Clean account session token.
'***************************************************
On Error GoTo ErrHandler
  
    
    'Check if the packet is complete
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    ' Variable initialization
    UserClase = incomingData.ReadByte
    EngineRun = True
    Nombres = eNombresView.Fixed
    bRain = False
    
    ' Clean account session token.
    Acc_Data.Acc_Token = vbNullString
    
    'Reinicia el array de salas de chat
    ReDim ChatRoom(1 To 1) As clsChatRoom
    Set ChatRoom(1) = New clsChatRoom
    
    'Set connected state
    Call SetConnected
    
    If bShowTutorial Then frmTutorial.Show vbModeless
    
    'Show tip
    If tipf = "1" And PrimeraVez Then
        Call CargarTip
        frmtip.Visible = True
        PrimeraVez = False
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleLogged de Protocol.bas")
End Sub

''
' Handles the RemoveDialogs message.

Private Sub HandleRemoveDialogs()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Call Dialogos.RemoveAllDialogs
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleRemoveDialogs de Protocol.bas")
End Sub

''
' Handles the RemoveCharDialog message.

Private Sub HandleRemoveCharDialog()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Check if the packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Call Dialogos.RemoveDialog(incomingData.ReadInteger())
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleRemoveCharDialog de Protocol.bas")
End Sub

''
' Handles the NavigateToggle message.

Private Sub HandleNavigateToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    'charlist(UserCharIndex).IsSailing = Not charlist(UserCharIndex).IsSailing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleNavigateToggle de Protocol.bas")
End Sub

''
' Handles the Disconnect message.

Private Sub HandleDisconnect()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    
    'Remove packet ID
    Call incomingData.ReadByte
    
        'Close connection
    #If UsarWrench = 1 Then
        frmMain.Socket1.Disconnect
    #Else
        If frmMain.Winsock1.State <> sckClosed Then
            frmMain.Winsock1.Close
        End If
    #End If
    ResetAllInfo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleDisconnect de Protocol.bas")
End Sub

''
' Handles the CommerceEnd message.

Private Sub HandleCommerceEnd()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Set InvComUsu = Nothing
    Set InvComNpc = Nothing
    
    'Hide form
    Unload frmComerciar
    
    'Reset vars
    Comerciando = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCommerceEnd de Protocol.bas")
End Sub

''
' Handles the BankEnd message.

Private Sub HandleBankEnd()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Set InvBanco(0) = Nothing
    Set InvBanco(1) = Nothing
    
    Unload frmBancoObj
    Comerciando = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBankEnd de Protocol.bas")
End Sub

''
' Handles the CommerceInit message.

Private Sub HandleCommerceInit()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Set InvComUsu = New clsGraphicalInventory
    Set InvComNpc = New clsGraphicalInventory
    
    ' Initialize commerce inventories
    Call InvComUsu.Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciar.picInvUser, Inventario.MaxObjs, , , , , , , , , True, _
                              eMoveType.Inventory, InvComNpc)
    Call InvComNpc.Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciar.picInvNpc, MAX_NPC_INVENTORY_SLOTS, , , , , , , , , True, _
                              eMoveType.target, InvComUsu)
Set InvComUsu.dropInventory = InvComNpc
Set InvComNpc.dropInventory = InvComUsu

    'Fill user inventory
    For I = 1 To MAX_INVENTORY_SLOTS
        If Inventario.ObjIndex(I) <> 0 Then
            With Inventario
                Call InvComUsu.SetItem(I, .ObjIndex(I), _
                    .Amount(I), .Equipped(I), .grhIndex(I), _
                    .OBJType(I), .MaxHit(I), .MinHit(I), .MaxDef(I), .MinDef(I), _
                    .Valor(I), .ItemName(I), 0, .canUse(I))
            End With
        End If
    Next I
    
    ' Fill Npc inventory
    For I = 1 To MAX_NPC_INVENTORY_SLOTS
        If NPCInventory(I).ObjIndex <> 0 Then
            With NPCInventory(I)
                Call InvComNpc.SetItem(I, .ObjIndex, _
                    .Amount, 0, .grhIndex, _
                    .OBJType, .MaxHit, .MinHit, .MaxDef, .MinDef, _
                    .Valor, .Name, 0, .canUse)
            End With
        End If
    Next I
    
    'Set state and show form
    Comerciando = True
    frmComerciar.Show , frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCommerceInit de Protocol.bas")
End Sub

''
' Handles the BankInit message.

Private Sub HandleBankInit()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim BankGold As Long
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Set InvBanco(0) = New clsGraphicalInventory
    Set InvBanco(1) = New clsGraphicalInventory
    
    BankGold = incomingData.ReadLong
    Call InvBanco(0).Initialize(Mod_SimpleRender.simpleRenderFactory, frmBancoObj.PicBancoInv, MAX_BANCOINVENTORY_SLOTS, , , , , , , , , True, _
                                eMoveType.target, InvBanco(1))

    Call InvBanco(1).Initialize(Mod_SimpleRender.simpleRenderFactory, frmBancoObj.PicInv, Inventario.MaxObjs, , , , , , , , , True, _
                                eMoveType.Inventory, InvBanco(0))
    
    For I = 1 To Inventario.MaxObjs
        With Inventario
            Call InvBanco(1).SetItem(I, .ObjIndex(I), _
                .Amount(I), .Equipped(I), .grhIndex(I), _
                .OBJType(I), .MaxHit(I), .MinHit(I), .MaxDef(I), .MinDef(I), _
                .Valor(I), .ItemName(I), 0, .canUse(I))
        End With
    Next I
    
    For I = 1 To MAX_BANCOINVENTORY_SLOTS
        With UserBancoInventory(I)
            Call InvBanco(0).SetItem(I, .ObjIndex, _
                .Amount, .Equipped, .grhIndex, _
                .OBJType, .MaxHit, .MinHit, .MaxDef, .MinDef, _
                .Valor, .Name, 0, .canUse)
        End With
    Next I
    
    'Set state and show form
    Comerciando = True
    
    frmBancoObj.lblUserGld.Caption = BankGold
    
    frmBancoObj.Show , frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBankInit de Protocol.bas")
End Sub

''
' Handles the UserCommerceInit message.

Private Sub HandleUserCommerceInit()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
    
  
    'Remove packet ID
    Call buffer.ReadByte
    
    TradingUserName = buffer.ReadASCIIString
    
    Call incomingData.CopyBuffer(buffer)
    
    Set InvComUsu = New clsGraphicalInventory
    Set InvOfferComUsu(0) = New clsGraphicalInventory
    Set InvOfferComUsu(1) = New clsGraphicalInventory
    Set InvOroComUsu(0) = New clsGraphicalInventory
    Set InvOroComUsu(1) = New clsGraphicalInventory
    Set InvOroComUsu(2) = New clsGraphicalInventory
    
    ' Initialize commerce inventories
    Call InvComUsu.Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciarUsu.picInvComercio, Inventario.MaxObjs)
    Call InvOfferComUsu(0).Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciarUsu.picInvOfertaProp, INV_OFFER_SLOTS)
    
    Call InvOfferComUsu(1).Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciarUsu.picInvOfertaOtro, INV_OFFER_SLOTS)
    Call InvOroComUsu(0).Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciarUsu.picInvOroProp, INV_GOLD_SLOTS, , TilePixelWidth * 2, TilePixelHeight, TilePixelWidth / 2, , , , True)
    Call InvOroComUsu(1).Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciarUsu.picInvOroOfertaProp, INV_GOLD_SLOTS, , TilePixelWidth * 2, TilePixelHeight, TilePixelWidth / 2, , , , True)
    Call InvOroComUsu(2).Initialize(Mod_SimpleRender.simpleRenderFactory, frmComerciarUsu.picInvOroOfertaOtro, INV_GOLD_SLOTS, , TilePixelWidth * 2, TilePixelHeight, TilePixelWidth / 2, , , , True)


    'Fill user inventory
    For I = 1 To MAX_INVENTORY_SLOTS
        If Inventario.ObjIndex(I) <> 0 Then
            With Inventario
                Call InvComUsu.SetItem(I, .ObjIndex(I), _
                    .Amount(I), .Equipped(I), .grhIndex(I), _
                    .OBJType(I), .MaxHit(I), .MinHit(I), .MaxDef(I), .MinDef(I), _
                    .Valor(I), .ItemName(I), 0, .canUse(I))
            End With
        End If
    Next I

    ' Inventarios de oro
    Call InvOroComUsu(0).SetItem(1, ORO_INDEX, UserGLD, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Oro", 0, True)
    Call InvOroComUsu(1).SetItem(1, ORO_INDEX, 0, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Oro", 0, True)
    Call InvOroComUsu(2).SetItem(1, ORO_INDEX, 0, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Oro", 0, True)


    'Set state and show form
    Comerciando = True
    Call frmComerciarUsu.Show(vbModeless, frmMain)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUserCommerceInit de Protocol.bas")
End Sub

''
' Handles the UserCommerceEnd message.

Private Sub HandleUserCommerceEnd()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Set InvComUsu = Nothing
    Set InvOroComUsu(0) = Nothing
    Set InvOroComUsu(1) = Nothing
    Set InvOroComUsu(2) = Nothing
    Set InvOfferComUsu(0) = Nothing
    Set InvOfferComUsu(1) = Nothing
    
    'Destroy the form and reset the state
    Unload frmComerciarUsu
    Comerciando = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUserCommerceEnd de Protocol.bas")
End Sub

''
' Handles the UserOfferConfirm message.
Private Sub HandleUserOfferConfirm()
'***************************************************
'Author: ZaMa
'Last Modification: 14/12/2009
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    With frmComerciarUsu
        ' Now he can accept the offer or reject it
        .HabilitarAceptarRechazar True
        
        .PrintCommerceMsg TradingUserName & " ha confirmado su oferta!", FontTypeNames.FONTTYPE_CONSE
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUserOfferConfirm de Protocol.bas")
End Sub

''
' Handles the ShowBlacksmithForm message.

Private Sub HandleShowBlacksmithForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    If frmMain.macrotrabajo.Enabled And (MacroBltIndex > 0) Then
        Call WriteCraftItem(MacroStation, MacroBltIndex)
    Else
        Call frmCraft.Initialize(0)
        frmCraft.Show , frmMain
        MirandoHerreria = True
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowBlacksmithForm de Protocol.bas")
End Sub

''
' Handles the ShowCarpenterForm message.

Private Sub HandleShowCarpenterForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    If frmMain.macrotrabajo.Enabled And (MacroBltIndex > 0) Then
        Call WriteCraftItem(MacroStation, MacroBltIndex)
    Else
        Call frmCraft.Initialize(1)
        frmCraft.Show , frmMain
        MirandoCarpinteria = True
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowCarpenterForm de Protocol.bas")
End Sub

''
' Handles the UpdateSta message.

Private Sub HandleUpdateSta()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserMinSTA = incomingData.ReadInteger()
    
    frmMain.lblEnergia = UserMinSTA & "/" & UserMaxSTA
    Call frmMain.UpdateStaBar
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateSta de Protocol.bas")
End Sub

''
' Handles the UpdateMana message.

Private Sub HandleUpdateMana()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserMinMAN = incomingData.ReadInteger()
    
    frmMain.lblMana = UserMinMAN & "/" & UserMaxMAN
    Call frmMain.UpdateManBar
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateMana de Protocol.bas")
End Sub

''
' Handles the UpdateHP message.

Private Sub HandleUpdateHP()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserMinHP = incomingData.ReadInteger()
    
    frmMain.lblVida = UserMinHP & "/" & UserMaxHP
    Call frmMain.UpdateHPBar
    
    'Is the user alive??
    If UserMinHP = 0 Then
        
        
        ' Start the grayscale transition
        If UserEstado <> 1 Then
            Call GoGhost
        End If
        
        UserEstado = 1
        
        If frmMain.TrainingMacro Then Call frmMain.DesactivarMacroHechizos
        If frmMain.macrotrabajo Then Call frmMain.DesactivarMacroTrabajo
    Else
        
        ' Disable the grayscale
        If DeathEffect.State <> DeathEffectStates.ToAlive And UserEstado <> 0 Then
            Call GoAlive
        End If
    
        UserEstado = 0
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateHP de Protocol.bas")
End Sub

Private Sub HandleUpdateChallenge()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 12 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim Amount_gold As Long
    Dim Maxim_dead As Byte
    
    Dim Event_time As Byte
    Dim Time_start As Byte
    Dim Event_map As Byte
    
    Dim Invisibility As Byte
    Dim Resucitar As Byte
    Dim Elementary As Byte
    
    
    'Get data and update form
    Amount_gold = incomingData.ReadLong()
    Maxim_dead = incomingData.ReadByte()
    
    Event_time = incomingData.ReadByte()
    Time_start = incomingData.ReadByte()
    Event_map = incomingData.ReadByte()
    
    Invisibility = incomingData.ReadByte()
    Resucitar = incomingData.ReadByte()
    Elementary = incomingData.ReadByte()
    
    frmGuildWar.Info.Caption = "Oro: " & Amount_gold & vbCrLf _
                               & "Maximo muertes: " & Maxim_dead & vbCrLf _
                               & "Tiempo evento: " & Event_time & vbCrLf _
                               & "Mapa evento: " & Event_map & vbCrLf _
                               & "Invisibilidad: " & Invisibility & vbCrLf _
                               & "Resucitar: " & Resucitar & vbCrLf _
                               & "Elementales: " & Elementary
                               
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateChallenge de Protocol.bas")
End Sub

'paquete para todos los usuarios del desafio, se muestran en pantalla
Private Sub HandleUpdateChallengeStat()
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    ' Uncomment this
    'With Desafio
    '    .Arena = incomingData.ReadByte()
    '    .Oro = incomingData.ReadLong()
    '
    '    .Maxim_dead = incomingData.ReadByte()
    '    .Event_time = incomingData.ReadByte()
    '
    '    .Time_start = incomingData.ReadByte()
    '    .Event_map = incomingData.ReadByte()
    '
    '    .Invisibility = incomingData.ReadByte()
    '    .Resucitar = incomingData.ReadByte()
    '    .Elementary = incomingData.ReadByte()
    '
    '    .Team = incomingData.ReadByte()
    '    .Point(1) = incomingData.ReadByte()
    '    .Point(2) = incomingData.ReadByte()
    'End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateChallengeStat de Protocol.bas")
End Sub

Private Function Activated(ByVal value As Byte) As String
On Error GoTo ErrHandler
  
    If value = 0 Then
        Activated = "No permitido"
    Else
        Activated = "Permitido"
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Activated de Protocol.bas")
End Function

''
' Handles the UpdateGold message.

Private Sub HandleUpdateGold()
'***************************************************
'Autor: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 10/01/2016
'Last Modified By: Anagrama
'- 08/14/07: Tavo - Added GldLbl color variation depending on User Gold and Level
'- 09/21/10: C4b3z0n - Modified color change of gold ONLY if the player's level is greater than 12 (NOT newbie).
'- 10/01/2016: Anagrama - Now the color changes even if the user is newbie.
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserGLD = incomingData.ReadLong()
    
    If UserGLD >= CLng(UserLvl) * 10000 Then
        'Changes color
        frmMain.GldLbl.ForeColor = &HFF& 'Red
    Else
        'Changes color
        frmMain.GldLbl.ForeColor = &HFFFF& 'Yellow
    End If
    
    frmMain.GldLbl.Caption = UserGLD
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateGold de Protocol.bas")
End Sub

''
' Handles the UpdateBankGold message.

Private Sub HandleUpdateBankGold()
'***************************************************
'Autor: ZaMa
'Last Modification: 14/12/2009
'
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    frmBancoObj.lblUserGld.Caption = incomingData.ReadLong
    If frmBancoObj.Visible = False Then
        Unload frmBancoObj
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateBankGold de Protocol.bas")
End Sub

''
' Handles the UpdateExp message.

Private Sub HandleUpdateExp()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserExp = incomingData.ReadLong()
    frmMain.lblExp.Caption = "Exp: " & UserExp & "/" & UserPasarNivel
    If UserPasarNivel = 0 Then
        frmMain.lblPorcLvl.Caption = "[0%]"
    Else
        frmMain.lblPorcLvl.Caption = "[" & Round(CDbl(UserExp) * CDbl(100) / CDbl(UserPasarNivel), 2) & "%]"
    End If
    Dim bWidth As Byte

    If UserPasarNivel > 0 Then _
        bWidth = (((UserExp / 100) / (UserPasarNivel / 100)) * 138)
        
    frmMain.shpExp.Width = 138 - bWidth
    frmMain.shpExp.Left = 611 + (138 - frmMain.shpExp.Width)
    
    frmMain.shpExp.Visible = (bWidth <> 138)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateExp de Protocol.bas")
End Sub

''
' Handles the UpdateStrenghtAndDexterity message.

Private Sub HandleUpdateStrenghtAndDexterity()
'***************************************************
'Author: Budi
'Last Modification: 11/26/09
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserFuerza = incomingData.ReadByte
    UserAgilidad = incomingData.ReadByte
    frmMain.lblStrg.Caption = UserFuerza
    frmMain.lblDext.Caption = UserAgilidad
    
    frmMain.tmrBlink.Enabled = False
    
    frmMain.lblStrg.ForeColor = getStrenghtColor(UserFuerza)
    frmMain.lblDext.ForeColor = getDexterityColor(UserAgilidad)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateStrenghtAndDexterity de Protocol.bas")
End Sub

' Handles the UpdateStrenghtAndDexterity message.

Private Sub HandleUpdateStrenght()
'***************************************************
'Author: Budi
'Last Modification: 11/26/09
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserFuerza = incomingData.ReadByte
    frmMain.lblStrg.Caption = UserFuerza
    frmMain.lblStrg.ForeColor = getStrenghtColor(UserFuerza)
    
    If frmMain.tmrBlink.Enabled Then
        frmMain.lblDext.ForeColor = getDexterityColor(UserAgilidad)
    End If
    
    frmMain.tmrBlink.Enabled = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateStrenght de Protocol.bas")
End Sub

' Handles the UpdateStrenghtAndDexterity message.

Private Sub HandleUpdateDexterity()
'***************************************************
'Author: Budi
'Last Modification: 11/26/09
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Get data and update form
    UserAgilidad = incomingData.ReadByte
    frmMain.lblDext.Caption = UserAgilidad
    frmMain.lblDext.ForeColor = getDexterityColor(UserAgilidad)
    
    If frmMain.tmrBlink.Enabled Then
        frmMain.lblStrg.ForeColor = getStrenghtColor(UserFuerza)
    End If
    
    frmMain.tmrBlink.Enabled = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateDexterity de Protocol.bas")
End Sub

''
' Handles the ChangeMap message.
Private Sub HandleChangeMap()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    UserMap = incomingData.ReadInteger()
    
'TODO: Once on-the-fly editor is implemented check for map version before loading....
'For now we just drop it
    Call incomingData.ReadInteger
        
#If SeguridadAlkon Then
    Call InitMI
#End If
    
    If FileExist(DirMapas & "Mapa" & UserMap & ".map", vbNormal) Then
        Call SwitchMap(UserMap)
        ' Is it raining?
        If bRain Then
            ' Is it an underground map? If yes, can't rain there!
            If bLluvia(UserMap) = 0 Then
                Call Audio.StopWave(RainBufferIndex)
                RainBufferIndex = 0
                frmMain.IsPlaying = PlayLoop.plNone
                Call Mod_Weather.ResetWeather
             
            Else
                
                Call Mod_Weather.SetWeather(RAIN)
            End If
        End If
    Else
        'no encontramos el mapa en el hd
        MsgBox "Error en los mapas, algún archivo ha sido modificado o esta dañado."
        
        Call CloseClient
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeMap de Protocol.bas")
End Sub

''
' Handles the PosUpdate message.

Private Sub HandlePosUpdate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    'Remove char from old position
    If MapData(UserPos.x, UserPos.y).CharIndex = UserCharIndex Then
        MapData(UserPos.x, UserPos.y).CharIndex = 0
    End If
    
    'Set new pos
    UserPos.x = incomingData.ReadByte()
    UserPos.y = incomingData.ReadByte()
    
    'Set char
    MapData(UserPos.x, UserPos.y).CharIndex = UserCharIndex
    charlist(UserCharIndex).Pos = UserPos
    
    'Are we under a roof?
    bTecho = IIf(MapData(UserPos.x, UserPos.y).Trigger = 1 Or _
            MapData(UserPos.x, UserPos.y).Trigger = 2 Or _
            MapData(UserPos.x, UserPos.y).Trigger = 4, True, False)
                
    'Update pos label
    frmMain.Coord.Caption = UserMap & " X: " & UserPos.x & " Y: " & UserPos.y
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandlePosUpdate de Protocol.bas")
End Sub

''
' Handles the ChatOverHead message.

Private Sub HandleChatOverHead()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 8 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim chat As String
    Dim CharIndex As Integer
    Dim r As Byte
    Dim g As Byte
    Dim b As Byte
    
    chat = buffer.ReadASCIIString()
    CharIndex = buffer.ReadInteger()
    
    r = buffer.ReadByte()
    g = buffer.ReadByte()
    b = buffer.ReadByte()
    
    Call incomingData.CopyBuffer(buffer)
    
    Dim color As tDDEXRGBA
    With color
        .r = r
        .g = g
        .b = b
        .a = 255
    End With
    
    'Only add the chat if the character exists (a CharacterRemove may have been sent to the PC / NPC area before the buffer was flushed)
    If charlist(CharIndex).active Then _
        Call Dialogos.CreateDialog(Trim$(chat), CharIndex, color)
        
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing
    
    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ChatPersonalizado message.

Private Sub HandleChatPersonalizado()
'***************************************************
'Author: Juan Dalmasso (CHOTS)
'Last Modification: 11/06/2011
'***************************************************
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim chat As String
    Dim CharIndex As Integer
    Dim TIPO As Byte

    
    chat = buffer.ReadASCIIString()
    CharIndex = buffer.ReadInteger()
    
    TIPO = buffer.ReadByte()

    Call incomingData.CopyBuffer(buffer)
    
    'Only add the chat if the character exists (a CharacterRemove may have been sent to the PC / NPC area before the buffer was flushed)
    If charlist(CharIndex).active Then _
        Call Dialogos.CreateDialog(Trim$(chat), CharIndex, Color_to_RGBA(RGB(ColoresDialogos(TIPO).r, ColoresDialogos(TIPO).g, ColoresDialogos(TIPO).b)))
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing
    
    If Error <> 0 Then _
        Err.Raise Error
End Sub
Private Sub HandleConsoleMessage()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 12/05/11
'D'Artagnan: Agrego la división de consolas
'***************************************************
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim chat As String
    Dim FontIndex As Integer
    Dim MessageType As eMessageType
    Dim str As String
    Dim r As Byte
    Dim g As Byte
    Dim b As Byte
    
    chat = buffer.ReadASCIIString()
    FontIndex = buffer.ReadByte()
    MessageType = buffer.ReadByte()
    
    Call incomingData.CopyBuffer(buffer)
    
    If InStr(1, chat, "~") Then
        str = ReadField(2, chat, 126)
            If Val(str) > 255 Then
                r = 255
            Else
                r = Val(str)
            End If
            
            str = ReadField(3, chat, 126)
            If Val(str) > 255 Then
                g = 255
            Else
                g = Val(str)
            End If
            
            str = ReadField(4, chat, 126)
            If Val(str) > 255 Then
                b = 255
            Else
                b = Val(str)
            End If
        
        Call AddtoRichTextBox(frmMain.RecTxt(0), Left$(chat, InStr(1, chat, "~") - 1), r, g, b, Val(ReadField(5, chat, 126)) <> 0, Val(ReadField(6, chat, 126)) <> 0, , MessageType)
    Else
        If FontIndex = FontTypeNames.FONTTYPE_PARTY Then 'CHOTS | Mensajes personalizados de Party
            Call AddtoRichTextBox(frmMain.RecTxt(0), chat, ColoresDialogos(3).r, ColoresDialogos(3).g, ColoresDialogos(3).b, False, False, , MessageType)
        Else
            With FontTypes(FontIndex)
                Call AddtoRichTextBox(frmMain.RecTxt(0), chat, .red, .green, .blue, .bold, .italic, , MessageType)
            End With
        End If
        
        ' Para no perder el foco cuando chatea por party
        If FontIndex = FontTypeNames.FONTTYPE_PARTY Then
            If MirandoParty Then frmParty.SendTxt.SetFocus
        End If
    End If
'    Call checkText(chat)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the GuildChat message.

Private Sub HandleGuildChat()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 12/05/11 (D'Artagnan)
'Mensajes de clan van a la consola guild
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim chat As String
    Dim IsMOTD As Boolean
    Dim str As String
    Dim r As Byte
    Dim g As Byte
    Dim b As Byte
    
    chat = buffer.ReadASCIIString()
    IsMOTD = buffer.ReadBoolean()
    
    Call incomingData.CopyBuffer(buffer)
    
    If Not DialogosClanes.Activo Then
        If InStr(1, chat, "~") Then
            str = ReadField(2, chat, 126)
            If Val(str) > 255 Then
                r = 255
            Else
                r = Val(str)
            End If
            
            str = ReadField(3, chat, 126)
            If Val(str) > 255 Then
                g = 255
            Else
                g = Val(str)
            End If
            
            str = ReadField(4, chat, 126)
            If Val(str) > 255 Then
                b = 255
            Else
                b = Val(str)
            End If
            
            If IsMOTD = True Then
                Call AddtoRichTextBox(frmMain.RecTxt(0), Left$(chat, InStr(1, chat, "~") - 1), r, g, b, Val(ReadField(5, chat, 126)) <> 0, Val(ReadField(6, chat, 126)) <> 0, , eMessageType.m_MOTD)
            Else
                Call AddtoRichTextBox(frmMain.RecTxt(0), Left$(chat, InStr(1, chat, "~") - 1), r, g, b, Val(ReadField(5, chat, 126)) <> 0, Val(ReadField(6, chat, 126)) <> 0, , eMessageType.Guild)
            End If
        Else
            With FontTypes(FontTypeNames.FONTTYPE_GUILDMSG)
                If IsMOTD = True Then
                    Call AddtoRichTextBox(frmMain.RecTxt(0), chat, ColoresDialogos(2).r, ColoresDialogos(2).g, ColoresDialogos(2).b, .bold, .italic, , eMessageType.m_MOTD)
                Else
                    Call AddtoRichTextBox(frmMain.RecTxt(0), chat, ColoresDialogos(2).r, ColoresDialogos(2).g, ColoresDialogos(2).b, .bold, .italic, , eMessageType.Guild)
                End If
            End With
        End If
    Else
        Call DialogosClanes.PushBackText(ReadField(1, chat, 126))
    End If
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ConsoleMessage message.

Private Sub HandleCommerceChat()
'***************************************************
'Author: ZaMa
'Last Modification: 03/12/2009
'
'***************************************************
    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim chat As String
    Dim FontIndex As Integer
    Dim str As String
    Dim r As Byte
    Dim g As Byte
    Dim b As Byte
    
    chat = buffer.ReadASCIIString()
    FontIndex = buffer.ReadByte()
    
    Call incomingData.CopyBuffer(buffer)
    
    If InStr(1, chat, "~") Then
        str = ReadField(2, chat, 126)
            If Val(str) > 255 Then
                r = 255
            Else
                r = Val(str)
            End If
            
            str = ReadField(3, chat, 126)
            If Val(str) > 255 Then
                g = 255
            Else
                g = Val(str)
            End If
            
            str = ReadField(4, chat, 126)
            If Val(str) > 255 Then
                b = 255
            Else
                b = Val(str)
            End If
            
        Call AddtoRichTextBox(frmComerciarUsu.CommerceConsole, Left$(chat, InStr(1, chat, "~") - 1), r, g, b, Val(ReadField(5, chat, 126)) <> 0, Val(ReadField(6, chat, 126)) <> 0)
    Else
        With FontTypes(FontIndex)
            Call AddtoRichTextBox(frmComerciarUsu.CommerceConsole, chat, .red, .green, .blue, .bold, .italic)
        End With
    End If
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowMessageBox message.

Private Sub HandleShowMessageBox()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    Dim tmpString As String
    tmpString = buffer.ReadASCIIString()
    Call incomingData.CopyBuffer(buffer)
    frmMensaje.msg.Caption = tmpString
    frmMensaje.Show
   
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the UserIndexInServer message.

Private Sub HandleUserIndexInServer()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    UserIndex = incomingData.ReadInteger()
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUserIndexInServer de Protocol.bas")
End Sub

''
' Handles the UserCharIndexInServer message.

Private Sub HandleUserCharIndexInServer()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    UserCharIndex = incomingData.ReadInteger()
    UserPos = charlist(UserCharIndex).Pos
    
    'Are we under a roof?
    bTecho = IIf(MapData(UserPos.x, UserPos.y).Trigger = 1 Or _
            MapData(UserPos.x, UserPos.y).Trigger = 2 Or _
            MapData(UserPos.x, UserPos.y).Trigger = 4, True, False)

    frmMain.Coord.Caption = UserMap & " X: " & UserPos.x & " Y: " & UserPos.y
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUserCharIndexInServer de Protocol.bas")
End Sub

''
' Handles the CharacterCreate message.

Private Sub HandleCharacterCreate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 17/09/14
'
'17/09/14: D'Artagnan - Hostile and merchant attributes.
'***************************************************
    If incomingData.Length < 28 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim CharIndex As Integer
    Dim Body As Integer
    Dim Head As Integer
    Dim Heading As E_Heading
    Dim x As Byte
    Dim y As Byte
    Dim weapon As Integer
    Dim shield As Integer
    Dim helmet As Integer
    Dim privs As Integer
    Dim NickColor As Byte
    Dim NpcNumber As Integer
    
    CharIndex = buffer.ReadInteger()
    Body = buffer.ReadInteger()
    Head = buffer.ReadInteger()
    Heading = buffer.ReadByte()
    x = buffer.ReadByte()
    y = buffer.ReadByte()
    weapon = buffer.ReadInteger()
    shield = buffer.ReadInteger()
    helmet = buffer.ReadInteger()

    With charlist(CharIndex)
        Call SetCharacterFx(CharIndex, buffer.ReadInteger(), buffer.ReadInteger())
        
        .Nombre = buffer.ReadASCIIString()
        NickColor = buffer.ReadByte()
        
        If (NickColor And eNickColor.ieCriminal) <> 0 Then
            .Criminal = 1
        Else
            .Criminal = 0
        End If
        
        .Atacable = (NickColor And eNickColor.ieAtacable) <> 0
        
        privs = buffer.ReadByte()
        
        If privs <> 0 Then
            'If the player belongs to a council AND is an admin, only whos as an admin
            If (privs And PlayerType.ChaosCouncil) <> 0 And (privs And PlayerType.User) = 0 Then
                privs = privs Xor PlayerType.ChaosCouncil
            End If
            
            If (privs And PlayerType.RoyalCouncil) <> 0 And (privs And PlayerType.User) = 0 Then
                privs = privs Xor PlayerType.RoyalCouncil
            End If
            
            'If the player is a RM, ignore other flags
            If privs And PlayerType.RoleMaster Then
                privs = PlayerType.RoleMaster
            End If
            
            'Log2 of the bit flags sent by the server gives our numbers ^^
            .priv = log(privs) / log(2)
        Else
            .priv = 0
        End If
        
        .bHostile = buffer.ReadBoolean()
        .bMerchant = buffer.ReadBoolean()
        .IsSailing = buffer.ReadBoolean()
        .NpcNumber = buffer.ReadInteger()
        
        If .Nombre = "Nightw <Game Masters>" Then
            Debug.Print ""
        End If
        
    End With
    Call incomingData.CopyBuffer(buffer)
    
    Call MakeChar(CharIndex, Body, Head, Heading, x, y, weapon, shield, helmet)
    
    Call RefreshAllChars
    
    Exit Sub
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

Private Sub HandleCharacterChangeNick()
'***************************************************
'Author: Budi
'Last Modification: 07/23/09
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 6 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
    'Remove packet id
    
    Call buffer.ReadByte
    
    Dim CharIndex As Integer
    Dim tmpString As String
    CharIndex = buffer.ReadInteger
    tmpString = buffer.ReadASCIIString()
    Call incomingData.CopyBuffer(buffer)
    
    charlist(CharIndex).Nombre = tmpString
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCharacterChangeNick de Protocol.bas")
End Sub

''
' Handles the CharacterRemove message.

Private Sub HandleCharacterRemove()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim CharIndex As Integer
    
    CharIndex = incomingData.ReadInteger()
    
    Call EraseChar(CharIndex)
    Call RefreshAllChars
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCharacterRemove de Protocol.bas")
End Sub

''
' Handles the CharacterMove message.

Private Sub HandleCharacterMove()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim CharIndex As Integer
    Dim x As Byte
    Dim y As Byte
    
    CharIndex = incomingData.ReadInteger()
    x = incomingData.ReadByte()
    y = incomingData.ReadByte()
    
    With charlist(CharIndex)
        If .fx(0).FxIndex >= 40 And .fx(0).FxIndex <= 49 Then   'If it's meditating, we remove the FX
            .fx(0).FxIndex = 0
        End If
        
        ' Play steps sounds if the user is not an admin of any kind
        If .priv <> 1 And .priv <> 2 And .priv <> 3 And .priv <> 5 And .priv <> 25 Then
            Call DoPasosFx(CharIndex)
        End If
    End With
    
    Call MoveCharbyPos(CharIndex, x, y)
    
    Call RefreshAllChars
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCharacterMove de Protocol.bas")
End Sub

''
' Handles the ForceCharMove message.

Private Sub HandleForceCharMove()
On Error GoTo ErrHandler
  
    
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim Direccion As Byte
    
    Direccion = incomingData.ReadByte()

    Call MoveCharbyHead(UserCharIndex, Direccion)
    Call MoveScreen(Direccion)
    
    Call RefreshAllChars
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleForceCharMove de Protocol.bas")
End Sub

''
' Handles the CharacterChange message.

Private Sub HandleCharacterChange()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 21/09/2010 - C4b3z0n
'25/08/2009: ZaMa - Changed a variable used incorrectly.
'21/09/2010: C4b3z0n - Added code for FragShooter. If its waiting for the death of certain UserIndex, and it dies, then the capture of the screen will occur.
'28/09/2016: Loopzer - Try to read all data then execute
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 18 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim CharIndex As Integer
    Dim tempint As Integer
    Dim headIndex As Integer
    Dim FxIndex As Integer
    Dim FxLoops As Integer
    
    CharIndex = incomingData.ReadInteger()
    
    With charlist(CharIndex)
        tempint = incomingData.ReadInteger()
        
        If tempint < LBound(BodyData()) Or tempint > UBound(BodyData()) Then
            tempint = Not tempint
            InitGrh .Body.Walk(1), tempint
            InitGrh .Body.Walk(2), tempint
            InitGrh .Body.Walk(3), tempint
            InitGrh .Body.Walk(4), tempint
        Else
            .Body = BodyData(tempint)
            .iBody = tempint
        End If
        
        
        headIndex = incomingData.ReadInteger()
        
        If headIndex < LBound(HeadData()) Or headIndex > UBound(HeadData()) Then
            .Head = HeadData(0)
            .iHead = 0
        Else
            .Head = HeadData(headIndex)
            .iHead = headIndex
        End If
        
        .muerto = (headIndex = CASPER_HEAD)
        
        .Heading = incomingData.ReadByte()
        
        tempint = incomingData.ReadInteger()
        If tempint <> 0 Then .Arma = WeaponAnimData(tempint)
        
        tempint = incomingData.ReadInteger()
        If tempint <> 0 Then .Escudo = ShieldAnimData(tempint)
        
        tempint = incomingData.ReadInteger()
        If tempint <> 0 Then .Casco = CascoAnimData(tempint)
        
        FxIndex = incomingData.ReadInteger()
        FxLoops = incomingData.ReadInteger()
        .IsSailing = incomingData.ReadBoolean()
        'Call SetCharacterFx(CharIndex, FxIndex, FxLoops)
    End With
    
    Call RefreshAllChars
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCharacterChange de Protocol.bas")
End Sub

''
' Handles the ObjectCreate message.

Private Sub HandleObjectCreate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 12 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim x As Byte
    Dim y As Byte
    Dim Luminous As Byte
    Dim OffsetX As Integer
    Dim OffsetY As Integer
    Dim LightSize As Integer
    Dim grhIndex As Integer
    
    x = incomingData.ReadByte()
    y = incomingData.ReadByte()
    grhIndex = incomingData.ReadInteger()
    Luminous = incomingData.ReadByte()
    OffsetX = incomingData.ReadInteger()
    OffsetY = incomingData.ReadInteger()
    LightSize = incomingData.ReadInteger()
    
    With MapData(x, y)
        .ObjGrh.grhIndex = grhIndex
        .OBJInfo.Luminous = Luminous
        .OBJInfo.LightOffsetX = OffsetX
        .OBJInfo.LightOffsetY = OffsetY
        .OBJInfo.LightSize = LightSize
        
        Call InitGrh(.ObjGrh, .ObjGrh.grhIndex)
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleObjectCreate de Protocol.bas")
End Sub

''
' Handles the ObjectDelete message.

Private Sub HandleObjectDelete()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim x As Byte
    Dim y As Byte
    
    x = incomingData.ReadByte()
    y = incomingData.ReadByte()
    MapData(x, y).ObjGrh.grhIndex = 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleObjectDelete de Protocol.bas")
End Sub

''
' Handles the BlockPosition message.

Private Sub HandleBlockPosition()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim x As Byte
    Dim y As Byte
    
    x = incomingData.ReadByte()
    y = incomingData.ReadByte()
    
    If incomingData.ReadBoolean() Then
        MapData(x, y).Blocked = 1
    Else
        MapData(x, y).Blocked = 0
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBlockPosition de Protocol.bas")
End Sub

''
' Handles the PlayMIDI message.

Private Sub HandlePlayMIDI()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'14/07/2016: Anagrama - Ahora recibe una lista de musica para el mapa.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)

    Dim currentMidi As Integer
    Dim Loops As Integer
    Dim NumMusic As Byte
    Dim I As Byte
    
    'Remove packet ID
    Call buffer.ReadByte
    
    NumMusic = buffer.ReadByte
    
    If NumMusic > 0 Then
    ReDim MusicFile(1 To NumMusic) As Integer
        For I = 1 To NumMusic
            MusicFile(I) = buffer.ReadInteger()
        Next I
            
        currentMidi = MusicFile(RandomNumber(1, UBound(MusicFile)))
        
    End If
    Loops = buffer.ReadInteger()

    Call incomingData.CopyBuffer(buffer)
      
    If currentMidi Then
        'If currentMidi > MP3_INITIAL_INDEX Then
        
        If FileExist(App.path & "\MP3\" & currentMidi & ".mp3", vbNormal) Then
            Call Audio.MusicMP3Play(App.path & "\MP3\" & currentMidi & ".mp3")
        Else
            Call Audio.PlayMIDI(CStr(currentMidi) & ".mid", Loops)
        End If
            'Call Audio.PlayMIDI(CStr(currentMidi) & ".mid", Loops)
        'End If
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandlePlayMIDI de Protocol.bas")
End Sub

''
' Handles the PlayWave message.

Private Sub HandlePlayWave()
'***************************************************
'Autor: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 08/14/07
'Last Modified by: Rapsodius
'Added support for 3D Sounds.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
        
    Dim wave As Byte
    Dim srcX As Byte
    Dim srcY As Byte
    
    wave = incomingData.ReadByte()
    srcX = incomingData.ReadByte()
    srcY = incomingData.ReadByte()
        
    Call Audio.PlayWave(CStr(wave) & ".wav", srcX, srcY)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandlePlayWave de Protocol.bas")
End Sub

''
' Handles the GuildList message.

Private Sub HandleGuildList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    With frmGuildAdm
        'Clear guild's list
        .guildslist.Clear
        
        GuildNames = Split(buffer.ReadASCIIString(), SEPARATOR)
        
        Dim I As Long
        For I = 0 To UBound(GuildNames())
            Call .guildslist.AddItem(GuildNames(I))
        Next I
        
        'If we got here then packet is complete, copy data back to original queue
        Call incomingData.CopyBuffer(buffer)
        
        .Show vbModeless, frmMain
    End With
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the AreaChanged message.

Private Sub HandleAreaChanged()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim x As Byte
    Dim y As Byte
    
    x = incomingData.ReadByte()
    y = incomingData.ReadByte()
        
    Call CambioDeArea(x, y)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAreaChanged de Protocol.bas")
End Sub

''
' Handles the PauseToggle message.

Private Sub HandlePauseToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    pausa = Not pausa
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandlePauseToggle de Protocol.bas")
End Sub

''
' Handles the RainToggle message.

Private Sub HandleRainToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    If Not InMapBounds(UserPos.x, UserPos.y) Then Exit Sub
    
    bTecho = (MapData(UserPos.x, UserPos.y).Trigger = 1 Or _
            MapData(UserPos.x, UserPos.y).Trigger = 2 Or _
            MapData(UserPos.x, UserPos.y).Trigger = 4)
    If bRain Then
        If bLluvia(UserMap) Then
            'Stop playing the rain sound
            Call Audio.StopWave(RainBufferIndex)
            RainBufferIndex = 0
            If bTecho Then
                Call Audio.PlayWave("lluviainend.wav", 0, 0, LoopStyle.Disabled)
            Else
                Call Audio.PlayWave("lluviaoutend.wav", 0, 0, LoopStyle.Disabled)
            End If
            frmMain.IsPlaying = PlayLoop.plNone
        End If
    End If
    
    bRain = Not bRain
  
    If bRain And bLluvia(UserMap) Then
        Call Mod_Weather.SetWeather(WEATHER_EFFECTS.RAIN)
    Else
        Call Mod_Weather.ResetWeather
    End If
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleRainToggle de Protocol.bas")
End Sub

''
' Handles the CreateFX message.

Private Sub HandleCreateFX()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 9 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim CharIndex As Integer
    Dim fx As Integer
    Dim Loops As Integer
    Dim slot As Byte
    
    CharIndex = incomingData.ReadInteger()
    fx = incomingData.ReadInteger()
    Loops = incomingData.ReadInteger()
    slot = incomingData.ReadByte()
    
    ' Reads if the effect received is a glow effect or not
    If incomingData.ReadBoolean Then
        Call SetCharacterGlowFx(CharIndex, fx, Loops)
    Else
        Call SetCharacterFx(CharIndex, fx, Loops, slot)
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCreateFX de Protocol.bas")
End Sub

''
' Handles the UpdateUserStats message.

Private Sub HandleUpdateUserStats()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 28 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    UserMaxHP = incomingData.ReadInteger()
    UserMinHP = incomingData.ReadInteger()
    UserMaxMAN = incomingData.ReadInteger()
    UserMinMAN = incomingData.ReadInteger()
    UserMaxSTA = incomingData.ReadInteger()
    UserMinSTA = incomingData.ReadInteger()
    UserGLD = incomingData.ReadLong()
    UserLvl = incomingData.ReadByte()
    UserPasarNivel = incomingData.ReadLong()
    UserExp = incomingData.ReadLong()
    UserMasteryPoints = incomingData.ReadInteger()
    
    frmMain.lblExp.Caption = "Exp: " & UserExp & "/" & UserPasarNivel
    
    If UserPasarNivel > 0 Then
        frmMain.lblPorcLvl.Caption = "[" & Round(CDbl(UserExp) * CDbl(100) / CDbl(UserPasarNivel), 2) & "%]"
    Else
        frmMain.lblPorcLvl.Caption = "[N/A]"
    End If
    
    frmMain.GldLbl.Caption = UserGLD
    
    If UserLvl < 42 Then
        frmMain.lblLvl.Caption = UserLvl
    Else
        frmMain.lblLvl.Caption = UserLvl & " (" & UserMasteryPoints & ")"
    End If
    
    Dim bWidth As Byte
    
    
    'Exp
    
    '***************************
    If UserPasarNivel > 0 Then _
        bWidth = (((UserExp / 100) / (UserPasarNivel / 100)) * 138)
        
    frmMain.shpExp.Width = 138 - bWidth
    frmMain.shpExp.Left = 611 + (138 - frmMain.shpExp.Width)
    
    frmMain.shpExp.Visible = (bWidth <> 138)
    
    
    'Stats
    frmMain.lblMana = UserMinMAN & "/" & UserMaxMAN
    frmMain.lblVida = UserMinHP & "/" & UserMaxHP
    frmMain.lblEnergia = UserMinSTA & "/" & UserMaxSTA
    
    Call frmMain.UpdateManBar
    Call frmMain.UpdateHPBar
    Call frmMain.UpdateStaBar
    
    If UserMinHP = 0 Then
        
        
         ' Disable the grayscale
        If UserEstado <> 1 Then
            Call GoGhost
        End If
        
        UserEstado = 1
        
        If frmMain.TrainingMacro Then Call frmMain.DesactivarMacroHechizos
        If frmMain.macrotrabajo Then Call frmMain.DesactivarMacroTrabajo
    Else
    
         ' Disable the grayscale
        If DeathEffect.State <> DeathEffectStates.ToAlive And UserEstado <> 0 Then
            Call GoAlive
        End If
    
        UserEstado = 0
    End If
    
    If UserGLD >= CLng(UserLvl) * 10000 Then
        'Changes color
        frmMain.GldLbl.ForeColor = &HFF& 'Red
    Else
        'Changes color
        frmMain.GldLbl.ForeColor = &HFFFF& 'Yellow
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateUserStats de Protocol.bas")
End Sub

''
' Handles the WorkRequestTarget message.

Private Sub HandleWorkRequestTarget()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    UsingSkill = incomingData.ReadByte()

    frmMain.MousePointer = 2
    
    Select Case UsingSkill
        Case Magia
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_MAGIA, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
        Case Pesca
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_PESCA, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
        Case Robar
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_ROBAR, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
        Case Talar
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_TALAR, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
        Case Mineria
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_MINERIA, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
        Case FundirMetal
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_FUNDIRMETAL, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
        Case Proyectiles
            Call AddtoRichTextBox(frmMain.RecTxt(0), MENSAJE_TRABAJO_PROYECTILES, 100, 100, 120, 0, 0, , eMessageType.Trabajo)
    End Select
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleWorkRequestTarget de Protocol.bas")
End Sub

''
' Handles the ChangeInventorySlot message.

Private Sub HandleChangeInventorySlot()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/02/2015
'03/02/2015: D'Artagnan - Defense modifiers.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 8 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim slot As Byte
    Dim ObjIndex As Integer
    Dim oldObjIndex As Integer
    Dim Name As String
    Dim OldName As String
    Dim Amount As Integer
    Dim Equipped As Boolean
    Dim grhIndex As Integer
    Dim OBJType As Byte
    Dim MaxHit As Integer
    Dim MinHit As Integer
    Dim MaxDef As Integer
    Dim MinDef As Integer
    Dim value As Single
    Dim nPrimaryArmourMinDef As Integer
    Dim nPrimaryArmourMaxDef As Integer
    Dim canUse As Boolean
    
    Dim tempInventory As clsGraphicalInventory
    
    ' Remove packet
    incomingData.ReadByte
    
    slot = incomingData.ReadByte()
    ObjIndex = incomingData.ReadInteger()
    Amount = incomingData.ReadInteger()
    Equipped = incomingData.ReadBoolean()
    canUse = incomingData.ReadBoolean()
    
    ' Limpio todo
    If slot = 0 Then
        Inventario.ClearAllSlots
        frmMain.lblWeapon = "0/0"
        UserWeaponEqpSlot = 0
        frmMain.lblArmor = "0/0"
        UserArmourEqpSlot = 0
        UserSecArmourEqpSlot = 0
        frmMain.lblShielder = "0/0"
        UserHelmEqpSlot = 0
        frmMain.lblHelm = "0/0"
        UserShieldEqpSlot = 0
                    
    ' Actualiza
    Else
        If ObjIndex > 0 Then
            Dim sMain As String
            sMain = "OBJ" & CStr(ObjIndex)
            
            With clsObjs
                Name = .GetValue(sMain, "Name")
                grhIndex = CInt(Val(.GetValue(sMain, "GrhIndex")))
                OBJType = CInt(Val(.GetValue(sMain, "OBJType")))
                MaxHit = CInt(Val(.GetValue(sMain, "MaxHit")))
                MinHit = CInt(Val(.GetValue(sMain, "MinHit")))
                MaxDef = CInt(Val(.GetValue(sMain, "MaxDef")))
                MinDef = CInt(Val(.GetValue(sMain, "MinDef")))
                value = CSng(Val(.GetValue(sMain, "Valor")) / REDUCTOR_PRECIOVENTA)
                
                If OBJType = eObjType.otArmadura And IsSecondaryArmour(ObjIndex) And _
                   UserArmourEqpSlot > 0 Then
                    Dim sKey As String
                    
                    sKey = "OBJ" & CStr(Inventario.ObjIndex(UserArmourEqpSlot))
                    nPrimaryArmourMinDef = .GetValue(sKey, "MinDef")
                    nPrimaryArmourMaxDef = .GetValue(sKey, "MaxDef")
                End If
            End With
        End If
        
        If Equipped Then
            Select Case OBJType
                Case eObjType.otWeapon
                    frmMain.lblWeapon = MinHit & "/" & MaxHit
                    UserWeaponEqpSlot = slot
                Case eObjType.otArmadura
                    If IsSecondaryArmour(ObjIndex) Then
                        ' Apply defense modifier.
                        MaxDef = nPrimaryArmourMaxDef * MOD_DEF_SEG_JERARQUIA
                        MinDef = nPrimaryArmourMinDef * MOD_DEF_SEG_JERARQUIA
                        
                        UserSecArmourEqpSlot = slot
                    Else
                        If UserSecArmourEqpSlot > 0 Then
                            MaxDef = MaxDef * MOD_DEF_SEG_JERARQUIA
                            MinDef = MinDef * MOD_DEF_SEG_JERARQUIA
                        End If
                        UserArmourEqpSlot = slot
                    End If
                    frmMain.lblArmor = MinDef & "/" & MaxDef
                Case eObjType.otEscudo
                    frmMain.lblShielder = MinDef & "/" & MaxDef
                    UserHelmEqpSlot = slot
                Case eObjType.otCasco
                    frmMain.lblHelm = MinDef & "/" & MaxDef
                    UserShieldEqpSlot = slot
            End Select
        Else
            Select Case slot
                Case UserWeaponEqpSlot
                    frmMain.lblWeapon = "0/0"
                    UserWeaponEqpSlot = 0
                Case UserArmourEqpSlot
                    frmMain.lblArmor = "0/0"
                    UserArmourEqpSlot = 0
                Case UserSecArmourEqpSlot
                    frmMain.lblArmor = nPrimaryArmourMinDef & "/" & nPrimaryArmourMaxDef
                    UserSecArmourEqpSlot = 0
                Case UserHelmEqpSlot
                    frmMain.lblShielder = "0/0"
                    UserHelmEqpSlot = 0
                Case UserShieldEqpSlot
                    frmMain.lblHelm = "0/0"
                    UserShieldEqpSlot = 0
            End Select
        End If
        
        OldName = Inventario.ItemName(slot)
        oldObjIndex = Inventario.ObjIndex(slot)
        
        Call Inventario.SetItem(slot, ObjIndex, Amount, Equipped, grhIndex, OBJType, _
            MaxHit, MinHit, MaxDef, MinDef, value, Name, 0, canUse)
    
        If Not (InvBanco(1) Is Nothing) Then
            Set tempInventory = InvBanco(1)
        ElseIf Not (InvComUsu Is Nothing) Then
            Set tempInventory = InvComUsu
        ElseIf Not (AccBank(1) Is Nothing) Then
            Set tempInventory = AccBank(1)
        End If

        If Not (tempInventory Is Nothing) Then
            Call tempInventory.SetItem(slot, ObjIndex, Amount, Equipped, grhIndex, OBJType, _
                MaxHit, MinHit, MaxDef, MinDef, value, Name, 0, canUse)
            Call tempInventory.RaiseUpdateSlotInfoEvent(0)
        End If
        
        ' Update old obj
        'Call UpdateStagesObjProgress(oldObjIndex, OldName, True)
        
        'If ObjIndex <> oldObjIndex Then
        '    ' Update new object
        '    If ObjIndex <> 0 Then Call UpdateStagesObjProgress(ObjIndex, Name, True)
        'End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeInventorySlot de Protocol.bas")
End Sub

' Handles the AddSlots message.
Private Sub HandleAddSlots()
'***************************************************
'Author: Budi
'Last Modification: 12/01/09
'
'***************************************************
'Check if the packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    Call incomingData.ReadByte
    
    MaxInventorySlots = incomingData.ReadByte
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAddSlots de Protocol.bas")
End Sub

' Handles the StopWorking message.
Private Sub HandleStopWorking()
'***************************************************
'Author: Budi
'Last Modification: 12/01/09
'
'***************************************************
On Error GoTo ErrHandler
  

    Call incomingData.ReadByte
    
    With FontTypes(FontTypeNames.FONTTYPE_INFO)
        Call ShowConsoleMsg("¡Has terminado de trabajar!", .red, .green, .blue, .bold, .italic)
    End With
    
    If frmMain.macrotrabajo.Enabled Then Call frmMain.DesactivarMacroTrabajo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleStopWorking de Protocol.bas")
End Sub

' Handles the CancelOfferItem message.

Private Sub HandleCancelOfferItem()
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 05/03/10
'
'***************************************************
'Check if the packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    Dim slot As Byte
    Dim Amount As Long
    
    Call incomingData.ReadByte
    
    slot = incomingData.ReadByte
    
    With InvOfferComUsu(0)
        Amount = .Amount(slot)
        
        ' No tiene sentido que se quiten 0 unidades
        If Amount <> 0 Then
            ' Actualizo el inventario general
            Call frmComerciarUsu.UpdateInvCom(.ObjIndex(slot), Amount)
            
            ' Borro el item
            Call .SetItem(slot, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
        End If
    End With
    
    ' Si era el único ítem de la oferta, no puede confirmarla
    If Not frmComerciarUsu.HasAnyItem(InvOfferComUsu(0)) And _
        Not frmComerciarUsu.HasAnyItem(InvOroComUsu(1)) Then Call frmComerciarUsu.HabilitarConfirmar(False)
    
    With FontTypes(FontTypeNames.FONTTYPE_INFO)
        Call frmComerciarUsu.PrintCommerceMsg("¡No puedes comerciar ese objeto!", FontTypeNames.FONTTYPE_INFO)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCancelOfferItem de Protocol.bas")
End Sub

''
' Handles the ChangeBankSlot message.

Private Sub HandleChangeBankSlot()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 7 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    ' Remove packet
    Call incomingData.ReadByte
    
    Dim slot As Byte
    slot = incomingData.ReadByte()
    
    Dim ObjIndex As Integer
    ObjIndex = incomingData.ReadInteger()
    
    Dim Amount As Integer
    Amount = incomingData.ReadInteger()
    
    Dim canUse As Boolean
    canUse = incomingData.ReadBoolean()
    
    If slot = 0 Then
        ReDim UserBancoInventory(1 To MAX_BANCOINVENTORY_SLOTS) As Inventory
    Else
        Dim sMain As String
        sMain = "OBJ" & CStr(ObjIndex)
        
        With UserBancoInventory(slot)
            .ObjIndex = ObjIndex
            .Name = clsObjs.GetValue(sMain, "Name")
            .Amount = Amount
            .grhIndex = CInt(Val(clsObjs.GetValue(sMain, "GrhIndex")))
            .OBJType = CInt(Val(clsObjs.GetValue(sMain, "OBJType")))
            .MaxHit = CInt(Val(clsObjs.GetValue(sMain, "MaxHit")))
            .MinHit = CInt(Val(clsObjs.GetValue(sMain, "MinHit")))
            .MaxDef = CInt(Val(clsObjs.GetValue(sMain, "MaxDef")))
            .MinDef = CInt(Val(clsObjs.GetValue(sMain, "MinDef")))
            .Valor = CSng(Val(clsObjs.GetValue(sMain, "Valor")))
            .canUse = canUse
            
            If Comerciando Then
                Call InvBanco(0).SetItem(slot, .ObjIndex, .Amount, _
                    .Equipped, .grhIndex, .OBJType, .MaxHit, _
                    .MinHit, .MaxDef, .MinDef, .Valor, .Name, 0, .canUse)
                Call InvBanco(0).RaiseUpdateSlotInfoEvent(0)
            End If
        End With
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeBankSlot de Protocol.bas")
End Sub
''

' Handles the ChangeQuestInventorySlot message.

Private Sub HandleChangeQuestInventorySlot()
'***************************************************
'Author: ZaMa
'Last Modification: 20/01/11
'
'***************************************************
    If incomingData.Length < 9 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim OldName As String
    Dim oldObjIndex As Integer
    
    Dim slot As Byte
    slot = buffer.ReadByte()
    
    With UserQuestInventory(slot)
        
        OldName = .Name
        oldObjIndex = .ObjIndex
        
        .ObjIndex = buffer.ReadInteger()
        .Name = buffer.ReadASCIIString()
        .Amount = buffer.ReadInteger()
        .grhIndex = buffer.ReadInteger()
        .OBJType = buffer.ReadByte()
    
        ' Update old obj
        'Call UpdateStagesObjProgress(oldObjIndex, OldName, False)
        
        'If .ObjIndex <> oldObjIndex Then
        '    ' Update new object
        '    If .ObjIndex <> 0 Then Call UpdateStagesObjProgress(.ObjIndex, .Name, False)
        'End If
    
        '' Update inventory
        'If MirandoPanelQuest Then
        '    Call InvQuest.SetItem(slot, .ObjIndex, .Amount, 0, .GrhIndex, .OBJType, 0, 0, 0, 0, 0, .Name, 0)
        'End If
    
    End With
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ChangeSpellSlot message.

Private Sub HandleChangeSpellSlot()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 6 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim slot As Byte
    Dim tmpString As String
    
    slot = buffer.ReadByte()
    
    UserHechizos(slot) = buffer.ReadInteger()
    
    tmpString = buffer.ReadASCIIString()
    
    Call incomingData.CopyBuffer(buffer)
    
    If slot <= frmMain.hlst.ListCount Then
        frmMain.hlst.List(slot - 1) = tmpString
    Else
        Call frmMain.hlst.AddItem(tmpString)
    End If
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the Attributes message.

Private Sub HandleAtributes()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 1 + NUMATRIBUTES Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim I As Long
    
    For I = 1 To NUMATRIBUTES
        UserAtributos(I) = incomingData.ReadByte()
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAtributes de Protocol.bas")
End Sub

''
' Handles the BlacksmithWeapons message.

Private Sub HandleBlacksmithWeapons()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    Dim IsInitialized As Boolean
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim Count As Integer
    Dim MatCount As Integer
    Dim I As Long
    Dim J As Long
    Dim k As Long
    
    Count = buffer.ReadInteger()
    
    ReDim ArmasHerrero(Count) As tItemsConstruibles

    For I = 1 To Count
        With ArmasHerrero(I)
            .StationRecipeIndex = buffer.ReadInteger()
            .ObjIndex = buffer.ReadInteger()
            .grhIndex = clsObjs.GetValue("OBJ" & .ObjIndex, "GrhIndex")
            .Name = clsObjs.GetValue("OBJ" & .ObjIndex, "Name")
            MatCount = buffer.ReadInteger()
            ReDim .CraftItem(1 To MatCount)
            For k = 1 To MatCount
                .CraftItem(k).ObjIndex = buffer.ReadInteger()
                .CraftItem(k).Amount = buffer.ReadInteger()
            Next k
        End With
    Next I
        
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)

ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing
    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the BlacksmithArmors message.

Private Sub HandleBlacksmithArmors()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)

    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim Count As Integer
    Dim MatCount As Integer
    Dim I As Long
    Dim J As Long
    Dim k As Long
    
    Count = buffer.ReadInteger()
    
    ReDim ArmadurasHerrero(Count) As tItemsConstruibles
    
    For I = 1 To Count
        With ArmadurasHerrero(I)
            .StationRecipeIndex = buffer.ReadInteger()
            .ObjIndex = buffer.ReadInteger()
            .grhIndex = clsObjs.GetValue("OBJ" & .ObjIndex, "GrhIndex")
            .Name = clsObjs.GetValue("OBJ" & .ObjIndex, "Name")
            MatCount = buffer.ReadInteger()
            ReDim .CraftItem(1 To MatCount)
            For k = 1 To MatCount
                .CraftItem(k).ObjIndex = buffer.ReadInteger()
                .CraftItem(k).Amount = buffer.ReadInteger()
            Next k
        End With
    Next I
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)

ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the CarpenterObjects message.

Private Sub HandleCarpenterObjects()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
Dim IsInitialized As Boolean

    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim Count As Integer
    Dim MatCount As Integer
    Dim I As Long
    Dim J As Long
    Dim k As Long
    
    Count = buffer.ReadInteger()
    
    ReDim ObjCarpintero(Count) As tItemsConstruibles

    For I = 1 To Count
        With ObjCarpintero(I)
            .StationRecipeIndex = buffer.ReadInteger()
            .ObjIndex = buffer.ReadInteger()
            .grhIndex = clsObjs.GetValue("OBJ" & .ObjIndex, "GrhIndex")
            .Name = clsObjs.GetValue("OBJ" & .ObjIndex, "Name")
            MatCount = buffer.ReadInteger()
            ReDim .CraftItem(1 To MatCount)
            For k = 1 To MatCount
                .CraftItem(k).ObjIndex = buffer.ReadInteger()
                .CraftItem(k).Amount = buffer.ReadInteger()
            Next k
        End With
    Next I
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)

ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the RestOK message.

Private Sub HandleRestOK()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserDescansar = Not UserDescansar
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleRestOK de Protocol.bas")
End Sub

''
' Handles the ErrorMessage message.

Private Sub HandleErrorMessage()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim bCloseConnection As Boolean
    
    Call MsgBox(buffer.ReadASCIIString())
    bCloseConnection = buffer.ReadBoolean()
    
    Call incomingData.CopyBuffer(buffer)
    
    If bCloseConnection And frmConnect.Visible And (Not frmCrearPersonaje.Visible) Then
#If UsarWrench = 1 Then
        frmMain.Socket1.Disconnect
        frmMain.Socket1.Cleanup
#Else
        If frmMain.Winsock1.State <> sckClosed Then _
            frmMain.Winsock1.Close
#End If
    End If
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the Blind message.

Private Sub HandleBlind()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserCiego = True
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBlind de Protocol.bas")
End Sub

''
' Handles the Dumb message.

Private Sub HandleDumb()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserEstupido = True
    Call CancelAutorun
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleDumb de Protocol.bas")
End Sub

''
' Handles the ShowSignal message.

Private Sub HandleShowSignal()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim tmp As String
    tmp = buffer.ReadASCIIString()
    
    Call InitCartel(tmp, buffer.ReadInteger())
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ChangeNPCInventorySlot message.

Private Sub HandleChangeNPCInventorySlot()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 9 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim slot As Byte
    slot = incomingData.ReadByte()
    
    Dim Amount As Integer
    Amount = incomingData.ReadInteger()
    
    Dim Price As Single
    Price = incomingData.ReadSingle()
    
    Dim ObjIndex As Integer
    ObjIndex = incomingData.ReadInteger()
    
    Dim canUse As Boolean
    canUse = incomingData.ReadBoolean()
    
    ' Clear
    If slot = 0 Then
        ReDim NPCInventory(1 To MAX_NPC_INVENTORY_SLOTS) As NpCinV
    Else
        Dim sMain As String
        sMain = "OBJ" & CStr(ObjIndex)
        
        With NPCInventory(slot)
            .ObjIndex = ObjIndex
            .Name = clsObjs.GetValue(sMain, "Name")
            .Amount = Amount
            .Valor = Price
            .grhIndex = CInt(Val(clsObjs.GetValue(sMain, "GrhIndex")))
            .OBJType = CInt(Val(clsObjs.GetValue(sMain, "OBJType")))
            .MaxHit = CInt(Val(clsObjs.GetValue(sMain, "MaxHit")))
            .MinHit = CInt(Val(clsObjs.GetValue(sMain, "MinHit")))
            .MaxDef = CInt(Val(clsObjs.GetValue(sMain, "MaxDef")))
            .MinDef = CInt(Val(clsObjs.GetValue(sMain, "MinDef")))
            .canUse = canUse
            
            If Comerciando Then
                ' Compraron la totalidad de un item, o vendieron un item que el npc no tenia
                If .ObjIndex <> InvComNpc.ObjIndex(slot) Then
                    Call InvComNpc.SetItem(slot, .ObjIndex, _
                        .Amount, 0, .grhIndex, _
                        .OBJType, .MaxHit, .MinHit, .MaxDef, .MinDef, _
                        .Valor, .Name, 0, .canUse)
                ' Compraron o vendieron cierta cantidad (no su totalidad)
                ElseIf .Amount <> InvComNpc.Amount(slot) Then
                    Call InvComNpc.ChangeSlotItemAmount(slot, .Amount)
                End If
            End If
        End With
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeNPCInventorySlot de Protocol.bas")
End Sub

''
' Handles the UpdateHungerAndThirst message.

Private Sub HandleUpdateHungerAndThirst()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    UserMaxAGU = incomingData.ReadByte()
    UserMinAGU = incomingData.ReadByte()
    UserMaxHAM = incomingData.ReadByte()
    UserMinHAM = incomingData.ReadByte()
    frmMain.lblHambre = UserMinHAM & "/" & UserMaxHAM
    frmMain.lblSed = UserMinAGU & "/" & UserMaxAGU

    Dim bWidth As Byte
    
    bWidth = (((UserMinHAM / 100) / (UserMaxHAM / 100)) * 88)
    
    frmMain.shpHambre.Width = 88 - bWidth
    frmMain.shpHambre.Left = 573 + (88 - frmMain.shpHambre.Width)
    
    frmMain.shpHambre.Visible = (bWidth <> 88)
    '*********************************
    
    bWidth = (((UserMinAGU / 100) / (UserMaxAGU / 100)) * 88)
    
    frmMain.shpSed.Width = 88 - bWidth
    frmMain.shpSed.Left = 573 + (88 - frmMain.shpSed.Width)
    
    frmMain.shpSed.Visible = (bWidth <> 88)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateHungerAndThirst de Protocol.bas")
End Sub

''
' Handles the Fame message.

Private Sub HandleFame()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 29 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    With UserReputacion
        .AsesinoRep = incomingData.ReadLong()
        .BandidoRep = incomingData.ReadLong()
        .BurguesRep = incomingData.ReadLong()
        .LadronesRep = incomingData.ReadLong()
        .NobleRep = incomingData.ReadLong()
        .PlebeRep = incomingData.ReadLong()
        .Promedio = incomingData.ReadLong()
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleFame de Protocol.bas")
End Sub

''
' Handles the MiniStats message.

Private Sub HandleMiniStats()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 22 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    With UserEstadisticas
        .CiudadanosMatados = incomingData.ReadLong()
        .CriminalesMatados = incomingData.ReadLong()
        .UsuariosMatados = incomingData.ReadLong()
        .NpcsMatados = incomingData.ReadLong()
        .Clase = ListaClases(incomingData.ReadByte())
        .PenaCarcel = incomingData.ReadLong()
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleMiniStats de Protocol.bas")
End Sub

''
' Handles the LevelUp message.

Private Sub HandleLevelUp()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    SkillPoints = SkillPoints + incomingData.ReadInteger()
    
    Call frmMain.LightSkillStar(True)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleLevelUp de Protocol.bas")
End Sub

''
' Handles the AddForumMessage message.

Private Sub HandleAddForumMessage()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 8 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim ForumType As eForumMsgType
    Dim Title As String
    Dim Message As String
    Dim Author As String
    
    ForumType = buffer.ReadByte
    
    Title = buffer.ReadASCIIString()
    Author = buffer.ReadASCIIString()
    Message = buffer.ReadASCIIString()
    
    Call incomingData.CopyBuffer(buffer)
    
    If Not frmForo.ForoLimpio Then
        clsForos.ClearForums
        frmForo.ForoLimpio = True
    End If

    Call clsForos.AddPost(ForumAlignment(ForumType), Title, Author, Message, EsAnuncio(ForumType))
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowForumForm message.

Private Sub HandleShowForumForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    frmForo.Privilegios = incomingData.ReadByte
    frmForo.CanPostSticky = incomingData.ReadByte
    
    If Not MirandoForo Then
        frmForo.Show , frmMain
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowForumForm de Protocol.bas")
End Sub

''
' Handles the SetInvisible message.

Private Sub HandleSetInvisible()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim CharIndex As Integer
    
    CharIndex = incomingData.ReadInteger()
    
#If SeguridadAlkon Then
    If incomingData.ReadBoolean() Then
        Call MI(CualMI).SetInvisible(CharIndex)
    Else
        Call MI(CualMI).ResetInvisible(CharIndex)
    End If
#Else
    charlist(CharIndex).invisible = incomingData.ReadBoolean()
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSetInvisible de Protocol.bas")
End Sub

''
' Handles the MeditateToggle message.

Private Sub HandleMeditateToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserMeditar = Not UserMeditar
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleMeditateToggle de Protocol.bas")
End Sub

''
' Handles the BlindNoMore message.

Private Sub HandleBlindNoMore()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserCiego = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBlindNoMore de Protocol.bas")
End Sub

''
' Handles the DumbNoMore message.

Private Sub HandleDumbNoMore()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserEstupido = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleDumbNoMore de Protocol.bas")
End Sub

''
' Handles the SendSkills message.

Private Sub HandleSendSkills()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 28/04/2015
'11/19/09: Pato - Now the server send the percentage of progress of the skills.
'28/04/2015: D'Artagnan - Read both natural and assigned skills.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 1 + NUMSKILLS * 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim I As Long

    For I = 1 To NUMSKILLS
        UserSkills(I).Natural = incomingData.ReadByte()
        UserSkills(I).Assigned = incomingData.ReadByte()
        PorcentajeSkills(I) = incomingData.ReadByte()
    Next I
    
    If OrigenSkills = eOrigenSkills.ieAsignacion Then
        frmSkills3.Show , frmMain
        
    ElseIf OrigenSkills = eOrigenSkills.ieEstadisticas Then
        frmEstadisticas.Show , frmMain
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSendSkills de Protocol.bas")
End Sub

''
' Handles the TrainerCreatureList message.

Private Sub HandleTrainerCreatureList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim creatures() As String
    Dim I As Long
    
    creatures = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    Call incomingData.CopyBuffer(buffer)
    
    For I = 0 To UBound(creatures())
        Call frmEntrenador.lstCriaturas.AddItem(creatures(I))
    Next I
    frmEntrenador.Show , frmMain
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the GuildNews message.

Private Sub HandleGuildNews()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 11/19/09
'11/19/09: Pato - Is optional show the frmGuildNews form
'***************************************************
    If incomingData.Length < 7 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim guildList() As String
    Dim I As Long
    Dim sTemp As String
    
    'Get news' string
    frmGuildNews.news = buffer.ReadASCIIString()
    
    'Get Enemy guilds list
    guildList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    For I = 0 To UBound(guildList)
        sTemp = frmGuildNews.txtClanesGuerra.text
        frmGuildNews.txtClanesGuerra.text = sTemp & guildList(I) & vbCrLf
    Next I
    
    'Get Allied guilds list
    guildList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    Call incomingData.CopyBuffer(buffer)
    
    For I = 0 To UBound(guildList)
        sTemp = frmGuildNews.txtClanesAliados.text
        frmGuildNews.txtClanesAliados.text = sTemp & guildList(I) & vbCrLf
    Next I
    
    If GameConfig.Guilds.bShowGuildNews Or bShowGuildNews Then frmGuildNews.Show vbModeless, frmMain
    
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the OfferDetails message.

Private Sub HandleOfferDetails()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Call frmUserRequest.recievePeticion(buffer.ReadASCIIString())
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the AlianceProposalsList message.

Private Sub HandleAlianceProposalsList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim vsGuildList() As String
    Dim I As Long
    
    vsGuildList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    Call frmPeaceProp.lista.Clear
    For I = 0 To UBound(vsGuildList())
        Call frmPeaceProp.lista.AddItem(vsGuildList(I))
    Next I
    
    frmPeaceProp.ProposalType = TIPO_PROPUESTA.ALIANZA
    Call frmPeaceProp.Show(vbModeless, frmMain)
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the PeaceProposalsList message.

Private Sub HandlePeaceProposalsList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim guildList() As String
    Dim I As Long
    
    guildList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    Call incomingData.CopyBuffer(buffer)
    
    Call frmPeaceProp.lista.Clear
    For I = 0 To UBound(guildList())
        Call frmPeaceProp.lista.AddItem(guildList(I))
    Next I
    
    frmPeaceProp.ProposalType = TIPO_PROPUESTA.PAZ
    Call frmPeaceProp.Show(vbModeless, frmMain)
    
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the CharacterInfo message.

Private Sub HandleCharacterInfo()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 10/08/2014
'14/08/2014 - thesword: txtPeticiones is now loaded with current active guild request from the character
'
'***************************************************
    If incomingData.Length < 39 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    With frmCharInfo
        If .frmType = CharInfoFrmType.frmMembers Then
            .imgRechazar.Visible = False
            .imgAceptar.Visible = False
            .imgEchar.Visible = True
            .imgPeticion.Visible = False
        Else
            .imgRechazar.Visible = True
            .imgAceptar.Visible = True
            .imgEchar.Visible = False
            .imgPeticion.Visible = True
        End If
        
        .Nombre.Caption = buffer.ReadASCIIString()
        .Raza.Caption = ListaRazas(buffer.ReadByte())
        .Clase.Caption = ListaClases(buffer.ReadByte())
        
        If buffer.ReadByte() = 1 Then
            .Genero.Caption = "Hombre"
        Else
            .Genero.Caption = "Mujer"
        End If
        
        .Nivel.Caption = buffer.ReadByte()
        .Oro.Caption = buffer.ReadLong()
        .Banco.Caption = buffer.ReadLong()
        
        Dim reputation As Long
        reputation = buffer.ReadLong()
        
        .reputacion.Caption = reputation
        
        .txtPeticiones.text = buffer.ReadASCIIString()
        .guildactual.Caption = buffer.ReadASCIIString()
        .txtMiembro.text = buffer.ReadASCIIString()
        .txtPeticiones.text = Replace(Replace(buffer.ReadASCIIString(), ",", vbCrLf), " ", vbNullString)
        'thesword: txtPeticiones se esta cargando dos veces porque habia una lista para cargar con el historico de las peticiones pero nunca se uso
        
        Dim armada As Boolean
        Dim Caos As Boolean
        
        armada = buffer.ReadBoolean()
        Caos = buffer.ReadBoolean()
        
        If armada Then
            .ejercito.Caption = "Armada Real"
        ElseIf Caos Then
            .ejercito.Caption = "Legión Oscura"
        End If
        
        .Ciudadanos.Caption = CStr(buffer.ReadLong())
        .criminales.Caption = CStr(buffer.ReadLong())
        
        If reputation > 0 Then
            .status.Caption = " Ciudadano"
            .status.ForeColor = vbBlue
        Else
            .status.Caption = " Criminal"
            .status.ForeColor = vbRed
        End If
        
        ' Player Points
        .lblPuntosJugador.Caption = CStr(buffer.ReadLong())
        
        Call incomingData.CopyBuffer(buffer)
        
        Call .Show(vbModeless, frmMain)
    End With
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the GuildLeaderInfo message.

Private Sub HandleGuildLeaderInfo()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 9 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim I As Long
    Dim List() As String
    Dim guildListString As String
    Dim guildMembersString As String
    Dim guildNews As String
    Dim applicantRequestList As String
    
    With frmGuildLeader
        
        'Get list of existing guilds
        guildListString = buffer.ReadASCIIString()
        guildMembersString = buffer.ReadASCIIString()
        guildNews = buffer.ReadASCIIString()
        applicantRequestList = buffer.ReadASCIIString()
        
        'Empty the list
        Call .guildslist.Clear
        
        GuildNames = Split(guildListString, SEPARATOR)
        
        For I = 0 To UBound(GuildNames())
            Call .guildslist.AddItem(Trim(GuildNames(I)))
        Next I
        
        'Get list of guild's members
        GuildMembers = Split(guildMembersString, SEPARATOR)
        .Miembros.Caption = CStr(UBound(GuildMembers()) + 1)
        
        
        'Empty the list
        Call .members.Clear
        
        For I = 0 To UBound(GuildMembers())
            Call .members.AddItem(Trim(GuildMembers(I)))
        Next I
        
        .txtguildnews = guildNews
        
        'Get list of join requests
        List = Split(applicantRequestList, SEPARATOR)
        
        Call incomingData.CopyBuffer(buffer)
        
        'Empty the list
        Call .solicitudes.Clear
        
        For I = 0 To UBound(List())
            Call .solicitudes.AddItem(Trim(List(I)))
        Next I
        
        .Show , frmMain
    End With

    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the GuildDetails message.

Private Sub HandleGuildDetails()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 26 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    With frmGuildBrief
        .imgDeclararGuerra.Visible = .EsLeader
        .imgOfrecerAlianza.Visible = .EsLeader
        .imgOfrecerPaz.Visible = .EsLeader
        
        .Nombre.Caption = buffer.ReadASCIIString()
        .fundador.Caption = buffer.ReadASCIIString()
        .creacion.Caption = buffer.ReadASCIIString()
        .lider.Caption = buffer.ReadASCIIString()
        .web.Caption = buffer.ReadASCIIString()
        .Miembros.Caption = buffer.ReadASCIIString()
        
        If buffer.ReadBoolean() Then
            .eleccion.Caption = "ABIERTAS"
        Else
            .eleccion.Caption = "CERRADAS"
        End If
        
        .lblAlineacion.Caption = buffer.ReadASCIIString()
        .Enemigos.Caption = buffer.ReadInteger()
        .Aliados.Caption = buffer.ReadInteger()
        .antifaccion.Caption = buffer.ReadASCIIString()
        
        Dim codexStr() As String
        Dim I As Long
        
        codexStr = Split(buffer.ReadASCIIString(), SEPARATOR)
        
        For I = 0 To 7
            .Codex(I).Caption = codexStr(I)
        Next I
        
        .Desc.text = buffer.ReadASCIIString()
    End With
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
    frmGuildBrief.Show vbModeless, frmMain
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowGuildAlign message.

Private Sub HandleShowGuildAlign()
'***************************************************
'Author: ZaMa
'Last Modification: 14/12/2009
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    frmEligeAlineacion.Show vbModeless, frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowGuildAlign de Protocol.bas")
End Sub

''
' Handles the ShowGuildFundationForm message.

Private Sub HandleShowGuildFundationForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    CreandoClan = True
    frmGuildFoundation.Show , frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowGuildFundationForm de Protocol.bas")
End Sub

''
' Handles the ParalizeOK message.

Private Sub HandleParalizeOK()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    UserParalizado = Not UserParalizado
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleParalizeOK de Protocol.bas")
End Sub

''
' Handles the ShowUserRequest message.

Private Sub HandleShowUserRequest()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Call frmUserRequest.recievePeticion(buffer.ReadASCIIString())
    Call frmUserRequest.Show(vbModeless, frmMain)
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the TradeOK message.

Private Sub HandleTradeOK()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    If frmComerciar.Visible Then
        Dim I As Long
        
        'Update user inventory
        For I = 1 To MAX_INVENTORY_SLOTS
            ' Agrego o quito un item en su totalidad
            If Inventario.ObjIndex(I) <> InvComUsu.ObjIndex(I) Then
                With Inventario
                    Call InvComUsu.SetItem(I, .ObjIndex(I), _
                        .Amount(I), .Equipped(I), .grhIndex(I), _
                        .OBJType(I), .MaxHit(I), .MinHit(I), .MaxDef(I), .MinDef(I), _
                        .Valor(I), .ItemName(I), 0, .canUse(I))
                End With
            ' Vendio o compro cierta cantidad de un item que ya tenia
            ElseIf Inventario.Amount(I) <> InvComUsu.Amount(I) Then
                Call InvComUsu.ChangeSlotItemAmount(I, Inventario.Amount(I))
            End If
        Next I
        
        ' Fill Npc inventory
        For I = 1 To 20
            ' Compraron la totalidad de un item, o vendieron un item que el npc no tenia
            If NPCInventory(I).ObjIndex <> InvComNpc.ObjIndex(I) Then
                With NPCInventory(I)
                    Call InvComNpc.SetItem(I, .ObjIndex, _
                        .Amount, 0, .grhIndex, _
                        .OBJType, .MaxHit, .MinHit, .MaxDef, .MinDef, _
                        .Valor, .Name, 0, .canUse)
                End With
            ' Compraron o vendieron cierta cantidad (no su totalidad)
            ElseIf NPCInventory(I).Amount <> InvComNpc.Amount(I) Then
                Call InvComNpc.ChangeSlotItemAmount(I, NPCInventory(I).Amount)
            End If
        Next I
    
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleTradeOK de Protocol.bas")
End Sub

''
' Handles the BankOK message.

Private Sub HandleBankOK()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Dim I As Long
    
    If frmBancoObj.Visible Then
        For I = 1 To Inventario.MaxObjs
            With Inventario
                Call InvBanco(1).SetItem(I, .ObjIndex(I), .Amount(I), _
                    .Equipped(I), .grhIndex(I), .OBJType(I), .MaxHit(I), _
                    .MinHit(I), .MaxDef(I), .MinDef(I), .Valor(I), .ItemName(I), 0, .canUse(I))
            End With
        Next I
        
        'Alter order according to if we bought or sold so the labels and grh remain the same
        If frmBancoObj.LasActionBuy Then
            'frmBancoObj.List1(1).ListIndex = frmBancoObj.LastIndex2
            'frmBancoObj.List1(0).ListIndex = frmBancoObj.LastIndex1
        Else
            'frmBancoObj.List1(0).ListIndex = frmBancoObj.LastIndex1
            'frmBancoObj.List1(1).ListIndex = frmBancoObj.LastIndex2
        End If
        
        frmBancoObj.NoPuedeMover = False
    End If
       
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBankOK de Protocol.bas")
End Sub

''
' Handles the ChangeUserTradeSlot message.

Private Sub HandleChangeUserTradeSlot()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 9 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
        
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim OfferSlot As Byte
    OfferSlot = incomingData.ReadByte
    
    Dim ObjIndex As Integer
    ObjIndex = incomingData.ReadInteger
    
    Dim Amount As Long
    Amount = incomingData.ReadLong
    
    Dim canUse As Boolean
    canUse = incomingData.ReadBoolean
    
    Dim tempInventory As clsGraphicalInventory
    If OfferSlot = GOLD_OFFER_SLOT Then
        OfferSlot = 1
        Set tempInventory = InvOroComUsu(2)
    Else
        Set tempInventory = InvOfferComUsu(1)
    End If
    
    Dim sMain As String
    sMain = "OBJ" & CStr(ObjIndex)
    
    With clsObjs
        Call tempInventory.SetItem(OfferSlot, ObjIndex, Amount, 0, _
            CInt(Val(.GetValue(sMain, "GrhIndex"))), _
            CInt(Val(.GetValue(sMain, "OBJType"))), _
            CInt(Val(.GetValue(sMain, "MaxHit"))), _
            CInt(Val(.GetValue(sMain, "MinHit"))), _
            CInt(Val(.GetValue(sMain, "MaxDef"))), _
            CInt(Val(.GetValue(sMain, "MinDef"))), _
            CSng(Val(.GetValue(sMain, "Valor")) / REDUCTOR_PRECIOVENTA), _
            .GetValue(sMain, "Name"), 0, canUse)
    End With
    
    Call frmComerciarUsu.PrintCommerceMsg(TradingUserName & " ha modificado su oferta.", FontTypeNames.FONTTYPE_VENENO)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeUserTradeSlot de Protocol.bas")
End Sub

''
' Handles the SendNight message.

Private Sub HandleSendNight()
'***************************************************
'Author: Fredy Horacio Treboux (liquid)
'Last Modification: 01/08/07
'
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Dim tBool As Boolean 'CHECK, este handle no hace nada con lo que recibe.. porque, ehmm.. no hay noche?.. o si?
    tBool = incomingData.ReadBoolean()
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSendNight de Protocol.bas")
End Sub

''
' Handles the SpawnList message.

Private Sub HandleSpawnList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim creatureList() As String
    Dim I As Long
    
    creatureList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    For I = 0 To UBound(creatureList())
        Call frmSpawnList.lstCriaturas.AddItem(creatureList(I))
    Next I
    frmSpawnList.Show , frmMain
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowSOSForm message.

Private Sub HandleShowSOSForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim sosList() As String
    Dim I As Long
    
    sosList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    For I = 0 To UBound(sosList())
        Call frmMSG.List1.AddItem(sosList(I))
    Next I
    
    frmMSG.Show , frmMain
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowDenounces message.

Private Sub HandleShowDenounces()
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim DenounceList() As String
    Dim DenounceIndex As Long
    
    DenounceList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    Call incomingData.CopyBuffer(buffer)
    
    With FontTypes(FontTypeNames.FONTTYPE_GUILDMSG)
        For DenounceIndex = 0 To UBound(DenounceList())
            Call AddtoRichTextBox(frmMain.RecTxt(0), DenounceList(DenounceIndex), .red, .green, .blue, .bold, .italic, True, eMessageType.Info)
        Next DenounceIndex
    End With
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowSOSForm message.

Private Sub HandleShowPartyForm()
'***************************************************
'Author: Budi
'Last Modification: 11/26/09
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim members() As String
    Dim I As Long
    
    EsPartyLeader = CBool(buffer.ReadByte())
       
    members = Split(buffer.ReadASCIIString(), SEPARATOR)
    For I = 0 To UBound(members())
        Call frmParty.lstMembers.AddItem(members(I))
    Next I
    
    frmParty.lblTotalExp.Caption = buffer.ReadLong
    frmParty.Show , frmMain
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub



''
' Handles the ShowMOTDEditionForm message.

Private Sub HandleShowMOTDEditionForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'*************************************Su**************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    frmCambiaMotd.txtMotd.text = buffer.ReadASCIIString()
    frmCambiaMotd.Show , frmMain
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the ShowGMPanelForm message.

Private Sub HandleShowGMPanelForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    frmPanelGm.Show vbModeless, frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowGMPanelForm de Protocol.bas")
End Sub

''
' Handles the UserNameList message.

Private Sub HandleUserNameList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim userList() As String
    Dim I As Long
    
    userList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    If frmPanelGm.Visible Then
        frmPanelGm.cboListaUsus.Clear
        For I = 0 To UBound(userList())
            Call frmPanelGm.cboListaUsus.AddItem(userList(I))
        Next I
        If frmPanelGm.cboListaUsus.ListCount > 0 Then frmPanelGm.cboListaUsus.ListIndex = 0
    End If
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the Pong message.

Private Sub HandlePong()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Call AddtoRichTextBox(frmMain.RecTxt(0), "El ping es " & (GetTickCount - pingTime) & " ms.", 255, 0, 0, True, False, True, eMessageType.Info)
    
    pingTime = 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandlePong de Protocol.bas")
End Sub

''
' Handles the Pong message.

Private Sub HandleGuildMemberInfo()
'***************************************************
'Author: ZaMa
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    With frmGuildMember
        'Clear guild's list
        .lstClanes.Clear
        
        GuildNames = Split(buffer.ReadASCIIString(), SEPARATOR)
        
        Dim I As Long
        For I = 0 To UBound(GuildNames())
            Call .lstClanes.AddItem(GuildNames(I))
        Next I
        
        'Get list of guild's members
        GuildMembers = Split(buffer.ReadASCIIString(), SEPARATOR)
        .lblCantMiembros.Caption = CStr(UBound(GuildMembers()) + 1)
        
        'Empty the list
        Call .lstMiembros.Clear
        
        For I = 0 To UBound(GuildMembers())
            Call .lstMiembros.AddItem(GuildMembers(I))
        Next I
        
        'If we got here then packet is complete, copy data back to original queue
        Call incomingData.CopyBuffer(buffer)
        
        .Show vbModeless, frmMain
    End With
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the UpdateTag message.

Private Sub HandleUpdateTagAndStatus()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'
'***************************************************
    If incomingData.Length < 6 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim CharIndex As Integer
    Dim NickColor As Byte
    Dim UserTag As String
    
    CharIndex = buffer.ReadInteger()
    NickColor = buffer.ReadByte()
    UserTag = buffer.ReadASCIIString()
    
    Call incomingData.CopyBuffer(buffer)
    
    'Update char status adn tag!
    With charlist(CharIndex)
        If (NickColor And eNickColor.ieCriminal) <> 0 Then
            .Criminal = 1
        Else
            .Criminal = 0
        End If
        
        .Atacable = (NickColor And eNickColor.ieAtacable) <> 0
        
        .Nombre = UserTag
    End With

ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

Private Sub HandleShowQuestProgress()
On Error GoTo ErrHandler
  
    If incomingData.Length < 13 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Leemos el id del paquete
    Call incomingData.ReadByte
    
    Dim ciudaKilled As Integer
    Dim crimiKilled As Integer
    Dim armyKilled As Integer
    Dim caosKilled As Integer
    
    UserActiveQuest = incomingData.ReadInteger
    UserActiveStage = incomingData.ReadInteger
    ciudaKilled = incomingData.ReadInteger
    crimiKilled = incomingData.ReadInteger
    armyKilled = incomingData.ReadInteger
    caosKilled = incomingData.ReadInteger
    
    frmQuestActive.Show , frmMain
    MirandoPanelQuest = True

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowQuestProgress de Protocol.bas")
End Sub

Private Sub HandleShowNpcQuestList()
'***************************************************
'Autor: Amraphen
'Last modified: 25/01/2011 by ZaMa
'Recibe y maneja el paquete ShowNpcQuestList del servidor.
'25/01/2011: ZaMa - Sincronizo el paquete acorde a lo modficado en el server
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Leemos el id del paquete
    Call incomingData.ReadByte
    
    Dim IsQuestStarted As Boolean
    Dim NpcIndex As Integer
    NpcIndex = incomingData.ReadInteger
    
    ReDim UserCompletedQuests(1 To 3)
    UserCompletedQuests(1) = 1
    UserCompletedQuests(1) = 2
    UserCompletedQuests(1) = 3
    
    ' Show window
    frmQuestInfo.Show , frmMain
    MirandoPanelQuest = True
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowNpcQuestList de Protocol.bas")
End Sub

Public Sub HandleChangeQuestSlotInfo()
'***************************************************
'Autor: ZaMa
'Last modified: 26/01/2011 by ZaMa
'Recibe y maneja el paquete ChangeQuestSlotInfo del servidor.
'20/05/2012: ZaMa - Rewritten so tha client handles all dat's info
'***************************************************
On Error GoTo ErrHandler
  

    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Leemos el id del paquete
    Call incomingData.ReadByte
'
    Dim QuestIndex As Integer
    QuestIndex = incomingData.ReadInteger

    Dim StageSlot As Integer
    StageSlot = incomingData.ReadByte

    Dim sMain As String
    sMain = "QUEST" & QuestIndex
    
    Dim QuestSlot As Integer
    QuestSlot = 1

    With QuestList(QuestSlot)
        .Number = QuestIndex
        .Nombre = clsQuests.GetValue(sMain, "Name")
        .Desc = clsQuests.GetValue(sMain, "Desc")
        .Time = CLng(Val(clsQuests.GetValue(sMain, "Time")))
    '
    '    .NumStages = StageSlot ' Up to last available
    '    Erase .Stages
    '
    '    If StageSlot > 0 Then
    '        ReDim .Stages(1 To StageSlot)
            
    '        Dim lCounter As Long
    ''        Dim StageIndex As Integer
    '        Dim sStageMain As String
    '        Dim lTemp As Long
    '        Dim sTemp As String
    '
    '        For lCounter = 1 To StageSlot
    '            StageIndex = CInt(Val(clsQuests.GetValue(sMain, "Stage" & lCounter)))
    '            sStageMain = "STAGE" & StageIndex
    '
    '            With .Stages(lCounter)
    '
    '                .Desc = clsQuests.GetValue(sStageMain, "Desc")
   '                 .Name = clsQuests.GetValue(sStageMain, "Name")
   '
   '                 ' Npcs
    '                .RequiredNpcs = CByte(Val(clsQuests.GetValue(sStageMain, "RequiredNpcs")))
    '                If .RequiredNpcs <> 0 Then
    ''                    ReDim .RequiredNpc(1 To .RequiredNpcs)
    '                    For lTemp = 1 To .RequiredNpcs
    '                        With .RequiredNpc(lTemp)
    '                            sTemp = clsQuests.GetValue(sStageMain, "RequiredNPC" & lTemp)
    '
    '                            .Index = CInt(Val(ReadField(1, sTemp, 45)))
    '                            .Name = clsNpcs.GetValue("NPC" & .Index, "Name")
    '                            .Stat.Amount = CInt(Val(ReadField(2, sTemp, 45)))
    '                        End With
    '                    Next lTemp
    '                End If
     '
    '                ' Objs
     '               .RequiredObjs = CByte(Val(clsQuests.GetValue(sStageMain, "RequiredObjs")))
'                    If .RequiredObjs <> 0 Then
'                        ReDim .RequiredObj(1 To .RequiredObjs)
'                        For lTemp = 1 To .RequiredObjs
'                            With .RequiredObj(lTemp)
 '                               sTemp = clsQuests.GetValue(sStageMain, "RequiredObj" & lTemp)
''
'                                .Index = CInt(Val(ReadField(1, sTemp, 45)))
'                                .Name = clsObjs.GetValue("OBJ" & .Index, "Name")
'                                .Stat.Amount = CInt(Val(ReadField(2, sTemp, 45)))
'                            End With
'                        Next lTemp
'                    End If
'
'                    ' Frags
'                    .RequiredCitizens.Amount = CLng(Val(clsQuests.GetValue(sStageMain, "RequiredCitizens")))
'                    .RequiredPk.Amount = CLng(Val(clsQuests.GetValue(sStageMain, "RequiredPk")))
'                    .RequiredArmys.Amount = CLng(Val(clsQuests.GetValue(sStageMain, "RequiredArmys")))
'                    .RequiredChaos.Amount = CLng(Val(clsQuests.GetValue(sStageMain, "RequiredChaos")))
'
'                    ' Time
'                    .Time.Amount = CLng(Val(clsQuests.GetValue(sStageMain, "Time")))
'
'                    ' Reward Npc
'                    .NpcDestIndex = CInt(Val(clsQuests.GetValue(sStageMain, "NpcDest")))
'                    If .NpcDestIndex <> 0 Then
'                        .NpcDest = clsNpcs.GetValue("NPC" & .NpcDestIndex, "Name")
'                    End If
'                End With
'            Next lCounter
'        End If
    End With
    
    'if watching the same slot, update it
'    If MirandoPanelQuest Then
'        Call frmQuests.CheckUpdateNeeded(QuestSlot)
'    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeQuestSlotInfo de Protocol.bas")
End Sub

'Public Sub HandleUpdateStageSlotProgress()
''***************************************************
''Autor: ZaMa
''Last modified: 26/01/2011 by ZaMa
''Recibe y maneja el paquete UpdateStageSlotProgress del servidor.
''***************************************************
'    If incomingData.length < 5 Then
'        Err.Raise incomingData.NotEnoughDataErrCode
'        Exit Sub
'    End If
'
'    Dim ParamType As Byte
'    Dim Param As Long
'    Dim Index As Byte
'    Dim NumStages As Integer
'
'    'Leemos el id del paquete
'    Call incomingData.ReadByte
'
'    Dim QuestSlot As Byte
'    QuestSlot = incomingData.ReadByte
'    NumStages = UBound(QuestList(QuestSlot).NumStages)
'
'    With QuestList(QuestSlot).Stages(NumStages)
'
'        ParamType = incomingData.ReadByte
'        Param = incomingData.ReadLong
'
'        Select Case ParamType
'
'            Case eQuestUpdateInfo.ieNpCs
'                Index = incomingData.ReadByte
'                .RequiredNpc(Index).Stat.Obtained = Param
'
'            Case eQuestUpdateInfo.ieCitizens
'                .RequiredCitizens.Obtained = Param
'
'            Case eQuestUpdateInfo.iePks
'                .RequiredPk.Obtained = Param
'
'            Case eQuestUpdateInfo.ieArmies
'                .RequiredArmys.Obtained = Param
'
'            Case eQuestUpdateInfo.ieChaos
'                .RequiredChaos.Obtained = Param
'
'            Case eQuestUpdateInfo.ieQuestTime
'                QuestList(QuestSlot).Time.Obtained = Param
'
'            Case eQuestUpdateInfo.ieStageTime
'                .Time.Obtained = Param
'        End Select
'    End With
'
'    'if watching the same slot, update it
'    If MirandoPanelQuest Then
'        Call frmQuests.CheckUpdateNeeded(QuestSlot)
'    End If
'
'End Sub

Public Sub HandleClearQuestSlot()
On Error GoTo ErrHandler
  

''***************************************************
''Autor: ZaMa
''Last modified: 26/01/2011 by ZaMa
''Recibe y maneja el paquete ClearQuestSlot del servidor.
''***************************************************
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If

    'Leemos el id del paquete
    Call incomingData.ReadByte
    Dim QuestSlot As Byte
    QuestSlot = incomingData.ReadByte

    'Call modQuests.ClearQuestSlot(QuestSlot)

    ' Si esta en el panel, lo actualizo
    If MirandoPanelQuest Then
        ' Reload quest list
        'Call frmQuests.Load_trvMisiones
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleClearQuestSlot de Protocol.bas")
End Sub

'Public Sub HandleOpenQuestPanel()
''***************************************************
''Autor: ZaMa
''Last modified: 29/01/2011 by ZaMa
''Recibe y maneja el paquete OpenQuestPanel del servidor.
''***************************************************
'    If incomingData.length < 2 Then
'        Err.Raise incomingData.NotEnoughDataErrCode
'        Exit Sub
'    End If
'
'    'Leemos el id del paquete
'    With incomingData
'        Call incomingData.ReadByte
'
'        Dim QuestSlot As Byte
'        QuestSlot = incomingData.ReadByte
'
'        While QuestSlot <> MAX_USER_QUESTS + 1
'            QuestList(QuestSlot).Time.Obtained = incomingData.ReadLong
'            QuestList(QuestSlot).Stages(QuestList(QuestSlot).NumStages).Time.Obtained = incomingData.ReadLong
'
'            QuestSlot = incomingData.ReadByte
'        Wend
'
'    End With
'
'    Set InvQuest = New clsGraphicalInventory
'    Call InvQuest.Initialize(ClientSetup.ddexConfig, frmQuests.picInvQuest, MAX_QUESTINVENTORY_SLOTS)
'
'    Set invRequisitos = New clsGraphicalInventory
'    Call invRequisitos.Initialize(ClientSetup.ddexConfig, frmQuests.picRequisitos, 8)
'
'    'Fill quest inventory
'    Dim Slot As Long
'    For Slot = 1 To MAX_QUESTINVENTORY_SLOTS
'        With UserQuestInventory(Slot)
'            If .ObjIndex <> 0 Then
'                Call InvQuest.SetItem(Slot, .ObjIndex, .Amount, 0, .GrhIndex, .OBJType, 0, 0, 0, 0, 0, .Name, 0)
'            End If
'        End With
'    Next Slot
'
'    MirandoPanelQuest = True
'    frmQuests.Show , frmMain
'
'End Sub

''
' Writes the "LoginExistingChar" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteLoginExistingChar()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "LoginExistingChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    
    With outgoingData
        Call .WriteByte(ClientPacketID.LoginExistingChar)
        
        If UserName <> uName Then UserName = UserName & vbNullChar & uName
        Call .WriteASCIIString(UserName)
        
#If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(UserPassword)
#Else
        Call .WriteASCIIString(UserPassword)
#End If
        
        Call .WriteByte(App.Major)
        Call .WriteByte(App.Minor)
        Call .WriteByte(App.Revision)
        
#If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(MD5HushYo)
#End If

#If SeguridadTesteo Then
        Call .WriteASCIIString(getCode)
#End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteLoginExistingChar de Protocol.bas")
End Sub

''
' Writes the "LoginNewChar" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteLoginNewChar()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "LoginNewChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    
    With outgoingData
        Call .WriteByte(ClientPacketID.LoginNewChar)
        
        Call .WriteASCIIString(UserName)
        
#If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(UserPassword)
#Else
        Call .WriteASCIIString(UserPassword)
#End If
        
        Call .WriteByte(App.Major)
        Call .WriteByte(App.Minor)
        Call .WriteByte(App.Revision)
        
#If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(MD5HushYo)
#End If
        Call .WriteByte(UserRaza)
        Call .WriteByte(UserSexo)
        Call .WriteByte(UserClase)
        Call .WriteInteger(UserHead)
        
        Call .WriteASCIIString(UserEmail)
        
        Call .WriteByte(UserHogar)
        
#If SeguridadTesteo Then
        Call .WriteASCIIString(getCode)
#End If

    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteLoginNewChar de Protocol.bas")
End Sub

''
' Writes the "Talk" message to the outgoing data buffer.
'
' @param    chat The chat text to be sent.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTalk(ByVal chat As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Talk" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Talk)
        
        Call .WriteASCIIString(chat)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTalk de Protocol.bas")
End Sub

''
' Writes the "Yell" message to the outgoing data buffer.
'
' @param    chat The chat text to be sent.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteYell(ByVal chat As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Yell" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Yell)
        
        Call .WriteASCIIString(chat)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteYell de Protocol.bas")
End Sub

''
' Writes the "Whisper" message to the outgoing data buffer.
'
' @param    charIndex The index of the char to whom to whisper.
' @param    chat The chat text to be sent to the user.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWhisper(ByVal CharName As String, ByVal chat As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/12/10
'Writes the "Whisper" message to the outgoing data buffer
'03/12/10: Enanoh - Ahora se envía el nick y no el charindex.
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Whisper)
        
        Call .WriteASCIIString(CharName)
        
        Call .WriteASCIIString(chat)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWhisper de Protocol.bas")
End Sub

''
' Writes the "Walk" message to the outgoing data buffer.
'
' @param    heading The direction in wich the user is moving.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWalk(ByVal Heading As E_Heading)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Walk" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Walk)
        
        Call .WriteByte(Heading)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWalk de Protocol.bas")
End Sub

''
' Writes the "RequestPositionUpdate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestPositionUpdate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestPositionUpdate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestPositionUpdate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestPositionUpdate de Protocol.bas")
End Sub

''
' Writes the "Attack" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAttack()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Attack" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Attack)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAttack de Protocol.bas")
End Sub

''
' Writes the "PickUp" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePickUp()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PickUp" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PickUp)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePickUp de Protocol.bas")
End Sub

''
' Writes the "SafeToggle" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSafeToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SafeToggle" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.SafeToggle)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSafeToggle de Protocol.bas")
End Sub

''
' Writes the "ResuscitationSafeToggle" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteResuscitationToggle()
'**************************************************************
'Author: Rapsodius
'Creation Date: 10/10/07
'Writes the Resuscitation safe toggle packet to the outgoing data buffer.
'**************************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.ResuscitationSafeToggle)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteResuscitationToggle de Protocol.bas")
End Sub

''
' Writes the "RequestGuildLeaderInfo" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestGuildLeaderInfo()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestGuildLeaderInfo" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestGuildLeaderInfo)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestGuildLeaderInfo de Protocol.bas")
End Sub

Public Sub WriteRequestPartyForm()
'***************************************************
'Author: Budi
'Last Modification: 11/26/09
'Writes the "RequestPartyForm" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestPartyForm)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestPartyForm de Protocol.bas")
End Sub

''
' Writes the "ItemUpgrade" message to the outgoing data buffer.
'
' @param    ItemIndex The index to the item to upgrade.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteItemUpgrade(ByVal ItemIndex As Integer)
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 12/09/09
'Writes the "ItemUpgrade" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.ItemUpgrade)
    Call outgoingData.WriteInteger(ItemIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteItemUpgrade de Protocol.bas")
End Sub

''
' Writes the "RequestStadictis" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestStadictis()
'***************************************************
'Author: ZaMa
'Last Modification: 24/05/2012
'Writes the "RequestStadictis" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestStadictis)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestStadictis de Protocol.bas")
End Sub

''
' Writes the "RequestSkills" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestSkills()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestSkills" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestSkills)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestSkills de Protocol.bas")
End Sub

''
' Writes the "CommerceEnd" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCommerceEnd()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CommerceEnd" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.CommerceEnd)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCommerceEnd de Protocol.bas")
End Sub

''
' Writes the "UserCommerceEnd" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUserCommerceEnd()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UserCommerceEnd" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.UserCommerceEnd)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUserCommerceEnd de Protocol.bas")
End Sub

''
' Writes the "UserCommerceConfirm" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUserCommerceConfirm()
'***************************************************
'Author: ZaMa
'Last Modification: 14/12/2009
'Writes the "UserCommerceConfirm" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.UserCommerceConfirm)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUserCommerceConfirm de Protocol.bas")
End Sub

''
' Writes the "BankEnd" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBankEnd()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BankEnd" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.BankEnd)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBankEnd de Protocol.bas")
End Sub

''
' Writes the "UserCommerceOk" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUserCommerceOk()
'***************************************************
'Author: Fredy Horacio Treboux (liquid)
'Last Modification: 01/10/07
'Writes the "UserCommerceOk" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.UserCommerceOk)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUserCommerceOk de Protocol.bas")
End Sub

''
' Writes the "UserCommerceReject" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUserCommerceReject()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UserCommerceReject" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.UserCommerceReject)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUserCommerceReject de Protocol.bas")
End Sub

''
' Writes the "Drop" message to the outgoing data buffer.
'
' @param    slot Inventory slot where the item to drop is.
' @param    amount Number of items to drop.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDropXY(ByVal slot As Byte, ByVal Amount As Integer, x As Byte, y As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Drop" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.DropXY)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDropXY de Protocol.bas")
End Sub

Public Sub WriteDrop(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Drop" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Drop)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDrop de Protocol.bas")
End Sub

''
' Writes the "CastSpell" message to the outgoing data buffer.
'
' @param    slot Spell List slot where the spell to cast is.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCastSpell(ByVal slot As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CastSpell" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CastSpell)
        
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCastSpell de Protocol.bas")
End Sub

''
' Writes the "LeftClick" message to the outgoing data buffer.
'
' @param    x Tile coord in the x-axis in which the user clicked.
' @param    y Tile coord in the y-axis in which the user clicked.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteLeftClick(ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "LeftClick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.LeftClick)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteLeftClick de Protocol.bas")
End Sub

''
' Writes the "RightClick" message to the outgoing data buffer.
'
' @param    x Tile coord in the x-axis in which the user clicked.
' @param    y Tile coord in the y-axis in which the user clicked.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRightClick(ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 15/05/2011
'Writes the "RightClick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.RightClick)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRightClick de Protocol.bas")
End Sub

''
' Writes the "DoubleClick" message to the outgoing data buffer.
'
' @param    x Tile coord in the x-axis in which the user clicked.
' @param    y Tile coord in the y-axis in which the user clicked.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDoubleClick(ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "DoubleClick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.DoubleClick)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDoubleClick de Protocol.bas")
End Sub

''
' Writes the "Work" message to the outgoing data buffer.
'
' @param    skill The skill which the user attempts to use.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWork(ByVal Skill As eSkill)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Work" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Work)
        
        Call .WriteByte(Skill)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWork de Protocol.bas")
End Sub

''
' Writes the "UseSpellMacro" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUseSpellMacro()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UseSpellMacro" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.UseSpellMacro)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUseSpellMacro de Protocol.bas")
End Sub

''
' Writes the "UseItem" message to the outgoing data buffer.
'
' @param    slot Invetory slot where the item to use is.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUseItem(ByVal slot As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UseItem" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.UseItem)
        
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUseItem de Protocol.bas")
End Sub

''
' Writes the "CraftBlacksmith" message to the outgoing data buffer.
'
' @param    item Index of the item to craft in the list sent by the server.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCraftBlacksmith(ByVal Item As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CraftBlacksmith" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CraftBlacksmith)
        
        Call .WriteInteger(Item)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCraftBlacksmith de Protocol.bas")
End Sub

''
' Writes the "CraftCarpenter" message to the outgoing data buffer.
'
' @param    item Index of the item to craft in the list sent by the server.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCraftCarpenter(ByVal Item As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CraftCarpenter" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CraftCarpenter)
        
        Call .WriteInteger(Item)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCraftCarpenter de Protocol.bas")
End Sub

''
' Writes the "ShowGuildNews" message to the outgoing data buffer.
'

Public Sub WriteShowGuildNews()
'***************************************************
'Author: ZaMa
'Last Modification: 21/02/2010
'Writes the "ShowGuildNews" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
 
     outgoingData.WriteByte (ClientPacketID.ShowGuildNews)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteShowGuildNews de Protocol.bas")
End Sub


''
' Writes the "WorkLeftClick" message to the outgoing data buffer.
'
' @param    x Tile coord in the x-axis in which the user clicked.
' @param    y Tile coord in the y-axis in which the user clicked.
' @param    skill The skill which the user attempts to use.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWorkLeftClick(ByVal x As Byte, ByVal y As Byte, ByVal Skill As eSkill)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "WorkLeftClick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.WorkLeftClick)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
        
        Call .WriteByte(Skill)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWorkLeftClick de Protocol.bas")
End Sub

''
' Writes the "CreateNewGuild" message to the outgoing data buffer.
'
' @param    desc    The guild's description
' @param    name    The guild's name
' @param    site    The guild's website
' @param    codex   Array of all rules of the guild.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCreateNewGuild(ByVal Desc As String, ByVal Name As String, ByVal Site As String, ByRef Codex() As String, ByVal secName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CreateNewGuild" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Dim temp As String
    Dim I As Long
    
    With outgoingData
        Call .WriteByte(ClientPacketID.CreateNewGuild)
        
        Call .WriteASCIIString(Desc)
        If Name <> secName Then Name = Name & vbNullChar & secName
        Call .WriteASCIIString(Name)
        Call .WriteASCIIString(Site)
        
        For I = LBound(Codex()) To UBound(Codex())
            temp = temp & Codex(I) & SEPARATOR
        Next I
        
        If Len(temp) Then _
            temp = Left$(temp, Len(temp) - 1)
        
        Call .WriteASCIIString(temp)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCreateNewGuild de Protocol.bas")
End Sub

''
' Writes the "SpellInfo" message to the outgoing data buffer.
'
' @param    slot Spell List slot where the spell which's info is requested is.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSpellInfo(ByVal slot As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SpellInfo" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.SpellInfo)
        
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSpellInfo de Protocol.bas")
End Sub

''
' Writes the "EquipItem" message to the outgoing data buffer.
'
' @param    slot Invetory slot where the item to equip is.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteEquipItem(ByVal slot As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "EquipItem" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.EquipItem)
        
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteEquipItem de Protocol.bas")
End Sub

''
' Writes the "ChangeHeading" message to the outgoing data buffer.
'
' @param    heading The direction in wich the user is moving.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeHeading(ByVal Heading As E_Heading)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChangeHeading" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.ChangeHeading)
        
        Call .WriteByte(Heading)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeHeading de Protocol.bas")
End Sub

''
' Writes the "ModifySkills" message to the outgoing data buffer.
'
' @param    skillEdt a-based array containing for each skill the number of points to add to it.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteModifySkills(ByRef skillEdt() As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ModifySkills" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    
    With outgoingData
        Call .WriteByte(ClientPacketID.ModifySkills)
        
        For I = 1 To NUMSKILLS
            Call .WriteByte(skillEdt(I))
        Next I
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteModifySkills de Protocol.bas")
End Sub

''
' Writes the "Train" message to the outgoing data buffer.
'
' @param    creature Position within the list provided by the server of the creature to train against.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTrain(ByVal creature As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Train" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Train)
        
        Call .WriteByte(creature)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTrain de Protocol.bas")
End Sub

''
' Writes the "CommerceBuy" message to the outgoing data buffer.
'
' @param    slot Position within the NPC's inventory in which the desired item is.
' @param    amount Number of items to buy.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCommerceBuy(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CommerceBuy" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CommerceBuy)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCommerceBuy de Protocol.bas")
End Sub

''
' Writes the "BankExtractItem" message to the outgoing data buffer.
'
' @param    slot Position within the bank in which the desired item is.
' @param    amount Number of items to extract.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBankExtractItem(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BankExtractItem" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.BankExtractItem)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBankExtractItem de Protocol.bas")
End Sub

''
' Writes the "CommerceSell" message to the outgoing data buffer.
'
' @param    slot Position within user inventory in which the desired item is.
' @param    amount Number of items to sell.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCommerceSell(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CommerceSell" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CommerceSell)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCommerceSell de Protocol.bas")
End Sub

''
' Writes the "BankDeposit" message to the outgoing data buffer.
'
' @param    slot Position within the user inventory in which the desired item is.
' @param    amount Number of items to deposit.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBankDeposit(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BankDeposit" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.BankDeposit)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBankDeposit de Protocol.bas")
End Sub

''
' Writes the "ForumPost" message to the outgoing data buffer.
'
' @param    title The message's title.
' @param    message The body of the message.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteForumPost(ByVal Title As String, ByVal Message As String, ByVal ForumMsgType As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ForumPost" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.ForumPost)
        
        Call .WriteByte(ForumMsgType)
        Call .WriteASCIIString(Title)
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteForumPost de Protocol.bas")
End Sub

''
' Writes the "MoveSpell" message to the outgoing data buffer.
'
' @param    upwards True if the spell will be moved up in the list, False if it will be moved downwards.
' @param    slot Spell List slot where the spell which's info is requested is.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteMoveSpell(ByVal upwards As Boolean, ByVal slot As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "MoveSpell" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.MoveSpell)
        
        Call .WriteBoolean(upwards)
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMoveSpell de Protocol.bas")
End Sub

''
' Writes the "MoveBank" message to the outgoing data buffer.
'
' @param    upwards True if the item will be moved up in the list, False if it will be moved downwards.
' @param    slot Bank List slot where the item which's info is requested is.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteMoveBank(ByVal upwards As Boolean, ByVal slot As Byte)
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 06/14/09
'Writes the "MoveBank" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.MoveBank)
        
        Call .WriteBoolean(upwards)
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMoveBank de Protocol.bas")
End Sub

''
' Writes the "ClanCodexUpdate" message to the outgoing data buffer.
'
' @param    desc New description of the clan.
' @param    codex New codex of the clan.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteClanCodexUpdate(ByVal Desc As String, ByRef Codex() As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ClanCodexUpdate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Dim temp As String
    Dim I As Long
    
    With outgoingData
        Call .WriteByte(ClientPacketID.ClanCodexUpdate)
        
        Call .WriteASCIIString(Desc)
        
        For I = LBound(Codex()) To UBound(Codex())
            temp = temp & Codex(I) & SEPARATOR
        Next I
        
        If Len(temp) Then _
            temp = Left$(temp, Len(temp) - 1)
        
        Call .WriteASCIIString(temp)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteClanCodexUpdate de Protocol.bas")
End Sub

''
' Writes the "UserCommerceOffer" message to the outgoing data buffer.
'
' @param    slot Position within user inventory in which the desired item is.
' @param    amount Number of items to offer.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUserCommerceOffer(ByVal slot As Byte, ByVal Amount As Long, ByVal OfferSlot As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UserCommerceOffer" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.UserCommerceOffer)
        
        Call .WriteByte(slot)
        Call .WriteLong(Amount)
        Call .WriteByte(OfferSlot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUserCommerceOffer de Protocol.bas")
End Sub

Public Sub WriteCommerceChat(ByVal chat As String)
'***************************************************
'Author: ZaMa
'Last Modification: 03/12/2009
'Writes the "CommerceChat" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CommerceChat)
        
        Call .WriteASCIIString(chat)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCommerceChat de Protocol.bas")
End Sub


''
' Writes the "GuildAcceptPeace" message to the outgoing data buffer.
'
' @param    guild The guild whose peace offer is accepted.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildAcceptPeace(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildAcceptPeace" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildAcceptPeace)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildAcceptPeace de Protocol.bas")
End Sub

''
' Writes the "GuildRejectAlliance" message to the outgoing data buffer.
'
' @param    guild The guild whose aliance offer is rejected.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildRejectAlliance(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRejectAlliance" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildRejectAlliance)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildRejectAlliance de Protocol.bas")
End Sub

''
' Writes the "GuildRejectPeace" message to the outgoing data buffer.
'
' @param    guild The guild whose peace offer is rejected.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildRejectPeace(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRejectPeace" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildRejectPeace)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildRejectPeace de Protocol.bas")
End Sub

''
' Writes the "GuildAcceptAlliance" message to the outgoing data buffer.
'
' @param    guild The guild whose aliance offer is accepted.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildAcceptAlliance(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildAcceptAlliance" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildAcceptAlliance)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildAcceptAlliance de Protocol.bas")
End Sub

''
' Writes the "GuildOfferPeace" message to the outgoing data buffer.
'
' @param    guild The guild to whom peace is offered.
' @param    proposal The text to send with the proposal.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildOfferPeace(ByVal Guild As String, ByVal proposal As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildOfferPeace" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildOfferPeace)
        
        Call .WriteASCIIString(Guild)
        Call .WriteASCIIString(proposal)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildOfferPeace de Protocol.bas")
End Sub

''
' Writes the "GuildOfferAlliance" message to the outgoing data buffer.
'
' @param    guild The guild to whom an aliance is offered.
' @param    proposal The text to send with the proposal.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildOfferAlliance(ByVal Guild As String, ByVal proposal As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildOfferAlliance" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildOfferAlliance)
        
        Call .WriteASCIIString(Guild)
        Call .WriteASCIIString(proposal)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildOfferAlliance de Protocol.bas")
End Sub

''
' Writes the "GuildAllianceDetails" message to the outgoing data buffer.
'
' @param    guild The guild whose aliance proposal's details are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildAllianceDetails(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildAllianceDetails" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildAllianceDetails)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildAllianceDetails de Protocol.bas")
End Sub

''
' Writes the "GuildPeaceDetails" message to the outgoing data buffer.
'
' @param    guild The guild whose peace proposal's details are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildPeaceDetails(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildPeaceDetails" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildPeaceDetails)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildPeaceDetails de Protocol.bas")
End Sub

''
' Writes the "GuildRequestJoinerInfo" message to the outgoing data buffer.
'
' @param    username The user who wants to join the guild whose info is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildRequestJoinerInfo(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRequestJoinerInfo" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildRequestJoinerInfo)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildRequestJoinerInfo de Protocol.bas")
End Sub

''
' Writes the "GuildAlliancePropList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildAlliancePropList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildAlliancePropList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GuildAlliancePropList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildAlliancePropList de Protocol.bas")
End Sub

''
' Writes the "GuildPeacePropList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildPeacePropList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildPeacePropList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GuildPeacePropList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildPeacePropList de Protocol.bas")
End Sub

''
' Writes the "GuildDeclareWar" message to the outgoing data buffer.
'
' @param    guild The guild to which to declare war.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildDeclareWar(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildDeclareWar" message to the outgoing data buffer
'***************************************************
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildDeclareWar)
        
        Call .WriteASCIIString(Guild)
    End With
End Sub

''
' Writes the "GuildNewWebsite" message to the outgoing data buffer.
'
' @param    url The guild's new website's URL.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildNewWebsite(ByVal URL As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildNewWebsite" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildNewWebsite)
        
        Call .WriteASCIIString(URL)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildNewWebsite de Protocol.bas")
End Sub

''
' Writes the "GuildAcceptNewMember" message to the outgoing data buffer.
'
' @param    username The name of the accepted player.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildAcceptNewMember(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildAcceptNewMember" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildAcceptNewMember)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildAcceptNewMember de Protocol.bas")
End Sub

''
' Writes the "GuildRejectNewMember" message to the outgoing data buffer.
'
' @param    username The name of the rejected player.
' @param    reason The reason for which the player was rejected.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildRejectNewMember(ByVal UserName As String, ByVal Reason As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRejectNewMember" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildRejectNewMember)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildRejectNewMember de Protocol.bas")
End Sub

''
' Writes the "GuildKickMember" message to the outgoing data buffer.
'
' @param    username The name of the kicked player.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildKickMember(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildKickMember" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildKickMember)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildKickMember de Protocol.bas")
End Sub

''
' Writes the "GuildUpdateNews" message to the outgoing data buffer.
'
' @param    news The news to be posted.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildUpdateNews(ByVal news As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildUpdateNews" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildUpdateNews)
        
        Call .WriteASCIIString(news)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildUpdateNews de Protocol.bas")
End Sub

''
' Writes the "GuildMemberInfo" message to the outgoing data buffer.
'
' @param    username The user whose info is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildMemberInfo(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildMemberInfo" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildMemberInfo)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildMemberInfo de Protocol.bas")
End Sub

''
' Writes the "GuildOpenElections" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildOpenElections()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildOpenElections" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GuildOpenElections)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildOpenElections de Protocol.bas")
End Sub

''
' Writes the "GuildRequestMembership" message to the outgoing data buffer.
'
' @param    guild The guild to which to request membership.
' @param    application The user's application sheet.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildRequestMembership(ByVal Guild As String, ByVal Application As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRequestMembership" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildRequestMembership)
        
        Call .WriteASCIIString(Guild)
        Call .WriteASCIIString(Application)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildRequestMembership de Protocol.bas")
End Sub

''
' Writes the "GuildRequestDetails" message to the outgoing data buffer.
'
' @param    guild The guild whose details are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildRequestDetails(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRequestDetails" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildRequestDetails)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildRequestDetails de Protocol.bas")
End Sub

''
' Writes the "Online" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteOnline()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Online" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Online)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteOnline de Protocol.bas")
End Sub

''
' Writes the "Quit" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteQuit()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 08/16/08
'Writes the "Quit" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Quit)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteQuit de Protocol.bas")
End Sub

''
' Writes the "GuildLeave" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildLeave()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildLeave" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GuildLeave)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildLeave de Protocol.bas")
End Sub

''
' Writes the "RequestAccountState" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestAccountState()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestAccountState" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestAccountState)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestAccountState de Protocol.bas")
End Sub

''
' Writes the "PetStand" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePetStand()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PetStand" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PetStand)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePetStand de Protocol.bas")
End Sub

''
' Writes the "PetFollow" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePetFollow()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PetFollow" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PetFollow)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePetFollow de Protocol.bas")
End Sub

''
' Writes the "ReleasePet" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReleasePet(ByVal fromForm As Boolean, Optional ByVal petSlot As Byte = 0)
'***************************************************
'Author: ZaMa
'Last Modification: 18/11/2009
'Writes the "ReleasePet" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.ReleasePet)
    Call outgoingData.WriteBoolean(fromForm)
    Call outgoingData.WriteByte(petSlot)
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReleasePet de Protocol.bas")
End Sub

''
' Writes the "ReleasePet" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReleaseTammedPet(ByVal petIndex As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 18/11/2009
'Writes the "ReleasePet" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.ReleasePet)
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReleasePet de Protocol.bas")
End Sub


''
' Writes the "TrainList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTrainList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TrainList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.TrainList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTrainList de Protocol.bas")
End Sub

''
' Writes the "Rest" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRest()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Rest" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Rest)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRest de Protocol.bas")
End Sub

''
' Writes the "Meditate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteMeditate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Meditate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Meditate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMeditate de Protocol.bas")
End Sub

''
' Writes the "Resucitate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteResucitate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Resucitate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Resucitate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteResucitate de Protocol.bas")
End Sub

''
' Writes the "Consultation" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteConsultation()
'***************************************************
'Author: ZaMa
'Last Modification: 01/05/2010
'Writes the "Consultation" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Consultation)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteConsultation de Protocol.bas")
End Sub

''
' Writes the "Heal" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteHeal()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Heal" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Heal)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteHeal de Protocol.bas")
End Sub

''
' Writes the "Help" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteHelp()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Help" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Help)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteHelp de Protocol.bas")
End Sub

''
' Writes the "RequestStats" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestStats()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestStats" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestStats)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestStats de Protocol.bas")
End Sub

''
' Writes the "CommerceStart" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCommerceStart()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CommerceStart" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.CommerceStart)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCommerceStart de Protocol.bas")
End Sub

''
' Writes the "BankStart" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBankStart()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BankStart" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.BankStart)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBankStart de Protocol.bas")
End Sub

''
' Writes the "Enlist" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteEnlist()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Enlist" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Enlist)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteEnlist de Protocol.bas")
End Sub

''
' Writes the "Information" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteInformation()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Information" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Information)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteInformation de Protocol.bas")
End Sub

''
' Writes the "Reward" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReward()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Reward" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Reward)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReward de Protocol.bas")
End Sub

''
' Writes the "RequestMOTD" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestMOTD()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestMOTD" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestMOTD)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestMOTD de Protocol.bas")
End Sub

''
' Writes the "UpTime" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUpTime()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UpTime" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.UpTime)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUpTime de Protocol.bas")
End Sub

''
' Writes the "PartyLeave" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyLeave()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyLeave" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PartyLeave)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyLeave de Protocol.bas")
End Sub

''
' Writes the "PartyCreate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyCreate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyCreate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PartyCreate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyCreate de Protocol.bas")
End Sub

''
' Writes the "PartyJoin" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyJoin()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyJoin" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PartyJoin)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyJoin de Protocol.bas")
End Sub

''
' Writes the "Inquiry" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteInquiry()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Inquiry" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Inquiry)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteInquiry de Protocol.bas")
End Sub

''
' Writes the "GuildMessage" message to the outgoing data buffer.
'
' @param    message The message to send to the guild.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildRequestDetails" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildMessage de Protocol.bas")
End Sub

''
' Writes the "PartyMessage" message to the outgoing data buffer.
'
' @param    message The message to send to the party.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.PartyMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyMessage de Protocol.bas")
End Sub

''
' Writes the "CentinelReport" message to the outgoing data buffer.
'
' @param    number The number to report to the centinel.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCentinelReport(ByVal Number As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CentinelReport" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CentinelReport)
        
        Call .WriteInteger(Number)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCentinelReport de Protocol.bas")
End Sub

''
' Writes the "GuildOnline" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildOnline()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildOnline" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GuildOnline)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildOnline de Protocol.bas")
End Sub

''
' Writes the "PartyOnline" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyOnline()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyOnline" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.PartyOnline)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyOnline de Protocol.bas")
End Sub

''
' Writes the "CouncilMessage" message to the outgoing data buffer.
'
' @param    message The message to send to the other council members.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCouncilMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CouncilMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CouncilMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCouncilMessage de Protocol.bas")
End Sub

''
' Writes the "RoleMasterRequest" message to the outgoing data buffer.
'
' @param    message The message to send to the role masters.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRoleMasterRequest(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RoleMasterRequest" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.RoleMasterRequest)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRoleMasterRequest de Protocol.bas")
End Sub

''
' Writes the "GMRequest" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGMRequest()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GMRequest" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMRequest)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGMRequest de Protocol.bas")
End Sub

''
' Writes the "BugReport" message to the outgoing data buffer.
'
' @param    message The message explaining the reported bug.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBugReport(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BugReport" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.bugReport)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBugReport de Protocol.bas")
End Sub

''
' Writes the "ChangeDescription" message to the outgoing data buffer.
'
' @param    desc The new description of the user's character.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeDescription(ByVal Desc As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChangeDescription" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.ChangeDescription)
        
        Call .WriteASCIIString(Desc)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeDescription de Protocol.bas")
End Sub

''
' Writes the "GuildVote" message to the outgoing data buffer.
'
' @param    username The user to vote for clan leader.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildVote(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildVote" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildVote)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildVote de Protocol.bas")
End Sub

''
' Writes the "Punishments" message to the outgoing data buffer.
'
' @param    username The user whose's  punishments are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePunishments(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Punishments" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  

    UserName = complexNameToSimple(UserName, True)

    With outgoingData
        Call .WriteByte(ClientPacketID.Punishments)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePunishments de Protocol.bas")
End Sub

''
' Writes the "Gamble" message to the outgoing data buffer.
'
' @param    amount The amount to gamble.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGamble(ByVal Amount As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Gamble" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Gamble)
        
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGamble de Protocol.bas")
End Sub

''
' Writes the "InquiryVote" message to the outgoing data buffer.
'
' @param    opt The chosen option to vote for.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteInquiryVote(ByVal opt As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "InquiryVote" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.InquiryVote)
        
        Call .WriteByte(opt)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteInquiryVote de Protocol.bas")
End Sub

''
' Writes the "LeaveFaction" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteLeaveFaction()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "LeaveFaction" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.LeaveFaction)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteLeaveFaction de Protocol.bas")
End Sub

''
' Writes the "BankExtractGold" message to the outgoing data buffer.
'
' @param    amount The amount of money to extract from the bank.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBankExtractGold(ByVal Amount As Long)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BankExtractGold" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.BankExtractGold)
        
        Call .WriteLong(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBankExtractGold de Protocol.bas")
End Sub

''
' Writes the "BankDepositGold" message to the outgoing data buffer.
'
' @param    amount The amount of money to deposit in the bank.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBankDepositGold(ByVal Amount As Long)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BankDepositGold" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.BankDepositGold)
        
        Call .WriteLong(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBankDepositGold de Protocol.bas")
End Sub

''
' Writes the "Denounce" message to the outgoing data buffer.
'
' @param    message The message to send with the denounce.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDenounce(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Denounce" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Denounce)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDenounce de Protocol.bas")
End Sub

''
' Writes the "GuildFundate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildFundate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/21/2001
'Writes the "GuildFundate" message to the outgoing data buffer
'14/12/2009: ZaMa - Now first checks if the user can foundate a guild.
'03/21/2001: Pato - Deleted de clanType param.
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GuildFundate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildFundate de Protocol.bas")
End Sub

''
' Writes the "GuildFundation" message to the outgoing data buffer.
'
' @param    clanType The alignment of the clan to be founded.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildFundation(ByVal clanType As eClanType)
'***************************************************
'Author: ZaMa
'Last Modification: 14/12/2009
'Writes the "GuildFundation" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GuildFundation)
        
        Call .WriteByte(clanType)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildFundation de Protocol.bas")
End Sub

''
' Writes the "PartyKick" message to the outgoing data buffer.
'
' @param    username The user to kick fro mthe party.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyKick(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyKick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.PartyKick)
            
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyKick de Protocol.bas")
End Sub

''
' Writes the "PartySetLeader" message to the outgoing data buffer.
'
' @param    username The user to set as the party's leader.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartySetLeader(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartySetLeader" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.PartySetLeader)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartySetLeader de Protocol.bas")
End Sub

''
' Writes the "PartyAcceptMember" message to the outgoing data buffer.
'
' @param    username The user to accept into the party.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePartyAcceptMember(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "PartyAcceptMember" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.PartyAcceptMember)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePartyAcceptMember de Protocol.bas")
End Sub

''
' Writes the "GuildMemberList" message to the outgoing data buffer.
'
' @param    guild The guild whose member list is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildMemberList(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildMemberList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GuildMemberList)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildMemberList de Protocol.bas")
End Sub

Public Sub WriteAdminChangeGuildAlign(ByVal GuildName As String, ByVal NewAlignment As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildMemberList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AdminChangeGuildAlign)
        
        Call .WriteASCIIString(GuildName)
        Call .WriteByte(NewAlignment)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAdminChangeGuildAlign de Protocol.bas")
End Sub

''
' Writes the "InitCrafting" message to the outgoing data buffer.
'
' @param    Cantidad The final aumont of item to craft.

Public Sub WriteInitCrafting(ByVal cantidad As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 29/01/2010
'Writes the "InitCrafting" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.InitCrafting)
        Call .WriteLong(cantidad)
        
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteInitCrafting de Protocol.bas")
End Sub

''
' Writes the "Home" message to the outgoing data buffer.
'
Public Sub WriteHome()
'***************************************************
'Author: Budi
'Last Modification: 01/06/10
'Writes the "Home" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Home)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteHome de Protocol.bas")
End Sub



''
' Writes the "GMMessage" message to the outgoing data buffer.
'
' @param    message The message to be sent to the other GMs online.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGMMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GMMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GMMessage)
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGMMessage de Protocol.bas")
End Sub

''
' Writes the "ShowName" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteShowName()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ShowName" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.showName)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteShowName de Protocol.bas")
End Sub

''
' Writes the "OnlineRoyalArmy" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteOnlineRoyalArmy()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "OnlineRoyalArmy" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.OnlineRoyalArmy)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteOnlineRoyalArmy de Protocol.bas")
End Sub

''
' Writes the "OnlineChaosLegion" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteOnlineChaosLegion()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "OnlineChaosLegion" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.OnlineChaosLegion)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteOnlineChaosLegion de Protocol.bas")
End Sub

''
' Writes the "GoNearby" message to the outgoing data buffer.
'
' @param    username The suer to approach.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGoNearby(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GoNearby" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call outgoingData.WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GoNearby)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGoNearby de Protocol.bas")
End Sub

''
' Writes the "Comment" message to the outgoing data buffer.
'
' @param    message The message to leave in the log as a comment.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteComment(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Comment" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Comment)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteComment de Protocol.bas")
End Sub

''
' Writes the "ServerTime" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteServerTime()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ServerTime" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.serverTime)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteServerTime de Protocol.bas")
End Sub

''
' Writes the "Where" message to the outgoing data buffer.
'
' @param    username The user whose position is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWhere(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Where" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Where)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWhere de Protocol.bas")
End Sub

''
' Writes the "CreaturesInMap" message to the outgoing data buffer.
'
' @param    map The map in which to check for the existing creatures.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCreaturesInMap(ByVal Map As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CreaturesInMap" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CreaturesInMap)
        
        Call .WriteInteger(Map)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCreaturesInMap de Protocol.bas")
End Sub

''
' Writes the "WarpMeToTarget" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWarpMeToTarget()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "WarpMeToTarget" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.WarpMeToTarget)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWarpMeToTarget de Protocol.bas")
End Sub

''
' Writes the "WarpChar" message to the outgoing data buffer.
'
' @param    username The user to be warped. "YO" represent's the user's char.
' @param    map The map to which to warp the character.
' @param    x The x position in the map to which to waro the character.
' @param    y The y position in the map to which to waro the character.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWarpChar(ByVal UserName As String, ByVal Map As Integer, ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "WarpChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.WarpChar)
        
        Call .WriteASCIIString(UserName)
        
        Call .WriteInteger(Map)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWarpChar de Protocol.bas")
End Sub

''
' Writes the "Silence" message to the outgoing data buffer.
'
' @param    username The user to silence.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSilence(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Silence" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Silence)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSilence de Protocol.bas")
End Sub

''
' Writes the "SOSShowList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSOSShowList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SOSShowList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.SOSShowList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSOSShowList de Protocol.bas")
End Sub

''
' Writes the "SOSRemove" message to the outgoing data buffer.
'
' @param    username The user whose SOS call has been already attended.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSOSRemove(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SOSRemove" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SOSRemove)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSOSRemove de Protocol.bas")
End Sub

''
' Writes the "GoToChar" message to the outgoing data buffer.
'
' @param    username The user to be approached.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGoToChar(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GoToChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GoToChar)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGoToChar de Protocol.bas")
End Sub

''
' Writes the "invisible" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteInvisible()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "invisible" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.invisible)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteInvisible de Protocol.bas")
End Sub

''
' Writes the "GMPanel" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGMPanel()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GMPanel" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.GMPanel)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGMPanel de Protocol.bas")
End Sub

''
' Writes the "RequestUserList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestUserList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestUserList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.RequestUserList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestUserList de Protocol.bas")
End Sub

''
' Writes the "Working" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWorking()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Working" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.Working)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWorking de Protocol.bas")
End Sub

''
' Writes the "Hiding" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteHiding()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Hiding" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.Hiding)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteHiding de Protocol.bas")
End Sub

''
' Writes the "Jail" message to the outgoing data buffer.
'
' @param    username The user to be sent to jail.
' @param    reason The reason for which to send him to jail.
' @param    time The time (in minutes) the user will have to spend there.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteJail(ByVal UserName As String, ByRef Reason As String, ByRef AdminNotes As String, ByVal punishmentID As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Jail" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Jail)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
        
        'Call .WriteByte(Time)
        
        Call .WriteInteger(punishmentID) ' Punishment ID
        
        Call .WriteASCIIString(AdminNotes) ' AdminNotes
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteJail de Protocol.bas")
End Sub

''
' Writes the "KillNPC" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteKillNPC()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "KillNPC" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.KillNPC)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteKillNPC de Protocol.bas")
End Sub

''
' Writes the "WarnUser" message to the outgoing data buffer.
'
' @param    username The user to be warned.
' @param    reason Reason for the warning.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteWarnUser(ByVal UserName As String, ByVal Reason As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "WarnUser" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.WarnUser)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWarnUser de Protocol.bas")
End Sub

''
' Writes the "EditChar" message to the outgoing data buffer.
'
' @param    UserName    The user to be edited.
' @param    editOption  Indicates what to edit in the char.
' @param    arg1        Additional argument 1. Contents depend on editoption.
' @param    arg2        Additional argument 2. Contents depend on editoption.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteEditChar(ByVal UserName As String, ByVal EditOption As eEditOptions, ByVal Arg1 As String, ByVal arg2 As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "EditChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.EditChar)
        
        Call .WriteASCIIString(UserName)
        
        Call .WriteByte(EditOption)
        
        Call .WriteASCIIString(Arg1)
        Call .WriteASCIIString(arg2)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteEditChar de Protocol.bas")
End Sub

''
' Writes the "RequestCharInfo" message to the outgoing data buffer.
'
' @param    username The user whose information is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharInfo(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharInfo" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharInfo)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharInfo de Protocol.bas")
End Sub

''
' Writes the "RequestCharStats" message to the outgoing data buffer.
'
' @param    username The user whose stats are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharStats(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharStats" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharStats)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharStats de Protocol.bas")
End Sub

''
' Writes the "RequestCharGold" message to the outgoing data buffer.
'
' @param    username The user whose gold is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharGold(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharGold" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharGold)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharGold de Protocol.bas")
End Sub
    
''
' Writes the "RequestCharInventory" message to the outgoing data buffer.
'
' @param    username The user whose inventory is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharInventory(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharInventory" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharInventory)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharInventory de Protocol.bas")
End Sub

''
' Writes the "RequestCharBank" message to the outgoing data buffer.
'
' @param    username The user whose banking information is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharBank(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharBank" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharBank)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharBank de Protocol.bas")
End Sub

''
' Writes the "RequestCharSkills" message to the outgoing data buffer.
'
' @param    username The user whose skills are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharSkills(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharSkills" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharSkills)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharSkills de Protocol.bas")
End Sub

''
' Writes the "ReviveChar" message to the outgoing data buffer.
'
' @param    username The user to eb revived.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReviveChar(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ReviveChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ReviveChar)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReviveChar de Protocol.bas")
End Sub

''
' Writes the "OnlineGM" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteOnlineGM()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "OnlineGM" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.OnlineGM)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteOnlineGM de Protocol.bas")
End Sub

''
' Writes the "OnlineMap" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteOnlineMap(ByVal Map As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 26/03/2009
'Writes the "OnlineMap" message to the outgoing data buffer
'26/03/2009: Now you don't need to be in the map to use the comand, so you send the map to server
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.OnlineMap)
        
        Call .WriteInteger(Map)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteOnlineMap de Protocol.bas")
End Sub

''
' Writes the "Forgive" message to the outgoing data buffer.
'
' @param    username The user to be forgiven.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteForgive(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Forgive" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Forgive)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteForgive de Protocol.bas")
End Sub

''
' Writes the "Kick" message to the outgoing data buffer.
'
' @param    username The user to be kicked.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteKick(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Kick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Kick)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteKick de Protocol.bas")
End Sub

''
' Writes the "Execute" message to the outgoing data buffer.
'
' @param    username The user to be executed.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteExecute(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Execute" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Execute)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteExecute de Protocol.bas")
End Sub

''
' Writes the "BanChar" message to the outgoing data buffer.
'
' @param    username The user to be banned.
' @param    reason The reason for which the user is to be banned.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBanChar(ByVal UserName As String, ByVal Reason As String, ByRef AdminNotes As String, ByVal PunishmentTypeId As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BanChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.banChar)
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
        Call .WriteASCIIString(AdminNotes)
        Call .WriteInteger(PunishmentTypeId)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBanChar de Protocol.bas")
End Sub

''
' Writes the "RequestPunishmentList" message to the outgoing data buffer.
'
' @param    username The user to be banned.
' @param    reason The reason for which the user is to be banned.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestPunishmentList(ByVal UserName As String, ByVal Reason As String, ByRef AdminNotes As String, ByVal PunishmentTypeId As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BanChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.banChar)
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
        Call .WriteASCIIString(AdminNotes)
        Call .WriteInteger(PunishmentTypeId)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestPunishmentList de Protocol.bas")
End Sub

''
' Writes the "UnbanChar" message to the outgoing data buffer.
'
' @param    username The user to be unbanned.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUnbanChar(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UnbanChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.UnbanChar)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUnbanChar de Protocol.bas")
End Sub

''
' Writes the "NPCFollow" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteNPCFollow()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "NPCFollow" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.NPCFollow)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteNPCFollow de Protocol.bas")
End Sub

''
' Writes the "SummonChar" message to the outgoing data buffer.
'
' @param    username The user to be summoned.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSummonChar(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SummonChar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, False)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SummonChar)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSummonChar de Protocol.bas")
End Sub

''
' Writes the "SpawnListRequest" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSpawnListRequest()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SpawnListRequest" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.SpawnListRequest)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSpawnListRequest de Protocol.bas")
End Sub

''
' Writes the "SpawnCreature" message to the outgoing data buffer.
'
' @param    creatureIndex The index of the creature in the spawn list to be spawned.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSpawnCreature(ByVal creatureIndex As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SpawnCreature" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SpawnCreature)
        
        Call .WriteInteger(creatureIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSpawnCreature de Protocol.bas")
End Sub

''
' Writes the "ResetNPCInventory" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteResetNPCInventory()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ResetNPCInventory" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ResetNPCInventory)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteResetNPCInventory de Protocol.bas")
End Sub

''
' Writes the "CleanWorld" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCleanWorld()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CleanWorld" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.CleanWorld)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCleanWorld de Protocol.bas")
End Sub

''
' Writes the "ServerMessage" message to the outgoing data buffer.
'
' @param    message The message to be sent to players.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteServerMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ServerMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ServerMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteServerMessage de Protocol.bas")
End Sub
''
' Writes the "MapMessage" message to the outgoing data buffer.
'
' @param    message The message to be sent to players.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteMapMessage(ByVal Message As String)
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Writes the "MapMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.MapMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMapMessage de Protocol.bas")
End Sub

''
' Writes the "NickToIP" message to the outgoing data buffer.
'
' @param    username The user whose IP is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteNickToIP(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "NickToIP" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.nickToIP)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteNickToIP de Protocol.bas")
End Sub

''
' Writes the "IPToNick" message to the outgoing data buffer.
'
' @param    IP The IP for which to search for players. Must be an array of 4 elements with the 4 components of the IP.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteIPToNick(ByRef Ip() As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "IPToNick" message to the outgoing data buffer
'***************************************************
    If UBound(Ip()) - LBound(Ip()) + 1 <> 4 Then Exit Sub   'Invalid IP
On Error GoTo ErrHandler
  
    
    Dim I As Long
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.IPToNick)
        
        For I = LBound(Ip()) To UBound(Ip())
            Call .WriteByte(Ip(I))
        Next I
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteIPToNick de Protocol.bas")
End Sub

''
' Writes the "GuildOnlineMembers" message to the outgoing data buffer.
'
' @param    guild The guild whose online player list is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildOnlineMembers(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildOnlineMembers" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GuildOnlineMembers)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildOnlineMembers de Protocol.bas")
End Sub

''
' Writes the "TeleportCreate" message to the outgoing data buffer.
'
' @param    map the map to which the teleport will lead.
' @param    x The position in the x axis to which the teleport will lead.
' @param    y The position in the y axis to which the teleport will lead.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTeleportCreate(ByVal Map As Integer, ByVal x As Byte, ByVal y As Byte, Optional ByVal Radio As Byte = 0)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TeleportCreate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
            Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TeleportCreate)
        
        Call .WriteInteger(Map)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
        
        Call .WriteByte(Radio)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTeleportCreate de Protocol.bas")
End Sub

''
' Writes the "TeleportDestroy" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTeleportDestroy()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TeleportDestroy" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.TeleportDestroy)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTeleportDestroy de Protocol.bas")
End Sub

''
' Writes the "RainToggle" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRainToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RainToggle" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.RainToggle)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRainToggle de Protocol.bas")
End Sub

''
' Writes the "SetCharDescription" message to the outgoing data buffer.
'
' @param    desc The description to set to players.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSetCharDescription(ByVal Desc As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SetCharDescription" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SetCharDescription)
        
        Call .WriteASCIIString(Desc)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSetCharDescription de Protocol.bas")
End Sub

''
' Writes the "ForceMIDIToMap" message to the outgoing data buffer.
'
' @param    midiID The ID of the midi file to play.
' @param    map The map in which to play the given midi.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteForceMIDIToMap(ByVal midiID As Byte, ByVal Map As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ForceMIDIToMap" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ForceMIDIToMap)
        
        Call .WriteByte(midiID)
        
        Call .WriteInteger(Map)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteForceMIDIToMap de Protocol.bas")
End Sub

''
' Writes the "ForceWAVEToMap" message to the outgoing data buffer.
'
' @param    waveID  The ID of the wave file to play.
' @param    Map     The map into which to play the given wave.
' @param    x       The position in the x axis in which to play the given wave.
' @param    y       The position in the y axis in which to play the given wave.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteForceWAVEToMap(ByVal waveID As Byte, ByVal Map As Integer, ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ForceWAVEToMap" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ForceWAVEToMap)
        
        Call .WriteByte(waveID)
        
        Call .WriteInteger(Map)
        
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteForceWAVEToMap de Protocol.bas")
End Sub

''
' Writes the "RoyalArmyMessage" message to the outgoing data buffer.
'
' @param    message The message to send to the royal army members.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRoyalArmyMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RoyalArmyMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RoyalArmyMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRoyalArmyMessage de Protocol.bas")
End Sub

''
' Writes the "ChaosLegionMessage" message to the outgoing data buffer.
'
' @param    message The message to send to the chaos legion member.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChaosLegionMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChaosLegionMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChaosLegionMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChaosLegionMessage de Protocol.bas")
End Sub

''
' Writes the "CitizenMessage" message to the outgoing data buffer.
'
' @param    message The message to send to citizens.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCitizenMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CitizenMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CitizenMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCitizenMessage de Protocol.bas")
End Sub

''
' Writes the "CriminalMessage" message to the outgoing data buffer.
'
' @param    message The message to send to criminals.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCriminalMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CriminalMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CriminalMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCriminalMessage de Protocol.bas")
End Sub

''
' Writes the "TalkAsNPC" message to the outgoing data buffer.
'
' @param    message The message to send to the royal army members.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTalkAsNPC(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TalkAsNPC" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TalkAsNPC)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTalkAsNPC de Protocol.bas")
End Sub

''
' Writes the "DestroyAllItemsInArea" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDestroyAllItemsInArea()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "DestroyAllItemsInArea" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.DestroyAllItemsInArea)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDestroyAllItemsInArea de Protocol.bas")
End Sub

''
' Writes the "AcceptRoyalCouncilMember" message to the outgoing data buffer.
'
' @param    username The name of the user to be accepted into the royal army council.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAcceptRoyalCouncilMember(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "AcceptRoyalCouncilMember" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AcceptRoyalCouncilMember)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAcceptRoyalCouncilMember de Protocol.bas")
End Sub

''
' Writes the "AcceptChaosCouncilMember" message to the outgoing data buffer.
'
' @param    username The name of the user to be accepted as a chaos council member.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAcceptChaosCouncilMember(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "AcceptChaosCouncilMember" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AcceptChaosCouncilMember)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAcceptChaosCouncilMember de Protocol.bas")
End Sub

''
' Writes the "ItemsInTheFloor" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteItemsInTheFloor()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ItemsInTheFloor" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ItemsInTheFloor)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteItemsInTheFloor de Protocol.bas")
End Sub

''
' Writes the "MakeDumb" message to the outgoing data buffer.
'
' @param    username The name of the user to be made dumb.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteMakeDumb(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "MakeDumb" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.MakeDumb)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMakeDumb de Protocol.bas")
End Sub

''
' Writes the "MakeDumbNoMore" message to the outgoing data buffer.
'
' @param    username The name of the user who will no longer be dumb.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteMakeDumbNoMore(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "MakeDumbNoMore" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.MakeDumbNoMore)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMakeDumbNoMore de Protocol.bas")
End Sub

''
' Writes the "DumpIPTables" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDumpIPTables()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "DumpIPTables" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.dumpIPTables)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDumpIPTables de Protocol.bas")
End Sub

''
' Writes the "CouncilKick" message to the outgoing data buffer.
'
' @param    username The name of the user to be kicked from the council.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCouncilKick(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CouncilKick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CouncilKick)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCouncilKick de Protocol.bas")
End Sub

''
' Writes the "SetTrigger" message to the outgoing data buffer.
'
' @param    trigger The type of trigger to be set to the tile.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSetTrigger(ByVal Trigger As eTrigger)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SetTrigger" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SetTrigger)
        
        Call .WriteByte(Trigger)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSetTrigger de Protocol.bas")
End Sub

''
' Writes the "AskTrigger" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAskTrigger()
'***************************************************
'Author: Nicolas Matias Gonzalez (NIGO)
'Last Modification: 04/13/07
'Writes the "AskTrigger" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.AskTrigger)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAskTrigger de Protocol.bas")
End Sub

''
' Writes the "BannedIPList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBannedIPList()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BannedIPList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.BannedIPList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBannedIPList de Protocol.bas")
End Sub

''
' Writes the "BannedIPReload" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBannedIPReload()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BannedIPReload" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.BannedIPReload)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBannedIPReload de Protocol.bas")
End Sub

''
' Writes the "GuildBan" message to the outgoing data buffer.
'
' @param    guild The guild whose members will be banned.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteGuildBan(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "GuildBan" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GuildBan)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildBan de Protocol.bas")
End Sub

''
' Writes the "BanIP" message to the outgoing data buffer.
'
' @param    byIp    If set to true, we are banning by IP, otherwise the ip of a given character.
' @param    IP      The IP for which to search for players. Must be an array of 4 elements with the 4 components of the IP.
' @param    nick    The nick of the player whose ip will be banned.
' @param    reason  The reason for the ban.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteBanIP(ByVal byIp As Boolean, ByRef Ip() As Byte, ByVal Nick As String, ByVal Reason As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "BanIP" message to the outgoing data buffer
'***************************************************
    If byIp And UBound(Ip()) - LBound(Ip()) + 1 <> 4 Then Exit Sub   'Invalid IP
On Error GoTo ErrHandler
  
    
    Dim I As Long
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.BanIP)
        
        Call .WriteBoolean(byIp)
        
        If byIp Then
            For I = LBound(Ip()) To UBound(Ip())
                Call .WriteByte(Ip(I))
            Next I
        Else
            Call .WriteASCIIString(Nick)
        End If
        
        Call .WriteASCIIString(Reason)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteBanIP de Protocol.bas")
End Sub

''
' Writes the "UnbanIP" message to the outgoing data buffer.
'
' @param    IP The IP for which to search for players. Must be an array of 4 elements with the 4 components of the IP.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteUnbanIP(ByRef Ip() As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "UnbanIP" message to the outgoing data buffer
'***************************************************
    If UBound(Ip()) - LBound(Ip()) + 1 <> 4 Then Exit Sub   'Invalid IP
On Error GoTo ErrHandler
  
    
    Dim I As Long
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.UnbanIP)
        
        For I = LBound(Ip()) To UBound(Ip())
            Call .WriteByte(Ip(I))
        Next I
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteUnbanIP de Protocol.bas")
End Sub

''
' Writes the "CreateItem" message to the outgoing data buffer.
'
' @param    itemIndex The index of the item to be created.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCreateItem(ByVal ItemIndex As Long)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CreateItem" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CreateItem)
        Call .WriteInteger(ItemIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCreateItem de Protocol.bas")
End Sub

''
' Writes the "DestroyItems" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDestroyItems()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "DestroyItems" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.DestroyItems)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDestroyItems de Protocol.bas")
End Sub

''
' Writes the "ChaosLegionKick" message to the outgoing data buffer.
'
' @param    username The name of the user to be kicked from the Chaos Legion.
' @param    reason The reson for which the user is kicked from the Chaos Legion.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChaosLegionKick(ByVal UserName As String, ByVal Reason As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChaosLegionKick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChaosLegionKick)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChaosLegionKick de Protocol.bas")
End Sub

''
' Writes the "RoyalArmyKick" message to the outgoing data buffer.
'
' @param    username The name of the user to be kicked from the Royal Army.
' @param    reason The reson for which the user is kicked from the Royal Army.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRoyalArmyKick(ByVal UserName As String, ByVal Reason As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RoyalArmyKick" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RoyalArmyKick)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Reason)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRoyalArmyKick de Protocol.bas")
End Sub

''
' Writes the "ForceMIDIAll" message to the outgoing data buffer.
'
' @param    midiID The id of the midi file to play.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteForceMIDIAll(ByVal midiID As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ForceMIDIAll" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ForceMIDIAll)
        
        Call .WriteByte(midiID)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteForceMIDIAll de Protocol.bas")
End Sub

''
' Writes the "ForceWAVEAll" message to the outgoing data buffer.
'
' @param    waveID The id of the wave file to play.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteForceWAVEAll(ByVal waveID As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ForceWAVEAll" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ForceWAVEAll)
        
        Call .WriteByte(waveID)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteForceWAVEAll de Protocol.bas")
End Sub

''
' Writes the "RemovePunishment" message to the outgoing data buffer.
'
' @param    username The user whose punishments will be altered.
' @param    punishment The id of the punishment to be removed.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRemovePunishment(ByVal UserName As String, ByVal punishment As Byte, ByVal NewText As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RemovePunishment" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RemovePunishment)
        
        Call .WriteASCIIString(UserName)
        Call .WriteByte(punishment)
        Call .WriteASCIIString(NewText)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRemovePunishment de Protocol.bas")
End Sub

''
' Writes the "TileBlockedToggle" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTileBlockedToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TileBlockedToggle" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.TileBlockedToggle)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTileBlockedToggle de Protocol.bas")
End Sub

''
' Writes the "KillNPCNoRespawn" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteKillNPCNoRespawn()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "KillNPCNoRespawn" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.KillNPCNoRespawn)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteKillNPCNoRespawn de Protocol.bas")
End Sub

''
' Writes the "KillAllNearbyNPCs" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteKillAllNearbyNPCs()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "KillAllNearbyNPCs" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.KillAllNearbyNPCs)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteKillAllNearbyNPCs de Protocol.bas")
End Sub

''
' Writes the "LastIP" message to the outgoing data buffer.
'
' @param    username The user whose last IPs are requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteLastIP(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "LastIP" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.LastIP)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteLastIP de Protocol.bas")
End Sub

''
' Writes the "ChangeMOTD" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMOTD()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChangeMOTD" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ChangeMOTD)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMOTD de Protocol.bas")
End Sub

''
' Writes the "SetMOTD" message to the outgoing data buffer.
'
' @param    message The message to be set as the new MOTD.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSetMOTD(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SetMOTD" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SetMOTD)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSetMOTD de Protocol.bas")
End Sub

''
' Writes the "SystemMessage" message to the outgoing data buffer.
'
' @param    message The message to be sent to all players.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSystemMessage(ByVal Message As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SystemMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SystemMessage)
        
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSystemMessage de Protocol.bas")
End Sub

''
' Writes the "CreateNPC" message to the outgoing data buffer.
'
' @param    npcIndex The index of the NPC to be created.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCreateNPC(ByVal NpcIndex As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CreateNPC" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CreateNPC)
        
        Call .WriteInteger(NpcIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCreateNPC de Protocol.bas")
End Sub

''
' Writes the "CreateNPCWithRespawn" message to the outgoing data buffer.
'
' @param    npcIndex The index of the NPC to be created.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCreateNPCWithRespawn(ByVal NpcIndex As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CreateNPCWithRespawn" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CreateNPCWithRespawn)
        
        Call .WriteInteger(NpcIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCreateNPCWithRespawn de Protocol.bas")
End Sub

''
' Writes the "ImperialArmour" message to the outgoing data buffer.
'
' @param    armourIndex The index of imperial armour to be altered.
' @param    objectIndex The index of the new object to be set as the imperial armour.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteImperialArmour(ByVal armourIndex As Byte, ByVal objectIndex As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ImperialArmour" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ImperialArmour)
        
        Call .WriteByte(armourIndex)
        
        Call .WriteInteger(objectIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteImperialArmour de Protocol.bas")
End Sub

''
' Writes the "ChaosArmour" message to the outgoing data buffer.
'
' @param    armourIndex The index of chaos armour to be altered.
' @param    objectIndex The index of the new object to be set as the chaos armour.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChaosArmour(ByVal armourIndex As Byte, ByVal objectIndex As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChaosArmour" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChaosArmour)
        
        Call .WriteByte(armourIndex)
        
        Call .WriteInteger(objectIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChaosArmour de Protocol.bas")
End Sub

''
' Writes the "NavigateToggle" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteNavigateToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "NavigateToggle" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.NavigateToggle)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteNavigateToggle de Protocol.bas")
End Sub

''
' Writes the "ServerOpenToUsersToggle" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteServerOpenToUsersToggle()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ServerOpenToUsersToggle" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ServerOpenToUsersToggle)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteServerOpenToUsersToggle de Protocol.bas")
End Sub

''
' Writes the "TurnOffServer" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTurnOffServer()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TurnOffServer" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.TurnOffServer)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTurnOffServer de Protocol.bas")
End Sub

''
' Writes the "TurnCriminal" message to the outgoing data buffer.
'
' @param    username The name of the user to turn into criminal.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteTurnCriminal(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "TurnCriminal" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TurnCriminal)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTurnCriminal de Protocol.bas")
End Sub

''
' Writes the "ResetFactions" message to the outgoing data buffer.
'
' @param    username The name of the user who will be removed from any faction.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteResetFactions(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ResetFactions" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ResetFactions)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteResetFactions de Protocol.bas")
End Sub

''
' Writes the "RemoveCharFromGuild" message to the outgoing data buffer.
'
' @param    username The name of the user who will be removed from any guild.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRemoveCharFromGuild(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RemoveCharFromGuild" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RemoveCharFromGuild)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRemoveCharFromGuild de Protocol.bas")
End Sub

''
' Writes the "RequestCharMail" message to the outgoing data buffer.
'
' @param    username The name of the user whose mail is requested.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRequestCharMail(ByVal UserName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "RequestCharMail" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestCharMail)
        
        Call .WriteASCIIString(UserName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestCharMail de Protocol.bas")
End Sub

''
' Writes the "AlterPassword" message to the outgoing data buffer.
'
' @param    username The name of the user whose mail is requested.
' @param    copyFrom The name of the user from which to copy the password.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAlterPassword(ByVal UserName As String, ByVal sNewPassword As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "AlterPassword" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AlterPassword)
        
        Call .WriteASCIIString(UserName)
    #If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(MD5.GetMD5String(sNewPassword))
        Call MD5.MD5Reset
    #Else
        Call .WriteASCIIString(sNewPassword)
    #End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAlterPassword de Protocol.bas")
End Sub

''
' Writes the "AlterMail" message to the outgoing data buffer.
'
' @param    username The name of the user whose mail is requested.
' @param    newMail The new email of the player.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAlterMail(ByVal UserName As String, ByVal newMail As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "AlterMail" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AlterMail)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(newMail)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAlterMail de Protocol.bas")
End Sub

''
' Writes the "AlterName" message to the outgoing data buffer.
'
' @param    username The name of the user whose mail is requested.
' @param    newName The new user name.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteAlterName(ByVal UserName As String, ByVal newName As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "AlterName" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AlterName)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(newName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAlterName de Protocol.bas")
End Sub

Public Sub WriteAlterGuildName(ByVal GuildName As String, ByVal newGuildName As String)
'***************************************************
'Author: Lex!
'Last Modification: 14/05/12
'Writes the "AlterGuildName" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.AlterGuildName)
        
        Call .WriteASCIIString(GuildName)
        Call .WriteASCIIString(newGuildName)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAlterGuildName de Protocol.bas")
End Sub

''
' Writes the "ToggleCentinelActivated" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteToggleCentinelActivated()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ToggleCentinelActivated" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ToggleCentinelActivated)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteToggleCentinelActivated de Protocol.bas")
End Sub

''
' Writes the "DoBackup" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDoBackup()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "DoBackup" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.DoBackUp)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDoBackup de Protocol.bas")
End Sub

''
' Writes the "ShowGuildMessages" message to the outgoing data buffer.
'
' @param    guild The guild to listen to.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteShowGuildMessages(ByVal Guild As String)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ShowGuildMessages" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ShowGuildMessages)
        
        Call .WriteASCIIString(Guild)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteShowGuildMessages de Protocol.bas")
End Sub

''
' Writes the "SaveMap" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSaveMap()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SaveMap" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.SaveMap)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSaveMap de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoPK" message to the outgoing data buffer.
'
' @param    isPK True if the map is PK, False otherwise.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoPK(ByVal isPK As Boolean)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChangeMapInfoPK" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoPK)
        
        Call .WriteBoolean(isPK)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoPK de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoNoOcultar" message to the outgoing data buffer.
'
' @param    PermitirOcultar True if the map permits to hide, False otherwise.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoNoOcultar(ByVal PermitirOcultar As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 19/09/2010
'Writes the "ChangeMapInfoNoOcultar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoNoOcultar)
        
        Call .WriteBoolean(PermitirOcultar)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoNoOcultar de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoNoInvocar" message to the outgoing data buffer.
'
' @param    PermitirInvocar True if the map permits to invoke, False otherwise.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoNoInvocar(ByVal PermitirInvocar As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 18/09/2010
'Writes the "ChangeMapInfoNoInvocar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoNoInvocar)
        
        Call .WriteBoolean(PermitirInvocar)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoNoInvocar de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoBackup" message to the outgoing data buffer.
'
' @param    backup True if the map is to be backuped, False otherwise.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoBackup(ByVal backup As Boolean)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChangeMapInfoBackup" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoBackup)
        
        Call .WriteBoolean(backup)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoBackup de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoRestricted" message to the outgoing data buffer.
'
' @param    restrict NEWBIES (only newbies), NO (everyone), ARMADA (just Armadas), CAOS (just caos) or FACCION (Armadas & caos only)
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoRestricted(ByVal restrict As String)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "ChangeMapInfoRestricted" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoRestricted)
        
        Call .WriteASCIIString(restrict)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoRestricted de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoNoMagic" message to the outgoing data buffer.
'
' @param    nomagic TRUE if no magic is to be allowed in the map.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoNoMagic(ByVal nomagic As Boolean)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "ChangeMapInfoNoMagic" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoNoMagic)
        
        Call .WriteBoolean(nomagic)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoNoMagic de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoNoInvi" message to the outgoing data buffer.
'
' @param    noinvi TRUE if invisibility is not to be allowed in the map.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoNoInvi(ByVal noinvi As Boolean)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "ChangeMapInfoNoInvi" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoNoInvi)
        
        Call .WriteBoolean(noinvi)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoNoInvi de Protocol.bas")
End Sub
                            
''
' Writes the "ChangeMapInfoNoResu" message to the outgoing data buffer.
'
' @param    noresu TRUE if resurection is not to be allowed in the map.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoNoResu(ByVal noresu As Boolean)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "ChangeMapInfoNoResu" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoNoResu)
        
        Call .WriteBoolean(noresu)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoNoResu de Protocol.bas")
End Sub
                        
''
' Writes the "ChangeMapInfoLand" message to the outgoing data buffer.
'
' @param    land options: "BOSQUE", "NIEVE", "DESIERTO", "CIUDAD", "CAMPO", "DUNGEON".
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoLand(ByVal land As String)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "ChangeMapInfoLand" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoLand)
        
        Call .WriteASCIIString(land)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoLand de Protocol.bas")
End Sub
                        
''
' Writes the "ChangeMapInfoZone" message to the outgoing data buffer.
'
' @param    zone options: "BOSQUE", "NIEVE", "DESIERTO", "CIUDAD", "CAMPO", "DUNGEON".
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoZone(ByVal zone As String)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "ChangeMapInfoZone" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoZone)
        
        Call .WriteASCIIString(zone)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoZone de Protocol.bas")
End Sub

''
' Writes the "ChangeMapInfoStealNpc" message to the outgoing data buffer.
'
' @param    forbid TRUE if stealNpc forbiden.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChangeMapInfoStealNpc(ByVal forbid As Boolean)
'***************************************************
'Author: ZaMa
'Last Modification: 25/07/2010
'Writes the "ChangeMapInfoStealNpc" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoStealNpc)
        
        Call .WriteBoolean(forbid)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoStealNpc de Protocol.bas")
End Sub

''
' Writes the "SaveChars" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSaveChars()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "SaveChars" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.SaveChars)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSaveChars de Protocol.bas")
End Sub

''
' Writes the "CleanSOS" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCleanSOS()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "CleanSOS" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.CleanSOS)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCleanSOS de Protocol.bas")
End Sub

''
' Writes the "ShowServerForm" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteShowServerForm()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ShowServerForm" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ShowServerForm)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteShowServerForm de Protocol.bas")
End Sub

''
' Writes the "ShowDenouncesList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteShowDenouncesList()
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Writes the "ShowDenouncesList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ShowDenouncesList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteShowDenouncesList de Protocol.bas")
End Sub

''
' Writes the "EnableDenounces" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteEnableDenounces()
'***************************************************
'Author: ZaMa
'Last Modification: 14/11/2010
'Writes the "EnableDenounces" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.EnableDenounces)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteEnableDenounces de Protocol.bas")
End Sub

''
' Writes the "Night" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteNight()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Night" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.night)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteNight de Protocol.bas")
End Sub

''
' Writes the "KickAllChars" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteKickAllChars()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "KickAllChars" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.KickAllChars)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteKickAllChars de Protocol.bas")
End Sub

''
' Writes the "ReloadNPCs" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReloadNPCs()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ReloadNPCs" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ReloadNPCs)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReloadNPCs de Protocol.bas")
End Sub

''
' Writes the "ReloadServerIni" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReloadServerIni()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ReloadServerIni" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ReloadServerIni)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReloadServerIni de Protocol.bas")
End Sub

''
' Writes the "ReloadSpells" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReloadSpells()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ReloadSpells" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ReloadSpells)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReloadSpells de Protocol.bas")
End Sub

''
' Writes the "ReloadObjects" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteReloadObjects()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ReloadObjects" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ReloadObjects)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteReloadObjects de Protocol.bas")
End Sub

''
' Writes the "Restart" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRestart()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Restart" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.Restart)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRestart de Protocol.bas")
End Sub

''
' Writes the "ResetAutoUpdate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteResetAutoUpdate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ResetAutoUpdate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.ResetAutoUpdate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteResetAutoUpdate de Protocol.bas")
End Sub

''
' Writes the "ChatColor" message to the outgoing data buffer.
'
' @param    r The red component of the new chat color.
' @param    g The green component of the new chat color.
' @param    b The blue component of the new chat color.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteChatColor(ByVal r As Byte, ByVal g As Byte, ByVal b As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "ChatColor" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChatColor)
        
        Call .WriteByte(r)
        Call .WriteByte(g)
        Call .WriteByte(b)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChatColor de Protocol.bas")
End Sub

''
' Writes the "Ignored" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteIgnored()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Writes the "Ignored" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.Ignored)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteIgnored de Protocol.bas")
End Sub

''
' Writes the "CheckSlot" message to the outgoing data buffer.
'
' @param    UserName    The name of the char whose slot will be checked.
' @param    slot        The slot to be checked.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCheckSlot(ByVal UserName As String, ByVal slot As Byte)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modification: 26/01/2007
'Writes the "CheckSlot" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CheckSlot)
        Call .WriteASCIIString(UserName)
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCheckSlot de Protocol.bas")
End Sub

''
' Writes the "Ping" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePing()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 26/01/2007
'Writes the "Ping" message to the outgoing data buffer
'***************************************************
    'Prevent the timer from being cut
On Error GoTo ErrHandler
  
    If pingTime <> 0 Then Exit Sub
    
    Call outgoingData.WriteByte(ClientPacketID.Ping)
    
    ' Avoid computing errors due to frame rate
    Call FlushBuffer
    DoEvents
    
    pingTime = GetTickCount
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePing de Protocol.bas")
End Sub

''
' Writes the "ShareNpc" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteShareNpc()
'***************************************************
'Author: ZaMa
'Last Modification: 15/04/2010
'Writes the "ShareNpc" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.ShareNpc)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteShareNpc de Protocol.bas")
End Sub

''
' Writes the "StopSharingNpc" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteStopSharingNpc()
'***************************************************
'Author: ZaMa
'Last Modification: 15/04/2010
'Writes the "StopSharingNpc" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.StopSharingNpc)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteStopSharingNpc de Protocol.bas")
End Sub

''
' Writes the "SetIniVar" message to the outgoing data buffer.
'
' @param    sLlave the name of the key which contains the value to edit
' @param    sClave the name of the value to edit
' @param    sValor the new value to set to sClave
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSetIniVar(ByRef sLlave As String, ByRef sClave As String, ByRef sValor As String)
'***************************************************
'Author: Brian Chaia (BrianPr)
'Last Modification: 21/06/2009
'Writes the "SetIniVar" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SetIniVar)
        
        Call .WriteASCIIString(sLlave)
        Call .WriteASCIIString(sClave)
        Call .WriteASCIIString(sValor)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSetIniVar de Protocol.bas")
End Sub

''
' Writes the "CreatePretorianClan" message to the outgoing data buffer.
'
' @param    Map         The map in which create the pretorian clan.
' @param    X           The x pos where the king is settled.
' @param    Y           The y pos where the king is settled.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteCreatePretorianClan(ByVal Map As Integer, ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 29/10/2010
'Writes the "CreatePretorianClan" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CreatePretorianClan)
        Call .WriteInteger(Map)
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCreatePretorianClan de Protocol.bas")
End Sub

''
' Writes the "DeletePretorianClan" message to the outgoing data buffer.
'
' @param    Map         The map which contains the pretorian clan to be removed.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteDeletePretorianClan(ByVal Map As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 29/10/2010
'Writes the "DeletePretorianClan" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RemovePretorianClan)
        Call .WriteInteger(Map)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDeletePretorianClan de Protocol.bas")
End Sub

Public Sub WriteQuest()
'***************************************************
'Autor: Amraphen
'Escribe el paquete Quest al servidor.
'Last modified: 31/01/2010 by Amraphen
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Quest)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteQuest de Protocol.bas")
End Sub

Public Sub WriteQuestAccept(ByVal QuestIndex As Byte)
'***************************************************
'Autor: Amraphen
'Last modified: 31/01/2010 by Amraphen
'Escribe el paquete QuestAccept al servidor.
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.QuestAccept)
    Call outgoingData.WriteByte(QuestIndex)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteQuestAccept de Protocol.bas")
End Sub

Public Sub WriteQuestAbandon(ByVal QuestSlot As Byte)
'***************************************************
'Autor: Amraphen
'Last modified: 31/01/2010 by Amraphen
'Escribe el paquete QuestAbandon al servidor.
'***************************************************
    'Escribe el ID del paquete.
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.QuestAbandon)
    
    'Escribe el Slot de Quest.
    Call outgoingData.WriteByte(QuestSlot)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteQuestAbandon de Protocol.bas")
End Sub

Public Sub WriteOpenQuestPanel()
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Escribe el paquete OpenQuestPanel al servidor.
'***************************************************
    'Escribe el ID del paquete.
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.OpenQuestPanel)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteOpenQuestPanel de Protocol.bas")
End Sub

Public Sub WriteRequestQuestReward(ByVal QuestSlot As Byte)
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Escribe el paquete RequestQuestReward al servidor.
'***************************************************
    'Escribe el ID del paquete.
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestQuestReward)
    Call outgoingData.WriteByte(QuestSlot)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestQuestReward de Protocol.bas")
End Sub


''
' Flushes the outgoing data buffer of the user.
'
' @param    UserIndex User whose outgoing data buffer will be flushed.

Public Sub FlushBuffer()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Sends all data existing in the buffer
'***************************************************
On Error GoTo ErrHandler
  
    Dim sndData As String
    
    With outgoingData
        If .Length = 0 Then _
            Exit Sub
        
        sndData = .ReadASCIIStringFixed(.Length)
        
        Call SendData(sndData)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FlushBuffer de Protocol.bas")
End Sub

''
' Sends the data using the socket controls in the MainForm.
'
' @param    sdData  The data to be sent to the server.

Private Sub SendData(ByRef sdData As String)
On Error GoTo ErrHandler
  
    
    'No enviamos nada si no estamos conectados
#If UsarWrench = 1 Then
    If Not frmMain.Socket1.IsWritable Then
        'Put data back in the bytequeue
        Call outgoingData.WriteASCIIStringFixed(sdData)
        
        Exit Sub
    End If
    
    If Not frmMain.Socket1.Connected Then Exit Sub
#Else
    If frmMain.Winsock1.State <> sckConnected Then Exit Sub
#End If
Dim data() As Byte
Dim I As Long
Dim tmp As String

If SavingPackets Then
    data = StrConv(sdData, vbFromUnicode)

    For I = 0 To UBound(data)
        tmp = tmp & data(I) & " "
    Next I
    
    SavedPackets(UBound(SavedPackets)).data = tmp
    SavedPackets(UBound(SavedPackets)).Time = Time
    ReDim Preserve SavedPackets(1 To UBound(SavedPackets) + 1) As tSavedPackets
End If

#If Testeo Then
    data = StrConv(sdData, vbFromUnicode)
    
    tmp = "Bytes Enviados: "
    
    For I = 0 To UBound(data)
        tmp = tmp & data(I) & " "
    Next I
    
    Debug.Print "Datos Enviados: " & sdData
    Debug.Print tmp
#End If

#If SeguridadAlkon Then
    
    data = StrConv(sdData, vbFromUnicode)
    
    Call DataSent(data)
    
    sdData = StrConv(data, vbUnicode)
#End If
    
    'Send data!
#If UsarWrench = 1 Then
    Call frmMain.Socket1.Write(sdData, Len(sdData))
#Else
    Call frmMain.Winsock1.SendData(sdData)
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendData de Protocol.bas")
End Sub

''
' Writes the "MapMessage" message to the outgoing data buffer.
'
' @param    Dialog The new dialog of the NPC.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteSetDialog(ByVal dialog As String)
'***************************************************
'Author: Amraphen
'Last Modification: 18/11/2010
'Writes the "SetDialog" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SetDialog)
        
        Call .WriteASCIIString(dialog)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSetDialog de Protocol.bas")
End Sub

''
' Writes the "Impersonate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteImpersonate()
'***************************************************
'Author: ZaMa
'Last Modification: 20/11/2010
'Writes the "Impersonate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.Impersonate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteImpersonate de Protocol.bas")
End Sub

''
' Writes the "Imitate" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteImitate()
'***************************************************
'Author: ZaMa
'Last Modification: 20/11/2010
'Writes the "Imitate" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.Imitate)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteImitate de Protocol.bas")
End Sub

''
' Writes the "RecordAddObs" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRecordAddObs(ByVal RecordIndex As Byte, ByVal Observation As String)
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'Writes the "RecordAddObs" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RecordAddObs)
        
        Call .WriteByte(RecordIndex)
        Call .WriteASCIIString(Observation)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRecordAddObs de Protocol.bas")
End Sub

''
' Writes the "RecordAdd" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRecordAdd(ByVal Nickname As String, ByVal Reason As String)
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'Writes the "RecordAdd" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RecordAdd)
        
        Call .WriteASCIIString(Nickname)
        Call .WriteASCIIString(Reason)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRecordAdd de Protocol.bas")
End Sub

''
' Writes the "RecordRemove" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRecordRemove(ByVal RecordIndex As Byte)
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'Writes the "RecordRemove" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RecordRemove)
        
        Call .WriteByte(RecordIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRecordRemove de Protocol.bas")
End Sub

''
' Writes the "RecordListRequest" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRecordListRequest()
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'Writes the "RecordListRequest" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.GMCommands)
    Call outgoingData.WriteByte(eGMCommands.RecordListRequest)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRecordListRequest de Protocol.bas")
End Sub

''
' Writes the "RecordDetailsRequest" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteRecordDetailsRequest(ByVal RecordIndex As Byte)
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'Writes the "RecordDetailsRequest" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RecordDetailsRequest)
        
        Call .WriteByte(RecordIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRecordDetailsRequest de Protocol.bas")
End Sub

''
' Handles the RecordList message.

Private Sub HandleRecordList()
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'
'***************************************************
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim NumRecords As Byte
    Dim I As Long
    
    NumRecords = buffer.ReadByte
    
    'Se limpia el ListBox y se agregan los usuarios
    frmPanelGm.lstUsers.Clear
    For I = 1 To NumRecords
        frmPanelGm.lstUsers.AddItem buffer.ReadASCIIString
    Next I
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

''
' Handles the RecordDetails message.

Private Sub HandleRecordDetails()
'***************************************************
'Author: Amraphen
'Last Modification: 29/11/2010
'
'***************************************************
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Dim tmpStr As String
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
       
    With frmPanelGm
        .txtCreador.text = buffer.ReadASCIIString
        .txtDescrip.text = buffer.ReadASCIIString
        
        'Status del pj
        If buffer.ReadBoolean Then
            .lblEstado.ForeColor = vbGreen
            .lblEstado.Caption = "ONLINE"
        Else
            .lblEstado.ForeColor = vbRed
            .lblEstado.Caption = "OFFLINE"
        End If
        
        'IP del personaje
        tmpStr = buffer.ReadASCIIString
        If LenB(tmpStr) Then
            .txtIP.text = tmpStr
        Else
            .txtIP.text = "Usuario offline"
        End If
        
        'Tiempo online
        tmpStr = buffer.ReadASCIIString
        If LenB(tmpStr) Then
            .txtTimeOn.text = tmpStr
        Else
            .txtTimeOn.text = "Usuario offline"
        End If
        
        'Observaciones
        tmpStr = buffer.ReadASCIIString
        If LenB(tmpStr) Then
            .txtObs.text = tmpStr
        Else
            .txtObs.text = "Sin observaciones"
        End If
    End With
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub


''
' Writes the "Moveitem" message to the outgoing data buffer.
'
Public Sub WriteMoveItem(ByVal originalSlot As Integer, ByVal newSlot As Integer, ByVal moveType As eMoveType)
'***************************************************
'Author: Budi
'Last Modification: 05/01/2011
'Writes the "MoveItem" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.moveItem)
        Call .WriteByte(originalSlot)
        Call .WriteByte(newSlot)
        Call .WriteByte(moveType)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMoveItem de Protocol.bas")
End Sub

''
' Handles the ShowMenu message.

Private Sub HandleShowMenu()
'***************************************************
'Author: ZaMa
'Last Modification: 15/05/2010
'
'***************************************************
'Check if the packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    'Remove packet ID
    Call incomingData.ReadByte
    
    DisplayingMenu = incomingData.ReadByte
    frmMain.ShowMenu
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowMenu de Protocol.bas")
End Sub

''
' Handles the StrDextRunningOut message.

Private Sub HandleStrDextRunningOut()
'***************************************************
'Author: CHOTS
'Last Modification: 01/12/2014
'01/12/2014: D'Artagnan - Text changed.
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    Call ShowConsoleMsg("¡Tus atributos están próximos a regresar a su estado original!", 255, 130, 170, True)
    frmMain.tmrBlink.Enabled = True
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleStrDextRunningOut de Protocol.bas")
End Sub

''
' Handles the CharacterAttackMovement

Private Sub HandleCharacterAttackMovement()
'***************************************************
'Author: Amraphen
'Last Modification: 24/05/2010
'
'***************************************************
'Check if the packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
Dim CharIndex As Integer

    With incomingData
        'Remove packet ID
        Call .ReadByte
        
        CharIndex = .ReadInteger
    
        charlist(CharIndex).Arma.WeaponWalk(charlist(CharIndex).Heading).Started = 1
        charlist(CharIndex).UsandoArma = True
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCharacterAttackMovement de Protocol.bas")
End Sub

''
' Writes the "PMSend" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePMSend(ByVal UserName As String, ByVal Message As String)
'***************************************************
'Author: Amraphen
'Last Modification: 05/08/2011
'Writes the "PMSend" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.PMSend)

        If (InStrB(UserName, "+") <> 0) Then
            UserName = Replace$(UserName, "+", " ")
        End If
        
        UserName = UCase$(UserName)
        
        Call .WriteASCIIString(UserName)
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePMSend de Protocol.bas")
End Sub

''
' Writes the "PMList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePMList()
'***************************************************
'Author: Amraphen
'Last Modification: 05/08/2011
'Writes the "PMList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  

    Call outgoingData.WriteByte(ClientPacketID.PMList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePMList de Protocol.bas")
End Sub

''
' Writes the "PMDeleteList" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePMDeleteList()
'***************************************************
'Author: Amraphen
'Last Modification: 05/08/2011
'Writes the "PMDeleteList" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  

    Call outgoingData.WriteByte(ClientPacketID.PMDeleteList)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePMDeleteList de Protocol.bas")
End Sub

''
' Writes the "PMDeleteUser" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePMDeleteUser(ByVal UserName As String, ByVal PMIndex As Byte)
'***************************************************
'Author: Amraphen
'Last Modification: 05/08/2011
'Writes the "PMDeleteUser" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.PMDeleteUser)
        
        If (InStrB(UserName, "+") <> 0) Then
            UserName = Replace$(UserName, "+", " ")
        End If
        
        UserName = UCase$(UserName)

        Call .WriteASCIIString(UserName)
        Call .WriteByte(PMIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePMDeleteUser de Protocol.bas")
End Sub

''
' Writes the "PMListUser" message to the outgoing data buffer.
'
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WritePMListUser(ByVal UserName As String, ByVal PMIndex As Byte)
'***************************************************
'Author: Amraphen
'Last Modification: 05/08/2011
'Writes the "PMListUser" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    UserName = complexNameToSimple(UserName, True)
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.PMListUser)
        
        If (InStrB(UserName, "+") <> 0) Then
            UserName = Replace$(UserName, "+", " ")
        End If
        
        UserName = UCase$(UserName)

        Call .WriteASCIIString(UserName)
        Call .WriteByte(PMIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WritePMListUser de Protocol.bas")
End Sub

''
' Writes the "MenuAction" message to the outgoing data buffer.
'
Public Sub WriteMenuAction(ByVal iAction As Integer, ByVal slot As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 22/03/2012
'Writes the "MenuAction" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.MenuAction)
        Call .WriteInteger(iAction)
        Call .WriteByte(slot)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteMenuAction de Protocol.bas")
End Sub

Public Sub WriteTournamentParticipate()
'***************************************************
'Author: ZaMa
'Last Modification: 31/05/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Participar)
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTournamentParticipate de Protocol.bas")
End Sub
 
Public Sub WriteRequestTournamentCompetitors()
'***************************************************
'Author: ZaMa
'Last Modification: 31/05/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestTournamentCompetitors)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestTournamentCompetitors de Protocol.bas")
End Sub
 
Public Sub WriteTournamentDisqualify(ByRef Participante As String)
'***************************************************
'Author: ZaMa
'Last Modification: 31/05/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Descalificar)
        Call .WriteASCIIString(Participante)
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTournamentDisqualify de Protocol.bas")
End Sub
 
Public Sub WriteTournamentFight(ByRef Participante1 As String, ByRef Participante2 As String, ByVal ArenaIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 31/05/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.Pelea)
        Call .WriteASCIIString(Participante1)
        Call .WriteASCIIString(Participante2)
        Call .WriteInteger(ArenaIndex)
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTournamentFight de Protocol.bas")
End Sub
 
Public Sub WriteTorunamentCancel()
'***************************************************
'Author: ZaMa
'Last Modification: 31/05/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.CerrarTorneo)
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentCancel de Protocol.bas")
End Sub
 
Public Sub WriteTorunamentBegin()
'***************************************************
'Author: ZaMa
'Last Modification: 31/05/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.IniciarTorneo)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentBegin de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_Flags(ByVal EditOption As Byte, ByVal NewValue As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Modify byte-base flags of tournament configuration
'***************************************************
On Error GoTo ErrHandler
  

'TODO_TORNEO:
'ieMaxCompetitor
'ieMinLevel
'ieMaxLevel
'ieNumRoundsToWin
'ieKillAfterLoose

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(EditOption)
        Call .WriteByte(NewValue)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_Flags de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_SaveConfig()
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Saves current tournament configuration
'***************************************************
On Error GoTo ErrHandler
  

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(eTournamentEdit.ieSaveConfig)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_SaveConfig de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_RequiredGold(ByVal Gold As Long)
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Updates current required gold
'***************************************************
On Error GoTo ErrHandler
  

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(eTournamentEdit.ieSaveConfig)
        Call .WriteLong(Gold)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_RequiredGold de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_ForbiddenItems(ByVal NumItems As Byte, ByRef ItemList() As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Updates current forbidden items
'***************************************************
On Error GoTo ErrHandler
  

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(eTournamentEdit.ieForbiddenItems)
        
        Call .WriteByte(NumItems)
        
        Dim lItem As Long
        For lItem = 1 To NumItems
            Call .WriteInteger(ItemList(lItem))
        Next lItem
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_ForbiddenItems de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_PermitedClass(ByVal NumClases As Byte, ByRef ClassList() As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Updates current Permited Classes
'***************************************************
On Error GoTo ErrHandler
  

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(eTournamentEdit.iePermitedClass)
        
        Call .WriteByte(NumClases)
        
        Dim lClass As Long
        For lClass = 1 To NumClases
            Call .WriteByte(ClassList(lClass))
        Next lClass
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_PermitedClass de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_Map(ByVal EditOption As Byte, ByVal Map As Integer, ByVal x As Byte, ByVal y As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Updates current maps
'***************************************************
On Error GoTo ErrHandler
  

'TODO_TORNEO: EditOption
'ieWaitingMap
'ieFinalMap

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(EditOption)
        
        Call .WriteInteger(Map)
        Call .WriteByte(x)
        Call .WriteByte(y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_Map de Protocol.bas")
End Sub

Public Sub WriteTorunamentEdit_Arena(ByVal ArenaIndex As Byte, ByVal Map As Integer, _
    ByVal User1_X As Byte, ByVal User1_Y As Byte, ByVal User2_X As Byte, ByVal User2_Y As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 01/06/2012
'Updates current maps
'***************************************************
On Error GoTo ErrHandler
  

'TODO_TORNEO: EditOption
'ieWaitingMap
'ieFinalMap

    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.TorunamentEdit)
        Call .WriteByte(eTournamentEdit.ieArenaPosition)
        
        Call .WriteByte(ArenaIndex)
        Call .WriteInteger(Map)
        Call .WriteByte(User1_X)
        Call .WriteByte(User1_Y)
        Call .WriteByte(User2_X)
        Call .WriteByte(User2_Y)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteTorunamentEdit_Arena de Protocol.bas")
End Sub

''
' Handles the TournamentCompetitorList message.

Private Sub HandleTournamentCompetitorList()
'***************************************************
'Author: ZaMa
'Last Modification: 07/06/2012
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Tournament.CompetitorsList = Split(buffer.ReadASCIIString(), SEPARATOR)
    
    ' Update list
    frmTournament.Load_lstCompetitors
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub


''
' Handles the TournamentConfig message.

Private Sub HandleTournamentConfig()
'***************************************************
'Author: ZaMa
'Last Modification: 07/06/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim lTemp As Long
    With Tournament
        ' General
        .MinLevel = buffer.ReadByte
        .MaxLevel = buffer.ReadByte
        .MaxCompetitors = buffer.ReadByte
        .NumRoundsToWin = buffer.ReadByte
        .RequiredGold = buffer.ReadLong
        .KillAfterLoose = buffer.ReadByte
        
        ' Classes
        .NumPermitedClass = buffer.ReadByte
        
        If .NumPermitedClass <> 0 Then ReDim .PermitedClass(1 To .NumPermitedClass)
        For lTemp = 1 To .NumPermitedClass
            .PermitedClass(lTemp) = buffer.ReadByte
        Next lTemp
        
        ' Items
        .NumForbiddenItems = buffer.ReadByte
        
        If .NumForbiddenItems <> 0 Then ReDim .ForbiddenItem(1 To .NumForbiddenItems)
        For lTemp = 1 To .NumForbiddenItems
            .ForbiddenItem(lTemp) = buffer.ReadInteger
        Next lTemp
    
        ' Maps
        .WaitingMap.Map = buffer.ReadInteger
        .WaitingMap.x = buffer.ReadByte
        .WaitingMap.y = buffer.ReadByte
        
        .FinalMap.Map = buffer.ReadInteger
        .FinalMap.x = buffer.ReadByte
        .FinalMap.y = buffer.ReadByte
        
        For lTemp = 1 To MAX_ARENAS
            .Arenas(lTemp).Map = buffer.ReadInteger
            
            .Arenas(lTemp).UserPos1.x = buffer.ReadByte
            .Arenas(lTemp).UserPos1.x = buffer.ReadByte
            
            .Arenas(lTemp).UserPos2.x = buffer.ReadByte
            .Arenas(lTemp).UserPos2.x = buffer.ReadByte
        Next lTemp
    End With
    
    Call incomingData.CopyBuffer(buffer)
    ' Update screen
    frmTournament.UpdateConfig
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleTournamentConfig de Protocol.bas")
End Sub
 
Public Sub WriteRequestTournamentConfig()
'***************************************************
'Author: ZaMa
'Last Modification: 07/06/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.RequestTournamentConfig)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestTournamentConfig de Protocol.bas")
End Sub

''
' Writes the "HigherAdminsMessage" message to the outgoing data buffer.
'
' @param    message The message to be sent to the other higher admins online.
' @remarks  The data is not actually sent until the buffer is properly flushed.

Public Sub WriteHigherAdminsMessage(ByVal Message As String)
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 03/30/12
'Writes the "HigherAdminsMessage" message to the outgoing data buffer
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.HigherAdminsMessage)
        Call .WriteASCIIString(Message)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteHigherAdminsMessage de Protocol.bas")
End Sub
Public Sub WriteAccountLogin()
On Error GoTo ErrHandler
  
 
'
' @ Conecta la cuenta

    With outgoingData
        
        Call .WriteByte(ClientPacketID.AccountLogin)
        Call .WriteASCIIString(Acc_Data.Acc_Name)
    #If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(Acc_Data.Acc_Password)
    #Else
        Call .WriteASCIIString(Acc_Data.Acc_Password)
    #End If
        Call .WriteASCIIString(AccountGetToken())
        Call .WriteASCIIString(RandomClientToken)
        
        Call .WriteByte(App.Major)
        Call .WriteByte(App.Minor)
        Call .WriteByte(App.Revision)
        
    #If SeguridadAlkon Then
        Debug.Print MD5HushYo
        Call .WriteASCIIStringFixed(MD5HushYo)
    #End If
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountLogin de Protocol.bas")
End Sub
 
Public Sub WriteAccountLoginChar()
On Error GoTo ErrHandler
  
 
'
' @ Conecta un personaje de la cuenta.
 
    With outgoingData
         
         Call .WriteByte(ClientPacketID.AccountLoginChar)
         Call .WriteByte(Acc_Data.Acc_Char_Selected)
         Call .WriteByte(App.Major)
         Call .WriteByte(App.Minor)
         Call .WriteByte(App.Revision)
         Call .WriteASCIIString(AccountGetToken())
         Call .WriteASCIIString(RandomClientToken)
 
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountLoginChar de Protocol.bas")
End Sub
 
Public Sub WriteAccountCreateChar()
On Error GoTo ErrHandler
  
 
'
' @ Crea un personaje .
 
    With outgoingData
 
        Call .WriteByte(ClientPacketID.AccountCreateChar)
       
        Call .WriteASCIIString(Trim(UserName))
        Call .WriteByte(UserRaza)
        Call .WriteByte(UserSexo)
        Call .WriteByte(UserClase)
        Call .WriteInteger(UserHead)
        Call .WriteByte(UserHogar)
        Call .WriteByte(App.Major)
        Call .WriteByte(App.Minor)
        Call .WriteByte(App.Revision)
        Call .WriteASCIIString(AccountGetToken())
        Call .WriteASCIIString(RandomClientToken)
        
        Acc_Data.Acc_Waiting_CharName = UserName
                 
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountCreateChar de Protocol.bas")
End Sub
 
Public Sub WriteAccountCreate()
On Error GoTo ErrHandler
  
 
'
' @ Crea la cuenta.
 
    With outgoingData
    
        Call .WriteByte(ClientPacketID.AccountCreate)
        Call .WriteASCIIString(Acc_Data.Acc_Name)
    #If SeguridadAlkon Then
        Call .WriteASCIIStringFixed(Acc_Data.Acc_Password)
    #Else
        Call .WriteASCIIString(Acc_Data.Acc_Password)
    #End If
        Call .WriteASCIIString(Acc_Data.Acc_Email)
        Call .WriteASCIIString(Acc_Data.Acc_Pregunta)
        Call .WriteASCIIString(Acc_Data.Acc_Respuesta)
        Call .WriteByte(App.Major)
        Call .WriteByte(App.Minor)
        Call .WriteByte(App.Revision)
        Call .WriteASCIIString(RandomClientToken)
        
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountCreate de Protocol.bas")
End Sub
 
Public Sub WriteAccountDeleteChar()
On Error GoTo ErrHandler
  
 
'
' @ Borra un personaje.
 
    With outgoingData
         
         Call .WriteByte(ClientPacketID.AccountDeleteChar)
         Call .WriteByte(Acc_Data.Acc_Char_Selected)
         Call .WriteByte(App.Major)
         Call .WriteByte(App.Minor)
         Call .WriteByte(App.Revision)
         Call .WriteASCIIString(AccountGetToken())
         Call .WriteASCIIString(RandomClientToken)
         Call .WriteASCIIString(Acc_Data.Acc_Respuesta)
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountDeleteChar de Protocol.bas")
End Sub
 
Public Sub WriteAccountRecover()
On Error GoTo ErrHandler
  
 
'
' @ Recupera cuenta *
 
    With outgoingData
   
        Call .WriteByte(ClientPacketID.AccountRecover)
        Call .WriteASCIIString(Acc_Data.Acc_Name)
        Call .WriteASCIIString(Acc_Data.Acc_Token)
        
        Call .WriteByte(App.Major)
        Call .WriteByte(App.Minor)
        Call .WriteByte(App.Revision)
        
        Call .WriteASCIIString(RandomClientToken)
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountRecover de Protocol.bas")
End Sub

Public Sub WriteAccountChangePassword()
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.AccountChangePassword)

        #If SeguridadAlkon Then
            Call .WriteASCIIStringFixed(Acc_Data.Acc_Password)
            Call .WriteASCIIStringFixed(Acc_Data.Acc_New_Password)
        #Else
            Call .WriteASCIIString(Acc_Data.Acc_Password)
            Call .WriteASCIIString(Acc_Data.Acc_New_Password)
        #End If
        
        Call .WriteASCIIString(AccountGetToken())
        Call .WriteASCIIString(RandomClientToken)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccountChangePassword de Protocol.bas")
End Sub
 
Private Sub HandleAccountPersonaje()

'
' @ Agrega un personaje.
 
Dim buffer      As New clsByteQueue
Dim i_Slot      As Byte
Dim temp_Data   As modAccount.tAccChars

On Error GoTo ErrHandler

Call buffer.CopyBuffer(incomingData)
 
With temp_Data
    Call buffer.ReadByte
    
    'Cargo el slot.
    i_Slot = buffer.ReadByte()
    
    'Busco el nombre.
    .Char_Name = buffer.ReadASCIIString()
    
    .Char_Map_Name = buffer.ReadASCIIString()
    .Char_Muerto = buffer.ReadBoolean()
    .bSailing = buffer.ReadBoolean()
    .Char_Nivel = buffer.ReadByte()
    
    'Cargo los datos del char.
    With .Char_Character
        .Body = buffer.ReadInteger()
        .Head = buffer.ReadInteger()
        .Arma = buffer.ReadInteger()
        .Escudo = buffer.ReadInteger()
        .Casco = buffer.ReadInteger()
    End With
    
    If .Char_Name <> vbNullString Then
        ' Increase character counter.
        If i_Slot > Acc_Data.nCharCount Then
            Acc_Data.nCharCount = i_Slot
        End If
        
        'Agrego el personaje a la lista.
        Call modAccount.Agregar_Personaje(i_Slot, temp_Data)
    End If
End With

ErrHandler:
    Call incomingData.CopyBuffer(buffer)
 
End Sub

Private Sub HandleAccountRemoveChar()
'***************************************************
'Author: D'Artagnan
'Date: 20/06/2014
'Last Modification: 20/06/2014
'Remove a character from the account form.
'***************************************************
'Check if the packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    With incomingData
        ' Remove packet ID.
        Call .ReadByte
        ' Read char slot and remove it.
        Call AccountRemoveCharacter(.ReadByte())
        ' Close connection.
        Call frmMain.Disconnect
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccountRemoveChar de Protocol.bas")
End Sub

Private Sub HandleAccountShow()
'
' @ Muestra la cuenta.
'
On Error GoTo ErrHandler
  
Dim buffer As New clsByteQueue
 
'Copia el buffer.
Call buffer.CopyBuffer(incomingData)

    With buffer
        Call .ReadByte
        Acc_Data.Acc_Token = .ReadASCIIString()
    End With
    
    Call incomingData.CopyBuffer(buffer)
    
    ' Logging in account.
    If frmAccountCreate.Visible Then
        Unload frmAccountCreate
    ' Just finished with character creation.
    ElseIf frmCrearPersonaje.Visible Then
        Unload frmCrearPersonaje
    End If
    
    Call frmMain.Disconnect
    
    frmConnect.txtNombre = vbNullString
    frmConnect.txtPasswd = vbNullString
    frmConnect.Visible = False
    
    frmAccount.Caption = Acc_Data.Acc_Name & " - " & App.Title
    'frmAccount.cmdLog.Enabled = CBool(Acc_Data.Acc_Char_Selected)
    frmAccount.Visible = True
    frmAccount.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccountShow de Protocol.bas")
End Sub
 
Private Sub HandleAccountQuestion()
On Error GoTo ErrHandler
  
 
'
' @ Recibe la pregunta y muestra el formulario.
 
Dim buffer As New clsByteQueue
 
'Copia el buffer.
Call buffer.CopyBuffer(incomingData)
 
'Remove packetID
buffer.ReadByte
 
'Guarda la pregunta.
'Acc_Data.Acc_Pregunta = buffer.ReadASCIIString()
 
'Llena el label.
'frmAccountRecover.lblPregunta.Caption = Acc_Data.Acc_Pregunta
'frmAccountRecover.f_Recover.enabled = False
'frmAccountRecover.f_Response.Visible = True
 
'Muestra el frm
'frmAccountRecover.Show , frmConnect
 
'Las cosas donde van. (?)
Call incomingData.CopyBuffer(buffer)
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccountQuestion de Protocol.bas")
End Sub

Public Sub WriteGuildDesafio(ByVal Guild_desafio As String)
    With outgoingData
On Error GoTo ErrHandler
  
        Call .WriteByte(ClientPacketID.Guild_desafio)
        Call .WriteASCIIString(Guild_desafio)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGuildDesafio de Protocol.bas")
End Sub

Public Sub WriteChatDesafio(ByVal Texto As String)
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.Chat_desafio)
        Call .WriteASCIIString(Texto)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChatDesafio de Protocol.bas")
End Sub
  
Public Sub WriteCancel_desafio()
On Error GoTo ErrHandler
    Call outgoingData.WriteByte(ClientPacketID.Cancel_desafio)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCancel_desafio de Protocol.bas")
End Sub

Public Sub WriteAccept_desafio()
    With outgoingData
On Error GoTo ErrHandler
  
        Call .WriteByte(ClientPacketID.Accept_desafio)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccept_desafio de Protocol.bas")
End Sub

Public Sub WriteEnviardatos_desafio(ByVal Oro As Long, ByVal Dead As Byte, ByVal Time As Byte, ByVal StarTime As Byte, _
ByVal Mapa As Byte, ByVal Invisibilidad As Byte, ByVal Resucitar As Byte, ByVal Elementales As Byte)
On Error GoTo ErrHandler
  
    
    With outgoingData
        Call .WriteByte(ClientPacketID.Enviardatos_desafio)
        
        Call .WriteLong(Oro)
        Call .WriteByte(Dead)
        Call .WriteByte(Time)
        Call .WriteByte(StarTime)
        Call .WriteByte(Mapa)
        Call .WriteByte(Invisibilidad)
        Call .WriteByte(Resucitar)
        Call .WriteByte(Elementales)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteEnviardatos_desafio de Protocol.bas")
End Sub

Public Sub WriteGetPunishmentTypeList(ByRef userToPunish As String, ByVal punishmentType As Byte)
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.GetPunishmentTypeList)
        Call .WriteByte(punishmentType)
        Call .WriteASCIIString(userToPunish)
    
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteGetPunishmentTypeList de Protocol.bas")
End Sub

Public Sub HandleGetPunishmentTypeList()
On Error GoTo ErrHandler
  
    Dim amountOfTypes As Integer
    Dim amountOfRules As Integer
    
    Dim I As Integer, J As Integer
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
  
    
    With buffer
        'Remove the packet id
        Call .ReadByte
        frmPunishmentAdm.punishmentType = .ReadByte()
        frmPunishmentAdm.userToPunish = .ReadASCIIString()
        
        'Get the amount of punishment types
        amountOfTypes = .ReadInteger
                
        ReDim ModPunishments.punishmentList(amountOfTypes)
        
        For I = 0 To amountOfTypes
            ModPunishments.punishmentList(I).ID = .ReadInteger()
            ModPunishments.punishmentList(I).Name = .ReadASCIIString()
            ModPunishments.punishmentList(I).BaseType = frmPunishmentAdm.punishmentType
        Next I
        
        Call incomingData.CopyBuffer(buffer)
        
        frmPunishmentAdm.Show
        
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleGetPunishmentTypeList de Protocol.bas")
End Sub


Private Sub HandleShowLoginScreen()
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    frmConnect.Show
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleShowLoginScreen de Protocol.bas")
End Sub

Private Sub HandleCloseForm()
'***************************************************
'Author: D'Artagnan
'Creation Date: 07/11/2014
'Last Modification: 07/11/2014
'Close the specified form.
'***************************************************
On Error GoTo ErrHandler
  
    Dim sFormName As String
    Dim frmForm As Form
    Dim buffer As New clsByteQueue
 
'Copia el buffer.
Call buffer.CopyBuffer(incomingData)
  
    With buffer
        ' Remove packet ID.
        Call .ReadByte
        
        sFormName = .ReadASCIIString()
        
        Call incomingData.CopyBuffer(buffer)
        
        ' Find target.
        For Each frmForm In Forms
            If frmForm.Name = sFormName Then
                ' Close it.
                Unload frmForm
            End If
        Next
        
        ' Specific behavior.
        If sFormName = "frmAccount" Then
            frmConnect.Visible = True
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleCloseForm de Protocol.bas")
End Sub


Private Sub HandleEnableBerserker()
On Error GoTo ErrHandler
  

    If incomingData.Length < 2 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If

    'Remove packet ID
    Call incomingData.ReadByte
    
    UserBersekerEnabled = incomingData.ReadBoolean
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleEnableBerserker de Protocol.bas")
End Sub


Private Sub HandleStartLightTransition()
On Error GoTo ErrHandler
  
    If incomingData.Length < 12 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim endR As Byte
    Dim endG As Byte
    Dim endB As Byte
    Dim duration As Long
    Dim currentServerTick As Long
    Dim fromTick As Long
    
    Call incomingData.ReadByte
    
    endR = incomingData.ReadByte
    endG = incomingData.ReadByte
    endB = incomingData.ReadByte
    
    duration = incomingData.ReadLong
    fromTick = incomingData.ReadLong
    'currentServerTick = incomingData.ReadLong
    
    ' Get the current light
    currentLight = DayLightAnimation.GetColor
    
    Dim CurrentTick As Long
    
    CurrentTick = GetTickCount() ' And &H7FFFFFFF
    
    CurrentTick = CurrentTick + fromTick
    
    
    Debug.Print ""
    
    If fromTick >= duration Then
        Call DayLightAnimation.Configure(DDEXRGBA(255, endR, endG, endB), DDEXRGBA(255, endR, endG, endB), duration, False)
        Call DayLightAnimation.Start
        
    Else
        Call DayLightAnimation.Configure(currentLight, DDEXRGBA(255, endR, endG, endB), duration, False)
        Call DayLightAnimation.StartWithTicks(CurrentTick)
    End If
    

    
        
    Debug.Print ("Current Light:" & currentLight.r & "," & currentLight.g & "," & currentLight.b)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleStartLightTransition de Protocol.bas")
End Sub


Public Sub WriteRequestPacketSaving()
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.RequestPacketSaving)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestPacketSaving de Protocol.bas")
End Sub

Private Sub HandleMensajeDuelo()
    If incomingData.Length < 13 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)
    
    Call buffer.ReadByte
    Dim mode As Byte
    Dim MyTeam(1 To 3) As String
    Dim EnemyTeam(1 To 4) As String
    Dim Drop As Boolean
    Dim Resucitar As Boolean
    Dim Bet As Long
    Dim TeamMate As Boolean

    mode = buffer.ReadByte
    Select Case mode
        Case 0 'vs1
            EnemyTeam(1) = buffer.ReadASCIIString
            
            Bet = buffer.ReadLong
            Drop = buffer.ReadBoolean

            Call AddtoRichTextBox(frmMain.RecTxt(0), EnemyTeam(1) & " te ha desafio a un duelo por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
        Case 1 'vs2
            MyTeam(1) = buffer.ReadASCIIString
            EnemyTeam(1) = buffer.ReadASCIIString
            EnemyTeam(2) = buffer.ReadASCIIString
            
            Bet = buffer.ReadLong
            Drop = buffer.ReadBoolean
            Resucitar = buffer.ReadBoolean
            TeamMate = buffer.ReadBoolean
            
            If TeamMate Then
                Call AddtoRichTextBox(frmMain.RecTxt(0), MyTeam(1) & " te ha invitado a pelear con el en un duelo 2vs2 contra " & EnemyTeam(1) & " y " & EnemyTeam(2) & " por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
            Else
                Call AddtoRichTextBox(frmMain.RecTxt(0), EnemyTeam(1) & " y " & EnemyTeam(2) & " los han desafiado a ti y a " & MyTeam(1) & " a un duelo 2vs2 por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
            End If
        Case 2 'vs3
            MyTeam(1) = buffer.ReadASCIIString
            MyTeam(2) = buffer.ReadASCIIString
            EnemyTeam(1) = buffer.ReadASCIIString
            EnemyTeam(2) = buffer.ReadASCIIString
            EnemyTeam(3) = buffer.ReadASCIIString
            
            Bet = buffer.ReadLong
            Drop = buffer.ReadBoolean
            Resucitar = buffer.ReadBoolean
            TeamMate = buffer.ReadBoolean
            
            If TeamMate Then
                Call AddtoRichTextBox(frmMain.RecTxt(0), MyTeam(1) & " te ha invitado a pelear con el y con " & MyTeam(2) & " en un duelo 3vs3 contra " & EnemyTeam(1) & ", " & EnemyTeam(2) & " y " & EnemyTeam(3) & " por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
            Else
                Call AddtoRichTextBox(frmMain.RecTxt(0), EnemyTeam(1) & ", " & EnemyTeam(2) & " y " & EnemyTeam(3) & " los han desafiado a ti, a " & MyTeam(1) & " y a " & MyTeam(2) & " a un duelo 3vs3 por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
            End If
        Case 3 'vs4
            MyTeam(1) = buffer.ReadASCIIString
            MyTeam(2) = buffer.ReadASCIIString
            MyTeam(3) = buffer.ReadASCIIString
            EnemyTeam(1) = buffer.ReadASCIIString
            EnemyTeam(2) = buffer.ReadASCIIString
            EnemyTeam(3) = buffer.ReadASCIIString
            EnemyTeam(4) = buffer.ReadASCIIString
            
            Bet = buffer.ReadLong
            Drop = buffer.ReadBoolean
            Resucitar = buffer.ReadBoolean
            TeamMate = buffer.ReadBoolean
            
            If TeamMate Then
                Call AddtoRichTextBox(frmMain.RecTxt(0), MyTeam(1) & " te ha invitado a pelear con el, con " & MyTeam(2) & " y con " & MyTeam(3) & " en un duelo 4vs4 contra " & EnemyTeam(1) & ", " & EnemyTeam(2) & ", " & EnemyTeam(3) & " y " & EnemyTeam(4) & " por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
            Else
                Call AddtoRichTextBox(frmMain.RecTxt(0), EnemyTeam(1) & ", " & EnemyTeam(2) & ", " & EnemyTeam(3) & " y " & EnemyTeam(4) & " los han desafiado a ti, a " & MyTeam(1) & ", a " & MyTeam(2) & " y a " & MyTeam(3) & " a un duelo 4vs4 por " & Bet & " monedas de oro", 65, 190, 156, 1, 0)
            End If
    End Select
    If mode = 2 Or mode = 3 Then
        If Drop Then
            Call AddtoRichTextBox(frmMain.RecTxt(0), " con drop, ", 255, 0, 0, 1, 0, 0)
        Else
            Call AddtoRichTextBox(frmMain.RecTxt(0), " sin drop, ", 65, 190, 156, 1, 0, 0)
        End If
        Call AddtoRichTextBox(frmMain.RecTxt(0), IIf(Resucitar, "y est?ermitido resucitar.", "y no est?ermitido resucitar."), 65, 190, 156, 1, 0, 0)
    Else
        If Drop Then
            Call AddtoRichTextBox(frmMain.RecTxt(0), " con drop.", 255, 0, 0, 1, 0, 0)
        Else
            Call AddtoRichTextBox(frmMain.RecTxt(0), " sin drop.", 65, 190, 156, 1, 0, 0)
        End If
    End If
    Call AddtoRichTextBox(frmMain.RecTxt(0), "Escribe /AceptarDuelo para aceptar el duelo o /RechazarDuelo para rechazar el duelo.", 65, 190, 156, 1, 0)

    Call incomingData.CopyBuffer(buffer)

ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing
    
    If Error <> 0 Then _
        Err.Raise Error
End Sub

Public Sub WriteCancelarDuelo()
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.CancelarElDuelo)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCancelarDuelo de Protocol.bas")
End Sub

Public Sub WriteRetar(ByVal vs As Byte, ByVal Oro As Long, ByVal Drop As Boolean, ByVal Nick1 As String, _
                        Optional ByVal Nick2 As String, Optional ByVal Nick3 As String, _
                        Optional ByVal Resucitar As Boolean, Optional ByVal Nick4 As String, _
                        Optional ByVal Nick5 As String, Optional ByVal Nick6 As String, Optional ByVal Nick7 As String)
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Retar)
    Call outgoingData.WriteByte(vs)
    Call outgoingData.WriteLong(Oro)
    Call outgoingData.WriteBoolean(Drop)
    Call outgoingData.WriteASCIIString(Nick1)
    If Not vs = 1 Then
        Call outgoingData.WriteASCIIString(Nick2)
        Call outgoingData.WriteASCIIString(Nick3)
        Call outgoingData.WriteBoolean(Resucitar)
        If Not vs = 2 Then
            Call outgoingData.WriteASCIIString(Nick4)
            Call outgoingData.WriteASCIIString(Nick5)
            If Not vs = 3 Then
                Call outgoingData.WriteASCIIString(Nick6)
                Call outgoingData.WriteASCIIString(Nick7)
            End If
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRetar de Protocol.bas")
End Sub

Public Sub WriteDuelos()
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.Duelos)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDuelos de Protocol.bas")
End Sub

Public Sub WriteAceptarDuelo()
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.AceptarDuelo)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAceptarDuelo de Protocol.bas")
End Sub

Public Sub WriteRechazarDuelo()
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RechazarDuelo)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRechazarDuelo de Protocol.bas")
End Sub

Public Sub HandleRetar()
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    frmDuelos.Show , frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleRetar de Protocol.bas")
End Sub

Public Sub WriteDueloPublico()
'---------------------------------------------------------------------------------------
' Module    : Protocol
' Author    : Anagrama
' Date      : 20/08/2016
' Purpose   : Ingresa a la lista de duelos publicos.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.DueloPublico)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteDueloPublico de Protocol.bas")
End Sub

Private Sub HandleOkDueloPublico()
'---------------------------------------------------------------------------------------
' Module    : Protocol
' Author    : Anagrama
' Date      : 20/08/2016
' Purpose   : Abre la ventana de espera del duelo.
'---------------------------------------------------------------------------------------
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte

    If frmEsperandoDuelo.Visible = False Then
        frmEsperandoDuelo.Show vbModeless, frmMain
    Else
        Unload frmEsperandoDuelo
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleOkDueloPublico de Protocol.bas")
End Sub

Public Sub WriteCancelarEspera()
'---------------------------------------------------------------------------------------
' Module    : Protocol
' Author    : Anagrama
' Date      : 20/08/2016
' Purpose   : Cancela la espera de duelo.
'---------------------------------------------------------------------------------------
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CancelarEspera)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCancelarEspera de Protocol.bas")
End Sub


Private Sub HandleAccBankChangeSlot()
'***************************************************
'Author: Anagrama
'Creation Date: 21/08/2016
'Actualiza el slot de la boveda de cuenta.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 7 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    ' Remove packet
    Call incomingData.ReadByte
    
    Dim slot As Byte
    slot = incomingData.ReadByte()
    
    Dim ObjIndex As Integer
    ObjIndex = incomingData.ReadInteger()
    
    Dim Amount As Integer
    Amount = incomingData.ReadInteger()
    
    Dim canUse As Boolean
    canUse = incomingData.ReadBoolean()
    
    If slot = 0 Then
        ReDim AccBankInventory(1 To MAX_BANCOINVENTORY_SLOTS) As Inventory
    Else
        Dim sMain As String
        sMain = "OBJ" & CStr(ObjIndex)
        
        With AccBankInventory(slot)
            .ObjIndex = ObjIndex
            .Name = clsObjs.GetValue(sMain, "Name")
            .Amount = Amount
            .grhIndex = CInt(Val(clsObjs.GetValue(sMain, "GrhIndex")))
            .OBJType = CInt(Val(clsObjs.GetValue(sMain, "OBJType")))
            .MaxHit = CInt(Val(clsObjs.GetValue(sMain, "MaxHit")))
            .MinHit = CInt(Val(clsObjs.GetValue(sMain, "MinHit")))
            .MaxDef = CInt(Val(clsObjs.GetValue(sMain, "MaxDef")))
            .MinDef = CInt(Val(clsObjs.GetValue(sMain, "MinDef")))
            .Valor = CSng(Val(clsObjs.GetValue(sMain, "Valor")))
            .canUse = canUse
            
            If Comerciando Then
                Call AccBank(0).SetItem(slot, .ObjIndex, .Amount, _
                    .Equipped, .grhIndex, .OBJType, .MaxHit, _
                    .MinHit, .MaxDef, .MinDef, .Valor, .Name, 0, .canUse)
                Call AccBank(0).RaiseUpdateSlotInfoEvent(0)
            End If
        End With
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccBankChangeSlot de Protocol.bas")
End Sub

Private Sub HandleAccBankInit()
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Inicia la transaccion con la boveda de cuenta
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim AccBankGold As Long
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    Set AccBank(0) = New clsGraphicalInventory
    Set AccBank(1) = New clsGraphicalInventory
    
    AccBankGold = incomingData.ReadLong
    Call AccBank(0).Initialize(Mod_SimpleRender.simpleRenderFactory, frmBancoAcc.PicBancoInv, MAX_BANCOINVENTORY_SLOTS, , , , , , , , , True, _
                                eMoveType.target, AccBank(1))

    Call AccBank(1).Initialize(Mod_SimpleRender.simpleRenderFactory, frmBancoAcc.PicInv, Inventario.MaxObjs, , , , , , , , , True, _
                                eMoveType.Inventory, AccBank(0))
    
    For I = 1 To Inventario.MaxObjs
        With Inventario
            Call AccBank(1).SetItem(I, .ObjIndex(I), _
                .Amount(I), .Equipped(I), .grhIndex(I), _
                .OBJType(I), .MaxHit(I), .MinHit(I), .MaxDef(I), .MinDef(I), _
                .Valor(I), .ItemName(I), 0, .canUse(I))
        End With
    Next I
    
    For I = 1 To MAX_BANCOINVENTORY_SLOTS
        With AccBankInventory(I)
            Call AccBank(0).SetItem(I, .ObjIndex, _
                .Amount, .Equipped, .grhIndex, _
                .OBJType, .MaxHit, .MinHit, .MaxDef, .MinDef, _
                .Valor, .Name, 0, .canUse)
        End With
    Next I
    
    'Set state and show form
    Comerciando = True
    
    frmBancoAcc.lblUserGld.Caption = AccBankGold
    
    frmBancoAcc.Show , frmMain
    If frmBancoAccPass.Visible = True Then Unload frmBancoAccPass
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccBankInit de Protocol.bas")
End Sub

Public Sub WriteAccBankExtractGold(ByVal Amount As Long)
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Solicita extraer Amount cantidad de oro de la boveda de cuenta
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.AccBankExtractGold)
        
        Call .WriteLong(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankExtractGold de Protocol.bas")
End Sub


Public Sub WriteAccBankDepositGold(ByVal Amount As Long)
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Solicita depositar Amount cantidad de oro de la boveda de cuenta
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.AccBankDepositGold)
        
        Call .WriteLong(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankDepositGold de Protocol.bas")
End Sub

Public Sub WriteAccBankExtractItem(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Solicita extraer uno o mas items de la boveda de cuenta
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.AccBankExtractItem)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankExtractItem de Protocol.bas")
End Sub

Public Sub WriteAccBankDeposit(ByVal slot As Byte, ByVal Amount As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Solicita depositar uno o mas items de la boveda de cuenta
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.AccBankDepositItem)
        
        Call .WriteByte(slot)
        Call .WriteInteger(Amount)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankDeposit de Protocol.bas")
End Sub

Private Sub HandleAccBankUpdateGold()
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Actualiza el oro de la boveda de cuenta
'***************************************************
    'Check packet is complete
On Error GoTo ErrHandler
  
    If incomingData.Length < 5 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    frmBancoAcc.lblUserGld.Caption = incomingData.ReadLong
    If frmBancoAcc.Visible = False Then
        Unload frmBancoAcc
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccBankUpdateGold de Protocol.bas")
End Sub

Public Sub WriteAccBankStart(ByVal Password As String)
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Solicita abrir la boveda de cuenta y envia la contraseña
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.AccBankStart)
    Call outgoingData.WriteASCIIString(Password)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankStart de Protocol.bas")
End Sub

Public Sub WriteAccBankEnd()
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Envia la terminacion la transaccion con la boveda de cuenta
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.AccBankEnd)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankEnd de Protocol.bas")
End Sub

Private Sub HandleAccBankEnd()
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Termina la transaccion con la boveda de cuenta
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    Set AccBank(0) = Nothing
    Set AccBank(1) = Nothing
    
    Unload frmBancoAcc
    Unload frmBancoAccPass
    Unload frmBancoAccChangePass
    Comerciando = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccBankEnd de Protocol.bas")
End Sub

Public Sub WriteAccBankChangePass(ByVal Token As String, ByVal Password As String)
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Cambia la contraseña de la boveda
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.AccBankChangePass)
    Call outgoingData.WriteASCIIString(Token)
    Call outgoingData.WriteASCIIString(Password)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAccBankChangePass de Protocol.bas")
End Sub

Private Sub HandleAccBankRequestPass()
'***************************************************
'Author: Anagrama
'Last Modification: 21/08/06
'Solicita la contraseña de la boveda
'***************************************************
    'Remove packet ID
On Error GoTo ErrHandler
  
    Call incomingData.ReadByte
    
    frmBancoAccPass.Show , frmMain
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleAccBankRequestPass de Protocol.bas")
End Sub

Public Sub WriteChangeMapInfoNoInmo(ByVal NoInmo As Boolean)
'***************************************************
'Author: Anagrama
'Last Modification: 09/09/2016
'Envia un cambio a la posibilidad de usar inmovilizar en el mapa.
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoNoInmo)
        
        Call .WriteBoolean(NoInmo)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoNoInmo de Protocol.bas")
End Sub

Public Sub WriteChangeMapInfoMismoBando(ByVal MismoBando As Boolean)
'***************************************************
'Author: Anagrama
'Last Modification: 09/09/2016
'Envia un cambio a la posibilidad de que ciudadanos no ataquen armadas y criminales no ataquen caos en el mapa.
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.ChangeMapInfoMismoBando)
        
        Call .WriteBoolean(MismoBando)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeMapInfoMismoBando de Protocol.bas")
End Sub

Public Sub WriteFriendMessage(ByVal MessageType As Byte, ByVal FriendName As String, ByVal NameType As Byte, ByVal FriendIndex As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Envia el mensaje para el manejo de los amigos.
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.FriendMessage)
        Call .WriteByte(MessageType)
        
        If MessageType = 0 Then
            Call .WriteASCIIString(FriendName)
            Call .WriteByte(NameType)
        Else
            Call .WriteByte(FriendIndex)
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteFriendMessage de Protocol.bas")
End Sub

Public Sub WriteFriendChat(ByVal chat As String, ByVal FriendAmount As Byte, ByRef FriendIndex() As Integer, ByRef FriendRoom() As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Envia un mensaje a los amigos de la sala.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With outgoingData
        Call .WriteByte(ClientPacketID.FriendChat)
        Call .WriteByte(FriendAmount)
        Call .WriteASCIIString(chat)
        
        For I = 1 To FriendAmount
            Call .WriteInteger(FriendIndex(I))
            Call .WriteByte(FriendRoom(I))
        Next I
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteFriendChat de Protocol.bas")
End Sub

Private Sub HandleSendFriendChat()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Recibe un mensaje de chat de amigos
'PD: Yo no tengo amigos :(
'***************************************************
On Error GoTo ErrHandler
  

    Dim Room As Byte
    Dim FriendIndex As Integer
    Dim chat As String
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
    'Remove packet ID
    Call buffer.ReadByte
    
    Room = buffer.ReadByte
    FriendIndex = buffer.ReadInteger
    chat = buffer.ReadASCIIString
    
    Call incomingData.CopyBuffer(buffer)
    
    If Room > UBound(ChatRoom) Then
        Call WriteWrongChat(FriendIndex)
        Exit Sub
    End If
    
    If ChatRoom(Room).UsedRoom = False Then
        Call WriteWrongChat(FriendIndex)
        Exit Sub
    End If
    
    Call ChatRoom(Room).AddChat(FriendIndex, chat)
    
    If frmAmigos.Visible = False Then
        If ChatRoom(Room).ActiveRoom = False Then
            If AmigosNuevoMensaje = 0 Then frmMain.ToggleBotonGrupo
            AmigosNuevoMensaje = 1
        End If
    End If
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSendFriendChat de Protocol.bas")
End Sub

Private Sub HandleFriendRetires()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'El amigo se retira de la sala
'***************************************************
On Error GoTo ErrHandler
  
    
    'Check if the packet is complete
    If incomingData.Length < 4 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim Room As Byte
    Dim FriendIndex As Integer
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    FriendIndex = incomingData.ReadInteger
    Room = incomingData.ReadByte
    
    If Room > UBound(ChatRoom) Then
        Exit Sub
    End If
    
    If Room > 0 Then
        If ChatRoom(Room).UsedRoom = False Then
            Exit Sub
        End If
        
        Call ChatRoom(Room).FriendRetires(FriendIndex)
    Else
        Call FriendLeavesChat(FriendIndex)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleFriendRetires de Protocol.bas")
End Sub

Public Sub WriteAddToRoom(ByVal Room As Byte, ByVal NewFriendIndex As Byte, ByVal FriendAmount As Byte, _
                            ByRef FriendIndex() As Integer, ByRef FriendRoom() As Byte, ByRef FriendName() As String)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Agrega a un usuario a la sala y le envia toda la informacion necesaria.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With outgoingData
        Call .WriteByte(ClientPacketID.AddToRoom)
        Call .WriteByte(Room)
        Call .WriteByte(NewFriendIndex)
        Call .WriteByte(FriendAmount)
        
        If FriendAmount > 0 Then
            For I = 1 To FriendAmount
                Call .WriteInteger(FriendIndex(I))
                Call .WriteByte(FriendRoom(I))
                Call .WriteASCIIString(FriendName(I))
            Next I
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteAddToRoom de Protocol.bas")
End Sub

Private Sub HandleSendRoom()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Ingresa a una nueva sala y la crea.
'***************************************************
On Error GoTo ErrHandler
  
    Dim Room As Byte
    Dim OwnerRoom As Byte
    Dim OwnerIndex As Integer
    Dim OwnerName As String
    Dim FriendAmount As Byte
    Dim FriendIndex() As Integer
    Dim FriendRoom() As Byte
    Dim FriendName() As String
    Dim RepeatedRoom As Boolean
    Dim I As Byte
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    OwnerIndex = buffer.ReadInteger
    OwnerRoom = buffer.ReadByte
    OwnerName = buffer.ReadASCIIString
    FriendAmount = buffer.ReadByte
    
    If FriendAmount > 0 Then
        ReDim FriendIndex(1 To FriendAmount) As Integer
        ReDim FriendRoom(1 To FriendAmount) As Byte
        ReDim FriendName(1 To FriendAmount) As String
        
        For I = 1 To FriendAmount
            FriendIndex(I) = buffer.ReadInteger
            FriendRoom(I) = buffer.ReadByte
            FriendName(I) = buffer.ReadASCIIString
            If FriendIndex(I) = UserIndex Then RepeatedRoom = True
        Next I
    Else
        Room = SingleChatIndex(OwnerName)
        
        If Room > 0 Then
            Call incomingData.CopyBuffer(buffer)
            Exit Sub
        End If
    End If
    
    Call incomingData.CopyBuffer(buffer)
    
    If RepeatedRoom = True Then Exit Sub
    
    Room = NewChatRoom
    
    If Room > 0 Then
        Set ChatRoom(Room) = New clsChatRoom
        Call ChatRoom(Room).Initialize(OwnerIndex, OwnerRoom, OwnerName, FriendAmount, FriendIndex, FriendRoom, FriendName)
        Call frmAmigos.LoadChatList
        FriendAmount = FriendAmount + 1
        If FriendAmount > 1 Then
            ReDim Preserve FriendIndex(1 To FriendAmount) As Integer
            ReDim Preserve FriendRoom(1 To FriendAmount) As Byte
        Else
            ReDim FriendIndex(1 To FriendAmount) As Integer
            ReDim FriendRoom(1 To FriendAmount) As Byte
        End If
        FriendIndex(FriendAmount) = OwnerIndex
        FriendRoom(FriendAmount) = OwnerRoom
        Call WriteSendOwnRoom(Room, FriendAmount, FriendIndex, FriendRoom)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSendRoom de Protocol.bas")
End Sub

Public Sub WriteSendOwnRoom(ByVal Room As Byte, ByVal FriendAmount As Byte, ByRef FriendIndex() As Integer, ByRef FriendRoom() As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Envia la sala relativa a las salas de los demas participantes.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With outgoingData
        Call .WriteByte(ClientPacketID.SendOwnRoom)
        Call .WriteByte(Room)
        Call .WriteByte(FriendAmount)
        
        If FriendAmount > 0 Then
            For I = 1 To FriendAmount
                Call .WriteInteger(FriendIndex(I))
                Call .WriteByte(FriendRoom(I))
            Next I
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSendOwnRoom de Protocol.bas")
End Sub

Private Sub HandleFriendEnters()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Un usuario ingresa a la sala de chat.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 6 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim Room As Byte
    Dim FriendIndex As Integer
    Dim FriendRoom As Byte
    Dim FriendName As String

    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
    
    'Remove packet ID
    Call buffer.ReadByte
    
    Room = buffer.ReadByte
    FriendIndex = buffer.ReadInteger
    FriendRoom = buffer.ReadByte
    FriendName = buffer.ReadASCIIString
    
    Call incomingData.CopyBuffer(buffer)
    
    If Room > UBound(ChatRoom) Then
        Call WriteWrongChat(FriendIndex)
        Exit Sub
    End If
    
    If ChatRoom(Room).UsedRoom = False Then
        Call WriteWrongChat(FriendIndex)
        Exit Sub
    End If
    
    If ChatRoom(Room).FriendAmount > RoomMaxFriends Then Exit Sub
    
    Call ChatRoom(Room).AddFriend(FriendIndex, FriendRoom, FriendName)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleFriendEnters de Protocol.bas")
End Sub

Private Sub HandleSendFriend()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Recibe el amigo para agregar a la lista.
'***************************************************
On Error GoTo ErrHandler
  
Dim buffer As New clsByteQueue
 
'Copia el buffer.
Call buffer.CopyBuffer(incomingData)
  
  
    Dim FriendIndex As Byte
    Dim FriendName As String
    Dim FriendState As Byte
    
    'Remove packet ID
    Call buffer.ReadByte
    
    FriendIndex = buffer.ReadByte
    FriendName = buffer.ReadASCIIString
    FriendState = buffer.ReadByte
    
    Call incomingData.CopyBuffer(buffer)
    
    If FriendIndex > 0 Then
        Call AgregarAmigo(FriendIndex, FriendName, FriendState)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSendFriend de Protocol.bas")
End Sub

Private Sub HandleSendPetList()
'***************************************************
'Author: Nightw
'Last Modification: 18/09/2016
'Receive the list of pets tammed by the user
'***************************************************
     If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
        
    Dim I As Integer
        
    'Remove packet ID
    Call incomingData.ReadByte
    
    HasPets = False

    For I = 1 To 3
        PetList(I) = incomingData.ReadInteger
        Debug.Print (PetList(I))
        If PetList(I) > 0 Then
            HasPets = True
        End If
        
    Next I
    
    If Not HasPets Then
        PetSelectedIndex = 0
    End If
    
    If frmMascotas.Visible Then
        Call frmMascotas.LoadPetInformation
    Else
        Unload frmMascotas
    End If
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSendFriend de Protocol.bas")
End Sub

Private Sub HandleSetOnlineFriend()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Setea si el amigo esta online u offline.
'***************************************************
On Error GoTo ErrHandler
  
    Dim FriendIndex As Byte
    Dim Online As Boolean
    
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    'Remove packet ID
    Call incomingData.ReadByte
    
    FriendIndex = incomingData.ReadByte
    Online = incomingData.ReadBoolean

    If FriendIndex > 0 And FriendIndex <= UBound(Amigos) Then
        Call SetOnlineStateFriend(FriendIndex, Online)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleSetOnlineFriend de Protocol.bas")
End Sub

Public Sub WriteLeaveChat(ByVal Room As Byte, ByVal FriendAmount As Byte, ByRef FriendIndex() As Integer, ByRef FriendRoom() As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Envia la sala relativa a las salas de los demas participantes.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With outgoingData
        Call .WriteByte(ClientPacketID.LeaveChat)
        Call .WriteByte(Room)
        Call .WriteByte(FriendAmount)
        
        If FriendAmount > 0 Then
            For I = 1 To FriendAmount
                Call .WriteInteger(FriendIndex(I))
                Call .WriteByte(FriendRoom(I))
            Next I
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteLeaveChat de Protocol.bas")
End Sub

Public Sub WriteWrongChat(ByVal FriendIndex As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'El mensaje fue enviado a un usuario anterior, asi que hay que avisarle que esta mal.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With outgoingData
        Call .WriteByte(ClientPacketID.WrongChat)
        Call .WriteInteger(FriendIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteWrongChat de Protocol.bas")
End Sub

Private Sub HandleRemoveFriend()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Remueve al amigo de la lista.
'***************************************************
On Error GoTo ErrHandler
  
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
    Dim FriendIndex As Byte
    Dim FriendState As Byte
    
    'Remove packet ID
    Call incomingData.ReadByte
    
    FriendIndex = incomingData.ReadByte
    FriendState = incomingData.ReadByte
    
    If FriendIndex > 0 Then
        Call RemoverAmigo(FriendIndex, FriendState)
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleRemoveFriend de Protocol.bas")
End Sub

Public Sub WriteChangeProfileName(ByVal Name As String)
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Envia un nuevo nombre de perfil.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With outgoingData
        Call .WriteByte(ClientPacketID.ChangeProfileName)
        Call .WriteASCIIString(Name)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteChangeProfileName de Protocol.bas")
End Sub

Private Sub HandleUpdateProfileName()
'***************************************************
'Author: Anagrama
'Last Modification: 18/09/2016
'Recibe el nombre de perfil de un amigo o el suyo.
'***************************************************
On Error GoTo ErrHandler
  
    Dim FriendIndex As Byte
    Dim Name As String
    Dim MyFriendIndex As Byte
    Dim FriendUserIndex As Integer
    
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
  
    'Remove packet ID
    Call buffer.ReadByte
    
    FriendIndex = buffer.ReadByte
    Name = buffer.ReadASCIIString
    FriendUserIndex = buffer.ReadInteger
    
    Call incomingData.CopyBuffer(buffer)
    
    If FriendIndex = 0 Then 'Es mi nombre de perfil
        ProfileName = Name
        
        If frmAmigosPerfil.Visible = True Then
            Unload frmAmigosPerfil
            Call frmAmigos.Show(, frmMain)
        End If
        
        frmAmigos.lblProfile = ProfileName
    Else
        MyFriendIndex = GetFriendSlot(FriendIndex)
        
        If MyFriendIndex > 0 Then
            Amigos(MyFriendIndex).FriendName = Name
            Call UpdateFriendProfile(MyFriendIndex, Name, FriendUserIndex)
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateProfileName de Protocol.bas")
End Sub

Public Sub WriteSpawnBoss(ByVal BossID As String)
'***************************************************
'Author: Anagrama
'Last Modification: 09/12/2016
'Envia el número del boss a invocar.
'***************************************************
On Error GoTo ErrHandler
  
    If Val(BossID) < 1 Or Val(BossID) > 255 Then Exit Sub
    
    With outgoingData
        Call .WriteByte(ClientPacketID.GMCommands)
        Call .WriteByte(eGMCommands.SpawnBoss)
        Call .WriteByte(Val(BossID))
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSpawnBoss de Protocol.bas")
End Sub

Public Sub WriteCraftItem(ByVal Station As Byte, ByVal StationRecipeIndex As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 07/04/2017
'Envía la estación y la receta a construir.
'***************************************************
On Error GoTo ErrHandler
  
    With outgoingData
        Call .WriteByte(ClientPacketID.CraftItem)
        Call .WriteByte(Station)
        Call .WriteInteger(StationRecipeIndex)
    End With
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteCraftItem de Protocol.bas")
End Sub

Private Sub HandleBlacksmithUpgrades()
'***************************************************
'Author: Anagrama
'Last Modification: 07/04/2017
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)

    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim Count As Integer
    Dim MatCount As Integer
    Dim I As Long
    Dim J As Long
    Dim k As Long
    
    Count = buffer.ReadInteger()
    
    ReDim UpgradeHerrero(Count) As tItemsConstruibles
    
    For I = 1 To Count
        With UpgradeHerrero(I)
            .StationRecipeIndex = buffer.ReadInteger()
            .ObjIndex = buffer.ReadInteger()
            .grhIndex = clsObjs.GetValue("OBJ" & .ObjIndex, "GrhIndex")
            .Name = clsObjs.GetValue("OBJ" & .ObjIndex, "Name")
            MatCount = buffer.ReadInteger()
            ReDim .CraftItem(1 To MatCount)
            For k = 1 To MatCount
                .CraftItem(k).ObjIndex = buffer.ReadInteger()
                .CraftItem(k).Amount = buffer.ReadInteger()
            Next k
        End With
    Next I
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
    Exit Sub
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub


Private Sub HandleCarpenterUpgrades()
'***************************************************
'Author: Anagrama
'Last Modification: 07/04/2017
'
'***************************************************
    If incomingData.Length < 3 Then
        Err.Raise incomingData.NotEnoughDataErrCode
        Exit Sub
    End If
    
On Error GoTo ErrHandler
    'This packet contains strings, make a copy of the data to prevent losses if it's not complete yet...
    Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
    Call buffer.CopyBuffer(incomingData)

    
    'Remove packet ID
    Call buffer.ReadByte
    
    Dim Count As Integer
    Dim MatCount As Integer
    Dim I As Long
    Dim J As Long
    Dim k As Long
    
    Count = buffer.ReadInteger()
    
    ReDim UpgradeCarpintero(Count) As tItemsConstruibles
    
    For I = 1 To Count
        With UpgradeCarpintero(I)
            .StationRecipeIndex = buffer.ReadInteger()
            .ObjIndex = buffer.ReadInteger()
            .grhIndex = clsObjs.GetValue("OBJ" & .ObjIndex, "GrhIndex")
            .Name = clsObjs.GetValue("OBJ" & .ObjIndex, "Name")
            MatCount = buffer.ReadInteger()
            ReDim .CraftItem(1 To MatCount)
            For k = 1 To MatCount
                .CraftItem(k).ObjIndex = buffer.ReadInteger()
                .CraftItem(k).Amount = buffer.ReadInteger()
            Next k
        End With
    Next I
    
    'If we got here then packet is complete, copy data back to original queue
    Call incomingData.CopyBuffer(buffer)
    
    Exit Sub
    
ErrHandler:
    Dim Error As Long
    Error = Err.Number
On Error GoTo 0
    
    'Destroy auxiliar buffer
    Set buffer = Nothing

    If Error <> 0 Then _
        Err.Raise Error
End Sub

Public Sub WriteSelectPet(ByVal petIndex As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 12/08/2017
'Envía la mascota a seleccionar.
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.SelectPet)
    Call outgoingData.WriteByte(petIndex)
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteSelectPet de Protocol.bas")
End Sub


Public Sub WriteRequestPetSelection()
'***************************************************
'Author: Anagrama
'Last Modification: 12/08/2017
'Solicita el formulario de selección de mascotas.
'***************************************************
On Error GoTo ErrHandler
  
    Call outgoingData.WriteByte(ClientPacketID.RequestPetSelection)
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteRequestPetSelection de Protocol.bas")
End Sub

Private Sub HandleSendPetSelection()
'***************************************************
'Author: Anagrama
'Last Modification: 12/08/2017
'Recibe la mascota seleccionada y abre el formulario.
'***************************************************
On Error GoTo ErrHandler
  
    Dim FriendIndex As Byte
    Dim Name As String
    Dim MyFriendIndex As Byte
    Dim FriendUserIndex As Integer
    
    Dim buffer As New clsByteQueue
 
    'Copia el buffer.
    Call buffer.CopyBuffer(incomingData)
  
    'Remove packet ID
    Call buffer.ReadByte
    
    FriendIndex = buffer.ReadByte
    Name = buffer.ReadASCIIString
    FriendUserIndex = buffer.ReadInteger
    
    Call incomingData.CopyBuffer(buffer)
    
    If FriendIndex = 0 Then 'Es mi nombre de perfil
        ProfileName = Name
        
        If frmAmigosPerfil.Visible = True Then
            Unload frmAmigosPerfil
            Call frmAmigos.Show(, frmMain)
        End If
        
        frmAmigos.lblProfile = ProfileName
    Else
        MyFriendIndex = GetFriendSlot(FriendIndex)
        
        If MyFriendIndex > 0 Then
            Amigos(MyFriendIndex).FriendName = Name
            Call UpdateFriendProfile(MyFriendIndex, Name, FriendUserIndex)
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleUpdateProfileName de Protocol.bas")
End Sub
Public Sub InitProtocol()
    LAST_CLIENT_PACKET_ID = ClientPacketID.LastClientPacketId - 1
End Sub
