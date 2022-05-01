Attribute VB_Name = "Guilds"
Public Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Public Const GP_EDIT_GUILD_DESC As String = "EDIT_GUILD_DESC"
Public Const GP_RIGHT_HAND_ASSIGN As String = "RIGHT_HAND_ASSIGN"
Public Const GP_ROLE_ASSIGN As String = "ROLE_ASSIGN"
Public Const GP_ROLE_CREATE_DELETE As String = "ROLE_CREATE_DELETE"
Public Const GP_ROLE_MODIFY As String = "ROLE_MODIFY"
Public Const GP_BANK_DEPOSIT_ITEM As String = "BANK_DEPOSIT_ITEM"
Public Const GP_BANK_WITHDRAW_ITEM As String = "BANK_WITHDRAW_ITEM"
Public Const GP_BANK_DEPOSIT_GOLD As String = "BANK_DEPOSIT_GOLD"
Public Const GP_BANK_WITHDRAW_GOLD As String = "BANK_WITHDRAW_GOLD"
Public Const GP_MEMBER_ACCEPT As String = "MEMBER_ACCEPT"
Public Const GP_MEMBER_KICK As String = "MEMBER_KICK"

Public Const ID_ROLE_LEADER As Integer = 1
Public Const ID_ROLE_RIGHTHAND As Integer = 2

Public Enum eRoleAction
    Assign = 1
    Create
    Delete
End Enum

Public Type tGuildUserMember
    UserName    As String
    UserId      As Long
    RoleId      As Integer
    IsOnline    As Boolean
    IsRightHand As Boolean
End Type

Public Type tQuestObj
    ObjIndex As Integer
    Name As String
    QuestQty As Long
    CurrentQty As Long
    NpcIndex As Integer
End Type

Public Type tQuestNpc
    NpcIndex As Integer
    Name As String
    QuestQty As Integer
    CurrentQty As Integer
    Desc As String
End Type

Public Type tQuestFrags
    Army As Integer
    Ciuda As Integer
    Legion As Integer
    Criminal As Integer
    Neutral As Integer
End Type

Public Type tQuestReward
    Gold As Long
    Exp As Long
    ObjQty As Integer
    Objs() As tQuestObj
End Type

Public Type tQuestStage
    StageIsCompleted As Boolean
    ObjsCollectQuantity As Integer
    ObjsCollect() As tQuestObj
    
    NpcsKillsQuantity As Integer
    NpcKill() As tQuestNpc

    Rewards As tQuestReward
    QuestFrags As tQuestFrags
    CurrentFrags As tQuestFrags
    
    StageNumber As Integer
    TalkNpc As Integer
    
End Type

Public Type tQuest
    Id          As Integer
    Title       As String
    Number      As Integer
    Description As String
    StagesQty As Byte
    CurrentStage As tQuestStage
    StartedDate As Date
    Time As Integer
End Type

Public Type tGuildRolePermission
    PermissionId    As Integer
    Key             As String
    
End Type
Public Type tGuildRole
    RoleName    As String
    RoleId      As String
    IsDeleteable As Boolean
    PermissionsQty As Integer
    Permissions() As tGuildRolePermission
End Type

Public Type tGuildBank
    Box As Integer
    Slot As Integer
    IdObject As Long
    Amount As Integer
    CanUse As Boolean
End Type

Public Enum eQuestUserAlign
    Ciuda = 1
    Crimi
    Army
    Legion
End Enum

Public Enum eQuestRequirement
    NpcKill = 1
    ObjCollect
    UserKill
End Enum

Public Enum eGuildAlignment
    IsNeutral = 1
    IsReal
    IsEvil
End Enum

Public Type GuildQuestReq
    Id As Integer
    Title As String
    Obtained As Boolean
End Type

Public Type GuildReqUpgradeType
    Name As String
    Description As String
    IconGraph As Integer
    GoldCost As Long
    ContributionCost As Long
    UpgradeRequired() As Integer
    QuestRequired() As GuildQuestReq
End Type

Public Type GuildUpgradeGroupConfig
    UpgradeQty As Integer
    Upgrades() As Integer
End Type

Public GuildUpgradesGroup() As GuildUpgradeGroupConfig
Public GuildUpgrades() As GuildReqUpgradeType

Public Type GuildUpgradeType
    IdUpgrade As Integer
    UpgradeLevel As Integer
    UpgradeDate As Date
    UpgradeBy As Long
    IsEnabled As Boolean
End Type

Public Enum eChangeGuildInfo
    MaxMembersQtyChange = 1
    MaxRolesQtyChange
    MaxSlotsBankQtyChange
    MaxBoxesBankQtyChange
    MaxContributionChange
    EnableBank
End Enum

Public Type tGuildInfo

    Name                        As String
    Alignment                   As eGuildAlignment
    IdLeader                    As Long
    IdRightHand                 As Long
    MemberCount                 As Integer
    MaxMemberQty                As Integer
    ContributionAvailable       As Long
    MaxContributionAvailable    As Long
    ContributionEarned          As Long
    CreationTime                As Date
    Description                 As String
    IdGuild                     As Long
    Status                      As Integer
    BankGold                    As Long
    IdRolOwn                    As Integer
    MaxSlotBank                 As Integer
    MaxBoxesBank                As Integer
    MaxRoles                    As Integer
    CurrentQuest            As tQuest
    IsFullFormOpen          As Boolean
    BankAvalaible           As Boolean
    
    Members()               As tGuildUserMember
    Roles()                 As tGuildRole
    Quests()                As tQuest
    Bank()                  As tGuildBank
    Upgrades()              As GuildUpgradeType
End Type

Public GuildCreation As tGuildInfo

Public Enum eExchangeType
    IsGold = 1
    IsObject
End Enum

Public Enum eExchangeAction
    Withdraw = 1
    Deposit
End Enum

Public Enum eChangeMember
    OnlineChange = 1
    RoleChange
    GoldGBChange
End Enum

Public Enum eMemberAction
    AcceptInvitation = 1
    KickMember
    SendInvitation
    LeaveGuild
End Enum

Public Type tGuildTempInvitacion
    UserNameRequest     As String
    UserIndexRequest    As Integer
    GuildName           As String
    GuildId         As Long
End Type

Private TempInvitation As tGuildTempInvitacion

Public Sub KickGuildMember(ByVal MemberName As String)
    Dim Resp As Byte
    Dim KickedId As Long
    Dim I As Integer
    Dim Messege As String, Title As String
    Dim ActionToSend As eMemberAction
    Dim IsRightHand As Boolean
    
    KickedId = 0
    
    If MemberName = UserName Then
        ActionToSend = LeaveGuild
        Title = "Salir de Clan"
        Messege = "¿Estas seguro que quieres salir del clan?"
    Else
        ActionToSend = KickMember
        Title = "Expulsion de Clan"
        Messege = "¿Esta seguro que desea expulsar a " & MemberName & " del clan?"
    End If
    
    For I = 1 To UserGuild.MemberCount
        If UserGuild.Members(I).UserName = MemberName Then
            KickedId = UserGuild.Members(I).UserId
            IsRightHand = UserGuild.Members(I).RoleId = ID_ROLE_RIGHTHAND
        End If
    Next I
    
    If KickedId = 0 Then Exit Sub
    
    Resp = MsgBox(Messege, vbYesNo, Title)

    If Resp = vbYes Then
        Call WriteGuildMember(UserGuild.IdGuild, KickedId, ActionToSend)
    End If
    
    Exit Sub
End Sub

Public Function HasPermission(ByVal CheckKey As String) As Boolean

    Dim I As Integer, J As Integer
    
    HasPermission = False
    For I = 1 To UBound(UserGuild.Roles)
        If (UserGuild.Roles(I).RoleId = UserGuild.IdRolOwn) Then
            For J = 1 To UserGuild.Roles(I).PermissionsQty
                    If UserGuild.Roles(I).Permissions(J).Key = CheckKey Then
                        HasPermission = True
                        Exit For
                    End If
            Next J
            Exit For
        End If
    Next I
    
    Exit Function
End Function

Public Sub UpdateFormInfo()

    If frmGuildMain.Visible Then
        Call frmGuildMain.DisableOptions
    End If
    
    If frmGuildEditRoles.Visible Or frmGuildRolesList.Visible Then
        Call frmGuildRolesList.CleanUCs
        Call frmGuildRolesList.DrawRoles
    End If
    
    If frmGuildBank.Visible Then
        Call frmGuildBank.EnableButtons
    End If
    
    If frmGuildMembers.Visible Then
        Call frmGuildMembers.CleanUCs
        Call frmGuildMembers.InitializeUCs
        
    End If
    
    If frmGuildQuests.Visible Then
        If UserGuild.CurrentQuest.Id <> 0 Then
            Call frmGuildMain.LoadForm(frmGuildQuestActive, "Mision actual")
            Call frmGuildQuestActive.ShowData
            
        End If
    End If
    
      If frmGuildQuestActive.Visible Then
        If UserGuild.CurrentQuest.Id = 0 Then
            Call frmGuildMain.LoadForm(frmGuildQuests, "Misiones")
            Call frmGuildQuests.ShowData
        End If
    End If
        
    If frmGuildUpgrades.Visible Then
        frmGuildUpgrades.LoadUpgrades
    End If
    
End Sub

Public Function GetQtyGuildBankObjects() As Integer
On Error GoTo ErrHandler

    If ((Not UserGuild.Bank) = -1) Then
        GetQtyGuildBankObjects = 0
    Else
        GetQtyGuildBankObjects = UBound(UserGuild.Bank)
    End If

  Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetGuildBankQtyObjects de Guilds.bas")

End Function

Public Sub ResetGuildInfo()
On Error GoTo ErrHandler
    With UserGuild
        .Name = ""
        .IdLeader = 0
        .IdRightHand = 0
        .MemberCount = 0
        .ContributionAvailable = 0
        .ContributionEarned = 0
        .CreationTime = 0
        .Description = ""
        .IdGuild = 0
        .Status = 0
        .BankGold = 0
        .IdRolOwn = 0
        .IsFullFormOpen = False
        .BankAvalaible = False
        Erase .Bank
        Erase .Upgrades
    End With
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ResetGuildInfo de Guilds.bas")
End Sub

Public Function GetNameOfAlignment(ByVal Align As eGuildAlignment)
    
    Select Case Align
        Case IsNeutral
            GetNameOfAlignment = "Neutral"
        Case IsReal
            GetNameOfAlignment = "Real"
        Case IsEvil
            GetNameOfAlignment = "Del Caos"
    End Select
    Exit Function
End Function

Public Sub GuildTempInviSave(ByVal UserNameRequest As String, ByVal UserIndexRequest As Integer, _
                                ByVal GuildName As String, ByVal GuildId As Long)
    With TempInvitation
        .UserNameRequest = UserNameRequest
        .UserIndexRequest = UserIndexRequest
        .GuildName = GuildName
        .GuildId = GuildId
    End With
End Sub

Public Sub GuildPendingInvitation()
    
    'TODO : sacar este msjbox  y agregar notificacion
    Reply = MsgBox(TempInvitation.UserNameRequest & " te ha enviado una invitación para unirte al clan " & TempInvitation.GuildName, vbYesNo, "Invitacion de Clan")
    
    If Reply = vbYes Then
        Call WriteGuildMember(TempInvitation.GuildId, TempInvitation.UserIndexRequest, eMemberAction.AcceptInvitation, , True)
    Else
        Call WriteGuildMember(TempInvitation.GuildId, TempInvitation.UserIndexRequest, eMemberAction.AcceptInvitation, , False)
    End If
End Sub

Public Sub GuildTempInviClear()
    TempInvitation.GuildId = 0
    TempInvitation.GuildName = ""
    TempInvitation.UserIndexRequest = 0
    TempInvitation.UserNameRequest = ""
End Sub


Public Function InvitationEmpty() As Boolean

    
    InvitationEmpty = (TempInvitation.GuildId = 0) And (TempInvitation.UserIndexRequest = 0) And _
                            (TempInvitation.GuildName = "") And (TempInvitation.UserNameRequest = "")
End Function

Public Function GetQtyGuildUpgrades() As Integer
On Error GoTo ErrHandler

    If ((Not UserGuild.Upgrades) = -1) Then
        GetQtyGuildUpgrades = 0
    Else
        GetQtyGuildUpgrades = UBound(UserGuild.Upgrades)
    End If

  Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetQtyGuildUpgrades de Guilds.bas")

End Function


Public Function GetQtyGuildUpgradesList() As Integer
On Error GoTo ErrHandler

    If ((Not GuildUpgrades) = -1) Then
        GetQtyGuildUpgradesList = 0
    Else
        GetQtyGuildUpgradesList = UBound(GuildUpgrades)
    End If

  Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetQtyGuildUpgradesList de Guilds.bas")

End Function

Public Function GetQtyGuildUpgradesGroup() As Integer
On Error GoTo ErrHandler

    If ((Not GuildUpgradesGroup) = -1) Then
        GetQtyGuildUpgradesGroup = 0
    Else
        GetQtyGuildUpgradesGroup = UBound(GuildUpgradesGroup)
    End If

  Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetQtyGuildUpgradesGroup de Guilds.bas")

End Function


