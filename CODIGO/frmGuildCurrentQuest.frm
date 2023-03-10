VERSION 5.00
Begin VB.Form frmGuildQuestActive 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4980
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8040
   LinkTopic       =   "Form1"
   Picture         =   "frmGuildCurrentQuest.frx":0000
   ScaleHeight     =   4980
   ScaleWidth      =   8040
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSendAll 
      Caption         =   "SendObjectsAll"
      Height          =   375
      Left            =   4800
      TabIndex        =   6
      Top             =   2400
      Width           =   1695
   End
   Begin VB.Timer tmrRemainingTime 
      Interval        =   1000
      Left            =   240
      Top             =   1080
   End
   Begin VB.Label LblQuestDescription 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "This is the quest description"
      ForeColor       =   &H00FFFFFF&
      Height          =   1275
      Left            =   1740
      TabIndex        =   5
      Top             =   1150
      Width           =   4695
   End
   Begin VB.Label lblCurrentStageNumber 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "1 / 2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6200
      TabIndex        =   4
      Top             =   360
      Width           =   1095
   End
   Begin VB.Image ImgCancelQuest 
      Height          =   525
      Left            =   6600
      Picture         =   "frmGuildCurrentQuest.frx":4771
      Top             =   1560
      Width           =   1230
   End
   Begin VB.Label LblRewards 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "3000 Experiencia"
      ForeColor       =   &H00FFFFFF&
      Height          =   1245
      Left            =   4395
      TabIndex        =   3
      Top             =   3390
      Width           =   3015
   End
   Begin VB.Label LblObjectives 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "(1/5) Matar 10 Lobo"
      ForeColor       =   &H00FFFFFF&
      Height          =   1305
      Left            =   915
      TabIndex        =   2
      Top             =   3360
      Width           =   3015
   End
   Begin VB.Label LblRemainingTime 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "00:20:35"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   840
      TabIndex        =   1
      Top             =   360
      Width           =   1935
   End
   Begin VB.Label LblQuestName 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre Misión"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   0
      TabIndex        =   0
      Top             =   650
      Width           =   8055
   End
End
Attribute VB_Name = "frmGuildQuestActive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@Folder("Guild.Forms")
Option Explicit

Public cButtonCancelMission As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton
Private Sub cmdSendAll_Click()
    Dim Slot As Integer
    Dim ObjectIndex As Integer
    Dim ItemIndex As Integer
    For Slot = 1 To Inventario.MaxObjs
        ObjectIndex = Inventario.ObjIndex(Slot)
        If ObjectIndex > 0 Then
            For ItemIndex = 0 To PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.ItemsCount - 1
                If PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.Items(ItemIndex).ObjIndex = ObjectIndex Then
                    Call Protocol.WriteGuildQuestAddObject(Slot, Inventario.Amount(Slot))
                End If
            Next ItemIndex
        End If
    Next Slot
End Sub

Private Sub Form_Load()

    Call LoadControls

    Call ShowData
    
    tmrRemainingTime.Interval = 1000
    tmrRemainingTime.Enabled = True
End Sub


Public Sub ShowData()

    If PlayerData.Guild.Quest.Id <= 0 Then Exit Sub

    LblQuestName.Caption = GameMetadata.GuildQuests(PlayerData.Guild.Quest.Id).Title
    
    LblQuestDescription.Caption = GameMetadata.GuildQuests(PlayerData.Guild.Quest.Id).Desc
    
    lblCurrentStageNumber.Caption = GetQuestStageNumberText()
    LblObjectives.Caption = GetQuestObjectivesText()
    LblRewards.Caption = GetQuestRewardsText()
    
    ' Calculate the remaining time for the first time
    Call CalculateRemainingTime
    
    ' Enable the timer
    tmrRemainingTime.Enabled = True
    
End Sub

Private Sub ImgCancelQuest_Click()
    If Not cButtonCancelMission.IsEnabled Then
        Exit Sub
    End If
    Call WriteGuildQuest(0)
End Sub

Public Function GetQuestObjectivesText(Optional ByVal ShowEndNpcText As Boolean = True) As String
    Dim I As Integer
    
    With GameMetadata.GuildQuests(PlayerData.Guild.Quest.Id).Stages(PlayerData.Guild.Quest.CurrentStage)
        If .NpcsKillsQuantity > 0 Then
            For I = 1 To .NpcsKillsQuantity
                GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.NpcKilled(I) & " / " & .NpcKill(I).Quantity & " - Matar " & .NpcKill(I).Quantity & " " & clsNpcs.GetValue("NPC" & .NpcKill(I).NpcIndex, "Name") & vbCrLf
            Next I
        End If
        
        If .ObjsCollectQuantity > 0 Then
            For I = 0 To PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.ItemsCount - 1
                GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.Items(I).Quantity & " / " & PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.Items(I).RequiredQuantity _
                    & " - Obtener " & PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.Items(I).RequiredQuantity & " " & PlayerData.Guild.Quest.CurrentStageProgress.ObjsCollected.Items(I).ObjIndex & vbCrLf
            Next I
        End If
        
        If .Frags.Ciuda.Qty > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.FragsCityQty & " / " & .Frags.Ciuda.Qty & " - Matar " & .Frags.Ciuda.Qty & " ciudadanos" & vbCrLf
        End If
        
        If .Frags.criminal.Qty > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.FragsCrimiQty & " / " & .Frags.criminal.Qty & " - Matar " & .Frags.criminal.Qty & " criminales" & vbCrLf
        End If
        
        If .Frags.Neutral.Qty > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.FragsNeutralQty & " / " & .Frags.Neutral.Qty & " - Matar " & .Frags.Neutral.Qty & " neutrales" & vbCrLf
        End If
        
        If .Frags.Army.Qty > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.FragsArmyQty & " / " & .Frags.Army.Qty & " - Matar " & .Frags.Army.Qty & " miembros de la Armada Real" & vbCrLf
        End If
                
        If .Frags.Legion.Qty > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & PlayerData.Guild.Quest.CurrentStageProgress.FragsLegionQty & " / " & .Frags.Legion.Qty & " - Matar " & .Frags.Legion.Qty & " miembros de la Legion del Mal" & vbCrLf
        End If
        
        If .EndNpc.NpcIndex > 0 And ShowEndNpcText Then
            GetQuestObjectivesText = GetQuestObjectivesText & "Hablar con " & clsNpcs.GetValue("NPC" & .EndNpc.NpcIndex, "Name") & vbCrLf
        End If
    
    
    End With
End Function

Public Function CalculateRemainingTime()
  
    Dim TimeRemaining As String
    
    ' If form is not visible/active, then we stop the timer as we don't need to calculate anything
    If frmGuildQuestActive.Visible = False Then
        LblRemainingTime.Caption = "00:00:00"
        tmrRemainingTime.Enabled = False
        Exit Function
    End If
    
    TimeRemaining = modQuests.GetQuestRemainingTime()
    
    ' Just in case something happened with the quest stop notification, if the remaining time is < than
    ' 0 seconds then we stop the timer and exit.
    If TimeRemaining = "00:00:00" Then
        LblRemainingTime.Caption = "00:00:00"
        tmrRemainingTime.Enabled = False
        Exit Function
    End If
    
    ' Show the remaining time.
    LblRemainingTime.Caption = TimeRemaining
    
End Function


Public Function GetQuestStageNumberText() As String

    GetQuestStageNumberText = PlayerData.Guild.Quest.CurrentStage & " / " & GameMetadata.GuildQuests(PlayerData.Guild.Quest.Id).StageQuantity
    
End Function

Public Function GetQuestRewardsText() As String

    With GameMetadata.GuildQuests(PlayerData.Guild.Quest.Id).Stages(PlayerData.Guild.Quest.CurrentStage)
        If .Rewards.Exp > 0 Then
            GetQuestRewardsText = GetQuestRewardsText & .Rewards.Exp & " de Experiencia" & vbCrLf
        End If
        
        If .Rewards.gold > 0 Then
            GetQuestRewardsText = GetQuestRewardsText & .Rewards.gold & " de Oro" & vbCrLf
        End If
        
        If .Rewards.ObjsQty > 0 Then
        
            Dim I As Integer
            
            For I = 1 To .Rewards.ObjsQty
                GetQuestRewardsText = GetQuestRewardsText & .Rewards.Objs(I).ObjQty & " " & clsObjs.GetValue("OBJ" & .Rewards.Objs(I).ObjIndex, "Name") & vbCrLf
            Next I
            
        End If
        
    End With

End Function

Private Sub LoadControls()
    
    Set cButtonCancelMission = New clsGraphicalButton

    Set LastButtonPressed = New clsGraphicalButton
    
    Dim GrhPath As String
    GrhPath = DirInterfaces & SELECTED_UI
    
    Me.Picture = LoadPicture(GrhPath & "VentanaGuildActiveQuest.jpg")
    
    Call cButtonCancelMission.Initialize(ImgCancelQuest, GrhPath & "BotonCancelar.jpg", _
                                    GrhPath & "BotonCancelar.jpg", _
                                    GrhPath & "BotonCancelar.jpg", Me)
                                    'GrhPath & "BotonCancelar.jpg", _
                                    'GrhPath & "BotonCancelar.jpg", Me)
    
    Call cButtonCancelMission.EnableButton(PlayerData.Guild.IdRolOwn = ID_ROLE_LEADER)


End Sub

Private Sub tmrRemainingTime_Timer()
    Call CalculateRemainingTime
End Sub
