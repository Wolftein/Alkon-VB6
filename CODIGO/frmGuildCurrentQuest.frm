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
Option Explicit

Public cButtonCancelMission As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton


Private Sub Form_Load()

    Call LoadControls

    Call ShowData
    
    tmrRemainingTime.Interval = 1000
    tmrRemainingTime.Enabled = True
End Sub


Public Sub ShowData()

    LblQuestName.Caption = UserGuild.CurrentQuest.Title
    
    LblQuestDescription.Caption = UserGuild.CurrentQuest.Description
    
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

Public Function GetQuestObjectivesText() As String
    Dim I As Integer
    
    With UserGuild.CurrentQuest.CurrentStage
        
        If .NpcsKillsQuantity > 0 Then
            For I = 1 To .NpcsKillsQuantity
                GetQuestObjectivesText = GetQuestObjectivesText & .NpcKill(I).CurrentQty & " / " & .NpcKill(I).QuestQty & " - Matar " & .NpcKill(I).QuestQty & " " & .NpcKill(I).Name & vbCrLf
            Next I
        End If
        
        If .ObjsCollectQuantity > 0 Then
            For I = 1 To .ObjsCollectQuantity
                GetQuestObjectivesText = GetQuestObjectivesText & .ObjsCollect(I).CurrentQty & " / " & .ObjsCollect(I).QuestQty & " - Obtener " & .ObjsCollect(I).QuestQty & " " & .ObjsCollect(I).Name & vbCrLf
            Next I
        End If
        
        If .QuestFrags.Ciuda > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & .CurrentFrags.Ciuda & " / " & .QuestFrags.Ciuda & " - Matar " & .QuestFrags.Ciuda & " ciudadanos" & vbCrLf
        End If
        
        If .QuestFrags.Criminal > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & .CurrentFrags.Criminal & " / " & .QuestFrags.Criminal & " - Matar " & .QuestFrags.Criminal & " criminales" & vbCrLf
        End If
        
        If .QuestFrags.Neutral > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & .CurrentFrags.Neutral & " / " & .QuestFrags.Neutral & " - Matar " & .QuestFrags.Neutral & " neutrales" & vbCrLf
        End If
        
        If .QuestFrags.Army > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & .CurrentFrags.Army & " / " & .QuestFrags.Army & " - Matar " & .QuestFrags.Army & " miembros de la Armada Real" & vbCrLf
        End If
                
        If .QuestFrags.Legion > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & .CurrentFrags.Legion & " / " & .QuestFrags.Legion & " - Matar " & .QuestFrags.Legion & " miembros de la Legion del Mal" & vbCrLf
        End If
        
        If .TalkNpc > 0 Then
            GetQuestObjectivesText = GetQuestObjectivesText & "Hablar con " & .TalkNpc & vbCrLf
        End If
    
    
    End With
End Function

Public Function CalculateRemainingTime()
  
    Dim SecondsRemaining As Long
    Dim CalculatedEndDate As Date
    
    ' If form is not visible/active, then we stop the timer as we don't need to calculate anything
    If frmGuildQuestActive.Visible = False Then
        LblRemainingTime.Caption = "00:00:00"
        tmrRemainingTime.Enabled = False
        Exit Function
    End If
    
    CalculatedEndDate = DateAdd("n", UserGuild.CurrentQuest.Time, UserGuild.CurrentQuest.StartedDate)
    SecondsRemaining = DateDiff("s", Now, CalculatedEndDate)
    
    ' Just in case something happened with the quest stop notification, if the remaining time is < than
    ' 0 seconds then we stop the timer and exit.
    If SecondsRemaining < 0 Then
        LblRemainingTime.Caption = "00:00:00"
        tmrRemainingTime.Enabled = False
        Exit Function
    End If
    
    ' Show the remaining time.
    LblRemainingTime.Caption = Format$((SecondsRemaining \ 3600), "00") & ":" & _
          Format$((SecondsRemaining Mod 3600) \ 60, "00") & ":" & _
          Format$((SecondsRemaining Mod 60), "00")
    
End Function


Public Function GetQuestStageNumberText() As String

    GetQuestStageNumberText = UserGuild.CurrentQuest.CurrentStage.StageNumber & " / " & UserGuild.CurrentQuest.StagesQty
    
End Function

Public Function GetQuestRewardsText() As String

    With UserGuild.CurrentQuest.CurrentStage.Rewards
        If .Exp > 0 Then
            GetQuestRewardsText = GetQuestRewardsText & .Exp & " de Experiencia" & vbCrLf
        End If
        
        If .Gold > 0 Then
            GetQuestRewardsText = GetQuestRewardsText & .Gold & " de Oro" & vbCrLf
        End If
        
        If .ObjQty > 0 Then
        
            Dim I As Integer
            
            For I = 1 To .ObjQty
                GetQuestRewardsText = GetQuestRewardsText & .Objs(I).QuestQty & " " & clsObjs.GetValue("OBJ" & .Objs(I).ObjIndex, "Name") & vbCrLf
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
    
    Call cButtonCancelMission.EnableButton(UserGuild.IdRolOwn = ID_ROLE_LEADER)


End Sub

Private Sub tmrRemainingTime_Timer()
    Call CalculateRemainingTime
End Sub
