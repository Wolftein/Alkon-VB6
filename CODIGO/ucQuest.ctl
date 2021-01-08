VERSION 5.00
Begin VB.UserControl ucQuest 
   ClientHeight    =   495
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3405
   ScaleHeight     =   495
   ScaleWidth      =   3405
   Begin VB.Label LblNumber 
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   400
   End
   Begin VB.Label LblName 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   15
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   400
      TabIndex        =   0
      Top             =   0
      Width           =   3000
   End
End
Attribute VB_Name = "ucQuest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private QuestId As Integer

Public Property Get hwnd() As Long
    hwnd = UserControl.hwnd
End Property

Public Sub SetQuest(ByVal Id As Integer, ByVal Number As Integer, ByVal Name As String)
    QuestId = Id
    LblName.Caption = Name
    LblNumber.Caption = Number
End Sub

Private Sub LblName_Click()
    Call Edit
End Sub

Private Sub LblNumber_Click()
    Call Edit
End Sub

Private Sub Edit()
    Dim Quest As tQuest
    With UserGuild
        For i = 1 To UBound(.Quests)
            If .Quests(i).Id = QuestId Then
                Quest = .Quests(i)
            End If
        Next i
    End With
    
    frmGuildQuests.FrameActualQuest.Visible = True
    
    With Quest
        frmGuildQuests.LblActualQuestDescription.Caption = Quest.Description
        frmGuildQuests.LblActualQuestName.Caption = Quest.Name
    End With
    
End Sub
