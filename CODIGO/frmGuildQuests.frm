VERSION 5.00
Begin VB.Form frmGuildQuests 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4605
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7200
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   4605
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrameActualQuest 
      Height          =   4575
      Left            =   3840
      TabIndex        =   4
      Top             =   0
      Width           =   3255
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   240
         TabIndex        =   8
         Top             =   2880
         Width           =   2775
      End
      Begin VB.CommandButton BtnQuestStart 
         Caption         =   "Iniciar misión"
         Height          =   495
         Left            =   480
         TabIndex        =   7
         Top             =   3960
         Width           =   2415
      End
      Begin VB.Label Label2 
         Caption         =   "                    Recompensa"
         Height          =   375
         Left            =   240
         TabIndex        =   9
         Top             =   2640
         Width           =   2775
      End
      Begin VB.Label LblActualQuestDescription 
         Caption         =   "Label2"
         Height          =   1575
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   2775
      End
      Begin VB.Label LblActualQuestName 
         Caption         =   "Nombre mision 1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   5
         Top             =   120
         Width           =   2775
      End
   End
   Begin VB.VScrollBar VScroll 
      Height          =   4600
      Left            =   3480
      Max             =   100
      TabIndex        =   3
      Top             =   0
      Width           =   255
   End
   Begin VB.PictureBox PboQuests 
      BorderStyle     =   0  'None
      Height          =   4000
      Left            =   0
      ScaleHeight     =   4005
      ScaleWidth      =   3405
      TabIndex        =   1
      Top             =   600
      Width           =   3400
   End
   Begin VB.PictureBox PboContainer 
      BorderStyle     =   0  'None
      Height          =   4000
      Left            =   0
      ScaleHeight     =   4005
      ScaleWidth      =   3405
      TabIndex        =   0
      Top             =   600
      Width           =   3400
   End
   Begin VB.Label Label1 
      Caption         =   "Misiones disponibles"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   3495
   End
End
Attribute VB_Name = "frmGuildQuests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const ControlNamePattern As String = "quest_"

Private Sub Form_Load()

    Dim i As Integer
    Dim LastControlPosition As Long
    
    LastControlPosition = 0
    
    For i = 1 To UBound(UserGuild.Quests)
        LastControlPosition = LastControlPosition + ShowQuest(UserGuild.Quests(i), LastControlPosition)
    Next i
    
    FrameActualQuest.Visible = False
    
    If PboContainer.Height > LastControlPosition Then
        VScroll.Visible = False
    End If
    VScroll.LargeChange = PboContainer.Height / LastControlPosition * 100
    PboQuests.Height = LastControlPosition
    PboQuests.Left = 0
    PboQuests.Top = 0
End Sub


Private Function ShowQuest(ByRef Quest As tQuest, ByVal Position As Long) As Long
    Dim MemberListCtl As Control
    
    Set MemberListCtl = Controls.Add("ARGENTUM.ucQuest", ControlNamePattern & Quest.Id)
    
    With MemberListCtl
    
        ' Fix this. If the UserControl full name is bigger than 39 chars, this won't work
        ' because of a runtime error 1741: https://windows10dll.nirsoft.net/msvbvm60_dll.html
        .Top = IIf(LastControlPosition = 1, 0, LastControlPosition + .Height - 15)
        .Left = 0
        .Visible = True
        
        SetParent .hwnd, PboQuests.hwnd
        .Move 300, Position, .Width, .Height
        
        Call MemberListCtl.SetQuest(Quest.Id, Quest.Number, Quest.Name)
    End With
    
    ShowQuest = MemberListCtl.Height
    
    DoEvents
End Function

Private Sub Form_Unload(Cancel As Integer)
    Set PboQuests = Nothing
    Set MemberListCtl = Nothing
End Sub

Private Sub VScroll_Change()
    Call DoScroll
End Sub

Private Sub VScroll_Scroll()
    Call DoScroll
End Sub

Private Sub DoScroll()
    Dim Top As Double
    Top = (PboQuests.Height - PboContainer.Height) * VScroll.value / 100
    PboQuests.Top = -Top
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CloseWindow
End Sub

Private Sub CloseWindow()
On Error GoTo ErrHandler
  
    Unload Me
    If frmGuildMain.Visible Then
        Unload frmGuildMain
    End If
    If frmMain.Visible Then frmMain.SetFocus
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CloseWindow de frmGuildQuests.frm")
End Sub


