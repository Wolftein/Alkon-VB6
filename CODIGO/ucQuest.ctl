VERSION 5.00
Begin VB.UserControl ucQuest 
   BackColor       =   &H00292929&
   ClientHeight    =   525
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3915
   ScaleHeight     =   525
   ScaleWidth      =   3915
   Begin VB.Label LblNumber 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   500
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   400
   End
   Begin VB.Label LblName 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   550
      TabIndex        =   0
      Top             =   60
      Width           =   3480
   End
End
Attribute VB_Name = "ucQuest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private QuestId As Integer

Public Property Get hwnd() As Long
    hwnd = UserControl.hwnd
End Property

Public Sub SetQuest(ByVal Id As Integer, ByVal Name As String)
    QuestId = Id
    LblName.Caption = Name
    LblNumber.Caption = QuestId
End Sub

Private Sub LblName_Click()
    Call Edit
End Sub


Private Sub LblNumber_Click()
    Call Edit
End Sub

Private Sub Edit()
    Dim Quest As tQuest
    Dim I As Integer
    
    With UserGuild
        For I = 1 To UBound(.Quests)
            If .Quests(I).Id = QuestId Then
                Quest = .Quests(I)
            End If
        Next I
    End With
    
    Call frmGuildQuests.SetHiddenShapeVisibility(False)
    
    With Quest
        frmGuildQuests.LblActualQuestDescription.Caption = Quest.Description
        frmGuildQuests.LblActualQuestName.Caption = Quest.Title
        frmGuildQuests.SelectedQuestId = Quest.Id
    End With
    
End Sub

Private Sub UserControl_Initialize()

    Dim GrhPath As String
    GrhPath = DirInterfaces & SELECTED_UI
    
    UserControl.Picture = LoadPicture(GrhPath & "VentanaGuildQuestItem.jpg")

    LblNumber.MousePointer = vbCustom
    LblNumber.MouseIcon = picMouseIcon
    
    LblName.MousePointer = vbCustom
    LblName.MouseIcon = picMouseIcon
    
    UserControl.MousePointer = vbCustom
    UserControl.MouseIcon = picMouseIcon
End Sub

