VERSION 5.00
Object = "{97FD4A65-A045-4F5C-8C6C-262505F7C013}#6.0#0"; "Argentum.ocx"
Begin VB.Form FrmGuildQuestInventory 
   Caption         =   "Form1"
   ClientHeight    =   6300
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14415
   LinkTopic       =   "Form1"
   ScaleHeight     =   420
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   961
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdSendSelectedQuantity 
      Caption         =   "Send Item"
      Height          =   375
      Left            =   4680
      TabIndex        =   5
      Top             =   3240
      Width           =   1095
   End
   Begin VB.TextBox TxtQuantity 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   5880
      TabIndex        =   4
      Text            =   "1"
      Top             =   3360
      Width           =   570
   End
   Begin VB.CommandButton CmdSendSelected 
      Caption         =   "Send all Item"
      Height          =   375
      Left            =   4680
      TabIndex        =   3
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton CmdSendAll 
      Caption         =   "Send all items"
      Height          =   375
      Left            =   4680
      TabIndex        =   2
      Top             =   2160
      Width           =   1695
   End
   Begin ArgentumOCX.MyPicture PicInventory 
      Height          =   3135
      Left            =   0
      TabIndex        =   1
      Top             =   1920
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   5530
   End
   Begin ARGENTUM.ucQuestObjectives QuestObjectives 
      Height          =   5175
      Left            =   6600
      TabIndex        =   0
      Top             =   0
      Width           =   4455
      _extentx        =   7858
      _extenty        =   8493
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Frame1"
      ForeColor       =   &H00FFFFFF&
      Height          =   1815
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   4335
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   10
         Top             =   480
         Width           =   75
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   9
         Top             =   810
         Width           =   75
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   3
         Left            =   1590
         TabIndex        =   8
         Top             =   810
         Visible         =   0   'False
         Width           =   75
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   2
         Left            =   1590
         TabIndex        =   7
         Top             =   1095
         Visible         =   0   'False
         Width           =   75
      End
   End
End
Attribute VB_Name = "FrmGuildQuestInventory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@Folder("Guild.Forms")
Option Explicit
Public UserInventory As clsGraphicalInventory
Attribute UserInventory.VB_VarHelpID = -1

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

Private Sub CmdSendSelected_Click()
    Dim Slot As Byte
    
    Slot = UserInventory.SelectedItem
    
    If Slot = 0 Then Exit Sub
    
    Call Protocol.WriteGuildQuestAddObject(Slot, Inventario.Amount(Slot))
    
End Sub

Private Sub CmdSendSelectedQuantity_Click()
    Dim Slot As Byte
    
    Slot = UserInventory.SelectedItem
    
    If Slot = 0 Then Exit Sub
    
    Call Protocol.WriteGuildQuestAddObject(Slot, Val(TxtQuantity.Text))
End Sub
Private Sub Form_Activate()
    Call modQuests.RefreshObjectives
End Sub

Private Sub Form_Load()
    Call LoadUserInventory
    Call LoadObjectives
End Sub

Private Sub LoadUserInventory()
    Dim I As Long
    Set UserInventory = New clsGraphicalInventory
    
    Call UserInventory.Initialize(PicInventory, Inventario.MaxObjs, , , , , , , , , True, _
                                eMoveType.None)
                                
    For I = 1 To Inventario.MaxObjs
        With Inventario
            Call UserInventory.SetItem(I, .ObjIndex(I), _
                .Amount(I), .Equipped(I), .GrhIndex(I), _
                .OBJType(I), .MaxHit(I), .MinHit(I), .MaxDef(I), .MinDef(I), _
                .Valor(I), .ItemName(I), 0, .CanUse(I))
        End With
    Next I
End Sub

Private Sub LoadObjectives()
    Call QuestObjectives.Initialize
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set UserInventory = Nothing
End Sub

Private Sub PicInventory_DblClick()
    Dim Slot As Byte
    
    Slot = UserInventory.SelectedItem
    
    If Slot = 0 Then Exit Sub
    
    Call Protocol.WriteGuildQuestAddObject(Slot, 1)
End Sub

Private Sub TxtQuantity_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Or KeyAscii <> 6 Then
        Exit Sub
    End If
    If (KeyAscii < 48 Or KeyAscii > 57) Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtQuantity_Change()

On Error GoTo ErrHandler
  
    If Val(TxtQuantity.Text) < 1 Then
        TxtQuantity.Text = 1
    End If
    
    If Val(TxtQuantity.Text) > MAX_INVENTORY_OBJS Then
        TxtQuantity.Text = MAX_INVENTORY_OBJS
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub TxtQuantity_Change de FrmGuildQuestInventory.frm")
End Sub
Private Sub PicInventory_Click()
On Error GoTo ErrHandler

    Dim ItemSlot As Byte
    
    ItemSlot = UserInventory.SelectedItem
    
    If ItemSlot = 0 Then Exit Sub
    
    Label1(0).Caption = Inventario.ItemName(ItemSlot)
    
    If Inventario.Amount(ItemSlot) <> 0 Then
    
        Select Case Inventario.OBJType(ItemSlot)
            Case eObjType.otWeapon, eObjType.otTool
                Label1(2).Caption = "Máx Golpe:" & Inventario.MaxHit(ItemSlot)
                Label1(3).Caption = "Mín Golpe:" & Inventario.MinHit(ItemSlot)
                Label1(2).Visible = True
                Label1(3).Visible = True
            Case eObjType.otArmadura, eObjType.otCasco, eObjType.otEscudo
                Label1(2).Caption = "Máx Defensa:" & Inventario.MaxDef(ItemSlot)
                Label1(3).Caption = "Mín Defensa:" & Inventario.MinDef(ItemSlot)
                Label1(2).Visible = True
                Label1(3).Visible = True
            Case Else
                Label1(2).Visible = False
                Label1(3).Visible = False
        End Select
    Else
        Label1(2).Visible = False
        Label1(3).Visible = False
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub PicInventory_Click de FrmGuildQuestInventory.frm")
End Sub
