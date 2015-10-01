VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.ocx"
Begin VB.Form frmQuestInfo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Información de la misión"
   ClientHeight    =   7830
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9135
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   522
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   609
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtObjetivos 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   4800
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      Top             =   4440
      Width           =   4215
   End
   Begin VB.PictureBox picInvRewards 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   120
      ScaleHeight     =   32
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   320
      TabIndex        =   9
      Top             =   7200
      Width           =   4800
   End
   Begin VB.TextBox txtRequisitos 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   4440
      Width           =   4215
   End
   Begin VB.TextBox txtDescripcion 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1695
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   2280
      Width           =   8895
   End
   Begin VB.CommandButton cmdCerrar 
      Cancel          =   -1  'True
      Caption         =   "&Cerrar"
      Height          =   375
      Left            =   5520
      TabIndex        =   1
      Top             =   7200
      Width           =   1455
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   375
      Left            =   7440
      TabIndex        =   0
      Top             =   7200
      Width           =   1455
   End
   Begin MSComctlLib.TreeView trvMisiones 
      Height          =   1575
      Left            =   120
      TabIndex        =   8
      Top             =   360
      Width           =   8865
      _ExtentX        =   15637
      _ExtentY        =   2778
      _Version        =   393217
      LabelEdit       =   1
      Style           =   6
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Objetivos"
      Height          =   195
      Index           =   4
      Left            =   4920
      TabIndex        =   11
      Top             =   4200
      Width           =   810
   End
   Begin VB.Label Label1 
      Caption         =   "Recompensas"
      Height          =   195
      Index           =   3
      Left            =   120
      TabIndex        =   7
      Top             =   6960
      Width           =   1200
   End
   Begin VB.Label Label1 
      Caption         =   "Requisitos"
      Height          =   195
      Index           =   2
      Left            =   120
      TabIndex        =   6
      Top             =   4200
      Width           =   900
   End
   Begin VB.Label Label1 
      Caption         =   "Misiones"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   750
   End
   Begin VB.Label Label1 
      Caption         =   "Descripción"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   2040
      Width           =   1005
   End
End
Attribute VB_Name = "frmQuestInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

 'Api SendMessage
Private Declare Function SendMessage Lib "User32" Alias "SendMessageA" _
                        (ByVal hwnd As Long, ByVal wMsg As Long, _
                        ByVal wParam As Long, lParam As Long) As Long

'Mensajes para SendMessage
Private Const TVM_SETBKCOLOR = 4381& 'Establece el BackGround

Private InvReward As clsGraphicalInventory

Private Sub cmdAceptar_Click()
'***************************************************
'Maneja el click del CommandButton.
'***************************************************
    
    If trvMisiones.SelectedItem Is Nothing Then Exit Sub
    Call WriteQuestAccept(CInt(mid$(trvMisiones.SelectedItem.Key, 2)))
    
    CerrarVentana
End Sub

Private Sub cmdCerrar_Click()
'***************************************************
'Maneja el click del CommandButton.
'***************************************************
    CerrarVentana
End Sub

Private Sub Form_Load()

    ' Graphical inventory
    Set InvReward = New clsGraphicalInventory
    Call InvReward.Initialize(ddexConfig, picInvRewards, 10)
    
    Load_trvMisiones
End Sub

Private Sub Load_trvMisiones()
'***************************************************
'Autor: ZaMa
'Last modified: 24/05/20112 by ZaMa
'Loads quests treeview
'***************************************************

    ' Load quests into treeView
    With trvMisiones
        .Nodes.Clear
        
        Dim QuestSlot As Long
        For QuestSlot = 1 To NumNpcQuests
            .Nodes.Add , , "K" & NpcQuestList(QuestSlot).Number, NpcQuestList(QuestSlot).Nombre
            .Nodes.Item(QuestSlot).ForeColor = vbWhite
            .Nodes.Item(QuestSlot).BackColor = vbBlack
        Next QuestSlot
    End With

    Color_TreeView trvMisiones, vbBlack

End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Elimino todo para evitar conflictos
    NumNpcQuests = 0
    Erase NpcQuestList
End Sub

Private Sub LoadQuestInfo(ByVal QuestIndex As Integer)
'***************************************************
'Autor: ZaMa
'Last modified: 25/01/2011
'Fills form with quest info.
'***************************************************
    With NpcQuestList(QuestIndex)
        
        txtDescripcion.Text = .Desc
        
        Dim sRequisitos As String
        
        If .RequiredLevelMin <> 0 Then
            sRequisitos = sRequisitos & "Nivel Mínimo: " & .RequiredLevelMin & "." & vbCrLf
        End If
        
        If .RequiredLevelMax <> 0 Then
            sRequisitos = sRequisitos & "Nivel Máximo: " & .RequiredLevelMax & "." & vbCrLf
        End If
        
        If .RequiredClass <> 0 Then
            sRequisitos = sRequisitos & "Clase permitida: " & ListaClases(.RequiredClass) & "." & vbCrLf
        End If
        
        If .ForbiddenClass <> 0 Then
            sRequisitos = sRequisitos & "Clase prohibida: " & ListaClases(.ForbiddenClass) & "." & vbCrLf
        End If
        
        If .RequiredRace <> 0 Then
            sRequisitos = sRequisitos & "Raza permitida: " & ListaRazas(.RequiredRace) & "." & vbCrLf
        End If
        
        If .ForbiddenRace <> 0 Then
            sRequisitos = sRequisitos & "Raza prohibida: " & ListaRazas(.ForbiddenRace) & "." & vbCrLf
        End If
        
        If .RequiredGender <> 0 Then
            If .RequiredGender = 1 Then
                sRequisitos = sRequisitos & "Género: Hombre." & vbCrLf
            Else
                sRequisitos = sRequisitos & "Género: Mujer." & vbCrLf
            End If
        End If
        
        If .RequiredStatus <> 0 Then
            If .RequiredStatus = 1 Then
                sRequisitos = sRequisitos & "Status: Ciudadano." & vbCrLf
            Else
                sRequisitos = sRequisitos & "Status: Criminal." & vbCrLf
            End If
        End If
        
        If .RequiredFaction <> 0 Then
            If .RequiredFaction = 1 Then
                sRequisitos = sRequisitos & "Facción: Armada." & vbCrLf
            Else
                sRequisitos = sRequisitos & "Facción: Caos." & vbCrLf
            End If
        End If
        
        If .Time <> 0 Then
            sRequisitos = sRequisitos & "Tiempo límite: " & .Time & " minutos." & vbCrLf
        End If
        
        If .RequiredQuest <> "" Then
            sRequisitos = sRequisitos & "Haber realizado la quest " & .RequiredQuest & "." & vbCrLf
        End If
        
        If .ForbiddenQuest <> "" Then
            sRequisitos = sRequisitos & "No haber realizado la quest " & .RequiredQuest & "." & vbCrLf
        End If
        
        If .Repeatable = 0 Then
            sRequisitos = sRequisitos & "Repetible: No."
        Else
            sRequisitos = sRequisitos & "Repetible: Sí."
        End If
        
        txtRequisitos.Text = sRequisitos
        
        Dim Slot As Byte
        Dim lCounter As Long
        Dim ObjIndex As Integer
        
        'FALTA: Reemplazar los index de oro por el de exp y skills
        With .Rewards
            Call InvReward.ClearAllSlots
            Call InvReward.SetItem(1, ORO_INDEX, .RewardEXP, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Experiencia", 0)
            Call InvReward.SetItem(2, ORO_INDEX, .RewardGLD, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Oro", 0)
            
            Slot = 2
            For lCounter = 1 To .RewardSkills
                Slot = Slot + 1
                Call InvReward.SetItem(Slot, ORO_INDEX, .RewardSkill(lCounter).Amount, 0, ORO_GRH, _
                    0, 0, 0, 0, 0, 0, SkillsNames(.RewardSkill(lCounter).Skill), 0)
            Next lCounter
            
            For lCounter = 1 To .RewardOBJs
                Slot = Slot + 1
                ObjIndex = .RewardOBJ(lCounter).ObjIndex
                Call InvReward.SetItem(Slot, ObjIndex, .RewardOBJ(lCounter).Amount, 0, _
                    CInt(Val(clsObjs.GetValue("OBJ" & ObjIndex, "GrhIndex"))), 0, 0, 0, 0, 0, 0, _
                    clsObjs.GetValue("OBJ" & ObjIndex, "Name"), 0)
            Next lCounter
        End With
    End With
    
End Sub

Function Color_TreeView(TreeView As TreeView, color As Long) As Boolean
    Color_TreeView = SendMessage(TreeView.hwnd, TVM_SETBKCOLOR, 0, ByVal color)
End Function

Private Sub trvMisiones_Click()
    If trvMisiones.SelectedItem Is Nothing Then Exit Sub
    'LoadQuestInfo CInt(mid$(CStr(trvMisiones.SelectedItem.Key), 2)) '
    Call LoadQuestInfo(trvMisiones.SelectedItem.Index)
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub CerrarVentana()
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
End Sub

