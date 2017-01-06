VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.ocx"
Begin VB.Form frmQuestInfo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Listado de misiones disponibles"
   ClientHeight    =   8190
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
   ScaleHeight     =   546
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   609
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAbandonar 
      Caption         =   "A&bandonar"
      Enabled         =   0   'False
      Height          =   375
      Left            =   2640
      TabIndex        =   9
      Top             =   7560
      Width           =   1455
   End
   Begin VB.TextBox txtRecompensas 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   4620
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   8
      Top             =   5040
      Width           =   4350
   End
   Begin VB.TextBox txtRequisitos 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   165
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   5040
      Width           =   4350
   End
   Begin VB.TextBox txtDescripcion 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1695
      Left            =   165
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   2880
      Width           =   8820
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Enabled         =   0   'False
      Height          =   375
      Left            =   4920
      TabIndex        =   0
      Top             =   7560
      Width           =   1455
   End
   Begin MSComctlLib.TreeView trvMisiones 
      Height          =   1575
      Left            =   165
      TabIndex        =   7
      Top             =   960
      Width           =   8820
      _ExtentX        =   15558
      _ExtentY        =   2778
      _Version        =   393217
      HideSelection   =   0   'False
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
      Caption         =   "Recompensas"
      Height          =   195
      Index           =   3
      Left            =   4620
      TabIndex        =   6
      Top             =   4800
      Width           =   1320
   End
   Begin VB.Label Label1 
      Caption         =   "Requisitos"
      Height          =   195
      Index           =   2
      Left            =   165
      TabIndex        =   5
      Top             =   4800
      Width           =   900
   End
   Begin VB.Label Label1 
      Caption         =   "Misiones"
      Height          =   195
      Index           =   1
      Left            =   3600
      TabIndex        =   3
      Top             =   480
      Width           =   750
   End
   Begin VB.Label Label1 
      Caption         =   "Descripción"
      Height          =   195
      Index           =   0
      Left            =   165
      TabIndex        =   2
      Top             =   2640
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
                        
                        
Private Declare Function SetWindowLong Lib "User32" Alias "SetWindowLongA" _
    (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    
Private Declare Function GetWindowLong Lib "User32" Alias "GetWindowLongA" _
    (ByVal hwnd As Long, ByVal nIndex As Long) As Long

'Mensajes para SendMessage
Private Const TVM_SETBKCOLOR = 4381& 'Establece el BackGround
Private Const TVS_NOTOOLTIPS = &H80
Private Const GWL_STYLE = (-16)

Private InvReward As clsGraphicalInventory

Private Sub cmdAceptar_Click()
'***************************************************
'Maneja el click del CommandButton.
'***************************************************
On Error GoTo ErrHandler
  
    
    If trvMisiones.SelectedItem Is Nothing Then Exit Sub
    
    Call WriteQuestAccept(CInt(mid$(trvMisiones.SelectedItem.key, 2)))
    
    CerrarVentana
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cmdAceptar_Click de frmQuestInfo.frm")
End Sub

Private Sub cmdCerrar_Click()
'***************************************************
'Maneja el click del CommandButton.
'***************************************************
On Error GoTo ErrHandler
  
    CerrarVentana
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cmdCerrar_Click de frmQuestInfo.frm")
End Sub

Private Sub Form_Load()

    ' Graphical inventory
    'Set InvReward = New clsGraphicalInventory
    'Call InvReward.Initialize(ddexConfig, picInvRewards, 10)
On Error GoTo ErrHandler
  
    
    'Disable TreeView tooltips
    SetWindowLong trvMisiones.hwnd, GWL_STYLE, GetWindowLong(trvMisiones.hwnd, GWL_STYLE) Or TVS_NOTOOLTIPS
        
    Load_trvMisiones
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmQuestInfo.frm")
End Sub

Private Sub Load_trvMisiones()
'***************************************************
'Autor: ZaMa
'Last modified: 24/05/20112 by ZaMa
'Loads quests treeview
'***************************************************
On Error GoTo Err:
    Color_TreeView trvMisiones, vbBlack

    Dim I As Integer
    With trvMisiones
        .Nodes.Clear
        Dim J As Integer
        J = 1
        
        For I = 1 To UBound(modQuests.QuestList)
            If Not modQuests.IsQuestDone(modQuests.QuestList(I).Number) And CanTakeQuest(modQuests.QuestList(I).Number) Then
                .Nodes.Add , , "K" & modQuests.QuestList(I).Number, modQuests.QuestList(I).Nombre
                .Nodes.Item(J).ForeColor = vbWhite
                .Nodes.Item(J).BackColor = vbBlack
                J = J + 1
            End If
        Next I
    
    End With
    
    Exit Sub
    
Err:
    Debug.Print Err.Description
End Sub



Private Sub Form_Unload(Cancel As Integer)
    MirandoPanelQuest = False
    ' Elimino todo para evitar conflictos
    'NumNpcQuests = 0
    'Erase NpcQuestList
  
End Sub

Private Sub LoadQuestInfo(ByVal QuestIndex As Integer)
'***************************************************
'Autor: ZaMa
'Last modified: 25/01/2011
'Fills form with quest info.
'***************************************************
On Error GoTo ErrHandler
  
    With modQuests.QuestList(QuestIndex)
        txtDescripcion.text = .Desc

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
            sRequisitos = sRequisitos & "Repetible: No." & vbCrLf
        Else
            sRequisitos = sRequisitos & "Repetible: Sí." & vbCrLf
        End If

        txtRequisitos.text = sRequisitos
'
'        Dim Slot As Byte
'        Dim lCounter As Long
'        Dim ObjIndex As Integer
'
'        'FALTA: Reemplazar los index de oro por el de exp y skills
'        With .Rewards
'            Call InvReward.ClearAllSlots
'            Call InvReward.SetItem(1, ORO_INDEX, .RewardEXP, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Experiencia", 0)
'            Call InvReward.SetItem(2, ORO_INDEX, .RewardGLD, 0, ORO_GRH, 0, 0, 0, 0, 0, 0, "Oro", 0)
'
'            Slot = 2
'            For lCounter = 1 To .RewardSkills
'                Slot = Slot + 1
'                Call InvReward.SetItem(Slot, ORO_INDEX, .RewardSkill(lCounter).Amount, 0, ORO_GRH, _
'                    0, 0, 0, 0, 0, 0, SkillsNames(.RewardSkill(lCounter).Skill), 0)
'            Next lCounter
'
'            For lCounter = 1 To .RewardOBJs
'                Slot = Slot + 1
'                ObjIndex = .RewardOBJ(lCounter).ObjIndex
'                Call InvReward.SetItem(Slot, ObjIndex, .RewardOBJ(lCounter).Amount, 0, _
'                    CInt(Val(clsObjs.GetValue("OBJ" & ObjIndex, "GrhIndex"))), 0, 0, 0, 0, 0, 0, _
'                    clsObjs.GetValue("OBJ" & ObjIndex, "Name"), 0)
'            Next lCounter
'        End With
    End With

    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadQuestInfo de frmQuestInfo.frm")
End Sub
  
Function Color_TreeView(TreeView As TreeView, color As Long) As Boolean
On Error GoTo ErrHandler
    Color_TreeView = SendMessage(TreeView.hwnd, TVM_SETBKCOLOR, 0, ByVal color)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Color_TreeView de frmQuestInfo.frm")
End Function


Private Sub trvMisiones_Click()
    If trvMisiones.SelectedItem Is Nothing Then
On Error GoTo ErrHandler
  
        cmdAceptar.Enabled = False
        Exit Sub
    End If
    
    cmdAceptar.Enabled = True
    Call LoadQuestInfo(mid$(CStr(trvMisiones.SelectedItem.key), 2))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub trvMisiones_Click de frmQuestInfo.frm")
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub CerrarVentana()
On Error GoTo ErrHandler
  
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmQuestInfo.frm")
End Sub

