VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.ocx"
Begin VB.Form frmQuestActive 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Msión activa"
   ClientHeight    =   6675
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12615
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
   ScaleHeight     =   445
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   841
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtRecompensas 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1455
      Left            =   8640
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   3960
      Width           =   3735
   End
   Begin MSComctlLib.TreeView trvMisiones 
      Height          =   5655
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   9975
      _Version        =   393217
      HideSelection   =   0   'False
      LabelEdit       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin VB.TextBox txtRequisitos 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1455
      Left            =   4800
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   5
      Top             =   3960
      Width           =   3735
   End
   Begin VB.Timer tmrMinutos 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   11160
      Top             =   360
   End
   Begin VB.CommandButton cmdRecompensa 
      Caption         =   "&Recompensa"
      Enabled         =   0   'False
      Height          =   315
      Left            =   5880
      TabIndex        =   3
      Top             =   6000
      Width           =   1455
   End
   Begin VB.TextBox txtInfo 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1815
      Left            =   4800
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   1200
      Width           =   7635
   End
   Begin VB.CommandButton cmdCerrar 
      Cancel          =   -1  'True
      Caption         =   "&Cerrar"
      Height          =   315
      Left            =   9360
      TabIndex        =   1
      Top             =   6000
      Width           =   1515
   End
   Begin VB.CommandButton cmdAbandonar 
      Caption         =   "&Abandonar"
      Height          =   315
      Left            =   7560
      TabIndex        =   0
      Top             =   6000
      Width           =   1455
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Recompensas"
      Height          =   195
      Index           =   1
      Left            =   9960
      TabIndex        =   10
      Top             =   3600
      Width           =   1200
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Progreso de la misión"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5400
      TabIndex        =   8
      Top             =   240
      Width           =   2580
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Requisitos"
      Height          =   195
      Index           =   2
      Left            =   6120
      TabIndex        =   6
      Top             =   3600
      Width           =   900
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Descripción"
      Height          =   195
      Index           =   0
      Left            =   7920
      TabIndex        =   4
      Top             =   840
      Width           =   1005
   End
End
Attribute VB_Name = "frmQuestActive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/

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

Private Sub Form_Load()

    'Disable TreeView tooltips
On Error GoTo ErrHandler
  
    SetWindowLong trvMisiones.hwnd, GWL_STYLE, GetWindowLong(trvMisiones.hwnd, GWL_STYLE) Or TVS_NOTOOLTIPS
    
    Call Load_trvMisiones
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmQuests.frm")
End Sub

Private Sub cmdCerrar_Click()
    CerrarVentana
End Sub

Private Sub cmdAbandonar_Click()
    
On Error GoTo ErrHandler
  
    Dim slot As Byte
    slot = SelectedQuestSlot
    
    'Chequeamos si tiene algun item seleccionado.
    If slot = 0 Then
        MsgBox "¡Primero debes seleccionar una misión!", vbOKOnly + vbExclamation
        Exit Sub
    End If
    
    If MsgBox("¿Estás seguro que deseas abandonar la misión?", vbYesNo + vbExclamation) = vbYes Then
        'Enviamos el paquete para abandonar la quest
        Call WriteQuestAbandon(slot)
        txtInfo.text = ""
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cmdAbandonar_Click de frmQuests.frm")
End Sub

Private Function SelectedQuestSlot() As Byte
'***************************************************
'Autor: ZaMa
'Last modified: 27/05/20112 by ZaMa
'Returns selected quest slot
'***************************************************
On Error GoTo ErrHandler
  
    Dim slot As Byte
    'With trvMisiones
    '    If .SelectedItem Is Nothing Then Exit Function
    '
    '    If Left$(.SelectedItem.Key, 1) = "Q" Then
    '        slot = CByte(mid$(.SelectedItem.Key, 2))
    '    ElseIf Left$(.SelectedItem.Key, 1) = "S" Then
    '        slot = CByte(ReadField(1, mid$(.SelectedItem.Key, 2), Asc("-")))
    '    End If
    'End With
    
    SelectedQuestSlot = slot
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SelectedQuestSlot de frmQuests.frm")
End Function

Private Function SelectedStageSlot() As Byte
'***************************************************
'Autor: ZaMa
'Last modified: 27/05/20112 by ZaMa
'Returns selected stage slot
'***************************************************
On Error GoTo ErrHandler
  
    Dim slot As Byte
    'With trvMisiones
    '    If .SelectedItem Is Nothing Then Exit Function
    '
    '    If Left$(.SelectedItem.Key, 1) = "S" Then
    '        slot = CByte(ReadField(2, mid$(.SelectedItem.Key, 2), Asc("-")))
    '    End If
    'End With
    
    SelectedStageSlot = slot

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SelectedStageSlot de frmQuests.frm")
End Function

Private Sub Load_trvMisiones()
'***************************************************
'Autor: ZaMa
'Last modified: 24/05/20112 by ZaMa
'Loads quests treeview
'***************************************************
On Error GoTo Err:
    Color_TreeView trvMisiones, vbBlack
        
    Dim rootNode As Node
    Dim childNode As Node
    Dim I As Integer
    
    ' Close if the quest is not a valid one.
    If UserActiveQuest <= 0 Then Exit Sub
    
    With trvMisiones
        .Nodes.Clear
        Dim J As Integer
        J = 1
        
        Set rootNode = .Nodes.Add(, , "K" & modQuests.QuestList(UserActiveQuest).Number, modQuests.QuestList(UserActiveQuest).Nombre)
        
        rootNode.ForeColor = vbWhite
        rootNode.BackColor = vbBlack
        
    
        For I = 1 To UBound(modQuests.QuestList(UserActiveQuest).Stages)
            'If Not modQuests.IsQuestDone(modQuests.QuestList(I).Number) And CanTakeQuest(modQuests.QuestList(I).Number) Then
                Set childNode = .Nodes.Add("K" & modQuests.QuestList(UserActiveQuest).Number, tvwChild, "C" & I, modQuests.QuestList(UserActiveQuest).Stages(I).Name)
                
                childNode.BackColor = vbBlack

                Call childNode.EnsureVisible
                
                If UserActiveStage = I Then
                    childNode.Selected = True
                    childNode.ForeColor = vbGreen
                ElseIf UserActiveStage < I Then
                    childNode.ForeColor = vbWhite
                ElseIf UserActiveStage > I Then
                    childNode.ForeColor = vbGrayText
                End If
                
                J = J + 1
            'End If
        Next I
    
    End With
    
    Exit Sub
    
Err:
    Debug.Print Err.Description
End Sub

Private Sub LoadQuestInfo(ByVal StageSlot As Integer)
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by Nightw
'Loads quests details
'***************************************************
On Error GoTo ErrHandler
  
    
    ' Exit if the questnumber doesn't exist
    'If UBound(QuestList) > QuestNumber Then Exit Sub
    
    Dim I As Integer
    
    
    With QuestList(UserActiveQuest).Stages(StageSlot)
        txtInfo.text = .Desc
        
        ' Requisitos
        Dim sRequisitos As String

        If .RequiredArmys.Amount <> 0 Then
            sRequisitos = sRequisitos & "Matar Armadas: " & .RequiredArmys.Amount & "." & vbCrLf
        End If

        If .RequiredChaos.Amount <> 0 Then
            sRequisitos = sRequisitos & "Matar Caos: " & .RequiredChaos.Amount & "." & vbCrLf
        End If

        If .RequiredCitizens.Amount <> 0 Then
            sRequisitos = sRequisitos & "Matar Ciudadanos: " & .RequiredCitizens.Amount & "." & vbCrLf
        End If
        
        If .RequiredPk.Amount <> 0 Then
            sRequisitos = sRequisitos & "Matar Criminales: " & .RequiredPk.Amount & "." & vbCrLf
        End If


        If .RequiredNpcs <> 0 Then
            sRequisitos = sRequisitos & "Matar NPCs: " & vbCrLf

            For I = 1 To .RequiredNpcs
                sRequisitos = sRequisitos & "- NPCName(" & .RequiredNpc(I).Index & "): " & .RequiredNpc(I).Cant & vbCrLf
            Next I
        End If

        If .RequiredObjs <> 0 Then
            sRequisitos = sRequisitos & "Obtener Objetos: " & vbCrLf
            For I = 1 To .RequiredObjs
                sRequisitos = sRequisitos & "- OBJame(" & .RequiredObj(I).Index & "): " & .RequiredObj(I).Cant & vbCrLf
            Next I
        End If
        
        If .Time.Amount <> 0 Then
            sRequisitos = sRequisitos & "Tiempo límite: " & .Time.Amount & " minutos." & vbCrLf
        End If
        
        If .NpcDest <> 0 Then
            sRequisitos = sRequisitos & "Hablar con NPCName( " & .NpcDest & ")." & vbCrLf
        End If
        
        txtRequisitos.text = sRequisitos
        
        ' Rewards
        sRequisitos = ""
        
        If .Rewards.RewardEXP <> 0 Then
            sRequisitos = sRequisitos & "Experiencia: " & .Rewards.RewardEXP & vbCrLf
        End If
        
        If .Rewards.RewardGLD <> 0 Then
            sRequisitos = sRequisitos & "Oro: " & .Rewards.RewardGLD & vbCrLf
        End If
        
        If .Rewards.RewardOBJs <> 0 Then
            sRequisitos = sRequisitos & "Objetos: " & vbCrLf
            
            For I = 1 To .Rewards.RewardOBJs
                sRequisitos = sRequisitos & "- OBJame(" & .Rewards.RewardOBJ(I).ObjIndex & "): " & .Rewards.RewardOBJ(I).Amount & vbCrLf
            Next I
        End If
        
        If .Rewards.RewardSkills <> 0 Then
            sRequisitos = sRequisitos & "Skills: " & vbCrLf
            
            For I = 1 To .Rewards.RewardOBJs
                sRequisitos = sRequisitos & "- SkillName(" & .Rewards.RewardSkill(I).Skill & "): " & .Rewards.RewardSkill(I).Amount & vbCrLf
            Next I
        End If
        
        txtRecompensas.text = sRequisitos

    End With
    
    
    
    
    'Dim sInfo As String
'    Dim Counter As Long
'    Dim TempSecs As Long
'    Dim tempstr As String
'    Dim RequireSlot As Byte
'
'    ' Limpio inventarios
'    invRequisitos.ClearAllSlots
'
'    With QuestList(QuestSlot)
'
'        ' Quest desc.
'        sInfo = "Misión: " & .Desc
'
'         Quest Time
'        With .Time
'            If .Amount <> 0 Then
'                TempSecs = .Obtained
'                If TempSecs >= 86400 Then
'                    tempstr = TempSecs \ 86400 & IIf(TempSecs < 172800, " Día, ", " Días, ")
'                    TempSecs = TempSecs Mod 86400
'                End If
'                '((TempSecs Mod 86400) \ 3600) & " Horas, " & _
'               ' ((TempSecs Mod 86400) Mod 3600) \ 60 & " Minutos, " & _
'              '  (((TempSecs Mod 86400) Mod 3600) Mod 60) & " Segundos."
'                sInfo = sInfo & vbCrLf & vbCrLf & "Tiempo transcurrido para la misión: " & tempstr & " de " & .Amount
'            End If
'        End With
'
'        If StageSlot <> 0 Then
'
'            With .Stages(StageSlot)
'                ' Stage desc.
'                sInfo = sInfo & vbCrLf & vbCrLf & "Objetivo actual: " & .Desc
'
'                ' Required npcs
'                If .RequiredNpcs <> 0 Then
'
'                    sInfo = sInfo & vbCrLf & vbCrLf & "Npcs eliminados" & vbCrLf
'
'                    For Counter = 1 To .RequiredNpcs
'                        With .RequiredNpc(Counter)
'                            sInfo = sInfo & .Name & ": " & .Stat.Obtained & "/" & .Stat.Amount & vbCrLf
'                        End With
'                    Next Counter
'                End If
'
'                ' Required Objs
'                If .RequiredObjs <> 0 Then
'
'                    sInfo = sInfo & vbCrLf & vbCrLf & "Objetos conseguidos" & vbCrLf
'
'                    For Counter = 1 To .RequiredObjs
'                        With .RequiredObj(Counter)
'                            sInfo = sInfo & .Name & ": " & .Stat.Obtained & "/" & .Stat.Amount & vbCrLf
'                            RequireSlot = RequireSlot + 1
'                            Call invRequisitos.SetItem(RequireSlot, .Index, .Stat.Obtained, 0, _
'                                CInt(Val(clsObjs.GetValue("OBJ" & .Index, "GrhIndex"))), 0, 0, 0, 0, 0, 0, .Name, .Stat.Amount)
'                        End With
'                    Next Counter
'                End If
'
'                ' Required citizens
'                With .RequiredCitizens
'                    If .Amount <> 0 Then
'                        sInfo = sInfo & vbCrLf & "Ciudadanos eliminados: " & .Obtained & "/" & .Amount
'                    End If
'                End With
'
'                ' Required pks
'                With .RequiredPk
'                    If .Amount <> 0 Then
'                        sInfo = sInfo & vbCrLf & "Criminales eliminados: " & .Obtained & "/" & .Amount
'                    End If
'                End With
'
'                ' Required armies
'                With .RequiredArmys
'                    If .Amount <> 0 Then
'                        sInfo = sInfo & vbCrLf & "Armadas eliminados: " & .Obtained & "/" & .Amount
'                    End If
'                End With
'
'                ' Required citizens
'                With .RequiredChaos
'                    If .Amount <> 0 Then
'                        sInfo = sInfo & vbCrLf & "Caos eliminados: " & .Obtained & "/" & .Amount
'                    End If
'                End With
'
'
'                ' Stage time
'                With .Time
'                    If .Amount <> 0 Then
'                        sInfo = sInfo & vbCrLf & "Tiempo transcurrido para el objetivo: " & .Obtained & " de " & .Amount
'                    End If
'                End With
'
'                ' Npc dest
'                If .NpcDest <> "" Then
'                    sInfo = sInfo & vbCrLf & "Retirar recompensa con el npc " & .NpcDest
'                End If
'            End With
'        End If
'    End With
'
'    txtInfo.Text = sInfo

    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadQuestInfo de frmQuests.frm")
End Sub

Private Sub tmrMinutos_Timer()
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Adds a minute to all timed quests, in order to keep it updated
'***************************************************
On Error GoTo ErrHandler
  
    
   ' Dim QuestSlot As Long
'    Dim Update As Boolean
'    Dim StageSlot As Byte
'
'    Dim CurrQuestSlot As Byte
'    CurrQuestSlot = SelectedQuestSlot
'
'    For QuestSlot = 1 To MAX_USER_QUESTS
'
'        With QuestList(QuestSlot)
'
'            With .Time
'                If .Amount <> 0 Then
'                    .Obtained = .Obtained + 1
'                    Update = True
'                End If
'            End With
'
'            If .NumStages <> 0 Then
'                With .Stages(.NumStages).Time
'                    If .Amount <> 0 Then
'                        .Obtained = .Obtained + 1
'                        Update = True
'                    End If
'                End With
'            End If
'        End With
'
'        ' If current quest time is updated, do  it in form too.
'        If QuestSlot = CurrQuestSlot And Update Then
'            StageSlot = SelectedStageSlot
'
'            If StageSlot <> 0 Then
'                Call LoadQuestInfo(QuestSlot, StageSlot)
'            End If
'        End If
'
'        Update = False
'
'    Next QuestSlot

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub tmrMinutos_Timer de frmQuests.frm")
End Sub

Private Sub cmdRecompensa_Click()
    
On Error GoTo ErrHandler
  
    Dim slot As Byte
    slot = SelectedQuestSlot
    If slot = 0 Then Exit Sub

    Call WriteRequestQuestReward(slot)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cmdRecompensa_Click de frmQuests.frm")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MirandoPanelQuest = False
End Sub

Public Sub CheckUpdateNeeded(ByVal QuestSlot As Byte)
On Error GoTo ErrHandler
  

    Dim slot As Byte
    slot = SelectedQuestSlot
    If slot <> QuestSlot Then Exit Sub

    Dim StageSlot As Byte
    StageSlot = SelectedStageSlot
    
    If StageSlot <> 0 Then
        Call LoadQuestInfo(StageSlot)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CheckUpdateNeeded de frmQuests.frm")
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
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmQuests.frm")
End Sub

Function Color_TreeView(TreeView As TreeView, color As Long) As Boolean
On Error GoTo ErrHandler
  
    Color_TreeView = SendMessage(TreeView.hwnd, TVM_SETBKCOLOR, 0, ByVal color)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Color_TreeView de frmQuests.frm")
End Function

Private Sub trvMisiones_Click()
On Error GoTo ErrHandler
    If trvMisiones.SelectedItem Is Nothing Then
        'cmdAceptar.enabled = False
        Exit Sub
    End If
    
    If Left(trvMisiones.SelectedItem.key, 1) = "C" Then
        'cmdAceptar.enabled = True
        Call LoadQuestInfo(mid$(CStr(trvMisiones.SelectedItem.key), 2))
    Else
        'cmdAceptar.enabled = False
        Exit Sub
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub trvMisiones_Click de frmQuests.frm")
End Sub

