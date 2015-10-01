VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.ocx"
Begin VB.Form frmQuests 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Misiones"
   ClientHeight    =   6930
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7815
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
   ScaleHeight     =   462
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   521
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picRequisitos 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   960
      Left            =   5400
      ScaleHeight     =   64
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   128
      TabIndex        =   11
      Top             =   3360
      Width           =   1920
   End
   Begin VB.TextBox txtRequisitos 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1455
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Top             =   4800
      Width           =   5055
   End
   Begin VB.Timer tmrMinutos 
      Interval        =   60000
      Left            =   7440
      Top             =   0
   End
   Begin VB.CommandButton cmdRecompensa 
      Caption         =   "&Recompensa"
      Enabled         =   0   'False
      Height          =   375
      Left            =   3720
      TabIndex        =   6
      Top             =   6360
      Width           =   1455
   End
   Begin VB.PictureBox picInvQuest 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   960
      Left            =   120
      ScaleHeight     =   64
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   480
      TabIndex        =   3
      Top             =   360
      Width           =   7200
   End
   Begin VB.TextBox txtInfo 
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   3360
      Width           =   4995
   End
   Begin VB.CommandButton cmdCerrar 
      Cancel          =   -1  'True
      Caption         =   "&Cerrar"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6360
      Width           =   1515
   End
   Begin VB.CommandButton cmdAbandonar 
      Caption         =   "&Abandonar"
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   6360
      Width           =   1455
   End
   Begin MSComctlLib.TreeView trvMisiones 
      Height          =   1215
      Left            =   120
      TabIndex        =   10
      Top             =   1800
      Width           =   7185
      _ExtentX        =   12674
      _ExtentY        =   2143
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
      Caption         =   "Requiere"
      Height          =   255
      Index           =   3
      Left            =   5400
      TabIndex        =   12
      Top             =   3120
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Requisitos"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   9
      Top             =   4560
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Descripción"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   7
      Top             =   3120
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "Misiones"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1560
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Inventario"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   2175
   End
End
Attribute VB_Name = "frmQuests"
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

'Mensajes para SendMessage
Private Const TVM_SETBKCOLOR = 4381& 'Establece el BackGround

Private Sub Form_Load()
    Call Load_trvMisiones
End Sub

Private Sub cmdCerrar_Click()
    CerrarVentana
End Sub

Public Sub Load_trvMisiones()
'***************************************************
'Autor: ZaMa
'Last modified: 24/05/20112 by ZaMa
'Loads quests treeview
'***************************************************
    Dim StageSlot As Long
    
    ' Load quests into treeView
    With trvMisiones
        .Nodes.Clear
        
        Dim QuestSlot As Long
        For QuestSlot = 1 To MAX_USER_QUESTS
            If QuestList(QuestSlot).Index <> 0 Then
                .Nodes.Add , , "Q" & QuestSlot, QuestList(QuestSlot).Name
                .Nodes.Item(.Nodes.Count).ForeColor = vbWhite
                .Nodes.Item(.Nodes.Count).BackColor = vbBlack
                
                For StageSlot = 1 To QuestList(QuestSlot).NumStages
                    .Nodes.Add "Q" & QuestSlot, tvwChild, "S" & QuestSlot & "-" & StageSlot, StageSlot & " - " & _
                        QuestList(QuestSlot).Stages(StageSlot).Name
                    .Nodes.Item(.Nodes.Count).ForeColor = vbWhite
                    .Nodes.Item(.Nodes.Count).BackColor = vbBlack
                Next StageSlot
            End If
        Next QuestSlot
    End With

    Color_TreeView trvMisiones, vbBlack

End Sub

Private Sub cmdAbandonar_Click()
    
    Dim Slot As Byte
    Slot = SelectedQuestSlot
    
    'Chequeamos si tiene algun item seleccionado.
    If Slot = 0 Then
        MsgBox "¡Primero debes seleccionar una misión!", vbOKOnly + vbExclamation
        Exit Sub
    End If
    
    If MsgBox("¿Estás seguro que deseas abandonar la misión?", vbYesNo + vbExclamation) = vbYes Then
        'Enviamos el paquete para abandonar la quest
        Call WriteQuestAbandon(Slot)
        txtInfo.Text = ""
    End If
    
End Sub

Private Function SelectedQuestSlot() As Byte
'***************************************************
'Autor: ZaMa
'Last modified: 27/05/20112 by ZaMa
'Returns selected quest slot
'***************************************************
    Dim Slot As Byte
    With trvMisiones
        If .SelectedItem Is Nothing Then Exit Function
        
        If Left$(.SelectedItem.Key, 1) = "Q" Then
            Slot = CByte(mid$(.SelectedItem.Key, 2))
        ElseIf Left$(.SelectedItem.Key, 1) = "S" Then
            Slot = CByte(ReadField(1, mid$(.SelectedItem.Key, 2), Asc("-")))
        End If
    End With
    
    SelectedQuestSlot = Slot
End Function

Private Function SelectedStageSlot() As Byte
'***************************************************
'Autor: ZaMa
'Last modified: 27/05/20112 by ZaMa
'Returns selected stage slot
'***************************************************
    Dim Slot As Byte
    With trvMisiones
        If .SelectedItem Is Nothing Then Exit Function
        
        If Left$(.SelectedItem.Key, 1) = "S" Then
            Slot = CByte(ReadField(2, mid$(.SelectedItem.Key, 2), Asc("-")))
        End If
    End With
    
    SelectedStageSlot = Slot

End Function

Private Sub trvMisiones_NodeClick(ByVal Node As MSComctlLib.Node)
'***************************************************
'Maneja el click del TreeView trvMisiones.
'Last modified: 31/01/2010 by Amraphen
'***************************************************
    Dim QuestSlot As Byte
    QuestSlot = SelectedQuestSlot

    If QuestSlot = 0 Then Exit Sub

    Dim StageSlot As Byte
    StageSlot = SelectedStageSlot
    
    ' Can claim reward if there's no dest npc
    If StageSlot <> 0 Then
        cmdRecompensa.enabled = (LenB(QuestList(QuestSlot).Stages(StageSlot).NpcDest) = 0)
    Else
        cmdRecompensa.enabled = False
    End If
    
    With trvMisiones
        If Left$(.SelectedItem.Key, 1) = "Q" Then
            Dim Counter As Integer
            Dim NodChildren As Integer
            Dim Nod As Node
            
            On Error Resume Next
            .Nodes(1).Expanded = False
            .Nodes(2).Expanded = False
            .Nodes(3).Expanded = False
            .Nodes(4).Expanded = False
            
            .SelectedItem.Expanded = True
        
            Set Nod = .Nodes(.SelectedItem.Index).Child
            
            NodChildren = .Nodes(.SelectedItem.Index).Children - 1
            
            For Counter = 1 To NodChildren
                Set Nod = Nod.Next
            Next Counter
            
            Nod.Selected = True
        End If
        
        StageSlot = SelectedStageSlot
        
        Call LoadQuestInfo(QuestSlot, StageSlot)
    End With

End Sub

Private Sub LoadQuestInfo(ByVal QuestSlot As Byte, ByVal StageSlot As Byte)
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Loads quests details
'***************************************************
    
    Dim sInfo As String
    Dim Counter As Long
    Dim TempSecs As Long
    Dim tempstr As String
    Dim RequireSlot As Byte
    
    ' Limpio inventarios
    invRequisitos.ClearAllSlots
    
    With QuestList(QuestSlot)
        
        ' Quest desc.
        sInfo = "Misión: " & .Desc
        
        ' Quest time
        With .Time
            If .Amount <> 0 Then
                TempSecs = .Obtained
                If TempSecs >= 86400 Then
                    tempstr = TempSecs \ 86400 & IIf(TempSecs < 172800, " Día, ", " Días, ")
                    TempSecs = TempSecs Mod 86400
                End If
                '((TempSecs Mod 86400) \ 3600) & " Horas, " & _
               ' ((TempSecs Mod 86400) Mod 3600) \ 60 & " Minutos, " & _
              '  (((TempSecs Mod 86400) Mod 3600) Mod 60) & " Segundos."
                sInfo = sInfo & vbCrLf & vbCrLf & "Tiempo transcurrido para la misión: " & tempstr & " de " & .Amount
            End If
        End With
        
        If StageSlot <> 0 Then
            
            With .Stages(StageSlot)
                ' Stage desc.
                sInfo = sInfo & vbCrLf & vbCrLf & "Objetivo actual: " & .Desc
                
                ' Required npcs
                If .RequiredNpcs <> 0 Then
                    
                    sInfo = sInfo & vbCrLf & vbCrLf & "Npcs eliminados" & vbCrLf
                
                    For Counter = 1 To .RequiredNpcs
                        With .RequiredNpc(Counter)
                            sInfo = sInfo & .Name & ": " & .Stat.Obtained & "/" & .Stat.Amount & vbCrLf
                        End With
                    Next Counter
                End If
                
                ' Required Objs
                If .RequiredObjs <> 0 Then
                    
                    sInfo = sInfo & vbCrLf & vbCrLf & "Objetos conseguidos" & vbCrLf
                
                    For Counter = 1 To .RequiredObjs
                        With .RequiredObj(Counter)
                            sInfo = sInfo & .Name & ": " & .Stat.Obtained & "/" & .Stat.Amount & vbCrLf
                            RequireSlot = RequireSlot + 1
                            Call invRequisitos.SetItem(RequireSlot, .Index, .Stat.Obtained, 0, _
                                CInt(Val(clsObjs.GetValue("OBJ" & .Index, "GrhIndex"))), 0, 0, 0, 0, 0, 0, .Name, .Stat.Amount)
                        End With
                    Next Counter
                End If
                
                ' Required citizens
                With .RequiredCitizens
                    If .Amount <> 0 Then
                        sInfo = sInfo & vbCrLf & "Ciudadanos eliminados: " & .Obtained & "/" & .Amount
                    End If
                End With
                
                ' Required pks
                With .RequiredPk
                    If .Amount <> 0 Then
                        sInfo = sInfo & vbCrLf & "Criminales eliminados: " & .Obtained & "/" & .Amount
                    End If
                End With
                
                ' Required armies
                With .RequiredArmys
                    If .Amount <> 0 Then
                        sInfo = sInfo & vbCrLf & "Armadas eliminados: " & .Obtained & "/" & .Amount
                    End If
                End With
                
                ' Required citizens
                With .RequiredChaos
                    If .Amount <> 0 Then
                        sInfo = sInfo & vbCrLf & "Caos eliminados: " & .Obtained & "/" & .Amount
                    End If
                End With
            
            
                ' Stage time
                With .Time
                    If .Amount <> 0 Then
                        sInfo = sInfo & vbCrLf & "Tiempo transcurrido para el objetivo: " & .Obtained & " de " & .Amount
                    End If
                End With
                
                ' Npc dest
                If .NpcDest <> "" Then
                    sInfo = sInfo & vbCrLf & "Retirar recompensa con el npc " & .NpcDest
                End If
            End With
        End If
    End With
    
    txtInfo.Text = sInfo
    
End Sub

Private Sub tmrMinutos_Timer()
'***************************************************
'Autor: ZaMa
'Last modified: 29/01/2011 by ZaMa
'Adds a minute to all timed quests, in order to keep it updated
'***************************************************
    
    Dim QuestSlot As Long
    Dim Update As Boolean
    Dim StageSlot As Byte
    
    Dim CurrQuestSlot As Byte
    CurrQuestSlot = SelectedQuestSlot
    
    For QuestSlot = 1 To MAX_USER_QUESTS
        
        With QuestList(QuestSlot)
            
            With .Time
                If .Amount <> 0 Then
                    .Obtained = .Obtained + 1
                    Update = True
                End If
            End With
            
            If .NumStages <> 0 Then
                With .Stages(.NumStages).Time
                    If .Amount <> 0 Then
                        .Obtained = .Obtained + 1
                        Update = True
                    End If
                End With
            End If
        End With
        
        ' If current quest time is updated, do  it in form too.
        If QuestSlot = CurrQuestSlot And Update Then
            StageSlot = SelectedStageSlot
            
            If StageSlot <> 0 Then
                Call LoadQuestInfo(QuestSlot, StageSlot)
            End If
        End If
        
        Update = False
        
    Next QuestSlot
End Sub

Private Sub cmdRecompensa_Click()
    
    Dim Slot As Byte
    Slot = SelectedQuestSlot
    If Slot = 0 Then Exit Sub

    Call WriteRequestQuestReward(Slot)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    MirandoPanelQuest = False
End Sub

Public Sub CheckUpdateNeeded(ByVal QuestSlot As Byte)

    Dim Slot As Byte
    Slot = SelectedQuestSlot
    If Slot <> QuestSlot Then Exit Sub

    Dim StageSlot As Byte
    StageSlot = SelectedStageSlot
    
    If StageSlot <> 0 Then
        Call LoadQuestInfo(QuestSlot, StageSlot)
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub CerrarVentana()
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
End Sub

Function Color_TreeView(TreeView As TreeView, color As Long) As Boolean
    Color_TreeView = SendMessage(TreeView.hwnd, TVM_SETBKCOLOR, 0, ByVal color)
End Function
