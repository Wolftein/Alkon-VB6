VERSION 5.00
Begin VB.Form frmComerciar 
   BackColor       =   &H80000013&
   BorderStyle     =   0  'None
   ClientHeight    =   7290
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6930
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MousePointer    =   99  'Custom
   ScaleHeight     =   486
   ScaleMode       =   0  'User
   ScaleWidth      =   462
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer tmInv 
      Enabled         =   0   'False
      Interval        =   120
      Left            =   6480
      Top             =   6870
   End
   Begin VB.TextBox cantidad 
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
      Left            =   3195
      TabIndex        =   6
      Text            =   "1"
      Top             =   6540
      Width           =   570
   End
   Begin VB.PictureBox picInvUser 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3840
      Left            =   3960
      ScaleHeight     =   256
      ScaleMode       =   0  'User
      ScaleWidth      =   162
      TabIndex        =   5
      Top             =   1965
      Width           =   2430
   End
   Begin VB.PictureBox picInvNpc 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3840
      Left            =   600
      ScaleHeight     =   256
      ScaleMode       =   0  'User
      ScaleWidth      =   162
      TabIndex        =   4
      Top             =   1965
      Width           =   2430
   End
   Begin VB.Image imgCross 
      Height          =   195
      Left            =   6195
      MouseIcon       =   "frmComerciar.frx":0000
      MousePointer    =   99  'Custom
      Tag             =   "1"
      Top             =   495
      Width           =   195
   End
   Begin VB.Image imgVender 
      Height          =   375
      Left            =   3855
      MouseIcon       =   "frmComerciar.frx":030A
      MousePointer    =   99  'Custom
      Tag             =   "1"
      Top             =   6060
      Width           =   2475
   End
   Begin VB.Image imgComprar 
      Height          =   375
      Left            =   660
      MouseIcon       =   "frmComerciar.frx":045C
      MousePointer    =   99  'Custom
      Tag             =   "1"
      Top             =   6060
      Width           =   2475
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
      Left            =   3510
      TabIndex        =   3
      Top             =   1335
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
      Index           =   3
      Left            =   3510
      TabIndex        =   2
      Top             =   1050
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
      Index           =   1
      Left            =   2160
      TabIndex        =   1
      Top             =   1050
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
      Index           =   0
      Left            =   2160
      TabIndex        =   0
      Top             =   720
      Width           =   75
   End
End
Attribute VB_Name = "frmComerciar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.11.6
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
'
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
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez



Option Explicit

Private clsFormulario As clsFormMovementManager

Public LastIndex1 As Integer
Public LastIndex2 As Integer
Public LasActionBuy As Boolean
Private ClickNpcInv As Boolean

Private cBotonVender As clsGraphicalButton
Private cBotonComprar As clsGraphicalButton
Private cBotonCruz As clsGraphicalButton

' WithEvents not allowed in arrays.
Private WithEvents dragNPCInventory As clsGraphicalInventory
Attribute dragNPCInventory.VB_VarHelpID = -1
Private WithEvents dragUserInventory As clsGraphicalInventory
Attribute dragUserInventory.VB_VarHelpID = -1

Public LastButtonPressed As clsGraphicalButton

Private Sub dragNPCInventory_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                      ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    InvComUsu.DragFinish
InvComNpc.DragFinish

    If moveType = eMoveType.InventoryToTarget Then
        Call imgVender_Click
    End If
    
    Me.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragNPCInventory_dragDone de frmComerciar.frm")
End Sub

Private Sub dragUserInventory_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                       ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    InvComUsu.DragFinish
InvComNpc.DragFinish
    Select Case moveType
      '  Case eMoveType.Inventory
        '    Call Protocol.WriteMoveItem(originalSlot, newSlot, eMoveType.Inventory)
        
        Case eMoveType.InventoryToTarget
            Call imgComprar_Click
    End Select
    
    Me.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragUserInventory_dragDone de frmComerciar.frm")
End Sub

Private Sub dragUserInventory_updateSlotInfo(ByVal nSlot As Integer)
    ' Current slot.
On Error GoTo ErrHandler
  
    Call picInvUser_Click
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragUserInventory_updateSlotInfo de frmComerciar.frm")
End Sub

Private Sub cantidad_Change()
    If Val(cantidad.text) < 1 Then
On Error GoTo ErrHandler
  
        cantidad.text = 1
    End If
    
    If Val(cantidad.text) > MAX_INVENTORY_OBJS Then
        cantidad.text = MAX_INVENTORY_OBJS
    End If
    
    If ClickNpcInv Then
        If InvComNpc.SelectedItem <> 0 Then
            'El precio, cuando nos venden algo, lo tenemos que redondear para arriba.
            Label1(1).Caption = "Precio: " & CalculateSellPrice(NPCInventory(InvComNpc.SelectedItem).Valor, Val(cantidad.text))  'No mostramos numeros reales
        End If
    Else
        If InvComUsu.SelectedItem <> 0 Then
            Label1(1).Caption = "Precio: " & CalculateBuyPrice(Inventario.Valor(InvComUsu.SelectedItem), Val(cantidad.text))  'No mostramos numeros reales
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cantidad_Change de frmComerciar.frm")
End Sub

Private Sub cantidad_KeyPress(KeyAscii As Integer)
    If (KeyAscii <> 8) Then
On Error GoTo ErrHandler
  
        If (KeyAscii <> 6) And (KeyAscii < 48 Or KeyAscii > 57) Then
            KeyAscii = 0
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cantidad_KeyPress de frmComerciar.frm")
End Sub

Private Sub Form_Load()

    ' Handles Form movement (drag and drop).
On Error GoTo ErrHandler
  
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me, , False
    
    Set dragUserInventory = InvComUsu
    Set dragNPCInventory = InvComNpc
    
    Set dragUserInventory = InvComNpc
    Set dragNPCInventory = InvComUsu
    
    'Cargamos la interfase
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaComercio.jpg")
    
    Call LoadButtons
    tmInv.Enabled = True

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmComerciar.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    Set cBotonVender = New clsGraphicalButton
    Set cBotonComprar = New clsGraphicalButton
    Set cBotonCruz = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton
    
    
    Call cBotonVender.Initialize(imgVender, GrhPath & "BotonComercioVender.jpg", _
                                    GrhPath & "BotonComercioVenderRollover.jpg", _
                                    GrhPath & "BotonComercioVenderClick.jpg", Me)

    Call cBotonComprar.Initialize(imgComprar, GrhPath & "BotonComercioComprar.jpg", _
                                    GrhPath & "BotonComercioComprarRollover.jpg", _
                                    GrhPath & "BotonComercioComprarClick.jpg", Me)

    Call cBotonCruz.Initialize(imgCross, GrhPath & "BotonComercioSalir.jpg", _
                                    GrhPath & "BotonComercioSalirRollover.jpg", _
                                    GrhPath & "BotonComercioSalirClick.jpg", Me)


  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmComerciar.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

''
' Calculates the selling price of an item (The price that a merchant will sell you the item)
'
' @param objValue Specifies value of the item.
' @param objAmount Specifies amount of items that you want to buy
' @return   The price of the item.

Private Function CalculateSellPrice(ByRef objValue As Single, ByVal objAmount As Long) As Double
'*************************************************
'Author: Marco Vanotti (MarKoxX)
'Last modified: 19/08/2008
'Last modify by: Franco Zeoli (Noich)
'*************************************************
    On Error GoTo Error
    'We get a Single value from the server, when vb uses it, by approaching, it can diff with the server value, so we do (Value * 100000) and get the entire part, to discard the unwanted floating values.
    CalculateSellPrice = CCur(objValue * 1000000) / 1000000 * objAmount
    
    Exit Function
Error:
    MsgBox Err.Description, vbExclamation, "Error: " & Err.Number
End Function
''
' Calculates the buying price of an item (The price that a merchant will buy you the item)
'
' @param objValue Specifies value of the item.
' @param objAmount Specifies amount of items that you want to buy
' @return   The price of the item.
Private Function CalculateBuyPrice(ByRef objValue As Single, ByVal objAmount As Long) As Long
'*************************************************
'Author: Marco Vanotti (MarKoxX)
'Last modified: 19/08/2008
'Last modify by: Franco Zeoli (Noich)
'*************************************************
    On Error GoTo Error
    'We get a Single value from the server, when vb uses it, by approaching, it can diff with the server value, so we do (Value * 100000) and get the entire part, to discard the unwanted floating values.
    CalculateBuyPrice = Fix(CCur(objValue * 1000000) / 1000000 * objAmount)
    
    Exit Function
Error:
    MsgBox Err.Description, vbExclamation, "Error: " & Err.Number
End Function

Private Sub Form_Unload(Cancel As Integer)
    Set dragNPCInventory = Nothing
On Error GoTo ErrHandler
  
    Set dragUserInventory = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Unload de frmComerciar.frm")
End Sub

Private Sub imgComprar_Click()
    ' Debe tener seleccionado un item para comprarlo.
On Error GoTo ErrHandler
  
    If InvComNpc.SelectedItem = 0 Then Exit Sub
    
    If Not IsNumeric(cantidad.text) Or cantidad.text = 0 Then Exit Sub
    
    Call Audio.PlayWave(SND_CLICK)
    
    LasActionBuy = True
    If UserGLD >= CalculateSellPrice(NPCInventory(InvComNpc.SelectedItem).Valor, Val(cantidad.text)) Then
        Call WriteCommerceBuy(InvComNpc.SelectedItem, Val(cantidad.text))
    Else
        Call AddtoRichTextBox(frmMain.RecTxt(0), "No tienes suficiente oro.", 2, 51, 223, 1, 1, , eMessageType.Info)
        Exit Sub
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgComprar_Click de frmComerciar.frm")
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Call WriteCommerceEnd

End Sub

Private Sub imgCross_Click()
On Error GoTo ErrHandler
  
    Call dragNPCInventory.Release
    Call dragUserInventory.Release
    
    Set dragNPCInventory = Nothing
    Set dragUserInventory = Nothing
    
    Call WriteCommerceEnd
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCross_Click de frmComerciar.frm")
End Sub

Private Sub imgVender_Click()
    ' Debe tener seleccionado un item para comprarlo.
On Error GoTo ErrHandler
  
    If InvComUsu.SelectedItem = 0 Then Exit Sub
    
    If Not IsNumeric(cantidad.text) Or cantidad.text = 0 Then Exit Sub
    
    Call Audio.PlayWave(SND_CLICK)
    
    LasActionBuy = False

    Call WriteCommerceSell(InvComUsu.SelectedItem, Val(cantidad.text))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgVender_Click de frmComerciar.frm")
End Sub

Private Sub picInvNpc_Click()
    If dragNPCInventory.Dragging Then Exit Sub
On Error GoTo ErrHandler
  
    
    Dim ItemSlot As Byte
    
    ItemSlot = InvComNpc.SelectedItem
    If ItemSlot = 0 Then Exit Sub
    
    ClickNpcInv = True
    InvComUsu.DeselectItem
    
    Label1(0).Caption = NPCInventory(ItemSlot).Name
    Label1(1).Caption = "Precio: " & CalculateSellPrice(NPCInventory(ItemSlot).Valor, Val(cantidad.text)) 'No mostramos numeros reales
    
    If NPCInventory(ItemSlot).Amount <> 0 Then
    
        Select Case NPCInventory(ItemSlot).OBJType
            Case eObjType.otWeapon
                Label1(2).Caption = "Máx Golpe:" & NPCInventory(ItemSlot).MaxHit
                Label1(3).Caption = "Mín Golpe:" & NPCInventory(ItemSlot).MinHit
                Label1(2).Visible = True
                Label1(3).Visible = True
            Case eObjType.otArmadura, eObjType.otCasco, eObjType.otEscudo
                Label1(2).Caption = "Máx Defensa:" & NPCInventory(ItemSlot).MaxDef
                Label1(3).Caption = "Mín Defensa:" & NPCInventory(ItemSlot).MinDef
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
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picInvNpc_Click de frmComerciar.frm")
End Sub

Private Sub picInvNpc_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Public Function getCount() As Long
On Error GoTo ErrHandler
  
    getCount = cantidad.text
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getCount de frmComerciar.frm")
End Function
Private Sub picInvUser_Click()
On Error GoTo ErrHandler
  
    If dragUserInventory.Dragging Then Exit Sub
    
    Dim ItemSlot As Byte
    
    ItemSlot = InvComUsu.SelectedItem
    
    If ItemSlot = 0 Then Exit Sub
    
    ClickNpcInv = False
    InvComNpc.DeselectItem
    
    Label1(0).Caption = Inventario.ItemName(ItemSlot)
    Label1(1).Caption = "Precio: " & CalculateBuyPrice(Inventario.Valor(ItemSlot), Val(cantidad.text)) 'No mostramos numeros reales
    
    If Inventario.Amount(ItemSlot) <> 0 Then
    
        Select Case Inventario.OBJType(ItemSlot)
            Case eObjType.otWeapon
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
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picInvUser_Click de frmComerciar.frm")
End Sub

Private Sub picInvUser_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub tmInv_Timer()
On Error GoTo ErrHandler
    InvComUsu.DrawInventory
    InvComNpc.DrawInventory
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub tmInv_Timer de frmComerciar.frm")
End Sub
