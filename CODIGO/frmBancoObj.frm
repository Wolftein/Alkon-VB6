VERSION 5.00
Begin VB.Form frmBancoObj 
   BackColor       =   &H80000000&
   BorderStyle     =   0  'None
   ClientHeight    =   7950
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6915
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   ForeColor       =   &H8000000F&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   530
   ScaleMode       =   0  'User
   ScaleWidth      =   461
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer tmInv 
      Enabled         =   0   'False
      Interval        =   12
      Left            =   6420
      Top             =   7440
   End
   Begin VB.TextBox CantidadOro 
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
      Height          =   270
      Left            =   3525
      MaxLength       =   7
      TabIndex        =   7
      Text            =   "1"
      Top             =   1410
      Width           =   1035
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
      Height          =   270
      Left            =   3195
      MaxLength       =   5
      TabIndex        =   6
      Text            =   "1"
      Top             =   3930
      Width           =   615
   End
   Begin VB.PictureBox PicBancoInv 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   3840
      Left            =   540
      ScaleHeight     =   3810
      ScaleWidth      =   2430
      TabIndex        =   4
      Top             =   2400
      Width           =   2460
   End
   Begin VB.PictureBox PicInv 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   3840
      Left            =   4020
      ScaleHeight     =   16.816
      ScaleMode       =   0  'User
      ScaleWidth      =   836.129
      TabIndex        =   3
      Top             =   2400
      Width           =   2460
   End
   Begin VB.Label lblUserGld 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3600
      TabIndex        =   5
      Top             =   945
      Width           =   135
   End
   Begin VB.Image imgDepositarOro 
      Height          =   930
      Left            =   1560
      Tag             =   "0"
      Top             =   945
      Width           =   1050
   End
   Begin VB.Image imgRetirarOro 
      Height          =   765
      Left            =   4695
      Tag             =   "0"
      Top             =   945
      Width           =   945
   End
   Begin VB.Image imgCerrar 
      Height          =   255
      Left            =   6120
      Tag             =   "0"
      Top             =   360
      Width           =   255
   End
   Begin VB.Image imgFlecha 
      Height          =   255
      Index           =   1
      Left            =   3360
      MousePointer    =   99  'Custom
      Top             =   3480
      Width           =   255
   End
   Begin VB.Image imgFlecha 
      Height          =   255
      Index           =   0
      Left            =   3360
      MousePointer    =   99  'Custom
      Top             =   4440
      Width           =   255
   End
   Begin VB.Image CmdMoverBov 
      Height          =   375
      Index           =   1
      Left            =   0
      Top             =   4200
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Image CmdMoverBov 
      Height          =   375
      Index           =   0
      Left            =   0
      Top             =   4560
      Visible         =   0   'False
      Width           =   570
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
      TabIndex        =   2
      Top             =   6990
      Visible         =   0   'False
      Width           =   750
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
      Left            =   2160
      TabIndex        =   1
      Top             =   7245
      Visible         =   0   'False
      Width           =   750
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
      Top             =   6750
      Width           =   750
   End
End
Attribute VB_Name = "frmBancoObj"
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

'[CODE]:MatuX
'
'    Le puse el iconito de la manito a los botones ^_^ y
'   le puse borde a la ventana.
'
'[END]'

'<-------------------------NUEVO-------------------------->
'<-------------------------NUEVO-------------------------->
'<-------------------------NUEVO-------------------------->

Private clsFormulario As clsFormMovementManager

Private cBotonRetirarOro As clsGraphicalButton
Private cBotonDepositarOro As clsGraphicalButton
Private cBotonCerrar As clsGraphicalButton

' WithEvents not allowed in arrays.
Private WithEvents dragBankInventory As clsGraphicalInventory
Attribute dragBankInventory.VB_VarHelpID = -1
Private WithEvents dragUserInventory As clsGraphicalInventory
Attribute dragUserInventory.VB_VarHelpID = -1

Public LastButtonPressed As clsGraphicalButton

Public LasActionBuy As Boolean
Public LastIndex1 As Integer
Public LastIndex2 As Integer
Public NoPuedeMover As Boolean

Private Sub dragBankInventory_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                       ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    Select Case moveType
        
        Case eMoveType.InventoryToTarget
            imgFlecha_Click (1)
    End Select
    
    Me.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragBankInventory_dragDone de frmBancoObj.frm")
End Sub

Private Sub dragBankInventory_updateSlotInfo(ByVal nSlot As Integer)
    ' Current slot.
On Error GoTo ErrHandler
  
    Call PicBancoInv_Click
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragBankInventory_updateSlotInfo de frmBancoObj.frm")
End Sub

Private Sub dragUserInventory_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                       ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    Select Case moveType
        
        Case eMoveType.InventoryToTarget
            imgFlecha_Click (0)
    End Select
    
    Me.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragUserInventory_dragDone de frmBancoObj.frm")
End Sub

Private Sub dragUserInventory_updateSlotInfo(ByVal nSlot As Integer)
    ' Current slot.
On Error GoTo ErrHandler
  
    Call PicInv_Click
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragUserInventory_updateSlotInfo de frmBancoObj.frm")
End Sub

Private Sub cantidad_Change()

On Error GoTo ErrHandler
  
    If Val(cantidad.text) < 1 Then
        cantidad.text = 1
    End If
    
    If Val(cantidad.text) > MAX_INVENTORY_OBJS Then
        cantidad.text = MAX_INVENTORY_OBJS
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cantidad_Change de frmBancoObj.frm")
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
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub cantidad_KeyPress de frmBancoObj.frm")
End Sub

Private Sub CantidadOro_Change()
    If Val(CantidadOro.text) < 1 Then
On Error GoTo ErrHandler
  
        cantidad.text = 1
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CantidadOro_Change de frmBancoObj.frm")
End Sub

Private Sub CantidadOro_KeyPress(KeyAscii As Integer)
    If (KeyAscii <> 8) Then
On Error GoTo ErrHandler
  
        If (KeyAscii <> 6) And (KeyAscii < 48 Or KeyAscii > 57) Then
            KeyAscii = 0
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CantidadOro_KeyPress de frmBancoObj.frm")
End Sub

Private Sub Form_Load()
    ' Handles Form movement (drag and drop).
On Error GoTo ErrHandler
  
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me, , False

    ' Inventories.
    Set dragBankInventory = InvBanco(1)
    Set dragUserInventory = InvBanco(0)
    
    If Not dragBankInventory Is Nothing Then Set dragUserInventory.dropInventory = dragBankInventory
    If Not dragUserInventory Is Nothing Then Set dragBankInventory.dropInventory = dragUserInventory
    
    'Cargamos la interfase
    Me.Picture = LoadPicture(App.path & "\Graficos\Boveda.jpg")
    
    Call LoadButtons
    tmInv.Enabled = True
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmBancoObj.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  

    Dim GrhPath As String
    
    GrhPath = DirGraficos
    CmdMoverBov(1).Picture = LoadPicture(App.path & "\Graficos\FlechaSubirObjeto.jpg")
    CmdMoverBov(0).Picture = LoadPicture(App.path & "\Graficos\FlechaBajarObjeto.jpg")
    
    Set cBotonRetirarOro = New clsGraphicalButton
    Set cBotonDepositarOro = New clsGraphicalButton
    Set cBotonCerrar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton


    Call cBotonDepositarOro.Initialize(imgDepositarOro, "", GrhPath & "BotonDepositaOroApretado.jpg", GrhPath & "BotonDepositaOroApretado.jpg", Me)
    Call cBotonRetirarOro.Initialize(imgRetirarOro, "", GrhPath & "BotonRetirarOroApretado.jpg", GrhPath & "BotonRetirarOroApretado.jpg", Me)
    Call cBotonCerrar.Initialize(imgCerrar, "", GrhPath & "xPrendida.bmp", GrhPath & "xPrendida.bmp", Me)
    
    imgFlecha(0).MouseIcon = picMouseIcon
    imgFlecha(1).MouseIcon = picMouseIcon
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmBancoObj.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandler
  
    Set dragBankInventory = Nothing
    Set dragUserInventory = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Unload de frmBancoObj.frm")
End Sub

Private Sub imgFlecha_Click(Index As Integer)
    
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
    
    If InvBanco(Index).SelectedItem = 0 Then Exit Sub
    
    If Not IsNumeric(cantidad.text) Then Exit Sub
    
    Select Case Index
        Case 0
            LastIndex1 = InvBanco(0).SelectedItem
            LasActionBuy = True
            Call WriteBankExtractItem(InvBanco(0).SelectedItem, cantidad.text)
            
       Case 1
            LastIndex2 = InvBanco(1).SelectedItem
            LasActionBuy = False
            Call WriteBankDeposit(InvBanco(1).SelectedItem, cantidad.text)
    End Select

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgFlecha_Click de frmBancoObj.frm")
End Sub


Private Sub imgDepositarOro_Click()
    Call WriteBankDepositGold(Val(CantidadOro.text))
End Sub

Private Sub imgRetirarOro_Click()
    Call WriteBankExtractGold(Val(CantidadOro.text))
End Sub

Private Sub PicBancoInv_Click()
On Error GoTo ErrHandler
  
    If dragBankInventory.Dragging Then Exit Sub
    
    If InvBanco(0).SelectedItem <> 0 Then
        With UserBancoInventory(InvBanco(0).SelectedItem)
            Label1(0).Caption = .Name
            
            Select Case .OBJType
                Case 2, 32
                    Label1(1).Caption = "Máx Golpe:" & .MaxHit
                    Label1(2).Caption = "Mín Golpe:" & .MinHit
                    Label1(1).Visible = True
                    Label1(2).Visible = True
                    
                Case 3, 16, 17
                    Label1(1).Caption = "Máx Defensa:" & .MaxDef
                    Label1(2).Caption = "Mín Defensa:" & .MinDef
                    Label1(1).Visible = True
                    Label1(2).Visible = True
                    
                Case Else
                    Label1(1).Visible = False
                    Label1(2).Visible = False
                    
            End Select
            
        End With
        
    Else
        Label1(0).Caption = ""
        Label1(1).Visible = False
        Label1(2).Visible = False
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub PicBancoInv_Click de frmBancoObj.frm")
End Sub

Private Sub PicBancoInv_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub

Private Sub PicInv_Click()
On Error GoTo ErrHandler
  
    If dragUserInventory.Dragging Then Exit Sub
        
    If InvBanco(1).SelectedItem <> 0 And InvBanco(1).SelectedItem <= InvBanco(1).MaxObjs Then
        With Inventario
            Label1(0).Caption = .ItemName(InvBanco(1).SelectedItem)
            
            Select Case .OBJType(InvBanco(1).SelectedItem)
                Case eObjType.otWeapon, eObjType.otFlechas
                    Label1(1).Caption = "Máx Golpe:" & .MaxHit(InvBanco(1).SelectedItem)
                    Label1(2).Caption = "Mín Golpe:" & .MinHit(InvBanco(1).SelectedItem)
                    Label1(1).Visible = True
                    Label1(2).Visible = True
                    
                Case eObjType.otCasco, eObjType.otArmadura, eObjType.otEscudo ' 3, 16, 17
                    Label1(1).Caption = "Máx Defensa:" & .MaxDef(InvBanco(1).SelectedItem)
                    Label1(2).Caption = "Mín Defensa:" & .MinDef(InvBanco(1).SelectedItem)
                    Label1(1).Visible = True
                    Label1(2).Visible = True
                    
                Case Else
                    Label1(1).Visible = False
                    Label1(2).Visible = False
                    
            End Select
            
        End With
    Else
        Label1(0).Caption = ""
        Label1(1).Visible = False
        Label1(2).Visible = False
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub PicInv_Click de frmBancoObj.frm")
End Sub

Private Sub PicInv_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub

Private Sub imgCerrar_Click()
    Call CerrarVentana
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub CerrarVentana()
On Error GoTo ErrHandler
  
    Call dragBankInventory.Release
    Call dragUserInventory.Release
    
    Set dragBankInventory = Nothing
    Set dragUserInventory = Nothing
    
    Call WriteBankEnd
    NoPuedeMover = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmBancoObj.frm")
End Sub

Private Sub tmInv_Timer()
    If Not InvBanco(0) Is Nothing Then InvBanco(0).DrawInventory
On Error GoTo ErrHandler
  
    If Not InvBanco(1) Is Nothing Then InvBanco(1).DrawInventory
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub tmInv_Timer de frmBancoObj.frm")
End Sub
