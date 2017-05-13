VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.ocx"
Begin VB.Form frmComerciarUsu 
   BorderStyle     =   0  'None
   ClientHeight    =   8850
   ClientLeft      =   7605
   ClientTop       =   2490
   ClientWidth     =   9975
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   590
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   665
   ShowInTaskbar   =   0   'False
   Begin VB.Timer tmInv 
      Enabled         =   0   'False
      Interval        =   120
      Left            =   3360
      Top             =   4140
   End
   Begin VB.PictureBox picInvOroProp 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   510
      Left            =   3450
      ScaleHeight     =   34
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   66
      TabIndex        =   7
      Top             =   930
      Width           =   990
   End
   Begin VB.TextBox txtAgregar 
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
      Left            =   4500
      TabIndex        =   6
      Text            =   "1"
      Top             =   2295
      Width           =   1035
   End
   Begin VB.PictureBox picInvOroOfertaOtro 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   5610
      ScaleHeight     =   32
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   64
      TabIndex        =   5
      Top             =   5040
      Width           =   960
   End
   Begin VB.PictureBox picInvOfertaOtro 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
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
      Height          =   2880
      Left            =   6975
      ScaleHeight     =   192
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   160
      TabIndex        =   4
      Top             =   5040
      Width           =   2400
   End
   Begin VB.PictureBox picInvOfertaProp 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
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
      Height          =   2880
      Left            =   6960
      ScaleHeight     =   192
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   162
      TabIndex        =   3
      Top             =   930
      Width           =   2430
   End
   Begin VB.TextBox SendTxt 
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
      Height          =   255
      Left            =   495
      MaxLength       =   160
      MultiLine       =   -1  'True
      TabIndex        =   2
      TabStop         =   0   'False
      ToolTipText     =   "Chat"
      Top             =   7965
      Width           =   6060
   End
   Begin VB.PictureBox picInvComercio 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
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
      Height          =   2880
      Left            =   630
      ScaleHeight     =   192
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   162
      TabIndex        =   1
      Top             =   945
      Width           =   2430
   End
   Begin VB.PictureBox picInvOroOfertaProp 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   510
      Left            =   5610
      ScaleHeight     =   34
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   66
      TabIndex        =   0
      Top             =   930
      Width           =   990
   End
   Begin RichTextLib.RichTextBox CommerceConsole 
      Height          =   1620
      Left            =   495
      TabIndex        =   8
      TabStop         =   0   'False
      ToolTipText     =   "Mensajes del servidor"
      Top             =   6030
      Width           =   6075
      _ExtentX        =   10716
      _ExtentY        =   2858
      _Version        =   393217
      BackColor       =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      DisableNoScroll =   -1  'True
      TextRTF         =   $"frmComerciarUsu.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image imgCancelar 
      Height          =   360
      Left            =   480
      Tag             =   "1"
      Top             =   4680
      Width           =   1455
   End
   Begin VB.Image imgRechazar 
      Height          =   360
      Left            =   8220
      Tag             =   "2"
      Top             =   8160
      Width           =   1455
   End
   Begin VB.Image imgConfirmar 
      Height          =   360
      Left            =   7440
      Tag             =   "2"
      Top             =   4080
      Width           =   1455
   End
   Begin VB.Image imgAceptar 
      Height          =   360
      Left            =   6750
      Tag             =   "2"
      Top             =   8160
      Width           =   1455
   End
   Begin VB.Image imgAgregar 
      Height          =   255
      Left            =   4920
      Top             =   1920
      Width           =   255
   End
   Begin VB.Image imgQuitar 
      Height          =   255
      Left            =   4920
      Top             =   2760
      Width           =   255
   End
End
Attribute VB_Name = "frmComerciarUsu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'**************************************************************
' frmComerciarUsu.frm
'
'**************************************************************

'**************************************************************************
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
'**************************************************************************

Option Explicit

Private clsFormulario As clsFormMovementManager

Private cBotonAceptar As clsGraphicalButton
Private cBotonCancelar As clsGraphicalButton
Private cBotonRechazar As clsGraphicalButton
Private cBotonConfirmar As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private Const GOLD_OFFER_SLOT As Byte = INV_OFFER_SLOTS + 1

Private sCommerceChat As String

Private WithEvents dragUsrToConfirm As clsGraphicalInventory
Attribute dragUsrToConfirm.VB_VarHelpID = -1
Private WithEvents dragUsrGoldToConfirm As clsGraphicalInventory
Attribute dragUsrGoldToConfirm.VB_VarHelpID = -1

Private WithEvents dragConfirmToUsrUsr As clsGraphicalInventory
Attribute dragConfirmToUsrUsr.VB_VarHelpID = -1
Private WithEvents dragConfirmToUsrGold As clsGraphicalInventory
Attribute dragConfirmToUsrGold.VB_VarHelpID = -1


Private Sub CancelAllDrags()
On Error GoTo ErrHandler
  
    InvComUsu.DragFinish
    InvOfferComUsu(0).DragFinish
    InvOfferComUsu(1).DragFinish
    InvOroComUsu(0).DragFinish
    InvOroComUsu(1).DragFinish
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CancelAllDrags de frmComerciarUsu.frm")
End Sub
Private Sub dragUsrToConfirm_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                      ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    CancelAllDrags

    If moveType = eMoveType.InventoryToTarget Then
    Call InvOfferComUsu(0).DeselectItem
        Call imgAgregar_Click
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragUsrToConfirm_dragDone de frmComerciarUsu.frm")
End Sub
Private Sub dragUsrGoldToConfirm_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                      ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    CancelAllDrags

    If moveType = eMoveType.InventoryToTarget Then
    InvComUsu.SelectGold
        Call imgAgregar_Click
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragUsrGoldToConfirm_dragDone de frmComerciarUsu.frm")
End Sub
Private Sub dragConfirmToUsrGold_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                      ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    CancelAllDrags

    If moveType = eMoveType.InventoryToTarget Then
        InvOfferComUsu(0).SelectGold
        Call imgQuitar_Click
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragConfirmToUsrGold_dragDone de frmComerciarUsu.frm")
End Sub


Private Sub dragConfirmToUsrUsr_dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                                      ByVal moveType As eMoveType)
On Error GoTo ErrHandler
  
    CancelAllDrags

    If moveType = eMoveType.InventoryToTarget Then
            InvOfferComUsu(1).DeselectItem
        Call imgQuitar_Click
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub dragConfirmToUsrUsr_dragDone de frmComerciarUsu.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandler
  
    Set dragConfirmToUsrUsr = Nothing
    Set dragConfirmToUsrGold = Nothing

    Set dragUsrGoldToConfirm = Nothing
    Set dragUsrToConfirm = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Unload de frmComerciarUsu.frm")
End Sub

Private Sub imgAceptar_Click()
On Error GoTo ErrHandler
  
    If Not cBotonAceptar.IsEnabled Then Exit Sub  ' Deshabilitado
    
    Call WriteUserCommerceOk
    HabilitarAceptarRechazar False
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAceptar_Click de frmComerciarUsu.frm")
End Sub

Private Sub imgAgregar_Click()
   
    ' No tiene seleccionado ningun item
On Error GoTo ErrHandler
  
    If InvComUsu.SelectedItem = 0 Then
        Call PrintCommerceMsg("¡No tienes ningún item seleccionado!", FontTypeNames.FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    ' Numero invalido
    If Not IsNumeric(txtAgregar.text) Then Exit Sub
    
    Dim OfferSlot As Byte
    Dim Amount As Long
    Dim InvSlot As Byte
        
    With InvComUsu
        If .SelectedItem = FLAGORO Then
            If Val(txtAgregar.text) > InvOroComUsu(0).Amount(1) Then
                Call PrintCommerceMsg("¡No tienes esa cantidad!", FontTypeNames.FONTTYPE_FIGHT)
                Exit Sub
            End If
            
            Amount = InvOroComUsu(1).Amount(1) + Val(txtAgregar.text)
    
            ' Le aviso al otro de mi cambio de oferta
            Call WriteUserCommerceOffer(FLAGORO, Val(txtAgregar.text), GOLD_OFFER_SLOT)
            
            ' Actualizo los inventarios
            Call InvOroComUsu(0).ChangeSlotItemAmount(1, InvOroComUsu(0).Amount(1) - Val(txtAgregar.text))
            Call InvOroComUsu(1).ChangeSlotItemAmount(1, Amount)
            
            Call PrintCommerceMsg("¡Agregaste " & Val(txtAgregar.text) & " moneda" & IIf(Val(txtAgregar.text) = 1, "", "s") & " de oro a tu oferta!!", FontTypeNames.FONTTYPE_GUILD)
            
        ElseIf .SelectedItem > 0 Then
             If Val(txtAgregar.text) > .Amount(.SelectedItem) Then
                Call PrintCommerceMsg("¡No tienes esa cantidad!", FontTypeNames.FONTTYPE_FIGHT)
                Exit Sub
            End If
             
            OfferSlot = CheckAvailableSlot(.SelectedItem, Val(txtAgregar.text))
            
            ' Hay espacio o lugar donde sumarlo?
            If OfferSlot > 0 Then
                If IsSecondaryArmour(.ObjIndex(OfferSlot)) Then
                    Call PrintCommerceMsg("No puedes comerciar este ítem.", FontTypeNames.FONTTYPE_TALK)
                    Exit Sub
                End If
                
                Call PrintCommerceMsg("¡Agregaste " & Val(txtAgregar.text) & " " & .ItemName(.SelectedItem) & " a tu oferta!!", FontTypeNames.FONTTYPE_GUILD)
                
                ' Le aviso al otro de mi cambio de oferta
                Call WriteUserCommerceOffer(.SelectedItem, Val(txtAgregar.text), OfferSlot)
                
                ' Actualizo el inventario general de comercio
                Call .ChangeSlotItemAmount(.SelectedItem, .Amount(.SelectedItem) - Val(txtAgregar.text))
                
                Amount = InvOfferComUsu(0).Amount(OfferSlot) + Val(txtAgregar.text)
                
                ' Actualizo los inventarios
                If InvOfferComUsu(0).ObjIndex(OfferSlot) > 0 Then
                    ' Si ya esta el item, solo actualizo su cantidad en el invenatario
                    Call InvOfferComUsu(0).ChangeSlotItemAmount(OfferSlot, Amount)
                Else
                    InvSlot = .SelectedItem
                    ' Si no agrego todo
                    Call InvOfferComUsu(0).SetItem(OfferSlot, .ObjIndex(InvSlot), _
                                                    Amount, 0, .GrhIndex(InvSlot), .OBJType(InvSlot), _
                                                    .MaxHit(InvSlot), .MinHit(InvSlot), .MaxDef(InvSlot), .MinDef(InvSlot), _
                                                    .Valor(InvSlot), .ItemName(InvSlot), 0, .canUse(InvSlot))
                End If
            End If
        End If
    End With
    
    HabilitarConfirmar True
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAgregar_Click de frmComerciarUsu.frm")
End Sub

Private Sub imgCancelar_Click()
    Call WriteUserCommerceEnd
End Sub

Private Sub imgConfirmar_Click()
On Error GoTo ErrHandler
  
    If Not cBotonConfirmar.IsEnabled Then Exit Sub  ' Deshabilitado
    
    HabilitarConfirmar False
    imgAgregar.Visible = False
    imgQuitar.Visible = False
    txtAgregar.Enabled = False
    
    Call PrintCommerceMsg("¡Has confirmado tu oferta! Ya no puedes cambiarla.", FontTypeNames.FONTTYPE_CONSE)
    Call WriteUserCommerceConfirm
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgConfirmar_Click de frmComerciarUsu.frm")
End Sub

Private Sub imgQuitar_Click()
On Error GoTo ErrHandler
  
    Dim Amount As Long

    ' No tiene seleccionado ningun item
    If InvOfferComUsu(0).SelectedItem = 0 Then
        Call PrintCommerceMsg("¡No tienes ningún ítem seleccionado!", FontTypeNames.FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    ' Numero invalido
    If Not IsNumeric(txtAgregar.text) Then Exit Sub

    ' Comparar con el inventario para distribuir los items
    If InvOfferComUsu(0).SelectedItem = FLAGORO Then
        Amount = IIf(Val(txtAgregar.text) > InvOroComUsu(1).Amount(1), InvOroComUsu(1).Amount(1), Val(txtAgregar.text))
        ' Estoy quitando, paso un valor negativo
        Amount = Amount * (-1)
        
        ' No tiene sentido que se quiten 0 unidades
        If Amount <> 0 Then
            ' Le aviso al otro de mi cambio de oferta
            Call WriteUserCommerceOffer(FLAGORO, Amount, GOLD_OFFER_SLOT)
            
            ' Actualizo los inventarios
            Call InvOroComUsu(0).ChangeSlotItemAmount(1, InvOroComUsu(0).Amount(1) - Amount)
            Call InvOroComUsu(1).ChangeSlotItemAmount(1, InvOroComUsu(1).Amount(1) + Amount)
        
            Call PrintCommerceMsg("¡¡Quitaste " & Amount * (-1) & " moneda" & IIf(Val(txtAgregar.text) = 1, "", "s") & " de oro de tu oferta!!", FontTypeNames.FONTTYPE_GUILD)
        End If
    Else
        Amount = IIf(Val(txtAgregar.text) > InvOfferComUsu(0).Amount(InvOfferComUsu(0).SelectedItem), _
                    InvOfferComUsu(0).Amount(InvOfferComUsu(0).SelectedItem), Val(txtAgregar.text))
        ' Estoy quitando, paso un valor negativo
        Amount = Amount * (-1)
        
        ' No tiene sentido que se quiten 0 unidades
        If Amount <> 0 Then
            With InvOfferComUsu(0)
                
                Call PrintCommerceMsg("¡¡Quitaste " & Amount * (-1) & " " & .ItemName(.SelectedItem) & " de tu oferta!!", FontTypeNames.FONTTYPE_GUILD)
    
                ' Le aviso al otro de mi cambio de oferta
                Call WriteUserCommerceOffer(0, Amount, .SelectedItem)
            
                ' Actualizo el inventario general
                Call UpdateInvCom(.ObjIndex(.SelectedItem), Abs(Amount))
                 
                 ' Actualizo el inventario de oferta
                 If .Amount(.SelectedItem) + Amount = 0 Then
                     ' Borro el item
                     Call .SetItem(.SelectedItem, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
                 Else
                     ' Le resto la cantidad deseada
                     Call .ChangeSlotItemAmount(.SelectedItem, .Amount(.SelectedItem) + Amount)
                 End If
            End With
        End If
    End If
    
    ' Si quito todos los items de la oferta, no puede confirmarla
    If Not HasAnyItem(InvOfferComUsu(0)) And _
       Not HasAnyItem(InvOroComUsu(1)) Then HabilitarConfirmar (False)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgQuitar_Click de frmComerciarUsu.frm")
End Sub

Private Sub imgRechazar_Click()
On Error GoTo ErrHandler
  
    If Not cBotonRechazar.IsEnabled Then Exit Sub  ' Deshabilitado
    
    Call WriteUserCommerceReject
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgRechazar_Click de frmComerciarUsu.frm")
End Sub

Private Sub Form_Load()
    ' Handles Form movement (drag and drop).
On Error GoTo ErrHandler
  
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me

    Me.Picture = LoadPicture(DirGraficos & "VentanaComercioUsuario.jpg")
    
    Set InvComUsu.dropInventory = InvOfferComUsu(0)
    Set dragUsrToConfirm = InvComUsu
    
    Set InvOfferComUsu(0).dropInventory = InvComUsu
    Set dragConfirmToUsrUsr = InvOfferComUsu(0)
    
    Set InvOroComUsu(0).dropInventory = InvOroComUsu(1)
    Set dragUsrGoldToConfirm = InvOroComUsu(0)
    
    Set InvOroComUsu(1).dropInventory = InvOroComUsu(0)
    Set dragConfirmToUsrGold = InvOroComUsu(1)
        
    LoadButtons
    
    Call PrintCommerceMsg("> Una vez termines de formar tu oferta, debes presionar en ""Confirmar"", tras lo cual ya no podrás modificarla.", FontTypeNames.FONTTYPE_GUILDMSG)
    Call PrintCommerceMsg("> Luego que el otro usuario confirme su oferta, podrás aceptarla o rechazarla. Si la rechazas, se terminará el comercio.", FontTypeNames.FONTTYPE_GUILDMSG)
    Call PrintCommerceMsg("> Cuando ambos acepten la oferta del otro, se realizará el intercambio.", FontTypeNames.FONTTYPE_GUILDMSG)
    Call PrintCommerceMsg("> Si se intercambian más ítems de los que pueden entrar en tu inventario, es probable que caigan al suelo, así que presta mucha atención a esto.", FontTypeNames.FONTTYPE_GUILDMSG)
    tmInv.Enabled = True
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmComerciarUsu.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  

    Dim GrhPath As String
    GrhPath = DirGraficos
    
    Set cBotonAceptar = New clsGraphicalButton
    Set cBotonConfirmar = New clsGraphicalButton
    Set cBotonRechazar = New clsGraphicalButton
    Set cBotonCancelar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton
    
    Call cBotonAceptar.Initialize(imgAceptar, GrhPath & "BotonAceptarComUsu.jpg", _
                                        GrhPath & "BotonAceptarRolloverComUsu.jpg", _
                                        GrhPath & "BotonAceptarClickComUsu.jpg", Me, _
                                        GrhPath & "BotonAceptarGrisComUsu.jpg", True)
                                    
    Call cBotonConfirmar.Initialize(imgConfirmar, GrhPath & "BotonConfirmarComUsu.jpg", _
                                        GrhPath & "BotonConfirmarRolloverComUsu.jpg", _
                                        GrhPath & "BotonConfirmarClickComUsu.jpg", Me, _
                                        GrhPath & "BotonConfirmarGrisComUsu.jpg", True)
                                        
    Call cBotonRechazar.Initialize(imgRechazar, GrhPath & "BotonRechazarComUsu.jpg", _
                                        GrhPath & "BotonRechazarRolloverComUsu.jpg", _
                                        GrhPath & "BotonRechazarClickComUsu.jpg", Me, _
                                        GrhPath & "BotonRechazarGrisComUsu.jpg", True)
                                        
    Call cBotonCancelar.Initialize(imgCancelar, GrhPath & "BotonCancelarComUsu.jpg", _
                                        GrhPath & "BotonCancelarRolloverComUsu.jpg", _
                                        GrhPath & "BotonCancelarClickComUsu.jpg", Me)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmComerciarUsu.frm")
End Sub

Private Sub Form_LostFocus()
    Me.SetFocus
End Sub


Private Sub picInvComercio_Click()
    Call InvOroComUsu(0).DeselectItem
End Sub

Private Sub picInvComercio_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub picInvOfertaOtro_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub picInvOfertaProp_Click()
    InvOroComUsu(1).DeselectItem
End Sub

Private Sub picInvOfertaProp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub picInvOroOfertaOtro_Click()
    ' No se puede seleccionar el oro que oferta el otro :P
On Error GoTo ErrHandler
  
    InvOroComUsu(2).DeselectItem
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picInvOroOfertaOtro_Click de frmComerciarUsu.frm")
End Sub

Private Sub picInvOroOfertaProp_Click()
    InvOfferComUsu(0).SelectGold
End Sub

Private Sub picInvOroProp_Click()
    InvComUsu.SelectGold
End Sub

Private Sub SendTxt_Change()
'**************************************************************
'Author: Unknown
'Last Modify Date: 03/10/2009
'**************************************************************
On Error GoTo ErrHandler
  
    If Len(SendTxt.text) > 160 Then
        sCommerceChat = "Soy un cheater, avisenle a un gm"
    Else
        'Make sure only valid chars are inserted (with Shift + Insert they can paste illegal chars)
        Dim I As Long
        Dim tempstr As String
        Dim CharAscii As Integer
        
        For I = 1 To Len(SendTxt.text)
            CharAscii = Asc(mid$(SendTxt.text, I, 1))
            If CharAscii >= vbKeySpace And CharAscii <= 250 Then
                tempstr = tempstr & Chr$(CharAscii)
            End If
        Next I
        
        If tempstr <> SendTxt.text Then
            'We only set it if it's different, otherwise the event will be raised
            'constantly and the client will crush
            SendTxt.text = tempstr
        End If
        
        sCommerceChat = SendTxt.text
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendTxt_Change de frmComerciarUsu.frm")
End Sub

Private Sub SendTxt_KeyPress(KeyAscii As Integer)
    If Not (KeyAscii = vbKeyBack) And _
       Not (KeyAscii >= vbKeySpace And KeyAscii <= 250) Then _
        KeyAscii = 0
End Sub

Private Sub SendTxt_KeyUp(KeyCode As Integer, Shift As Integer)
    'Send text
On Error GoTo ErrHandler
  
    If KeyCode = vbKeyReturn Then
        If LenB(sCommerceChat) <> 0 Then Call WriteCommerceChat(sCommerceChat)
        
        sCommerceChat = ""
        SendTxt.text = ""
        KeyCode = 0
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendTxt_KeyUp de frmComerciarUsu.frm")
End Sub

Private Sub tmInv_Timer()
On Error GoTo ErrHandler
  
    InvComUsu.DrawInventory
    InvOfferComUsu(0).DrawInventory
    InvOfferComUsu(1).DrawInventory
    InvOroComUsu(0).DrawInventory
    InvOroComUsu(1).DrawInventory
    InvOroComUsu(2).DrawInventory
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub tmInv_Timer de frmComerciarUsu.frm")
End Sub

Private Sub txtAgregar_Change()
'**************************************************************
'Author: Unknown
'Last Modify Date: 03/10/2009
'**************************************************************
    'Make sure only valid chars are inserted (with Shift + Insert they can paste illegal chars)
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim tempstr As String
    Dim CharAscii As Integer
    
    For I = 1 To Len(txtAgregar.text)
        CharAscii = Asc(mid$(txtAgregar.text, I, 1))
        
        If CharAscii >= 48 And CharAscii <= 57 Then
            tempstr = tempstr & Chr$(CharAscii)
        End If
    Next I
    
    If tempstr <> txtAgregar.text Then
        'We only set it if it's different, otherwise the event will be raised
        'constantly and the client will crush
        txtAgregar.text = tempstr
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtAgregar_Change de frmComerciarUsu.frm")
End Sub

Private Sub txtAgregar_KeyDown(KeyCode As Integer, Shift As Integer)
If Not ((KeyCode >= 48 And KeyCode <= 57) Or KeyCode = vbKeyBack Or _
        KeyCode = vbKeyDelete Or (KeyCode >= 37 And KeyCode <= 40)) Then
On Error GoTo ErrHandler
  
    KeyCode = 0
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtAgregar_KeyDown de frmComerciarUsu.frm")
End Sub

Private Sub txtAgregar_KeyPress(KeyAscii As Integer)
If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = vbKeyBack Or _
        KeyAscii = vbKeyDelete Or (KeyAscii >= 37 And KeyAscii <= 40)) Then
    'txtCant = KeyCode
On Error GoTo ErrHandler
  
    KeyAscii = 0
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtAgregar_KeyPress de frmComerciarUsu.frm")
End Sub

Private Function CheckAvailableSlot(ByVal InvSlot As Byte, ByVal Amount As Long) As Byte
'***************************************************
'Author: ZaMa
'Last Modify Date: 30/11/2009
'Search for an available slot to put an item. If found returns the slot, else returns 0.
'***************************************************
    Dim slot As Long
On Error GoTo Err
    ' Primero chequeo si puedo sumar esa cantidad en algun slot que ya tenga ese item
    For slot = 1 To INV_OFFER_SLOTS
        If InvComUsu.ObjIndex(InvSlot) = InvOfferComUsu(0).ObjIndex(slot) Then
            If InvOfferComUsu(0).Amount(slot) + Amount <= MAX_INVENTORY_OBJS Then
                ' Puedo sumarlo aca
                CheckAvailableSlot = slot
                Exit Function
            End If
        End If
    Next slot
    
    ' No lo puedo sumar, me fijo si hay alguno vacio
    For slot = 1 To INV_OFFER_SLOTS
        If InvOfferComUsu(0).ObjIndex(slot) = 0 Then
            ' Esta vacio, lo dejo aca
            CheckAvailableSlot = slot
            Exit Function
        End If
    Next slot
    Exit Function
Err:
    Debug.Print "Slot: " & slot
End Function

Public Sub UpdateInvCom(ByVal ObjIndex As Integer, ByVal Amount As Long)
On Error GoTo ErrHandler
  
    Dim slot As Byte
    Dim RemainingAmount As Long
    Dim DifAmount As Long
    
    RemainingAmount = Amount
    
    For slot = 1 To MAX_INVENTORY_SLOTS
        
        If InvComUsu.ObjIndex(slot) = ObjIndex Then
            DifAmount = Inventario.Amount(slot) - InvComUsu.Amount(slot)
            If DifAmount > 0 Then
                If RemainingAmount > DifAmount Then
                    RemainingAmount = RemainingAmount - DifAmount
                    Call InvComUsu.ChangeSlotItemAmount(slot, Inventario.Amount(slot))
                Else
                    Call InvComUsu.ChangeSlotItemAmount(slot, InvComUsu.Amount(slot) + RemainingAmount)
                    Exit Sub
                End If
            End If
        End If
    Next slot
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateInvCom de frmComerciarUsu.frm")
End Sub

Public Sub PrintCommerceMsg(ByRef msg As String, ByVal FontIndex As Integer)
On Error GoTo ErrHandler
  
    
    With FontTypes(FontIndex)
        Call AddtoRichTextBox(frmComerciarUsu.CommerceConsole, msg, .red, .green, .blue, .bold, .italic)
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub PrintCommerceMsg de frmComerciarUsu.frm")
End Sub

Public Function HasAnyItem(ByRef Inventory As clsGraphicalInventory) As Boolean
On Error GoTo ErrHandler
  

    Dim slot As Long
    
    For slot = 1 To Inventory.MaxObjs
        If Inventory.Amount(slot) > 0 Then HasAnyItem = True: Exit Function
    Next slot
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HasAnyItem de frmComerciarUsu.frm")
End Function

Public Sub HabilitarConfirmar(ByVal Habilitar As Boolean)
On Error GoTo ErrHandler
  
    Call cBotonConfirmar.EnableButton(Habilitar)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HabilitarConfirmar de frmComerciarUsu.frm")
End Sub

Public Sub HabilitarAceptarRechazar(ByVal Habilitar As Boolean)
On Error GoTo ErrHandler
  
    Call cBotonAceptar.EnableButton(Habilitar)
    Call cBotonRechazar.EnableButton(Habilitar)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HabilitarAceptarRechazar de frmComerciarUsu.frm")
End Sub
