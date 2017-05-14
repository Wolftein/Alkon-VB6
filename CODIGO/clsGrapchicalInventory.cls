VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsGraphicalInventory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'*****************************************************
'Graphical inventory for ORE 0.4.1
'Designed and implemented by Juan Martín Sotuyo Dodero (Maraxus)
'juansotuyo@hotmail.com
'*****************************************************

'**************************************************************************
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'(at your option) any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'Affero General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'**************************************************************************

Option Explicit

Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long

Private DDex As Cls_DDEx
Private curIcon As StdPicture
Private invFont As tFuente
Private isDraging As Boolean
Private InventoryOffset As Long             'Number of lines we scrolled down from topmost
Private InvSelectedItem As Long             'Currently selected item

Private ownTilePixelWidth As Integer
Private ownTilePixelHeight As Integer
Private startdX As Integer
Private startdY As Integer

Private ShowValue As Boolean
Private ValueFormated As Boolean

Private ImgContainer As Boolean

Private slotDragged As Integer

Private dragAndDropOn As Boolean

Private Inventory() As Inventory    'User's inventory

Public WithEvents InventoryWindow As PictureBox    'Placeholder where to render the inventory
Attribute InventoryWindow.VB_VarHelpID = -1

Public Event dragDone(ByVal originalSlot As Integer, ByVal newSlot As Integer, _
                      ByVal moveType As eMoveType)
Public Event updateSlotInfo(ByVal nSlot As Integer)

Private acrFloatingItem(0 To 32, 0 To 32) As Long
Public dropInventory As clsGraphicalInventory
Private hdcScreen As Long
Private inventoryMoveType As eMoveType
Private pixelArray As clsPixelArray
Private nInventoryX As Integer
Private nInventoryY As Integer

#If ConMenuesConextuales = 1 Then
    Dim ItemMenu As Menu    'Menu to be shown as pop up
#End If

Private Type POINTAPI
    X As Long
    Y As Long
End Type


Private Sub Class_Initialize()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'
'***************************************************
On Error GoTo ErrHandler
  
isDraging = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Class_Initialize de clsGrapchicalInventory.cls")
End Sub

Private Sub Class_Terminate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'
'***************************************************
On Error GoTo ErrHandler
  
    DDex.Termina
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Class_Terminate de clsGrapchicalInventory.cls")
End Sub

Public Sub ScrollInventory(ByVal Up As Boolean)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 14/01/2010
'Scrolls the graphical inventory up / down
'14/01/2010: ZaMa - Now redraws inventory only if needed
'***************************************************
On Error GoTo ErrHandler
  

    'Only move if there is something to show up /down
    If CanScroll(Up) Then
        InventoryOffset = InventoryOffset + IIf(Up, 1, -1)
        
        'Redraw the inventory if needed
        DrawInventory
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ScrollInventory de clsGrapchicalInventory.cls")
End Sub

Public Function CanScroll(ByVal Up As Boolean)
'***************************************************
'Author: ZaMa
'Last Modify Date: 14/01/2010
'Determines wether inventory can be scrolled up / down
'***************************************************
On Error GoTo ErrHandler
  
    If Up Then
        CanScroll = (InventoryOffset + (InventoryWindow.ScaleHeight \ ownTilePixelHeight)) * _
                    (InventoryWindow.ScaleWidth \ ownTilePixelWidth) < UBound(Inventory)
    Else
        CanScroll = InventoryOffset > 0
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanScroll de clsGrapchicalInventory.cls")
End Function

Public Sub SelectGold()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Sets the gold as the currently selected item
'***************************************************
On Error GoTo ErrHandler
  
    Dim prevSelectedItem As Long
    
    'Store preivously selected item
    prevSelectedItem = InvSelectedItem
    
    'Select the gold
    InvSelectedItem = FLAGORO
    
    'Redraw old item to deselect it
    If prevSelectedItem <> FLAGORO Then
        Call DrawInventorySlot(prevSelectedItem)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SelectGold de clsGrapchicalInventory.cls")
End Sub

Public Sub DeselectItem()
'***************************************************
'Author: ZaMa
'Last Modify Date: 30/11/2009
'Deselect the currently selected item
'***************************************************
On Error GoTo ErrHandler
  
    If InvSelectedItem = 0 Then Exit Sub
    
    Dim ClearSlot As Byte
    
    ClearSlot = InvSelectedItem
    
    'Select nothing
    InvSelectedItem = 0
    
    'Redraw old item to deselect it
    Call DrawInventorySlot(ClearSlot)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DeselectItem de clsGrapchicalInventory.cls")
End Sub

Public Sub ChangeSlotItemAmount(ByVal slot As Byte, ByVal Amount As Long)
'***************************************************
'Author: ZaMa
'Created Date: 30/11/2009
'Last Modify Date: 09/12/2009 (Budi)
'Change the amount of the required item, and update the slot.
'***************************************************
On Error GoTo ErrHandler
  
    
    Inventory(slot).Amount = Amount
    
    'Update Amount
    Call DrawInventorySlot(slot)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ChangeSlotItemAmount de clsGrapchicalInventory.cls")
End Sub

Public Function Dragging() As Boolean
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 28/10/2014
'Return True if an item is being dragged. False otherwise.
'***************************************************
On Error GoTo ErrHandler
  
    Dragging = CBool(slotDragged)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Dragging de clsGrapchicalInventory.cls")
End Function

Public Property Get SelectedItem() As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the selected item index
'***************************************************
    SelectedItem = InvSelectedItem
End Property

Public Property Get MaxHit(ByVal slot As Byte) As Integer
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the max hit of the selected item
'***************************************************
    MaxHit = Inventory(slot).MaxHit
End Property

Public Property Get MinHit(ByVal slot As Byte) As Integer
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the min hit of the selected item
'***************************************************
    MinHit = Inventory(slot).MinHit
End Property

Public Property Get MaxDef(ByVal slot As Byte) As Integer
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the defense of the selected item
'***************************************************
    MaxDef = Inventory(slot).MaxDef
End Property

Public Property Get MinDef(ByVal slot As Byte) As Integer
'***************************************************
'Author: Budi
'Last Modify Date: 02/1209
'Retrieves the defense of the selected item
'***************************************************
    MinDef = Inventory(slot).MinDef
End Property

Public Property Get GrhIndex(ByVal slot As Byte) As Integer
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the grh index of the selected item
'***************************************************
    GrhIndex = Inventory(slot).GrhIndex
End Property

Public Property Get Valor(ByVal slot As Byte) As Single
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the value of the selected item
'***************************************************
    Valor = Inventory(slot).Valor
End Property

Public Property Get Amount(ByVal slot As Byte) As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the selected item's amount
'***************************************************
    If slot = FLAGORO Then
        Amount = UserGLD
    ElseIf slot >= LBound(Inventory) And slot <= UBound(Inventory) Then
        Amount = Inventory(slot).Amount
    End If
End Property

Public Property Get ObjIndex(ByVal slot As Byte) As Integer
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the selected item's object index
'***************************************************
    ObjIndex = Inventory(slot).ObjIndex
End Property

Public Property Get OBJType(ByVal slot As Byte) As Integer
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the selected item's object type
'***************************************************
    OBJType = Inventory(slot).OBJType
End Property

Public Property Get ItemName(ByVal slot As Byte) As String
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves the selected item's name
'***************************************************
    ItemName = Inventory(slot).Name
End Property

Public Property Get Equipped(ByVal slot As Byte) As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Retrieves True if the item at the given pos is eqiupped
'***************************************************
    Equipped = Inventory(slot).Equipped
End Property

Public Property Get canUse(ByVal indexSlot As Byte) As Boolean
'Autor: G Toyz
'Fecha: 5/17 (mm/aa)
    canUse = Inventory(indexSlot).canUse
End Property

Public Property Get MaxObjs() As Byte
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modify Date: 09/16/09
'Retrieves the capacity of the Inventory
'***************************************************
    MaxObjs = UBound(Inventory)
End Property

Public Property Get UsableHeight() As Long
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'The inventory usable height (where an item might be), in pixels.
'***************************************************
    UsableHeight = MaxObjs / 5 * ownTilePixelHeight
End Property

Public Property Get Height() As Long
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'The inventory height, in pixels.
'***************************************************
    Height = InventoryWindow.ScaleHeight
End Property

Public Property Get Width() As Long
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'The inventory width, in pixels.
'***************************************************
    Width = InventoryWindow.ScaleWidth
End Property

Public Property Get Left() As Long
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'The inventory X position, in pixels.
'***************************************************
    Left = InventoryWindow.Left
End Property

Public Property Get Top() As Long
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'The inventory Y position, in pixels.
'***************************************************
    Top = InventoryWindow.Top
End Property

Public Sub SetMaxObjs(ByVal MaxObjs As Byte)
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modify Date: 09/16/09
'Set the capacity of the Inventary
'***************************************************
On Error GoTo ErrHandler
  
    If UBound(Inventory) = MaxObjs Then Exit Sub
    
    ReDim Preserve Inventory(1 To MaxObjs) As Inventory
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetMaxObjs de clsGrapchicalInventory.cls")
End Sub

Public Sub ToggleShowValue(ByVal bShow As Boolean)
'***************************************************
'Author: ZaMa
'Last Modify Date: 11/12
'Indicates if the amount of the items in the inventory is shown
'***************************************************
On Error GoTo ErrHandler
  
    ShowValue = bShow
    
    Dim slot As Integer
    ' Update Inventory
    For slot = 1 To Me.MaxObjs
        DrawInventorySlot (slot)
    Next slot
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ToggleShowValue de clsGrapchicalInventory.cls")
End Sub

Public Sub ClearAllSlots()
'***************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Clear All Slots.
'***************************************************
On Error GoTo ErrHandler
  

    Dim slot As Long
    For slot = 1 To Me.MaxObjs
        Call SetItem(slot, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, vbNullString, 0, True)
    Next slot

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ClearAllSlots de clsGrapchicalInventory.cls")
End Sub

Public Sub SetItem(ByVal slot As Byte, ByVal eOBJIndex As Integer, ByVal eAmount As Long, ByVal eEquipped As Byte, _
    ByVal eGrhIndex As Integer, ByVal eObjType As Integer, ByVal eMaxHit As Integer, ByVal eMinHit As Integer, _
    ByVal MaxDef As Integer, ByVal MinDef As Integer, ByVal eValor As Single, ByVal eName As String, _
    ByVal MaxAmount As Long, ByVal canUse As Boolean)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 12/04/06
'Sets all data for a given inventory slot
'***************************************************
On Error GoTo ErrHandler
  
    If slot < 1 Or slot > UBound(Inventory) Then Exit Sub
    
    With Inventory(slot)
        .Amount = eAmount
        .MaxDef = MaxDef
        .MinDef = MinDef
        .Equipped = eEquipped
        .GrhIndex = eGrhIndex
        .MaxHit = eMaxHit
        .MinHit = eMinHit
        .Name = eName
        .ObjIndex = eOBJIndex
        .OBJType = eObjType
        .Valor = eValor
        .MaxAmount = MaxAmount
        .canUse = canUse
    End With
    
    'If InventoryWindow.Visible = False Then InventoryWindow.Visible = True
    
    'Render inventory slot (we don't need to render the whole inventory)
    Call DrawInventorySlot(slot)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetItem de clsGrapchicalInventory.cls")
End Sub

Private Function ClickItem(ByVal X As Long, ByVal Y As Long) As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Selects the item clicked if it's valid and return's it's index
'***************************************************
On Error GoTo ErrHandler
  
    Dim TempItem As Long
    Dim temp_x As Long
    Dim temp_y As Long
    
    temp_x = X \ ownTilePixelWidth
    temp_y = Y \ ownTilePixelHeight
    
    TempItem = temp_x + (temp_y + InventoryOffset) * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1
    
    'Make sure it's within limits
    If TempItem > 0 And TempItem <= UBound(Inventory) Then
        'Make sure slot isn't empty
        If Inventory(TempItem).GrhIndex Then
            ClickItem = TempItem
        Else
            ClickItem = 0
        End If
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ClickItem de clsGrapchicalInventory.cls")
End Function

Public Sub DrawInventory()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Renders the inventory to the given PictureBox
'***************************************************
On Error GoTo ErrHandler
  
    Dim loopc As Long
    Dim SrcRect As RECT
    Dim TempRect As RECT
    Dim destRect As RECT
    Dim boxRect As RECT
    
    If InventoryWindow Is Nothing Then
        Exit Sub
    End If

    With TempRect
        .Bottom = InventoryWindow.Height
        .Right = InventoryWindow.Width
    End With
    
    With destRect
        .Bottom = ownTilePixelHeight
        .Right = ownTilePixelWidth
    End With
    
      With boxRect
        .Left = 32
        .Top = 0
        .Bottom = 32
        .Right = 64
    End With
    
    'Clear the inventory window
    
    DDex.LimpiarPantalla
    
    'Clear the slot area
    'Call InvSurface.BltColorFill(TempRect, InventoryWindow.BackColor)
    'Debug.Print InvSelectedItem
    For loopc = InventoryOffset * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1 To UBound(Inventory)
    'For loopc = 1 To UBound(Inventory)
    
        If Inventory(loopc).GrhIndex Then
            'Get source rect
            With SrcRect
                .Left = GrhData(Inventory(loopc).GrhIndex).sX
                .Top = GrhData(Inventory(loopc).GrhIndex).sY
                .Right = .Left + ownTilePixelWidth
                .Bottom = .Top + ownTilePixelHeight
            End With
                        
            If Not Inventory(loopc).canUse Then
                Call DDex.SetDrawEffect(RENDER_EFFECTS.REDSCALE)
            End If
            'Render the item grh and the amount
            'InvSurface.SetForeColor vbWhite
            'InvSurface.BltFast destRect.Left + startdX, destRect.Top + startdY, SurfaceDB.Surface(GrhData(Inventory(loopc).GrhIndex).FileNum), SrcRect, DDBLTFAST_WAIT
            DDex.DBGrafico GrhData(Inventory(loopc).GrhIndex).FileNum, destRect.Left + startdX, destRect.Top + startdY, SrcRect
            
            Call DDex.SetDrawEffect(RENDER_EFFECTS.Custom)
            
            'InvSurface.DrawText destRect.Left + startdX / 2, destRect.Top + startdY / 2, Inventory(loopc).Amount, False
            DDex.DBTexto Inventory(loopc).Amount, destRect.Left + startdX / 2, destRect.Top + startdY / 2, DDEXColors.White, invFont
            'If equipped we render "E"
            If Inventory(loopc).Equipped Then
                'InvSurface.SetForeColor vbYellow
                'InvSurface.DrawText destRect.Left + 20, destRect.Top + 20, "E", False
                DDex.DBTexto "E", destRect.Left + 20, destRect.Top + 20, DDEXColors.Yellow, invFont
            End If
            
            'Render a box around the selected item
            If InvSelectedItem = loopc Then
                If ImgContainer Then
                    'InvSurface.SetForeColor vbGreen
                    'InvSurface.setDrawStyle DrawStyleConstants.vbDot
                    'InvSurface.DrawBox destRect.Left, destRect.Top, destRect.Left + ownTilePixelWidth, destRect.Top + ownTilePixelHeight
                    'DDex.DbCajaEx destRect.Left, destRect.Top, CLng(ownTilePixelWidth), CLng(ownTilePixelHeight), DDEXColors.Green
                    'DDex.DBGrafico 2, destRect.Left, destRect.Top, boxRect
                    DDex.DbCaja destRect.Left, destRect.Top, destRect.Right - destRect.Left, destRect.Bottom - destRect.Top, DDEXColors.White
                End If
            End If
        End If
        
        'Render the item to the Inventory Window
        With destRect
            'Check if we have reached the right end of the inventory picturebox
            If .Left = (InventoryWindow.ScaleWidth - (InventoryWindow.ScaleWidth Mod ownTilePixelWidth) - ownTilePixelWidth) Then
                .Left = 0
                .Right = ownTilePixelWidth
                .Bottom = .Bottom + ownTilePixelHeight
                .Top = .Top + ownTilePixelHeight + 1
            Else
                .Left = .Left + ownTilePixelWidth
                .Right = .Right + ownTilePixelWidth
            End If
        End With
    Next loopc

    'Call bufferInvSurface.BltFast(0, 0, InvSurface, TempRect, DDBLTFAST_WAIT)
    'Call InvSurface.BltToDC(InventoryWindow.hdc, TempRect, TempRect)
    DDex.MostrarPantalla
    
    'If dragAndDropOn And Dragging Then
    '    Call DrawFloatingItem(slotDragged, nInventoryX, nInventoryY)
    'End If
    
    'Call InventoryWindow.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawInventory de clsGrapchicalInventory.cls")
End Sub

Private Sub InventoryWindow_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 27/07/04
'Implements the mouse move event of the inventory picture box
'Displays a ToolTip of the item under the mouse
'***************************************************
On Error GoTo ErrHandler
  
    Dim temp_x As Integer
    Dim temp_y As Integer
    Dim TempItem As Integer
    
    If Button = vbRightButton Then
        nInventoryX = X
        nInventoryY = Y
    Else
        'Exit if it got outside the control's area
        If X < 0 Or Y < 0 Or X > Me.Width Or Y > Me.UsableHeight Then Exit Sub
        
        temp_x = X \ ownTilePixelWidth
        temp_y = Y \ ownTilePixelHeight
        
        TempItem = temp_x + (temp_y + InventoryOffset) * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1
    
        If TempItem <= UBound(Inventory) Then
            InventoryWindow.ToolTipText = Inventory(TempItem).Name
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InventoryWindow_MouseMove de clsGrapchicalInventory.cls")
End Sub
Private Sub InventoryWindow_DragDrop(source As Control, X As Single, Y As Single)
    Dim temp_x As Integer
    Dim temp_y As Integer
    Dim TempItem As Integer
On Error GoTo ErrHandler
  
    Dim nDropSlot As Integer
        
    temp_x = X \ ownTilePixelWidth
            temp_y = Y \ ownTilePixelHeight
        
            nDropSlot = temp_x + (temp_y + InventoryOffset) * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1
            
            
            If InvSelectedItem <= MaxObjs Then
            If source.hwnd = InventoryWindow.hwnd Then
            
                    If nDropSlot <> slotDragged Then
                        InvSelectedItem = nDropSlot
                        
                        Call Me.RaiseDragDoneEvent(slotDragged, nDropSlot, eMoveType.Inventory)
                        
                    End If
                    
                    
            End If
            If Not dropInventory Is Nothing Then
            
            If source.hwnd = dropInventory.InventoryWindow.hwnd Then
                       Call dropInventory.RaiseDragDoneEvent(slotDragged, nDropSlot, eMoveType.InventoryToTarget)
 End If
 End If
                    'Call dropInventory.RaiseDragDoneEvent(slotDragged, nDropSlot, moveType)
                slotDragged = 0
            End If
    isDraging = False
        InventoryWindow.DragMode = 0
        ' Keep previous item if nothing selected.
        'If InvSelectedItem = 0 Or InvSelectedItem > MaxObjs Then
        '    InvSelectedItem = prevSelItem
        'End If

If Not LastDragDrop Is Nothing Then
    LastDragDrop.DragFinish
End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InventoryWindow_DragDrop de clsGrapchicalInventory.cls")
End Sub
Public Sub DragFinish()
On Error GoTo ErrHandler
  
isDraging = False
        InventoryWindow.DragMode = 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DragFinish de clsGrapchicalInventory.cls")
End Sub
Private Sub InventoryWindow_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim temp_x As Integer
    Dim temp_y As Integer
    Dim TempItem As Integer
On Error GoTo ErrHandler
  
    Dim utilEx As Cls_UtilEx
    Dim bb() As Byte
    Me.DragFinish
        InventoryWindow_MouseUp MouseButtonConstants.vbLeftButton, 0, X, Y
        If Button = vbRightButton Then
           temp_x = X \ ownTilePixelWidth
          temp_y = Y \ ownTilePixelHeight
        
            TempItem = temp_x + (temp_y + InventoryOffset) * (Me.Width \ ownTilePixelWidth) + 1
            
            If DragAllowed(TempItem) Then
                slotDragged = TempItem
                isDraging = True
               Set utilEx = New Cls_UtilEx
               Set LastDragDrop = Me
               
               Call GetImageFromNum(GrhData(Inventory(slotDragged).GrhIndex).FileNum, bb)
                Set curIcon = utilEx.ByteArrayToIcon(bb())
                 Set InventoryWindow.DragIcon = curIcon
                 InventoryWindow.Drag
            End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InventoryWindow_MouseDown de clsGrapchicalInventory.cls")
End Sub

Private Function DragAllowed(ByVal nSlot As Integer) As Boolean
'***************************************************
'Author: D'Artagnan (based on Budi's code)
'Last Modification: 18/08/2014
'Return True when D&D is allowed at the specified slot. False otherwise.
'***************************************************
On Error GoTo ErrHandler
  
    Dim upperLeftSlot As Integer
    
    upperLeftSlot = InventoryOffset * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1
    
    If nSlot > (UBound(Inventory) - 1) Then
        DragAllowed = False
    Else
        DragAllowed = IIf(nSlot >= upperLeftSlot And nSlot <= MaxObjs, Inventory(nSlot).GrhIndex, False)
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DragAllowed de clsGrapchicalInventory.cls")
End Function

Private Sub DrawFloatingItem(ByVal slot As Integer, ByVal X As Integer, ByVal Y As Integer)
'***************************************************
'Author: Ignacio Mariano Tirabasso (Budi)
'Last Modify Date: 18/08/14 (D'Artagnan)
'Renders a floating item
'18/08/14: D'Artagnan - Code rewritten completely.
'***************************************************
    'If Not DragAllowed(Slot) Then Exit Sub
On Error GoTo ErrHandler
  
    
    Dim nItemX As Long, nItemY As Long
    Dim nOffsetX As Long, nOffsetY As Long
    Dim ptScreen As POINTAPI
    
    Static aptPreviousPos(0 To 32, 0 To 32) As POINTAPI
    Static acrPreviousColor(0 To 32, 0 To 32) As Long
    
    If hdcScreen = 0 Then
        hdcScreen = GetDC(0)
        
        ' Delete data from previous dragged item.
        Erase aptPreviousPos
        Erase acrPreviousColor
        
        Set pixelArray = New clsPixelArray
        Call pixelArray.LoadDC(hdcScreen)
    End If
    
    ' Delete previous data
    For nItemX = 0 To 32
        For nItemY = 0 To 32
            If aptPreviousPos(nItemX, nItemY).X > 0 Then
                Call pixelArray.SetPixel(aptPreviousPos(nItemX, nItemY).X, _
                                         aptPreviousPos(nItemX, nItemY).Y, _
                                         acrPreviousColor(nItemX, nItemY))
            End If
        Next nItemY
    Next nItemX
    
    nOffsetX = InventoryWindow.Parent.ScaleX( _
        InventoryWindow.Parent.Left, vbTwips, vbPixels) + InventoryWindow.Left + 1
    nOffsetY = InventoryWindow.Parent.ScaleY( _
        InventoryWindow.Parent.Top, vbTwips, vbPixels) + InventoryWindow.Top + 1
    
    ' Draw floating item
    For nItemX = 0 To 32
        For nItemY = 0 To 32
            If acrFloatingItem(nItemX, nItemY) > 0 Then
                ptScreen.X = nOffsetX + nItemX + X
                ptScreen.Y = nOffsetY + nItemY + Y
    
                aptPreviousPos(nItemX, nItemY) = ptScreen
                acrPreviousColor(nItemX, nItemY) = pixelArray.GetPixel(ptScreen.X, ptScreen.Y)
    
                Call pixelArray.SetPixel(ptScreen.X, ptScreen.Y, acrFloatingItem(nItemX, nItemY))
            End If
        Next nItemY
    Next nItemX
    
    If dropInventory Is Nothing Then
        ' Update inventory widget.
        Call pixelArray.Refresh(nOffsetX, nOffsetY, InventoryWindow.ScaleWidth, _
                                InventoryWindow.ScaleHeight)
    Else
        ' Update parent window.
        Call pixelArray.Refresh(nOffsetX - InventoryWindow.Left, nOffsetY - InventoryWindow.Top, _
                                InventoryWindow.Parent.ScaleWidth, InventoryWindow.Parent.ScaleHeight)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawFloatingItem de clsGrapchicalInventory.cls")
End Sub

Private Sub LoadFloatingItem(ByVal nSlot As Integer)
'***************************************************
'Author: D'Artagnan
'Last Modification: 18/08/2014
'Load a floating item. Call this before using DrawFloatingItem().
'***************************************************
On Error GoTo ErrHandler
  
    Dim X As Long, Y As Long
    Dim crCurPixelColor As Long
    Dim itemPixelArray As clsPixelArray
    
    ' Item graphic surface.
    Dim Surface As DirectDrawSurface7
    Dim hdcSurface As Long
    
    If Not DragAllowed(nSlot) Then Exit Sub
    
    ' Create item surface.
    Set Surface = SurfaceDB.Surface(CLng(GrhData(Inventory(nSlot).GrhIndex).FileNum))
    hdcSurface = Surface.GetDC
    
    ' Load pixel data.
    Set itemPixelArray = New clsPixelArray
    Call itemPixelArray.LoadDC(hdcSurface)
    
    For X = 0 To 32
        For Y = 0 To 32
            ' Read pixel.
            crCurPixelColor = itemPixelArray.GetPixel(X, Y)
            ' Store data.
            acrFloatingItem(X, Y) = crCurPixelColor
        Next Y
    Next X
    
    ' Release resources.
    Call Surface.ReleaseDC(hdcSurface)
    Set itemPixelArray = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadFloatingItem de clsGrapchicalInventory.cls")
End Sub

Private Sub DeleteFloatingItem()
'***************************************************
'Author: D'Artagnan
'Last Modification: 28/10/2014
'Remove floating item, update inventory and free resources.
'***************************************************
On Error GoTo ErrHandler
  
    Call DrawInventory
    
    If hdcScreen <> 0 Then
        'Call ReleaseDC(0, hdcScreen)
        hdcScreen = 0
    End If
    
    Set pixelArray = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DeleteFloatingItem de clsGrapchicalInventory.cls")
End Sub

Private Sub DrawInventorySlot(ByVal slot As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 12/04/06
'Renders a inventory slot to the given PictureBox
'***************************************************
On Error GoTo ErrHandler
  
Exit Sub
    Dim destRect As RECT
    Dim SrcRectSlot As RECT
    
    Dim upperLeftSlot As Integer
    upperLeftSlot = InventoryOffset * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1
    
    'If not in renderable area we exit
    If slot < upperLeftSlot Then Exit Sub
    
    With destRect
        .Top = ((slot - upperLeftSlot) \ (InventoryWindow.ScaleWidth \ ownTilePixelWidth)) * ownTilePixelHeight
        .Left = ((slot - 1) Mod (InventoryWindow.ScaleWidth \ ownTilePixelWidth)) * ownTilePixelWidth
        .Bottom = .Top + ownTilePixelHeight
        .Right = .Left + ownTilePixelWidth
    End With
    
    'Clear the slot area
    'Call InvSurface.BltColorFill(destRect, InventoryWindow.BackColor)
    
    If Inventory(slot).GrhIndex Then
        'Get source rect
        With SrcRectSlot
            .Left = GrhData(Inventory(slot).GrhIndex).sX
            .Top = GrhData(Inventory(slot).GrhIndex).sY
            .Right = .Left + TilePixelWidth
            .Bottom = .Top + TilePixelHeight
        End With
        
        'Render the item grh and the amount
        'InvSurface.SetForeColor vbWhite
        'InvSurface.BltFast destRect.Left + startdX, destRect.Top + startdY, SurfaceDB.Surface(CLng(GrhData(Inventory(Slot).GrhIndex).FileNum)), SrcRectSlot, DDBLTFAST_WAIT Or DDBLTFAST_NOCOLORKEY
        
        If ShowValue Then
            Dim sValue As String
            
            With Inventory(slot)
                
                sValue = IIf(ValueFormated, Format(.Amount, "#,###,###,###"), .Amount)
                
                If .MaxAmount <> 0 Then
                    sValue = sValue & "/" & IIf(ValueFormated, Format(.MaxAmount, "#,###,###,###"), .MaxAmount)
                End If
                
            End With
            'InvSurface.DrawText destRect.Left + startdX / 2, destRect.Top + startdY / 2, sValue, False
        End If
        
        'If equipped we render "E"
        If Inventory(slot).Equipped Then
         '   InvSurface.SetForeColor vbYellow
        '    InvSurface.DrawText destRect.Left + 20, destRect.Top + 20, "E", False
        End If
        
        'Render a box around the selected item
        If InvSelectedItem = slot Then
            If ImgContainer Then
          '      InvSurface.SetForeColor vbGreen
           '     InvSurface.setDrawStyle DrawStyleConstants.vbDot
            '    InvSurface.DrawBox destRect.Left, destRect.Top, destRect.Left + ownTilePixelWidth, destRect.Top + ownTilePixelHeight
            End If
        End If
    End If
    
    'Render the item to the Inventory Window
    'InvSurface.BltToDC InventoryWindow.hdc, destRect, destRect
    
    'Call InventoryWindow.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawInventorySlot de clsGrapchicalInventory.cls")
End Sub

#If ConMenuesConextuales = 1 Then   'Argument list varies!!!
    Friend Sub Initialize(ByRef ddexConfig As DDEXCFG, ByRef InvPic As PictureBox, ByVal MaxObjs As Byte, ByRef PopUpMenu As Menu)
On Error GoTo ErrHandler
  


#Else   'Argument list varies!!!
    Friend Sub Initialize(ByRef ddexConfig As DDEXCFG, ByRef InvPic As PictureBox, ByVal MaxObjs As Byte, _
                          Optional ByVal FontSize As Integer = 7, Optional ByVal TileWidth As Integer = 32, _
                          Optional ByVal TileHeight As Integer = 32, Optional ByVal startX As Integer = 0, _
                          Optional ByVal startY As Integer = 0, Optional ByVal bImgContainer As Boolean = True, _
                          Optional ByVal bShowText As Boolean = True, Optional FormatValue As Boolean = False, _
                          Optional ByVal dragAndDrop As Boolean = False, _
                          Optional ByVal moveType As eMoveType, _
                          Optional ByRef dropInventoryL As clsGraphicalInventory)
#End If
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 24/08/14
'Sets the reference to the picture box on which to render the inventory
'03/12/09: I added the optionals args FontSize, TileWidth, TileHeight, startX and startY. (Budi)
'24/08/14: Optional arguments: moveType and dropInventoryL. (D'Artagnan)
'***************************************************
    Set DDex = New Cls_DDEx
    Call DDex.InitFromPlugin(ClientSetup.ddexSelectedPlugin, InvPic.hwnd, "Graficos", ddexConfig)
        
    Set InventoryWindow = InvPic
    ValueFormated = FormatValue
    
    'Set apropiate scale (pixel)
    InventoryWindow.ScaleMode = 3
    'InventoryWindow.Tag = Me
    
    ReDim Inventory(1 To MaxObjs) As Inventory
      
    ownTilePixelHeight = TileHeight
    ownTilePixelWidth = TileWidth
    startdX = startX
    startdY = startY
    
    ImgContainer = bImgContainer
    ShowValue = bShowText
   
    dragAndDropOn = dragAndDrop
    If dragAndDrop Then
        inventoryMoveType = moveType
        Set dropInventory = dropInventoryL
    End If
    DDex.SetGetBytes AddressOf DDEXProxyGetBytes
    
    invFont = ModDDEX.CreateFontInDDEX(DDex, "Verdana", 7, True, False, 255, 255, 255, 255)
    'invFont = DDex.CrearFuente("Verdana", 7, True, False)
    
    If ImgContainer Then _
        InvSelectedItem = ClickItem(1, 1)   'If there is anything there we select the top left item
    
    
#If ConMenuesConextuales = 1 Then
    Set ItemMenu = PopUpMenu
#End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Initialize de clsGrapchicalInventory.cls")
End Sub

Private Sub InventoryWindow_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 24/08/14 (D'Artagnan)
'Implements the mouse up event of the inventory picture box
'Check outs which item was clicked
'24/08/14: D'Artagnan - General drag & drop stuff.
'***************************************************
    'Store previously selected item
On Error GoTo ErrHandler
  
    Dim prevSelItem As Long
    Dim nDropSlot As Long
    Dim temp_x As Long
    Dim temp_y As Long
    
    Dim moveType As eMoveType
    Dim bValidDropInventory As Boolean
    
    temp_x = Me.Left + X
    temp_y = Me.Top + Y
    
    ' There might not be a drop inventory.
    If Not dropInventory Is Nothing Then
        bValidDropInventory = _
            temp_x > dropInventory.Left And temp_x < dropInventory.Left + dropInventory.Width And _
            temp_y > dropInventory.Top And temp_y < dropInventory.Top + dropInventory.UsableHeight
    End If
    
    prevSelItem = InvSelectedItem
    InvSelectedItem = slotDragged
Me.DragFinish
    If 1 = 2 Then
        If dragAndDropOn Then
            If Dragging Then
                If temp_x > Me.Left And temp_x < Me.Left + Me.Width And _
                   temp_y > Me.Top And temp_y < Me.Top + Me.UsableHeight Then
                    ' Drop in the current box.
                    moveType = inventoryMoveType
                ElseIf bValidDropInventory Then
                    ' Drop in a different box.
                    moveType = inventoryMoveType + 2
                Else
                    ' Invalid target.
                    Call DeleteFloatingItem
                    ' Might cause an error, ignore it.
                    On Error Resume Next
                    Call dropInventory.RaiseDragDoneEvent(0, 0, eMoveType.None)  ' Just refresh.
                    slotDragged = 0
                    Exit Sub
                End If
            End If
            
            temp_x = X \ ownTilePixelWidth
            temp_y = Y \ ownTilePixelHeight
        
            nDropSlot = temp_x + (temp_y + InventoryOffset) * (InventoryWindow.ScaleWidth \ ownTilePixelWidth) + 1
            
            Call DeleteFloatingItem
            
            If InvSelectedItem <= MaxObjs Then
                If moveType <= 2 Then
                    If nDropSlot <> slotDragged Then
                        InvSelectedItem = nDropSlot
                        Call Me.RaiseDragDoneEvent(slotDragged, nDropSlot, moveType)
                        
                    End If
                Else
                    Call dropInventory.RaiseDragDoneEvent(slotDragged, nDropSlot, moveType)
                End If
                slotDragged = 0
            End If
        End If
        
        ' Keep previous item if nothing selected.
        If InvSelectedItem = 0 Or InvSelectedItem > MaxObjs Then
            InvSelectedItem = prevSelItem
        End If
    Else
        ' Still dragging item.
        If isDraging Then Exit Sub
        
        'Get the currently clickced item
        InvSelectedItem = ClickItem(CInt(X), CInt(Y))
        
        'Update needed inventory slots
        If prevSelItem <> InvSelectedItem Then
            If prevSelItem <> 0 And prevSelItem <> FLAGORO Then Call DrawInventorySlot(prevSelItem)
            If InvSelectedItem Then Call DrawInventorySlot(InvSelectedItem)
        End If
    End If
    
#If ConMenuesConextuales = 1 Then
    'If it was a right click on the same item we had selected before, show popup menu
    If Button = vbRightButton And prevSelItem = InvSelectedItem Then
        'Show the provided menu as a popup
        Call InventoryWindow.Parent.PopUpMenu(ItemMenu, , X, Y)
    End If
#End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InventoryWindow_MouseUp de clsGrapchicalInventory.cls")
End Sub

Public Sub RaiseDragDoneEvent(ByVal nOriginalSlot As Integer, ByVal nNewSlot As Integer, _
                              ByVal moveType As eMoveType)
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'
'***************************************************
On Error GoTo ErrHandler
  
    RaiseEvent dragDone(nOriginalSlot, nNewSlot, moveType)
    slotDragged = 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RaiseDragDoneEvent de clsGrapchicalInventory.cls")
End Sub

Public Sub RaiseUpdateSlotInfoEvent(ByVal nSlot As Integer)
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'
'***************************************************
On Error GoTo ErrHandler
  
    RaiseEvent updateSlotInfo(nSlot)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RaiseUpdateSlotInfoEvent de clsGrapchicalInventory.cls")
End Sub

Public Sub Release()
'***************************************************
'Author: D'Artagnan
'Last Modify Date: 24/08/14
'This should be called before deleting the reference
'of a class instance (setting its value to Nothing).
'***************************************************
On Error GoTo ErrHandler
  
    Set dropInventory = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Release de clsGrapchicalInventory.cls")
End Sub
