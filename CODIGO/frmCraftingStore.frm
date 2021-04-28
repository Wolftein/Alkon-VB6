VERSION 5.00
Object = "{97FD4A65-A045-4F5C-8C6C-262505F7C013}#6.0#0"; "Argentum.ocx"
Begin VB.Form frmCraftingStore 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "Tienda de Construcción"
   ClientHeight    =   6510
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10470
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   10470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtMaterialsPrice 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   230
      Left            =   8140
      TabIndex        =   6
      Text            =   "0"
      Top             =   2870
      Width           =   1140
   End
   Begin VB.TextBox txtConstructionPrice 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   230
      Left            =   6110
      TabIndex        =   4
      Text            =   "0"
      Top             =   2870
      Width           =   1140
   End
   Begin ArgentumOCX.MyPicture picCraftableItems 
      Height          =   3050
      Left            =   600
      TabIndex        =   0
      Top             =   1870
      Width           =   3890
      _ExtentX        =   6853
      _ExtentY        =   5371
   End
   Begin ArgentumOCX.MyPicture picRequiredMaterials 
      Height          =   875
      Left            =   600
      TabIndex        =   1
      Top             =   5260
      Width           =   3875
      _ExtentX        =   6826
      _ExtentY        =   1535
   End
   Begin ArgentumOCX.MyPicture picItemsToCraft 
      Height          =   875
      Left            =   5510
      TabIndex        =   5
      Top             =   4950
      Width           =   3875
      _ExtentX        =   6826
      _ExtentY        =   1535
   End
   Begin VB.Image imgClose 
      Height          =   330
      Left            =   9960
      Top             =   180
      Width           =   330
   End
   Begin VB.Image imgOpenStoreButton 
      Height          =   525
      Left            =   8280
      Top             =   3600
      Width           =   1230
   End
   Begin VB.Image imgCraftButton 
      Height          =   525
      Left            =   6960
      Top             =   3600
      Width           =   1230
   End
   Begin VB.Image imgAddRecipeToCraftButton 
      Height          =   525
      Left            =   5640
      Top             =   3600
      Width           =   1230
   End
   Begin VB.Image imgCarpentryButton 
      Height          =   525
      Left            =   3240
      Top             =   1080
      Width           =   1230
   End
   Begin VB.Image imgArmadurasButton 
      Height          =   525
      Left            =   1920
      Top             =   1080
      Width           =   1230
   End
   Begin VB.Image imgWeaponsButton 
      Height          =   525
      Left            =   600
      Top             =   1080
      Width           =   1230
   End
   Begin VB.Label lblItemName 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre de Objeto"
      ForeColor       =   &H00FF8080&
      Height          =   255
      Left            =   5880
      TabIndex        =   3
      Top             =   1710
      Width           =   3255
   End
   Begin VB.Label lblWorkerName 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre Trabajador"
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   3360
      TabIndex        =   2
      Top             =   240
      Width           =   3735
   End
End
Attribute VB_Name = "frmCraftingStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private cButtonWeapons As clsGraphicalButton
Private cButtonArmors As clsGraphicalButton
Private cButtonCarpentry As clsGraphicalButton

Private cButtonAddRecipe As clsGraphicalButton
Private cButtonCraft As clsGraphicalButton
Private cButtonOpenStore As clsGraphicalButton

Private cButtonClose As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private cForm As clsFormMovementManager

Public WithEvents InvCraftableItems As clsGraphicalInventory
Attribute InvCraftableItems.VB_VarHelpID = -1
Public WithEvents InvMaterialsRequired As clsGraphicalInventory
Attribute InvMaterialsRequired.VB_VarHelpID = -1

Public WithEvents InvItemsToCraft As clsGraphicalInventory
Attribute InvItemsToCraft.VB_VarHelpID = -1

Private SelectedInventoryType As eInventoryType

Const MAX_ITEMS As Integer = 100
Const MAX_ITEMS_MATERIALS As Integer = 20
Const MAX_ITEMS_TO_CRAFT As Byte = 20
Const MAX_PRICE As Long = 10000000


Private SelectedItemNumber As Integer
Private SelectedRecipeNumber As Integer

Public Enum eInventoryType
    Weapons
    Armors
    Carpenter
End Enum

Dim CustomerMode As Boolean


Public Sub ShowCraftingStoreData()
    'Erase ItemsToCraft

    'ItemsToCraft = Items

    'OwnerName = SetStoreOwnerName
    'StoreType = SetStoreType
    
    lblWorkerName.Caption = CurrentOpenStore.OwnerName
    
End Sub

Private Sub CloseWindow()
    SelectedItemNumber = 0
    SelectedRecipeNumber = 0
    
    Call CleanMetadata
    
    Me.Visible = False
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then Call CloseWindow
End Sub

Private Sub Form_Load()

    Call InitUI
    
    
    Call InitInventories
End Sub

Public Sub InitUI()

    Dim ImgPath As String
    
    'Me.KeyPreview = True

    Set cForm = New clsFormMovementManager
    cForm.Initialize Me, , False
    
    Set LastButtonPressed = New clsGraphicalButton
    
    Set cButtonWeapons = New clsGraphicalButton
    Set cButtonArmors = New clsGraphicalButton
    Set cButtonCarpentry = New clsGraphicalButton
    
    Set cButtonAddRecipe = New clsGraphicalButton
    Set cButtonCraft = New clsGraphicalButton
    Set cButtonOpenStore = New clsGraphicalButton
    
    Set cButtonClose = New clsGraphicalButton
    
    ImgPath = DirInterfaces & SELECTED_UI
    Set Me.Picture = LoadPicture(ImgPath & "VentanaSelfWorker.jpg")
    
    Call cButtonWeapons.Initialize(imgWeaponsButton, ImgPath & "BotonSelfWorker_Armas.jpg", ImgPath & "BotonSelfWorker_Armas.jpg", ImgPath & "BotonSelfWorker_Armas.jpg", Me, ImgPath & "BotonSelfWorker_Armas.jpg")
    Call cButtonArmors.Initialize(imgArmadurasButton, ImgPath & "BotonSelfWorker_Armaduras.jpg", ImgPath & "BotonSelfWorker_Armaduras.jpg", ImgPath & "BotonSelfWorker_Armaduras.jpg", Me, ImgPath & "BotonSelfWorker_Armaduras.jpg")
    Call cButtonCarpentry.Initialize(imgCarpentryButton, ImgPath & "BotonSelfWorker_Carpinteria.jpg", ImgPath & "BotonSelfWorker_Carpinteria.jpg", ImgPath & "BotonSelfWorker_Carpinteria.jpg", Me, ImgPath & "BotonSelfWorker_Carpinteria.jpg")
    
    Call cButtonAddRecipe.Initialize(imgAddRecipeToCraftButton, ImgPath & "BotonSelfWorker_Agregar.jpg", ImgPath & "BotonSelfWorker_Agregar.jpg", ImgPath & "BotonSelfWorker_Agregar.jpg", Me, ImgPath & "BotonSelfWorker_Agregar.jpg")
    Call cButtonCraft.Initialize(imgCraftButton, ImgPath & "BotonSelfWorker_Construir.jpg", ImgPath & "BotonSelfWorker_Construir.jpg", ImgPath & "BotonSelfWorker_Construir.jpg", Me, ImgPath & "BotonSelfWorker_Construir.jpg")
    Call cButtonOpenStore.Initialize(imgOpenStoreButton, ImgPath & "BotonSelfWorker_AbrirTienda.jpg", ImgPath & "BotonSelfWorker_AbrirTienda.jpg", ImgPath & "BotonSelfWorker_AbrirTienda.jpg", Me, ImgPath & "BotonSelfWorker_AbrirTienda.jpg")
    
    Call cButtonClose.Initialize(imgClose, ImgPath & "BotonSelfWorker_Salir.jpg", ImgPath & "BotonSelfWorker_Salir.jpg", ImgPath & "BotonSelfWorker_Salir.jpg", Me, ImgPath & "BotonSelfWorker_Salir.jpg")
    Exit Sub
        
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Public Sub InitInventories()
On Error GoTo ErrHandler

    Set InvCraftableItems = New clsGraphicalInventory
    Set InvMaterialsRequired = New clsGraphicalInventory
    Set InvItemsToCraft = New clsGraphicalInventory
    
    Call InvCraftableItems.Initialize(frmCraftingStore.picCraftableItems, MAX_ITEMS, , , , 10, , , , , True)
    Call InvMaterialsRequired.Initialize(frmCraftingStore.picRequiredMaterials, MAX_ITEMS_MATERIALS, , , , 10, , , , , True)
    
    Call InvItemsToCraft.Initialize(frmCraftingStore.picItemsToCraft, MAX_ITEMS, , , , 10, , , , , True)
            
    Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitInventories de frmCraftingStore.frm")
End Sub

Public Sub SetStoreMode(ByVal IsCustomer As Boolean)
    CustomerMode = IsCustomer
    
    Call InitControls
End Sub

Public Sub InitControls()
On Error GoTo ErrHandler
    
    If CustomerMode Then
        imgWeaponsButton.Visible = False
        imgArmadurasButton.Visible = False
        imgCarpentryButton.Visible = False
        picItemsToCraft.Visible = False
    
        txtConstructionPrice.Enabled = False
        txtMaterialsPrice.Enabled = False
        imgAddRecipeToCraftButton.Visible = False
        imgOpenStoreButton.Visible = False
        
        imgCraftButton.Visible = True
        imgCraftButton.Left = 6600
        
    Else
        imgWeaponsButton.Visible = True
        imgArmadurasButton.Visible = True
        imgCarpentryButton.Visible = True
        
        txtConstructionPrice.Enabled = True
        
        imgCraftButton.Visible = False
        
        imgAddRecipeToCraftButton.Left = 6120
        imgOpenStoreButton.Left = 7560
        
        imgAddRecipeToCraftButton.Visible = True
        imgOpenStoreButton.Visible = False
        lblWorkerName.Visible = False

    End If
        
    Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitControls de frmCraftingStore.frm")
End Sub

Public Sub SetStoreOwnerName(ByRef StoreOwnerName As String)
     lblWorkerName.Caption = CurrentOpenStore.OwnerName
End Sub

Public Sub AddItemToInventory(ByVal ItemNumber As Integer, ByVal ConstructionPrice As Integer, ByVal Position As Integer)
    If ItemNumber <> 0 Then
        Call InvCraftableItems.SetItem(Position, ItemNumber, _
                        1, False, clsObjs.GetValue("OBJ" & ItemNumber, "GrhIndex"), _
                        0, 0, 0, 0, 0, _
                        ConstructionPrice, clsObjs.GetValue("OBJ" & ItemNumber, "Name"), 0, True)
    End If
End Sub

Public Sub DrawInventories()

    Call InvCraftableItems.DrawInventory
    frmCraftingStore.picCraftableItems.SetFocus
    
End Sub

Public Sub CleanInventories(Optional ByVal CleanItemsToCraft As Boolean = True)
    Call InvCraftableItems.DeselectItem
    Call InvCraftableItems.ClearAllSlots

    Call InvMaterialsRequired.DeselectItem
    Call InvMaterialsRequired.ClearAllSlots
    
    Call ChangeDetailsContainerVisibility(CustomerMode, True)
    
    If CleanItemsToCraft Then
        Call InvItemsToCraft.DeselectItem
        Call InvItemsToCraft.ClearAllSlots
    End If
End Sub

Public Sub CleanMetadata()

    With CurrentOpenStore
        Erase .Items
        .ItemsQty = 0
        .OwnerName = vbNullString
        .OwnerUserIndex = 0
    End With
    
    With WorkerStoreItemsToSell
        Erase .Items
        .ItemsQty = 0
        .OwnerName = vbNullString
        .OwnerUserIndex = 0
    End With

End Sub

Public Sub RefreshInventories()
On Error GoTo ErrHandler
    Dim I As Integer
    
    Call InitInventories
    
    lblWorkerName.Caption = CurrentOpenStore.OwnerName
    
    With CurrentOpenStore
        Dim ItemNumber As Integer
        For I = 1 To UBound(.Items)
            ItemNumber = .Items(I).ItemNumber
            
            If ItemNumber <> 0 Then

                Call InvCraftableItems.SetItem(I, ItemNumber, _
                    1, False, clsObjs.GetValue("OBJ" & ItemNumber, "GrhIndex"), _
                    0, 0, 0, 0, 0, _
                    .Items(I).ConstructionPrice, clsObjs.GetValue("OBJ" & ItemNumber, "Name"), 0, True)
                    
            End If
        Next I
    End With
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RefreshInventories de frmCraftingStore.frm")
End Sub

Private Sub imgClose_Click()
    Call CloseWindow
End Sub

Private Sub imgAddRecipeToCraftButton_Click()
    If SelectedItemNumber <= 0 Or SelectedRecipeNumber <= 0 Then Exit Sub
    
    Call AddRecipeToCraftingList(SelectedRecipeNumber, SelectedItemNumber, CLng(txtConstructionPrice.text), CLng(txtMaterialsPrice.text))
End Sub

Private Sub imgArmadurasButton_Click()
    Call DrawBlacksmithArmors
End Sub

Private Sub imgCarpentryButton_Click()
    Call DrawCarpenterItems
End Sub

Private Sub imgCraftButton_Click()
    If SelectedItemNumber <= 0 Or SelectedRecipeNumber <= 0 Then Exit Sub
    
    Call WriteWorkerStore_CraftItem(InvCraftableItems.SelectedItem)
End Sub

Private Sub imgOpenStoreButton_Click()
    Call WriteWorkerStore_Create(WorkerStoreItemsToSell)
    Call CleanInventories(True)
    Call CleanMetadata
    
    Me.Visible = False
End Sub

Private Sub imgWeaponsButton_Click()
    Call DrawBlacksmithWeapons
End Sub

Private Sub picCraftableItems_Click()
        
    Call InvMaterialsRequired.DeselectItem
    Call InvMaterialsRequired.ClearAllSlots
    
    txtConstructionPrice.Visible = True
    txtMaterialsPrice.Visible = True
    lblItemName.Visible = True
        
    If InvCraftableItems.SelectedItem < 1 Then
        imgCraftButton.Enabled = False
        
        txtConstructionPrice.text = 0
        txtMaterialsPrice.text = 0
        lblItemName.Caption = vbNullString
        
        Call ChangeDetailsContainerVisibility(CustomerMode, False)
        
        SelectedItemNumber = 0
        SelectedRecipeNumber = 0
        
        Exit Sub
    End If
        
    Call ChangeDetailsContainerVisibility(CustomerMode, True)
    
    imgCraftButton.Enabled = True
        
    Dim I As Integer
    
    Dim SelectedObjNumber As Integer
    Dim IteratingObjNumber As Integer
    
    Dim ObjList As tCurrentOpenStore
    
    If CustomerMode Then
        ObjList = CurrentOpenStore
    Else
        Select Case SelectedInventoryType
            Case eInventoryType.Weapons
                ObjList = CraftingStoreWeapons
            Case eInventoryType.Armors
                ObjList = CraftingStoreArmors
            Case eInventoryType.Carpenter
                ObjList = CraftingStoreCarpentry
        End Select
    
    End If
    
    SelectedObjNumber = ObjList.Items(InvCraftableItems.SelectedItem).ItemNumber
    
    txtConstructionPrice.text = ObjList.Items(InvCraftableItems.SelectedItem).ConstructionPrice
    txtMaterialsPrice.text = ObjList.Items(InvCraftableItems.SelectedItem).MaterialsPrice
    
    lblItemName.Caption = clsObjs.GetValue("OBJ" & SelectedObjNumber, "Name")
    
    ' Set the current selection so we don't have to inspect which bag of items to get the data from.
    SelectedItemNumber = ObjList.Items(InvCraftableItems.SelectedItem).ItemNumber
    SelectedRecipeNumber = ObjList.Items(InvCraftableItems.SelectedItem).RecipeNumber
    
    For I = 1 To ObjList.Items(InvCraftableItems.SelectedItem).MaterialsQty
                
        Debug.Print "Material", I, ObjList.Items(InvCraftableItems.SelectedItem).Materials(I).ItemNumber, ObjList.Items(InvCraftableItems.SelectedItem).Materials(I).Quantity
        With ObjList.Items(InvCraftableItems.SelectedItem).Materials(I)
            
            If .ItemNumber <> 0 Then
    
                Call InvMaterialsRequired.SetItem(I, .ItemNumber, _
                    .Quantity, False, clsObjs.GetValue("OBJ" & .ItemNumber, "GrhIndex"), _
                    0, 0, 0, 0, 0, _
                    0, clsObjs.GetValue("OBJ" & .ItemNumber, "Name"), 0, True)
   
            End If
            
        End With
    Next I
    
    Call InvMaterialsRequired.DrawInventory
    
End Sub


Public Sub DrawBlacksmithWeapons()
    Dim I As Integer
    Call CleanInventories(False)
    
    For I = 1 To CraftingStoreWeapons.ItemsQty
        With CraftingStoreWeapons.Items(I)
            Call AddItemToInventory(.ItemNumber, .ConstructionPrice, I)
        End With
    Next I
    
    SelectedInventoryType = eInventoryType.Weapons
End Sub

Public Sub DrawBlacksmithArmors()
    Dim I As Integer
    Call CleanInventories(False)
    
    For I = 1 To CraftingStoreArmors.ItemsQty
        With CraftingStoreArmors.Items(I)
            Call AddItemToInventory(.ItemNumber, .ConstructionPrice, I)
        End With
    Next I
    
    SelectedInventoryType = eInventoryType.Armors
End Sub

Public Sub DrawCarpenterItems()
    Dim I As Integer
    Call CleanInventories(False)
    
    For I = 1 To CraftingStoreCarpentry.ItemsQty
        With CraftingStoreCarpentry.Items(I)
            Call AddItemToInventory(.ItemNumber, .ConstructionPrice, I)
        End With
    Next I
    
    SelectedInventoryType = eInventoryType.Carpenter
End Sub


Public Sub AddRecipeToCraftingList(ByVal RecipeNumber As Integer, ByVal ItemNumber As Integer, ByVal CraftingPrice As Long, ByVal MaterialsPrice As Long)
       
    Dim I As Integer
    Dim ItemExists As Boolean

    ' Check if the item already exists and update the crafting price if it does
    If WorkerStoreItemsToSell.ItemsQty > 0 Then
        For I = 1 To WorkerStoreItemsToSell.ItemsQty
            If WorkerStoreItemsToSell.Items(I).ItemNumber = ItemNumber And WorkerStoreItemsToSell.Items(I).RecipeNumber = RecipeNumber Then
                WorkerStoreItemsToSell.Items(I).ConstructionPrice = CraftingPrice
                WorkerStoreItemsToSell.Items(I).MaterialsPrice = MaterialsPrice
                ItemExists = True
                Exit For
            End If
        Next I
    End If
    
    
    If Not ItemExists Then
        WorkerStoreItemsToSell.ItemsQty = WorkerStoreItemsToSell.ItemsQty + 1
        ReDim Preserve WorkerStoreItemsToSell.Items(1 To WorkerStoreItemsToSell.ItemsQty)
            
        With WorkerStoreItemsToSell.Items(WorkerStoreItemsToSell.ItemsQty)
            .ConstructionPrice = CraftingPrice
            .MaterialsPrice = MaterialsPrice
            .ItemNumber = ItemNumber
            .RecipeNumber = RecipeNumber
        End With
    
    End If
    
    
    Call InvItemsToCraft.DeselectItem
    Call InvItemsToCraft.ClearAllSlots

    ' Draw the inventory
    For I = 1 To WorkerStoreItemsToSell.ItemsQty
    
        ' Reuse the variable passed to the function to avoid declaring a new one
        ItemNumber = WorkerStoreItemsToSell.Items(I).ItemNumber
        
        If WorkerStoreItemsToSell.Items(I).ItemNumber > 0 Then
             Call InvItemsToCraft.SetItem(I, ItemNumber, _
                    1, False, clsObjs.GetValue("OBJ" & ItemNumber, "GrhIndex"), _
                    0, 0, 0, 0, 0, _
                    WorkerStoreItemsToSell.Items(I).ConstructionPrice, clsObjs.GetValue("OBJ" & ItemNumber, "Name"), 0, True)
            
        End If
    Next I
    
    If WorkerStoreItemsToSell.ItemsQty > 0 Then imgOpenStoreButton.Visible = True
        
    
    Call InvItemsToCraft.DrawInventory
    
    
End Sub


Private Sub txtConstructionPrice_Change()
    Call ValidateMaxValue(txtConstructionPrice)
End Sub

Public Sub ValidateNumericInput(ByRef KeyAscii As Integer)
    If (KeyAscii <> 8) Then
        If (KeyAscii < 48 Or KeyAscii > 57) Then
            KeyAscii = 0
        End If
    End If
End Sub

Public Sub ValidateMaxValue(ByRef TxtBox As TextBox)
    On Error GoTo ErrHandler
    If Val(TxtBox.text) < 0 Then
        TxtBox.text = 1
    End If
    
    If Val(TxtBox.text) > MAX_PRICE Then
        TxtBox.text = MAX_PRICE
    End If
    
    Exit Sub
    
ErrHandler:
    'If we got here the user may have pasted (Shift + Insert) a REALLY large number, causing an overflow, so we set amount back to 1
    TxtBox.text = MAX_PRICE
End Sub

Private Sub txtConstructionPrice_KeyPress(KeyAscii As Integer)
    Call ValidateNumericInput(KeyAscii)
End Sub

Private Sub txtMaterialsPrice_Change()
    Call ValidateMaxValue(txtMaterialsPrice)
End Sub

Private Sub txtMaterialsPrice_KeyPress(KeyAscii As Integer)
    Call ValidateNumericInput(KeyAscii)
End Sub

Public Sub ChangeDetailsContainerVisibility(ByVal CustomerMode As Boolean, ByVal Visibility As Boolean)
    
    If CustomerMode Then
        imgCraftButton.Visible = Visibility
    Else
        imgAddRecipeToCraftButton.Visible = Visibility
    End If
    
    txtConstructionPrice.Visible = Visibility
    txtMaterialsPrice.Visible = Visibility
        
    lblItemName.Visible = Visibility
    
End Sub
