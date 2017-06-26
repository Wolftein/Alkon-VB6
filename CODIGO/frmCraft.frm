VERSION 5.00
Begin VB.Form frmCraft 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8295
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   473
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   553
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picItem7 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   36.571
      ScaleMode       =   0  'User
      ScaleWidth      =   36.571
      TabIndex        =   25
      Top             =   6255
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.PictureBox picItem6 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   23
      Top             =   5415
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.PictureBox picItem5 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   16
      Top             =   4575
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.PictureBox picMaterial8 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   5865
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   15
      Top             =   2415
      Width           =   480
   End
   Begin VB.PictureBox picMaterial7 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   4305
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   14
      Top             =   2415
      Width           =   480
   End
   Begin VB.PictureBox picMaterial6 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   5085
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   13
      Top             =   2415
      Width           =   480
   End
   Begin VB.PictureBox picMaterial5 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   5865
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   12
      Top             =   3135
      Width           =   480
   End
   Begin VB.PictureBox picMaterial4 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   4305
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   11
      Top             =   3135
      Width           =   480
   End
   Begin VB.PictureBox picMaterial3 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   4305
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   10
      Top             =   3885
      Width           =   480
   End
   Begin VB.PictureBox picMaterial2 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   5865
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   9
      Top             =   3885
      Width           =   480
   End
   Begin VB.PictureBox picMaterial1 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   5085
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   8
      Top             =   3885
      Width           =   480
   End
   Begin VB.PictureBox picSelItem 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   5085
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   7
      Top             =   3135
      Width           =   480
   End
   Begin VB.PictureBox picItem1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   24
      ScaleMode       =   0  'User
      ScaleWidth      =   24
      TabIndex        =   6
      Top             =   1410
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.VScrollBar Scroll 
      Height          =   5775
      Left            =   120
      TabIndex        =   5
      Top             =   1170
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.PictureBox picItem2 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   4
      Top             =   2205
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.PictureBox picItem3 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   3
      Top             =   3000
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.PictureBox picItem4 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   525
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   2
      Top             =   3795
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.ComboBox cboItemsCiclo 
      BackColor       =   &H80000006&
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
      Height          =   315
      Left            =   6720
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   3240
      Width           =   1335
   End
   Begin VB.TextBox txtCantItems 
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
      Height          =   255
      Left            =   6720
      MaxLength       =   5
      TabIndex        =   0
      Text            =   "1"
      Top             =   2220
      Width           =   1290
   End
   Begin VB.Timer tmInv 
      Enabled         =   0   'False
      Interval        =   120
      Left            =   7320
      Top             =   5160
   End
   Begin VB.Label lblSkills 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   3600
      TabIndex        =   27
      Top             =   5160
      Width           =   3615
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   6
      Left            =   480
      Top             =   6210
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   6
      Left            =   1170
      TabIndex        =   26
      Top             =   6240
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   5
      Left            =   480
      Top             =   5374
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   5
      Left            =   1170
      TabIndex        =   24
      Top             =   5400
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label lblSelItem 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H80000008&
      Height          =   285
      Left            =   4275
      TabIndex        =   22
      Top             =   1920
      Width           =   2100
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   4
      Left            =   1200
      TabIndex        =   21
      Top             =   4560
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   3
      Left            =   1200
      TabIndex        =   20
      Top             =   3840
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   2
      Left            =   1200
      TabIndex        =   19
      Top             =   3000
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   1
      Left            =   1200
      TabIndex        =   18
      Top             =   2160
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label lblItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   495
      Index           =   0
      Left            =   1200
      TabIndex        =   17
      Top             =   1560
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   4
      Left            =   480
      Top             =   4534
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Image imgTab3 
      Height          =   495
      Left            =   5160
      Top             =   360
      Width           =   1815
   End
   Begin VB.Image imgTab2 
      Height          =   495
      Left            =   3240
      Top             =   360
      Width           =   1815
   End
   Begin VB.Image imgTab1 
      Height          =   495
      Left            =   1320
      Top             =   360
      Width           =   1815
   End
   Begin VB.Image picConstruir 
      Height          =   420
      Left            =   4680
      Top             =   6000
      Width           =   1710
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   0
      Left            =   487
      Top             =   1360
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Image picCheckBox 
      Height          =   300
      Left            =   7200
      MousePointer    =   99  'Custom
      Top             =   4230
      Width           =   315
   End
   Begin VB.Image imgCerrar 
      Height          =   240
      Left            =   7920
      Top             =   120
      Width           =   255
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   1
      Left            =   480
      Top             =   2167
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   2
      Left            =   480
      Top             =   2948
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Image imgMarcoItem 
      Height          =   570
      Index           =   3
      Left            =   480
      Top             =   3756
      Visible         =   0   'False
      Width           =   570
   End
End
Attribute VB_Name = "frmCraft"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Formulario unificado del sistema de crafteo, sirve para cualquier estacion de crafteo.
'***************************************************
Option Explicit

Private Enum eStation
    Herreria
    Carpinteria
End Enum

Private Enum eSubStation
    Armas
    Armaduras
    MejorasHerreria
    ObjCarpinteria
    MejorasCarpinteria
End Enum

Private picCheck As Picture
Private picRecuadroItem As Picture

Private UltimaPestania As Byte

Private cPicPestania(0 To 2) As clsGraphicalButton
Private cPicCerrar As clsGraphicalButton
Private cPicConstruir As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private Cargando As Boolean

Private UsarMacro As Boolean

Private Station As Byte
Private SubStation As Byte
Private SelItem As Integer

Private TabType(0 To 2) As Byte

Private clsFormulario As clsFormMovementManager

Private Sub CargarImagenes()
On Error GoTo ErrHandler
  
    Dim ImgPath As String
    Dim Index As Integer
    
    ImgPath = DirInterfaces & SELECTED_UI
    
    Set Me.Picture = LoadPicture(ImgPath & "VentanaCrafteo.jpg")
    
    Set picCheck = LoadPicture(ImgPath & "BotonCheck.jpg")
    
    Set picRecuadroItem = LoadPicture(ImgPath & "MarcoItemsCrafteo.jpg")
    
    For Index = 1 To MAX_LIST_ITEMS
        imgMarcoItem(Index - 1).Picture = picRecuadroItem
    Next Index
    
    Set cPicCerrar = New clsGraphicalButton
    Set cPicConstruir = New clsGraphicalButton
    Set cPicPestania(0) = New clsGraphicalButton
    Set cPicPestania(1) = New clsGraphicalButton
    Set cPicPestania(2) = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton
    
    If Station = eStation.Herreria Then
        Call cPicPestania(0).Initialize(imgTab1, ImgPath & "BotonArmas.jpg", ImgPath & "BotonArmasHover.jpg", ImgPath & "BotonArmasClick.jpg", Me, ImgPath & "BotonArmasDisabled.jpg")
        imgTab1.Visible = True
        TabType(0) = eSubStation.Armas
        Call cPicPestania(1).Initialize(imgTab2, ImgPath & "BotonArmaduras.jpg", ImgPath & "BotonArmadurasHover.jpg", ImgPath & "BotonArmadurasClick.jpg", Me, ImgPath & "BotonArmadurasDisabled.jpg")
        imgTab2.Visible = True
        TabType(1) = eSubStation.Armaduras
        Call cPicPestania(2).Initialize(imgTab3, ImgPath & "BotonMejorar.jpg", ImgPath & "BotonMejorarHover.jpg", ImgPath & "BotonMejorarClick.jpg", Me, ImgPath & "BotonMejorarDisabled.jpg")
        imgTab3.Visible = True
        TabType(2) = eSubStation.MejorasHerreria
    ElseIf Station = eStation.Carpinteria Then
        Call cPicPestania(0).Initialize(imgTab1, ImgPath & "BotonItems.jpg", ImgPath & "BotonItemsHover.jpg", ImgPath & "BotonItemsClick.jpg", Me, ImgPath & "BotonItemsDisabled.jpg")
        imgTab1.Visible = True
        TabType(0) = eSubStation.ObjCarpinteria
        Call cPicPestania(1).Initialize(imgTab2, ImgPath & "BotonMejorar.jpg", ImgPath & "BotonMejorarHover.jpg", ImgPath & "BotonMejorarClick.jpg", Me, ImgPath & "BotonMejorarDisabled.jpg")
        imgTab2.Visible = True
        TabType(1) = eSubStation.MejorasCarpinteria
        imgTab3.Visible = False
    End If
    
    Call cPicCerrar.Initialize(imgCerrar, ImgPath & "BotonCrafteoSalir.jpg", ImgPath & "BotonCrafteoSalirRollover.jpg", ImgPath & "BotonCrafteoSalirClick.jpg", Me, ImgPath & "BotonCrafteoSalirDisabled.jpg")
    Call cPicConstruir.Initialize(picConstruir, ImgPath & "BotonConstruir.jpg", ImgPath & "BotonConstruirHover.jpg", ImgPath & "BotonConstruirClick.jpg", Me, ImgPath & "BotonConstruirDisabled.jpg")

    imgTab1.MouseIcon = picMouseIcon
    imgTab2.MouseIcon = picMouseIcon
    imgTab3.MouseIcon = picMouseIcon
    
    picCheckBox.MouseIcon = picMouseIcon
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarImagenes de frmCraft.frm")
End Sub

Private Sub ConstruirItem()
On Error GoTo ErrHandler
  
    Dim ItemIndex As Integer
    Dim CantItemsCiclo As Integer
    
    If Scroll.Visible = True Then ItemIndex = Scroll.value
    'ItemIndex = ItemIndex + 1
    ItemIndex = SelItem
    
    If UsarMacro Then
        CantItemsCiclo = Val(cboItemsCiclo.text)
        MacroBltIndex = ItemIndex
        MacroStation = SubStation
        frmMain.ActivarMacroTrabajo
    Else
        ' Que cosntruya el maximo, total si sobra no importa, valida el server
        CantItemsCiclo = Val(cboItemsCiclo.List(cboItemsCiclo.ListCount - 1))
    End If
    
    Call WriteInitCrafting(Val(txtCantItems.text), CantItemsCiclo)
    Call WriteCraftItem(SubStation, ItemIndex)

    CerrarVentana

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ConstruirItem de frmCraft.frm")
End Sub

Public Sub Initialize(ByVal nStation As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Inicializa el formulario, en lugar de un form_load, al requerir de parametros.
'***************************************************
On Error GoTo ErrHandler
    Dim MaxConstItem As Integer
    Dim CraftList() As tItemsConstruibles
    Dim I As Integer
    Dim IsInitialized As Boolean
    
    ' Handles Form movement (drag and drop).
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    
    Station = nStation
    SelItem = 0
    
    If Station = eStation.Herreria Then
        SubStation = eSubStation.Armas
        CraftList = ArmasHerrero
    ElseIf Station = eStation.Carpinteria Then
        SubStation = eSubStation.ObjCarpinteria
        CraftList = ObjCarpintero
    End If
    
    CargarImagenes
    
    Set InvCraftSelItem = New clsGraphicalInventory
    Call InvCraftSelItem.Initialize(Mod_SimpleRender.simpleRenderFactory, picSelItem, 1, , , , , , False)

    If MAX_CRAFT_MATERIAL >= 1 Then
        Set InvCraftMaterial(1) = New clsGraphicalInventory
        Call InvCraftMaterial(1).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial1, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 2 Then
        Set InvCraftMaterial(2) = New clsGraphicalInventory
        Call InvCraftMaterial(2).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial2, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 3 Then
        Set InvCraftMaterial(3) = New clsGraphicalInventory
        Call InvCraftMaterial(3).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial3, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 4 Then
        Set InvCraftMaterial(4) = New clsGraphicalInventory
        Call InvCraftMaterial(4).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial4, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 5 Then
        Set InvCraftMaterial(5) = New clsGraphicalInventory
        Call InvCraftMaterial(5).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial5, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 6 Then
        Set InvCraftMaterial(6) = New clsGraphicalInventory
        Call InvCraftMaterial(6).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial6, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 7 Then
        Set InvCraftMaterial(7) = New clsGraphicalInventory
        Call InvCraftMaterial(7).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial7, 10, , , , , , False)
    End If
    If MAX_CRAFT_MATERIAL >= 8 Then
        Set InvCraftMaterial(8) = New clsGraphicalInventory
        Call InvCraftMaterial(8).Initialize(Mod_SimpleRender.simpleRenderFactory, picMaterial8, 10, , , , , , False)
    End If

    Call HideExtraControls(UBound(CraftList))

    picCheckBox.Picture = picCheck
    
    Cargando = True
    
    MaxConstItem = CInt((UserLvl - 2) * 0.2)
    MaxConstItem = IIf(MaxConstItem < 1, 1, MaxConstItem)
    MaxConstItem = IIf(UserClase = eClass.Worker, MaxConstItem, 1)
    
    For I = 1 To MaxConstItem
        cboItemsCiclo.AddItem I
        DoEvents
    Next I
    
    cboItemsCiclo.ListIndex = 0
    
    Cargando = False
    
    UsarMacro = True
    
    tmInv.Enabled = True

    If UBound(CraftList) >= 1 Then
        Set InvCraftItem(1) = New clsGraphicalInventory
        Call InvCraftItem(1).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem1, 1, , , , , , False)
    End If
    If UBound(CraftList) >= 2 Then
        Set InvCraftItem(2) = New clsGraphicalInventory
        Call InvCraftItem(2).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem2, 1, , , , , , False)
    End If
    If UBound(CraftList) >= 3 Then
        Set InvCraftItem(3) = New clsGraphicalInventory
        Call InvCraftItem(3).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem3, 1, , , , , , False)
    End If
    If UBound(CraftList) >= 4 Then
        Set InvCraftItem(4) = New clsGraphicalInventory
        Call InvCraftItem(4).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem4, 1, , , , , , False)
    End If
    If UBound(CraftList) >= 5 Then
        Set InvCraftItem(5) = New clsGraphicalInventory
        Call InvCraftItem(5).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem5, 1, , , , , , False)
    End If
    If UBound(CraftList) >= 6 Then
        Set InvCraftItem(6) = New clsGraphicalInventory
        Call InvCraftItem(6).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem6, 1, , , , , , False)
    End If
    If UBound(CraftList) >= 7 Then
        Set InvCraftItem(7) = New clsGraphicalInventory
        Call InvCraftItem(7).Initialize(Mod_SimpleRender.simpleRenderFactory, picItem7, 1, , , , , , False)
    End If

    Call RenderList(1)
  
  Exit Sub
  
ErrHandler:
  Call LogError("AO: Error" & Err.Number & "(" & Err.Description & ") en Sub Initialize de frmCraft.frm")
  CerrarVentana
End Sub

Public Sub HideExtraControls(ByVal NumItems As Integer)
On Error GoTo ErrHandler
  
    Dim I As Integer

    If NumItems < 7 Then
        picItem7.Visible = False
    End If
    If NumItems < 6 Then
        picItem6.Visible = False
    End If
    If NumItems < 5 Then
        picItem5.Visible = False
    End If
    If NumItems < 4 Then
        picItem4.Visible = False
    End If
    If NumItems < 3 Then
        picItem3.Visible = False
    End If
    If NumItems < 2 Then
        picItem2.Visible = False
    End If
    If NumItems < 1 Then
        picItem1.Visible = False
    End If
    
    For I = 1 To MAX_LIST_ITEMS
        imgMarcoItem(I - 1).Visible = (NumItems >= I)
        lblItem(I - 1).Visible = (NumItems >= I)
    Next I

    cboItemsCiclo.Visible = UsarMacro

    If NumItems > MAX_LIST_ITEMS Then
        Scroll.Visible = True
        Cargando = True
        Scroll.max = NumItems - MAX_LIST_ITEMS
        Cargando = False
    Else
        Scroll.Visible = False
    End If
    
    Call InvCraftSelItem.SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    For I = 1 To MAX_CRAFT_MATERIAL
        Call InvCraftMaterial(I).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    Next I
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HideExtraControls de frmCraft.frm")
End Sub


Private Sub RenderItem(ByRef pic As pictureBox, ByVal GrhIndex As Long)
On Error GoTo ErrHandler
  
    
    Dim SR As RECT
    Dim DR As RECT

    With GrhData(GrhIndex)
        SR.Left = .sX
        SR.Top = .sY
        SR.Right = SR.Left + .pixelWidth
        SR.Bottom = SR.Top + .pixelHeight
    End With
    
    DR.Left = 0
    DR.Top = 0
    DR.Right = 32
    DR.Bottom = 32
    
    'Dim utilEx As Cls_UtilEx
    'Dim bb() As Byte
    
    'Set utilEx = New Cls_UtilEx
               
    'Call GetImageFromNum(GrhData(GrhIndex).fileNum, bb)
    'Set Pic.Picture = utilEx.ByteArrayToIcon(bb())
  'Call Mod_TileEngine.DrawTransparentGrhtoPictureBox(Pic, 0, 0, GrhIndex)
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderItem de frmCraft.frm")
End Sub

Public Sub RenderList(ByVal Inicio As Integer)
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim a As Integer
    Dim NumItems As Integer
    Dim CraftList() As tItemsConstruibles

    If SubStation = eSubStation.Armas Then
        CraftList = ArmasHerrero
    ElseIf SubStation = eSubStation.Armaduras Then
        CraftList = ArmadurasHerrero
    ElseIf SubStation = eSubStation.MejorasHerreria Then
        CraftList = UpgradeHerrero
    ElseIf SubStation = eSubStation.ObjCarpinteria Then
        CraftList = ObjCarpintero
    ElseIf SubStation = eSubStation.MejorasCarpinteria Then
        CraftList = UpgradeCarpintero
    End If
    
    NumItems = UBound(CraftList)
    Inicio = Inicio - 1

    If 1 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(1).SetItem(1, CraftList(1 + Inicio).ObjIndex, 0, 0, CraftList(1 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(1 + Inicio).Name, 1)
        Call RenderItem(picItem1, CraftList(1 + Inicio).GrhIndex)
        picItem1.ToolTipText = CraftList(1 + Inicio).Name
        lblItem(0).Caption = CraftList(1 + Inicio).Name
        picItem1.Visible = True
        lblItem(0).Visible = True
        imgMarcoItem(0).Visible = True
    End If
    If 2 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(2).SetItem(1, CraftList(2 + Inicio).ObjIndex, 0, 0, CraftList(2 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(2 + Inicio).Name, 1)
        Call RenderItem(picItem2, CraftList(2 + Inicio).GrhIndex)
        picItem2.ToolTipText = CraftList(2 + Inicio).Name
        lblItem(1).Caption = CraftList(2 + Inicio).Name
        picItem2.Visible = True
        lblItem(1).Visible = True
        imgMarcoItem(1).Visible = True
    End If
    If 3 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(3).SetItem(1, CraftList(3 + Inicio).ObjIndex, 0, 0, CraftList(3 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(3 + Inicio).Name, 1)
        Call RenderItem(picItem1, CraftList(3 + Inicio).GrhIndex)
        picItem3.ToolTipText = CraftList(3 + Inicio).Name
        lblItem(2).Caption = CraftList(3 + Inicio).Name
        picItem3.Visible = True
        lblItem(2).Visible = True
        imgMarcoItem(2).Visible = True
    End If
    If 4 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(4).SetItem(1, CraftList(4 + Inicio).ObjIndex, 0, 0, CraftList(4 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(4 + Inicio).Name, 1)
        Call RenderItem(picItem1, CraftList(4 + Inicio).GrhIndex)
        picItem4.ToolTipText = CraftList(4 + Inicio).Name
        lblItem(3).Caption = CraftList(4 + Inicio).Name
        picItem4.Visible = True
        lblItem(3).Visible = True
        imgMarcoItem(3).Visible = True
    End If
    If 5 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(5).SetItem(1, CraftList(5 + Inicio).ObjIndex, 0, 0, CraftList(5 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(5 + Inicio).Name, 1)
        Call RenderItem(picItem1, CraftList(5 + Inicio).GrhIndex)
        picItem5.ToolTipText = CraftList(5 + Inicio).Name
        lblItem(4).Caption = CraftList(5 + Inicio).Name
        picItem5.Visible = True
        lblItem(4).Visible = True
        imgMarcoItem(4).Visible = True
    End If
    If 6 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(6).SetItem(1, CraftList(6 + Inicio).ObjIndex, 0, 0, CraftList(6 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(6 + Inicio).Name, 1)
        Call RenderItem(picItem1, CraftList(6 + Inicio).GrhIndex)
        picItem6.ToolTipText = CraftList(6 + Inicio).Name
        lblItem(5).Caption = CraftList(6 + Inicio).Name
        picItem6.Visible = True
        lblItem(5).Visible = True
        imgMarcoItem(5).Visible = True
    End If
    If 7 + Inicio <= NumItems Then
        ' Agrego el item
        Call InvCraftItem(7).SetItem(1, CraftList(7 + Inicio).ObjIndex, 0, 0, CraftList(7 + Inicio).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(7 + Inicio).Name, 1)
        Call RenderItem(picItem1, CraftList(7 + Inicio).GrhIndex)
        picItem7.ToolTipText = CraftList(7 + Inicio).Name
        lblItem(6).Caption = CraftList(7 + Inicio).Name
        picItem7.Visible = True
        lblItem(6).Visible = True
        imgMarcoItem(6).Visible = True
    End If
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderList de frmCraft.frm")
End Sub

Public Sub RenderSelItem()
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim a As Integer
    Dim NumItems As Integer
    Dim CraftList() As tItemsConstruibles
    
    If SelItem = 0 Then Exit Sub
    
    If SubStation = eSubStation.Armas Then
        CraftList = ArmasHerrero
    ElseIf SubStation = eSubStation.Armaduras Then
        CraftList = ArmadurasHerrero
    ElseIf SubStation = eSubStation.MejorasHerreria Then
        CraftList = UpgradeHerrero
    ElseIf SubStation = eSubStation.ObjCarpinteria Then
        CraftList = ObjCarpintero
    ElseIf SubStation = eSubStation.MejorasCarpinteria Then
        CraftList = UpgradeCarpintero
    End If
    
    NumItems = UBound(CraftList(SelItem).CraftItem)
    
    Call InvCraftSelItem.SetItem(1, CraftList(SelItem).ObjIndex, 0, 0, CraftList(SelItem).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(SelItem).Name, 0)
    Call RenderItem(picSelItem, CraftList(SelItem).GrhIndex)
    picSelItem.ToolTipText = CraftList(SelItem).Name
    lblSelItem.Caption = CraftList(SelItem).Name
  
    For I = 1 To MAX_CRAFT_MATERIAL
        Call InvCraftMaterial(I).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    Next I
    
    If 1 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial1, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(1).ObjIndex, "GrhIndex"))
        picMaterial1.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(1).ObjIndex, "Name")
        Call InvCraftMaterial(1).SetItem(1, 0, CraftList(SelItem).CraftItem(1).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(1).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(1).ObjIndex, "Name"), 0)
    End If
    If 2 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial2, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(2).ObjIndex, "GrhIndex"))
        picMaterial2.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(2).ObjIndex, "Name")
        Call InvCraftMaterial(2).SetItem(1, 0, CraftList(SelItem).CraftItem(2).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(2).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(2).ObjIndex, "Name"), 0)
    End If
    If 3 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial3, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(3).ObjIndex, "GrhIndex"))
        picMaterial3.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(3).ObjIndex, "Name")
        Call InvCraftMaterial(3).SetItem(1, 0, CraftList(SelItem).CraftItem(3).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(3).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(3).ObjIndex, "Name"), 0)
    End If
    If 4 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial4, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(4).ObjIndex, "GrhIndex"))
        picMaterial4.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(4).ObjIndex, "Name")
        Call InvCraftMaterial(4).SetItem(1, 0, CraftList(SelItem).CraftItem(4).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(4).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(4).ObjIndex, "Name"), 0)
    End If
    If 5 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial5, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(5).ObjIndex, "GrhIndex"))
        picMaterial5.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(5).ObjIndex, "Name")
        Call InvCraftMaterial(5).SetItem(1, 0, CraftList(SelItem).CraftItem(5).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(5).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(5).ObjIndex, "Name"), 0)
    End If
    If 6 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial6, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(6).ObjIndex, "GrhIndex"))
        picMaterial6.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(6).ObjIndex, "Name")
        Call InvCraftMaterial(6).SetItem(1, 0, CraftList(SelItem).CraftItem(6).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(6).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(6).ObjIndex, "Name"), 0)
    End If
    If 7 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial7, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(7).ObjIndex, "GrhIndex"))
        picMaterial7.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(7).ObjIndex, "Name")
        Call InvCraftMaterial(7).SetItem(1, 0, CraftList(SelItem).CraftItem(7).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(7).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(7).ObjIndex, "Name"), 0)
    End If
    If 8 <= NumItems Then
        ' Agrego el item
        'Call RenderItem(picMaterial8, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(8).ObjIndex, "GrhIndex"))
        picMaterial8.ToolTipText = clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(8).ObjIndex, "Name")
        Call InvCraftMaterial(8).SetItem(1, 0, CraftList(SelItem).CraftItem(8).Amount, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(8).ObjIndex, "GrhIndex"), 0, 0, 0, 0, 0, 0, clsObjs.GetValue("OBJ" & CraftList(SelItem).CraftItem(8).ObjIndex, "Name"), 0)
    End If
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderSelItem de frmCraft.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandler

    MirandoHerreria = False
    MirandoCarpinteria = False
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Unload de frmCraft.frm")
End Sub

Private Sub imgCerrar_Click()
    CerrarVentana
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
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmCraft.frm")
End Sub


Private Sub imgTab1_Click()
    Call TabClick(1)
End Sub

Private Sub imgTab2_Click()
    Call TabClick(2)
End Sub

Private Sub imgTab3_Click()
    Call TabClick(3)
End Sub



Private Sub picCheckBox_Click()
    
On Error GoTo ErrHandler
  
    UsarMacro = Not UsarMacro

    If UsarMacro Then
        picCheckBox.Picture = picCheck
    Else
        picCheckBox.Picture = Nothing
    End If
    
    cboItemsCiclo.Visible = UsarMacro

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picCheckBox_Click de frmCraft.frm")
End Sub

Private Sub picConstruir_Click()
    Call ConstruirItem
End Sub

Private Sub TabClick(ByVal Index As Integer)
On Error GoTo ErrHandler
  
    Dim CraftList() As tItemsConstruibles
    Dim NumItems As Integer
    
    If Cargando Then Exit Sub
            
    Scroll.value = 0
    
    Select Case Index
        Case 1
            If Station = eStation.Herreria Then
                SubStation = eSubStation.Armas
                CraftList = ArmasHerrero
            ElseIf Station = eStation.Carpinteria Then
                SubStation = eSubStation.ObjCarpinteria
                CraftList = ObjCarpintero
            End If
        Case 2
            If Station = eStation.Herreria Then
                SubStation = eSubStation.Armaduras
                CraftList = ArmadurasHerrero
            ElseIf Station = eStation.Carpinteria Then
                SubStation = eSubStation.MejorasCarpinteria
                CraftList = UpgradeCarpintero
            End If
        Case 3
            If Station = eStation.Herreria Then
                SubStation = eSubStation.MejorasHerreria
                CraftList = UpgradeHerrero
            End If
    End Select

    NumItems = UBound(CraftList)

    Call HideExtraControls(NumItems)
    
    ' Cargo inventarios e imagenes
    Call RenderList(1)
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub TabClick de frmCraft.frm")
End Sub

Private Sub picMaterial_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub picItem1_Click()
On Error GoTo ErrHandler

    SelItem = 1 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem1_Click de frmCraft.frm")
End Sub

Private Sub picItem2_Click()
On Error GoTo ErrHandler

    SelItem = 2 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem2_Click de frmCraft.frm")
End Sub

Private Sub picItem3_Click()
On Error GoTo ErrHandler

    SelItem = 3 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem3_Click de frmCraft.frm")
End Sub

Private Sub picItem4_Click()
On Error GoTo ErrHandler

    SelItem = 4 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem4_Click de frmCraft.frm")
End Sub

Private Sub picItem5_Click()
On Error GoTo ErrHandler

    SelItem = 5 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem5_Click de frmCraft.frm")
End Sub

Private Sub picItem6_Click()
On Error GoTo ErrHandler

    SelItem = 6 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem6_Click de frmCraft.frm")
End Sub

Private Sub picItem7_Click()
On Error GoTo ErrHandler

    SelItem = 7 + Scroll.value
    Call RenderSelItem
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picItem7_Click de frmCraft.frm")
End Sub

Private Sub picSelItem_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Scroll_Change()
On Error GoTo ErrHandler
  
    Dim I As Long
    
    If Cargando Then Exit Sub
    
    I = Scroll.value
    ' Cargo inventarios e imagenes

    Call RenderList(I + 1)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Scroll_Change de frmCraft.frm")
End Sub

Private Sub tmInv_Timer()
On Error GoTo ErrHandler
  
    Dim I As Integer
    
    For I = 1 To MAX_LIST_ITEMS
        If Not InvCraftItem(I) Is Nothing Then
            Call InvCraftItem(I).DrawInventory
        End If
    Next I
    For I = 1 To MAX_CRAFT_MATERIAL
        If Not InvCraftMaterial(I) Is Nothing Then
            Call InvCraftMaterial(I).DrawInventory
        End If
    Next I
    Call InvCraftSelItem.DrawInventory
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub tmInv_Timer de frmCraft.frm")
End Sub

Private Sub txtCantItems_Change()
On Error GoTo ErrHandler
    If Val(txtCantItems.text) < 0 Then
        txtCantItems.text = 1
    End If
    
    If Val(txtCantItems.text) > MAX_INVENTORY_OBJS Then
        txtCantItems.text = MAX_INVENTORY_OBJS
    End If
    
    Exit Sub
    
ErrHandler:
    'If we got here the user may have pasted (Shift + Insert) a REALLY large number, causing an overflow, so we set amount back to 1
    txtCantItems.text = MAX_INVENTORY_OBJS
End Sub

Private Sub txtCantItems_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandler
  
    If (KeyAscii <> 8) Then
        If (KeyAscii < 48 Or KeyAscii > 57) Then
            KeyAscii = 0
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtCantItems_KeyPress de frmCraft.frm")
End Sub


