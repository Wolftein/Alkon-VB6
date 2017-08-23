VERSION 5.00
Begin VB.Form frmMascotas 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Mascotas"
   ClientHeight    =   3840
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5760
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3840
   ScaleWidth      =   5760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer tmInv 
      Interval        =   120
      Left            =   5160
      Top             =   3240
   End
   Begin VB.PictureBox picMascota1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   1190
      Left            =   625
      ScaleHeight     =   1185
      ScaleWidth      =   1185
      TabIndex        =   2
      Top             =   628
      Width           =   1190
   End
   Begin VB.PictureBox picMascota2 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1190
      Left            =   2310
      ScaleHeight     =   1185
      ScaleWidth      =   1185
      TabIndex        =   1
      Top             =   628
      Width           =   1190
   End
   Begin VB.PictureBox picMascota3 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1190
      Left            =   3995
      ScaleHeight     =   1185
      ScaleWidth      =   1185
      TabIndex        =   0
      Top             =   628
      Width           =   1190
   End
   Begin VB.Image imgBox 
      Height          =   1500
      Index           =   3
      Left            =   3840
      Top             =   480
      Width           =   1500
   End
   Begin VB.Image imgBox 
      Height          =   1500
      Index           =   2
      Left            =   2160
      Top             =   480
      Width           =   1500
   End
   Begin VB.Image imgBox 
      Height          =   1500
      Index           =   1
      Left            =   480
      Top             =   480
      Width           =   1500
   End
   Begin VB.Image imgSeleccionar 
      Height          =   660
      Left            =   3000
      Top             =   2400
      Width           =   1425
   End
   Begin VB.Image imgCerrar 
      Height          =   255
      Left            =   5385
      Top             =   120
      Width           =   255
   End
   Begin VB.Image imgLiberar 
      Height          =   660
      Left            =   1200
      Top             =   2400
      Width           =   1425
   End
End
Attribute VB_Name = "frmMascotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonLiberar As clsGraphicalButton
Private cBotonSeleccionar As clsGraphicalButton

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub Form_Initialize()

On Error GoTo ErrHandler
    Dim I As Integer
    
    'Set InvPets(I) = New clsGraphicalInventory
    'Call InvPets(I).Initialize(Mod_SimpleRender.simpleRenderFactory, picMascota2, 10, , , , , , False)
    
    'For I = 1 To 3
    '    Set InvPets(I) = New clsGraphicalInventory
    '
    '    Call InvPets(I).Initialize(Mod_SimpleRender.simpleRenderFactory, picMascota2, 10, , , , , , False)
    '
    '    Debug.Print PetList(I)
    '    If PetList(I) > 0 Then
    '        Call InvPets(1).SetItem(1, 1, 0, 0, PetList(I), 0, 0, 0, 0, 0, 0, "", 0, True)
    '    Else
    '        Call InvPets(1).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    '    End If
        
        ' Call InvCraftSelItem.SetItem(1, CraftList(SelItem).ObjIndex, 0, 0, CraftList(SelItem).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(SelItem).Name, 0)
    'Next I
      
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_initialize de frmMascotas.frm")
End Sub

Private Sub Form_Load()
    ' Handles Form movement (drag and drop).
On Error GoTo ErrHandler
  
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me


    Set InvPets(1) = New clsGraphicalInventory
    Call InvPets(1).Initialize(Mod_SimpleRender.simpleRenderFactory, picMascota1, 1, , , , , , False)
    Set InvPets(2) = New clsGraphicalInventory
    Call InvPets(2).Initialize(Mod_SimpleRender.simpleRenderFactory, picMascota2, 1, , , , , , False)
    Set InvPets(3) = New clsGraphicalInventory
    Call InvPets(3).Initialize(Mod_SimpleRender.simpleRenderFactory, picMascota3, 1, , , , , , False)

    Dim I As Integer
    
    
    If PetList(1) > 0 Then
        Call InvPets(1).SetItem(1, 1, 0, 0, BodyData(PetList(1)).Walk(SOUTH).GrhIndex, 0, 0, 0, 0, 0, 0, "", 0, True)
    Else
        Call InvPets(1).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    End If
    
    If PetList(2) > 0 Then
        Call InvPets(2).SetItem(1, 1, 0, 0, BodyData(PetList(2)).Walk(SOUTH).GrhIndex, 0, 0, 0, 0, 0, 0, "", 0, True)
    Else
        Call InvPets(2).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    End If
    
    If PetList(3) > 0 Then
        Call InvPets(3).SetItem(1, 1, 0, 0, BodyData(PetList(3)).Walk(SOUTH).GrhIndex, 0, 0, 0, 0, 0, 0, "", 0, True)
    Else
        Call InvPets(3).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    End If
    
    'For I = 1 To 3
    '    Set InvPets(I) = New clsGraphicalInventory
    '
    '    Call InvPets(I).Initialize(Mod_SimpleRender.simpleRenderFactory, picMascota2, 10, , , , , , False)
    '
    '    Debug.Print PetList(I)
    '    If PetList(I) > 0 Then
    '        Call InvPets(1).SetItem(1, 1, 0, 0, PetList(I), 0, 0, 0, 0, 0, 0, "", 0, True)
    '    Else
    '        Call InvPets(1).SetItem(1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, True)
    '    End If
    '
    '    ' Call InvCraftSelItem.SetItem(1, CraftList(SelItem).ObjIndex, 0, 0, CraftList(SelItem).GrhIndex, 0, 0, 0, 0, 0, 0, CraftList(SelItem).Name, 0)
    'Next I
    
    Call LoadButtons
    Call SelectBox(PetSelectedIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmMascotas.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    Set cBotonCerrar = New clsGraphicalButton
    Set cBotonLiberar = New clsGraphicalButton
    Set cBotonSeleccionar = New clsGraphicalButton
    
    'Set LastButtonPressed = New clsGraphicalButton
    
    Me.Picture = LoadPicture(GrhPath & "VentanaMascotas.jpg")

    Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "BotonMascotaSalir.jpg", GrhPath & "BotonMascotaSalirRollover.jpg", GrhPath & "BotonMascotaSalirClick.jpg", Me)
    Call cBotonLiberar.Initialize(imgLiberar, GrhPath & "BotonMascotasLiberar.jpg", GrhPath & "BotonMascotasLiberarRollover.jpg", GrhPath & "BotonMascotasLiberarClick.jpg", Me, GrhPath & "BotonMascotasLiberarDisabled.jpg")
    Call cBotonSeleccionar.Initialize(imgSeleccionar, GrhPath & "BotonMascotasSeleccionar.jpg", GrhPath & "BotonMascotasSeleccionarRollover.jpg", GrhPath & "BotonMascotasSeleccionarClick.jpg", Me, GrhPath & "BotonMascotasSeleccionarDisabled.jpg")
    
    'Call cMascotaBox1.Initialize(imgBox1, GrhPath & "CajaMascota.jpg", GrhPath & "CajaMascotaRollover.jpg", GrhPath & "CajaMascotaClick.jpg", Me, GrhPath & "CajaMascotaDisabled.jpg")
    'Call cMascotaBox2.Initialize(imgBox2, GrhPath & "CajaMascota.jpg", GrhPath & "CajaMascotaRollover.jpg", GrhPath & "CajaMascotaClick.jpg", Me, GrhPath & "CajaMascotaDisabled.jpg")
    'Call cMascotaBox3.Initialize(imgBox3, GrhPath & "CajaMascota.jpg", GrhPath & "CajaMascotaRollover.jpg", GrhPath & "CajaMascotaClick.jpg", Me, GrhPath & "CajaMascotaDisabled.jpg")
    
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmMascotas.frm")
End Sub

Public Sub InitializePetContainer(ByRef pBox As pictureBox)
    Set InvPets(1) = New clsGraphicalInventory
    Call InvPets(1).Initialize(Mod_SimpleRender.simpleRenderFactory, pBox, 1, , , , , , False)
End Sub


Private Sub imgCerrar_Click()
    CerrarVentana
End Sub

Private Sub CerrarVentana()
On Error GoTo ErrHandler
  
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmCraft.frm")
End Sub

Private Sub imgLiberar_Click()
    Call WriteReleasePet(PetSelectedIndex)
End Sub

Private Sub imgSeleccionar_Click()
    Call WriteSelectPet(PetSelectedIndex)
End Sub

Private Sub picMascota1_Click()
    PetSelectedIndex = 1
    Call SelectBox(PetSelectedIndex)
End Sub

Private Sub picMascota2_Click()
    PetSelectedIndex = 2
    Call SelectBox(PetSelectedIndex)
End Sub

Private Sub picMascota3_Click()
    PetSelectedIndex = 3
    Call SelectBox(PetSelectedIndex)
End Sub

Private Sub SelectBox(ByVal element As Byte)
    Dim GrhPath As String
    GrhPath = DirInterfaces & SELECTED_UI

    Dim I As Integer
    For I = 1 To 3
        If I = element Then
            imgBox(I).Picture = LoadPicture(GrhPath & "CajaMascotaClick.jpg")
        Else
            imgBox(I).Picture = LoadPicture(GrhPath & "CajaMascota.jpg")
        End If
    Next I
End Sub

Public Sub RefreshBoxes()
    Call SelectBox(PetSelectedIndex)
End Sub

Private Sub tmInv_Timer()
    Call InvPets(1).DrawInventory
    Call InvPets(2).DrawInventory
    Call InvPets(3).DrawInventory
End Sub
