VERSION 5.00
Begin VB.Form frmMascotas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mascotas"
   ClientHeight    =   4755
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4755
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer tmInv 
      Interval        =   120
      Left            =   6240
      Top             =   3720
   End
   Begin VB.PictureBox picMascota3 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   1535
      Left            =   4920
      ScaleHeight     =   1500
      ScaleWidth      =   1500
      TabIndex        =   4
      Top             =   840
      Width           =   1535
   End
   Begin VB.PictureBox picMascota2 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   1535
      Left            =   2880
      ScaleHeight     =   1500
      ScaleWidth      =   1500
      TabIndex        =   3
      Top             =   840
      Width           =   1535
   End
   Begin VB.PictureBox picMascota1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   1530
      Left            =   720
      ScaleHeight     =   1500
      ScaleWidth      =   1500
      TabIndex        =   2
      Top             =   840
      Width           =   1530
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Liberar"
      Height          =   495
      Left            =   1800
      TabIndex        =   1
      Top             =   3600
      Width           =   1695
   End
   Begin VB.CommandButton cmdSeleccionar 
      Caption         =   "Seleccionar"
      Height          =   495
      Left            =   3600
      TabIndex        =   0
      Top             =   3600
      Width           =   1575
   End
   Begin VB.Image imgSeleccionar 
      Height          =   375
      Left            =   3720
      Top             =   2880
      Width           =   1575
   End
   Begin VB.Image imgCerrar 
      Height          =   255
      Left            =   6720
      Top             =   120
      Width           =   255
   End
   Begin VB.Image imgLiberar 
      Height          =   375
      Left            =   1800
      Top             =   2880
      Width           =   1575
   End
End
Attribute VB_Name = "frmMascotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private PetIndex As Byte
Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonLiberar As clsGraphicalButton
Private cBotonSeleccionar As clsGraphicalButton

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

    'Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "BotonCerrarForm.jpg", GrhPath & "BotonCerrarFormRollover.jpg", GrhPath & "BotonCerrarFormClick.jpg", Me)
    'Call cBotonLiberar.Initialize(imgLiberar, GrhPath & "BotonMascotasLiberar.jpg", GrhPath & "BotonMascotasLiberarApretado.jpg", GrhPath & "BotonMascotasLiberarApretado.jpg", Me, GrhPath & "BotonMascotasLiberarDisabled.jpg")
    'Call cBotonSeleccionar.Initialize(imgSeleccionar, GrhPath & "BotonMascotasSeleccionar.jpg", GrhPath & "BotonMascotasSeleccionarApretado.jpg", GrhPath & "BotonMascotasSeleccionarApretado.jpg", Me, GrhPath & "BotonMascotasSeleccionarDisabled.jpg")
  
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
    Call WriteReleasePet(PetIndex)
End Sub

Private Sub imgSeleccionar_Click()
    Call WriteSelectPet(PetIndex)
End Sub

'Private Sub picMascota_Click(Index As Integer)
'    PetIndex = Index + 1
'End Sub
Private Sub tmInv_Timer()
    Call InvPets(1).DrawInventory
    Call InvPets(2).DrawInventory
    Call InvPets(3).DrawInventory
End Sub
