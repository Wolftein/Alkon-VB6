VERSION 5.00
Object = "{97FD4A65-A045-4F5C-8C6C-262505F7C013}#6.0#0"; "Argentum.ocx"
Begin VB.Form frmMasteries 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   5250
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7500
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   5250
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   1
      Left            =   820
      TabIndex        =   1
      Top             =   1360
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin VB.TextBox txtDescription 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      ForeColor       =   &H00FFFFFF&
      Height          =   1600
      Left            =   4300
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   2300
      Width           =   2450
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   485
      Index           =   2
      Left            =   1590
      TabIndex        =   2
      Top             =   1360
      Width           =   475
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   3
      Left            =   2350
      TabIndex        =   3
      Top             =   1360
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   485
      Index           =   4
      Left            =   3120
      TabIndex        =   4
      Top             =   1360
      Width           =   475
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   5
      Left            =   810
      TabIndex        =   5
      Top             =   2460
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   6
      Left            =   1575
      TabIndex        =   6
      Top             =   2460
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   7
      Left            =   2340
      TabIndex        =   7
      Top             =   2460
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   8
      Left            =   3105
      TabIndex        =   8
      Top             =   2460
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   9
      Left            =   810
      TabIndex        =   9
      Top             =   3510
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   10
      Left            =   1575
      TabIndex        =   10
      Top             =   3510
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   11
      Left            =   2340
      TabIndex        =   11
      Top             =   3510
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin ArgentumOCX.MyPicture picMastery 
      Height          =   480
      Index           =   12
      Left            =   3105
      TabIndex        =   12
      Top             =   3510
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin VB.Label lblGoldRequired 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "100"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   5760
      TabIndex        =   15
      Top             =   1815
      Width           =   615
   End
   Begin VB.Label lblPointsRequired 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "100"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4560
      TabIndex        =   14
      Top             =   1815
      Width           =   615
   End
   Begin VB.Label lblMasteryName 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre de Maestría"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4250
      TabIndex        =   13
      Top             =   1080
      Width           =   2550
   End
   Begin VB.Image imgCancelButton 
      Height          =   600
      Left            =   2520
      Top             =   4430
      Width           =   1230
   End
   Begin VB.Image imgAssignButton 
      Height          =   600
      Left            =   4070
      Top             =   4430
      Width           =   1230
   End
End
Attribute VB_Name = "frmMasteries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Private SelectedMasteryGroup As Integer
Private SelectedMasteryIndex As Integer

Private MasterySlotsDevices() As Integer
Private CurrentMasteriesFromGroups() As Integer

Private Const SELECTOR_GRHINDEX As Integer = 8554
Private Const MAX_MASTERY_GROUPS As Integer = 12

Private FormLoaded As Boolean

Private cPicAsignar As clsGraphicalButton
Private cPicCancelar As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private clsForm As clsFormMovementManager


Public Property Get IsLoaded() As Boolean
    IsLoaded = FormLoaded
End Property
 
Public Property Let IsLoaded(ByVal Loaded As Boolean)
    FormLoaded = Loaded
End Property


Private Sub Form_Load()
    FormLoaded = True
    ' Defaults the selection to nothing
    SelectedMasteryIndex = 0
    
    Call LoadControls
        
    ' Initializes all the wGL devices so we can draw on them
    Call InitializeDevices(MAX_MASTERY_GROUPS)
    
    Call DrawAllMasteries
    
    Call modCustomCursors.SetFormCursorDefault(Me)
    
End Sub

Public Sub LoadControls()
    Dim ImgPath As String
    
    Set clsForm = New clsFormMovementManager
    clsForm.Initialize Me
    
    Set LastButtonPressed = New clsGraphicalButton
    Set cPicAsignar = New clsGraphicalButton
    Set cPicCancelar = New clsGraphicalButton
    
    ImgPath = DirInterfaces & SELECTED_UI
    Set Me.Picture = LoadPicture(ImgPath & "VentanaMaestrias.jpg")
    
    Call cPicAsignar.Initialize(imgAssignButton, ImgPath & "BotonMaestriasAsignar.jpg", ImgPath & "BotonMaestriasAsignar.jpg", ImgPath & "BotonMaestriasAsignar.jpg", Me, ImgPath & "BotonMaestriasAsignar.jpg")
    Call cPicCancelar.Initialize(imgCancelButton, ImgPath & "BotonMaestriasCancelar.jpg", ImgPath & "BotonMaestriasCancelar.jpg", ImgPath & "BotonMaestriasCancelar.jpg", Me, ImgPath & "BotonMaestriasCancelar.jpg")
    
    
End Sub

Public Sub DrawAllMasteries()
    Call DrawMasteriesForGroup(0)
End Sub

Public Sub DrawMasteriesForGroup(ByVal SelectedGroupIndex As Integer)
    Dim I As Integer
    Dim ClassMasteryId As Integer
    
    If SelectedGroupIndex = 0 Then
        lblMasteryName.Caption = vbNullString
        txtDescription.text = vbNullString
        lblPointsRequired.Caption = vbNullString
        lblGoldRequired = vbNullString
        SelectedMasteryGroup = 0
        SelectedMasteryIndex = 0
    End If
        
    For I = 1 To MAX_MASTERY_GROUPS
        If I <= PlayerData.MasteryGroupsQty Then
            If PlayerData.MasteryGroups(I).MasteriesQty > 0 Then
                ClassMasteryId = PlayerData.MasteryGroups(I).Masteries(1)
                If PlayerData.MasteryGroups(I).Masteries(1) > 0 Then
                    Call DrawMasteryImage(I, GameMetadata.Masteries(ClassMasteryId).IconGrh, picMastery(I).ScaleWidth, picMastery(I).ScaleHeight, ClassMasteryId = False, SelectedGroupIndex = I)
                Else
                    Call DrawMasteryImage(I, 4, picMastery(I).ScaleWidth, picMastery(I).ScaleHeight, True, SelectedGroupIndex = I)
                End If
            Else
                Call DrawEmptySlot(I)
            End If
        Else
            Call DrawEmptySlot(I)
        End If
        
        Call wGL_Graphic_Renderer.Flush
        
    Next I
    
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Form_Unload(Cancel As Integer)
    FormLoaded = False
    Call DestroyDevices(PlayerData.ClassMasteryGroupsQty)
End Sub

Private Sub imgAssignButton_Click()
    
    If (SelectedMasteryIndex < 1 Or SelectedMasteryIndex > GameMetadata.MasteriesQty) Or SelectedMasteryGroup > MAX_MASTERY_GROUPS Then
        Call MsgBox("Seleccione una maestría válida")
        Exit Sub
    End If
       
    Call WriteAssignMastery(SelectedMasteryGroup, SelectedMasteryIndex)
    
End Sub

Private Sub imgAssignButton_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub imgCancelButton_Click()
    Call CloseWindow
End Sub

Private Sub CloseWindow()
On Error GoTo ErrHandler
    
    Me.Visible = False
    If frmMain.Visible Then frmMain.SetFocus
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmCraft.frm")
End Sub

Private Sub imgCancelButton_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub picMastery_Click(ByRef Index As Integer)
    Dim I As Integer
    
    If PlayerData.MasteryGroupsQty <= 0 Then Exit Sub
    If Index > PlayerData.MasteryGroupsQty Then Exit Sub
    
    If PlayerData.MasteryGroups(Index).MasteriesQty <= 0 Then Exit Sub
    If PlayerData.MasteryGroups(Index).Masteries(1) = 0 Then Exit Sub
        
    SelectedMasteryGroup = Index
    SelectedMasteryIndex = PlayerData.MasteryGroups(Index).Masteries(1)
    
    Call DrawMasteriesForGroup(Index)
    
    If SelectedMasteryIndex <> 0 Then
        lblMasteryName.Caption = GameMetadata.Masteries(SelectedMasteryIndex).Name
        txtDescription.text = GameMetadata.Masteries(SelectedMasteryIndex).Description
        lblPointsRequired.Caption = GameMetadata.Masteries(SelectedMasteryIndex).RequiredPoints
        lblGoldRequired.Caption = GameMetadata.Masteries(SelectedMasteryIndex).RequiredGold
    End If
    
End Sub

Public Sub DrawMasteryImage(ByVal MasterySlot As Integer, ByVal GrhIndex As Integer, ByVal ScaleWidth As Integer, ByVal ScaleHeight As Integer, ByVal LastMastery As Boolean, ByVal DrawSelection As Boolean)

    Call wGL_Graphic.Use_Device(MasterySlotsDevices(MasterySlot))
    Call wGL_Graphic.Clear(CLEAR_COLOR Or CLEAR_DEPTH Or CLEAR_STENCIL, &H0, 1#, 0)
    Call wGL_Graphic_Renderer.Update_Projection(&H0, ScaleWidth, ScaleHeight)
    
    Call SetEffect(False)
    
    If LastMastery Then
        Call DrawGrhIndex(GrhIndex, 0, 0, -1#, 0, &HFF262626)
    Else
        Call DrawGrhIndex(GrhIndex, 0, 0, -1#, 0, &HFFFFFFFF)
    End If
    
    If DrawSelection Then
        Call DrawGrhIndex(SELECTOR_GRHINDEX, 0, 0, -1#, 0, &HFFFFFFFF)
    End If
    

End Sub


Public Sub DrawEmptySlot(ByVal MasterySlot As Integer)

    Call wGL_Graphic.Use_Device(MasterySlotsDevices(MasterySlot))
    Call wGL_Graphic.Clear(CLEAR_COLOR Or CLEAR_DEPTH Or CLEAR_STENCIL, &H0, 1#, 0)

End Sub


Public Sub InitializeDevices(ByVal DevicesQty As Integer)
    Dim I As Integer
    ReDim MasterySlotsDevices(1 To DevicesQty)
    
    For I = 1 To DevicesQty
        MasterySlotsDevices(I) = wGL_Graphic.Create_Device_From_Display(picMastery(I).hwnd, picMastery(I).ScaleWidth, picMastery(I).ScaleHeight)
    Next I

End Sub

Public Sub DestroyDevices(ByVal DevicesQty As Integer)
    Dim I As Integer
    
    For I = 1 To DevicesQty
        Call wGL_Graphic.Destroy_Device(MasterySlotsDevices(I))
    Next I

End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CloseWindow
End Sub

