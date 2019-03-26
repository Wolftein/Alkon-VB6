VERSION 5.00
Begin VB.Form frmAccount 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "Argentum Online"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmAccount.frx":0000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   7
      Left            =   8175
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   7
      Top             =   5250
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   6
      Left            =   6300
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   6
      Top             =   5250
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   5
      Left            =   4425
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   5
      Top             =   5250
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   4
      Left            =   2550
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   4
      Top             =   5250
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   3
      Left            =   8175
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   3
      Top             =   3150
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   2
      Left            =   6300
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   2
      Top             =   3150
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   1
      Left            =   4425
      ScaleHeight     =   84
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   84
      TabIndex        =   1
      Top             =   3150
      Width           =   1260
   End
   Begin VB.PictureBox picPj 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      DrawStyle       =   5  'Transparent
      Height          =   1260
      Index           =   0
      Left            =   2550
      ScaleHeight     =   84
      ScaleLeft       =   35
      ScaleMode       =   0  'User
      ScaleWidth      =   84
      TabIndex        =   0
      Top             =   3150
      Width           =   1260
   End
   Begin VB.Image imgCrearPersonaje 
      Height          =   780
      Left            =   1200
      Top             =   8160
      Width           =   1365
   End
   Begin VB.Image imgBorrarPersonaje 
      Height          =   780
      Left            =   3120
      Top             =   8160
      Width           =   1365
   End
   Begin VB.Image imgCambiarContrasena 
      Height          =   780
      Left            =   8085
      Top             =   8160
      Width           =   2730
   End
   Begin VB.Image imgEntrarPersonaje 
      Height          =   780
      Left            =   4920
      Top             =   8160
      Width           =   2730
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   7
      Left            =   8250
      TabIndex        =   15
      Top             =   6825
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   6
      Left            =   6375
      TabIndex        =   14
      Top             =   6825
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   5
      Left            =   4500
      TabIndex        =   13
      Top             =   6825
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   4
      Left            =   2625
      TabIndex        =   12
      Top             =   6825
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   3
      Left            =   8250
      TabIndex        =   11
      Top             =   4725
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   2
      Left            =   6375
      TabIndex        =   10
      Top             =   4725
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   1
      Left            =   4500
      TabIndex        =   9
      Top             =   4725
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   0
      Left            =   2625
      TabIndex        =   8
      Top             =   4725
      Width           =   1095
   End
End
Attribute VB_Name = "frmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private cBotonEntrarPersonaje    As clsGraphicalButton
Private cBotonCambiarContrasenia As clsGraphicalButton
Private cBotonCrearPersonaje     As clsGraphicalButton
Private cBotonBorrarPersonaje    As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton


Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandler
  
    If KeyCode = vbKeyEscape Then
        Me.Visible = False
        Call AccountReset
        frmConnect.Visible = True
        Call frmConnect.txtNombre.SetFocus
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_KeyUp de frmAccount.frm")
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandler

    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaCuenta.jpg")

    Set cBotonEntrarPersonaje = New clsGraphicalButton
    Set cBotonCambiarContrasenia = New clsGraphicalButton
    Set cBotonCrearPersonaje = New clsGraphicalButton
    Set cBotonBorrarPersonaje = New clsGraphicalButton
                                    
    Call cBotonEntrarPersonaje.Initialize(imgEntrarPersonaje, DirInterfaces & SELECTED_UI & "BotonEntrarPersonaje.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonEntrarPersonajeRollover.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonEntrarPersonajeClick.jpg", Me)
                                    
    Call cBotonCambiarContrasenia.Initialize(imgCambiarContrasena, DirInterfaces & SELECTED_UI & "BotonCambiarContrasenia.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonCambiarContraseniaRollover.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonCambiarContraseniaClick.jpg", Me)
                                    
    Call cBotonCrearPersonaje.Initialize(imgCrearPersonaje, DirInterfaces & SELECTED_UI & "BotonCrearPersonaje.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonCrearPersonajeRollover.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonCrearPersonajeClick.jpg", Me)
    
    Call cBotonBorrarPersonaje.Initialize(imgBorrarPersonaje, DirInterfaces & SELECTED_UI & "BotonBorrarPersonaje.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonBorrarPersonajeRollover.jpg", _
                                    DirInterfaces & SELECTED_UI & "BotonBorrarPersonajeClick.jpg", Me)
        
    Set LastButtonPressed = New clsGraphicalButton
    
    
    Dim I As Integer

    For I = LBound(modAccount.mDevice) To UBound(modAccount.mDevice)
        modAccount.mDevice(I) = wGL_Graphic.Create_Device_From_Display(picPj(I).hWnd, picPj(I).ScaleWidth, picPj(I).ScaleHeight)
    Next I

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmAccount.frm")
End Sub


Private Sub Form_Unload(Cancel As Integer)
    Dim I As Integer

    For I = LBound(modAccount.mDevice) To UBound(modAccount.mDevice)
        Call wGL_Graphic.Destroy_Device(modAccount.mDevice(I))
    Next I

End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
  
End Sub

Public Sub imgBorrarPersonaje_Click()
On Error GoTo ErrHandler
  
    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, "imgBorrarPersonaje_Click") Then Exit Sub
        Call frmDeleteCharValidation.Show(, Me)
 
        'If MsgBox("¿Eliminar el personaje seleccionado?", vbYesNo) = vbYes Then
        'End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgBorrarPersonaje_Click de frmAccount.frm")
End Sub

Private Sub imgCambiarContrasena_Click()
    Call frmAccountChangePassword.Show(, Me)
End Sub

Private Sub imgCrearPersonaje_Click()
On Error GoTo ErrHandler
  
    If Not IntervalAllowConnection(Me, "imgCrearPersonaje_Click") Then Exit Sub
    
    Dim I As Long
    Dim bAvailableSlot As Boolean
    
    ' Look for a free slot. However, this is checked by the server.
    For I = 1 To UBound(Acc_Data.Acc_Char)
        If LenB(Acc_Data.Acc_Char(I).Char_Name) = 0 Then
            bAvailableSlot = True
            Exit For
        End If
    Next I
    
    If bAvailableSlot Then
        Call modAccount.Prepare_And_Connect(E_MODO.Dados)
        Acc_Data.Acc_Waiting_Response = True
    Else
        Call MsgBox("Has alcanzado el número máximo de personajes.", vbInformation)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCrearPersonaje_Click de frmAccount.frm")
End Sub

Private Sub imgEntrarPersonaje_Click()
On Error GoTo ErrHandler
        Call Entrar(Me, "imgEntrarPersonaje_Click")
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgEntrarPersonaje_Click de frmAccount.frm")
End Sub

Private Sub picPj_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandler

    Dim Last As Integer
    
    If Acc_Data.Acc_Char_Selected <> Index + 1 And LenB(Acc_Data.Acc_Char(Index + 1).Char_Name) Then
        Last = Acc_Data.Acc_Char_Selected
        Acc_Data.Acc_Char_Selected = Index + 1
        
        If (Last <> 0) Then
            Call Invalidate(picPj(Last - 1).hWnd)
        End If

        Call Invalidate(picPj(Index).hWnd)

    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picPj_MouseUp de frmAccount.frm")
End Sub

Private Sub Entrar(ByVal objObject As Object, ByVal sCallbackFunction As String)
' G Toyz: 21/04

On Error GoTo ErrHandler

    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, sCallbackFunction) Then Exit Sub

        ' Get user name
        UserName = Acc_Data.Acc_Char(Acc_Data.Acc_Char_Selected).Char_Name
        uName = complexNameToSimple(UserName, False)
         
        If UserName <> "" Then
            Call modAccount.Prepare_And_Connect(E_MODO.AccountLoginChar)
        End If
    End If

Exit Sub

ErrHandler:
        Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Entrar de frmAccount.frm")
End Sub

Private Sub picPJ_dblclick(Index As Integer)

' G Toyz - 21/04

On Error GoTo ErrHandler

    Call Entrar(Me, "picPJ_dblclick")
    
Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub picPJ_dblclick de frmAccount.frm")
End Sub



Private Sub picPj_Paint(Index As Integer)
    
    Dim color As Long
    
    With Acc_Data.Acc_Char(Index + 1)
            
        Call wGL_Graphic.Use_Device(mDevice(Index))
        Call wGL_Graphic.Clear(CLEAR_COLOR Or CLEAR_DEPTH Or CLEAR_STENCIL, &H0, 1#, 0)
                
        Call wGL_Graphic_Renderer.Update_Projection(&H0, frmAccount.picPj(Index).ScaleWidth, frmAccount.picPj(Index).ScaleHeight)
    
        If .Char_Name <> vbNullString Then
                          
            If (Acc_Data.Acc_Char_Selected = Index + 1) Then
                color = &HFFFFFFFF
            Else
                color = &HFF909090
            End If
                       
            Call Draw_Char_Slot(Index + 1, color)
        End If
                       
       Call wGL_Graphic_Renderer.Flush
    End With
End Sub
