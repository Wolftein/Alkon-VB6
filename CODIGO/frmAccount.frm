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
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton cmdChangePwd 
      Caption         =   "Cambiar contraseña"
      Height          =   375
      Left            =   240
      TabIndex        =   20
      Top             =   7080
      Width           =   2055
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Salir"
      Height          =   375
      Left            =   720
      TabIndex        =   19
      Top             =   7560
      Width           =   1095
   End
   Begin VB.CommandButton cmdKill 
      Caption         =   "BORRAR"
      Height          =   375
      Left            =   480
      TabIndex        =   10
      Top             =   6480
      Width           =   975
   End
   Begin VB.CommandButton cmdLog 
      Caption         =   "LOGEAR"
      Enabled         =   0   'False
      Height          =   375
      Left            =   600
      TabIndex        =   9
      Top             =   6000
      Width           =   975
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "CREAR"
      Height          =   375
      Left            =   480
      TabIndex        =   8
      Top             =   5040
      Width           =   975
   End
   Begin VB.PictureBox picPj 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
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
      TabIndex        =   18
      Top             =   6780
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   6
      Left            =   6375
      TabIndex        =   17
      Top             =   6780
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   5
      Left            =   4500
      TabIndex        =   16
      Top             =   6780
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   4
      Left            =   2625
      TabIndex        =   15
      Top             =   6780
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   3
      Left            =   8250
      TabIndex        =   14
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   2
      Left            =   6375
      TabIndex        =   13
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   1
      Left            =   4500
      TabIndex        =   12
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Label lblInfoChar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C0C0C0&
      Height          =   300
      Index           =   0
      Left            =   2625
      TabIndex        =   11
      Top             =   4680
      Width           =   1095
   End
End
Attribute VB_Name = "frmAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private cBotonEntrarPersonaje As clsGraphicalButton
'Private cBotonRecuperarPass As clsGraphicalButton
'Private cBotonManual As clsGraphicalButton
'Private cBotonReglamento As clsGraphicalButton
'Private cBotonCodigoFuente As clsGraphicalButton
'Private cBotonBorrarPj As clsGraphicalButton
'Private cBotonSalir As clsGraphicalButton
'Private cBotonLeerMas As clsGraphicalButton
'Private cBotonForo As clsGraphicalButton
'Private cBotonConectarse As clsGraphicalButton
'Private cBotonTeclas As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private Sub LoadButtons()
    
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & DEFAULT_UI
    
    Set cBotonEntrarPersonaje = New clsGraphicalButton
    'Set cBotonRecuperarPass = New clsGraphicalButton
    'Set cBotonManual = New clsGraphicalButton
    'Set cBotonReglamento = New clsGraphicalButton
    'Set cBotonCodigoFuente = New clsGraphicalButton
    'Set cBotonBorrarPj = New clsGraphicalButton
    'Set cBotonSalir = New clsGraphicalButton
    'Set cBotonLeerMas = New clsGraphicalButton
    'Set cBotonForo = New clsGraphicalButton
    'Set cBotonConectarse = New clsGraphicalButton
    'Set cBotonTeclas = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

                                    
    Call cBotonEntrarPersonaje.Initialize(imgEntrarPersonaje, GrhPath & "BotonEntrarPersonaje.jpg", _
                                    GrhPath & "BotonEntrarPersonajeRollover.jpg", _
                                    GrhPath & "BotonEntrarPersonajeClick.jpg", Me)
                                    
                                    
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub cmdChangePwd_Click()
    Call frmAccountChangePassword.Show(vbModal, Me)
End Sub

Public Sub cmdCreate_Click()
    If Not IntervalAllowConnection(Me, "cmdCreate_Click") Then Exit Sub
    
    Dim i As Long
    Dim bAvailableSlot As Boolean
    
    ' Look for a free slot. However, this is checked by the server.
    For i = 1 To UBound(Acc_Data.Acc_Char)
        If LenB(Acc_Data.Acc_Char(i).Char_Name) = 0 Then
            bAvailableSlot = True
            Exit For
        End If
    Next i
    
    If bAvailableSlot Then
        Call modAccount.Prepare_And_Connect(E_MODO.Dados)
        Acc_Data.Acc_Waiting_Response = True
    Else
        Call MsgBox("Has alcanzado el número máximo de personajes.", vbInformation)
    End If
End Sub

Private Sub cmdExit_Click()
    Call Form_KeyUp(vbKeyEscape, 0)
End Sub

Public Sub cmdKill_Click()
    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, "cmdKill_Click") Then Exit Sub
        Call modAccount.Prepare_And_Connect(E_MODO.AccountDeleteChar)
    End If
End Sub

Public Sub cmdLog_Click()
    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, "cmdLog_Click") Then Exit Sub
        
        ' Get user name
        UserName = Acc_Data.Acc_Char(Acc_Data.Acc_Char_Selected).Char_Name
        uName = complexNameToSimple(UserName, False)
         
        If UserName <> "" Then
            Call modAccount.Prepare_And_Connect(E_MODO.AccountLoginChar)
        End If
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        Me.Visible = False
        Call AccountReset
        frmConnect.Visible = True
        Call frmConnect.txtNombre.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Me.Picture = LoadPicture(DirInterfaces & DEFAULT_UI & "VentanaCuenta.jpg")
    Call LoadButtons
End Sub

Private Sub imgEntrarPersonaje_Click()
    If Acc_Data.Acc_Char_Selected > 0 Then
        If Not IntervalAllowConnection(Me, "cmdLog_Click") Then Exit Sub
        
        ' Get user name
        UserName = Acc_Data.Acc_Char(Acc_Data.Acc_Char_Selected).Char_Name
        uName = complexNameToSimple(UserName, False)
         
        If UserName <> "" Then
            Call modAccount.Prepare_And_Connect(E_MODO.AccountLoginChar)
        End If
    End If
End Sub

Private Sub picPj_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long
    
    If Acc_Data.Acc_Char_Selected <> Index + 1 Then
        ' Remove previous selection, if any.
        If Acc_Data.Acc_Char_Selected > 0 Then
            Call DrawPictureBorder(Acc_Data.Acc_Char_Selected - 1, True)
        End If
        ' Update current selected char.
        Acc_Data.Acc_Char_Selected = Index + 1
        ' Set the new one.
        Call DrawPictureBorder(Index, False)
        
        cmdLog.Enabled = Acc_Data.Acc_Char(Acc_Data.Acc_Char_Selected).Char_Name <> ""
    End If
End Sub

Public Sub DrawPictureBorder(ByVal nIndex As Integer, ByVal bRemove As Boolean)
'******************************************
'Author: D'Artagnan
'Date: 24/10/2014
'Draw or remove a rectangle.
'******************************************
    Dim pixelArray As clsPixelArray
    Dim crColor As Long
    Dim i As Long
    
    Set pixelArray = New clsPixelArray
    crColor = IIf(bRemove, vbBlack, vbYellow)
    
    With picPj(nIndex)
        Call pixelArray.LoadDC(.hdc, .ScaleWidth, .ScaleHeight)
        
        While i < .ScaleHeight
            ' Horizontal lines
            If i < .ScaleWidth Then
                Call pixelArray.SetPixel(i, 0, crColor)
                Call pixelArray.SetPixel(i, .ScaleHeight - 1, crColor)
            End If
            
            ' Vertical lines
            Call pixelArray.SetPixel(0, i, crColor)
            Call pixelArray.SetPixel(.ScaleWidth - 1, i, crColor)
            
            i = i + 1
        Wend
        
        Call pixelArray.Refresh(0, 0, .ScaleWidth, .ScaleHeight)
        Call .Refresh
    End With
    
    Set pixelArray = Nothing
End Sub
