VERSION 5.00
Begin VB.Form frmAccountCreate 
   BorderStyle     =   0  'None
   Caption         =   "Crear cuenta"
   ClientHeight    =   5925
   ClientLeft      =   0
   ClientTop       =   45
   ClientWidth     =   2670
   ControlBox      =   0   'False
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   2670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtSecurityCode 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   525
      TabIndex        =   4
      ToolTipText     =   "Código de seguridad en caso de olvidar su contraseña."
      Top             =   4740
      Width           =   1640
   End
   Begin VB.TextBox txtEmail 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   525
      TabIndex        =   3
      Top             =   3900
      Width           =   1640
   End
   Begin VB.TextBox txtRePassword 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   525
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   3060
      Width           =   1640
   End
   Begin VB.TextBox txtPassword 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   525
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2225
      Width           =   1640
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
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
      Height          =   285
      Left            =   525
      TabIndex        =   0
      Top             =   1395
      Width           =   1640
   End
   Begin VB.Image imgCreateAccount 
      Height          =   780
      Left            =   705
      Top             =   5040
      Width           =   1365
   End
   Begin VB.Image imgClose 
      Height          =   195
      Left            =   2400
      Tag             =   "1"
      Top             =   120
      Width           =   195
   End
End
Attribute VB_Name = "frmAccountCreate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private cCreateAccountButton As clsGraphicalButton
Private cCloseButton As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private Sub imgClose_Click()
    Call frmMain.Socket1.Disconnect
    Unload Me
    frmConnect.SetFocus
End Sub

Private Sub Form_Load()
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaCrearCuenta.jpg")
    Call LoadButtons
End Sub

Private Sub LoadButtons()
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI
    
    Set cCreateAccountButton = New clsGraphicalButton
    Set cCloseButton = New clsGraphicalButton
    Set LastButtonPressed = New clsGraphicalButton
    
    Call cCreateAccountButton.Initialize(Me.imgCreateAccount, GrhPath & "BotonCrearCuenta.jpg", _
                                         GrhPath & "BotonCrearCuentaRollover.jpg", _
                                         GrhPath & "BotonCrearCuentaClick.jpg", Me)
    Call cCloseButton.Initialize(Me.imgClose, GrhPath & "BotonEstadisticasSalir.jpg", _
                                 GrhPath & "BotonEstadisticasSalirRollover.jpg", _
                                 GrhPath & "BotonEstadisticasSalirClick.jpg", Me)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub imgCreateAccount_Click()
    If ValidInput(txtName.Text, txtPassword.Text, txtRePassword.Text, _
                  txtEmail.Text, txtSecurityCode.Text) Then
        If txtPassword.Text = txtRePassword.Text Then
            If CheckMailString(txtEmail.Text) Then
                Call modAccount.Set_Acc_Data_To_Create
                
                ' Already connected.
                Call Login
            Else
                Call MsgBox("Ingrese una dirección de correo electrónico válida.")
            End If
        Else
            Call MsgBox("Las contraseñas no coinciden.")
        End If
    Else
        Call MsgBox("Complete todos los campos.")
    End If
End Sub
