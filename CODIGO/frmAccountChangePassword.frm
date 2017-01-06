VERSION 5.00
Begin VB.Form frmAccountChangePassword 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cambiar Contraseña"
   ClientHeight    =   3570
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4770
   Icon            =   "frmAccountChangePassword.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   4770
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtNewPassword 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   280
      IMEMode         =   3  'DISABLE
      Index           =   1
      Left            =   380
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   2430
      Width           =   4000
   End
   Begin VB.TextBox txtNewPassword 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   280
      IMEMode         =   3  'DISABLE
      Index           =   0
      Left            =   380
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1720
      Width           =   4000
   End
   Begin VB.TextBox txtPassword 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   280
      IMEMode         =   3  'DISABLE
      Left            =   380
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   980
      Width           =   4000
   End
   Begin VB.Image imgAceptar 
      Height          =   375
      Left            =   990
      Top             =   2790
      Width           =   2775
   End
End
Attribute VB_Name = "frmAccountChangePassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private cBotonAceptar As clsGraphicalButton
Public LastButtonPressed As clsGraphicalButton

Private Sub Form_Load()
Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaCambiarContrasenia.jpg")
    Call LoadButtons
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI
    
    Set cBotonAceptar = New clsGraphicalButton
    Set LastButtonPressed = New clsGraphicalButton
                         
    Call cBotonAceptar.Initialize(imgAceptar, GrhPath & "BotonAceptarCambioContrasenia.jpg", _
                                    GrhPath & "BotonAceptarCambioContraseniaRollover.jpg", _
                                    GrhPath & "BotonAceptarCambioContraseniaClick.jpg", Me)
                          
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmAccountChangePassword.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Public Sub imgAceptar_Click()
On Error GoTo ErrHandler
    If ValidInput(txtPassword.text, txtNewPassword(0).text, txtNewPassword(1).text) Then
  
        If txtNewPassword(0).text = txtNewPassword(1).text Then
            ' Inverval per connection.
            If Not IntervalAllowConnection(Me, "imgAceptar_Click") Then Exit Sub
            
            With Acc_Data
                ' Prepare data.
                .Acc_Password = txtPassword.text
                .Acc_New_Password = txtNewPassword(0).text
#If SeguridadAlkon Then
                .Acc_Password = MD5.GetMD5String(.Acc_Password)
                Call MD5.MD5Reset
                
                .Acc_New_Password = MD5.GetMD5String(.Acc_New_Password)
                Call MD5.MD5Reset
#End If
            End With
            
            ' Connect.
            Call modAccount.Prepare_And_Connect(E_MODO.AccountChangePassword)
        Else
            Call MsgBox("Las contraseñas no coinciden.")
        End If
    Else
        Call MsgBox("Complete todos los campos.")
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAceptar_Click de frmAccountChangePassword.frm")
End Sub
