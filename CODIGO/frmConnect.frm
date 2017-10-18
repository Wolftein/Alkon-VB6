VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.ocx"
Begin VB.Form frmConnect 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "Argentum Online"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   FillColor       =   &H00000040&
   Icon            =   "frmConnect.frx":0000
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
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   315
      Left            =   9600
      TabIndex        =   6
      Top             =   960
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSWinsockLib.Winsock wskPortDownloader 
      Left            =   1200
      Top             =   480
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Timer tmrTimeOut 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   600
      Top             =   480
   End
   Begin VB.TextBox txtPasswd 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   3960
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   4725
      Width           =   4050
   End
   Begin VB.TextBox txtNombre 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   3975
      TabIndex        =   0
      Top             =   3705
      Width           =   4050
   End
   Begin VB.TextBox PortTxt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   195
      Left            =   4350
      TabIndex        =   2
      Text            =   "7666"
      Top             =   2700
      Visible         =   0   'False
      Width           =   900
   End
   Begin VB.TextBox IPTxt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   195
      Left            =   5550
      TabIndex        =   4
      Text            =   "localhost"
      Top             =   2700
      Visible         =   0   'False
      Width           =   2445
   End
   Begin VB.PictureBox WebAuxiliar 
      Height          =   360
      Left            =   960
      ScaleHeight     =   300
      ScaleWidth      =   270
      TabIndex        =   5
      Top             =   0
      Visible         =   0   'False
      Width           =   330
   End
   Begin MSWinsockLib.Winsock wskDownload 
      Left            =   0
      Top             =   480
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Image Image1 
      Height          =   735
      Left            =   3960
      MousePointer    =   4  'Icon
      Top             =   8160
      Width           =   4095
   End
   Begin VB.Image imgTeclas 
      Height          =   375
      Left            =   9840
      Top             =   7080
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Image imgConectarse 
      Height          =   780
      Left            =   6240
      Top             =   5640
      Width           =   1365
   End
   Begin VB.Image imgVerForo 
      Height          =   525
      Left            =   360
      Top             =   6000
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.Image imgSalir 
      Height          =   780
      Left            =   4440
      Top             =   6720
      Width           =   1365
   End
   Begin VB.Image imgBorrarPj 
      Height          =   375
      Left            =   9840
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Image imgCodigoFuente 
      Height          =   525
      Left            =   360
      Top             =   6720
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.Image imgReglamento 
      Height          =   525
      Left            =   480
      Top             =   4320
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.Image imgManual 
      Height          =   525
      Left            =   360
      Top             =   5280
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.Image imgRecuperar 
      Height          =   780
      Left            =   6240
      Top             =   6720
      Width           =   1365
   End
   Begin VB.Image imgCrearCuenta 
      Height          =   780
      Left            =   4440
      Top             =   5640
      Width           =   1365
   End
   Begin VB.Image imgServArgentina 
      Height          =   795
      Left            =   360
      MousePointer    =   99  'Custom
      Top             =   9240
      Visible         =   0   'False
      Width           =   2595
   End
   Begin VB.Label version 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   180
      Width           =   555
   End
End
Attribute VB_Name = "frmConnect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.11.6
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the Affero General Public License;
'either version 1 of the License, or any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'Affero General Public License for more details.
'
'You should have received a copy of the Affero General Public License
'along with this program; if not, you can find it at http://www.affero.org/oagpl.html
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/

'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez
'
'Matías Fernando Pequeño
'matux@fibertel.com.ar
'www.noland-studios.com.ar
'Acoyte 678 Piso 17 Dto B
'Capital Federal, Buenos Aires - Republica Argentina
'Código Postal 1405

Option Explicit

Private cBotonCrearCuenta As clsGraphicalButton
Private cBotonRecuperarPass As clsGraphicalButton
Private cBotonManual As clsGraphicalButton
Private cBotonReglamento As clsGraphicalButton
Private cBotonCodigoFuente As clsGraphicalButton
Private cBotonBorrarPj As clsGraphicalButton
Private cBotonSalir As clsGraphicalButton
Private cBotonLeerMas As clsGraphicalButton
Private cBotonForo As clsGraphicalButton
Private cBotonConectarse As clsGraphicalButton
Private cBotonTeclas As clsGraphicalButton

Public GettingPort As Boolean
Public sPuertoActual As String
Public LastButtonPressed As clsGraphicalButton

Private Sub Command1_Click()
    frmQuestActive.Show
End Sub

Private Sub Form_Activate()
    'On Error Resume Next
On Error GoTo ErrHandler
  
    
    If ServersRecibidos Then
        If CurServer <> 0 Then
            IPTxt = ServersLst(1).Ip
            PortTxt = ServersLst(1).Puerto
        Else
            IPTxt = IPdelServidor
            PortTxt = PuertoDelServidor
        End If
    End If
    
    Call txtNombre.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Activate de frmConnect.frm")
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then prgRun = False
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)

'Make Server IP and Port box visible
On Error GoTo ErrHandler
  
If KeyCode = vbKeyI And Shift = vbCtrlMask Then
    
    'Port
    PortTxt.Visible = True
    'Label4.Visible = True
    
    'Server IP
    PortTxt.text = "7666"
    IPTxt.text = "192.168.0.2"
    IPTxt.Visible = True
    'Label5.Visible = True
    
    KeyCode = 0
    Exit Sub
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_KeyUp de frmConnect.frm")
End Sub

Private Sub Form_Load()
    '[CODE 002]:MatuX
On Error GoTo ErrHandler
  
    EngineRun = False
    '[END]
    
'#If Testeo = 1 Then
    'webNoticias.Visible = False
'#Else
'    webNoticias.Navigate ("http://www.comunidadargentum.com/noticiascliente/noticias.php")
'#End If

    'PortTxt.Text = Config_Inicio.Puerto
 
     '[CODE]:MatuX
    '
    '  El código para mostrar la versión se genera acá para
    ' evitar que por X razones luego desaparezca, como suele
    ' pasar a veces :)
       version.Caption = "v" & App.Major & "." & App.Minor & " Build: " & App.Revision
    '[END]'
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaConectar.jpg")
    
    Call LoadButtons

    Call CheckLicenseAgreement
    
    IPTxt.text = IPdelServidor
    PortTxt.text = PuertoDelServidor
     
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmConnect.frm")
End Sub

Private Sub CheckLicenseAgreement()
    'Recordatorio para cumplir la licencia, por si borrás el Boton sin leer el code...
On Error GoTo ErrHandler
  
    Dim I As Long
    
    For I = 0 To Me.Controls.Count - 1
        If Me.Controls(I).Name = "imgCodigoFuente" Then
            Exit For
        End If
    Next I
    
    If I = Me.Controls.Count Then
        MsgBox "No debe eliminarse la posibilidad de bajar el código de su servidor. Caso contrario estarían violando la licencia Affero GPL y con ella derechos de autor, incurriendo de esta forma en un delito punible por ley." & vbCrLf & vbCrLf & vbCrLf & _
                "Argentum Online es libre, es de todos. Mantengamoslo así. Si tanto te gusta el juego y querés los cambios que hacemos nosotros, compartí los tuyos. Es un cambio justo. Si no estás de acuerdo, no uses nuestro código, pues nadie te obliga o bien utiliza una versión anterior a la 0.12.0.", vbCritical Or vbApplicationModal
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CheckLicenseAgreement de frmConnect.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI
    
    Set cBotonCrearCuenta = New clsGraphicalButton
    Set cBotonRecuperarPass = New clsGraphicalButton
    Set cBotonManual = New clsGraphicalButton
    Set cBotonReglamento = New clsGraphicalButton
    Set cBotonCodigoFuente = New clsGraphicalButton
    Set cBotonBorrarPj = New clsGraphicalButton
    Set cBotonSalir = New clsGraphicalButton
    Set cBotonLeerMas = New clsGraphicalButton
    Set cBotonForo = New clsGraphicalButton
    Set cBotonConectarse = New clsGraphicalButton
    Set cBotonTeclas = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

                                    
    Call cBotonCrearCuenta.Initialize(imgCrearCuenta, GrhPath & "BotonCrearCuenta.jpg", _
                                    GrhPath & "BotonCrearCuentaRollover.jpg", _
                                    GrhPath & "BotonCrearCuentaClick.jpg", Me)
                                    
    Call cBotonRecuperarPass.Initialize(imgRecuperar, GrhPath & "BotonRecuperarCuenta.jpg", _
                                    GrhPath & "BotonRecuperarCuentaRollover.jpg", _
                                    GrhPath & "BotonRecuperarCuentaClick.jpg", Me)
                                    
                                    
    Call cBotonSalir.Initialize(imgSalir, GrhPath & "BotonSalir.jpg", _
                                    GrhPath & "BotonSalirRollover.jpg", _
                                    GrhPath & "BotonSalirClick.jpg", Me)

                                    
    Call cBotonConectarse.Initialize(imgConectarse, GrhPath & "BotonConectarse.jpg", _
                                    GrhPath & "BotonConectarseRollover.jpg", _
                                    GrhPath & "BotonConectarseClick.jpg", Me)


  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmConnect.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Public Sub CheckServers()
On Error GoTo ErrHandler
  
    If ServersRecibidos Then
        If Not IsIp(IPTxt) And CurServer <> 0 Then
            If MsgBox("Atencion, está intentando conectarse a un servidor no oficial, NoLand Studios no se hace responsable de los posibles problemas que estos servidores presenten. ¿Desea continuar?", vbYesNo) = vbNo Then
                If CurServer <> 0 Then
                    IPTxt = ServersLst(CurServer).Ip
                    PortTxt = ServersLst(CurServer).Puerto
                Else
                    IPTxt = IPdelServidor
                    PortTxt = PuertoDelServidor
                End If
                Exit Sub
            End If
        End If
    End If
    CurServer = 0
    IPdelServidor = IPTxt
    PuertoDelServidor = PortTxt
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CheckServers de frmConnect.frm")
End Sub


'Private Sub imgBorrarPj_Click()

'On Error GoTo errH
    'Call Shell(App.path & "\RECUPERAR.EXE", vbNormalFocus)

    'Exit Sub

'errH:
    'Call MsgBox("No se encuentra el programa recuperar.exe", vbCritical, "Argentum Online")
'End Sub

Private Sub imgCodigoFuente_Click()
'***********************************
'IMPORTANTE!
'
'No debe eliminarse la posibilidad de bajar el código de sus servidor de esta forma.
'Caso contrario estarían violando la licencia Affero GPL y con ella derechos de autor,
'incurriendo de esta forma en un delito punible por ley.
'
'Argentum Online es libre, es de todos. Mantengamoslo así. Si tanto te gusta el juego y querés los
'cambios que hacemos nosotros, compartí los tuyos. Es un cambio justo. Si no estás de acuerdo,
'no uses nuestro código, pues nadie te obliga o bien utiliza una versión anterior a la 0.12.0.
'***********************************
On Error GoTo ErrHandler
  
    Call ShellExecute(0, "Open", "https://sourceforge.net/project/downloading.php?group_id=67718&filename=AOServerSrc0.12.2.zip&a=42868900", "", App.path, SW_SHOWNORMAL)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCodigoFuente_Click de frmConnect.frm")
End Sub

Public Sub imgConectarse_Click()

On Error GoTo ErrHandler

      If Not ValidInput(txtNombre.text, txtPasswd.text) Then
        Call MsgBox("Ingrese los datos de autenticación de su cuenta.")
        Exit Sub
    End If
    

    Dim I As Integer
    ' Clean the char slots before login in.
    For I = 1 To ACCPJS
        modAccount.Acc_Data.Acc_Char(I) = EMPTY_CHAR_DATA
    Next I
    
    If Not IntervalAllowConnection(Me, "imgConectarse_Click") Then Exit Sub
    
    #If Account = 1 Then
        Call modAccount.Set_Acc_Data_To_Login
     
        Call modAccount.Prepare_And_Connect(E_MODO.AccountLogin)
    #Else
        Call CheckServers
    #If UsarWrench = 1 Then
        If frmMain.Socket1.Connected Then
            frmMain.Socket1.Disconnect
            frmMain.Socket1.Cleanup
            DoEvents
        End If
    #Else
        If frmMain.Winsock1.State <> sckClosed Then
            frmMain.Winsock1.Close
            DoEvents
        End If
    #End If
        
        'update user info
        UserName = txtNombre.text
        uName = complexNameToSimple(UserName, False)
        
        Dim aux As String
        aux = txtPasswd.text
        
    #If SeguridadAlkon Then
        UserPassword = MD5.GetMD5String(aux)
        Call MD5.MD5Reset
    #Else
        UserPassword = aux
    #End If
        If CheckUserData() = True Then
            EstadoLogin = Normal
            
    #If UsarWrench = 1 Then
        frmMain.Socket1.HostName = CurServerIp
        frmMain.Socket1.RemotePort = CurServerPort
        frmMain.Socket1.Connect
    #Else
        frmMain.Winsock1.Connect CurServerIp, CurServerPort
    #End If
   
        End If
    #End If ' ACCOUNT
    
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgConectarse_Click de frmConnect.frm")
End Sub

Public Sub imgCrearCuenta_Click()
    If Not IntervalAllowConnection(Me, "imgCrearCuenta_Click") Then Exit Sub
    
On Error GoTo ErrHandler
  
    Call CheckServers
    
#If Account = 1 Then
    EstadoLogin = E_MODO.AccountCreate
#Else
    EstadoLogin = E_MODO.Dados
#End If

#If UsarWrench = 1 Then
    If frmMain.Socket1.Connected Then
        frmMain.Socket1.Disconnect
        frmMain.Socket1.Cleanup
        DoEvents
    End If
    frmMain.Socket1.HostName = CurServerIp
    frmMain.Socket1.RemotePort = CurServerPort
    frmMain.Socket1.Connect
#Else
    If frmMain.Winsock1.State <> sckClosed Then
        frmMain.Winsock1.Close
        DoEvents
    End If
    frmMain.Winsock1.Connect CurServerIp, CurServerPort
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCrearCuenta_Click de frmConnect.frm")
End Sub
  
Private Sub imgManual_Click()
On Error GoTo ErrHandler
    Call ShellExecute(0, "Open", "http://wiki.comunidadargentum.com/", "", App.path, SW_SHOWNORMAL)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgManual_Click de frmConnect.frm")
End Sub

Private Sub imgRecuperar_Click()
On Error GoTo errH

    'Call Audio.PlayWave(SND_CLICK)
    'Call Shell(App.path & "\RECUPERAR.EXE", vbNormalFocus)
    'Exit Sub
        frmAccountRecover.Show , frmConnect
errH:
    'Call MsgBox("No se encuentra el programa recuperar.exe", vbCritical, "Argentum Online")
End Sub

Private Sub imgReglamento_Click()
On Error GoTo ErrHandler
    Call ShellExecute(0, "Open", "http://www.comunidadargentum.com/reglamento.html", "", App.path, SW_SHOWNORMAL)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgReglamento_Click de frmConnect.frm")
End Sub

Private Sub imgSalir_Click()
    prgRun = False
End Sub

Private Sub imgServArgentina_Click()
On Error GoTo ErrHandler
    Call Audio.PlayWave(SND_CLICK)
    IPTxt.text = IPdelServidor

    PortTxt.text = PuertoDelServidor
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgServArgentina_Click de frmConnect.frm")
End Sub

Private Sub imgTeclas_Click()
    Load frmKeypad
On Error GoTo ErrHandler
  
    frmKeypad.Show vbModal
    Unload frmKeypad
    txtPasswd.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgTeclas_Click de frmConnect.frm")
End Sub
  
Private Sub imgVerForo_Click()
On Error GoTo ErrHandler
    Call ShellExecute(0, "Open", "http://foro.comunidadargentum.com", "", App.path, SW_SHOWNORMAL)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgVerForo_Click de frmConnect.frm")
End Sub

Private Sub txtPasswd_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandler
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        imgConectarse_Click
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtPasswd_KeyDown de frmConnect.frm")
End Sub

Private Sub WebAuxiliar_BeforeNavigate2(ByVal pDisp As Object, URL As Variant, flags As Variant, TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)
    
On Error GoTo ErrHandler
  
    If InStr(1, URL, "3dgames") <> 0 Then
        Call ShellExecute(hwnd, "open", URL, vbNullString, vbNullString, SW_SHOWNORMAL)
        Cancel = True
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WebAuxiliar_BeforeNavigate2 de frmConnect.frm")
End Sub

'Private Sub webNoticias_NavigateError(ByVal pDisp As Object, URL As Variant, Frame As Variant, StatusCode As Variant, Cancel As Boolean)
'    If StatusCode = 500 Then webNoticias.Visible = False
'End Sub

'Private Sub webNoticias_NewWindow2(ppDisp As Object, Cancel As Boolean)
'
'    WebAuxiliar.RegisterAsBrowser = True
'    Set ppDisp = WebAuxiliar.Object
'
'End Sub
