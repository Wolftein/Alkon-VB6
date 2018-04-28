VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.ocx"
Begin VB.Form frmOpciones 
   BackColor       =   &H8000000A&
   BorderStyle     =   0  'None
   ClientHeight    =   7185
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4830
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmOpciones.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   479
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   322
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command2 
      Caption         =   "Cons. Custom"
      Height          =   495
      Left            =   3840
      TabIndex        =   5
      Top             =   3000
      Width           =   735
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Dialogos"
      Height          =   255
      Left            =   3840
      TabIndex        =   4
      Top             =   2640
      Width           =   735
   End
   Begin VB.TextBox txtCantMensajes 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   3
      Text            =   "5"
      Top             =   2400
      Width           =   315
   End
   Begin VB.TextBox txtLevel 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   3450
      MaxLength       =   2
      TabIndex        =   2
      Text            =   "40"
      Top             =   4095
      Width           =   315
   End
   Begin MSComctlLib.Slider Slider1 
      Height          =   255
      Index           =   0
      Left            =   1380
      TabIndex        =   0
      Top             =   960
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      Max             =   100
      TickStyle       =   3
   End
   Begin MSComctlLib.Slider Slider1 
      Height          =   255
      Index           =   1
      Left            =   1380
      TabIndex        =   1
      Top             =   1260
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      LargeChange     =   10
      Max             =   100
      TickStyle       =   3
   End
   Begin VB.Image imgChkDesactivarFragShooter 
      Height          =   225
      Left            =   450
      Top             =   4755
      Width           =   210
   End
   Begin VB.Image imgChkAlMorir 
      Height          =   195
      Left            =   450
      Top             =   4440
      Width           =   195
   End
   Begin VB.Image imgChkRequiredLvl 
      Height          =   225
      Left            =   450
      Top             =   4125
      Width           =   210
   End
   Begin VB.Image imgChkNoMostrarNews 
      Height          =   225
      Left            =   2490
      Top             =   3330
      Width           =   210
   End
   Begin VB.Image imgChkMostrarNews 
      Height          =   225
      Left            =   450
      Top             =   3330
      Width           =   210
   End
   Begin VB.Image imgChkGuildMessagePantalla 
      Height          =   225
      Left            =   1950
      Top             =   2430
      Width           =   210
   End
   Begin VB.Image imgChkGuildMessageConsola 
      Height          =   225
      Left            =   435
      Top             =   2400
      Width           =   210
   End
   Begin VB.Image imgChkEfectosSonido 
      Height          =   225
      Left            =   450
      Top             =   1560
      Width           =   210
   End
   Begin VB.Image imgChkSonidos 
      Height          =   225
      Left            =   450
      Top             =   1275
      Width           =   210
   End
   Begin VB.Image imgChkMusica 
      Height          =   225
      Left            =   450
      Top             =   1005
      Width           =   210
   End
   Begin VB.Image imgTutorial 
      Height          =   375
      Left            =   2610
      Top             =   6540
      Width           =   1935
   End
   Begin VB.Image imgSoporte 
      Height          =   375
      Left            =   270
      Top             =   6540
      Width           =   1935
   End
   Begin VB.Image imgRadio 
      Height          =   375
      Left            =   2610
      Top             =   6090
      Width           =   1935
   End
   Begin VB.Image imgManual 
      Height          =   375
      Left            =   270
      Top             =   6090
      Width           =   1935
   End
   Begin VB.Image imgMapa 
      Height          =   375
      Left            =   270
      Top             =   5640
      Width           =   1935
   End
   Begin VB.Image imgMsgPersonalizado 
      Height          =   375
      Left            =   2610
      Top             =   5160
      Width           =   1935
   End
   Begin VB.Image imgConfigTeclas 
      Height          =   375
      Left            =   270
      Top             =   5190
      Width           =   1935
   End
   Begin VB.Image imgSalir 
      Height          =   195
      Left            =   4500
      Top             =   150
      Width           =   195
   End
End
Attribute VB_Name = "frmOpciones"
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
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Option Explicit

Private clsFormulario As clsFormMovementManager

Private cBotonConfigTeclas As clsGraphicalButton
Private cBotonMsgPersonalizado As clsGraphicalButton
Private cBotonMapa As clsGraphicalButton
Private cBotonCambiarPasswd As clsGraphicalButton
Private cBotonManual As clsGraphicalButton
Private cBotonRadio As clsGraphicalButton
Private cBotonSoporte As clsGraphicalButton
Private cBotonTutorial As clsGraphicalButton
Private cBotonSalir As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private picCheckBox As Picture

Private bMusicActivated As Boolean
Private bSoundActivated As Boolean
Private bSoundEffectsActivated As Boolean

Private loading As Boolean

Private Sub Command1_Click()
    frmDialogos.Show
End Sub

Private Sub Command2_Click()
    frmConfigMsg.Show
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub imgChkAlMorir_Click()
On Error GoTo ErrHandler

    Call Audio.PlayWave(SND_CLICK)

    GameConfig.FragShooter.bShootWhenDied = Not GameConfig.FragShooter.bShootWhenDied
  
    If GameConfig.FragShooter.bShootWhenDied Then
        imgChkAlMorir.Picture = picCheckBox
    Else
        Set imgChkAlMorir.Picture = Nothing
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkAlMorir_Click de frmOpciones.frm")
End Sub

Private Sub imgChkDesactivarFragShooter_Click()
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
  
    GameConfig.FragShooter.bEnabled = Not GameConfig.FragShooter.bEnabled
  
    If GameConfig.FragShooter.bEnabled Then
        Set imgChkDesactivarFragShooter.Picture = Nothing
    Else
        imgChkDesactivarFragShooter.Picture = picCheckBox
    End If
      
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkDesactivarFragShooter_Click de frmOpciones.frm")
End Sub

Private Sub imgChkRequiredLvl_Click()
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
  
    GameConfig.FragShooter.bShootWhenKill = Not GameConfig.FragShooter.bShootWhenKill
    
    If GameConfig.FragShooter.bShootWhenKill Then
        imgChkRequiredLvl.Picture = picCheckBox
    Else
        Set imgChkRequiredLvl.Picture = Nothing
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkRequiredLvl_Click de frmOpciones.frm")
End Sub

Private Sub txtCantMensajes_Change()
On Error GoTo ErrHandler
  
    txtCantMensajes.text = Val(txtCantMensajes.text)
    
    If txtCantMensajes.text > 0 Then
        DialogosClanes.CantidadDialogos = txtCantMensajes.text
    Else
        txtCantMensajes.text = 5
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtCantMensajes_Change de frmOpciones.frm")
End Sub

Private Sub txtLevel_Change()
On Error GoTo ErrHandler
  
    If Not IsNumeric(txtLevel) Then txtLevel = 0
    txtLevel = Trim$(txtLevel)
    GameConfig.FragShooter.EnemyLevelGreaterThan = CByte(txtLevel)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtLevel_Change de frmOpciones.frm")
End Sub

Private Sub imgChkGuildMessageConsola_Click()
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
  
    DialogosClanes.Activo = False
    GameConfig.Guilds.bShowDialogsInConsole = True
    
    imgChkGuildMessageConsola.Picture = picCheckBox
    Set imgChkGuildMessagePantalla.Picture = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkGuildMessageConsola_Click de frmOpciones.frm")
End Sub

Private Sub imgChkEfectosSonido_Click()

On Error GoTo ErrHandler
  
    If loading Then Exit Sub
    
    Call Audio.PlayWave(SND_CLICK)
    
    GameConfig.Sounds.bSoundEffectsEnabled = Not GameConfig.Sounds.bSoundEffectsEnabled
        
    ' Set the new value
    Audio.SoundEffectsActivated = GameConfig.Sounds.bSoundEffectsEnabled
    
    Call Draw_Check_SoundEffect
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkEfectosSonido_Click de frmOpciones.frm")
End Sub

Private Sub imgChkMostrarNews_Click()
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
  
    GameConfig.Guilds.bShowGuildNews = True
    
    imgChkMostrarNews.Picture = picCheckBox
    Set imgChkNoMostrarNews.Picture = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkMostrarNews_Click de frmOpciones.frm")
End Sub

Private Sub imgChkMusica_Click()

On Error GoTo ErrHandler
  
    If loading Then Exit Sub
    
    Call Audio.PlayWave(SND_CLICK)
    
    'bMusicActivated = Not bMusicActivated
    
    GameConfig.Sounds.bMusicEnabled = Not GameConfig.Sounds.bMusicEnabled
        
    Audio.MusicActivated = GameConfig.Sounds.bMusicEnabled
    Slider1(0).Enabled = GameConfig.Sounds.bMusicEnabled
    Slider1(0).value = GameConfig.Sounds.MusicVolume
     
    Call Draw_Check_Music

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkMusica_Click de frmOpciones.frm")
End Sub

Private Sub imgChkNoMostrarNews_Click()
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
  
    GameConfig.Guilds.bShowGuildNews = False
    
    imgChkNoMostrarNews.Picture = picCheckBox
    Set imgChkMostrarNews.Picture = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkNoMostrarNews_Click de frmOpciones.frm")
End Sub

Private Sub imgChkGuildMessagePantalla_Click()
On Error GoTo ErrHandler
  
    Call Audio.PlayWave(SND_CLICK)
  
    DialogosClanes.Activo = True
    GameConfig.Guilds.bShowDialogsInConsole = False
    
    imgChkGuildMessagePantalla.Picture = picCheckBox
    Set imgChkGuildMessageConsola.Picture = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkGuildMessagePantalla de frmOpciones.frm")
End Sub

Private Sub imgChkSonidos_Click()

On Error GoTo ErrHandler
  
    If loading Then Exit Sub
    
    Call Audio.PlayWave(SND_CLICK)
    
    GameConfig.Sounds.bSoundsEnabled = Not GameConfig.Sounds.bSoundsEnabled
    
    Audio.SoundActivated = GameConfig.Sounds.bSoundsEnabled
    Slider1(1).Enabled = GameConfig.Sounds.bSoundsEnabled
    
    If Not GameConfig.Sounds.bSoundsEnabled Then
        RainBufferIndex = 0
        frmMain.IsPlaying = PlayLoop.plNone
    Else
        Slider1(1).value = GameConfig.Sounds.SoundsVolume
    End If
   
    Call Draw_Check_Sound
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgChkSonidos_Click de frmOpciones.frm")
End Sub

Private Sub imgConfigTeclas_Click()
    If Not loading Then _
        Call Audio.PlayWave(SND_CLICK)
    Call frmCustomKeys.Show(vbModal, Me)
End Sub

Private Sub imgManual_Click()
On Error GoTo ErrHandler
  
    If Not loading Then _
        Call Audio.PlayWave(SND_CLICK)
    Call ShellExecute(0, "Open", "http://wiki.comunidadargentum.com", "", App.path, SW_SHOWNORMAL)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgManual_Click de frmOpciones.frm")
End Sub

Private Sub imgMapa_Click()
    Call Audio.PlayWave(SND_CLICK)
    Call frmMapa.Show(vbModal, Me)
End Sub

Private Sub imgMsgPersonalizado_Click()
    Call frmMessageTxt.Show(vbModeless, Me)
End Sub

Private Sub imgRadio_Click()
On Error GoTo ErrHandler
  
    If Not loading Then _
        Call Audio.PlayWave(SND_CLICK)

    Call ShellExecute(0, "Open", "http://www.radioargentum.com/repro.html", "", App.path, SW_SHOWNORMAL)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgRadio_Click de frmOpciones.frm")
End Sub

Private Sub imgSalir_Click()
    GameConfig.Guilds.MaxMessageQuantity = CInt(txtCantMensajes.text)
    GameConfig.FragShooter.EnemyLevelGreaterThan = CInt(txtLevel.text)
    
    Call mod_Configuration.SaveGameConfig
    Call CerrarVentana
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
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmOpciones.frm")
End Sub

Private Sub imgSoporte_Click()
    
On Error GoTo ErrHandler
  
    If Not loading Then _
        Call Audio.PlayWave(SND_CLICK)
    
    Call ShellExecute(0, "Open", "http://www.aostaff.com.ar/soporte/", "", App.path, SW_SHOWNORMAL)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgSoporte_Click de frmOpciones.frm")
End Sub

Private Sub imgTutorial_Click()
    frmTutorial.Show vbModeless
End Sub
Private Sub Draw_Check_Music()
    ' check music
    If GameConfig.Sounds.bMusicEnabled Then
        imgChkMusica.Picture = picCheckBox
    Else
        Set imgChkMusica.Picture = Nothing
    End If
End Sub
Private Sub Draw_Check_Sound()
    'check sounds
    If GameConfig.Sounds.bSoundsEnabled Then
            imgChkSonidos.Picture = picCheckBox
        Else
            Set imgChkSonidos.Picture = Nothing
    End If
End Sub
Private Sub Draw_Check_SoundEffect()
    'check sounds effect
    If GameConfig.Sounds.bSoundEffectsEnabled Then
            imgChkEfectosSonido.Picture = picCheckBox
    Else
            Set imgChkEfectosSonido.Picture = Nothing
    End If
End Sub

Private Sub Form_Load()
    ' Handles Form movement (drag and drop).
On Error GoTo ErrHandler
  
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaOpciones.jpg")
    LoadButtons
    
    loading = True      'Prevent sounds when setting check's values

    Call LoadGameConfig
    Call LoadUserConfig
    
    'para que ponga los check de audio que figura en la configuracion al momento de cargar
    Call Draw_Check_SoundEffect
    Call Draw_Check_Music
    Call Draw_Check_Sound
    
    loading = False     'Enable sounds when setting check's values
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmOpciones.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI
    
    Set cBotonConfigTeclas = New clsGraphicalButton
    Set cBotonMsgPersonalizado = New clsGraphicalButton
    Set cBotonMapa = New clsGraphicalButton
    Set cBotonCambiarPasswd = New clsGraphicalButton
    Set cBotonManual = New clsGraphicalButton
    Set cBotonRadio = New clsGraphicalButton
    Set cBotonSoporte = New clsGraphicalButton
    Set cBotonTutorial = New clsGraphicalButton
    Set cBotonSalir = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton
    
    Call cBotonConfigTeclas.Initialize(imgConfigTeclas, GrhPath & "BotonOpcionesConfigurarTeclas.jpg", _
                                    GrhPath & "BotonOpcionesConfigurarTeclasRollover.jpg", _
                                    GrhPath & "BotonOpcionesConfigurarTeclasClick.jpg", Me)
                                    
    Call cBotonMsgPersonalizado.Initialize(imgMsgPersonalizado, GrhPath & "BotonOpcionesMensajesPersonalizados.jpg", _
                                    GrhPath & "BotonOpcionesMensajesPersonalizadosRollover.jpg", _
                                    GrhPath & "BotonOpcionesMensajesPersonalizadosClick.jpg", Me)
                                    
    Call cBotonMapa.Initialize(imgMapa, GrhPath & "BotonOpcionesMapa.jpg", _
                                    GrhPath & "BotonOpcionesMapaRollover.jpg", _
                                    GrhPath & "BotonOpcionesMapaClick.jpg", Me)
                                    
    Call cBotonManual.Initialize(imgManual, GrhPath & "BotonOpcionesManual.jpg", _
                                    GrhPath & "BotonOpcionesManualRollover.jpg", _
                                    GrhPath & "BotonOpcionesManualClick.jpg", Me)
                                    
    Call cBotonRadio.Initialize(imgRadio, GrhPath & "BotonOpcionesRadio.jpg", _
                                    GrhPath & "BotonOpcionesRadioRollover.jpg", _
                                    GrhPath & "BotonOpcionesRadioClick.jpg", Me, _
                                    GrhPath & "BotonOpcionesRadioDisabled.jpg")
                                    
    Call cBotonSoporte.Initialize(imgSoporte, GrhPath & "BotonOpcionesSoporte.jpg", _
                                    GrhPath & "BotonOpcionesSoporteRollover.jpg", _
                                    GrhPath & "BotonOpcionesSoporteClick.jpg", Me)
                                    
    Call cBotonTutorial.Initialize(imgTutorial, GrhPath & "BotonOpcionesTutorial.jpg", _
                                    GrhPath & "BotonOpcionesTutorialRollover.jpg", _
                                    GrhPath & "BotonOpcionesTutorialClick.jpg", Me)
                                    
    Call cBotonSalir.Initialize(imgSalir, GrhPath & "BotonOpcionesSalir.jpg", _
                                    GrhPath & "BotonOpcionesSalirRollover.jpg", _
                                    GrhPath & "BotonOpcionesSalirClick.jpg", Me)
                                    
    ' Let's disable the Radio
    Call cBotonRadio.EnableButton(False)
                                        
    Set picCheckBox = LoadPicture(GrhPath & "BotonOpcionesSalir.jpg")
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmOpciones.frm")
End Sub


Private Sub LoadUserConfig()
On Error GoTo ErrHandler
  

    ' Load music config
    Slider1(0).Enabled = GameConfig.Sounds.bMusicEnabled
    Slider1(0).value = GameConfig.Sounds.MusicVolume
    
    If GameConfig.Sounds.bMusicEnabled Then
        imgChkMusica.Picture = picCheckBox
    End If
    
    
    ' Load Sound config
    
    Slider1(1).Enabled = GameConfig.Sounds.bSoundsEnabled
    Slider1(1).value = GameConfig.Sounds.SoundsVolume
    
    If GameConfig.Sounds.bSoundsEnabled Then
        imgChkSonidos.Picture = picCheckBox
    End If
    
    If GameConfig.Sounds.bSoundEffectsEnabled Then
        imgChkEfectosSonido.Picture = picCheckBox
    End If
    
    ' Load Sound Effects config
    bSoundEffectsActivated = Audio.SoundEffectsActivated
    
    txtCantMensajes.text = CStr(DialogosClanes.CantidadDialogos)
    
    If DialogosClanes.Activo Then
        imgChkGuildMessagePantalla.Picture = picCheckBox
    Else
        imgChkGuildMessageConsola.Picture = picCheckBox
    End If
    
    If GameConfig.Guilds.bShowGuildNews Then
        imgChkMostrarNews.Picture = picCheckBox
    Else
        imgChkNoMostrarNews.Picture = picCheckBox
    End If
        
    If GameConfig.FragShooter.bShootWhenKill Then imgChkRequiredLvl.Picture = picCheckBox
    If GameConfig.FragShooter.bShootWhenDied Then imgChkAlMorir.Picture = picCheckBox
    If Not GameConfig.FragShooter.bEnabled Then imgChkDesactivarFragShooter.Picture = picCheckBox
    
    txtLevel = GameConfig.FragShooter.EnemyLevelGreaterThan
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserConfig de frmOpciones.frm")
End Sub

Private Sub Slider1_Change(Index As Integer)
On Error GoTo ErrHandler
  
    Select Case Index
        Case 0
            GameConfig.Sounds.MusicVolume = Slider1(0).value
            Audio.MusicVolume = GameConfig.Sounds.MusicVolume
        Case 1
            GameConfig.Sounds.SoundsVolume = Slider1(1).value
            Audio.SoundVolume = GameConfig.Sounds.SoundsVolume

    End Select
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Slider1_Change de frmOpciones.frm")
End Sub

Private Sub Slider1_Scroll(Index As Integer)
On Error GoTo ErrHandler
  
    Select Case Index
        Case 0
            GameConfig.Sounds.MusicVolume = Slider1(0).value
            Audio.MusicVolume = GameConfig.Sounds.MusicVolume
        Case 1
            GameConfig.Sounds.SoundsVolume = Slider1(1).value
            Audio.SoundVolume = GameConfig.Sounds.SoundsVolume
    End Select
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Slider1_Scroll de frmOpciones.frm")
End Sub
