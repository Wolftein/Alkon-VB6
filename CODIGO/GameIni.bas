Attribute VB_Name = "GameIni"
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
'
' [MODULE DESCRIPTION]
' This module is intended to include all kind of operations related to
' Loading and Saving game initialization configurations.


Option Explicit

Public ChatRoom() As clsChatRoom

Public Type tCabecera 'Cabecera de los con
    Desc As String * 255
    CRC As Long
    MagicWord As Long
End Type

Public Type tGameIni
    Puerto As Long
    Musica As Byte
    fx As Byte
    tip As Byte
    Password As String
    Name As String
    DirGraficos As String
    DirSonidos As String
    DirMusica As String
    DirMapas As String
    NumeroDeBMPs As Long
    NumeroMapas As Integer
    CheckedResolution As Boolean
    SavedResolution As Boolean
End Type

Public Type tSetupMods
    bDinamic    As Boolean
    byMemory    As Byte
    bUseVideo   As Boolean
    bNoMusic    As Boolean
    bNoSound    As Boolean
    bNoRes      As Boolean ' 24/06/2006 - ^[GS]^
    bNoSoundEffects As Boolean
    sGraficos   As String * 13
    bGuildNews  As Boolean ' 11/19/09
    bDie        As Boolean ' 11/23/09 - FragShooter
    bKill       As Boolean ' 11/23/09 - FragShooter
    byMurderedLevel As Byte ' 11/23/09 - FragShooter
    bActive     As Boolean
    bGldMsgConsole As Boolean
    bCantMsgs   As Byte
    bRightClick As Boolean
    ddexConfig As DDEXCFG
    ddexConfigured As Boolean
    ddexSelectedPlugin As String
End Type

Public ClientSetup As tSetupMods

Public MiCabecera As tCabecera
Public Config_Inicio As tGameIni

Public Sub IniciarCabecera(ByRef Cabecera As tCabecera)
On Error GoTo ErrHandler
  
    Cabecera.Desc = "Argentum Online by Noland Studios. Copyright Noland-Studios 2001, pablomarquez@noland-studios.com.ar"
    Cabecera.CRC = Rnd * 100
    Cabecera.MagicWord = Rnd * 10
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub IniciarCabecera de GameIni.bas")
End Sub

Public Function LeerGameIni() As tGameIni
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim GameIni As tGameIni
    N = FreeFile
    Open App.path & "\init\Inicio.con" For Binary As #N
    Get #N, , MiCabecera
    
    Get #N, , GameIni
    
    Close #N

    LeerGameIni = GameIni
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function LeerGameIni de GameIni.bas")
End Function

Public Sub LoadDefaultGamePaths()
    ' Check if the default data isn't loaded, then use the default values.
On Error GoTo ErrHandler
  
    If Config_Inicio.DirGraficos = vbNullString Then
        Config_Inicio.DirGraficos = "Graficos"
    End If
    
    If Config_Inicio.DirMapas = vbNullString Then
        Config_Inicio.DirMapas = "Mapas"
    End If
    
    If Config_Inicio.DirMusica = vbNullString Then
        Config_Inicio.DirMusica = "Midi"
    End If
    
    If Config_Inicio.DirSonidos = vbNullString Then
        Config_Inicio.DirSonidos = "WAV"
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadDefaultGamePaths de GameIni.bas")
End Sub

Public Sub EscribirGameIni(ByRef GameIniConfiguration As tGameIni)
On Error GoTo ErrHandler
  
On Local Error Resume Next

Dim N As Integer
N = FreeFile
Open App.path & "\init\Inicio.con" For Binary As #N
Put #N, , MiCabecera
Put #N, , GameIniConfiguration
Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EscribirGameIni de GameIni.bas")
End Sub

Public Sub LoadUserConfig()
On Error GoTo ErrHandler
    
    Dim iniMan As clsIniManager
    Set iniMan = New clsIniManager
    Dim sPath As String
    
    sPath = App.path & INIT_PATH & "UserConfig.ini"
    
    If Not FileExist(sPath, vbArchive) Then
        ' Create a default configuration file if it's not present
        Call LoadDefaultUserConfig
    End If
    
    Call iniMan.Initialize(sPath)
    
    ' Load GraphicsEngine Config
    If iniMan.KeyExists("GraphicsEngine") Then
        ClientSetup.ddexConfig.api = API_grafica.OGL ' This is not used anymore, but needed. FUCK YOU LOOPZER!
        ClientSetup.ddexConfig.isDefferal = iniMan.GetValue("GraphicsEngine", "UseDeferral")
        ClientSetup.ddexConfig.memoria = iniMan.GetValue("GraphicsEngine", "MemoryMode")
        ClientSetup.ddexConfig.Modo = iniMan.GetValue("GraphicsEngine", "VideoMode")
        ClientSetup.ddexConfig.MODO2 = iniMan.GetValue("GraphicsEngine", "VertexMode")
        ClientSetup.ddexConfig.vsync = 0 ' Not used anymore, but needed.
        ClientSetup.ddexSelectedPlugin = iniMan.GetValue("GraphicsEngine", "SelectedPlugin")
        ClientSetup.ddexConfigured = True
    Else
        'Load the default graphics
        Call LoadDefaultUserConfig
    End If
    
    Call Mod_Weather.WeatherReadConfig(iniMan)
    Call Mod_SimpleRender.SimpleRenderReadConfig(iniMan)
    
    ' Check if there's a ddex plugin selected
    If ClientSetup.ddexSelectedPlugin = "" Then
        ClientSetup.ddexSelectedPlugin = "DDEX_DX9.dll"
    End If
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserConfig de mod_GameIni.bas")
End Sub

Public Sub SaveUserConfig()
On Error GoTo ErrHandler:
    Dim iniMan As clsIniManager
    Set iniMan = New clsIniManager
    Dim sPath As String
    Dim oFile As Integer
    
    sPath = App.path & INIT_PATH & "UserConfig.ini"
    
    If Not FileExist(sPath, vbArchive) Then
        ' Create an empty file if don't exists.
        oFile = FreeFile
        Open sPath For Append As #oFile
            
        Close #oFile
    End If
        
    Call iniMan.Initialize(sPath)
    
    Call iniMan.ChangeValue("GraphicsEngine", "UseDeferral", ClientSetup.ddexConfig.isDefferal)
    Call iniMan.ChangeValue("GraphicsEngine", "MemoryMode", ClientSetup.ddexConfig.memoria)
    Call iniMan.ChangeValue("GraphicsEngine", "VideoMode", ClientSetup.ddexConfig.Modo)
    Call iniMan.ChangeValue("GraphicsEngine", "VertexMode", ClientSetup.ddexConfig.MODO2)
    Call iniMan.ChangeValue("GraphicsEngine", "SelectedPlugin", ClientSetup.ddexSelectedPlugin)
    Call iniMan.DumpFile(sPath)
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveUserConfig de mod_GameIni.bas")
    
End Sub


Private Sub LoadDefaultUserConfig()
On Error GoTo ErrHandler:

    ClientSetup.ddexConfig.api = API_grafica.OGL ' This is not used anymore, but needed. FUCK YOU LOOPZER!
    ClientSetup.ddexConfig.isDefferal = 1
    ClientSetup.ddexConfig.memoria = MODO_MEMORIA.DX9_MEM_A
    ClientSetup.ddexConfig.Modo = Modo.DX9_HARD
    ClientSetup.ddexConfig.MODO2 = MODO2.DX9_VH
    ClientSetup.ddexConfig.vsync = 0 ' Not used anymore, but needed.
    ClientSetup.ddexSelectedPlugin = "DDEX_DX9.dll"
    
    'Save the default values.
    Call SaveUserConfig
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadDefaultUserConfig de mod_GameIni.bas")
  
End Sub

