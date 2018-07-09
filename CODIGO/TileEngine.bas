Attribute VB_Name = "Mod_TileEngine"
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

'''
''' DDEX
'''

Public colorAnimation As Cls_DDEXColorAnimation
Public DayLightAnimation As Cls_DDEXColorAnimation
Public MainDDEX As Cls_DDEx
Public MainDDEXUI As Cls_DDExUI
Public MainNativeRender As Cls_NativeRender

''''''''''''''''''''''''''''''''''''''''''
'Map sizes in tiles
Public Const XMaxMapSize As Byte = 100
Public Const XMinMapSize As Byte = 1
Public Const YMaxMapSize As Byte = 100
Public Const YMinMapSize As Byte = 1

Private Const GrhFogata As Integer = 1521

''
'Sets a Grh animation to loop indefinitely.
Private Const INFINITE_LOOPS As Integer = -1


'Encabezado bmp
Type BITMAPFILEHEADER
    bfType As Integer
    bfSize As Long
    bfReserved1 As Integer
    bfReserved2 As Integer
    bfOffBits As Long
End Type

'Info del encabezado del bmp
Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

'Posicion en un mapa
Public Type Position
    x As Long
    y As Long
End Type

'Posicion en el Mundo
Public Type WorldPos
    Map As Integer
    x As Integer
    y As Integer
End Type

'Contiene info acerca de donde se puede encontrar un grh tamaño y animacion
Public Type GrhData
    sX As Integer
    sY As Integer
    
    fileNum As Long
    
    pixelWidth As Integer
    pixelHeight As Integer
    
    TileWidth As Single
    TileHeight As Single
    
    NumFrames As Integer
    Frames() As Long
    
    Speed As Single
End Type

'apunta a una estructura grhdata y mantiene la animacion
Public Type Grh
    grhIndex As Integer
    FrameCounter As Single
    Speed As Single
    Started As Byte
    Loops As Integer
End Type

'Lista de cuerpos
Public Type BodyData
    Walk(E_Heading.NORTH To E_Heading.WEST) As Grh
    HeadOffset As Position
End Type

'Lista de cabezas
Public Type HeadData
    Head(E_Heading.NORTH To E_Heading.WEST) As Grh
End Type

'Lista de las animaciones de las armas
Type WeaponAnimData
    WeaponWalk(E_Heading.NORTH To E_Heading.WEST) As Grh
End Type

'Lista de las animaciones de los escudos
Type ShieldAnimData
    ShieldWalk(E_Heading.NORTH To E_Heading.WEST) As Grh
End Type

'Fx
Public Type CharFx
    FxGrh As Grh
    FxIndex As Integer
End Type

'Apariencia del personaje
Public Type Char
    active As Byte
    Heading As E_Heading
    Pos As Position
    
    iHead As Integer
    iBody As Integer
    Body As BodyData
    Head As HeadData
    Casco As HeadData
    Arma As WeaponAnimData
    Escudo As ShieldAnimData
    UsandoArma As Boolean
    
    fx(0 To 10) As CharFx
    LastFx As Byte
    
    glowfX As Grh
    glowFxIndex As Integer
    glowEnabled As Boolean
    
    Criminal As Byte
    Atacable As Boolean
    
    Nombre As String
    
    scrollDirectionX As Integer
    scrollDirectionY As Integer
    
    Moving As Byte
    MoveOffsetX As Single
    MoveOffsetY As Single
    
    pie As Boolean
    muerto As Boolean
    invisible As Boolean
    priv As Byte
    overHeadAnimation As IAnimation

    auraIndex As Integer
    ' NPC attributes
    bHostile As Boolean
    bMerchant As Boolean
    NpcNumber As Integer
    IsSailing As Boolean
End Type

'Info de un objeto
Public Type Obj
    ObjIndex As Integer
    Amount As Integer
    Luminous As Boolean
    LightOffsetX As Integer
    LightOffsetY As Integer
    LightSize As Integer
End Type

'Tipo de las celdas del mapa
Public Type MapBlock
    Graphic(1 To 4) As Grh
    CharIndex As Integer
    ObjGrh As Grh
    
    NpcIndex As Integer
    OBJInfo As Obj
    TileExit As WorldPos
    Blocked As Byte
    
    Trigger As Integer
End Type

'Info de cada mapa
Public Type MapInfo
    Music As String
    Name As String
    StartPos As WorldPos
    MapVersion As Integer
End Type

'DX7 Objects
Public DirectX As DirectX7
Public DirectDraw As DirectDraw7
Private PrimarySurface As DirectDrawSurface7
Private PrimaryClipper As DirectDrawClipper
Private BackBufferSurface As DirectDrawSurface7

'Mini map
Public SupBMiniMap As DirectDrawSurface7
Public SupMiniMap As DirectDrawSurface7
Public fMiniMapMod As Single  ' Size modifier

Public IniPath As String
Public MapPath As String


'Bordes del mapa
Public MinXBorder As Byte
Public MaxXBorder As Byte
Public MinYBorder As Byte
Public MaxYBorder As Byte

'Status del user
Public CurMap As Integer 'Mapa actual
Public UserIndex As Integer
Public UserMoving As Byte
Public UserBody As Integer
Public UserHead As Integer
Public UserPos As Position 'Posicion
Public AddtoUserPos As Position 'Si se mueve
Public UserCharIndex As Integer

Public EngineRun As Boolean

Public FPS As Long
Public FramesPerSecCounter As Long
Private fpsLastCheck As Long

'Tamaño del la vista en Tiles
Private WindowTileWidth As Integer
Private WindowTileHeight As Integer

Private HalfWindowTileWidth As Integer
Private HalfWindowTileHeight As Integer

'Offset del desde 0,0 del main view
Private MainViewTop As Integer
Private MainViewLeft As Integer

'Cuantos tiles el engine mete en el BUFFER cuando
'dibuja el mapa. Ojo un tamaño muy grande puede
'volver el engine muy lento
Public TileBufferSize As Integer

Private TileBufferPixelOffsetX As Integer
Private TileBufferPixelOffsetY As Integer

'Tamaño de los tiles en pixels
Public TilePixelHeight As Integer
Public TilePixelWidth As Integer

'Number of pixels the engine scrolls per frame. MUST divide evenly into pixels per tile
Public ScrollPixelsPerFrameX As Integer
Public ScrollPixelsPerFrameY As Integer

Dim timerElapsedTime As Single
Public timerTicksPerFrame As Single
Dim engineBaseSpeed As Single


Public NumBodies As Integer
Public Numheads As Integer
Public NumFxs As Integer

Public NumChars As Integer
Public LastChar As Integer
Public NumWeaponAnims As Integer
Public NumShieldAnims As Integer


Private MainDestRect   As RECT
Private MainViewRect   As RECT
Private BackBufferRect As RECT

Public MainViewWidth As Integer
Public MainViewHeight As Integer

Private MouseTileX As Byte
Private MouseTileY As Byte




'¿?¿?¿?¿?¿?¿?¿?¿?¿?¿Graficos¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?
Public GrhData() As GrhData 'Guarda todos los grh
Public BodyData() As BodyData
Public HeadData() As HeadData
Public FxData() As tIndiceFx
Public WeaponAnimData() As WeaponAnimData
Public ShieldAnimData() As ShieldAnimData
Public CascoAnimData() As HeadData
'¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?

'¿?¿?¿?¿?¿?¿?¿?¿?¿?¿Mapa?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?
Public MapData() As MapBlock ' Mapa
Public MapInfo As MapInfo ' Info acerca del mapa en uso
'¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?

Public bRain        As Boolean 'está raineando?
Public bTecho       As Boolean 'hay techo?
Public brstTick     As Long

Private RLluvia(7)  As RECT  'RECT de la lluvia
Private iFrameIndex As Byte  'Frame actual de la LL
Private llTick      As Long  'Contador
Private LTLluvia(4) As Integer

Public charlist(1 To 10000) As Char

#If SeguridadAlkon Then

Public MI(1 To 1233) As clsManagerInvisibles
Public CualMI As Integer

#End If

' Used by GetTextExtentPoint32
Private Type size
    cx As Long
    cy As Long
End Type

'[CODE 001]:MatuX
Public Enum PlayLoop
    plNone = 0
    plLluviain = 1
    plLluviaout = 2
End Enum
'[END]'
'
'       [END]
'¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?

#If ConAlfaB Then

Private Declare Function BltAlphaFast Lib "vbabdx" (ByRef lpDDSDest As Any, ByRef lpDDSSource As Any, ByVal iWidth As Long, ByVal iHeight As Long, _
        ByVal pitchSrc As Long, ByVal pitchDst As Long, ByVal dwMode As Long) As Long
Private Declare Function BltEfectoNoche Lib "vbabdx" (ByRef lpDDSDest As Any, ByVal iWidth As Long, ByVal iHeight As Long, _
        ByVal pitchDst As Long, ByVal dwMode As Long) As Long

#End If

Public Const SRCCOPY = &HCC0020        ' (DWORD) dest = origen
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long

Private Declare Function GetObjectGDI Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, ByRef lpObject As Any) As Long

'Very percise counter 64bit system counter
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long

'Text width computation. Needed to center text.
Private Declare Function GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32A" (ByVal hdc As Long, ByVal lpsz As String, ByVal cbString As Long, lpSize As size) As Long

Private Declare Function SetPixel Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long, ByVal crColor As Long) As Long
Public Declare Function GetPixel Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long) As Long
Private midX As Integer
Private midY As Integer
Public MainAuraManager As Cls_AuraManager


Sub CargarCabezas()
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim I As Long
    Dim Numheads As Integer
    Dim Miscabezas() As tIndiceCabeza
    
    N = FreeFile()
    Open App.path & "\init\Cabezas.ind" For Binary Access Read As #N
    
    'cabecera
    Get #N, , MiCabecera
    
    'num de cabezas
    Get #N, , Numheads
    
    'Resize array
    ReDim HeadData(0 To Numheads) As HeadData
    ReDim Miscabezas(0 To Numheads) As tIndiceCabeza
    
    For I = 1 To Numheads
        Get #N, , Miscabezas(I)
        
        If Miscabezas(I).Head(1) Then
            Call InitGrh(HeadData(I).Head(1), Miscabezas(I).Head(1), 0)
            Call InitGrh(HeadData(I).Head(2), Miscabezas(I).Head(2), 0)
            Call InitGrh(HeadData(I).Head(3), Miscabezas(I).Head(3), 0)
            Call InitGrh(HeadData(I).Head(4), Miscabezas(I).Head(4), 0)
        End If
    Next I
    
    Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarCabezas de TileEngine.bas")
End Sub

Sub CargarCascos()
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim I As Long
    Dim NumCascos As Integer

    Dim Miscabezas() As tIndiceCabeza
    
    N = FreeFile()
    Open App.path & "\init\Cascos.ind" For Binary Access Read As #N
    
    'cabecera
    Get #N, , MiCabecera
    
    'num de cabezas
    Get #N, , NumCascos
    
    'Resize array
    ReDim CascoAnimData(0 To NumCascos) As HeadData
    ReDim Miscabezas(0 To NumCascos) As tIndiceCabeza
    
    For I = 1 To NumCascos
        Get #N, , Miscabezas(I)
        
        If Miscabezas(I).Head(1) Then
            Call InitGrh(CascoAnimData(I).Head(1), Miscabezas(I).Head(1), 0)
            Call InitGrh(CascoAnimData(I).Head(2), Miscabezas(I).Head(2), 0)
            Call InitGrh(CascoAnimData(I).Head(3), Miscabezas(I).Head(3), 0)
            Call InitGrh(CascoAnimData(I).Head(4), Miscabezas(I).Head(4), 0)
        End If
    Next I
    
    Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarCascos de TileEngine.bas")
End Sub

Sub CargarCuerpos()
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim I As Long
    Dim NumCuerpos As Integer
    Dim MisCuerpos() As tIndiceCuerpo
    
    N = FreeFile()
    Open App.path & "\init\Personajes.ind" For Binary Access Read As #N
    
    'cabecera
    Get #N, , MiCabecera
    
    'num de cabezas
    Get #N, , NumCuerpos
    
    'Resize array
    ReDim BodyData(0 To NumCuerpos) As BodyData
    ReDim MisCuerpos(0 To NumCuerpos) As tIndiceCuerpo
    
    For I = 1 To NumCuerpos
        Get #N, , MisCuerpos(I)
        
        If MisCuerpos(I).Body(1) Then
            InitGrh BodyData(I).Walk(1), MisCuerpos(I).Body(1), 0
            InitGrh BodyData(I).Walk(2), MisCuerpos(I).Body(2), 0
            InitGrh BodyData(I).Walk(3), MisCuerpos(I).Body(3), 0
            InitGrh BodyData(I).Walk(4), MisCuerpos(I).Body(4), 0
            
            BodyData(I).HeadOffset.x = MisCuerpos(I).HeadOffsetX
            BodyData(I).HeadOffset.y = MisCuerpos(I).HeadOffsetY
        End If
    Next I
    
    Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarCuerpos de TileEngine.bas")
End Sub

Sub CargarFxs()
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim I As Long
    Dim NumFxs As Integer
    
    N = FreeFile()
    Open App.path & "\init\Fxs.ind" For Binary Access Read As #N
    
    'cabecera
    Get #N, , MiCabecera
    
    'num de cabezas
    Get #N, , NumFxs
    
    'Resize array
    ReDim FxData(1 To NumFxs) As tIndiceFx
    
    For I = 1 To NumFxs
        Get #N, , FxData(I)
    Next I
    
    Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarFxs de TileEngine.bas")
End Sub

Sub CargarTips()
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim I As Long
    Dim NumTips As Integer
    
    N = FreeFile
    Open App.path & "\init\Tips.ayu" For Binary Access Read As #N
    
    'cabecera
    Get #N, , MiCabecera
    
    'num de cabezas
    Get #N, , NumTips
    
    'Resize array
    ReDim Tips(1 To NumTips) As String * 255
    
    For I = 1 To NumTips
        Get #N, , Tips(I)
    Next I
    
    Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarTips de TileEngine.bas")
End Sub

Sub CargarArrayLluvia()
On Error GoTo ErrHandler
  
    Dim N As Integer
    Dim I As Long
    Dim Nu As Integer
    
    N = FreeFile()
    Open App.path & "\init\fk.ind" For Binary Access Read As #N
    
    'cabecera
    Get #N, , MiCabecera
    
    'num de cabezas
    Get #N, , Nu
    
    'Resize array
    ReDim bLluvia(1 To Nu) As Byte
    
    For I = 1 To Nu
        Get #N, , bLluvia(I)
    Next I
    
    Close #N
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarArrayLluvia de TileEngine.bas")
End Sub

Sub ConvertCPtoTP(ByVal viewPortX As Integer, ByVal viewPortY As Integer, ByRef tx As Byte, ByRef tY As Byte)
'******************************************
'Converts where the mouse is in the main window to a tile position. MUST be called eveytime the mouse moves.
'******************************************
On Error GoTo ErrHandler
  
midX = (WindowTileWidth / 2)
midY = (WindowTileHeight / 2)

    tx = (UserPos.x - midX) + viewPortX \ TilePixelWidth
    tY = (UserPos.y - midY) + viewPortY \ TilePixelHeight
   If tx <= 0 Then tx = 1
   If tY <= 0 Then tY = 1
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ConvertCPtoTP de TileEngine.bas")
End Sub

Sub MakeChar(ByVal CharIndex As Integer, ByVal Body As Integer, ByVal Head As Integer, ByVal Heading As Byte, ByVal x As Integer, ByVal y As Integer, ByVal Arma As Integer, ByVal Escudo As Integer, ByVal Casco As Integer)
On Error GoTo ErrHandler
  
On Error Resume Next
    'Apuntamos al ultimo Char
    If CharIndex > LastChar Then LastChar = CharIndex
    
    With charlist(CharIndex)
        'If the char wasn't allready active (we are rewritting it) don't increase char count
        If .active = 0 Then _
            NumChars = NumChars + 1
        
        If Arma = 0 Then Arma = 2
        If Escudo = 0 Then Escudo = 2
        If Casco = 0 Then Casco = 2
        
        .iHead = Head
        .iBody = Body
        .Head = HeadData(Head)
        If Body < 0 Then
            Body = Not Body
            InitGrh .Body.Walk(1), Body
            InitGrh .Body.Walk(2), Body
            InitGrh .Body.Walk(3), Body
            InitGrh .Body.Walk(4), Body
        Else
            .Body = BodyData(Body)
        End If
        
        .Arma = WeaponAnimData(Arma)
        .Escudo = ShieldAnimData(Escudo)
        .Casco = CascoAnimData(Casco)
        
        .Heading = Heading
        
        'Reset moving stats
        .Moving = 0
        .MoveOffsetX = 0
        .MoveOffsetY = 0
        
        'Update position
        .Pos.x = x
        .Pos.y = y
        
        'Make active
        .active = 1
        .auraIndex = -1
    End With
    
    'Plot on map
    MapData(x, y).CharIndex = CharIndex
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MakeChar de TileEngine.bas")
End Sub

Sub ResetCharInfo(ByVal CharIndex As Integer)
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    With charlist(CharIndex)
        .active = 0
        .Criminal = 0
        .Atacable = False
        .auraIndex = -1
        For I = 0 To .LastFx
            .fx(I).FxIndex = 0
        Next I
        
        .glowFxIndex = 0
        .invisible = False
        
#If SeguridadAlkon Then
        Call MI(CualMI).ResetInvisible(CharIndex)
#Else
        .invisible = False
#End If
        
        .Moving = 0
        .muerto = False
        .Nombre = ""
        .pie = False
        .Pos.x = 0
        .Pos.y = 0
        .UsandoArma = False
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ResetCharInfo de TileEngine.bas")
End Sub

Sub EraseChar(ByVal CharIndex As Integer)
'*****************************************************************
'Erases a character from CharList and map
'*****************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next
    charlist(CharIndex).active = 0
    
    'Update lastchar
    If CharIndex = LastChar Then
        Do Until charlist(LastChar).active = 1
            LastChar = LastChar - 1
            If LastChar = 0 Then Exit Do
        Loop
    End If
    
    MapData(charlist(CharIndex).Pos.x, charlist(CharIndex).Pos.y).CharIndex = 0
    
    'Remove char's dialog
    Call Dialogos.RemoveDialog(CharIndex)
    
    Call ResetCharInfo(CharIndex)
    
    'Update NumChars
    NumChars = NumChars - 1
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EraseChar de TileEngine.bas")
End Sub

Public Sub InitGrh(ByRef Grh As Grh, ByVal grhIndex As Integer, Optional ByVal Started As Byte = 2)
'*****************************************************************
'Sets up a grh. MUST be done before rendering
'*****************************************************************
On Error GoTo ErrHandler
  
    Grh.grhIndex = grhIndex
    If grhIndex = 0 Then Exit Sub
    
    If Started = 2 Then
        If GrhData(Grh.grhIndex).NumFrames > 1 Then
            Grh.Started = 1
        Else
            Grh.Started = 0
        End If
    Else
        'Make sure the graphic can be started
        If GrhData(Grh.grhIndex).NumFrames = 1 Then Started = 0
        Grh.Started = Started
    End If
    
    
    If Grh.Started Then
        Grh.Loops = INFINITE_LOOPS
    Else
        Grh.Loops = 0
    End If
    
    Grh.FrameCounter = 1
    Grh.Speed = GrhData(Grh.grhIndex).Speed
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitGrh de TileEngine.bas")
End Sub

Sub MoveCharbyHead(ByVal CharIndex As Integer, ByVal nHeading As E_Heading)
'*****************************************************************
'Starts the movement of a character in nHeading direction
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim addX As Integer
    Dim addY As Integer
    Dim x As Integer
    Dim y As Integer
    Dim nX As Integer
    Dim nY As Integer
    
    With charlist(CharIndex)
        x = .Pos.x
        y = .Pos.y
        
        'Figure out which way to move
        Select Case nHeading
            Case E_Heading.NORTH
                addY = -1
        
            Case E_Heading.EAST
                addX = 1
        
            Case E_Heading.SOUTH
                addY = 1
            
            Case E_Heading.WEST
                addX = -1
        End Select
        
        nX = x + addX
        nY = y + addY
        
        MapData(nX, nY).CharIndex = CharIndex
        .Pos.x = nX
        .Pos.y = nY
        MapData(x, y).CharIndex = 0
        
        .MoveOffsetX = -1 * (TilePixelWidth * addX)
        .MoveOffsetY = -1 * (TilePixelHeight * addY)
        
        .Moving = 1
        .Heading = nHeading
        
        .scrollDirectionX = addX
        .scrollDirectionY = addY
    End With
    
    If UserEstado = 0 Then Call DoPasosFx(CharIndex)
    
    'areas viejos
    If (nY < MinLimiteY) Or (nY > MaxLimiteY) Or (nX < MinLimiteX) Or (nX > MaxLimiteX) Then
        If CharIndex <> UserCharIndex Then
            Call EraseChar(CharIndex)
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MoveCharbyHead de TileEngine.bas")
End Sub

Public Sub DoFogataFx()
On Error GoTo ErrHandler
  
    Dim location As Position
    
    If bFogata Then
        bFogata = HayFogata(location)
        If Not bFogata Then
            Call Audio.StopWave(FogataBufferIndex)
            FogataBufferIndex = 0
        End If
    Else
        bFogata = HayFogata(location)
        If bFogata And FogataBufferIndex = 0 Then FogataBufferIndex = Audio.PlayWave("fuego.wav", location.x, location.y, LoopStyle.Enabled)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoFogataFx de TileEngine.bas")
End Sub

Public Function EstaPCarea(ByVal CharIndex As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 09/21/2010
' 09/21/2010: C4b3z0n - Changed from Private Funtion tu Public Function.
'***************************************************
On Error GoTo ErrHandler
  
    With charlist(CharIndex).Pos
        EstaPCarea = .x > UserPos.x - MinXBorder And .x < UserPos.x + MinXBorder And .y > UserPos.y - MinYBorder And .y < UserPos.y + MinYBorder
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EstaPCarea de TileEngine.bas")
End Function

Sub DoPasosFx(ByVal CharIndex As Integer)
On Error GoTo ErrHandler
  
    If Not charlist(CharIndex).IsSailing Then
        With charlist(CharIndex)
            If Not .muerto And EstaPCarea(CharIndex) And (.priv = 0 Or .priv > 5) Then
                .pie = Not .pie
                
                If .pie Then
                    Call Audio.PlayWave(SND_PASOS1, .Pos.x, .Pos.y)
                Else
                    Call Audio.PlayWave(SND_PASOS2, .Pos.x, .Pos.y)
                End If
            End If
        End With
    Else
' TODO : Actually we would have to check if the CharIndex char is in the water or not....
        Call Audio.PlayWave(SND_NAVEGANDO, charlist(CharIndex).Pos.x, charlist(CharIndex).Pos.y)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoPasosFx de TileEngine.bas")
End Sub

Sub MoveCharbyPos(ByVal CharIndex As Integer, ByVal nX As Integer, ByVal nY As Integer)
On Error GoTo ErrHandler
  
On Error Resume Next
    Dim x As Integer
    Dim y As Integer
    Dim addX As Integer
    Dim addY As Integer
    Dim nHeading As E_Heading
    
    With charlist(CharIndex)
        x = .Pos.x
        y = .Pos.y
        
        MapData(x, y).CharIndex = 0
        
        addX = nX - x
        addY = nY - y
        
        If Sgn(addX) = 1 Then
            nHeading = E_Heading.EAST
        ElseIf Sgn(addX) = -1 Then
            nHeading = E_Heading.WEST
        ElseIf Sgn(addY) = -1 Then
            nHeading = E_Heading.NORTH
        ElseIf Sgn(addY) = 1 Then
            nHeading = E_Heading.SOUTH
        End If
        
        MapData(nX, nY).CharIndex = CharIndex
        
        .Pos.x = nX
        .Pos.y = nY
        
        .MoveOffsetX = -1 * (TilePixelWidth * addX)
        .MoveOffsetY = -1 * (TilePixelHeight * addY)
        
        .Moving = 1
        .Heading = nHeading
        
        .scrollDirectionX = Sgn(addX)
        .scrollDirectionY = Sgn(addY)
        
        'parche para que no medite cuando camina
        If .fx(0).FxIndex = FxMeditar.CHICO Or .fx(0).FxIndex = FxMeditar.GRANDE Or .fx(0).FxIndex = FxMeditar.MEDIANO Or .fx(0).FxIndex = FxMeditar.XGRANDE Or .fx(0).FxIndex = FxMeditar.XXGRANDE Then
            .fx(0).FxIndex = 0
        End If
    End With
    
    If Not EstaPCarea(CharIndex) Then Call Dialogos.RemoveDialog(CharIndex)
    
    If (nY < MinLimiteY) Or (nY > MaxLimiteY) Or (nX < MinLimiteX) Or (nX > MaxLimiteX) Then
        Call EraseChar(CharIndex)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MoveCharbyPos de TileEngine.bas")
End Sub

Sub MoveScreen(ByVal nHeading As E_Heading)
'******************************************
'Starts the screen moving in a direction
'******************************************
On Error GoTo ErrHandler
  
    Dim x As Integer
    Dim y As Integer
    Dim tx As Integer
    Dim tY As Integer
    
    'Figure out which way to move
    Select Case nHeading
        Case E_Heading.NORTH
            y = -1
        
        Case E_Heading.EAST
            x = 1
        
        Case E_Heading.SOUTH
            y = 1
        
        Case E_Heading.WEST
            x = -1
    End Select
    
    'Fill temp pos
    tx = UserPos.x + x
    tY = UserPos.y + y
    
    'Check to see if its out of bounds
    If tx < MinXBorder Or tx > MaxXBorder Or tY < MinYBorder Or tY > MaxYBorder Then
        Exit Sub
    Else
        'Start moving... MainLoop does the rest
        AddtoUserPos.x = x
        UserPos.x = tx
        AddtoUserPos.y = y
        UserPos.y = tY
        UserMoving = 1
        
        bTecho = IIf(MapData(UserPos.x, UserPos.y).Trigger = 1 Or _
                MapData(UserPos.x, UserPos.y).Trigger = 2 Or _
                MapData(UserPos.x, UserPos.y).Trigger = 4, True, False)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MoveScreen de TileEngine.bas")
End Sub

Private Function HayFogata(ByRef location As Position) As Boolean
On Error GoTo ErrHandler
  
    Dim J As Long
    Dim k As Long
    
    For J = UserPos.x - 8 To UserPos.x + 8
        For k = UserPos.y - 6 To UserPos.y + 6
            If InMapBounds(J, k) Then
                If MapData(J, k).ObjGrh.grhIndex = GrhFogata Then
                    location.x = J
                    location.y = k
                    
                    HayFogata = True
                    Exit Function
                End If
            End If
        Next k
    Next J
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HayFogata de TileEngine.bas")
End Function

Function NextOpenChar() As Integer
'*****************************************************************
'Finds next open char slot in CharList
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim loopc As Long
    Dim Dale As Boolean
    
    loopc = 1
    Do While charlist(loopc).active And Dale
        loopc = loopc + 1
        Dale = (loopc <= UBound(charlist))
    Loop
    
    NextOpenChar = loopc
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NextOpenChar de TileEngine.bas")
End Function

''
' Loads grh data using the new file format.
'
' @return   True if the load was successfull, False otherwise.

Private Function LoadGrhData() As Boolean
On Error GoTo ErrorHandler
    Dim Grh As Long
    Dim Frame As Long
    Dim grhCount As Long
    Dim handle As Integer
    Dim fileVersion As Long
    
    'Open files
    handle = FreeFile()
    
    Open IniPath & GraphicsFile For Binary Access Read As handle
    Seek #1, 1
    
    'Get file version
    Get handle, , fileVersion
    
    'Get number of grhs
    Get handle, , grhCount
    
    'Resize arrays
    ReDim GrhData(1 To grhCount) As GrhData
    
    While Not EOF(handle)
        Get handle, , Grh
        
        If Grh <> 0 Then
            With GrhData(Grh)
                'Get number of frames
                Get handle, , .NumFrames
                If .NumFrames <= 0 Then GoTo ErrorHandler
                
                ReDim .Frames(1 To GrhData(Grh).NumFrames)
                
                If .NumFrames > 1 Then
                    'Read a animation GRH set
                    For Frame = 1 To .NumFrames
                        Get handle, , .Frames(Frame)
                        If .Frames(Frame) <= 0 Or .Frames(Frame) > grhCount Then
                            GoTo ErrorHandler
                        End If
                    Next Frame
                    
                    Get handle, , .Speed
                    
                    If .Speed <= 0 Then GoTo ErrorHandler
                    
                    'Compute width and height
                    .pixelHeight = GrhData(.Frames(1)).pixelHeight
                    If .pixelHeight <= 0 Then GoTo ErrorHandler
                    
                    .pixelWidth = GrhData(.Frames(1)).pixelWidth
                    If .pixelWidth <= 0 Then GoTo ErrorHandler
                    
                    .TileWidth = GrhData(.Frames(1)).TileWidth
                    If .TileWidth <= 0 Then GoTo ErrorHandler
                    
                    .TileHeight = GrhData(.Frames(1)).TileHeight
                    If .TileHeight <= 0 Then GoTo ErrorHandler
                Else
                    'Read in normal GRH data
                    Get handle, , .fileNum
                    If .fileNum <= 0 Then GoTo ErrorHandler
                    
                    Get handle, , GrhData(Grh).sX
                    If .sX < 0 Then GoTo ErrorHandler
                    
                    Get handle, , .sY
                    If .sY < 0 Then GoTo ErrorHandler
                    
                    Get handle, , .pixelWidth
                    If .pixelWidth <= 0 Then GoTo ErrorHandler
                    
                    Get handle, , .pixelHeight
                    If .pixelHeight <= 0 Then GoTo ErrorHandler
                    
                    'Compute width and height
                    .TileWidth = .pixelWidth / TilePixelHeight
                    .TileHeight = .pixelHeight / TilePixelWidth
                    
                    .Frames(1) = Grh
                End If
            End With
        End If
    Wend
    
    Close handle
    
    LoadGrhData = True
Exit Function

ErrorHandler:
    Close handle
    LoadGrhData = False
End Function

Function LegalPos(ByVal x As Integer, ByVal y As Integer) As Boolean
'*****************************************************************
'Checks to see if a tile position is legal
'*****************************************************************
    'Limites del mapa
On Error GoTo ErrHandler
  
    If x < MinXBorder Or x > MaxXBorder Or y < MinYBorder Or y > MaxYBorder Then
        Exit Function
    End If
    
    'Tile Bloqueado?
    If MapData(x, y).Blocked = 1 Then
        Exit Function
    End If
    
    '¿Hay un personaje?
    If MapData(x, y).CharIndex > 0 Then
        Exit Function
    End If
   
    If charlist(UserCharIndex).IsSailing <> HayAgua(x, y) Then
        Exit Function
    End If
    
    LegalPos = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function LegalPos de TileEngine.bas")
End Function

Function MoveToLegalPos(ByVal x As Integer, ByVal y As Integer) As Boolean
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 01/08/2009
'Checks to see if a tile position is legal, including if there is a casper in the tile
'10/05/2009: ZaMa - Now you can't change position with a casper which is in the shore.
'01/08/2009: ZaMa - Now invisible admins can't change position with caspers.
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim CharIndex As Integer
    
    'Limites del mapa
    If x < MinXBorder Or x > MaxXBorder Or y < MinYBorder Or y > MaxYBorder Then
        Exit Function
    End If
    
    'Tile Bloqueado?
    If MapData(x, y).Blocked = 1 Then
        Exit Function
    End If
    
    CharIndex = MapData(x, y).CharIndex
    '¿Hay un personaje?
    If CharIndex > 0 Then
    
        If MapData(UserPos.x, UserPos.y).Blocked = 1 Then
            Exit Function
        End If
        
        With charlist(CharIndex)
            ' Si no es casper, no puede pasar
            If .iHead <> CASPER_HEAD And .iBody <> FRAGATA_FANTASMAL Then
                Exit Function
            Else
                ' No puedo intercambiar con un casper que este en la orilla (Lado tierra)
                If HayAgua(UserPos.x, UserPos.y) Then
                    If Not HayAgua(x, y) Then Exit Function
                Else
                    ' No puedo intercambiar con un casper que este en la orilla (Lado agua)
                    If HayAgua(x, y) Then Exit Function
                End If
                
                ' Los admins no pueden intercambiar pos con caspers cuando estan invisibles
                If charlist(UserCharIndex).priv > 0 And charlist(UserCharIndex).priv < 6 Then
#If SeguridadAlkon Then
                    If MI(CualMI).IsInvisible(UserCharIndex) Then Exit Function
#Else
                    If charlist(UserCharIndex).invisible Then Exit Function
#End If
                End If
            End If
        End With
    End If
   
    If charlist(UserCharIndex).IsSailing <> HayAgua(x, y) Then
        Exit Function
    End If
    
    MoveToLegalPos = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function MoveToLegalPos de TileEngine.bas")
End Function

Function InMapBounds(ByVal x As Integer, ByVal y As Integer) As Boolean
'*****************************************************************
'Checks to see if a tile position is in the maps bounds
'*****************************************************************
On Error GoTo ErrHandler
  
    If x < XMinMapSize Or x > XMaxMapSize Or y < YMinMapSize Or y > YMaxMapSize Then
        Exit Function
    End If
    
    InMapBounds = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function InMapBounds de TileEngine.bas")
End Function

Private Sub DDrawGrhtoSurface(ByRef Grh As Grh, ByVal x As Integer, ByVal y As Integer, ByVal center As Byte, ByVal Animate As Byte)
    Dim CurrentGrhIndex As Integer
    Dim sourceRect As RECT
On Error GoTo Error
        
    If Animate Then
        If Grh.Started = 1 Then
            Grh.FrameCounter = Grh.FrameCounter + (timerElapsedTime * GrhData(Grh.grhIndex).NumFrames / Grh.Speed)
            If Grh.FrameCounter > GrhData(Grh.grhIndex).NumFrames Then
                Grh.FrameCounter = (Grh.FrameCounter Mod GrhData(Grh.grhIndex).NumFrames) + 1
                
                If Grh.Loops <> INFINITE_LOOPS Then
                    If Grh.Loops > 0 Then
                        Grh.Loops = Grh.Loops - 1
                    Else
                        Grh.Started = 0
                        Exit Sub
                    End If
                End If
            End If
        End If
    End If
    
    'Figure out what frame to draw (always 1 if not animated)
    CurrentGrhIndex = GrhData(Grh.grhIndex).Frames(Grh.FrameCounter)
    
    With GrhData(CurrentGrhIndex)
        'Center Grh over X,Y pos
        If center Then
            If .TileWidth <> 1 Then
                x = x - Int(.TileWidth * TilePixelWidth / 2) + TilePixelWidth \ 2
            End If
            
            If .TileHeight <> 1 Then
                y = y - Int(.TileHeight * TilePixelHeight) + TilePixelHeight
            End If
        End If
        
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        'Draw
        'Call BackBufferSurface.BltFast(X, Y, SurfaceDB.Surface(.fileNum), SourceRect, DDBLTFAST_WAIT)
        Call MainDDEX.DBGrafico(.fileNum, x, y, sourceRect)
    End With
Exit Sub

Error:
    If Err.Number = 9 And Grh.FrameCounter < 1 Then
        Grh.FrameCounter = 1
        Resume
    Else
        MsgBox "Ocurrió un error inesperado, por favor comuniquelo a los administradores del juego." & vbCrLf & "Descripción del error: " & _
        vbCrLf & Err.Description, vbExclamation, "[ " & Err.Number & " ] Error"
        End
    End If
End Sub

Sub DDrawTransGrhIndextoSurface(ByVal grhIndex As Integer, ByVal x As Integer, ByVal y As Integer, ByVal center As Byte)
On Error GoTo ErrHandler
  
    Dim sourceRect As RECT
    
    With GrhData(grhIndex)
        'Center Grh over X,Y pos
        If center Then
            If .TileWidth <> 1 Then
                x = x - Int(.TileWidth * TilePixelWidth / 2) + TilePixelWidth \ 2
            End If
            
            If .TileHeight <> 1 Then
                y = y - Int(.TileHeight * TilePixelHeight) + TilePixelHeight
            End If
        End If
        
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        'Draw
        Call MainDDEX.DBGrafico(.fileNum, x, y, sourceRect)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DDrawTransGrhIndextoSurface de TileEngine.bas")
End Sub

Sub DrawGrh(ByRef Grh As Grh, ByVal x As Integer, ByVal y As Integer, ByVal center As Byte, ByVal Animate As Byte, color As tDDEXRGBA, Optional ByVal killAtEnd As Byte = 1, Optional ByVal angle As Integer = 0)
'*****************************************************************
'Draws a GRH transparently to a X and Y position
'*****************************************************************
    Dim CurrentGrhIndex As Integer
    Dim sourceRect As RECT
    
On Error GoTo Error
    
    If Animate Then
        If Grh.Started = 1 Then
            Grh.FrameCounter = Grh.FrameCounter + (timerElapsedTime * GrhData(Grh.grhIndex).NumFrames / Grh.Speed)
            
            If Grh.FrameCounter > GrhData(Grh.grhIndex).NumFrames Then
                Grh.FrameCounter = (Grh.FrameCounter Mod GrhData(Grh.grhIndex).NumFrames) + 1
                
                If Grh.Loops <> INFINITE_LOOPS Then
                    If Grh.Loops > 0 Then
                        Grh.Loops = Grh.Loops - 1
                    Else
                        Grh.Started = 0
                        If killAtEnd Then Exit Sub
                    End If
                End If
            End If
        End If
    End If
    
    'Figure out what frame to draw (always 1 if not animated)
    CurrentGrhIndex = GrhData(Grh.grhIndex).Frames(Grh.FrameCounter)
    
    With GrhData(CurrentGrhIndex)
        'Center Grh over X,Y pos
        If center Then
            If .TileWidth <> 1 Then
                x = x - Int(.TileWidth * TilePixelWidth / 2) + TilePixelWidth \ 2
            End If
            
            If .TileHeight <> 1 Then
                y = y - Int(.TileHeight * TilePixelHeight) + TilePixelHeight
            End If
        End If
                
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        If x < BackBufferRect.Left Then
            sourceRect.Left = sourceRect.Left - x
            x = 0
        End If
        
        If y < BackBufferRect.Top Then
            sourceRect.Top = sourceRect.Top - y
            y = 0
        End If
        
        'Draw
        Call MainDDEX.DBAlfaEx(.fileNum, sourceRect, x, y, color, angle)
    End With
Exit Sub

Error:
    If Err.Number = 9 And Grh.FrameCounter < 1 Then
        Grh.FrameCounter = 1
        Resume
    Else
        MsgBox "Ocurrió un error inesperado, por favor comuniquelo a los administradores del juego." & vbCrLf & "Descripción del error: " & _
        vbCrLf & Err.Description, vbExclamation, "[ " & Err.Number & " ] Error"
        End
    End If
End Sub


Sub DDrawTransGrhtoSurface(ByRef Grh As Grh, ByVal x As Integer, ByVal y As Integer, ByVal center As Byte, ByVal Animate As Byte, Optional ByVal killAtEnd As Byte = 1)
'*****************************************************************
'Draws a GRH transparently to a X and Y position
'*****************************************************************
    Dim CurrentGrhIndex As Integer
    Dim sourceRect As RECT
    
On Error GoTo Error
    
    If Animate Then
        If Grh.Started = 1 Then
            Grh.FrameCounter = Grh.FrameCounter + (timerElapsedTime * GrhData(Grh.grhIndex).NumFrames / Grh.Speed)
            
            If Grh.FrameCounter > GrhData(Grh.grhIndex).NumFrames Then
                Grh.FrameCounter = (Grh.FrameCounter Mod GrhData(Grh.grhIndex).NumFrames) + 1
                
                If Grh.Loops <> INFINITE_LOOPS Then
                    If Grh.Loops > 0 Then
                        Grh.Loops = Grh.Loops - 1
                    Else
                        Grh.Started = 0
                        If killAtEnd Then Exit Sub
                    End If
                End If
            End If
        End If
    End If
    
    'Figure out what frame to draw (always 1 if not animated)
    CurrentGrhIndex = GrhData(Grh.grhIndex).Frames(Grh.FrameCounter)
    
    With GrhData(CurrentGrhIndex)
        'Center Grh over X,Y pos
        If center Then
            If .TileWidth <> 1 Then
                x = x - Int(.TileWidth * TilePixelWidth / 2) + TilePixelWidth \ 2
            End If
            
            If .TileHeight <> 1 Then
                y = y - Int(.TileHeight * TilePixelHeight) + TilePixelHeight
            End If
        End If
                
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        If x < BackBufferRect.Left Then
            sourceRect.Left = sourceRect.Left - x
            x = 0
        End If
        
        If y < BackBufferRect.Top Then
            sourceRect.Top = sourceRect.Top - y
            y = 0
        End If
        
        'Draw
        Call MainDDEX.DBGrafico(.fileNum, x, y, sourceRect)
    End With
Exit Sub

Error:
    If Err.Number = 9 And Grh.FrameCounter < 1 Then
        Grh.FrameCounter = 1
        Resume
    Else
        MsgBox "Ocurrió un error inesperado, por favor comuniquelo a los administradores del juego." & vbCrLf & "Descripción del error: " & _
        vbCrLf & Err.Description, vbExclamation, "[ " & Err.Number & " ] Error"
        End
    End If
End Sub

#If ConAlfaB = 1 Then

Sub DDrawTransGrhtoSurfaceAlpha(ByRef Grh As Grh, ByVal x As Integer, ByVal y As Integer, ByVal center As Byte, ByVal Animate As Byte, Optional ByVal killAtEnd As Byte = 1)
'*****************************************************************
'Draws a GRH transparently to a X and Y position
'*****************************************************************
    Dim CurrentGrhIndex As Integer
    Dim sourceRect As RECT
    
On Error GoTo Error
    
    If Animate Then
        If Grh.Started = 1 Then
            Grh.FrameCounter = Grh.FrameCounter + (timerElapsedTime * GrhData(Grh.grhIndex).NumFrames / Grh.Speed)
            
            If Grh.FrameCounter > GrhData(Grh.grhIndex).NumFrames Then
                Grh.FrameCounter = (Grh.FrameCounter Mod GrhData(Grh.grhIndex).NumFrames) + 1
                
                If Grh.Loops <> INFINITE_LOOPS Then
                    If Grh.Loops > 0 Then
                        Grh.Loops = Grh.Loops - 1
                    Else
                        Grh.Started = 0
                        If killAtEnd Then Exit Sub
                    End If
                End If
            End If
        End If
    End If
    
    'Figure out what frame to draw (always 1 if not animated)
    CurrentGrhIndex = GrhData(Grh.grhIndex).Frames(Grh.FrameCounter)
    
    With GrhData(CurrentGrhIndex)
        'Center Grh over X,Y pos
        If center Then
            If .TileWidth <> 1 Then
                x = x - Int(.TileWidth * TilePixelWidth / 2) + TilePixelWidth \ 2
            End If
            If .TileHeight <> 1 Then
                y = y - Int(.TileHeight * TilePixelHeight) + TilePixelHeight
            End If
        End If
        
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        If x < BackBufferRect.Left Then
            sourceRect.Left = sourceRect.Left - x
            x = 0
        End If
        
        If y < BackBufferRect.Top Then
            sourceRect.Top = sourceRect.Top - y
            y = 0
        End If
        
        'Draw
        Call MainDDEX.DBAlfa(.fileNum, sourceRect, x, y, DDEXRGBA(125, 255, 255, 255))
    End With
Exit Sub

Error:
    If Err.Number = 9 And Grh.FrameCounter < 1 Then
        Grh.FrameCounter = 1
        Resume
    Else
        MsgBox "Ocurrió un error inesperado, por favor comuniquelo a los administradores del juego." & vbCrLf & "Descripción del error: " & _
        vbCrLf & Err.Description, vbExclamation, "[ " & Err.Number & " ] Error"
        End
    End If

End Sub

#End If 'ConAlfaB = 1

Function GetBitmapDimensions(ByVal BmpFile As String, ByRef bmWidth As Long, ByRef bmHeight As Long)
'*****************************************************************
'Gets the dimensions of a bmp
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim BMHeader As BITMAPFILEHEADER
    Dim BINFOHeader As BITMAPINFOHEADER
    
    Open BmpFile For Binary Access Read As #1
    
    Get #1, , BMHeader
    Get #1, , BINFOHeader
    
    Close #1
    
    bmWidth = BINFOHeader.biWidth
    bmHeight = BINFOHeader.biHeight
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetBitmapDimensions de TileEngine.bas")
End Function

Sub DrawGrhtoHdc(ByVal hdc As Long, ByVal grhIndex As Integer, ByRef sourceRect As RECT, ByRef destRect As RECT)
'*****************************************************************
'Draws a Grh's portion to the given area of any Device Context
'*****************************************************************
On Error GoTo ErrHandler
  
MainDDEX.DBGrafico GrhData(grhIndex).fileNum, destRect.Left, destRect.Top, sourceRect, False
MainDDEX.MostrarPantallaEx destRect, destRect, hdc
'    Call SurfaceDB.Surface(GrhData(GrhIndex).FileNum).BltToDC(hdc, SourceRect, destRect)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawGrhtoHdc de TileEngine.bas")
End Sub
Public Sub DrawTransparentGrhtoPictureBox(ByRef picBox As pictureBox, ByVal x As Long, ByVal y As Long, ByVal grhIndex As Integer)
On Error GoTo ErrHandler
  
    Dim sourceRect As RECT
    
    With GrhData(grhIndex)
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        Call MainNativeRender.DrawToHdc(.fileNum, picBox.hdc, x, y, sourceRect)
        
    End With
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawTransparentGrhtoPictureBox de TileEngine.bas")
End Sub



Public Sub DrawTransparentGrhtoHdc(ByVal dsthdc As Long, ByVal dstX As Long, ByVal dstY As Long, ByVal grhIndex As Integer, ByRef sourceRect As RECT, ByVal TransparentColor As Long)
'**************************************************************
'Author: Torres Patricio (Pato)
'Last Modify Date: 12/22/2009
'This method is SLOW... Don't use in a loop if you care about
'speed!
'*************************************************************
On Error GoTo ErrHandler
  
    Dim color As Long
    Dim x As Long
    Dim y As Long
    Dim srchdc As Long
    Dim Surface As DirectDrawSurface7
    
    Set Surface = SurfaceDB.Surface(GrhData(grhIndex).fileNum)
    
    srchdc = Surface.GetDC
    
    For x = sourceRect.Left To sourceRect.Right - 1
        For y = sourceRect.Top To sourceRect.Bottom - 1
            color = GetPixel(srchdc, x, y)
            
            If color <> TransparentColor Then
                Call SetPixel(dsthdc, dstX + (x - sourceRect.Left), dstY + (y - sourceRect.Top), color)
            End If
        Next y
    Next x
    
    Call Surface.ReleaseDC(srchdc)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawTransparentGrhtoHdc de TileEngine.bas")
End Sub

Public Sub DrawImageInPicture(ByRef pictureBox As pictureBox, ByRef Picture As StdPicture, ByVal X1 As Single, ByVal Y1 As Single, Optional Width1, Optional Height1, Optional X2, Optional Y2, Optional Width2, Optional Height2)
'**************************************************************
'Author: Torres Patricio (Pato)
'Last Modify Date: 12/28/2009
'Draw Picture in the PictureBox
'*************************************************************
On Error GoTo ErrHandler
  

Call pictureBox.PaintPicture(Picture, X1, Y1, Width1, Height1, X2, Y2, Width2, Height2)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawImageInPicture de TileEngine.bas")
End Sub


Sub RenderScreen(ByVal tilex As Integer, ByVal tiley As Integer, ByVal PixelOffsetX As Integer, ByVal PixelOffsetY As Integer)
'**************************************************************
'Author: Aaron Perkins
'Last Modify Date: 8/14/2007
'Last modified by: Juan Martín Sotuyo Dodero (Maraxus)
'Renders everything to the viewport
'**************************************************************
    Dim y           As Long     'Keeps track of where on map we are
    Dim x           As Long     'Keeps track of where on map we are
    Dim screenminY  As Integer  'Start Y pos on current screen
    Dim screenmaxY  As Integer  'End Y pos on current screen
    Dim screenminX  As Integer  'Start X pos on current screen
    Dim screenmaxX  As Integer  'End X pos on current screen
    Dim minY        As Integer  'Start Y pos on current map
    Dim maxY        As Integer  'End Y pos on current map
    Dim minX        As Integer  'Start X pos on current map
    Dim maxX        As Integer  'End X pos on current map
    Dim ScreenX     As Integer  'Keeps track of where to place tile on screen
    Dim ScreenY     As Integer  'Keeps track of where to place tile on screen
On Error GoTo ErrHandler
  
    Dim minXOffset  As Integer
    Dim minYOffset  As Integer
    Dim PixelOffsetXTemp As Integer 'For centering grhs
    Dim PixelOffsetYTemp As Integer 'For centering grhs
    
    Dim lights(100) As RECT
    Dim lightsCount As Integer
    Dim objTypeWithLight As Integer
        
    lightsCount = 0
    
    objTypeWithLight = 15
    
    Dim startX  As Integer
    Dim startY  As Integer
    
    'Figure out Ends and Starts of screen
    screenminY = tiley - HalfWindowTileHeight
    screenmaxY = tiley + HalfWindowTileHeight
    screenminX = tilex - HalfWindowTileWidth
    screenmaxX = tilex + HalfWindowTileWidth
    
    minY = screenminY - TileBufferSize
    maxY = screenmaxY + TileBufferSize
    minX = screenminX - TileBufferSize
    maxX = screenmaxX + TileBufferSize
    
    'Make sure mins and maxs are allways in map bounds
    If minY < YMinMapSize Then
        minYOffset = YMinMapSize - minY
        minY = YMinMapSize
    End If
    
    If maxY > YMaxMapSize Then maxY = YMaxMapSize
    
    If minX < XMinMapSize Then
        minXOffset = XMinMapSize - minX
        minX = XMinMapSize
    End If
    
    If maxX > XMaxMapSize Then maxX = XMaxMapSize
    
    
    startY = minY - screenminY
    startX = minX - screenminX
    ScreenX = startX
    ScreenY = startY
    'Draw floor layer
    For y = minY To maxY
        For x = minX To maxX
            
            'Layer 1 **********************************
            Call DDrawGrhtoSurface(MapData(x, y).Graphic(1), _
                (ScreenX) * TilePixelWidth + PixelOffsetX, _
                (ScreenY) * TilePixelHeight + PixelOffsetY, _
                0, 1)
            '******************************************
            
            ScreenX = ScreenX + 1
        Next x
        
        'Reset ScreenX to original value and increment ScreenY
        ScreenX = startX
        ScreenY = ScreenY + 1
    Next y
    ScreenX = startX
    ScreenY = startY
    
        For y = minY To maxY
        For x = minX To maxX
            
            With MapData(x, y)
              If .Graphic(2).grhIndex <> 0 Then
                Call DDrawTransGrhtoSurface(.Graphic(2), _
                        (ScreenX) * TilePixelWidth + PixelOffsetX, _
                        (ScreenY) * TilePixelHeight + PixelOffsetY, _
                        1, 1)
                End If

                If miniMapOpened Then
                     If .CharIndex > 0 Then
                        If charlist(.CharIndex).bHostile Then
                            Call MiniMapDrawPoint(x, y, 255, 0, 0)
                        ElseIf charlist(.CharIndex).bMerchant Then
                            Call MiniMapDrawPoint(x, y, 255, 255, 0)
                        ElseIf .CharIndex = UserCharIndex Then
                             Call MiniMapDrawPoint(x, y, 0, 255, 255)
                        End If
                    End If
                End If

            End With
            ScreenX = ScreenX + 1
        Next x
        
        'Reset ScreenX to original value and increment ScreenY
        ScreenX = startX
        ScreenY = ScreenY + 1
    Next y
    
    ScreenX = startX
    ScreenY = startY
    
    Call MainDDEX.ResetLights
    
    Dim rr2 As RECT
    Dim ld As DDEXLIGHTDRAW
    Dim masterLightColor As tDDEXRGBA
    
    Dim ncolor As tDDEXRGBA
    
    ncolor.a = 255
    ncolor.r = 255
    ncolor.g = 255
    ncolor.b = 255
    
    ld.color = colorAnimation.GetColor()
    masterLightColor = DayLightAnimation.GetColor()

    ld.r = rr2
    ld.image = 35554
    ld.type = 0 ' This specify that this effect is a light.
    
    MainAuraManager.Render screenminX, screenminY, PixelOffsetX, PixelOffsetY
    
    For y = minY To maxY
        For x = minX To maxX
            
            
            ' Second loop
            PixelOffsetXTemp = (ScreenX) * TilePixelWidth + PixelOffsetX
            PixelOffsetYTemp = (ScreenY) * TilePixelHeight + PixelOffsetY
              With MapData(x, y)
                'Object Layer **********************************
                If .ObjGrh.grhIndex <> 0 Then
                    Call DDrawTransGrhtoSurface(.ObjGrh, _
                        PixelOffsetXTemp, PixelOffsetYTemp, 1, 1)
                        ' Draw luminous objects
                        If .OBJInfo.Luminous Then
                            'lights(lightsCount).Left = PixelOffsetXTemp
                            'lights(lightsCount).Top = PixelOffsetYTemp
                            'lights(lightsCount).Right = PixelOffsetXTemp + 100
                            'lights(lightsCount).Bottom = PixelOffsetYTemp + 100
                            
                            'lightsCount = lightsCount + 1
                            ld.r.Left = (PixelOffsetXTemp - 115) - .OBJInfo.LightOffsetX  '150
                            ld.r.Top = (PixelOffsetYTemp - 115) - .OBJInfo.LightOffsetY '150
                            ld.r.Right = (PixelOffsetXTemp + 115) + .OBJInfo.LightSize
                            ld.r.Bottom = (PixelOffsetYTemp + 115) + .OBJInfo.LightSize
                            
                            Call MainDDEX.AddLight(ld)

                        End If
                End If
                '***********************************************
                
                
                'Char layer ************************************
                If .CharIndex <> 0 Then
                    ' I will leave this here for future references
                    'If UserParalizado And .CharIndex = UserCharIndex Then
                    '    Dim T As tDDEXEFFECTVALUES
                    '    T.r = 0
                    '    T.g = 1
                    '    Call MainDDEX.SetDrawEffectWithValues(RENDER_EFFECTS.GREYSCALE, T)
                    'End If

                    Call CharRender(.CharIndex, PixelOffsetXTemp, PixelOffsetYTemp)
                    
                    'If UserParalizado And .CharIndex = UserCharIndex Then
                    '    Call MainDDEX.SetDrawEffect(RENDER_EFFECTS.None)
                    'End If
                
                    If frmMiniMap.Visible Then
                        If charlist(.CharIndex).bHostile Then
                             Call MiniMapDrawPoint(x, y, 255, 0, 0)
                        ElseIf charlist(.CharIndex).bMerchant Then
                            Call MiniMapDrawPoint(x, y, 255, 255, 0)
                         ElseIf .CharIndex = UserCharIndex Then
                            Call MiniMapDrawPoint(x, y, 100, 100, 255)
                         End If
                    End If
                      
                 End If
                '*************************************************
                
                
                'Layer 3 *****************************************
                If .Graphic(3).grhIndex <> 0 Then
                    'Draw
                    Call DDrawTransGrhtoSurface(.Graphic(3), _
                            PixelOffsetXTemp, PixelOffsetYTemp, 1, 1)
                End If
                
                If .Graphic(4).grhIndex And Not bTecho Then
                  Call DrawNegativeLight(.Graphic(4), _
                                        PixelOffsetXTemp, _
                                        PixelOffsetYTemp, _
                                        1, 1)

                End If
                

                '************************************************
            End With
                        
            ScreenX = ScreenX + 1
        Next x
        
        'Reset ScreenX to original value and increment ScreenY
        ScreenX = startX
        ScreenY = ScreenY + 1
    Next y
    
    
    'Anochecer
    'MainDDEX.MasterLight MLightR, MLightG, MLightB
    MainDDEX.MasterLight CLng(masterLightColor.r), CLng(masterLightColor.g), CLng(masterLightColor.b)
    
    'Amanecer
    'MainDDEX.MasterLight 100, 100, -10

    ' Draw screen icons that represents the different habilities loaded
    Call DrawScreenIcons

    Call colorAnimation.Tick
    Call DayLightAnimation.Tick
   
   ' Drawing if not techo
    If Not bTecho Then
        ScreenX = startX
        ScreenY = startY
    
        For y = minY To maxY
            For x = minX To maxX
    
                ' Draw transparent surface
                If MapData(x, y).Graphic(4).grhIndex Then
                     Call DDrawTransGrhtoSurface(MapData(x, y).Graphic(4), _
                             (ScreenX) * TilePixelWidth + PixelOffsetX, _
                             (ScreenY) * TilePixelHeight + PixelOffsetY, _
                             1, 1)
                 End If
    
                ScreenX = ScreenX + 1
            Next x
            ScreenX = startX
            ScreenY = ScreenY + 1
        Next y
    End If
    
    Call Mod_Weather.currentWeather.Tick
    Call Mod_Weather.currentWeather.Draw(MainDDEX, bTecho)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderScreen de TileEngine.bas")
End Sub

Public Function RenderSounds()
'**************************************************************
'Author: Juan Martín Sotuyo Dodero
'Last Modify Date: 3/30/2008
'Actualiza todos los sonidos del mapa.
'**************************************************************
On Error GoTo ErrHandler
  
    
    If Not Audio.SoundActivated Then Exit Function
    
    If bLluvia(UserMap) = 1 Then
        If bRain Then
            If bTecho Then
                If frmMain.IsPlaying <> PlayLoop.plLluviain Then
                    If RainBufferIndex Then _
                        Call Audio.StopWave(RainBufferIndex)
                    RainBufferIndex = Audio.PlayWave("lluviain.wav", 0, 0, LoopStyle.Enabled)
                    frmMain.IsPlaying = PlayLoop.plLluviain
                End If
            Else
                If frmMain.IsPlaying <> PlayLoop.plLluviaout Then
                    If RainBufferIndex Then _
                        Call Audio.StopWave(RainBufferIndex)
                    RainBufferIndex = Audio.PlayWave("lluviaout.wav", 0, 0, LoopStyle.Enabled)
                    frmMain.IsPlaying = PlayLoop.plLluviaout
                End If
            End If
        End If
    End If
    
    DoFogataFx
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function RenderSounds de TileEngine.bas")
End Function


Sub DrawNegativeLight(ByRef Grh As Grh, ByVal x As Integer, ByVal y As Integer, ByVal center As Byte, ByVal Animate As Byte, Optional ByVal killAtEnd As Byte = 1)
'*****************************************************************
'Draws a GRH transparently to a X and Y position
'*****************************************************************
    Dim CurrentGrhIndex As Integer
    Dim sourceRect As RECT
    
On Error GoTo Error
    
    If Animate Then
        If Grh.Started = 1 Then
            Grh.FrameCounter = Grh.FrameCounter + (timerElapsedTime * GrhData(Grh.grhIndex).NumFrames / Grh.Speed)
            
            If Grh.FrameCounter > GrhData(Grh.grhIndex).NumFrames Then
                Grh.FrameCounter = (Grh.FrameCounter Mod GrhData(Grh.grhIndex).NumFrames) + 1
                
                If Grh.Loops <> INFINITE_LOOPS Then
                    If Grh.Loops > 0 Then
                        Grh.Loops = Grh.Loops - 1
                    Else
                        Grh.Started = 0
                        If killAtEnd Then Exit Sub
                    End If
                End If
            End If
        End If
    End If
    
    'Figure out what frame to draw (always 1 if not animated)
    CurrentGrhIndex = GrhData(Grh.grhIndex).Frames(Grh.FrameCounter)
    
    With GrhData(CurrentGrhIndex)
        'Center Grh over X,Y pos
        If center Then
            If .TileWidth <> 1 Then
                x = x - Int(.TileWidth * TilePixelWidth / 2) + TilePixelWidth \ 2
            End If
            
            If .TileHeight <> 1 Then
                y = y - Int(.TileHeight * TilePixelHeight) + TilePixelHeight
            End If
        End If
                
        sourceRect.Left = .sX
        sourceRect.Top = .sY
        sourceRect.Right = sourceRect.Left + .pixelWidth
        sourceRect.Bottom = sourceRect.Top + .pixelHeight
        
        
          Dim light As DDEXLIGHTDRAW
          light.type = 1
          light.color.a = 255
          light.color.r = 255
          light.color.g = 255
          light.color.b = 255
          light.image = .fileNum
          
          light.r.Left = x
          light.r.Top = y
                  light.r.Right = light.r.Left + .pixelWidth
        light.r.Bottom = light.r.Top + .pixelHeight
        'Draw
                Call MainDDEX.AddLight(light)
    End With
Exit Sub

Error:
    If Err.Number = 9 And Grh.FrameCounter < 1 Then
        Grh.FrameCounter = 1
        Resume
    Else
        MsgBox "Ocurrió un error inesperado, por favor comuniquelo a los administradores del juego." & vbCrLf & "Descripción del error: " & _
        vbCrLf & Err.Description, vbExclamation, "[ " & Err.Number & " ] Error"
        End
    End If
End Sub

Function HayUserAbajo(ByVal x As Integer, ByVal y As Integer, ByVal grhIndex As Integer) As Boolean
On Error GoTo ErrHandler
  
    If grhIndex > 0 Then
        HayUserAbajo = _
            charlist(UserCharIndex).Pos.x >= x - (GrhData(grhIndex).TileWidth \ 2) _
                And charlist(UserCharIndex).Pos.x <= x + (GrhData(grhIndex).TileWidth \ 2) _
                And charlist(UserCharIndex).Pos.y >= y - (GrhData(grhIndex).TileHeight - 1) _
                And charlist(UserCharIndex).Pos.y <= y
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HayUserAbajo de TileEngine.bas")
End Function

Sub LoadGraphics()
'**************************************************************
'Author: Juan Martín Sotuyo Dodero - complete rewrite
'Last Modify Date: 11/03/2006
'Initializes the SurfaceDB and sets up the rain rects
'**************************************************************
    'New surface manager :D
On Error GoTo ErrHandler
  
    Call SurfaceDB.Initialize(DirectDraw, GameConfig.Graphics.bUseVideoMemory, DirGraficos, GameConfig.Graphics.MaxVideoMemory)
    
    'Set up te rain rects
    RLluvia(0).Top = 0:      RLluvia(1).Top = 0:      RLluvia(2).Top = 0:      RLluvia(3).Top = 0
    RLluvia(0).Left = 0:     RLluvia(1).Left = 128:   RLluvia(2).Left = 256:   RLluvia(3).Left = 384
    RLluvia(0).Right = 128:  RLluvia(1).Right = 256:  RLluvia(2).Right = 384:  RLluvia(3).Right = 512
    RLluvia(0).Bottom = 128: RLluvia(1).Bottom = 128: RLluvia(2).Bottom = 128: RLluvia(3).Bottom = 128
    
    RLluvia(4).Top = 128:    RLluvia(5).Top = 128:    RLluvia(6).Top = 128:    RLluvia(7).Top = 128
    RLluvia(4).Left = 0:     RLluvia(5).Left = 128:   RLluvia(6).Left = 256:   RLluvia(7).Left = 384
    RLluvia(4).Right = 128:  RLluvia(5).Right = 256:  RLluvia(6).Right = 384:  RLluvia(7).Right = 512
    RLluvia(4).Bottom = 256: RLluvia(5).Bottom = 256: RLluvia(6).Bottom = 256: RLluvia(7).Bottom = 256
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGraphics de TileEngine.bas")
End Sub

Public Function InitTileEngine(ByVal setDisplayFormhWnd As Long, ByVal setMainViewTop As Integer, ByVal setMainViewLeft As Integer, ByVal setTilePixelHeight As Integer, ByVal setTilePixelWidth As Integer, ByVal setWindowTileHeight As Integer, ByVal setWindowTileWidth As Integer, ByVal setTileBufferSize As Integer, ByVal pixelsToScrollPerFrameX As Integer, pixelsToScrollPerFrameY As Integer, ByVal engineSpeed As Single) As Boolean
'***************************************************
'Author: Aaron Perkins
'Last Modification: 08/14/07
'Last modified by: Juan Martín Sotuyo Dodero (Maraxus)
'Creates all DX objects and configures the engine to start running.
'***************************************************
    Dim SurfaceDesc As DDSURFACEDESC2
    Dim ddck As DDCOLORKEY
    
    IniPath = App.path & "\Init\"
    
    'Fill startup variables
    MainViewTop = setMainViewTop
    MainViewLeft = setMainViewLeft
    TilePixelWidth = setTilePixelWidth
    TilePixelHeight = setTilePixelHeight
    WindowTileHeight = setWindowTileHeight
    WindowTileWidth = setWindowTileWidth
    TileBufferSize = setTileBufferSize
    
    HalfWindowTileHeight = setWindowTileHeight \ 2
    HalfWindowTileWidth = setWindowTileWidth \ 2
    
    'Compute offset in pixels when rendering tile buffer.
    'We diminish by one to get the top-left corner of the tile for rendering.
    TileBufferPixelOffsetX = ((TileBufferSize - 1) * TilePixelWidth)
    TileBufferPixelOffsetY = ((TileBufferSize - 1) * TilePixelHeight)
    
    engineBaseSpeed = engineSpeed
    
    'Set FPS value to 60 for startup
    FPS = 60
    FramesPerSecCounter = 60
    
    MinXBorder = XMinMapSize + (WindowTileWidth \ 2)
    MaxXBorder = XMaxMapSize - (WindowTileWidth \ 2)
    MinYBorder = YMinMapSize + (WindowTileHeight \ 2)
    MaxYBorder = YMaxMapSize - (WindowTileHeight \ 2)
    
    MainViewWidth = TilePixelWidth * WindowTileWidth
    MainViewHeight = TilePixelHeight * WindowTileHeight
    
    'Resize mapdata array
    ReDim MapData(XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize) As MapBlock
    
    'Set intial user position
    UserPos.x = MinXBorder
    UserPos.y = MinYBorder
    
    'Set scroll pixels per frame
    ScrollPixelsPerFrameX = pixelsToScrollPerFrameX
    ScrollPixelsPerFrameY = pixelsToScrollPerFrameY
    
    'Set the view rect
    With MainViewRect
        .Left = MainViewLeft
        .Top = MainViewTop
        .Right = .Left + MainViewWidth
        .Bottom = .Top + MainViewHeight
    End With
    
    'Set the dest rect
    With MainDestRect
        .Left = TilePixelWidth * TileBufferSize - TilePixelWidth
        .Top = TilePixelHeight * TileBufferSize - TilePixelHeight
        .Right = .Left + MainViewWidth
        .Bottom = .Top + MainViewHeight
    End With
    
On Error Resume Next
    Set DirectX = New DirectX7
    
    If Err Then
        MsgBox "No se puede iniciar DirectX. Por favor asegurese de tener la ultima version correctamente instalada."
        Exit Function
    End If

    
    '****** INIT DirectDraw ******
    ' Create the root DirectDraw object
    Set DirectDraw = DirectX.DirectDrawCreate("")
    
    If Err Then
        MsgBox "No se puede iniciar DirectDraw. Por favor asegurese de tener la ultima version correctamente instalada."
        Exit Function
    End If
    
On Error GoTo 0
    Call DirectDraw.SetCooperativeLevel(setDisplayFormhWnd, DDSCL_NORMAL)
    
    'Primary Surface
    ' Fill the surface description structure
    With SurfaceDesc
        .lFlags = DDSD_CAPS
        .ddsCaps.lCaps = DDSCAPS_PRIMARYSURFACE
    End With
    ' Create the surface
    Set PrimarySurface = DirectDraw.CreateSurface(SurfaceDesc)
    
    'Create Primary Clipper
    Set PrimaryClipper = DirectDraw.CreateClipper(0)
    Call PrimaryClipper.SetHWnd(frmMain.hwnd)
    Call PrimarySurface.SetClipper(PrimaryClipper)
    
    With BackBufferRect
        .Left = 0
        .Top = 0
        .Right = TilePixelWidth * (WindowTileWidth + 2 * TileBufferSize)
        .Bottom = TilePixelHeight * (WindowTileHeight + 2 * TileBufferSize)
    End With
    
    With SurfaceDesc
        .lFlags = DDSD_CAPS Or DDSD_HEIGHT Or DDSD_WIDTH
        If GameConfig.Graphics.bUseVideoMemory Then
            .ddsCaps.lCaps = DDSCAPS_OFFSCREENPLAIN Or DDSCAPS_VIDEOMEMORY
        Else
            .ddsCaps.lCaps = DDSCAPS_OFFSCREENPLAIN Or DDSCAPS_SYSTEMMEMORY
        End If
        .lHeight = BackBufferRect.Bottom
        .lWidth = BackBufferRect.Right
    End With
    
    ' Create surface
    Set BackBufferSurface = DirectDraw.CreateSurface(SurfaceDesc)
    
    'Set color key
    ddck.low = 0
    ddck.high = 0
    Call BackBufferSurface.SetColorKey(DDCKEY_SRCBLT, ddck)
    
    'Set font transparency
    Call BackBufferSurface.SetFontTransparency(D_TRUE)
    
    'Mini map
    With SurfaceDesc
        .lFlags = DDSD_CAPS Or DDSD_HEIGHT Or DDSD_WIDTH
        If GameConfig.Graphics.bUseVideoMemory Then
            .ddsCaps.lCaps = DDSCAPS_OFFSCREENPLAIN Or DDSCAPS_VIDEOMEMORY
        Else
            .ddsCaps.lCaps = DDSCAPS_OFFSCREENPLAIN Or DDSCAPS_SYSTEMMEMORY
        End If
        .lHeight = 400
        .lWidth = 400
    End With
    
    fMiniMapMod = 1
    
    Set SupMiniMap = DirectDraw.CreateSurface(SurfaceDesc)
    Set SupBMiniMap = DirectDraw.CreateSurface(SurfaceDesc)
    
    Call LoadGrhData
    Call CargarCuerpos
    Call CargarCabezas
    Call CargarCascos
    Call CargarFxs
    
    LTLluvia(0) = 224
    LTLluvia(1) = 352
    LTLluvia(2) = 480
    LTLluvia(3) = 608
    LTLluvia(4) = 736
    
    Call LoadGraphics
    
    Set MainAuraManager = New Cls_AuraManager
    InitTileEngine = True
End Function

Public Sub DeinitTileEngine()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 08/14/07
'Destroys all DX objects
'***************************************************
On Error GoTo ErrHandler
  
On Error Resume Next
    'Mini map
    Set SupMiniMap = Nothing
    Set SupBMiniMap = Nothing
    
    Set PrimarySurface = Nothing
    Set PrimaryClipper = Nothing
    Set BackBufferSurface = Nothing
    
    Set DirectDraw = Nothing
    
    Set DirectX = Nothing
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DeinitTileEngine de TileEngine.bas")
End Sub

Sub ShowNextFrame(ByVal DisplayFormTop As Integer, ByVal DisplayFormLeft As Integer, ByVal MouseViewX As Integer, ByVal MouseViewY As Integer)
'***************************************************
'Author: Arron Perkins
'Last Modification: 08/14/07
'Last modified by: Juan Martín Sotuyo Dodero (Maraxus)
'Updates the game's model and renders everything.
'***************************************************
On Error GoTo ErrHandler
  
    Static OffsetCounterX As Single
    Static OffsetCounterY As Single
    
    '****** Set main view rectangle ******
    MainViewRect.Left = (DisplayFormLeft / Screen.TwipsPerPixelX) + MainViewLeft
    MainViewRect.Top = (DisplayFormTop / Screen.TwipsPerPixelY) + MainViewTop
    MainViewRect.Right = MainViewRect.Left + MainViewWidth
    MainViewRect.Bottom = MainViewRect.Top + MainViewHeight
    
    If EngineRun Then
        If UserMoving Then
            '****** Move screen Left and Right if needed ******
            If AddtoUserPos.x <> 0 Then
                OffsetCounterX = OffsetCounterX - ScrollPixelsPerFrameX * AddtoUserPos.x * timerTicksPerFrame
                If Abs(OffsetCounterX) >= Abs(TilePixelWidth * AddtoUserPos.x) Then
                    OffsetCounterX = 0
                    AddtoUserPos.x = 0
                    UserMoving = False
                End If
            End If
            
            '****** Move screen Up and Down if needed ******
            If AddtoUserPos.y <> 0 Then
                OffsetCounterY = OffsetCounterY - ScrollPixelsPerFrameY * AddtoUserPos.y * timerTicksPerFrame
                If Abs(OffsetCounterY) >= Abs(TilePixelHeight * AddtoUserPos.y) Then
                    OffsetCounterY = 0
                    AddtoUserPos.y = 0
                    UserMoving = False
                End If
            End If
        End If
        
        'Update mouse position within view area
        Call ConvertCPtoTP(MouseViewX, MouseViewY, MouseTileX, MouseTileY)
        MainDDEX.LimpiarPantalla
        '****** Update screen ******
        If UserCiego Then
            Call CleanViewPort
        Else
            Call RenderScreen(UserPos.x - AddtoUserPos.x, UserPos.y - AddtoUserPos.y, OffsetCounterX, OffsetCounterY)
           
            #If minimapa = 1 Then
            If miniMapOpened Then
                RenderMiniMap
                ResetMiniMap
            End If
            #End If
        End If
        
        Call Dialogos.Render
            
        'Display front-buffer!
        'MainDDEX.MostrarPantalla
        
        Call MainDDEX.DibujarScreen
        
        Call DialogosClanes.Draw(FuentesJuego.Guild)
        Call DibujarCartel
                
        Call MapBannerDraw
                
        Call ShowDeathEffect
        Call DrawPresenterEffects
        Call MainDDEX.MostrarScreen
        
        'Limit FPS to 100 (an easy number higher than monitor's vertical refresh rates)
        While (DirectX.TickCount - fpsLastCheck) \ 10 < FramesPerSecCounter
            Sleep 5
        Wend
        
        'Si está activado el FragShooter y está esperando para sacar una foto, lo hacemos:
        If GameConfig.FragShooter.bEnabled Then
            If FragShooterCapturePending Then
                DoEvents
                Call ScreenCapture(True)
                FragShooterCapturePending = False
            End If
        End If
        
        'FPS update
        If fpsLastCheck + 1000 < DirectX.TickCount Then
            FPS = FramesPerSecCounter
            FramesPerSecCounter = 1
            fpsLastCheck = DirectX.TickCount
        Else
            FramesPerSecCounter = FramesPerSecCounter + 1
        End If
    
        'Get timing info
        timerElapsedTime = GetElapsedTime()
        timerTicksPerFrame = timerElapsedTime * engineBaseSpeed
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowNextFrame de TileEngine.bas")
End Sub

#If ConAlfaB Then

Public Sub EfectoNoche(ByRef Surface As DirectDrawSurface7)
On Error GoTo ErrHandler
  
    Dim dArray() As Byte
    Dim ddsdDest As DDSURFACEDESC2
    Dim Modo As Long
    Dim RRect As RECT
    
    Surface.GetSurfaceDesc ddsdDest
    
    With RRect
        .Left = 0
        .Top = 0
        .Right = ddsdDest.lWidth
        .Bottom = ddsdDest.lHeight
    End With
    
    If ddsdDest.ddpfPixelFormat.lGBitMask = &H3E0 Then
        Modo = 0
    ElseIf ddsdDest.ddpfPixelFormat.lGBitMask = &H7E0 Then
        Modo = 1
    Else
        Modo = 2
    End If
    
    Dim DstLock As Boolean
    DstLock = False
    
    On Local Error GoTo HayErrorAlpha
    
    Surface.Lock RRect, ddsdDest, DDLOCK_WAIT, 0
    DstLock = True
    
    Surface.GetLockedArray dArray()
    Call BltEfectoNoche(ByVal VarPtr(dArray(0, 0)), _
        ddsdDest.lWidth, ddsdDest.lHeight, ddsdDest.lPitch, _
        Modo)
    
HayErrorAlpha:
    If DstLock = True Then
        Surface.Unlock RRect
        DstLock = False
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoNoche de TileEngine.bas")
End Sub

#End If

Public Sub RenderText(ByVal lngXPos As Integer, ByVal lngYPos As Integer, ByRef strText As String, ByRef color As tDDEXRGBA, ByRef ddexfont As tFuente)
On Error GoTo ErrHandler
  
    If strText <> "" Then
        'MainDDEX.DBTexto strText, lngXPos, lngYPos, DDEXBlack, DDEXDefFont
        MainDDEX.DBTextoSombreado strText, lngXPos, lngYPos, color, ddexfont.IDFuente, -1, -1, DDEXColors.Black
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderText de TileEngine.bas")
End Sub
Public Function GetTextSize(ByRef ddexfont As tFuente, text As String) As Long
On Error GoTo ErrHandler
  
    Dim ret As size
    If text <> "" Then
        Call GetTextExtentPoint32(ddexfont.hdc, text, Len(text), ret)
    End If
    
    GetTextSize = ret.cx
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetTextSize de TileEngine.bas")
End Function

Public Sub RenderTextCenteredDDex(ByVal lngXPos As Integer, ByVal lngYPos As Integer, ByRef strText As String, ByRef color As tDDEXRGBA, ByRef ddexfont As tFuente)
On Error GoTo ErrHandler
  
    Dim hdc As Long
    Dim ret As size
    
    If strText <> "" Then
      '  Call BackBufferSurface.SetFont(font)
        
        'Get width of text once rendered
        'frmMain.PicInv.font = font
        
        Call GetTextExtentPoint32(ddexfont.hdc, strText, Len(strText), ret)
        'Call BackBufferSurface.ReleaseDC(hdc)
                
        lngXPos = lngXPos - ret.cx \ 2
        
       MainDDEX.DBTextoSombreado strText, lngXPos, lngYPos, color, ddexfont.IDFuente, -1, -1, DDEXColors.Black
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderTextCenteredDDex de TileEngine.bas")
End Sub

'Public Sub RenderTextCentered(ByVal lngXPos As Integer, ByVal lngYPos As Integer, ByRef strText As String, ByVal lngColor As Long, ByRef font As tFuente)
'    Dim HDC As Long
'    Dim ret As size
'
'    If strText <> "" Then
'      '  Call BackBufferSurface.SetFont(font)
'
'        'Get width of text once rendered
'        'frmMain.PicInv.font = font
'
'
'        HDC = frmMain.PicInv.HDC
'        Call GetTextExtentPoint32(HDC, strText, Len(strText), ret)
'        'Call BackBufferSurface.ReleaseDC(hdc)
'
'        lngXPos = lngXPos - ret.cx \ 2
'
'       MainDDEX.DBTexto strText, lngXPos, lngYPos, DDEXBlack, FuentesJuego.FuenteBase.IDFuente
'    End If
'End Sub

Private Function GetElapsedTime() As Single
'**************************************************************
'Author: Aaron Perkins
'Last Modify Date: 10/07/2002
'Gets the time that past since the last call
'**************************************************************
On Error GoTo ErrHandler
  
    Dim start_time As Currency
    Static end_time As Currency
    Static timer_freq As Currency

    'Get the timer frequency
    If timer_freq = 0 Then
        QueryPerformanceFrequency timer_freq
    End If
    
    'Get current time
    Call QueryPerformanceCounter(start_time)
    
    'Calculate elapsed time
    GetElapsedTime = (start_time - end_time) / timer_freq * 1000
    
    'Get next end time
    Call QueryPerformanceCounter(end_time)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetElapsedTime de TileEngine.bas")
End Function
Private Function makePos(ByVal x As Integer, ByVal y As Integer) As Position
makePos.x = x
makePos.y = y
End Function

Public Sub MakeOverHeadCharAnimation(ByVal CharIndex As Integer)
    Dim animation As Cls_TranslationAnimation
    Set animation = New Cls_TranslationAnimation
    
    animation.init 609, makePos(0, -44), makePos(0, -70), 800, DDEXColors.voidAlpha, DDEXColors.fullAlpha, True
    
    Set charlist(CharIndex).overHeadAnimation = animation
    charlist(CharIndex).overHeadAnimation.Start GetTickCount
End Sub


Private Sub CharRender(ByVal CharIndex As Long, ByVal PixelOffsetX As Integer, ByVal PixelOffsetY As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 25/05/2011 (Amraphen)
'Draw char's to screen without offcentering them
'16/09/2010: ZaMa - Ya no se dibujan los bodies cuando estan invisibles.
'25/05/2011: Amraphen - Agregado movimiento de armas al golpear.
'***************************************************
On Error GoTo ErrHandler
  
    Dim moved As Boolean
    Dim attacked As Boolean
    Dim Pos As Integer
    Dim line As String
    Dim color As Long
    Dim I As Byte
    Dim LastIndex As Byte
    
    With charlist(CharIndex)
        If .Moving And Not Traveling Then
            'If needed, move left and right
            If .scrollDirectionX <> 0 Then
                .MoveOffsetX = .MoveOffsetX + ScrollPixelsPerFrameX * Sgn(.scrollDirectionX) * timerTicksPerFrame
                
                'Start animations
'TODO : Este parche es para evita los uncornos exploten al moverse!! REVER!!!
                If .Body.Walk(.Heading).Speed > 0 Then _
                    .Body.Walk(.Heading).Started = 1
                .Arma.WeaponWalk(.Heading).Started = 1
                .Escudo.ShieldWalk(.Heading).Started = 1
                
                'Char moved
                moved = True
                
                'Check if we already got there
                If (Sgn(.scrollDirectionX) = 1 And .MoveOffsetX >= 0) Or _
                        (Sgn(.scrollDirectionX) = -1 And .MoveOffsetX <= 0) Then
                    .MoveOffsetX = 0
                    .scrollDirectionX = 0
                End If
            End If
            
            'If needed, move up and down
            If .scrollDirectionY <> 0 Then
                .MoveOffsetY = .MoveOffsetY + ScrollPixelsPerFrameY * Sgn(.scrollDirectionY) * timerTicksPerFrame
                
                'Start animations
'TODO : Este parche es para evita los uncornos exploten al moverse!! REVER!!!
                If .Body.Walk(.Heading).Speed > 0 Then _
                    .Body.Walk(.Heading).Started = 1
                .Arma.WeaponWalk(.Heading).Started = 1
                .Escudo.ShieldWalk(.Heading).Started = 1
                
                'Char moved
                moved = True
                
                'Check if we already got there
                If (Sgn(.scrollDirectionY) = 1 And .MoveOffsetY >= 0) Or _
                        (Sgn(.scrollDirectionY) = -1 And .MoveOffsetY <= 0) Then
                    .MoveOffsetY = 0
                    .scrollDirectionY = 0
                End If
            End If
        End If

        If .UsandoArma And .Arma.WeaponWalk(.Heading).Started Then _
            attacked = True
            
            
        
        'If done moving stop animation
        If Not moved Then
            'Stop animations
            .Body.Walk(.Heading).Started = 0
            .Body.Walk(.Heading).FrameCounter = 1
            
            If Not attacked Then
                .Arma.WeaponWalk(.Heading).Started = 0
                .Arma.WeaponWalk(.Heading).FrameCounter = 1
                .UsandoArma = False
            End If
            
            .Escudo.ShieldWalk(.Heading).Started = 0
            .Escudo.ShieldWalk(.Heading).FrameCounter = 1
            
            .Moving = False
        End If
        
        PixelOffsetX = PixelOffsetX + .MoveOffsetX
        PixelOffsetY = PixelOffsetY + .MoveOffsetY
#If SeguridadAlkon Then
        If Not MI(CualMI).IsInvisible(CharIndex) Then
#Else
        If Not .invisible Then
#End If
            'Draw Body
            If .Body.Walk(.Heading).grhIndex Then _
                Call DDrawTransGrhtoSurface(.Body.Walk(.Heading), PixelOffsetX, PixelOffsetY, 1, 1, 0)
                
            If Not Traveling Then
            
            'Draw Head
            If .Head.Head(.Heading).grhIndex Or .NpcNumber > 0 Then
                If .Head.Head(.Heading).grhIndex Then _
                    Call DDrawTransGrhtoSurface(.Head.Head(.Heading), PixelOffsetX + .Body.HeadOffset.x, PixelOffsetY + .Body.HeadOffset.y, 1, 0)
                
                'Draw Helmet
                If .Casco.Head(.Heading).grhIndex Then _
                    Call DDrawTransGrhtoSurface(.Casco.Head(.Heading), PixelOffsetX + .Body.HeadOffset.x, PixelOffsetY + .Body.HeadOffset.y + OFFSET_HEAD, 1, 0)
                
                'Draw Weapon
                If .Arma.WeaponWalk(.Heading).grhIndex Then _
                    Call DDrawTransGrhtoSurface(.Arma.WeaponWalk(.Heading), PixelOffsetX, PixelOffsetY, 1, 1, 0)
                
                'Draw Shield
                If .Escudo.ShieldWalk(.Heading).grhIndex Then _
                    Call DDrawTransGrhtoSurface(.Escudo.ShieldWalk(.Heading), PixelOffsetX, PixelOffsetY, 1, 1, 0)
                
                Dim fuente As tFuente
                ' Set a default font.
                fuente = FuentesJuego.FuenteBase
                
                'Draw name over head
                If LenB(.Nombre) > 0 Then
                    If (Nombres = eNombresView.Rollover _
                        And (Abs(MouseTileX - .Pos.x) < 2 And (Abs(MouseTileY - .Pos.y)) < 2)) _
                        Or (Nombres = eNombresView.Fixed And (esGM(UserCharIndex) Or _
                        (.NpcNumber = 0 Or Abs(MouseTileX - .Pos.x) < 2 And (Abs(MouseTileY - .Pos.y)) < 2))) Then
                        Pos = getTagPosition(.Nombre)
                        
                        If .NpcNumber = 0 Then
                            If .priv = 0 Then
                                If .Atacable Then
                                    fuente = FuentesJuego.NickAtacable
                                Else
                                    If .Criminal Then
                                        fuente = FuentesJuego.NickCriminal
                                    Else
                                        fuente = FuentesJuego.NickCiudadano
                                    End If
                                End If
                            Else
                                'TODO: Ver qué corno es esta fuente.
                                fuente = GetFontByPrivs(.priv)
                            End If
                        Else
                            fuente = FuentesJuego.NickNpcs
                        End If
                        
                        line = Left$(.Nombre, Pos - 2)
                        Call RenderTextCenteredDDex(PixelOffsetX + TilePixelWidth \ 2, PixelOffsetY + 30, line, fuente.color, fuente)
    
                        'Clan
                        line = mid$(.Nombre, Pos)
                        Call RenderTextCenteredDDex(PixelOffsetX + TilePixelWidth \ 2, PixelOffsetY + 45, line, fuente.color, fuente)
                    End If
                End If
            End If
        Else
            'Draw berzerker glow
            'Dim fuente As tFuente


        End If
        
   End If
                
        'Update dialogs
        Call Dialogos.UpdateDialogPos(PixelOffsetX + TilePixelWidth \ 2, PixelOffsetY + .Body.HeadOffset.y + OFFSET_HEAD, CharIndex) '34 son los pixeles del grh de la cabeza que quedan superpuestos al cuerpo
        If Not (.overHeadAnimation Is Nothing) Then
            'TODO use global var for tickcounts
            .overHeadAnimation.Tick GetTickCount()
            .overHeadAnimation.Draw PixelOffsetX, PixelOffsetY
            If .overHeadAnimation.IsComplete Then
                Set .overHeadAnimation = Nothing
            End If
        End If
        'Draw FX
        For I = 0 To .LastFx
            If .fx(I).FxIndex <> 0 Then
                LastIndex = I
#If (ConAlfaB = 1) Then
                Call DDrawTransGrhtoSurfaceAlpha(.fx(I).FxGrh, PixelOffsetX + FxData(.fx(I).FxIndex).OffsetX, PixelOffsetY + FxData(.fx(I).FxIndex).OffsetY, 1, 1)
#Else
                Call DDrawTransGrhtoSurface(.fx(I).FxGrh, PixelOffsetX + FxData(.fx(I).FxIndex).OffsetX, PixelOffsetY + FxData(.fx(I).FxIndex).OffsetY, 1, 1)
#End If
                
                'Check if animation is over
                If .fx(I).FxGrh.Started = 0 Then _
                    .fx(I).FxIndex = 0
            End If
        Next I
        
        If .LastFx > LastIndex Then
            .LastFx = LastIndex
        End If
                'Draw FX
        If .glowFxIndex <> 0 Then
#If (ConAlfaB = 1) Then
            Call DDrawTransGrhtoSurfaceAlpha(.glowfX, PixelOffsetX + FxData(.glowFxIndex).OffsetX, PixelOffsetY + FxData(.glowFxIndex).OffsetY, 1, 1)
#Else
            Call DDrawTransGrhtoSurface(.glowfX, PixelOffsetX + FxData(.glowFxIndex).OffsetX, PixelOffsetY + FxData(.glowFxIndex).OffsetY, 1, 1)
#End If
            
            'Check if animation is over
            If .glowfX.Started = 0 Then _
                .glowFxIndex = 0
        End If
        
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CharRender de TileEngine.bas")
End Sub

Public Sub SetCharacterFx(ByVal CharIndex As Integer, ByVal fx As Integer, ByVal Loops As Integer, Optional ByVal slot As Byte = 255)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 12/03/04
'Sets an FX to the character.
'11/10/2016: Anagrama - It now has layers.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Byte
    Dim MyIndex As Byte
    
    With charlist(CharIndex)
        If slot = 255 Then
            If fx = 0 Then Exit Sub
            
            For I = 1 To .LastFx
                If .fx(I).FxIndex = 0 Then
                    MyIndex = I
                    Exit For
                End If
            Next I
            
            If MyIndex = 0 Then
                If .LastFx < 10 Then
                    .LastFx = .LastFx + 1
                    MyIndex = .LastFx
                Else
                    MyIndex = 10
                End If
            End If
        Else
            MyIndex = slot
        End If
        
        .fx(MyIndex).FxIndex = fx
        
        If .fx(MyIndex).FxIndex > 0 Then
            Call InitGrh(.fx(MyIndex).FxGrh, FxData(fx).Animacion)
        
            .fx(MyIndex).FxGrh.Loops = Loops
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetCharacterFx de TileEngine.bas")
End Sub

Public Sub SetCharacterGlowFx(ByVal CharIndex As Integer, ByVal fx As Integer, ByVal Loops As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 12/03/04
'Sets an FX to the character.
'***************************************************
On Error GoTo ErrHandler
  
    With charlist(CharIndex)
        .glowFxIndex = fx
        
        If .glowFxIndex > 0 Then
            Call InitGrh(.glowfX, FxData(fx).Animacion)
        
            .glowfX.Loops = Loops
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetCharacterGlowFx de TileEngine.bas")
End Sub

Public Sub CleanViewPort()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 12/03/04
'Fills the viewport with black.
'***************************************************
On Error GoTo ErrHandler
  
    Dim r As RECT
    Call BackBufferSurface.BltColorFill(r, vbBlack)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CleanViewPort de TileEngine.bas")
End Sub
Public Function GetAccountDrawRect(ByVal slot As Integer) As RECT

Dim gridX As Integer
Dim gridY As Integer

Dim OffsetX As Integer
Dim OffsetY As Integer

gridX = (slot - 1) Mod 4
gridY = (slot - 1) / 4
  
OffsetX = gridX * 100
OffsetY = gridY * 100

GetAccountDrawRect.Left = OffsetX
GetAccountDrawRect.Top = OffsetY

GetAccountDrawRect.Bottom = GetAccountDrawRect.Top + 100
GetAccountDrawRect.Right = GetAccountDrawRect.Left + 100
End Function

Public Sub Draw_Account_Grh(ByVal c_Slot As Byte, ByVal x As Byte, ByVal y As Byte, ByVal file_Index As Long, ByRef N_Rect As RECT, ByRef AUX_Rect As RECT)
 
'
' @ Dibuja un grh en el formulario de cuentas.
On Error GoTo ErrHandler
Dim offsetRect As RECT

offsetRect = GetAccountDrawRect(CInt(c_Slot))

Call MainDDEX.DBEx(file_Index, N_Rect, offsetRect.Left + x, offsetRect.Top + y, DDEXRGBA(255, 255, 255, 255))

'With BackBufferSurface
    
'     Call .BltFast(X, Y, SurfaceDB.Surface(file_Index), N_Rect, DDBLTFAST_SRCCOLORKEY Or DDBLTFAST_WAIT)
     
'     Call .BltToDC(frmAccount.picPj(c_Slot - 1).hdc, AUX_Rect, AUX_Rect)
     
'     Call frmAccount.picPj(c_Slot - 1).Refresh
 
'End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Draw_Account_Grh de TileEngine.bas")
End Sub

Public Sub DrawScreenIcons()
On Error GoTo ErrHandler
  
    If UserBersekerEnabled Then
        Dim a As Grh
        a.grhIndex = GrhFogata
        Call DDrawTransGrhtoSurface(a, 505, 375, 1, 1)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawScreenIcons de TileEngine.bas")
End Sub
