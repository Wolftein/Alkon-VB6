Attribute VB_Name = "ModDDEX"
Option Explicit
'Public TextoFX As New Cls_TextoFx

Public ddexConfig As DDEXCFG

Public Type tDDEXUICOMPONENT
    icon As Long
    hdc As Long
    hdcRed As Long
    BITMAP As Long
    BITMAPRed As Long
    cursor As Long
    File As Long
End Type

Public Type tDDEXEFFECTVALUES
    r As Single
    g As Single
    b As Single
    a As Single
End Type

Public Type tDDEXRGBA
    b As Byte
    g As Byte
    r As Byte
    a As Byte
End Type

Public Type DDEXLIGHTDRAW
    image As Long
    type As Byte
    r As RECT
    color As tDDEXRGBA
End Type


Public Type DDEXFILEARR
     fileNum As Long
     pointer As Long
     size As Long
     FileType As Byte
End Type

Public Type tDDEXCONSTCOLORS
    White As tDDEXRGBA
    Black As tDDEXRGBA
    red As tDDEXRGBA
    blue As tDDEXRGBA
    Yellow As tDDEXRGBA
    green As tDDEXRGBA
    
    fullAlpha As tDDEXRGBA
    voidAlpha As tDDEXRGBA
End Type


Public Type tFuente
    Nombre As String
    Tamanio As Long
    hdc As Long
    Negrita As Boolean
    Cursiva As Boolean
    color As tDDEXRGBA
    IDFuente As Long
End Type

Public Type tFuentesJuego
    FuenteBase As tFuente
    
    'Nicks
    NickCriminal As tFuente
    NickCiudadano As tFuente
    NickAtacable As tFuente
    NickConcilio As tFuente
    NickConsejo As tFuente
    NickDios As tFuente
    NickSemidios As tFuente
    NickConsejero As tFuente
    NickAdmins As tFuente
    NickRolemasters As tFuente
    NickNpcs As tFuente
    
    'General
    Talk As tFuente
    Fight As tFuente
    Warning As tFuente
    Info As tFuente
    InfoBold As tFuente
    Execution As tFuente
    Party As tFuente
    Poison As tFuente
    Guild As tFuente
    Server As tFuente
    GuildMsg As tFuente
    Centinela As tFuente
    GMSG As tFuente
    
    ConsejoVesA As tFuente
    ConcilioVesA As tFuente
    
    Inventarios As tFuente
    
    MapBanner As tFuente
    
    'GM As tFuente
    'Ciudadano as
    
    'FONTTYPE_TALK
    'FONTTYPE_FIGHT
    'FONTTYPE_WARNING
    'FONTTYPE_INFO
    'FONTTYPE_INFOBOLD
    'FONTTYPE_EJECUCION
    'FONTTYPE_PARTY
    'FONTTYPE_VENENO
    'FONTTYPE_GUILD
    'FONTTYPE_SERVER
    'FONTTYPE_GUILDMSG
    'FONTTYPE_CONSEJO
    'FONTTYPE_CONSEJOCAOS
    'FONTTYPE_CONSEJOVesA
    'FONTTYPE_CONSEJOCAOSVesA
    'FONTTYPE_CENTINELA
    'FONTTYPE_GMMSG
    'FONTTYPE_GM
    'FONTTYPE_CITIZEN
    'FONTTYPE_CONSE
    'FONTTYPE_DIOS
End Type

Public FuentesJuego As tFuentesJuego

Public imageBytes() As Byte

Public DDEXColors As tDDEXCONSTCOLORS

Public Type DDEXCFG
    vsync As Byte
    api As Byte
    Modo As Byte
    MODO2 As Byte
    memoria As Byte
    isDefferal As Byte
End Type

'Public Type RECT
'        Left As Long
'        Top As Long
'        Right As Long
'       Bottom As Long
'End Type

Dim rr As RECT

Public Enum DDEXEFECTOS
    CIRCULAR_1 = 0
    CIRCULAR_2 = 1
    CIRCULAR_3 = 2
    CIRCULAR_4 = 3
    SOPLETE_1 = 4
    SOPLETE_2 = 5
    SOPLETE_3 = 6
    SOPLETE_4 = 7
    PARED = 8
End Enum

Public Type CParticula
    efecto As Long
    x As Long
    y As Long
    X2 As Long
    Y2 As Long
    Ancho As Long
    alto As Long
    Vida As Long
    color As tDDEXRGBA
    RECT As RECT
    archivo As Long
    Intervalo As Long
    diametro As Long
    angulo  As Long
End Type


Public DDEXBlack As tDDEXRGBA

Public Enum DeathEffectStates
    Inactive
    ToGhost
    ToAlive
End Enum

Public Type tDeathEffect
    State As DeathEffectStates
    animation As Cls_DDEXColorAnimation
    Time As Long
End Type

Public DeathEffect As tDeathEffect

Public Enum PresenterEffectsEnum
    BossAppears = 0
    ENUMSIZE
End Enum

Public PresenterEffects(PresenterEffectsEnum.ENUMSIZE - 1) As IPresenterEffect

Public Declare Function CrearParticulas Lib "DDEX.dll" (ByRef c As Any) As Long
Public Declare Function DibujarParticulas Lib "DDEX.dll" (ByVal p As Long, ByVal x As Long, ByVal y As Long) As Long

Public Sub InitPresenterEffects()
On Error GoTo ErrHandler
  
    Dim I As Integer
    Set PresenterEffects(PresenterEffectsEnum.BossAppears) = New BossAppearsPresenterEffect
    
    For I = 0 To PresenterEffectsEnum.ENUMSIZE - 1
        PresenterEffects(I).init
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitPresenterEffects de ModDDEX.bas")
End Sub
Public Sub DrawPresenterEffects()
On Error GoTo ErrHandler
  
    Dim I As Integer
    For I = 0 To PresenterEffectsEnum.ENUMSIZE - 1
        PresenterEffects(I).Render
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawPresenterEffects de ModDDEX.bas")
End Sub
Public Sub DisablePresenterEffects(effect As PresenterEffectsEnum)
On Error GoTo ErrHandler
  
    If effect < PresenterEffectsEnum.ENUMSIZE Then
        PresenterEffects(effect).Disable
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DisablePresenterEffects de ModDDEX.bas")
End Sub

Public Sub DisableAllPresenterEffects()
On Error GoTo ErrHandler
  
    Dim I As Integer
    For I = 0 To PresenterEffectsEnum.ENUMSIZE - 1
        PresenterEffects(I).Disable
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DisableAllPresenterEffects de ModDDEX.bas")
End Sub

Public Sub EnablePresenterEffect(effect As PresenterEffectsEnum, Optional ByVal Arg1 As String)
On Error GoTo ErrHandler
  
    If effect < PresenterEffectsEnum.ENUMSIZE Then
        Select Case effect
            Case PresenterEffectsEnum.BossAppears
                PresenterEffects(PresenterEffectsEnum.BossAppears).SetArgs = Arg1
        End Select
        PresenterEffects(effect).Enabled
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EnablePresenterEffect de ModDDEX.bas")
End Sub

Public Sub InitDeathEffect()
On Error GoTo ErrHandler
  
    Set DeathEffect.animation = New Cls_DDEXColorAnimation
    DeathEffect.State = Inactive
    DeathEffect.Time = 1500
    Call DeathEffect.animation.init(DDEXRGBA(1, 1, 1, 1), DDEXRGBA(1, 1, 1, 1), 1000, False)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitDeathEffect de ModDDEX.bas")
End Sub

Public Sub GoAlive()
On Error GoTo ErrHandler
  
    Call DeathEffect.animation.Configure(DDEXRGBA(1, 0, 100, 1), DDEXRGBA(1, 100, 0, 1), DeathEffect.Time, False)
    DeathEffect.animation.Start
    DeathEffect.State = ToAlive
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GoAlive de ModDDEX.bas")
End Sub

Public Sub GoGhost()
On Error GoTo ErrHandler
  
    Call DeathEffect.animation.Configure(DDEXRGBA(1, 100, 0, 1), DDEXRGBA(1, 0, 100, 1), DeathEffect.Time, False)
    DeathEffect.animation.Start
    DeathEffect.State = ToGhost
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GoGhost de ModDDEX.bas")
End Sub

Public Sub ShowDeathEffect()
On Error GoTo ErrHandler
  
    
    Dim c As tDDEXRGBA
    Dim T As tDDEXEFFECTVALUES
    
    Select Case DeathEffect.State
    
        Case DeathEffectStates.Inactive
        
        Case DeathEffectStates.ToAlive
        
        If DeathEffect.animation.GetColorAndIsComplete(c) Then
            DeathEffect.State = Inactive
            MainDDEX.SetScreenEffect
        Else
            T.r = c.r / 100
            T.g = c.g / 100
            MainDDEX.SetScreenEffectWithValues GREY, T
        End If
        
            DeathEffect.animation.Tick
        Case DeathEffectStates.ToGhost
                    
            c = DeathEffect.animation.GetColor
            T.r = c.r / 100
            T.g = c.g / 100
            
            MainDDEX.SetScreenEffectWithValues GREY, T
            
            DeathEffect.animation.Tick
    End Select

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowDeathEffect de ModDDEX.bas")
End Sub

Public Function IniciarParticulas()
On Error GoTo ErrHandler
  
    Dim c As CParticula
    c.color.a = 180
    
    c.color.r = 255
    c.color.g = 255
    c.color.b = 128
        
    c.diametro = 100
    c.efecto = DDEXEFECTOS.CIRCULAR_1
    c.efecto = DDEXEFECTOS.SOPLETE_1
    c.x = 150
    c.y = 150
    c.archivo = 2
    c.RECT.Left = 0
    c.RECT.Top = 0
    c.RECT.Right = 32
    c.RECT.Bottom = 32
    c.Intervalo = 2
    c.Ancho = 20
    c.alto = 200
    IniciarParticulas = CrearParticulas(c)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IniciarParticulas de ModDDEX.bas")
End Function
Public Function IniciarParticulas2()
On Error GoTo ErrHandler
  
    Dim c As CParticula
    c.color.a = 180
    
    c.color.r = 255
    c.color.g = 255
    c.color.b = 128
        
    c.diametro = 100
    c.efecto = DDEXEFECTOS.CIRCULAR_1
    'c.efecto = DDEXEFECTOS.SOPLETE_1
    c.x = 150
    c.y = 150
    c.archivo = 2
    c.RECT.Left = 0
    c.RECT.Top = 0
    c.RECT.Right = 32
    c.RECT.Bottom = 32
    c.Intervalo = 2
    c.Ancho = 20
    c.alto = 200
    IniciarParticulas2 = CrearParticulas(c)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IniciarParticulas2 de ModDDEX.bas")
End Function
Public Function DDEXRGBA(a As Byte, r As Byte, g As Byte, b As Byte) As tDDEXRGBA
On Error GoTo ErrHandler
  
    DDEXRGBA.a = a
    DDEXRGBA.r = r
    DDEXRGBA.g = g
    DDEXRGBA.b = b
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DDEXRGBA de ModDDEX.bas")
End Function
Public Sub DDEXInit()
On Error GoTo ErrHandler
  
    
    DDEXColors.White = DDEXRGBA(255, 255, 255, 255)
    DDEXColors.Black = DDEXRGBA(255, 0, 0, 0)
    DDEXColors.Yellow = DDEXRGBA(255, 255, 255, 0)
    DDEXColors.green = DDEXRGBA(255, 0, 255, 0)
    DDEXColors.blue = DDEXRGBA(255, 0, 0, 255)
    DDEXColors.red = DDEXRGBA(255, 255, 0, 255)
    
    DDEXColors.fullAlpha = DDEXRGBA(255, 255, 255, 255)
    DDEXColors.voidAlpha = DDEXRGBA(0, 255, 255, 255)
    
    Set MainDDEX = New Cls_DDEx
    DDEXBlack = DDEXRGBA(255, 255, 255, 255)
    

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DDEXInit de ModDDEX.bas")
End Sub
Public Sub DDEXLoad(hwnd As Long)
On Error GoTo ErrHandler
  
  If Not MainDDEX.InitFromPlugin(GameConfig.Graphics.ddexSelectedPlugin, hwnd, "Graficos", ddexConfig) Then
        MsgBox "Error al iniciar video"
        End
    End If
    
    MainDDEX.SetGetBytes AddressOf DDEXProxyGetBytes
    
    Set colorAnimation = New Cls_DDEXColorAnimation
    Set DayLightAnimation = New Cls_DDEXColorAnimation
    
    Call colorAnimation.init(DDEXRGBA(255, 200, 200, 200), DDEXRGBA(255, 255, 255, 255), 200, True)
    Call DayLightAnimation.init(DDEXRGBA(255, 160, 160, 160), DDEXRGBA(250, 160, 160, 160), 1000, False)
    
    Call colorAnimation.Start
    Call DayLightAnimation.Start
    
    Call LoadFontDescription
    
    Call InitMapBanner
    Call InitDeathEffect
    Call InitPresenterEffects
  
    Set MainDDEXUI = MainDDEX.GetUI()
    Set MainNativeRender = New Cls_NativeRender
    Call MainNativeRender.SetDDEXUI(MainDDEXUI)
    Call InitWeather
    Call InitSimpleRender
    Call Inventario.Initialize(Mod_SimpleRender.simpleRenderFactory, frmMain.PicInv, MAX_INVENTORY_SLOTS, , , , , , , , , True)
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DDEXLoad de ModDDEX.bas")
End Sub
Public Sub InitMapBanner()
On Error GoTo ErrHandler
  
    MapBanner.font = FuentesJuego.MapBanner
    Set MapBanner.animation = New Cls_DDEXColorAnimation
    Call MapBanner.animation.init(DDEXRGBA(255, 255, 255, 255), DDEXRGBA(0, 255, 255, 255), 500, False)
    MapBanner.State = Inactive
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitMapBanner de ModDDEX.bas")
End Sub
Public Sub MapBannerShow(text As String, Optional ByVal duration As Long = 500)
On Error GoTo ErrHandler
  
    MapBanner.text = text
    MapBanner.State = FadeIn
    MapBanner.x = (MainViewWidth / 2) - (GetTextSize(MapBanner.font, text) / 2)
    MapBanner.y = 50
    MapBanner.Opacity = 150
    Call MapBanner.animation.Configure(DDEXRGBA(0, 0, 0, 0), DDEXRGBA(MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity), duration, False)
    Call MapBanner.animation.Start
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MapBannerShow de ModDDEX.bas")
End Sub
Public Sub MapBannerHide()
On Error GoTo ErrHandler
  
    MapBanner.State = Inactive
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MapBannerHide de ModDDEX.bas")
End Sub
Public Sub MapBannerDraw()
On Error GoTo ErrHandler
  
    Dim c As tDDEXRGBA
    
    If MapBanner.State <> Inactive Then
    
        Call MapBanner.animation.Tick
    
        If MapBanner.animation.GetColorAndIsComplete(c) Then
            Select Case MapBanner.State
                 Case Showing
                    Call MapBanner.animation.Configure(DDEXRGBA(MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity), DDEXRGBA(0, 0, 0, 0), 500, False)
                    Call MapBanner.animation.Start
                    MapBanner.State = FadeOut
                 Case FadeIn
                    Call MapBanner.animation.Configure(DDEXRGBA(MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity), DDEXRGBA(MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity, MapBanner.Opacity), 500, False)
                    Call MapBanner.animation.Start
                    MapBanner.State = Showing
                 Case FadeOut
                    MapBanner.State = Inactive
            End Select
        End If
        
        c.a = c.r
        c.r = 255
        c.g = 255
        c.b = 255
        
        Call MainDDEX.DBTexto(MapBanner.text, MapBanner.x, MapBanner.y, c, MapBanner.font)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MapBannerDraw de ModDDEX.bas")
End Sub

Public Function MakeDefaultDDEx(hwnd As Long) As Cls_DDEx
   Dim ddex_ As Cls_DDEx
   
On Error GoTo ErrHandler
  
   Set ddex_ = New Cls_DDEx
   Call ddex_.InitFromPlugin(GameConfig.Graphics.ddexSelectedPlugin, hwnd, "Graficos", ddexConfig)
   Set MakeDefaultDDEx = ddex_
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function MakeDefaultDDEx de ModDDEX.bas")
End Function
Public Sub LoadFontDescription()
On Error GoTo ErrHandler
  
    FuentesJuego.FuenteBase = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 255, 255, 255, 255)
    FuentesJuego.NickCriminal = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 255, 0, 0, 255)
    FuentesJuego.NickCiudadano = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 0, 128, 255, 255)
    FuentesJuego.NickAtacable = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 179, 50, 255, 255)
    FuentesJuego.NickAdmins = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 255, 255, 255, 255)
    FuentesJuego.NickDios = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 250, 250, 150, 255)
    FuentesJuego.NickSemidios = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 30, 255, 30, 255)
    FuentesJuego.NickConsejero = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 30, 150, 30, 255)
    FuentesJuego.NickAdmins = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 180, 180, 180, 255)
    FuentesJuego.NickConcilio = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 255, 50, 0, 255)
    FuentesJuego.NickConsejo = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 0, 195, 255, 255)
    FuentesJuego.NickNpcs = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 182, 169, 81, 255)
    
    FuentesJuego.Talk = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 255, 255, 255, 255)
    FuentesJuego.Fight = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 255, 0, 0, 255)
    FuentesJuego.Warning = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, True, 32, 51, 233, 255)
    FuentesJuego.Info = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 65, 190, 156, 255)
    FuentesJuego.InfoBold = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 65, 190, 156, 255)
    FuentesJuego.Execution = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 130, 130, 130, 255)
    FuentesJuego.Party = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 255, 180, 255, 255)
    FuentesJuego.Poison = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 0, 255, 0, 255)
    
    FuentesJuego.Guild = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 255, 255, 255, 255)
    FuentesJuego.Server = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 0, 185, 0, 0)
    FuentesJuego.GuildMsg = CreateFontInDDEX(MainDDEX, "Tahoma", 8, False, False, 255, 199, 27, 255)
    
    FuentesJuego.ConsejoVesA = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 0, 200, 255, 255)
    FuentesJuego.ConcilioVesA = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 255, 50, 0, 255)
    
    FuentesJuego.Centinela = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, False, 0, 255, 0, 255)
    FuentesJuego.GMSG = CreateFontInDDEX(MainDDEX, "Tahoma", 8, True, True, 255, 255, 255, 255)
    
    FuentesJuego.Inventarios = CreateFontInDDEX(MainDDEX, "Verdana", 7, True, False, 255, 255, 255, 255)
    
    FuentesJuego.MapBanner = CreateFontInDDEX(MainDDEX, "Tahoma", 20, False, False, 255, 255, 255, 255)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadFontDescription de ModDDEX.bas")
End Sub

Public Function GetFontByPrivs(ByVal privs As Integer) As tFuente
On Error GoTo ErrHandler
  
    Select Case privs
        Case 1
            GetFontByPrivs = FuentesJuego.NickConsejero
        Case 2
            GetFontByPrivs = FuentesJuego.NickSemidios
        Case 3
            GetFontByPrivs = FuentesJuego.NickDios
        Case 6
            GetFontByPrivs = FuentesJuego.NickConcilio
        Case 7
            GetFontByPrivs = FuentesJuego.NickConsejo
    End Select
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetFontByPrivs de ModDDEX.bas")
End Function



Public Function GetFontDescription(ByRef Nombre As String, ByVal Tamanio As Long, ByVal Negrita As Boolean, _
                                    ByVal Cursiva As Boolean, ByVal r As Byte, ByVal g As Byte, ByVal b As Byte, ByVal a As Byte) As tFuente
    Dim fnt As tFuente

On Error GoTo Err:

    With fnt
        .Nombre = Nombre
        .Tamanio = Tamanio
        .Negrita = Negrita
        .Cursiva = Cursiva
        .color.r = r
        .color.g = g
        .color.b = b
        .color.a = a
        
        .IDFuente = MainDDEX.CrearFuente(.Nombre, .Tamanio, .Negrita, .Cursiva)
        
    End With
    fnt.hdc = MainDDEX.GetFontHDC(fnt.IDFuente)
    GetFontDescription = fnt
    
    Exit Function
Err:
    Debug.Print Err.Description
    
End Function


Public Function CreateFontInDDEX(ByRef ddexInstance As Cls_DDEx, ByRef Nombre As String, ByVal Tamanio As Long, ByVal Negrita As Boolean, _
                                    ByVal Cursiva As Boolean, ByVal r As Byte, ByVal g As Byte, ByVal b As Byte, ByVal a As Byte) As tFuente
    Dim fnt As tFuente

On Error GoTo Err:

    With fnt
        .Nombre = Nombre
        .Tamanio = Tamanio
        .Negrita = Negrita
        .Cursiva = Cursiva
        .color.r = r
        .color.g = g
        .color.b = b
        .color.a = a
        
        .IDFuente = ddexInstance.CrearFuente(.Nombre, .Tamanio, .Negrita, .Cursiva)
        
    End With
    fnt.hdc = ddexInstance.GetFontHDC(fnt.IDFuente)
    CreateFontInDDEX = fnt
    
    Exit Function
Err:
    Debug.Print Err.Description
    
End Function

Public Function GetLightValue(ByVal value As Integer) As Integer
On Error GoTo ErrHandler
  
    Dim m As Integer
    Dim r As Integer
    m = value * 50 / 127
    r = CInt(m - 50)
    
    GetLightValue = IIf(r < -50, 0, r)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetLightValue de ModDDEX.bas")
End Function


Public Sub DDEXProxyGetBytes(ByRef data As DDEXFILEARR)
On Error GoTo ErrHandler
  
    DDEXProxyFreeBytes
    If GetImageFromNum(data.fileNum, imageBytes) Then
        data.FileType = 1
        data.pointer = VarPtr(imageBytes(0))
        data.size = UBound(imageBytes)
    Else
        data.FileType = 0
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DDEXProxyGetBytes de ModDDEX.bas")
End Sub

Public Sub DDEXProxyFreeBytes()
On Error GoTo ErrHandler
  
    Erase imageBytes
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DDEXProxyFreeBytes de ModDDEX.bas")
End Sub


Public Function GetImageFromNum(ByVal fileNum As Long, ByRef data() As Byte) As Boolean
'*****************************************************************
'Author: Loopzer
'Last Modify Date: 19/01/2015
'Retrieves a byte array from image num
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim InfoHead As INFOHEADER
    
    If Get_InfoHeader(App.path & "\" & Config_Inicio.DirGraficos & "\", fileNum & ".BMP", InfoHead) Then
        'Extract!
        GetImageFromNum = Extract_File(App.path & "\" & Config_Inicio.DirGraficos & "\", InfoHead, data)
    Else
        If Get_InfoHeader(App.path & "\" & Config_Inicio.DirGraficos & "\", fileNum & ".PNG", InfoHead) Then
            'Extract!
            GetImageFromNum = Extract_File(App.path & "\" & Config_Inicio.DirGraficos & "\", InfoHead, data)
        Else
            GetImageFromNum = False
        End If
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetImageFromNum de ModDDEX.bas")
End Function
