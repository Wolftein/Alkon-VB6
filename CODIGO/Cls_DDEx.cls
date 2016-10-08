VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_DDEx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit
'*******************************************************
'*Esta Clase fue Creada por Loopzer                    *
'*para facilitar el uso de                             *
'*Directx9 Directx8 y OGL                              *
'*******************************************************
'Pagina=Ddex.com.ar
'Mail=Loopzer@gmail.com
'DDEX Ver. 4.1.0.8

'futura funcion que iniciara la prueba de rendimiento
Private Declare Function IniciarPrueba Lib "DDEX.dll" () As Long

Private Declare Function SetPresentEffect Lib "DDEX.dll" (ByRef puntero As Any, ByVal effect As Long, ByRef data As Any) As Long

Private Declare Function SetRenderEffect Lib "DDEX.dll" (ByRef puntero As Any, ByVal effect As Long, ByRef data As Any) As Long

Private Declare Function ClearPresentEffect Lib "DDEX.dll" (ByRef puntero As Any, ByVal effect As Long) As Long

Private Declare Function CleanSolidObject Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function CleanLight Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function SetLight Lib "DDEX.dll" (ByRef puntero As Any, ByRef ld As Any) As Long

Private Declare Function SetMasterLight Lib "DDEX.dll" (ByRef puntero As Any, ByVal redLight As Long, ByVal greenLight As Long, ByVal blueLight As Long) As Long

Private Declare Function DGetHDCFont Lib "DDEX.dll" (ByRef puntero As Any, ByVal fuente As Long) As Long

Private Declare Function DibujarVertices Lib "DDEX.dll" (ByRef puntero As Any, ByRef v As Any, ByVal cantidad As Long, ByVal alphaf As Long) As Long

Private Declare Function DibujarCajaEx Lib "DDEX.dll" (ByRef puntero As Any, ByRef r As Any, ByRef color As Any, ByVal angulo As Long) As Long

Private Declare Function DibujarCaja Lib "DDEX.dll" (ByRef puntero As Any, ByRef r As Any, ByRef color As Any, ByVal angulo As Long) As Long

Private Declare Function DibujarLineaEx Lib "DDEX.dll" (ByRef puntero As Any, ByRef r As Any, ByRef color As Any) As Long

Private Declare Function PreCargarGrafico Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long) As Long

Private Declare Function ZoomPantalla Lib "DDEX.dll" (ByRef puntero As Any, ByVal zoom As Long) As Long

Private Declare Function IniciarMotor Lib "DDEX.dll" (ByRef puntero As Any, ByVal ventana As Long, ByRef carga As Any, ByRef Configuracion As Any) As Long

Private Declare Function RotarPantalla Lib "DDEX.dll" (ByRef puntero As Any, ByVal angulo As Long) As Long

Private Declare Function TerminarMotor Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function DibujarRGrafico Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal X As Long, ByVal Y As Long) As Long

Private Declare Function DibujarRGraficoAlpha Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal X As Long, ByVal Y As Long, ByRef color As Any) As Long

Private Declare Function DibujarRGraficoEx Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal X As Long, ByVal Y As Long, ByRef color As Any, ByVal angulo As Long) As Long

Private Declare Function DibujarTexto Lib "DDEX.dll" (ByRef puntero As Any, ByRef Texto As Any, ByVal X As Long, ByVal Y As Long, ByRef color As Any, ByVal fuente As Long) As Long

Private Declare Function DibujarTextoSombreado Lib "DDEX.dll" (ByRef puntero As Any, ByRef Texto As Any, ByVal X As Long, ByVal Y As Long, ByRef color As Any, ByVal fuente As Long, _
 ByVal Xs As Long, ByVal Ys As Long, ByRef cs As Any) As Long

'Private Declare Function CargarFuenteX Lib "DDEX.dll" (ByRef puntero As Any, ByRef fuente As Any, ByVal tam As Long, ByVal Negrita As Byte, ByVal Cursiva As Byte) As Long
Private Declare Function CargarFuenteX Lib "DDEX.dll" (ByRef puntero As Any, ByRef fuente As Any, ByVal tam As Long, ByVal Negrita As Long, ByVal Cursiva As Long, ByVal ID As Long) As Long

Private Declare Function LimpiarMotor Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function DibujarMotor Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function FlushBackground Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function FlushScreen Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function DibujarPantallaEx Lib "DDEX.dll" (ByRef puntero As Any, ByVal ventana As Long, ByRef entrada As Any, ByRef salida As Any) As Long

Private Declare Function DSetGetFileBytes Lib "DDEX.dll" (ByRef puntero As Any, ByVal func As Long) As Long

Private Declare Function DDEXSaveImage Lib "DDEX.dll" Alias "SaveImage" (ByRef puntero As Any, ByVal hwnd As Long, ByRef FileName As Any, ByVal imageType As Long) As Long

Public Enum MODO_MEMORIA
    DX9_MEM_D = 0 'manejo de memoria por defecto
    DX9_MEM_A = 1 'manejo de memoria administrador
    DX9_MEM_S = 2 'manejo de memoria de sistema
End Enum
Public Enum API_grafica
    DX9 = 0
    DX92 = 1
    OGL = 2
    DX8 = 3
End Enum
Public Enum MODO2
    DX9_VH = 0 'usar procesamiento de vertices por hardware
    DX9_VS = 1 'usar procesamiento de vertices por software
    OGL_V = 2 'solo es una guia
End Enum

Public Enum Modo
    DX9_HARD = 0
    DX9_REF = 1
    DX9_SOF = 2
    OGL_ = 2 'solo es una guia
End Enum

Public Enum PRESENT_EFFECTS
    Default = 0
    INVERTCOLOR
    GREY
    red
    green
    blue
    INVERTTEXTURE
    RELIEF
    VIBRATIONFULL
    VIBRATIONSIMPLE
    SHAKE
    DRUNK
    FLASH
    RELIEFCOLOR
    BLUR
    ENUMSIZE
End Enum
Public Enum RENDER_EFFECTS
    None = 0
    INVERTCOLORS = 1
    GREYSCALE = 2
    REDSCALE = 3
    GREENSCALE = 4
    BLUESCALE = 5
    INVERTTEXTURE = 6
    RELIEF = 7
    SWINGING = 8
    wave = 9
    Custom = 10
End Enum

Private Declare Function VB6_ArrayPointer Lib "msvbvm60" Alias "VarPtr" (arr As Any) As Long

Private puntero As Long


Public Sub PreCargar(archivo As Long)
On Error Resume Next
    PreCargarGrafico ByVal VB6_ArrayPointer(puntero), archivo
End Sub
'vertices x,y,z,rhw,color
Public Sub DibujarVerticesEx(ByRef v, ByVal cantidad As Long, ByVal alphaf As Long)
    DibujarVertices puntero, v, cantidad, alphaf
End Sub
Friend Sub SetGetBytes(ByVal func As Long)
    On Error Resume Next
    
    DSetGetFileBytes ByVal VB6_ArrayPointer(puntero), func
    
End Sub
Public Sub MasterLight(redLight As Long, greenLight As Long, blueLight As Long)

    SetMasterLight ByVal VB6_ArrayPointer(puntero), redLight, greenLight, blueLight

End Sub
Public Sub ResetLights()
     CleanLight ByVal VB6_ArrayPointer(puntero)
End Sub

Friend Sub AddLight(ld As DDEXLIGHTDRAW)
     SetLight ByVal VB6_ArrayPointer(puntero), ld
End Sub

Public Function GetFontHDC(ByVal fuente As Long) As Long
    On Error Resume Next
    
    GetFontHDC = DGetHDCFont(ByVal VB6_ArrayPointer(puntero), fuente)
    
End Function

Public Function PresentEffect(effect As Long)
    SetPresentEffect ByVal VB6_ArrayPointer(puntero), effect, ByVal 0
End Function

Friend Function IniciarDefferal(ByVal hwnd As Long, carpeta As String, cfg As DDEXCFG) As Boolean
Dim cfg2 As DDEXCFG

cfg2 = cfg
cfg2.isDefferal = 1
IniciarDefferal = Iniciar(hwnd, carpeta, cfg2)

End Function
'carpeta = la carpeta donde se encuentren los graficos
'soporta BMP y PNG  automaticamente se carga el BMP numero y si no existe lo busca en PNG

Friend Function Iniciar(ByVal hwnd As Long, carpeta As String, cfg As DDEXCFG) As Boolean
    On Error Resume Next
    puntero = 0
    Iniciar = True
    cfg.MODO2 = 1
    cfg.isDefferal = 0
    If IniciarMotor(puntero, hwnd, ByVal StrPtr(StrConv(carpeta, vbFromUnicode)), cfg) = -1 Then Iniciar = False
    'IniciarMotor ByVal VB6_ArrayPointer(puntero), hwnd, ByVal StrPtr(StrConv(carpeta, vbFromUnicode)), cc
End Function
Public Sub SetearZoom(zoom_ As Long)
On Error Resume Next
   ZoomPantalla ByVal VB6_ArrayPointer(puntero), zoom_
End Sub
Public Sub Termina()
    TerminarMotor ByVal VB6_ArrayPointer(puntero)
End Sub

Public Function CrearFuente(Nombre As String, tam As Long, Optional Negrita As Boolean = False, Optional Cursiva As Boolean = False, Optional ID As Long = -1)
    Dim negritaL As Long
    Dim cursivaL As Long

    negritaL = 0
    cursivaL = 0
    
    If Negrita Then
        negritaL = 1
    End If
    
    If Cursiva Then
        cursivaL = 1
    End If
    
    CrearFuente = CargarFuenteX(ByVal VB6_ArrayPointer(puntero), ByVal StrPtr(StrConv(Nombre, vbFromUnicode)), tam, negritaL, cursivaL, ID)

End Function
Friend Sub DBTextoSombreado(ByVal str As String, ByVal X As Integer, ByVal Y As Integer, lColor As tDDEXRGBA, fuente As Long, ByVal Xs As Integer, ByVal Ys As Integer, cs As tDDEXRGBA)
    If LenB(str) = 0 Then Exit Sub
    DibujarTextoSombreado puntero, ByVal StrPtr(StrConv(str, vbFromUnicode)), X, Y, lColor, fuente, Xs, Ys, cs
End Sub
Friend Sub DBTexto(ByVal str As String, ByVal X As Integer, ByVal Y As Integer, lColor As tDDEXRGBA, ByRef fuente As tFuente)
    If LenB(str) = 0 Then Exit Sub
    DibujarTexto puntero, ByVal StrPtr(StrConv(str, vbFromUnicode)), X, Y, lColor, fuente.IDFuente
End Sub

Public Sub SaveScreenShot(ByVal hwnd As Long, FileName As String, imageType As Long)

DDEXSaveImage puntero, hwnd, ByVal StrPtr(StrConv(FileName, vbFromUnicode)), imageType

End Sub

Friend Sub DbCaja(X As Long, Y As Long, Ancho As Long, alto As Long, lColor As tDDEXRGBA, Optional angulo As Long = 0)
    Dim r As RECT
    r.Left = X
    r.Top = Y
    r.Bottom = Y + alto
    r.Right = X + Ancho
    DibujarCaja puntero, r, lColor, angulo
    'DibujarCajaEx ByVal VB6_ArrayPointer(puntero), r, lColor, angulo
End Sub
Friend Sub DbCajaEx(X As Long, Y As Long, Ancho As Long, alto As Long, lColor As tDDEXRGBA, Optional angulo As Long = 0)
    Dim r As RECT
    r.Left = X
    r.Top = Y
    r.Bottom = Y + alto
    r.Right = X + Ancho
    DibujarCajaEx puntero, r, lColor, angulo
    'DibujarCajaEx ByVal VB6_ArrayPointer(puntero), r, lColor, angulo
End Sub

Friend Sub DbLinea(X As Long, Y As Long, x2 As Long, y2 As Long, lColor As tDDEXRGBA)
    Dim r As RECT
    r.Left = X
    r.Top = Y
    r.Bottom = y2
    r.Right = x2
    DibujarLineaEx ByVal VB6_ArrayPointer(puntero), r, lColor
End Sub

Friend Sub MostrarPantallaEx(entrada As RECT, salida As RECT, ventana As Long)
    DibujarPantallaEx ByVal VB6_ArrayPointer(puntero), ventana, entrada, salida
End Sub

' Dibuja y muestra en pantalla lo dibujado
Public Sub MostrarPantalla()
    FlushScreen puntero
    DibujarMotor puntero
    'DibujarMotor ByVal VB6_ArrayPointer(puntero)
End Sub

' Todo lo que se dibujó hasta ahora se presenta junto con el resto de los efectos (incluídas luces)
Public Sub DibujarScreen()
    FlushScreen puntero
End Sub

' Muestra el buffer dibujado.
Public Sub MostrarScreen()
    DibujarMotor puntero
End Sub

Public Sub GirarPantalla(angulo As Long)
    RotarPantalla ByVal VB6_ArrayPointer(puntero), angulo
End Sub
Public Sub LimpiarPantalla()
    LimpiarMotor puntero
    FlushBackground puntero
    CleanSolidObject puntero
    'LimpiarMotor ByVal VB6_ArrayPointer(puntero)
End Sub
Friend Sub DBEx(archivo As Long, Rec As RECT, ByVal X As Integer, ByVal Y As Integer, c As tDDEXRGBA, Optional angulo As Long = 0)
    DibujarRGraficoEx puntero, archivo, Rec, X, Y, c, angulo
    'DibujarRGraficoEx ByVal VB6_ArrayPointer(puntero), archivo, Rec, X, Y, c, angulo
End Sub

Friend Sub DBAlfa(archivo As Long, Rec As RECT, ByVal X As Integer, ByVal Y As Integer, c As tDDEXRGBA)
    DibujarRGraficoAlpha puntero, archivo, Rec, X, Y, c
    'DibujarRGraficoAlpha ByVal VB6_ArrayPointer(puntero), archivo, Rec, X, Y, c
End Sub
Friend Sub DBGrafico(archivo As Long, ByVal X As Long, ByVal Y As Long, RRect As RECT, Optional ColorKey As Boolean = True)
    DibujarRGrafico puntero, archivo, RRect, X, Y
    'DibujarRGrafico ByVal VB6_ArrayPointer(puntero), archivo, RRect, X, Y
End Sub
Public Sub SetDrawEffect(Optional effect As Long = 0)
    SetRenderEffect puntero, effect, 0
End Sub
Friend Sub SetDrawEffectWithValues(effect As RENDER_EFFECTS, values As tDDEXEFFECTVALUES)
    SetRenderEffect puntero, effect, values
End Sub
Friend Sub SetScreenEffectWithValues(effect As PRESENT_EFFECTS, values As tDDEXEFFECTVALUES)
    SetPresentEffect puntero, effect, values
End Sub
Public Sub SetScreenEffect(Optional effect As PRESENT_EFFECTS = PRESENT_EFFECTS.Default)
    If effect = PRESENT_EFFECTS.Default Then
        ClearPresentEffect puntero, -1
    Else
        SetPresentEffect puntero, effect, 0
    End If
    
End Sub

Public Sub RemoveScreenEffect(effect As PRESENT_EFFECTS)
        ClearPresentEffect puntero, effect
End Sub


