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

Private Declare Function UI_GetUIComponentFromImage Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long) As tDDEXUICOMPONENT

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

Private Declare Function CreateDDEX Lib "DDEX.dll" (ByRef plugin As Any, ByRef puntero As Any, ByVal ventana As Long, ByRef carga As Any, ByRef Configuracion As Any) As Long

Private Declare Function IniciarMotor Lib "DDEX.dll" (ByRef puntero As Any, ByVal ventana As Long, ByRef carga As Any, ByRef Configuracion As Any) As Long

Private Declare Function RotarPantalla Lib "DDEX.dll" (ByRef puntero As Any, ByVal angulo As Long) As Long

Private Declare Function TerminarMotor Lib "DDEX.dll" (ByRef puntero As Any) As Long

Private Declare Function DibujarRGrafico Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal x As Long, ByVal y As Long) As Long

Private Declare Function DibujarRGraficoAlpha Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal x As Long, ByVal y As Long, ByRef color As Any) As Long
Private Declare Function DibujarRGraficoAlphaEx Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal x As Long, ByVal y As Long, ByRef color As Any, ByVal angle As Long) As Long


Private Declare Function DibujarRGraficoEx Lib "DDEX.dll" (ByRef puntero As Any, ByVal archivo As Long, ByRef r As Any, ByVal x As Long, ByVal y As Long, ByRef color As Any, ByVal angulo As Long) As Long

Private Declare Function DibujarTexto Lib "DDEX.dll" (ByRef puntero As Any, ByRef Texto As Any, ByVal x As Long, ByVal y As Long, ByRef color As Any, ByVal fuente As Long) As Long

Private Declare Function DibujarTextoSombreado Lib "DDEX.dll" (ByRef puntero As Any, ByRef Texto As Any, ByVal x As Long, ByVal y As Long, ByRef color As Any, ByVal fuente As Long, _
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
    RedScale = 3
    GREENSCALE = 4
    BLUESCALE = 5
    INVERTTEXTURE = 6
    RELIEF = 7
    SWINGING = 8
    wave = 9
    Custom = 10
End Enum

Private Declare Function VB6_ArrayPointer Lib "msvbvm60" Alias "VarPtr" (arr As Any) As Long
Private UI As Cls_DDExUI

Private puntero As Long


Public Sub PreCargar(archivo As Long)
On Error GoTo ErrHandler
  
On Error Resume Next
    PreCargarGrafico ByVal VB6_ArrayPointer(puntero), archivo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub PreCargar de Cls_DDEx.cls")
End Sub
'vertices x,y,z,rhw,color
Public Sub DibujarVerticesEx(ByRef v, ByVal cantidad As Long, ByVal alphaf As Long)
On Error GoTo ErrHandler
  
    DibujarVertices puntero, v, cantidad, alphaf
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DibujarVerticesEx de Cls_DDEx.cls")
End Sub
Friend Sub SetGetBytes(ByVal func As Long)
On Error GoTo ErrHandler
  
    On Error Resume Next
    
    DSetGetFileBytes ByVal VB6_ArrayPointer(puntero), func
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetGetBytes de Cls_DDEx.cls")
End Sub
Public Sub MasterLight(redLight As Long, greenLight As Long, blueLight As Long)
On Error GoTo ErrHandler
  

    SetMasterLight ByVal VB6_ArrayPointer(puntero), redLight, greenLight, blueLight

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MasterLight de Cls_DDEx.cls")
End Sub
Public Sub ResetLights()
On Error GoTo ErrHandler
  
     CleanLight ByVal VB6_ArrayPointer(puntero)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ResetLights de Cls_DDEx.cls")
End Sub

Friend Sub AddLight(ld As DDEXLIGHTDRAW)
On Error GoTo ErrHandler
  
     SetLight ByVal VB6_ArrayPointer(puntero), ld
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddLight de Cls_DDEx.cls")
End Sub

Public Function GetFontHDC(ByVal fuente As Long) As Long
On Error GoTo ErrHandler
  
    On Error Resume Next
    
    GetFontHDC = DGetHDCFont(ByVal VB6_ArrayPointer(puntero), fuente)
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetFontHDC de Cls_DDEx.cls")
End Function

Public Function PresentEffect(effect As Long)
On Error GoTo ErrHandler
  
    SetPresentEffect ByVal VB6_ArrayPointer(puntero), effect, ByVal 0
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function PresentEffect de Cls_DDEx.cls")
End Function

Friend Function IniciarDefferal(ByVal hwnd As Long, carpeta As String, cfg As DDEXCFG) As Boolean
On Error GoTo ErrHandler
  
Dim cfg2 As DDEXCFG

cfg2 = cfg
cfg2.isDefferal = 1
IniciarDefferal = Iniciar(hwnd, carpeta, cfg2)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IniciarDefferal de Cls_DDEx.cls")
End Function

'pluginName name of plugin with .dll ext("DDEX_DX8_2008.dll")
'carpeta = la carpeta donde se encuentren los graficos
'soporta BMP y PNG  automaticamente se carga el BMP numero y si no existe lo busca en PNG
Friend Function InitFromPlugin(pluginName As String, ByVal hwnd As Long, carpeta As String, cfg As DDEXCFG) As Boolean
On Error GoTo ErrHandler
  
    On Error Resume Next
    puntero = 0
    InitFromPlugin = True
    cfg.isDefferal = 0
    If CreateDDEX(ByVal StrPtr(StrConv(pluginName, vbFromUnicode)), puntero, hwnd, ByVal StrPtr(StrConv(carpeta, vbFromUnicode)), cfg) = -1 Then InitFromPlugin = False
    
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function InitFromPlugin de Cls_DDEx.cls")
End Function

Friend Function Iniciar(ByVal hwnd As Long, carpeta As String, cfg As DDEXCFG) As Boolean
On Error GoTo ErrHandler
  
    On Error Resume Next
    puntero = 0
    Iniciar = True
    cfg.isDefferal = 0
    If IniciarMotor(puntero, hwnd, ByVal StrPtr(StrConv(carpeta, vbFromUnicode)), cfg) = -1 Then Iniciar = False
    'If CreateDDEX(ByVal StrPtr(StrConv("DDEX_DX8_2008.dll", vbFromUnicode)), puntero, hwnd, ByVal StrPtr(StrConv(carpeta, vbFromUnicode)), cfg) = -1 Then Iniciar = False
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Iniciar de Cls_DDEx.cls")
End Function
Public Sub SetearZoom(zoom_ As Long)
On Error Resume Next
On Error GoTo ErrHandler
  
   ZoomPantalla ByVal VB6_ArrayPointer(puntero), zoom_
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetearZoom de Cls_DDEx.cls")
End Sub
Public Sub Termina()
On Error GoTo ErrHandler
  
    TerminarMotor ByVal VB6_ArrayPointer(puntero)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Termina de Cls_DDEx.cls")
End Sub

Public Function CrearFuente(Nombre As String, tam As Long, Optional Negrita As Boolean = False, Optional Cursiva As Boolean = False, Optional ID As Long = -1)
On Error GoTo ErrHandler
  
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

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CrearFuente de Cls_DDEx.cls")
End Function
Friend Sub DBTextoSombreado(ByVal str As String, ByVal x As Integer, ByVal y As Integer, lColor As tDDEXRGBA, fuente As Long, ByVal Xs As Integer, ByVal Ys As Integer, cs As tDDEXRGBA)
On Error GoTo ErrHandler
  
    If LenB(str) = 0 Then Exit Sub
    DibujarTextoSombreado puntero, ByVal StrPtr(StrConv(str, vbFromUnicode)), x, y, lColor, fuente, Xs, Ys, cs
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DBTextoSombreado de Cls_DDEx.cls")
End Sub
Friend Sub DBTexto(ByVal str As String, ByVal x As Integer, ByVal y As Integer, lColor As tDDEXRGBA, ByRef fuente As tFuente)
On Error GoTo ErrHandler
  
    If LenB(str) = 0 Then Exit Sub
    DibujarTexto puntero, ByVal StrPtr(StrConv(str, vbFromUnicode)), x, y, lColor, fuente.IDFuente
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DBTexto de Cls_DDEx.cls")
End Sub

Public Sub SaveScreenShot(ByVal hwnd As Long, FileName As String, imageType As Long)
On Error GoTo ErrHandler
  

DDEXSaveImage puntero, hwnd, ByVal StrPtr(StrConv(FileName, vbFromUnicode)), imageType

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveScreenShot de Cls_DDEx.cls")
End Sub

Friend Sub DbCaja(x As Long, y As Long, Ancho As Long, alto As Long, lColor As tDDEXRGBA, Optional angulo As Long = 0)
On Error GoTo ErrHandler
  
    Dim r As RECT
    r.Left = x
    r.Top = y
    r.Bottom = y + alto
    r.Right = x + Ancho
    DibujarCaja puntero, r, lColor, angulo
    'DibujarCajaEx ByVal VB6_ArrayPointer(puntero), r, lColor, angulo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DbCaja de Cls_DDEx.cls")
End Sub
Friend Sub DbCajaEx(x As Long, y As Long, Ancho As Long, alto As Long, lColor As tDDEXRGBA, Optional angulo As Long = 0)
On Error GoTo ErrHandler
  
    Dim r As RECT
    r.Left = x
    r.Top = y
    r.Bottom = y + alto
    r.Right = x + Ancho
    DibujarCajaEx puntero, r, lColor, angulo
    'DibujarCajaEx ByVal VB6_ArrayPointer(puntero), r, lColor, angulo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DbCajaEx de Cls_DDEx.cls")
End Sub
Friend Sub DbLinea(x As Long, y As Long, X2 As Long, Y2 As Long, lColor As tDDEXRGBA)
On Error GoTo ErrHandler
  
    Dim r As RECT
    r.Left = x
    r.Top = y
    r.Bottom = Y2
    r.Right = X2
    DibujarLineaEx ByVal VB6_ArrayPointer(puntero), r, lColor
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DbLinea de Cls_DDEx.cls")
End Sub

Friend Sub MostrarPantallaEx(entrada As RECT, salida As RECT, ventana As Long)
On Error GoTo ErrHandler
  
    DibujarPantallaEx ByVal VB6_ArrayPointer(puntero), ventana, entrada, salida
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MostrarPantallaEx de Cls_DDEx.cls")
End Sub

' Dibuja y muestra en pantalla lo dibujado
Public Sub MostrarPantalla()
On Error GoTo ErrHandler
  
    FlushScreen puntero
    DibujarMotor puntero
    'DibujarMotor ByVal VB6_ArrayPointer(puntero)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MostrarPantalla de Cls_DDEx.cls")
End Sub

' Todo lo que se dibujó hasta ahora se presenta junto con el resto de los efectos (incluídas luces)
Public Sub DibujarScreen()
On Error GoTo ErrHandler
  
    FlushScreen puntero
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DibujarScreen de Cls_DDEx.cls")
End Sub

' Muestra el buffer dibujado.
Public Sub MostrarScreen()
On Error GoTo ErrHandler
  
    DibujarMotor puntero
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MostrarScreen de Cls_DDEx.cls")
End Sub

Public Sub GirarPantalla(angulo As Long)
On Error GoTo ErrHandler
  
    RotarPantalla ByVal VB6_ArrayPointer(puntero), angulo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GirarPantalla de Cls_DDEx.cls")
End Sub
Public Sub LimpiarPantalla()
On Error GoTo ErrHandler
  
    LimpiarMotor puntero
    FlushBackground puntero
    CleanSolidObject puntero
    'LimpiarMotor ByVal VB6_ArrayPointer(puntero)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LimpiarPantalla de Cls_DDEx.cls")
End Sub
Friend Sub DBEx(archivo As Long, Rec As RECT, ByVal x As Integer, ByVal y As Integer, c As tDDEXRGBA, Optional ByVal angulo As Long = 0)
On Error GoTo ErrHandler
  
    DibujarRGraficoEx puntero, archivo, Rec, x, y, c, angulo
    'DibujarRGraficoEx ByVal VB6_ArrayPointer(puntero), archivo, Rec, X, Y, c, angulo
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DBEx de Cls_DDEx.cls")
End Sub
Friend Sub DBAlfaEx(archivo As Long, Rec As RECT, ByVal x As Integer, ByVal y As Integer, c As tDDEXRGBA, ByVal angle As Integer)
On Error GoTo ErrHandler
  
    DibujarRGraficoAlphaEx puntero, archivo, Rec, x, y, c, angle
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DBAlfa de Cls_DDEx.cls")
End Sub

Friend Sub DBAlfa(archivo As Long, Rec As RECT, ByVal x As Integer, ByVal y As Integer, c As tDDEXRGBA)
On Error GoTo ErrHandler
  
    DibujarRGraficoAlpha puntero, archivo, Rec, x, y, c
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DBAlfa de Cls_DDEx.cls")
End Sub
Friend Sub DBGrafico(archivo As Long, ByVal x As Long, ByVal y As Long, RRect As RECT, Optional ColorKey As Boolean = True)
On Error GoTo ErrHandler
  
    DibujarRGrafico puntero, archivo, RRect, x, y
    'DibujarRGrafico ByVal VB6_ArrayPointer(puntero), archivo, RRect, X, Y
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DBGrafico de Cls_DDEx.cls")
End Sub
Public Sub SetDrawEffect(Optional effect As Long = 0)
On Error GoTo ErrHandler
  
    SetRenderEffect puntero, effect, 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetDrawEffect de Cls_DDEx.cls")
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
On Error GoTo ErrHandler
  
    Else
        SetPresentEffect puntero, effect, 0
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetScreenEffect de Cls_DDEx.cls")
End Sub

Public Sub RemoveScreenEffect(effect As PRESENT_EFFECTS)
        ClearPresentEffect puntero, effect
End Sub

Friend Function GetUIComponentFromImage(archivo As Long) As tDDEXUICOMPONENT
On Error GoTo ErrHandler
  
GetUIComponentFromImage = UI_GetUIComponentFromImage(puntero, archivo)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetUIComponentFromImage de Cls_DDEx.cls")
End Function

Friend Function GetUI() As Cls_DDExUI
    If UI Is Nothing Then
        Set UI = New Cls_DDExUI
        Call UI.SetDDEXPointer(puntero)
    End If
    Set GetUI = UI
End Function
