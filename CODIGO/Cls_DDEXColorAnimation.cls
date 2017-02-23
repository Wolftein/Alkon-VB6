VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_DDEXColorAnimation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit
'*******************************************************
'*Esta Clase fue Creada por Loopzer                    *
'*para facilitar las animaciones de colores            *
'*******************************************************
'Pagina=Ddex.com.ar
'Mail=Loopzer@gmail.com

Private Declare Function ColorAnimation_Create Lib "DDEX.dll" (ByRef fromColor As tDDEXRGBA, ByRef toColor As tDDEXRGBA, ByVal duration As Long, ByVal isLoop As Long) As Long

Private Declare Function ColorAnimation_Configure Lib "DDEX.dll" (ByVal pointer As Long, ByRef fromColor As tDDEXRGBA, ByRef toColor As tDDEXRGBA, ByVal duration As Long, ByVal isLoop As Long) As Long

Private Declare Function ColorAnimation_Start Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Function ColorAnimation_StartWithTicks Lib "DDEX.dll" (ByVal pointer As Long, ByVal ticks As Long) As Long

Private Declare Sub ColorAnimation_GetColorRef Lib "DDEX.dll" (ByVal pointer As Long, ByRef c As tDDEXRGBA)

Private Declare Function ColorAnimation_GetColorAndIsComplete Lib "DDEX.dll" (ByVal pointer As Long, ByRef c As tDDEXRGBA) As Long

Private Declare Function ColorAnimation_IsComplete Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Function ColorAnimation_Tick Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Function ColorAnimation_TickWithTicks Lib "DDEX.dll" (ByVal pointer As Long, ByVal ticks As Long) As Long

Private Declare Function ColorAnimation_Delete Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Function VB6_ArrayPointer Lib "msvbvm60" Alias "VarPtr" (arr As Any) As Long

Private pointer As Long


Friend Sub Init(fromColor As tDDEXRGBA, toColor As tDDEXRGBA, duration As Long, isLoop As Boolean)
On Error GoTo ErrHandler
  
    
    pointer = ColorAnimation_Create(fromColor, toColor, duration, isLoop)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Init de Cls_DDEXColorAnimation.cls")
End Sub

Public Sub Start()
On Error GoTo ErrHandler
  
    ColorAnimation_Start pointer
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Start de Cls_DDEXColorAnimation.cls")
End Sub

Friend Sub Configure(fromColor As tDDEXRGBA, toColor As tDDEXRGBA, duration As Long, isLoop As Boolean)
On Error GoTo ErrHandler
  
    ColorAnimation_Configure pointer, fromColor, toColor, duration, isLoop
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Configure de Cls_DDEXColorAnimation.cls")
End Sub

Public Sub StartWithTicks(ticks As Long)
On Error GoTo ErrHandler
  
ColorAnimation_StartWithTicks pointer, ticks
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub StartWithTicks de Cls_DDEXColorAnimation.cls")
End Sub

Public Sub Tick()
On Error GoTo ErrHandler
  
    ColorAnimation_Tick pointer
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Tick de Cls_DDEXColorAnimation.cls")
End Sub
Public Sub TickWithTicks(ticks As Long)
On Error GoTo ErrHandler
  
ColorAnimation_TickWithTicks pointer, ticks
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub TickWithTicks de Cls_DDEXColorAnimation.cls")
End Sub

Public Function IsComplete() As Boolean
On Error GoTo ErrHandler
  
    Dim c As tDDEXRGBA
    IsComplete = GetColorAndIsComplete(c)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsComplete de Cls_DDEXColorAnimation.cls")
End Function
Friend Function GetColorAndIsComplete(ByRef c As tDDEXRGBA) As Boolean
On Error GoTo ErrHandler
  
    GetColorAndIsComplete = ColorAnimation_GetColorAndIsComplete(pointer, c)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetColorAndIsComplete de Cls_DDEXColorAnimation.cls")
End Function
Friend Function GetColor() As tDDEXRGBA
On Error GoTo ErrHandler
  
    Dim c As tDDEXRGBA
    c.r = 255
    c.g = 255
    c.b = 255
    
    ColorAnimation_GetColorRef pointer, c
    GetColor = c
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetColor de Cls_DDEXColorAnimation.cls")
End Function

Public Sub Delete()
On Error GoTo ErrHandler
  
    ColorAnimation_Delete pointer
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Delete de Cls_DDEXColorAnimation.cls")
End Sub


