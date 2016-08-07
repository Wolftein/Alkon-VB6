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

Private Declare Function ColorAnimation_Create Lib "DDEX.dll" (ByRef fromColor As tDDEXRGBA, ByRef toColor As tDDEXRGBA, ByVal duration As Long, ByVal isLoop As Boolean) As Long

Private Declare Function ColorAnimation_Start Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Sub ColorAnimation_GetColorRef Lib "DDEX.dll" (ByVal pointer As Long, ByRef c As tDDEXRGBA)

Private Declare Function ColorAnimation_Tick Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Function ColorAnimation_Delete Lib "DDEX.dll" (ByVal pointer As Long) As Long

Private Declare Function VB6_ArrayPointer Lib "msvbvm60" Alias "VarPtr" (arr As Any) As Long

Private pointer As Long


Friend Sub Init(fromColor As tDDEXRGBA, toColor As tDDEXRGBA, duration As Long, isLoop As Boolean)
    
    pointer = ColorAnimation_Create(fromColor, toColor, duration, isLoop)

End Sub

Public Sub Start()
    ColorAnimation_Start pointer
End Sub
Public Sub StartWithTicks(ticks As Long)
End Sub

Public Sub Tick()
    ColorAnimation_Tick pointer
End Sub
Public Sub TickWithTicks(ticks As Long)
End Sub

Public Function IsComplete() As Boolean
    IsComplete = True
End Function
Friend Function GetColorAndIsComplete(ByRef c As tDDEXRGBA) As Boolean
    c.r = 255
    c.g = 255
    c.b = 255
    GetColorAndIsComplete = True
End Function
Friend Function GetColor() As tDDEXRGBA
    Dim c As tDDEXRGBA
    c.r = 255
    c.g = 255
    c.b = 255
    
    ColorAnimation_GetColorRef pointer, c
    GetColor = c
End Function

Public Sub Delete()
    ColorAnimation_Delete pointer
End Sub


