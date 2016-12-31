VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsByteBuffer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
                                    ByRef destination As Any, _
                                    ByRef source As Any, _
                                    ByVal length As Long)

Private data() As Byte

Private CurrentPos As Long
Private lastPos As Long
Private hFile As Long

Private Const INVALID_FILE_HANDLER As Integer = -1
Private Const DEFAULT_MAX_SIZE_FILE As Long = 65535
Private Const BYTE_SIZE As Byte = 1
Private Const BOOL_SIZE As Byte = 2
Private Const INTEGER_SIZE As Byte = 2
Private Const LONG_SIZE As Byte = 4
Private Const SINGLE_SIZE As Byte = 4
Private Const DOUBLE_SIZE As Byte = 8
'Private Const STRING_LENGTH_SIZE As Byte = 2

Public Sub initializeReader(ByRef arrayByte() As Byte)
On Error GoTo ErrHandler
  
lastPos = UBound(arrayByte)
ReDim data(lastPos) As Byte

Call CopyMemory(data(0), arrayByte(0), lastPos + 1)
CurrentPos = 0
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub initializeReader de clsByteBuffer.cls")
End Sub

Public Sub initializeWriter(ByVal fileHandler As Integer)
On Error GoTo ErrHandler
  
ReDim data(DEFAULT_MAX_SIZE_FILE * 20) As Byte

hFile = fileHandler
CurrentPos = 0
lastPos = -1
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub initializeWriter de clsByteBuffer.cls")
End Sub

Public Sub getBytes(ByRef destination() As Byte, Optional ByVal length As Long = -1)
On Error GoTo ErrHandler
  
If length >= 0 Then
    Call CopyMemory(destination(0), data(CurrentPos), length)
Else
    Call CopyMemory(destination(0), data(0), lastPos + 1)
End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub getBytes de clsByteBuffer.cls")
End Sub

Public Function getByte() As Byte
On Error GoTo ErrHandler
  
getByte = data(CurrentPos)
CurrentPos = CurrentPos + BYTE_SIZE
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getByte de clsByteBuffer.cls")
End Function

Public Function getBoolean() As Boolean
On Error GoTo ErrHandler
  
Call CopyMemory(getBoolean, data(CurrentPos), BOOL_SIZE)
CurrentPos = CurrentPos + BOOL_SIZE
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getBoolean de clsByteBuffer.cls")
End Function

Public Function getInteger() As Integer
On Error GoTo ErrHandler
  
Call CopyMemory(getInteger, data(CurrentPos), INTEGER_SIZE)
CurrentPos = CurrentPos + INTEGER_SIZE
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getInteger de clsByteBuffer.cls")
End Function

Public Function getLong() As Long
On Error GoTo ErrHandler
  
Call CopyMemory(getLong, data(CurrentPos), LONG_SIZE)
CurrentPos = CurrentPos + LONG_SIZE
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getLong de clsByteBuffer.cls")
End Function

Public Function getSingle() As Single
On Error GoTo ErrHandler
  
Call CopyMemory(getSingle, data(CurrentPos), SINGLE_SIZE)
CurrentPos = CurrentPos + SINGLE_SIZE
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getSingle de clsByteBuffer.cls")
End Function

Public Function getDouble() As Double
On Error GoTo ErrHandler
  
Call CopyMemory(getDouble, data(CurrentPos), DOUBLE_SIZE)
CurrentPos = CurrentPos + DOUBLE_SIZE
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getDouble de clsByteBuffer.cls")
End Function

Public Function getString(Optional ByVal length As Integer = -1) As String
On Error GoTo ErrHandler
  
Dim ret() As Byte

If length < 0 Then
    length = getInteger()
    getString = getString(length)
Else
    If length > 0 Then
        ReDim ret(length - 1) As Byte
        
        Call CopyMemory(ret(0), data(CurrentPos), length)
        
        getString = StrConv(ret, vbUnicode)
        CurrentPos = CurrentPos + length
    End If
End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getString de clsByteBuffer.cls")
End Function

Public Sub putByte(ByVal value As Byte)
On Error GoTo ErrHandler
  
data(lastPos + 1) = value
lastPos = lastPos + BYTE_SIZE
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putByte de clsByteBuffer.cls")
End Sub

Public Sub putBoolean(ByVal value As Boolean)
On Error GoTo ErrHandler
  
Call CopyMemory(data(lastPos + 1), value, BOOL_SIZE)
lastPos = lastPos + BOOL_SIZE
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putBoolean de clsByteBuffer.cls")
End Sub

Public Sub putInteger(ByVal value As Integer)
On Error GoTo ErrHandler
  
Call CopyMemory(data(lastPos + 1), value, INTEGER_SIZE)
lastPos = lastPos + INTEGER_SIZE
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putInteger de clsByteBuffer.cls")
End Sub

Public Sub putLong(ByVal value As Long)
On Error GoTo ErrHandler
  
Call CopyMemory(data(lastPos + 1), value, LONG_SIZE)
lastPos = lastPos + LONG_SIZE
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putLong de clsByteBuffer.cls")
End Sub

Public Sub putSingle(ByVal value As Single)
On Error GoTo ErrHandler
  
Call CopyMemory(data(lastPos + 1), value, SINGLE_SIZE)
lastPos = lastPos + SINGLE_SIZE
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putSingle de clsByteBuffer.cls")
End Sub

Public Sub putDouble(ByVal value As Double)
On Error GoTo ErrHandler
  
Call CopyMemory(data(lastPos + 1), value, DOUBLE_SIZE)
lastPos = lastPos + DOUBLE_SIZE
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putDouble de clsByteBuffer.cls")
End Sub

Public Sub putString(ByRef str As String, Optional ByVal withLength As Boolean = True)
On Error GoTo ErrHandler
  
Dim length As Long

length = Len(str)

If withLength Then
    Call putInteger(length)
    Call putString(str, False)
Else
    If length > 0 Then
        Call CopyMemory(data(lastPos + 1), ByVal StrPtr(StrConv(str, vbFromUnicode)), length)
    
        lastPos = lastPos + length
    End If
End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putString de clsByteBuffer.cls")
End Sub

Public Sub getVoid(ByVal length As Integer)
On Error GoTo ErrHandler
  
CurrentPos = CurrentPos + length
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub getVoid de clsByteBuffer.cls")
End Sub

Public Sub putVoid(ByVal length As Integer)
On Error GoTo ErrHandler
  
lastPos = lastPos + length
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub putVoid de clsByteBuffer.cls")
End Sub

Public Sub clearData()
On Error GoTo ErrHandler
  
ReDim data(DEFAULT_MAX_SIZE_FILE) As Byte

CurrentPos = 0
lastPos = -1
hFile = -1
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub clearData de clsByteBuffer.cls")
End Sub

Public Function getLastPos() As Long
On Error GoTo ErrHandler
  
getLastPos = lastPos
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getLastPos de clsByteBuffer.cls")
End Function

Public Function getCurrentPos() As Long
On Error GoTo ErrHandler
  
getCurrentPos = CurrentPos
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getCurrentPos de clsByteBuffer.cls")
End Function

Public Function EOF() As Boolean
On Error GoTo ErrHandler
  
EOF = (CurrentPos > UBound(data))
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EOF de clsByteBuffer.cls")
End Function

Public Sub saveBuffer()
On Error GoTo ErrHandler
  
Dim buf() As Byte

If hFile > 0 Then
    ReDim buf(lastPos) As Byte
    
    Call CopyMemory(buf(0), data(0), lastPos + 1)
    Put hFile, , buf
End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub saveBuffer de clsByteBuffer.cls")
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandler
hFile = INVALID_FILE_HANDLER
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Class_Initialize de clsByteBuffer.cls")
End Sub

Private Sub Class_Terminate()
Erase data()
  
End Sub
