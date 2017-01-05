VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_UtilEx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Private Declare Function UtilEx_IconFromMemoryBitmap Lib "UTILEX.dll" (buff() As Byte) As Long

Private Type GUID
  Data1 As Long
  Data2 As Integer
  Data3 As Integer
  Data4(7) As Byte
End Type

Private Type PICTDESC
   cbSize As Long
   picType As Long   ' one of VB's PictureTypeConstants
   hImage As Long    ' HBITMAP, HMETAFILE, HICON, HENHMETAFILE
   Data1 As Long      ' HBITMAP HPALETTE, HMETAFILE xExt
   Data2 As Long      ' HMETAFILE yExt
End Type

' Note that StdPicture is a interface implemented by the OLE
' Automation type library Stdole2.tlb. You will need to add
' a project reference to the typelib in order to use this function.
Private Declare Function OleCreatePictureIndirect Lib "olepro32.dll" _
                            (pPictDesc As PICTDESC, _
                            RefIID As GUID, _
                            ByVal fPictureOwnsHandle As Long, _
                            ppvObj As StdPicture) As Long


Public Function ByteArrayToIcon(byteArray() As Byte) As StdPicture
On Error GoTo ErrHandler
  
Dim l As Long
    l = UtilEx_IconFromMemoryBitmap(byteArray())

Set ByteArrayToIcon = GetPicture(l, vbPicTypeIcon, True)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ByteArrayToIcon de Cls_UtilEx.cls")
End Function



Private Function GetPicture(hImage As Long, _
                                        dwPicType As PictureTypeConstants, _
                                        fDestroyHandle As Boolean) As StdPicture
On Error GoTo ErrHandler
  
  Dim pd As PICTDESC
  Dim IID_IDispatch As GUID

  If hImage = 0 Then Exit Function

  ' Fill picture description
  With pd
    .cbSize = Len(pd)
    .picType = dwPicType 'vbPicTypeIcon
    .hImage = hImage
  End With

  ' Fill IDispatch Interface ID, {00020400-0000-0000-C000-000000046}
  With IID_IDispatch
    .Data1 = &H20400
    .Data4(0) = &HC0
    .Data4(7) = &H46
  End With

  ' Create the Picture object
  Call OleCreatePictureIndirect(pd, IID_IDispatch, fDestroyHandle, GetPicture)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetPicture de Cls_UtilEx.cls")
End Function

