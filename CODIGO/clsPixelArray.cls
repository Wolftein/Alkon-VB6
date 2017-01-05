VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPixelArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'**************************************************************************
'Argentum Online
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
'**************************************************************************

'
' Module author: D'Artagnan (24/08/2014)
'

Option Explicit

Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, _
    ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, _
    ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, _
    source As Any, ByVal length As Long)
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hdc As Long, pBitmapInfo As BITMAPINFO, _
    ByVal un As Long, ByRef lplpVoid As Long, ByVal handle As Long, ByVal dw As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function SetDIBitsToDevice Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, _
    ByVal Y As Long, ByVal dX As Long, ByVal dy As Long, ByVal srcX As Long, ByVal srcY As Long, _
    ByVal Scan As Long, ByVal NumScans As Long, lpBits As Any, BitsInfo As BITMAPINFO, _
    ByVal wUsage As Long) As Long
Private Declare Function VarPtrArray Lib "msvbvm60.dll" Alias "VarPtr" (Var() As Any) As Long

Private Type RGBQUAD
    rgbBlue As Byte
    rgbGreen As Byte
    rgbRed As Byte
    rgbReserved As Byte  ' Not used
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long  ' These values are ignored
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
    bmiColors As RGBQUAD
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type

Private Type SAFEARRAY
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As Long
    rgsabound(0 To 1) As SAFEARRAYBOUND
End Type

Private Const HORZRES = 8   ' Width
Private Const VERTRES = 10  ' Height

Private Const BI_RGB = 0
Private Const DIB_RGB_COLORS = 0
Private Const SRCCOPY = &HCC0020

Private abBitValues() As Byte
Private saBitValues As SAFEARRAY

Private bmi As BITMAPINFO
Private hdcBitmap As Long
Private nBitmapWidth As Long
Private nBitmapHeight As Long

Private Sub Class_Terminate()
'******************************************
'Author: D'Artagnan
'Date: 24/08/2014
'Free allocated memory.
'******************************************
On Error GoTo ErrHandler
  
    Call CopyMemory(ByVal VarPtrArray(abBitValues), 0&, 4)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Class_Terminate de clsPixelArray.cls")
End Sub

Public Function GetPixel(ByVal X As Long, ByVal Y As Long) As Long
'******************************************
'Author: D'Artagnan
'Date: 24/08/2014
'A faster implementation of Windows API's GetPixel().
'******************************************
On Error GoTo ErrHandler
  
    Dim nIndex As Long
    
    ' Make sure it's a valid position.
    If Not ValidCoords(X, Y) Then
        GetPixel = -1
    Else
        ' Colors are stored as BGR.
        nIndex = X * 3
        GetPixel = RGB(abBitValues(nIndex + 2, Y), abBitValues(nIndex + 1, Y), _
                       abBitValues(nIndex, Y))
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function GetPixel de clsPixelArray.cls")
End Function

Public Sub LoadDC(ByVal hdc As Long, Optional ByVal nWidth As Long, Optional ByVal nHeight As Long)
'******************************************
'Author: D'Artagnan
'Date: 24/08/2014
'Load pixels data from the specified device context.
'Consider passing width and height values when possible.
'Otherwise, they might be automatically calculated.
'******************************************
On Error GoTo ErrHandler
  
    Dim hMemoryDC As Long
    Dim hDIBSection As Long
    Dim lpBuffer As Long  ' Points to the pixels array.
    Dim rcDC As RECT
    
    hMemoryDC = CreateCompatibleDC(hdc)
    
    If hMemoryDC = 0 Then
        Debug.Print "[clsBitmap] Failed while creating compatible device context."
        Exit Sub
    End If
    
    ' Calculate width and height if necessary.
    If nWidth = 0 Then
        nWidth = GetDeviceCaps(hdc, HORZRES)
    End If
    If nHeight = 0 Then
        nHeight = GetDeviceCaps(hdc, VERTRES)
    End If

    With bmi.bmiHeader
        .biSize = Len(bmi.bmiHeader)
        .biWidth = nWidth
        .biHeight = -nHeight  ' Top-down
        .biPlanes = 1
        .biBitCount = 24
        .biCompression = BI_RGB
    End With
    
    ' Create a copy to work with.
    hDIBSection = CreateDIBSection(hMemoryDC, bmi, DIB_RGB_COLORS, lpBuffer, 0, 0)
    Call SelectObject(hMemoryDC, hDIBSection)
    Call BitBlt(hMemoryDC, 0, 0, nWidth, nHeight, hdc, 0, 0, SRCCOPY)

    ' Build a 2D array (X, Y) where the pixels data will be stored.
    With saBitValues
        .cbElements = 1
        .cDims = 2
        .rgsabound(0).cElements = bmi.bmiHeader.biHeight
        .rgsabound(1).cElements = (bmi.bmiHeader.biWidth * 3 + 3) And &HFFFFFFFC
        .pvData = lpBuffer
    End With
    
    ' Let us acceed the data using an array which points to the previous structure.
    ' 4 is the pointer size.
    Call CopyMemory(ByVal VarPtrArray(abBitValues()), VarPtr(saBitValues), 4)
    
    hdcBitmap = hdc
    nBitmapWidth = nWidth
    nBitmapHeight = nHeight
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LoadDC de clsPixelArray.cls")
End Sub

Public Sub Refresh(Optional ByVal nRectX As Long, Optional ByVal nRectY As Long, _
                   Optional ByVal nRectWidth As Long, Optional ByVal nRectHeight As Long)
'******************************************
'Author: D'Artagnan
'Date: 24/08/2014
'Update device context.
'******************************************
    ' Convert from lower-left to upper-left if necessary.
On Error GoTo ErrHandler
  
    Call SetDIBitsToDevice(hdcBitmap, nRectX, nRectY, _
                           IIf(nRectWidth, nRectWidth, nBitmapWidth), _
                           IIf(nRectHeight, nRectHeight, nBitmapHeight), _
                           nRectX, _
                           IIf(nRectY, nBitmapHeight - nRectY - nRectHeight, 0), _
                           0, nBitmapHeight, abBitValues(0, 0), bmi, _
                           DIB_RGB_COLORS)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Refresh de clsPixelArray.cls")
End Sub

Public Sub SetPixel(ByVal X As Long, ByVal Y As Long, ByVal crColor As Long)
'******************************************
'Author: D'Artagnan
'Date: 24/08/2014
'A faster implementation of Windows API's SetPixel().
'Set the specified color at the (X, Y) pixel.
'******************************************
On Error GoTo ErrHandler
  
    Dim nIndex As Long
    
    nIndex = X * 3
    
    If ValidCoords(X, Y) Then
        abBitValues(nIndex + 2, Y) = crColor And &HFF&            ' Red
        abBitValues(nIndex + 1, Y) = (crColor And &HFF00&) \ 256  ' Green
        abBitValues(nIndex, Y) = (crColor And &HFF0000) \ 65536   ' Blue
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetPixel de clsPixelArray.cls")
End Sub

Public Function ValidCoords(ByVal X As Long, ByVal Y As Long) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 24/08/2014
'Return True if the (X, Y) point is inside the screen limits.
'False othersie.
'******************************************
On Error GoTo ErrHandler
  
    ValidCoords = X >= 0 And X < nBitmapWidth And Y >= 0 And Y < nBitmapHeight
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ValidCoords de clsPixelArray.cls")
End Function

