Attribute VB_Name = "modCustomCursors"
Option Explicit

Public Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type
 
Public Type PicBmp
    Size As Long
    Type As Long
    hBmp As Long
    hPal As Long
    Reserved As Long
End Type
 
Public Enum ePictureFromFileType
    AS_BITMAP = &H0
    AS_ICON = &H1
    AS_CURSOR = &H2
End Enum

Public Enum eMousePointerModifier
    Normal = 1
    Disabled
    
    LastElement
End Enum

Public Enum eMousePointerAction
    Default = 1
    Taming
    Lumberjacking
    Mining
    Fishing
    Spell
    Arrow
    
    LastElement
End Enum

Private Const LR_LOADFROMFILE As Integer = &H10
Private CustomMousePointers(eMousePointerAction.LastElement - 1, eMousePointerModifier.LastElement - 1) As Picture


Public Sub LoadCustomMousePointerPictures()
    Dim CursorsPath As String
    CursorsPath = DirExtras()

    Set CustomMousePointers(eMousePointerAction.Default, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Default.cur", ePictureFromFileType.AS_CURSOR)
    'Set CustomMousePointers(eMousePointerAction.Normal, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Hand.ico", ePictureFromFileType.AS_CURSOR)
    
    Set CustomMousePointers(eMousePointerAction.Spell, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Magic_Normal.cur", ePictureFromFileType.AS_CURSOR)
    Set CustomMousePointers(eMousePointerAction.Spell, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Magic_Disabled.cur", ePictureFromFileType.AS_CURSOR)
    
    'Set CustomMousePointers(eMousePointerAction.Arrow, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Arrow_Normal.cur", ePictureFromFileType.AS_CURSOR)
    'Set CustomMousePointers(eMousePointerAction.Arrow, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Arrow_Disabled.cur", ePictureFromFileType.AS_CURSOR)
    
    'Set CustomMousePointers(eMousePointerAction.Taming, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Hand.ico", ePictureFromFileType.AS_CURSOR)
    'Set CustomMousePointers(eMousePointerAction.Taming, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Hand.ico", ePictureFromFileType.AS_CURSOR)
    
    'Set CustomMousePointers(eMousePointerAction.Lumberjacking, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Hatchet.ico", ePictureFromFileType.AS_CURSOR)
    'Set CustomMousePointers(eMousePointerAction.Lumberjacking, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Hatchet_Disabled.ico", ePictureFromFileType.AS_CURSOR)
    
    'Set CustomMousePointers(eMousePointerAction.Mining, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Pickaxe.ico", ePictureFromFileType.AS_CURSOR)
    'Set CustomMousePointers(eMousePointerAction.Mining, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Pickaxe_Disabled.ico", ePictureFromFileType.AS_CURSOR)
    
    'Set CustomMousePointers(eMousePointerAction.Fishing, eMousePointerModifier.Normal) = PictureFromFile(CursorsPath & "Hand.ico", ePictureFromFileType.AS_CURSOR)
    'Set CustomMousePointers(eMousePointerAction.Fishing, eMousePointerModifier.Disabled) = PictureFromFile(CursorsPath & "Hand.ico", ePictureFromFileType.AS_CURSOR)
    

    
    
End Sub

Public Function GetDefaultMousePointer() As Picture
    Set GetDefaultMousePointer = CustomMousePointers(eMousePointerAction.Default, eMousePointerModifier.Normal)
End Function

Public Function GetMousePointerForAction(ByVal Action As eMousePointerAction, ByVal Modifier As eMousePointerModifier) As Picture
    
    Set GetMousePointerForAction = CustomMousePointers(Action, Modifier)

    ' If the requested mouse pointer doesnt exist, the use the normal/default one.
    If GetMousePointerForAction Is Nothing Then
        Set GetMousePointerForAction = CustomMousePointers(eMousePointerAction.Default, eMousePointerModifier.Normal)
    End If
    
End Function

Public Sub SetFormCursorDefault(ByRef Form As Form)
    Form.MousePointer = MousePointerConstants.vbCustom
    Form.MouseIcon = CustomMousePointers(eMousePointerAction.Default, eMousePointerModifier.Normal)
End Sub


Private Function PictureFromFile(ByRef ImagePath As String, ByVal PictureType As ePictureFromFileType) As IPicture

Dim PicInfo As PicBmp
Dim hImage As Long
Dim tmpPic As IPictureDisp
Dim IID_IDispatch As GUID
Dim OlePictureType As PictureTypeConstants

If PictureType = AS_BITMAP Then
    OlePictureType = vbPicTypeBitmap
Else
    OlePictureType = vbPicTypeIcon
End If

    hImage = LoadImage(ByVal 0, ImagePath, PictureType, 0, 0, LR_LOADFROMFILE)

    'Setup the Guid for the function
    With IID_IDispatch
        
        .Data1 = &H20400
        .Data4(0) = &HC0
        .Data4(7) = &H46
    
    End With
    
    'Setup the pic structure
    With PicInfo
    
    .Size = Len(PicInfo)
        .Type = OlePictureType
        .hBmp = hImage
 
    End With
 
    'create the picture
    Call OleCreatePictureIndirect(PicInfo, IID_IDispatch, 1, tmpPic)
 
    Set PictureFromFile = tmpPic
 
End Function
