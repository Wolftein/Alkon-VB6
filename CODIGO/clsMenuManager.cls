VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMenuManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SetWindowLong _
   Lib "User32" Alias "SetWindowLongA" ( _
       ByVal hwnd As Long, _
       ByVal nIndex As Long, _
       ByVal dwNewLong As Long) As Long

Private Declare Function GetWindowLong _
   Lib "User32" Alias "GetWindowLongA" ( _
       ByVal hwnd As Long, _
       ByVal nIndex As Long) As Long

Private Declare Function SetLayeredWindowAttributes _
   Lib "User32" ( _
       ByVal hwnd As Long, _
       ByVal crKey As Long, _
       ByVal bAlpha As Long, _
       ByVal dwFlags As Long) As Long

Private Const GWL_EXSTYLE As Integer = (-20)
Private Const WS_EX_LAYERED As Long = &H80000
Private Const LWA_ALPHA As Long = &H2

Private WithEvents picMenu As PictureBox
Attribute picMenu.VB_VarHelpID = -1
Private WithEvents Container As PictureBox
Attribute Container.VB_VarHelpID = -1

Private InvSurface As DirectDrawSurface7            'DD Surface used to render everything

Public Event OptionClicked(ByVal SelOption As Byte)
Public Event MenuHide()

Private Const OPTION_WIDTH As Byte = 90 ' pixels
Private Const OPTION_HEIGHT As Byte = 16 ' pixels

Private OptionIndex As Integer
Private InPicArea As Boolean

Private MenuActual As tMenu

Public Sub Initialize(ByRef picDisplay As PictureBox, ByRef Source As PictureBox)
'***************************************************
'Author: ZaMa
'Last Modify Date: 07/05/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    Set picMenu = picDisplay
    Set Container = Source
    
    With picMenu
        'Make sure auto-redraw is set to true
        .AutoRedraw = True
        
        'Set apropiate scale (pixel)
        .ScaleMode = 3
    
        .Width = OPTION_WIDTH
        .Visible = False
    End With
    
    'initialize DX stuff
    Dim SurfaceDesc As DDSURFACEDESC2
    
    'Make sure DirectDraw was correctly initialized
    If DirectDraw Is Nothing Then Exit Sub
            
    'Set surface's description
    With SurfaceDesc
        .lFlags = DDSD_CAPS Or DDSD_HEIGHT Or DDSD_WIDTH
        .ddsCaps.lCaps = DDSCAPS_OFFSCREENPLAIN Or DDSCAPS_SYSTEMMEMORY
        .lHeight = OPTION_HEIGHT
        .lWidth = OPTION_WIDTH
    End With
        
    'Create menu surface
    Set InvSurface = DirectDraw.CreateSurface(SurfaceDesc)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Initialize de clsMenuManager.cls")
End Sub

Friend Sub Show(ByRef Menu As tMenu, ByVal X As Integer, ByVal Y As Integer)
'***************************************************
'Author: ZaMa
'Last Modify Date: 07/05/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim OptionCounter As Long
    
    ' Store menu
    MenuActual = Menu
    
    With picMenu
    
        .Visible = False
    
        .Height = OPTION_HEIGHT * MenuActual.NumActions
        .Left = X
        .Top = Y
    
        ' Render options
        For OptionCounter = 1 To MenuActual.NumActions
            Call RenderOption(OptionCounter, False)
        Next OptionCounter
        
        OptionIndex = 0
        
        ' Show it
        .Visible = True
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Show de clsMenuManager.cls")
End Sub

Public Sub Hide()
'***************************************************
'Author: ZaMa
'Last Modify Date: 07/05/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    picMenu.Visible = False
    RaiseEvent MenuHide
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Hide de clsMenuManager.cls")
End Sub

Private Sub picMenu_Click()
'***************************************************
'Author: ZaMa
'Last Modify Date: 07/05/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    If OptionIndex > 0 Then
        RaiseEvent OptionClicked(MenuActual.Actions(OptionIndex).ActionIndex)
        picMenu.Visible = False
        RaiseEvent MenuHide
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub picMenu_Click de clsMenuManager.cls")
End Sub

Private Sub picMenu_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'***************************************************
'Author: ZaMa
'Last Modify Date: 07/05/2011
'Render focus option.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim Index As Integer
    Index = Int(Y / OPTION_HEIGHT) + 1
    
    If Index <= 0 Or Index > MenuActual.NumActions Then Exit Sub
    
    If Index <> OptionIndex Or Not InPicArea Then
    
        ' Switch Focus
        If Index <> OptionIndex Then
            If OptionIndex <> 0 Then _
                Call RenderOption(OptionIndex, False)
        End If
        
        Call RenderOption(Index, True)
    
        OptionIndex = Index
        InPicArea = True
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub picMenu_MouseMove de clsMenuManager.cls")
End Sub

Private Sub RenderOption(ByVal Index As Byte, ByVal Focus As Boolean)
'*************************************************
'Author: ZaMa
'Last Modify Date: 07/05/2011
'
'*************************************************
On Error GoTo ErrHandler
  
   Dim destRect As RECT
   Dim SrcRect As RECT
   Dim TempRect As RECT
   
   Dim GrhIndex As Integer
   If Focus Then
       GrhIndex = MenuActual.Actions(Index).FocusGrh
   Else
       GrhIndex = MenuActual.Actions(Index).NormalGrh
   End If

   With destRect
       .Top = (Index - 1) * GrhData(GrhIndex).pixelHeight
       .Left = 0
       .Bottom = .Top + GrhData(GrhIndex).pixelHeight
       .Right = GrhData(GrhIndex).pixelWidth
   End With

    'Get source rect
    With SrcRect
        .Left = GrhData(GrhIndex).sX
        .Top = GrhData(GrhIndex).sY
        .Right = .Left + GrhData(GrhIndex).pixelWidth
        .Bottom = .Top + GrhData(GrhIndex).pixelHeight
    End With
       
   'Render the option grh
    InvSurface.BltFast 0, 0, _
        SurfaceDB.Surface(GrhData(GrhIndex).fileNum), SrcRect, DDBLTFAST_WAIT Or DDBLTFAST_NOCOLORKEY
       
    With TempRect
       .Right = GrhData(GrhIndex).pixelWidth
       .Bottom = GrhData(GrhIndex).pixelHeight
    End With
   
    InvSurface.BltToDC picMenu.hdc, TempRect, destRect
   
    Call SetWindowLong(picMenu.hwnd, GWL_EXSTYLE, GetWindowLong(picMenu.hwnd, GWL_EXSTYLE) Or WS_EX_LAYERED)
    Call SetLayeredWindowAttributes(picMenu.hwnd, 0, (255 * 10) / 100, LWA_ALPHA)

   
    picMenu.Refresh
   

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RenderOption de clsMenuManager.cls")
End Sub

Private Sub Container_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'***************************************************
'Author: ZaMa
'Last Modify Date: 25/05/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    If InPicArea Then
        If picMenu.Visible Then
            If OptionIndex <> 0 Then Call RenderOption(OptionIndex, False)
            InPicArea = False
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Container_MouseMove de clsMenuManager.cls")
End Sub

Private Sub Container_Click()
'***************************************************
'Author: ZaMa
'Last Modify Date: 25/05/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    picMenu.Visible = False
    RaiseEvent MenuHide
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Container_Click de clsMenuManager.cls")
End Sub

Private Sub Class_Terminate()
On Error Resume Next
On Error GoTo ErrHandler
  
    Call SetWindowLong(picMenu.hwnd, GWL_EXSTYLE, GetWindowLong(picMenu.hwnd, GWL_EXSTYLE) And Not WS_EX_LAYERED)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Class_Terminate de clsMenuManager.cls")
End Sub

