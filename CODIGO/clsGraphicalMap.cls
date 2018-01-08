VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsGraphicalMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsGraphicalMap
' Author    : Anagrama
' Date      : 12/08/2016
' Purpose   : Dibuja un mapa grafico e interactivo con todos sus chiches.
'---------------------------------------------------------------------------------------

Option Explicit

Private DDex As Cls_DDEx

Private MapOffsetX As Long
Private MapOffsetY As Long

Private ownTilePixelWidth As Integer
Private ownTilePixelHeight As Integer

Private SelectedMap As Integer

Private VerNumeros As Byte
Private MapType As Byte

Private MapFont As tFuente
Private MapSelFont As tFuente

Private MapWidth As Byte
Private MapHeight As Byte

Private WithEvents MapWindow As pictureBox
Attribute MapWindow.VB_VarHelpID = -1

Public Property Get GetSelectedMap() As Integer
    GetSelectedMap = SelectedMap
End Property

Public Property Get GetMapType() As Byte
    GetMapType = MapType
End Property

Public Property Let SetMapType(ByVal TIPO As Byte)
    MapType = TIPO
    Call RenderMap
End Property

Public Property Get GetVerNumeros() As Byte
    GetVerNumeros = VerNumeros
End Property

Public Property Let SetVerNumeros(ByVal Ver As Byte)
    VerNumeros = Ver
    Call RenderMap
End Property

Public Sub DoScroll(ByVal Direccion As Byte)
On Error GoTo ErrHandler
  

    If CanScroll(Direccion) Then
        If Direccion = 1 Then
            MapOffsetY = MapOffsetY - 1
        ElseIf Direccion = 2 Then
            MapOffsetX = MapOffsetX + 1
        ElseIf Direccion = 3 Then
            MapOffsetY = MapOffsetY + 1
        ElseIf Direccion = 4 Then
            MapOffsetX = MapOffsetX - 1
        End If

        Call RenderMap
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoScroll de clsGraphicalMap.cls")
End Sub

Private Function CanScroll(ByVal Direccion As Byte)
On Error GoTo ErrHandler
  

    If Direccion = 1 Then
        CanScroll = MapOffsetY > 0
    ElseIf Direccion = 2 Then
        CanScroll = MapOffsetX < MapWidth - 9
    ElseIf Direccion = 3 Then
        CanScroll = MapOffsetY < MapHeight - 9
    ElseIf Direccion = 4 Then
        CanScroll = MapOffsetX > 0
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanScroll de clsGraphicalMap.cls")
End Function

Private Function ClickMap(ByVal x As Long, ByVal y As Long) As Long
On Error GoTo ErrHandler
  

    Dim temp As Long
    Dim temp_x As Long
    Dim temp_y As Long
    
    temp_x = x \ ownTilePixelWidth + 1
    temp_y = y \ ownTilePixelHeight + 1
    
    If temp_x > 9 Or temp_y > 9 Or temp_x < 1 Or temp_y < 1 Then Exit Function

    ClickMap = GraphicMap(temp_x + MapOffsetX, temp_y + MapOffsetY)
    
    If ClickMap > 0 Then
        Call ShowIntMapInfo(ClickMap)
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ClickMap de clsGraphicalMap.cls")
End Function

Public Sub RenderMap()
On Error GoTo ErrHandler
  
    Dim x As Long
    Dim y As Long
    Dim TempRect As RECT
    Dim destRect As RECT
    Dim SrcRect As RECT
    Dim AtqRect As RECT
    
    DDex.LimpiarPantalla
    
    With destRect
        .Bottom = .Top + ownTilePixelHeight
        .Right = .Left + ownTilePixelWidth
    End With
    
    With TempRect
        .Bottom = MapWindow.ScaleHeight
        .Right = MapWindow.ScaleWidth
    End With

    For x = 1 To 9
        For y = 1 To 9
            If GraphicMap(x + MapOffsetX, y + MapOffsetY) > 0 Then
                With SrcRect
                    .Left = GrhData(IntMapInfo(GraphicMap(x + MapOffsetX, y + MapOffsetY)).Grh).sX
                    .Top = GrhData(IntMapInfo(GraphicMap(x + MapOffsetX, y + MapOffsetY)).Grh).sY
                    .Right = .Left + ownTilePixelWidth
                    .Bottom = .Top + ownTilePixelHeight
                End With
                With AtqRect
                    .Right = .Left + 32
                    .Bottom = .Top + 32
                End With
                DDex.DBGrafico GrhData(IntMapInfo(GraphicMap(x + MapOffsetX, y + MapOffsetY)).Grh).fileNum, (x - 1) * ownTilePixelWidth, (y - 1) * ownTilePixelHeight, SrcRect
                With AtqRect
                    .Left = 96
                    .Top = 0
                    .Right = .Left + 32
                    .Bottom = .Top + 32
                End With
                If GraphicMap(x + MapOffsetX, y + MapOffsetY) = UserMap Then
                    With SrcRect
                        .Left = GrhData(4).sX
                        .Top = GrhData(4).sY
                        .Right = .Left + 32
                        .Bottom = .Top + 32
                    End With
                    DDex.DBGrafico GrhData(4).fileNum, (x - 1) * ownTilePixelWidth + 16, (y - 1) * ownTilePixelHeight + 16, SrcRect
                End If
                If VerNumeros Then
                    If GraphicMap(x + MapOffsetX, y + MapOffsetY) <> SelectedMap Then
                        DDex.DBTexto GraphicMap(x + MapOffsetX, y + MapOffsetY), (x - 1) * ownTilePixelWidth + 20, (y - 1) * ownTilePixelHeight + 20, DDEXRGBA(255, 255, 125, 0), MapFont
                    Else
                        DDex.DBTexto GraphicMap(x + MapOffsetX, y + MapOffsetY), (x - 1) * ownTilePixelWidth + 20, (y - 1) * ownTilePixelHeight + 20, DDEXRGBA(255, 255, 255, 255), MapSelFont
                    End If
                End If
            End If
        Next y
    Next x

    DDex.MostrarPantalla
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RenderMap de clsGraphicalMap.cls")
End Sub


Friend Sub Initialize(ByRef ddexConfig As DDEXCFG, ByRef MapPic As pictureBox, ByVal MyWidth As Byte, ByVal MyHeight As Byte, _
                            Optional ByVal FontSize As Integer = 7, Optional ByVal TileWidth As Integer = 64, _
                            Optional ByVal TileHeight As Integer = 64)
On Error GoTo ErrHandler
  

    Set MapWindow = MapPic
    Set DDex = New Cls_DDEx
    
    Call DDex.InitFromPlugin(GameConfig.Graphics.ddexSelectedPlugin, MapPic.hwnd, "Graficos", ddexConfig)
    
    DDex.SetGetBytes AddressOf DDEXProxyGetBytes
    
    'Make sure auto-redraw is set to true
    MapWindow.AutoRedraw = True
    
    'Set apropiate scale (pixel)
    MapWindow.ScaleMode = 3

    'Gives the width and height of the map for scrolling purposes.
    MapWidth = MyWidth
    MapHeight = MyHeight
    
    ownTilePixelHeight = TileHeight
    ownTilePixelWidth = TileWidth
    
    MapOffsetX = 0
    MapOffsetY = 0
    
    MapFont = ModDDEX.CreateFontInDDEX(DDex, "Verdana", 7, True, False, 255, 125, 0, 255)
    MapSelFont = ModDDEX.CreateFontInDDEX(DDex, "Verdana", 7, True, False, 255, 255, 255, 255)
    
    Call CenterMap
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Initialize de clsGraphicalMap.cls")
End Sub

Private Sub CenterMap()
On Error GoTo ErrHandler
  
    
    Dim x As Byte
    Dim y As Byte
    
    For x = 1 To MapWidth
        For y = 1 To MapHeight
            If GraphicMap(x, y) = UserMap Then
                If x > 5 Then
                    If x < MapWidth - 5 Then
                        MapOffsetX = x - 5
                    Else
                        MapOffsetX = MapWidth - 9
                    End If
                End If
                If y > 5 Then
                    If y < MapHeight - 5 Then
                        MapOffsetY = y - 5
                    Else
                        MapOffsetY = MapHeight - 9
                    End If
                End If
                Exit For
            End If
        Next y
    Next x
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CenterMap de clsGraphicalMap.cls")
End Sub

Private Sub MapWindow_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    Dim temp_x As Long
    Dim temp_y As Long

On Error GoTo ErrHandler
  
    If x < 0 Or y < 0 Or x > MapWindow.Width Or y > MapWindow.Height Then
        Exit Sub
    End If

    SelectedMap = ClickMap(x, y)

    Call RenderMap
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MapWindow_MouseUp de clsGraphicalMap.cls")
End Sub


