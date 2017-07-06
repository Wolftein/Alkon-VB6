VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_AuraManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Enum AuraType
    Fixed
    Char
    Tiled
End Enum

Private Type tAura
    grh As grh
    x As Integer
    y As Integer
    CharIndex As Integer
    isValid As Boolean
    type As AuraType
    auraColor As tDDEXRGBA
    LightSize As Integer
    lightColor As tDDEXRGBA
End Type

Private maxLogicaAura As Integer

Private Const BodyOffsetX As Integer = 0
Private Const BodyOffsetY As Integer = 32
Private Const maxAuras As Integer = 100
Private auras(maxAuras) As tAura



Private Sub Class_Initialize()
    Dim I As Integer
    For I = 0 To maxAuras
        auras(I).isValid = False
    Next
End Sub

Public Sub Render(ByVal screenTileX As Integer, ByVal screenTileY As Integer, ByVal PixelOffsetX As Integer, ByVal PixelOffsetY As Integer)
    
    Dim I As Integer
    Static mm As Integer
    Dim diffX As Integer
    Dim diffY As Integer
    Dim x As Integer
    Dim y As Integer
    Dim charPos As Position
    Dim drawed As Boolean
    For I = 0 To maxLogicaAura
        drawed = False
        With auras(I)
            If .isValid Then
                Select Case .type
                    Case Fixed
                    
                    Case Tiled
                        If .x >= screenTileX - 2 And .y >= screenTileY - 2 Then
                            diffX = .x - screenTileX
                            diffY = .y - screenTileY
                            x = (diffX * Mod_TileEngine.TilePixelWidth) + PixelOffsetX
                            y = (diffY * Mod_TileEngine.TilePixelHeight) + PixelOffsetY
                            Mod_TileEngine.DrawGrh .grh, x, y, 1, True, .auraColor
                            drawed = True
                        End If
                    Case Char
                        charPos = charlist(.CharIndex).Pos
                        If charPos.x >= screenTileX - 2 And charPos.y >= screenTileY - 2 Then
                            diffX = charPos.x - screenTileX
                            diffY = charPos.y - screenTileY
                            
                            x = (diffX * Mod_TileEngine.TilePixelWidth) + PixelOffsetX + BodyOffsetX
                            y = (diffY * Mod_TileEngine.TilePixelHeight) + PixelOffsetY + BodyOffsetY
                            
                            x = x + charlist(.CharIndex).MoveOffsetX + ScrollPixelsPerFrameX * Sgn(charlist(.CharIndex).scrollDirectionX) * timerTicksPerFrame
                            y = y + charlist(.CharIndex).MoveOffsetY + ScrollPixelsPerFrameY * Sgn(charlist(.CharIndex).scrollDirectionY) * timerTicksPerFrame
                            
                            Mod_TileEngine.DrawGrh .grh, x, y, 1, True, .auraColor
                            drawed = True
                        End If
                End Select
                
                If .LightSize > 0 And drawed Then
                    Dim auraRectLight As RECT
                    Dim ld As DDEXLIGHTDRAW
                    x = x + 16
                    auraRectLight.Left = x - .LightSize
                    auraRectLight.Top = y - .LightSize
                    auraRectLight.Right = x + .LightSize
                    auraRectLight.Bottom = y + .LightSize
                    
                    ld.image = 35554
                    ld.color = .lightColor
                    ld.r = auraRectLight
                    ld.type = 0
                    MainDDEX.AddLight ld
                End If
                
            End If
        End With
    Next
End Sub
Public Sub Destroy(ByVal auraIndex As Integer)
    auras(auraIndex).isValid = False
End Sub
Friend Function CreateForTile(ByVal grhIndex As Integer, ByVal x As Integer, ByVal y As Integer, auraColor As tDDEXRGBA) As Integer
    Dim freeAura As Integer
    freeAura = GetFree()
    If freeAura = -1 Then
        CreateForTile = -1
        Exit Function
    End If
    
    With auras(freeAura)
        .x = x
        .y = y
        .auraColor = auraColor
        .type = Tiled
        .isValid = True
        .LightSize = 0
        Call InitGrh(.grh, grhIndex)
    End With
    CreateForTile = freeAura
End Function
Friend Function CreateForTileWithLight(ByVal grhIndex As Integer, ByVal x As Integer, ByVal y As Integer, auraColor As tDDEXRGBA, ByVal LightSize As Integer, lightColor As tDDEXRGBA) As Integer
    Dim aura As Integer
    
    aura = CreateForTile(grhIndex, x, y, auraColor)
    
    If aura = -1 Then
        CreateForTileWithLight = -1
        Exit Function
    End If
    With auras(aura)
        .LightSize = LightSize
        .lightColor = lightColor
    End With
    CreateForTileWithLight = aura
End Function

Friend Function CreateForChar(ByVal grhIndex As Integer, ByVal CharIndex As Integer, auraColor As tDDEXRGBA) As Integer
    Dim freeAura As Integer
    freeAura = GetFree()
    If freeAura = -1 Then
        CreateForChar = -1
        Exit Function
    End If
    
    With auras(freeAura)
        .CharIndex = CharIndex
        .type = Char
        .isValid = True
        .LightSize = 0
        .auraColor = auraColor
        Call InitGrh(.grh, grhIndex)
    End With
    CreateForChar = freeAura
End Function
Friend Function CreateForCharWithLight(ByVal grhIndex As Integer, ByVal CharIndex As Integer, auraColor As tDDEXRGBA, ByVal LightSize As Integer, lightColor As tDDEXRGBA) As Integer
    Dim aura As Integer
    
    aura = CreateForChar(grhIndex, CharIndex, auraColor)
    
    If aura = -1 Then
        CreateForCharWithLight = -1
        Exit Function
    End If
    With auras(aura)
        .LightSize = LightSize
        .lightColor = lightColor
    End With
    CreateForCharWithLight = aura
End Function
Private Function GetFree() As Integer
    Dim I As Integer
    Dim freeAura As Integer
    freeAura = -1
    For I = 0 To maxAuras
        If auras(I).isValid = False Then
            If freeAura = -1 Then
                freeAura = I
                maxLogicaAura = I
            End If
        Else
            maxLogicaAura = I
        End If
    Next
    
    GetFree = freeAura
End Function
