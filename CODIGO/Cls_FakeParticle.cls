VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls_FakeParticle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private image As Long
Private imageRect As RECT
Private color As tDDEXRGBA
Public x As Single
Public y As Single
Private Rotation As Single
Public ForceX As Single
Public ForceY As Single
Public ForceRotation As Single
Friend Sub ConfigureFull(imageNum As Long, r As RECT, c As tDDEXRGBA, startX As Integer, startY As Integer, fx As Single, fy As Single, fr As Single)
    image = imageNum
    imageRect = r
    color = c
    x = startX
    y = startY
    
    Rotation = 0
    ForceX = fx
    ForceY = fy
    ForceRotation = fr
End Sub

Friend Sub Configure(imageNum As Long, r As RECT, c As tDDEXRGBA, startX As Integer, startY As Integer)
    image = imageNum
    imageRect = r
    color = c
    x = startX
    y = startY
    
    Rotation = 0
    ForceX = -(((Rnd) * 15#) + 3#)
    ForceY = ((Rnd * 12.1) + 1#)
    ForceRotation = (Rnd * 12.1)
End Sub

Public Sub Tick()
        x = x + ForceX
        y = y + ForceY
        Rotation = Rotation + ForceRotation
End Sub
Friend Sub DrawWithOffset(DDex As Cls_DDEx, ByVal xOffset As Integer, ByVal yOffset As Integer)
   DDex.DBEx image, imageRect, x + xOffset, y + yOffset, color, CLng(Rotation)
End Sub
Friend Sub Draw(DDex As Cls_DDEx)
   DDex.DBEx image, imageRect, x, y, color, CLng(Rotation)
End Sub
