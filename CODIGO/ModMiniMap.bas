Attribute VB_Name = "ModMiniMap"
Public Sub GenerarMiniMapa()
On Error GoTo ErrHandler
  
    Dim X As Integer
    Dim Y As Integer
    Dim Grh As Integer
    Dim DR As RECT
    Dim SR As RECT
    Dim fPixelSize As Single
    
    fPixelSize = 32 / (16 / fMiniMapMod)
    
    Dim rcEmpty As RECT
    Call SupBMiniMap.BltColorFill(rcEmpty, vbBlack)
   
    For Y = 1 To 100
        For X = 1 To 100
            Grh = MapData(X, Y).Graphic(1).GrhIndex
            
            If Grh > 0 Then
                Grh = GrhData(Grh).Frames(1)
                
                With GrhData(Grh)
                    SR.Left = .sX
                    SR.Top = .sY
                    SR.Right = SR.Left + .pixelWidth
                    SR.Bottom = SR.Top + .pixelHeight
                   
                    DR.Left = (X - 1) * fPixelSize
                    DR.Top = (Y - 1) * fPixelSize
                    DR.Right = DR.Left + fPixelSize
                    DR.Bottom = DR.Top + fPixelSize
                    
                    Call SupBMiniMap.Blt(DR, SurfaceDB.Surface(.fileNum), SR, DDBLT_DONOTWAIT)
                End With
            End If
            
            Grh = MapData(X, Y).Graphic(2).GrhIndex
            
            If Grh > 0 Then
                Grh = GrhData(Grh).Frames(1)
            
                With GrhData(Grh)
                    SR.Left = .sX
                    SR.Top = .sY
                    SR.Right = SR.Left + .pixelWidth
                    SR.Bottom = SR.Top + .pixelHeight
            
                    DR.Left = (X - 1) * (2 * fMiniMapMod) - .pixelWidth / (32 / fMiniMapMod) + (1 * fMiniMapMod)
                    DR.Top = (Y - 1) * (2 * fMiniMapMod) - .pixelHeight / (32 / fMiniMapMod) + (2 * fMiniMapMod)
                    DR.Right = DR.Left + .pixelWidth / (16 / fMiniMapMod)
                    DR.Bottom = DR.Top + .pixelHeight / (16 / fMiniMapMod)
            
                    Call SupBMiniMap.Blt(DR, SurfaceDB.Surface(.fileNum), SR, DDBLT_DONOTWAIT Or DDBLT_KEYSRC)
                End With
            End If
            
            Grh = MapData(X, Y).Graphic(3).GrhIndex
            
            If Grh > 0 Then
                Grh = GrhData(Grh).Frames(1)
            
                With GrhData(Grh)
                    SR.Left = .sX
                    SR.Top = .sY
                    SR.Right = SR.Left + .pixelWidth
                    SR.Bottom = SR.Top + .pixelHeight
            
                    DR.Left = (X - 1) * (2 * fMiniMapMod) - .pixelWidth / (32 / fMiniMapMod) + (1 * fMiniMapMod)
                    DR.Top = (Y - 1) * (2 * fMiniMapMod) - .pixelHeight / (16 / fMiniMapMod) + (2 * fMiniMapMod)
                    DR.Right = DR.Left + .pixelWidth / (16 / fMiniMapMod)
                    DR.Bottom = DR.Top + .pixelHeight / (16 / fMiniMapMod)
            
                    Call SupBMiniMap.Blt(DR, SurfaceDB.Surface(.fileNum), SR, DDBLT_DONOTWAIT Or DDBLT_KEYSRC)
                End With
            End If
        Next X
    Next Y
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub GenerarMiniMapa de ModMiniMap.bas")
End Sub

Public Sub MiniMapDrawPoint(ByVal X As Byte, ByVal Y As Byte, ByVal r As Byte, ByVal g As Byte, ByVal b As Byte)
On Error GoTo ErrHandler
  
    Dim DR As RECT
       
    DR.Left = X * (2 * fMiniMapMod) - (2 * fMiniMapMod)
    DR.Top = Y * (2 * fMiniMapMod) - (2 * fMiniMapMod)
    DR.Right = DR.Left + (2 * fMiniMapMod)
    DR.Bottom = DR.Top + (2 * fMiniMapMod)
    
    Call SupMiniMap.BltColorFill(DR, RGB(b, g, r))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub MiniMapDrawPoint de ModMiniMap.bas")
End Sub

Public Sub MiniMapUpdateSizeModifier()
'***************************************************
'Author: D'Artagnan
'Date: 17/09/2014
'Last Modification: 17/09/2014
'Update the minimap size modifier.
'***************************************************
    ' Redraw with the new size.
On Error GoTo ErrHandler
  
    If miniMapOpened Then
        fMiniMapMod = frmMiniMap.ScaleWidth / 200
        
        Call GenerarMiniMapa
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub MiniMapUpdateSizeModifier de ModMiniMap.bas")
End Sub

Public Sub RenderMiniMap()
On Error GoTo ErrHandler
  
    Dim DR As RECT
    Dim SR As RECT
    
    SR.Left = 0
    SR.Top = 0
    SR.Bottom = 200 * fMiniMapMod
    SR.Right = 200 * fMiniMapMod
    
    DR.Left = 0
    DR.Top = 0
    DR.Bottom = 200 * fMiniMapMod
    DR.Right = 200 * fMiniMapMod
    
    Call SupMiniMap.BltToDC(frmMiniMap.hdc, SR, DR)
    frmMiniMap.Refresh
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub RenderMiniMap de ModMiniMap.bas")
End Sub

Public Sub ResetMiniMap()
On Error GoTo ErrHandler
  
    Dim DR As RECT
    
    DR.Left = 0
    DR.Top = 0
    DR.Bottom = 200 * fMiniMapMod
    DR.Right = 200 * fMiniMapMod
        
    Call SupMiniMap.BltFast(0, 0, SupBMiniMap, DR, DDBLTFAST_WAIT)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub ResetMiniMap de ModMiniMap.bas")
End Sub
