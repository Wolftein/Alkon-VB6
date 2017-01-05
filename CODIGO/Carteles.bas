Attribute VB_Name = "Carteles"
'Argentum Online 0.11.6
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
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
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Option Explicit

Const XPosCartel = 100
Const YPosCartel = 100
Const MAXLONG = 40

'Carteles
Public Cartel As Boolean
Public Leyenda As String
Public LeyendaFormateada() As String
Public textura As Integer


Sub InitCartel(Ley As String, Grh As Integer)
On Error GoTo ErrHandler
  
If Not Cartel Then
    Leyenda = Ley
    textura = Grh
    Cartel = True
    ReDim LeyendaFormateada(0 To (Len(Ley) \ (MAXLONG \ 2)))
                
    Dim i As Integer, k As Integer, anti As Integer
    anti = 1
    k = 0
    i = 0
    Call DarFormato(Leyenda, i, k, anti)
    i = 0
    Do While LeyendaFormateada(i) <> "" And i < UBound(LeyendaFormateada)
        
       i = i + 1
    Loop
    ReDim Preserve LeyendaFormateada(0 To i)
Else
    Exit Sub
End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub InitCartel de Carteles.bas")
End Sub


Private Function DarFormato(s As String, i As Integer, k As Integer, anti As Integer)
On Error GoTo ErrHandler
  
If anti + i <= Len(s) + 1 Then
    If ((i >= MAXLONG) And mid$(s, anti + i, 1) = " ") Or (anti + i = Len(s)) Then
        LeyendaFormateada(k) = mid(s, anti, i + 1)
        k = k + 1
        anti = anti + i + 1
        i = 0
    Else
        i = i + 1
    End If
    Call DarFormato(s, i, k, anti)
End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function DarFormato de Carteles.bas")
End Function

Private Function XOffSetFromTexture(ID As Integer) As Integer
On Error GoTo ErrHandler
  
    If ID = 4987 Then
        XOffSetFromTexture = 20
    End If
    If ID = 514 Then
        XOffSetFromTexture = 30
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function XOffSetFromTexture de Carteles.bas")
End Function

Private Function YOffSetFromTexture(ID As Integer) As Integer
On Error GoTo ErrHandler
  
    If ID = 4987 Then
        YOffSetFromTexture = 20
    End If
    If ID = 514 Then
        YOffSetFromTexture = 66
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function YOffSetFromTexture de Carteles.bas")
End Function

Sub DibujarCartel()
On Error GoTo ErrHandler
  
If Not Cartel Then Exit Sub
Dim X As Integer, Y As Integer
X = XPosCartel + XOffSetFromTexture(textura)
Y = YPosCartel + YOffSetFromTexture(textura)
Call DDrawTransGrhIndextoSurface(textura, XPosCartel, YPosCartel, 0)
Dim j As Integer, desp As Integer

For j = 0 To UBound(LeyendaFormateada)
    RenderText X, Y + desp, LeyendaFormateada(j), Color_to_RGBA(vbWhite), FuentesJuego.FuenteBase
    desp = desp + (frmMain.font.size) + 5
Next
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub DibujarCartel de Carteles.bas")
End Sub

