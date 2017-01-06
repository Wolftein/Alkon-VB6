Attribute VB_Name = "modMusicHook"
'Argentum Online 0.11.6
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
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
'
'modMusicHook.bas
'Author: D'Artagnan

Option Explicit

Private Declare Function CallWindowProc Lib "User32" Alias "CallWindowProcA" ( _
    ByVal lpPrevWndFunc As Long, _
    ByVal hwnd As Long, _
    ByVal msg As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

Private Declare Function SetWindowLong Lib "User32" Alias "SetWindowLongA" ( _
    ByVal hwnd As Long, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long

Private Const GWL_WNDPROC = -4
Private Const WM_ACTIVATEAPP = &H1C

Private lpPrevWndProc As Long
Private MusicVolume As Long

Public Sub SetMusicHook()
'***************************************************
'Author: D'Artagnan
'Last Modification: 31/03/2012
'Set music hook
'***************************************************
    'lpPrevWndProc = SetWindowLong(frmMain.hwnd, GWL_WNDPROC, AddressOf WindowProc)
End Sub

Public Sub DelMusicHook()
'***************************************************
'Author: D'Artagnan
'Last Modification: 31/03/2012
'Remove music hook
'***************************************************
On Error GoTo ErrHandler
  
    Call SetWindowLong(frmMain.hwnd, GWL_WNDPROC, lpPrevWndProc)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DelMusicHook de modMusicHook.bas")
End Sub

Private Function WindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
'***************************************************
'Author: D'Artagnan
'Last Modification: 31/03/2012
'Detect when app loose focus and stop music
'***************************************************
On Error GoTo ErrHandler
  

    If uMsg = WM_ACTIVATEAPP Then
        If wParam = 0 Then ' Loose focus
            MusicVolume = Audio.MusicVolume
            Audio.MusicVolume = 0
        ElseIf wParam = 1 Then ' Get focus
            Audio.MusicVolume = MusicVolume
        End If
    End If

    WindowProc = CallWindowProc(lpPrevWndProc, hwnd, uMsg, wParam, lParam)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function WindowProc de modMusicHook.bas")
End Function
