Attribute VB_Name = "Mod_TCP"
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

Public Enum eOrigenSkills
    ieAsignacion = 1
    ieEstadisticas = 2
End Enum

Public OrigenSkills As eOrigenSkills


Sub Login()
On Error GoTo ErrHandler
  


    If EstadoLogin = E_MODO.Normal Then
        Call WriteLoginExistingChar
        
#If Account <> 1 Then
    ElseIf EstadoLogin = E_MODO.CrearNuevoPj Then
        Call WriteLoginNewChar
#Else
    ElseIf EstadoLogin = E_MODO.CrearNuevoPj Then
        Call WriteAccountCreateChar
    ElseIf EstadoLogin = E_MODO.AccountCreate Then
        Call WriteAccountCreate
    ElseIf EstadoLogin = E_MODO.AccountLogin Then
        Call WriteAccountLogin
    ElseIf EstadoLogin = E_MODO.AccountLoginChar Then
        Call WriteAccountLoginChar
        If GuardandoPaquetes Then
            Call WriteRequestPacketSaving
        End If
    ElseIf EstadoLogin = E_MODO.AccountDeleteChar Then
        Call WriteAccountDeleteChar
    ElseIf EstadoLogin = E_MODO.AccountRecover Then
        Call WriteAccountRecover
#End If
    End If

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Login de TCP.bas")
End Sub
