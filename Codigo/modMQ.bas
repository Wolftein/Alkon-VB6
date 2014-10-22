Attribute VB_Name = "modMQ"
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
Option Explicit


'***************************************************
'Author: Sergio Alejandro Masolini (Nightw)
'Last Modification: -
'Handles all the messages from RabbitMQ.
'***************************************************
Public Sub HandleMQMessage(ByRef message As String, ByVal socketIndex As Integer)
    Dim msgSpltd() As String
    msgSpltd = Split(message, "@")
    Select Case msgSpltd(0)
        Case "KU" ' Kick a char
            Call HandleKick(CInt(msgSpltd(1)))
        Case "CH" ' Change Head
            Call HandleChangeHead(msgSpltd(1), msgSpltd(2))
        Case "CG" ' Change Gender
            Call HandleChangeGender(msgSpltd(1), msgSpltd(2))
        Case "CS" ' Closes the socket connection by request
            Call CloseConnection(socketIndex)
    End Select
End Sub

Private Sub CloseConnection(ByVal socketIndex As Integer)
'***************************************************
'Author: Sergio Alejandro Masolini (Nightw)
'Last Modification: -
'***************************************************
    frmMain.sckMQReceiver(socketIndex).Close
End Sub

Private Sub HandleKick(ByVal charId As Integer)
'***************************************************
'Author: Sergio Alejandro Masolini (Nightw)
'Last Modification: -
'If user is invisible, it automatically becomes
'visible before doing the countdown to exit
'***************************************************
    Dim tUser As Integer
    Dim i As Integer
    Dim UserIndex As Integer
    Dim userOnline As Boolean
    userOnline = False
    For i = 1 To UBound(UserList)
        If UserList(i).ID = charId Then
            UserIndex = i
            userOnline = True
            Exit For
        End If
    Next i
    
    If UserIndex = 0 Then
        Exit Sub
    End If
    
    With UserList(UserIndex)
        
        Call WriteConsoleMsg(UserIndex, "Estás siendo expulsado por una solicitud desde la web.", FontTypeNames.FONTTYPE_WARNING)
        
        If .flags.Paralizado <> 1 Then
            ' Do shit here.
        End If

        tUser = getTradingUser(UserIndex)

        'exit secure commerce
        If tUser > 0 Then
            If UserList(tUser).flags.UserLogged Then
                If getTradingUser(tUser) = UserIndex Then
                    Call WriteConsoleMsg(tUser, "Comercio cancelado por el otro usuario.", FontTypeNames.FONTTYPE_TALK)
                    Call FinComerciarUsu(tUser)
                End If
            End If
        
            Call FinComerciarUsu(UserIndex)
        End If
        
        ' Remove token once used.
        Call SessionRemove(.nSessionID)
        
        .bForceCloseAccount = True
        .bShowAccountForm = False
        
        Call Cerrar_Usuario(UserIndex)
    End With
End Sub

Private Sub HandleChangeHead(ByRef charId As String, ByRef headNum As String)
'***************************************************
'Author: Lucas Ezequiel Figelj (Luke)
'Last Modification: -
'Changes user head from Web Request
'***************************************************
    Dim userID As String
    Dim head As String
    Dim UserIndex As Integer
    Dim userOnline As Boolean
    Dim i As Integer
    
    userOnline = False
    
    For i = 1 To UBound(UserList)
        If UserList(i).ID = charId Then
            UserIndex = i
            userOnline = True
            Exit For
        End If
    Next i
    
    userID = charId
    head = headNum
    
    If userOnline = True Then
        With UserList(UserIndex)
            .OrigChar.head = head

            Call WriteConsoleMsg(UserIndex, "La apariencia de tu personaje fue modificada desde la web. Reloguea para ver el cambio.", FontTypeNames.FONTTYPE_WARNING)
            Call ChangeUserChar(UserIndex, .Char.body, .OrigChar.head, .Char.heading, NingunArma, NingunEscudo, NingunCasco)
        End With
    End If
    Call UpdateCharData("USER_INFO", "HEAD", userID, head)

End Sub

Private Sub HandleChangeGender(ByRef charId As String, ByRef genderNum As String)
'***************************************************
'Author: Lucas Ezequiel Figelj (Luke)
'Last Modification: -
'Changes user gender from Web Request
'***************************************************
    Dim userID As String
    Dim gender As String
    Dim UserIndex As Integer
    Dim userOnline As Boolean
    Dim i As Integer
    Dim defaultHead As String
    Dim defaultBody As String
    
    defaultBody = "1"
    defaultHead = "70"
    userOnline = False
    
    For i = 1 To UBound(UserList)
        If UserList(i).ID = charId Then
            UserIndex = i
            userOnline = True
            Exit For
        End If
    Next i
    
    userID = charId
    gender = genderNum
    
    If userOnline = True Then
    
        With UserList(UserIndex)
    
            Call WriteConsoleMsg(UserIndex, "La apariencia de tu personaje fue modificada desde la web. Reloguea para ver el cambio.", FontTypeNames.FONTTYPE_WARNING)
        
        End With
    
    End If
    
    Call UpdateCharData("USER_INFO", "GENDER", userID, gender)
    Call UpdateCharData("USER_INFO", "HEAD", userID, defaultHead)
    Call UpdateCharData("USER_INFO", "BODY", userID, defaultBody)
    

End Sub
