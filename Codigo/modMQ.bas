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

Public MQReceivedDataBuffer As New clsByteQueue
Public StateServerReceivedDataBuffer As New clsByteQueue

Public Enum eStateServerRequestCodes
    ADD_CAMPFIRE = 0
    DOT_ADD = 1
    DOT_REMOVE = 2
    Resource = 3
End Enum

Public Enum eStateServerResponseCodes
    REMOVE_CAMPFIRE = 0
    DOT_TICK = 1
    KICK_CHAR = 2
    CHANGE_HEAD = 3
    CHANGE_GENDER = 4
    RESOURCE_RESPAWN = 5
End Enum



'***************************************************
'Author: Sergio Alejandro Masolini (Nightw)
'Last Modification: -
'Handles all the messages from RabbitMQ.
'***************************************************
Public Function HandleStateServerMessage(ByRef Buffer As clsByteQueue) As Boolean
On Error GoTo ErrHandler

    Select Case Buffer.PeekByte
        Case eStateServerResponseCodes.REMOVE_CAMPFIRE ' Remove Campfire
            If Buffer.length < 5 Then
                Exit Function
            End If
                
            Call Buffer.ReadByte
            
            Call RemoveCampfire(Buffer.ReadInteger(), Buffer.ReadByte(), Buffer.ReadByte())
       Case eStateServerResponseCodes.DOT_TICK  ' Damage over time tick
            If Buffer.length < 9 Then
                Exit Function
            End If
       
            Call Buffer.ReadByte
            
            Call DamageOverTimeTick(Buffer.ReadByte, Buffer.ReadLong(), Buffer.ReadLong(), Buffer.ReadByte, Buffer.ReadLong(), Buffer.ReadLong(), Buffer.ReadInteger(), Buffer.ReadBoolean())
        Case eStateServerResponseCodes.RESOURCE_RESPAWN 'Resource respawn
            Call Buffer.ReadByte

            Call ResourceRespawn(Buffer.ReadInteger(), Buffer.ReadByte(), Buffer.ReadByte(), Buffer.ReadInteger())
    End Select
    
    HandleStateServerMessage = Buffer.length <> 0
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en HandleStateServerMessage. " & Err.Number & " - " & Err.Description)
End Function

Public Function HandleMQReceiverMessage(ByRef Buffer As clsByteQueue) As Boolean


    Select Case Buffer.PeekByte
        Case eStateServerResponseCodes.KICK_CHAR ' Kick character from the game
            Call Buffer.ReadByte
            
            ' TODO: Place the logic here
            'Call HandleKick(CInt(msgSpltd(1)))
       Case eStateServerResponseCodes.CHANGE_HEAD  ' Change character Head
            
            Call Buffer.ReadByte
            
            ' TODO: Place the logic here
            'Call HandleChangeHead(msgSpltd(1), msgSpltd(2))
        Case eStateServerResponseCodes.CHANGE_GENDER 'Change Character Gender
            Call Buffer.ReadByte
            
            ' TODO: Place the logic here
            'Call HandleChangeGender(msgSpltd(1), msgSpltd(2))
    End Select
    
    HandleMQReceiverMessage = Buffer.length <> 0
    
        'Case "KU" ' Kick a char
        
        'Case "CH" ' Change Head
        
        'Case "CG" ' Change Gender

        'Case "CS" ' Closes the socket connection by request
        '    Call CloseConnection(socketIndex)

End Function


Private Sub CloseConnection(ByVal SocketIndex As Integer)
'***************************************************
'Author: Sergio Alejandro Masolini (Nightw)
'Last Modification: -
'***************************************************
On Error GoTo ErrHandler
  
    frmMain.sckMQReceiver(SocketIndex).Close
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CloseConnection de modMQ.bas")
End Sub

Private Sub HandleKick(ByVal CharId As Long)
'***************************************************
'Author: Sergio Alejandro Masolini (Nightw)
'Last Modification: -
'If user is invisible, it automatically becomes
'visible before doing the countdown to exit
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Integer
    Dim UserIndex As Integer
    Dim userOnline As Boolean
    userOnline = False
    For I = 1 To UBound(UserList)
        If UserList(I).ID = CharId Then
            UserIndex = I
            userOnline = True
            Exit For
        End If
    Next I
    
    If UserIndex = 0 Then
        Exit Sub
    End If
    
    With UserList(UserIndex)
        
        Call WriteConsoleMsg(UserIndex, "Estás siendo expulsado por una solicitud desde la web.", FontTypeNames.FONTTYPE_WARNING)
        
        If .flags.Paralizado <> 1 Then
            ' Do shit here.
        End If

        Call ExitSecureCommerce(UserIndex)
        
        ' Remove token once used.
        ' I think this shouldn't be used because there's no session active
        ' for the user when he's online. The session is generated after he logs out.
        ' Kicking the user from the website should be also kicking him out from the account
        'Call SessionRemove(.nSessionId)
        
        .bForceCloseAccount = True
        .bShowAccountForm = False
        
        Call Cerrar_Usuario(UserIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleKick de modMQ.bas")
End Sub

Private Sub HandleChangeHead(ByRef CharId As String, ByRef headNum As String)
'***************************************************
'Author: Lucas Ezequiel Figelj (Luke)
'Last Modification: -
'Changes user head from Web Request
'***************************************************
On Error GoTo ErrHandler
  
    Dim UserID As String
    Dim head As String
    Dim UserIndex As Integer
    Dim userOnline As Boolean
    Dim I As Integer
    
    userOnline = False
    
    For I = 1 To UBound(UserList)
        If UserList(I).ID = CharId Then
            UserIndex = I
            userOnline = True
            Exit For
        End If
    Next I
    
    UserID = CharId
    head = headNum
    
    If userOnline = True Then
        With UserList(UserIndex)
            .OrigChar.head = head

            Call WriteConsoleMsg(UserIndex, "La apariencia de tu personaje fue modificada desde la web. Reloguea para ver el cambio.", FontTypeNames.FONTTYPE_WARNING)
            Call ChangeUserChar(UserIndex, .Char.body, .OrigChar.head, .Char.heading, ConstantesGRH.NingunArma, ConstantesGRH.NingunEscudo, ConstantesGRH.NingunCasco)
        End With
    End If
    Call UpdateCharData("USER_INFO", "HEAD", UserID, head)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeHead de modMQ.bas")
End Sub

Private Sub HandleChangeGender(ByRef CharId As String, ByRef genderNum As String)
'***************************************************
'Author: Lucas Ezequiel Figelj (Luke)
'Last Modification: -
'Changes user gender from Web Request
'***************************************************
On Error GoTo ErrHandler
  
    Dim UserID As String
    Dim gender As String
    Dim UserIndex As Integer
    Dim userOnline As Boolean
    Dim I As Integer
    Dim defaultHead As String
    Dim defaultBody As String
    
    defaultBody = "1"
    defaultHead = "70"
    userOnline = False
    
    For I = 1 To UBound(UserList)
        If UserList(I).ID = CharId Then
            UserIndex = I
            userOnline = True
            Exit For
        End If
    Next I
    
    UserID = CharId
    gender = genderNum
    
    If userOnline = True Then
    
        With UserList(UserIndex)
    
            Call WriteConsoleMsg(UserIndex, "La apariencia de tu personaje fue modificada desde la web. Reloguea para ver el cambio.", FontTypeNames.FONTTYPE_WARNING)
        
        End With
    
    End If
    
    Call UpdateCharData("USER_INFO", "GENDER", UserID, gender)
    Call UpdateCharData("USER_INFO", "HEAD", UserID, defaultHead)
    Call UpdateCharData("USER_INFO", "BODY", UserID, defaultBody)
    

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleChangeGender de modMQ.bas")
End Sub
