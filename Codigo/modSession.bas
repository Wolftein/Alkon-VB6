Attribute VB_Name = "modSession"
'**************************************************************************
'Argentum Online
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
'**************************************************************************

'
' Module author: D'Artagnan (18/06/2014)
'

Option Explicit

Private Const SESSION_LIFE_TIME As Long = 300000  ' 5 minutes
Private Const ACTIVE_SESSIONS_LIMIT As Integer = 1000
Private Const TOKEN_CODE_SIZE As Byte = 6

Private Type Session
    ' General session data.
    sToken As String
    dwTicks As Long
    ClientIP As String
    ClientTempCode As String
    ' Account info.
    nAccountID As Long
    sAccountName As String
    asAccountCharNames(1 To MAX_ACCOUNT_CHARS) As String
    nCharCount As Integer
End Type

Public aActiveSessions(ACTIVE_SESSIONS_LIMIT) As Session

Public Function SessionAppend(ByRef sPreviousToken As String, ByVal nAccountID As Long, _
                              ByRef sAccountName As String, ByRef psToken As String, ByRef sIp As String, ByRef ClientTempCode) As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Create a new session. Return the ID and store
'the generated token in psToken.
'******************************************
    Dim sToken As String
    Dim nSlot As Integer
    Dim nPreviousID As Integer
    Dim emptySession As Session
    
    ' Look for a previous and not used session.
    If sPreviousToken <> vbNullString Then
        nPreviousID = SessionPreviousID(sPreviousToken)
    Else
        nPreviousID = -1
    End If
    
    ' Where to store the new token.
    If nPreviousID = -1 Then
        ' Get a new ID.
        nSlot = SessionGetAvailableSlot
    Else
        ' Use the existing ID.
        nSlot = nPreviousID
    End If
    
    ' No more space.
    If nSlot = -1 Then
        Call LogError("Sessions limit has been reached.")
        SessionAppend = -1
        Exit Function
    End If
    
    ' Create random string.
    'sToken = Chr(nSlot) & SessionGenerateRandomCode
    
    'Now the token looks a little bit more complex. It includes the previous slot used, the IP,
    ' a temporary client code and the random session code
    sToken = nSlot & "-" & sIp & "-" & ClientTempCode & "-" & SessionGenerateRandomCode()

    ' Append it.
    aActiveSessions(nSlot) = emptySession
    With aActiveSessions(nSlot)
        .sToken = sToken
        .dwTicks = GetTickCount()
        .ClientIP = sIp
        .ClientTempCode = ClientTempCode
        .nAccountID = nAccountID
        .sAccountName = sAccountName
        
    End With
    
    psToken = sToken
    SessionAppend = nSlot
End Function

Private Function SessionExpired(ByVal nSessionID As Integer) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return True if the specified session has expired.
'False otherwise.
'******************************************
    SessionExpired = (GetTickCount() - aActiveSessions(nSessionID).dwTicks) > SESSION_LIFE_TIME
End Function

Private Function RandomString(cb As Integer) As String
'******************************************
'Author: Nightw
'Date: 24/01/2016
'Generates a random string of the given length.
'******************************************
    Randomize
    Dim rgch As String
    rgch = "abcdefghijklmnopqrstuvwxyz"
    rgch = rgch & UCase(rgch) & "0123456789"

    Dim i As Long
    For i = 1 To cb
        RandomString = RandomString & mid$(rgch, Int(rnd() * Len(rgch) + 1), 1)
    Next

End Function


Private Function SessionGenerateRandomCode() As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'
'******************************************
    'Dim i As Integer
    
    'For i = 0 To TOKEN_CODE_SIZE - 1
    '    SessionGenerateRandomCode = SessionGenerateRandomCode & Chr(RandomNumber(0, 255))
    'Next i
    
    SessionGenerateRandomCode = RandomString(TOKEN_CODE_SIZE)
    
End Function

Public Function SessionGetAccountCharName(ByVal nSessionID As Integer, ByVal nCharSlot As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated account char name.
'******************************************
    SessionGetAccountCharName = aActiveSessions(nSessionID).asAccountCharNames(nCharSlot)
End Function

Public Function SessionGetAccountName(ByVal nSessionID As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated account name.
'******************************************
    SessionGetAccountName = aActiveSessions(nSessionID).sAccountName
End Function

Private Function SessionGetAvailableSlot() As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'
'******************************************
    Dim i As Integer
    
    SessionGetAvailableSlot = -1
    
    ' Look for an empty slot.
    For i = 0 To ACTIVE_SESSIONS_LIMIT
        If aActiveSessions(i).sToken = vbNullString Then
            SessionGetAvailableSlot = i
            Exit Function
        End If
    Next i
End Function

Private Function SessionGetIDByToken(ByRef sToken As String) As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated session ID.
'******************************************
    'SessionGetIDByToken = Asc(mid(sToken, 1, 2))
    SessionGetIDByToken = Split(sToken, "-")(0)
End Function

Public Function SessionGetToken(ByVal nSessionID As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return the Token associated with the specified ID.
'******************************************
    SessionGetToken = aActiveSessions(nSessionID).sToken
End Function

Public Function SessionIsValidToken(ByRef sToken As String, ByRef pnSessionID As Integer, ByRef sIp As String, ByRef sClientTempCode) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return True if the specified token is valid.
'False othrwise.
'******************************************
    Dim nSessionID As Integer
    
    nSessionID = SessionGetIDByToken(sToken)
        
    ' Must not be expired.
    If Not SessionExpired(nSessionID) Then
        Dim strIpInToken As String
        strIpInToken = Split(sToken, "-")(1)
        
        ' Return if the token stored is the same as the received token, and if the clientIP is the same as the received IP
        SessionIsValidToken = (sToken = aActiveSessions(nSessionID).sToken) And (aActiveSessions(nSessionID).ClientIP = sIp) And (aActiveSessions(nSessionID).ClientTempCode = sClientTempCode) And strIpInToken = sIp

        If SessionIsValidToken Then pnSessionID = nSessionID
    End If
End Function

Private Function SessionPreviousID(ByRef sToken As String) As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return a not-used session ID. Otherwise, the return value is -1.
'******************************************
    Dim i As Integer
    
    SessionPreviousID = -1
    
    For i = 0 To ACTIVE_SESSIONS_LIMIT
        With aActiveSessions(i)
            ' Must be still alive.
            If .sToken <> vbNullString Then
                If .sToken = sToken Then
                    SessionPreviousID = i
                    Exit Function
                End If
            End If
        End With
    Next i
End Function

Public Sub SessionRemove(ByVal nSessionID As Integer, Optional ByVal bExpired As Boolean = False)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the session and free the specified slot.
'******************************************
    Dim emptySession As Session
    Dim sToken As String
    
    sToken = aActiveSessions(nSessionID).sToken
    aActiveSessions(nSessionID) = emptySession
    With aActiveSessions(nSessionID)
        .ClientIP = vbNullString
        .ClientTempCode = vbNullString
        .dwTicks = -1
        .nAccountID = -1
        .nCharCount = 0
        .sAccountName = vbNullString
        .sToken = vbNullString
        'Erase .asAccountCharNames
    End With
    
    ' Keep token.
    If Not bExpired Then
        aActiveSessions(nSessionID).sToken = sToken
    End If
End Sub

Public Sub SessionRemoveAccountCharName(ByVal nSessionID, ByVal nCharSlot As Integer)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the character data at the specified slot.
'Remaining charaters will be reordered to fill the free slot.
'******************************************
    Dim i As Integer
    Dim sTempCharName As String
    
    ' Erase data at specified slot.
    Call SessionSetAccountCharName(nSessionID, nCharSlot, vbNullString)
    
    ' Reorder array if necessary.
    If nCharSlot < aActiveSessions(nSessionID).nCharCount Then
        For i = nCharSlot + 1 To aActiveSessions(nSessionID).nCharCount
            ' Get character data at the current slot.
            sTempCharName = SessionGetAccountCharName(nSessionID, i)
            
            If sTempCharName <> vbNullString Then
                ' Store it in the previous slot.
                Call SessionSetAccountCharName(nSessionID, i - 1, sTempCharName)
                ' Delete remaining slot.
                Call SessionSetAccountCharName(nSessionID, i, vbNullString)
            End If
        Next i
    End If
    
    aActiveSessions(nSessionID).nCharCount = aActiveSessions(nSessionID).nCharCount - 1
End Sub

Public Sub SessionRemoveExpiredSessions()
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the expired sessions from the list.
'******************************************
    Dim i As Integer
    
    For i = 0 To ACTIVE_SESSIONS_LIMIT
        ' Must be still alive.
        If aActiveSessions(i).sToken <> vbNullString Then
            If SessionExpired(i) Then
                Call SessionRemove(i, True)
            End If
        End If
    Next i
End Sub

Public Sub SessionSetAccountCharName(ByVal nSessionID As Integer, ByVal nCharSlot As Integer, _
                                     ByRef sCharName As String)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Set (or replace) a character name at the specified slot.
'******************************************
    With aActiveSessions(nSessionID)
        If LenB(sCharName) > 0 And nCharSlot > .nCharCount Then
            .nCharCount = nCharSlot
        End If
        .asAccountCharNames(nCharSlot) = sCharName
    End With
End Sub
