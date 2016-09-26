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

Private Function SessionExpired(ByVal nSessionId As Integer) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return True if the specified session has expired.
'False otherwise.
'******************************************
    SessionExpired = (GetTickCount() - aActiveSessions(nSessionId).dwTicks) > SESSION_LIFE_TIME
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

    Dim I As Long
    For I = 1 To cb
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

Public Function SessionGetAccountCharName(ByVal nSessionId As Integer, ByVal nCharSlot As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated account char name.
'******************************************
    SessionGetAccountCharName = aActiveSessions(nSessionId).asAccountCharNames(nCharSlot)
End Function

Public Function SessionGetAccountName(ByVal nSessionId As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated account name.
'******************************************
    SessionGetAccountName = aActiveSessions(nSessionId).sAccountName
End Function

Public Function SessionGetAccountId(ByVal nSessionId) As Integer
    SessionGetAccountId = aActiveSessions(nSessionId).nAccountID
End Function

Private Function SessionGetAvailableSlot() As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'
'******************************************
    Dim I As Integer
    
    SessionGetAvailableSlot = -1
    
    ' Look for an empty slot.
    For I = 0 To ACTIVE_SESSIONS_LIMIT
        If aActiveSessions(I).sToken = vbNullString Then
            SessionGetAvailableSlot = I
            Exit Function
        End If
    Next I
End Function

Private Function SessionGetIDByToken(ByRef sToken As String) As Integer
On Error GoTo haveError:

'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated session ID.
'******************************************
    SessionGetIDByToken = Split(sToken, "-")(0)
    Exit Function
haveError:
    SessionGetIDByToken = -1
    Call LogError("Error on ""SessionGetIDByToken"" with desc:" & Err.Description & " and Token:" & sToken)
End Function

Public Function SessionGetToken(ByVal nSessionId As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return the Token associated with the specified ID.
'******************************************
    SessionGetToken = aActiveSessions(nSessionId).sToken
End Function

Public Function SessionIsValidToken(ByRef sToken As String, ByRef pnSessionID As Integer, ByRef sIp As String, ByRef sClientTempCode) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return True if the specified token is valid.
'False othrwise.
'******************************************
    Dim nSessionId As Integer
    
    nSessionId = SessionGetIDByToken(sToken)
    If nSessionId <> -1 Then
        ' Must not be expired.
        If Not SessionExpired(nSessionId) Then
            Dim strIpInToken As String
            strIpInToken = Split(sToken, "-")(1)

            ' Return if the token stored is the same as the received token, and if the clientIP is the same as the received IP
            SessionIsValidToken = (sToken = aActiveSessions(nSessionId).sToken) And (aActiveSessions(nSessionId).ClientIP = sIp) And (aActiveSessions(nSessionId).ClientTempCode = sClientTempCode) And strIpInToken = sIp
    
            If SessionIsValidToken Then pnSessionID = nSessionId
        End If
    End If
End Function

Private Function SessionPreviousID(ByRef sToken As String) As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return a not-used session ID. Otherwise, the return value is -1.
'******************************************
    Dim I As Integer
    
    SessionPreviousID = -1
    
    For I = 0 To ACTIVE_SESSIONS_LIMIT
        With aActiveSessions(I)
            ' Must be still alive.
            If .sToken <> vbNullString Then
                If .sToken = sToken Then
                    SessionPreviousID = I
                    Exit Function
                End If
            End If
        End With
    Next I
End Function

Public Sub SessionRemove(ByVal nSessionId As Integer, Optional ByVal bExpired As Boolean = False)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the session and free the specified slot.
'******************************************
    Dim emptySession As Session
    Dim sToken As String
    
    sToken = aActiveSessions(nSessionId).sToken
    aActiveSessions(nSessionId) = emptySession
    With aActiveSessions(nSessionId)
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
        aActiveSessions(nSessionId).sToken = sToken
    End If
End Sub

Public Sub SessionRemoveAccountCharName(ByVal nSessionId, ByVal nCharSlot As Integer)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the character data at the specified slot.
'Remaining charaters will be reordered to fill the free slot.
'******************************************
    Dim I As Integer
    Dim sTempCharName As String
    
    ' Erase data at specified slot.
    Call SessionSetAccountCharName(nSessionId, nCharSlot, vbNullString)
    
    ' Reorder array if necessary.
    If nCharSlot < aActiveSessions(nSessionId).nCharCount Then
        For I = nCharSlot + 1 To aActiveSessions(nSessionId).nCharCount
            ' Get character data at the current slot.
            sTempCharName = SessionGetAccountCharName(nSessionId, I)
            
            If sTempCharName <> vbNullString Then
                ' Store it in the previous slot.
                Call SessionSetAccountCharName(nSessionId, I - 1, sTempCharName)
                ' Delete remaining slot.
                Call SessionSetAccountCharName(nSessionId, I, vbNullString)
            End If
        Next I
    End If
    
    aActiveSessions(nSessionId).nCharCount = aActiveSessions(nSessionId).nCharCount - 1
End Sub

Public Sub SessionRemoveExpiredSessions()
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the expired sessions from the list.
'******************************************
    Dim I As Integer
    
    For I = 0 To ACTIVE_SESSIONS_LIMIT
        ' Must be still alive.
        If aActiveSessions(I).sToken <> vbNullString Then
            If SessionExpired(I) Then
                Call SessionRemove(I, True)
            End If
        End If
    Next I
End Sub

Public Sub SessionSetAccountCharName(ByVal nSessionId As Integer, ByVal nCharSlot As Integer, _
                                     ByRef sCharName As String)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Set (or replace) a character name at the specified slot.
'******************************************
    With aActiveSessions(nSessionId)
        If LenB(sCharName) > 0 And nCharSlot > .nCharCount Then
            .nCharCount = nCharSlot
        End If
        .asAccountCharNames(nCharSlot) = sCharName
    End With
End Sub
