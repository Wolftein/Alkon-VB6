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

' REMOVE THIS
Public Declare Sub OutputDebugString Lib "kernel32" Alias "OutputDebugStringA" (ByVal lpOutputString As String)

Private Const SESSION_LIFE_TIME As Long = 300000  ' 5 minutes
Private Const ACTIVE_SESSIONS_LIMIT As Integer = 200
Private Const TOKEN_CODE_SIZE As Byte = 6

Private Type Session
    ' General session data.
    sToken As String
    dwTicks As Long
    
    ' Account info.
    nAccountID As Long
    sAccountName As String
    asAccountCharNames(1 To MAX_ACCOUNT_CHARS) As String
End Type

Private aActiveSessions(ACTIVE_SESSIONS_LIMIT) As Session

Public Function SessionAppend(ByVal sPreviousToken As String, ByVal nAccountID As Integer, _
                              ByVal sAccountName As String) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Create a new session.
'******************************************
    Dim sToken As String
    Dim nSlot As Integer
    Dim nPreviousID As Integer
    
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
        
        ' REMOVE THIS
        Call OutputDebugString("[SESSION] Use new ID " & nSlot & ".")
    Else
        ' Use the existing ID.
        nSlot = nPreviousID
        
        ' REMOVE THIS
        Call OutputDebugString("[SESSION] Reuse session with ID " & nSlot & ".")
    End If
    
    ' Create random string.
    sToken = Chr(nSlot) & SessionGenerateRandomCode
    
    ' Append it.
    With aActiveSessions(nSlot)
        .sToken = sToken
        .dwTicks = GetTickCount()
        
        .nAccountID = nAccountID
        .sAccountName = sAccountName
    End With
    
    SessionAppend = sToken
    
    ' REMOVE THIS
    Call OutputDebugString("[SESSION] New Token appended with ID " & nSlot & " (" & sToken & ").")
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

Private Function SessionGenerateRandomCode() As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'
'******************************************
    Dim i As Integer
    
    For i = 0 To TOKEN_CODE_SIZE - 1
        SessionGenerateRandomCode = SessionGenerateRandomCode + Chr(RandomNumber(0, 255))
    Next i
End Function

Public Function SessionGetAccountCharName(ByVal sToken As String, ByVal nCharSlot As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated account char name.
'******************************************
    SessionGetAccountCharName = _
        aActiveSessions(SessionGetIDByToken(sToken)).asAccountCharNames(nCharSlot)
End Function

Public Function SessionGetAccountName(ByVal sToken As String) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated account name.
'******************************************
    SessionGetAccountName = aActiveSessions(SessionGetIDByToken(sToken)).sAccountName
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

Private Function SessionGetIDByToken(ByVal sToken As String) As Integer
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Given a token, return the associated session ID.
'******************************************
    SessionGetIDByToken = Asc(mid(sToken, 1, 2))
End Function

Public Function SessionGetToken(ByVal nSessionID As Integer) As String
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Return the Token associated with the specified ID.
'******************************************
    SessionGetToken = aActiveSessions(nSessionID).sToken
End Function

Public Function SessionIsValidToken(ByVal sToken As String) As Boolean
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
        SessionIsValidToken = sToken = aActiveSessions(nSessionID).sToken
    End If
End Function

Private Function SessionPreviousID(ByVal sToken As String) As Integer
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
                End If
            End If
        End With
    Next i
End Function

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
                ' REMOVE THIS
                Call OutputDebugString("[SESSION] Session with ID " & i & " expired.")
                
                Call SessionRemoveByID(i)
            End If
        End If
    Next i
End Sub

Private Sub SessionRemoveByID(ByVal nSessionID As Integer)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'
'******************************************
    aActiveSessions(nSessionID).sToken = vbNullString
    aActiveSessions(nSessionID).dwTicks = 0
    
    ' REMOVE THIS
    Call OutputDebugString("[SESSION] Token with ID " & nSessionID & " removed.")
End Sub

Public Sub SessionRemove(ByVal sToken As String)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'Remove the session and free the specified slot.
'******************************************
    Call SessionRemoveByID(SessionGetIDByToken(sToken))
End Sub

Public Sub SessionSetAccountCharName(ByVal sToken As String, ByVal nCharSlot As Integer, _
                                     ByVal sCharName As String)
'******************************************
'Author: D'Artagnan
'Date: 18/06/2014
'
'******************************************
    aActiveSessions(SessionGetIDByToken(sToken)).asAccountCharNames(nCharSlot) = sCharName
End Sub
