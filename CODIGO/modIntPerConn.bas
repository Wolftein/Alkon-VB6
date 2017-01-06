Attribute VB_Name = "modIntPerConn"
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
' Module author: D'Artagnan (06/06/2014)
'

Option Explicit

Public Declare Function SetTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long, _
                                               ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Public Declare Function KillTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long

' Current timer state
Private bWaitingForInterval As Boolean

' Created timer handle
Private hTimer As Long

' Ticks
Private dwTicks As Long
Private dwRemainingTime As Long

' Target function when the interval has ended
Private sTargetProcName As String
Private objTargetObject As Object

Private Sub Callback(ByVal hwnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, _
                     ByVal dwTime As Long)
'******************************************
'Author: D'Artagnan
'Date: 06/06/2014
'Timer callback function
'******************************************
    ' Delete timer
On Error GoTo ErrHandler
  
    bWaitingForInterval = False
    Call KillTimer(0, hTimer)
    
    
    ' Call target function
    Call CallByName(objTargetObject, sTargetProcName, VbMethod)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Callback de modIntPerConn.bas")
End Sub

Public Function IntervalAllowConnection(ByVal objObject As Object, _
                                        ByVal sCallbackFunction As String) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 06/06/2014
'
'******************************************
On Error GoTo ErrHandler
  
    If bWaitingForInterval Then
        Call MsgBox("Conectando con el servidor. Por favor espere.", vbInformation)
    ElseIf RemainingTimeElapsed Then
        Call SetFirstAttempt
        IntervalAllowConnection = True
    Else
        Call WaitForInterval(objObject, sCallbackFunction)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IntervalAllowConnection de modIntPerConn.bas")
End Function

Private Function IsTimerRunning() As Boolean
'******************************************
'Author: D'Artagnan
'Date: 06/06/2014
'
'******************************************
On Error GoTo ErrHandler
  
    IsTimerRunning = dwTicks > 0
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsTimerRunning de modIntPerConn.bas")
End Function

Private Function RemainingTimeElapsed() As Boolean
'******************************************
'Author: D'Artagnan
'Date: 06/06/2014
'
'******************************************
On Error GoTo ErrHandler
  
    If dwTicks > 0 Then
        dwRemainingTime = INT_PER_CONNECTION - (GetTickCount() - dwTicks)
        RemainingTimeElapsed = (dwRemainingTime <= 0)
    Else
        RemainingTimeElapsed = True
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function RemainingTimeElapsed de modIntPerConn.bas")
End Function

Public Sub SetFirstAttempt()
'******************************************
'Author: D'Artagnan
'Date: 06/06/2014
'Initialize counter.
'******************************************
On Error GoTo ErrHandler
  
    dwTicks = GetTickCount()
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SetFirstAttempt de modIntPerConn.bas")
End Sub

Private Sub WaitForInterval(ByVal objObject As Object, ByVal sCallbackFunction As String)
'******************************************
'Author: D'Artagnan
'Date: 06/06/2014
'Create a new timer with the remainig time as interval.
'When the time has elapsed, the callback function is called.
'******************************************
On Error GoTo ErrHandler
  
    bWaitingForInterval = True
    
    sTargetProcName = sCallbackFunction
    Set objTargetObject = objObject
    
    hTimer = SetTimer(0, 0, dwRemainingTime, AddressOf Callback)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub WaitForInterval de modIntPerConn.bas")
End Sub
