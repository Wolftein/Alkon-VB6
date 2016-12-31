Attribute VB_Name = "modProxySender"
Option Explicit

Public Function PrepareEmailMessageAccountCreate(ByRef Email As String, ByRef AccountName As String, ByRef verifyCode As String, ByVal accountId As Integer) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-create|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + verifyCode + "|"
    strMessage = strMessage + CStr(accountId)

    PrepareEmailMessageAccountCreate = strMessage + "<EOF>"
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en PrepareEmailMessageAccountCreate. Error: : " & Err.Number & ": " & Err.Description)
End Function

Public Sub SendStateServerData(ByRef strMessage As String)
On Error GoTo ErrHandler:


    If IsStateServerOnline() Then
        Call frmMain.sckStateServer.SendData(strMessage)
    End If
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendStateServerData. Message ( " & strMessage & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Function IsStateServerOnline() As Boolean
    On Error GoTo ErrHandler:

    IsStateServerOnline = frmMain.sckStateServer.State = sckConnected
    Exit Function
    
ErrHandler:
    Call LogError("Error en IsStateServerOnline. Error: : " & Err.Number & ": " & Err.Description)
End Function


Public Function SendCampfireState(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal duration As Integer)
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    strMessage = "campfire||"
    strMessage = strMessage + CStr(Map) + "|"
    strMessage = strMessage + CStr(X) + "|"
    strMessage = strMessage + CStr(Y) + "|"
    strMessage = strMessage + CStr(duration) + "<EOF>"
       
    Call SendStateServerData(strMessage)
    Exit Function
    
ErrHandler:
    Call LogError("Error en SendCampfireState. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Function

Public Sub RemoveCampfire(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
On Error GoTo ErrHandler:
    If MapData(Map, X, Y).ObjInfo.ObjIndex = ConstantesItems.FogataElfica Then
        Call EraseObj(ConstantesItems.FogataElfica, Map, X, Y)
    End If
    
    Exit Sub
            
ErrHandler:
    Call LogError("Error en RemoveCampfire. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub
