Attribute VB_Name = "modProxySender"
Option Explicit

Public Function PrepareEmailMessageAccountCreate(ByRef Email As String, ByRef AccountName As String, ByRef verifyCode As String, ByVal accountId As Integer) As String
    Dim strMessage As String
    
    strMessage = "sendmail|account-create|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + verifyCode + "|"
    strMessage = strMessage + CStr(accountId)

    PrepareEmailMessageAccountCreate = strMessage + "<EOF>"
End Function

Public Sub SendStateServerData(ByRef strMessage As String)
    If IsStateServerOnline() Then
        Call frmMain.sckStateServer.SendData(strMessage)
    End If
End Sub

Public Function IsStateServerOnline() As Boolean
    IsStateServerOnline = frmMain.sckStateServer.State = sckConnected
End Function


Public Function SendCampfireState(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal duration As Integer)
    Dim strMessage As String
    strMessage = "campfire||"
    strMessage = strMessage + CStr(Map) + "|"
    strMessage = strMessage + CStr(X) + "|"
    strMessage = strMessage + CStr(Y) + "|"
    strMessage = strMessage + CStr(duration) + "<EOF>"
       
    Call SendStateServerData(strMessage)
    
End Function

Public Sub RemoveCampfire(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
    If MapData(Map, X, Y).ObjInfo.ObjIndex = ConstantesItems.FogataElfica Then
        Call EraseObj(ConstantesItems.FogataElfica, Map, X, Y)
    End If
End Sub
