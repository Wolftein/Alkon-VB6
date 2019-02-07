Attribute VB_Name = "modProxySender"
Option Explicit

Public Function PrepareEmailMessageAccountCreate(ByRef Email As String, ByRef AccountName As String, ByVal accountId As Integer) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-create|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + CStr(accountId)

    PrepareEmailMessageAccountCreate = strMessage + "<EOF>"
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en PrepareEmailMessageAccountCreate. Error: : " & Err.Number & ": " & Err.Description)
End Function
Public Function PrepareEmailMessageAccountRecover(ByVal accountId As Integer, ByRef AccountName As String, ByRef Email As String) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-recover|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + CStr(accountId)

    PrepareEmailMessageAccountRecover = strMessage + "<EOF>"
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en PrepareEmailMessageAccountRecover. Error: : " & Err.Number & ": " & Err.Description)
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
    If MapData(Map, X, Y).ObjInfo.ObjIndex = ConstantesItems.FogataElfica Or MapData(Map, X, Y).ObjInfo.ObjIndex = ConstantesItems.Fogata Then
        Call EraseObj(ConstantesItems.FogataElfica, Map, X, Y)
        
        Dim campfirePoss As WorldPos
        Dim I As Integer
        
        With campfirePoss
            .Map = Map
            .X = X
            .Y = Y
        End With
        
        For I = 1 To LastUser
            With UserList(I)
                If .RestObjectCoords.Map = campfirePoss.Map And .RestObjectCoords.X = campfirePoss.X And .RestObjectCoords.Y = campfirePoss.Y Then
                    If .flags.Descansar Then
                        Call UserRest(I)
                    Else
                        .RestObjectCoords.Map = 0
                        .RestObjectCoords.X = 0
                        .RestObjectCoords.Y = 0
                    End If
                End If
            End With
        Next I
        
        
    End If
    
    Exit Sub
            
ErrHandler:
    Call LogError("Error en RemoveCampfire. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub
