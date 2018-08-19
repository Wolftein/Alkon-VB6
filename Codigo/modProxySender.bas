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
Public Sub SendResourceToSpawn(Pos As WorldPos)
'***************************************************
'Author: IglorioN
'Last Modification: 2018-08-14
'Sends state server a resource to be respawned after determined time
'***************************************************

On Error GoTo ErrHandler:
    
    Dim strMessage As String
    strMessage = "resource||"
    strMessage = strMessage + CStr(Pos.Map) + "|"
    strMessage = strMessage + CStr(Pos.X) + "|"
    strMessage = strMessage + CStr(Pos.Y) + "|"
    strMessage = strMessage + CStr(MapData(Pos.Map, Pos.X, Pos.Y).ObjInfo.ObjIndex) + "|"
    
    Dim duration As Long
    duration = ObjData(MapData(Pos.Map, Pos.X, Pos.Y).ObjInfo.ObjIndex).TiempoRespawn
    
    strMessage = strMessage + CStr(duration) + "<EOF>"
       
    Call SendStateServerData(strMessage)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendResourceToSpawn. MAP-X-Y:( " & Pos.Map & "-" & Pos.X & "-" & Pos.Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Sub ResourceRespawn(ByVal Map As Integer, ByVal tX As Integer, ByVal tY As Integer, ByVal ObjIndex As Integer)
'***************************************************
'Author: IglorioN
'Last Modification: 2018-08-14
'Spawn a resource in the map after elapsed time in state server
'***************************************************
On Error GoTo ErrHandler:

    'Check the resource type to respawn
    If ObjData(ObjIndex).OBJType = otArboles Then

        Dim TreeToReplace As Integer
        Dim X As Integer
        Dim Y As Integer
        Dim ind As Integer
        Dim tempArray() As WorldPos
        Dim tempIndex As Integer
        
        TreeToReplace = 0
        
        'Check if there are any empty slots
        If MapInfo(Map).EmptyTreesQty = 0 Then
            Exit Sub
        End If
        
        'Try to respawn in a random empty slot, avoiding to respawn in the same original position but checking if its the only one
        Dim ValidSlotFound As Boolean
        ValidSlotFound = False

        While (ValidSlotFound = False)
            TreeToReplace = RandomNumber(1, UBound(MapInfo(Map).Resources))
            X = MapInfo(Map).Resources(TreeToReplace).X
            Y = MapInfo(Map).Resources(TreeToReplace).Y
            If X <> tX Or Y <> tY Or MapInfo(Map).EmptyTreesQty = 1 Then
                ValidSlotFound = True
            End If
        Wend
    
        With MapData(Map, X, Y)
            'Replace the empty slot with the original tree
            .ObjInfo.ObjIndex = ObjIndex
            .ObjInfo.PendingQty = ObjData(ObjIndex).CantidadRecurso
            .ObjInfo.TotalQty = ObjData(ObjIndex).CantidadRecurso
            
            'Refresh
            If .ObjInfo.ObjIndex > 0 Then
                If .Trigger <> eTrigger.zonaOscura Then
                    Call modSendData.SendToAreaByPos(Map, X, Y, PrepareMessageObjectCreate(ObjData(ObjIndex).GrhIndex, X, Y, ObjData(ObjIndex).Luminous, ObjData(ObjIndex).LightOffsetX, ObjData(ObjIndex).LightOffsetY, ObjData(ObjIndex).LightSize))
                Else
                    Call modSendData.SendToAreaByPosButCounselors(Map, X, Y, PrepareMessageObjectCreate(ObjData(ObjIndex).GrhIndex, X, Y, ObjData(ObjIndex).Luminous, ObjData(ObjIndex).LightOffsetX, ObjData(ObjIndex).LightOffsetY, ObjData(ObjIndex).LightSize))
                End If
            End If
                    
        End With
    
        With MapInfo(Map)
            .EmptyTreesQty = .EmptyTreesQty - 1
        
            If .EmptyTreesQty = 0 Then
                Erase MapInfo(Map).Resources
            Else
                ReDim tempArray(1 To .EmptyTreesQty) As WorldPos
                
                tempIndex = 1
                For ind = 1 To UBound(.Resources)
                    If .Resources(ind).X <> X Or .Resources(ind).Y <> Y Then
                        tempArray(tempIndex).X = .Resources(ind).X
                        tempArray(tempIndex).Y = .Resources(ind).Y
                        tempIndex = tempIndex + 1
                    End If
                Next ind
                
                ReDim .Resources(1 To .EmptyTreesQty) As WorldPos
                For ind = 1 To UBound(tempArray)
                    .Resources(ind).X = tempArray(ind).X
                    .Resources(ind).Y = tempArray(ind).Y
                Next ind
                
            End If
        End With
    End If
    
    Exit Sub
            
ErrHandler:
    Call LogError("Error en ResourceRespawn. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub
