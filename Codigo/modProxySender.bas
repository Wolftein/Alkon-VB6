Attribute VB_Name = "modProxySender"
Option Explicit

Public inboundByteQueue As New clsByteQueue
Public outboundByteQueue As New clsByteQueue


Public Function PrepareEmailMessageAccountCreate(ByRef Email As String, ByRef accountName As String, ByVal accountId As Integer, ByRef Password As String) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-create|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + accountName + "|"
    strMessage = strMessage + CStr(accountId) + "|"
    strMessage = strMessage + Password

    PrepareEmailMessageAccountCreate = strMessage + "<EOF>"
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en PrepareEmailMessageAccountCreate. Error: : " & Err.Number & ": " & Err.Description)
End Function
Public Function PrepareEmailMessageAccountRecover(ByVal accountId As Integer, ByRef accountName As String, ByRef Email As String) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-recover|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + accountName + "|"
    strMessage = strMessage + CStr(accountId)
    
    PrepareEmailMessageAccountRecover = strMessage + "<EOF>"
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en PrepareEmailMessageAccountRecover. Error: : " & Err.Number & ": " & Err.Description)
End Function

Public Sub SendStateServerData(ByRef buffer As clsByteQueue)
On Error GoTo ErrHandler:

    Dim blockToSend() As Byte
    ReDim blockToSend(0 To buffer.length - 1)
    Call buffer.ReadBlock(blockToSend, buffer.length)

    If IsStateServerOnline() Then
        Call frmMain.sckStateServer.SendData(blockToSend)
    End If
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendStateServerData sending " & buffer.length & " bytes. Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Function IsStateServerOnline() As Boolean
    On Error GoTo ErrHandler:

    IsStateServerOnline = frmMain.sckStateServer.State = sckConnected
    Exit Function
    
ErrHandler:
    Call LogError("Error en IsStateServerOnline. Error: : " & Err.Number & ": " & Err.Description)
End Function

Public Sub SendDamageOverTimeMessage(ByVal IdUser As Long, ByVal UserIndex As Integer, ByRef UserName As String, ByVal TickCount As Integer, _
                                    ByVal TickInterval As Integer, ByVal SpellNumber As Integer)
    On Error GoTo ErrHandler:

    
    Call outboundByteQueue.WriteByte(1) ' Packet ID: 0=CAMPFIRE
    Call outboundByteQueue.WriteLong(IdUser)
    Call outboundByteQueue.WriteInteger(UserIndex)
    Call outboundByteQueue.WriteASCIIString(UserName)
    Call outboundByteQueue.WriteInteger(TickCount)
    Call outboundByteQueue.WriteInteger(TickInterval)
    Call outboundByteQueue.WriteInteger(SpellNumber)
    
    Call SendStateServerData(outboundByteQueue)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendDamageOverTimeMessage. User / Spell:( " & UserName & " / " & SpellNumber & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Sub SendDamageOverTimeRemoveMessage(ByVal IdUser As Long)
    On Error GoTo ErrHandler:
    
    Call outboundByteQueue.WriteByte(eStateServerRequestCodes.DOT_REMOVE)
    Call outboundByteQueue.WriteLong(IdUser)
       
    Call SendStateServerData(outboundByteQueue)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendDamageOverTimeRemoveMessage. IdUSer: " & IdUser & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Function SendAddCampfire(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal duration As Long)
On Error GoTo ErrHandler:
    
    Call outboundByteQueue.WriteByte(eStateServerRequestCodes.ADD_CAMPFIRE) ' Packet ID: 0=CAMPFIRE
    Call outboundByteQueue.WriteInteger(Map)
    Call outboundByteQueue.WriteByte(X)
    Call outboundByteQueue.WriteByte(Y)
    Call outboundByteQueue.WriteLong(duration)
    
    Call SendStateServerData(outboundByteQueue)
   
    Exit Function
ErrHandler:
    Call LogError("Error en SendAddCampfire. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Function


Public Sub DamageOverTimeTick(ByVal userID As Long, ByVal UserIndex As Integer, ByVal SpellNumber As Integer)
    On Error GoTo ErrHandler:
    
    ' TODO: Check if user index passed is online. If not, then send a message to the state server
    ' to stop the DoT effect.
    If UserList(UserIndex).ID <> userID Then
        Exit Sub
    End If
    
    If UserList(UserIndex).Stats.MinHp <= 0 Then
        Call SendDamageOverTimeRemoveMessage(userID)
        Exit Sub
    End If

    With Hechizos(SpellNumber)
        ' Sound & fx
        Call modTriggers.SendSpellEffects(UserIndex, 0, .WAV, .FXgrh, .Loops, 0, 0)
        ' Cast and damage user.
        Call CastSpellUser(UserIndex, SpellNumber, 0, 10, 15, False)
    End With

    Exit Sub
            
ErrHandler:
    'Call LogError("Error en RemoveCampfire. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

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
                
        ' TODO: Replace this to only check in a square/romboid around the campfire. Players outside this space won't be resting
        ' because of the validatios to the /descansar command.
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


    Call outboundByteQueue.WriteByte(eStateServerRequestCodes.Resource) ' Packet ID: RESOURCE
    Call outboundByteQueue.WriteInteger(Pos.Map)
    Call outboundByteQueue.WriteByte(Pos.X)
    Call outboundByteQueue.WriteByte(Pos.Y)
    Call outboundByteQueue.WriteInteger(MapData(Pos.Map, Pos.X, Pos.Y).ObjInfo.ObjIndex)
    Dim duration As Long
    duration = ObjData(MapData(Pos.Map, Pos.X, Pos.Y).ObjInfo.ObjIndex).RespawnCooldown

    Call outboundByteQueue.WriteLong(duration)
    
    Call SendStateServerData(outboundByteQueue)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendResourceToSpawn. MAP-X-Y:( " & Pos.Map & "-" & Pos.X & "-" & Pos.Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Sub ResourceRespawn(ByVal Map As Integer, ByVal tX As Byte, ByVal tY As Byte, ByVal ObjIndex As Integer)
'***************************************************
'Author: IglorioN
'Last Modification: 2018-08-14
'Spawn a resource in the map after elapsed time in state server
'***************************************************
On Error GoTo ErrHandler:

    'Check the resource type to respawn
    If ObjData(ObjIndex).OBJType = otResource Then

        Dim TreeToReplace As Integer
        Dim X As Byte
        Dim Y As Byte
        Dim ind As Integer
        Dim tempArray() As WorldPos
        Dim tempIndex As Integer
        
        TreeToReplace = 0
        
        'Check if there are any empty slots
        If MapInfo(Map).EmptyResourcesQty = 0 Then
            Exit Sub
        End If
        
        'Try to respawn in a random empty slot, avoiding to respawn in the same original position but checking if its the only one
        Dim ValidSlotFound As Boolean
        ValidSlotFound = False

        While (ValidSlotFound = False)
            TreeToReplace = RandomNumber(1, UBound(MapInfo(Map).EmptyResources))
            X = MapInfo(Map).EmptyResources(TreeToReplace).X
            Y = MapInfo(Map).EmptyResources(TreeToReplace).Y
            If X <> tX Or Y <> tY Or MapInfo(Map).EmptyResourcesQty = 1 Then
                ValidSlotFound = True
            End If
        Wend
    
        With MapData(Map, X, Y)
            'Replace the empty slot with the original tree
            .ObjInfo.ObjIndex = ObjIndex
            .ObjInfo.PendingQty = ObjData(ObjIndex).MaxExtractedQuantity
            
            ReDim .ObjInfo.Resources(1 To ObjData(ObjIndex).NumResources)
            For ind = 1 To ObjData(ObjIndex).NumResources
                .ObjInfo.Resources(ind) = Resources(ObjData(ObjIndex).Resources(ind).ResourceNumber)
            Next ind
            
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
            .EmptyResourcesQty = .EmptyResourcesQty - 1
        
            If .EmptyResourcesQty = 0 Then
                Erase MapInfo(Map).EmptyResources
            Else
                ReDim tempArray(1 To .EmptyResourcesQty) As WorldPos
                
                tempIndex = 1
                For ind = 1 To UBound(.EmptyResources)
                    If .EmptyResources(ind).X <> X Or .EmptyResources(ind).Y <> Y Then
                        tempArray(tempIndex).X = .EmptyResources(ind).X
                        tempArray(tempIndex).Y = .EmptyResources(ind).Y
                        tempIndex = tempIndex + 1
                    End If
                Next ind
                
                ReDim .EmptyResources(1 To .EmptyResourcesQty) As WorldPos
                For ind = 1 To UBound(tempArray)
                    .EmptyResources(ind).X = tempArray(ind).X
                    .EmptyResources(ind).Y = tempArray(ind).Y
                Next ind
                
            End If
        End With
    End If
    
    Exit Sub
            
ErrHandler:
    Call LogError("Error en ResourceRespawn. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub
