Attribute VB_Name = "modProxySender"
Option Explicit

Public inboundByteQueue As New clsByteQueue
Public outboundByteQueue As New clsByteQueue


Public Function PrepareEmailMessageAccountCreate(ByRef Email As String, ByRef AccountName As String, ByVal AccountId As Integer, ByRef Password As String) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-create|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + CStr(AccountId) + "|"
    strMessage = strMessage + Password

    PrepareEmailMessageAccountCreate = strMessage + "<EOF>"
    
    Exit Function
    
ErrHandler:
    Call LogError("Error en PrepareEmailMessageAccountCreate. Error: : " & Err.Number & ": " & Err.Description)
End Function
Public Function PrepareEmailMessageAccountRecover(ByVal AccountId As Integer, ByRef AccountName As String, ByRef Email As String) As String
    
    On Error GoTo ErrHandler:
    
    Dim strMessage As String
    
    strMessage = "sendmail|account-recover|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + CStr(AccountId)
    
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

Public Sub SendDamageOverTimeMessage(ByVal OriginType As eTypeTarget, ByVal OriginId As Long, ByVal OriginInstanceId As Long, ByRef OriginName As String, _
                                     ByVal TargetType As eTypeTarget, ByVal TargetId As Long, ByVal TargetInstanceId As Long, ByRef TargetName As String, _
                                     ByVal TickCount As Integer, ByVal TickInterval As Integer, ByVal SpellNumber As Integer)
    On Error GoTo ErrHandler:

    
    Call outboundByteQueue.WriteByte(eStateServerRequestCodes.DOT_ADD) ' Packet ID: 0=CAMPFIRE
    'origin dot
    Call outboundByteQueue.WriteByte(OriginType)
    Call outboundByteQueue.WriteLong(OriginId)
    Call outboundByteQueue.WriteLong(OriginInstanceId)
    Call outboundByteQueue.WriteASCIIString(OriginName)
    'target dot
    Call outboundByteQueue.WriteByte(TargetType)
    Call outboundByteQueue.WriteLong(TargetId)
    Call outboundByteQueue.WriteLong(TargetInstanceId)
    Call outboundByteQueue.WriteASCIIString(TargetName)
    'spell info
    Call outboundByteQueue.WriteInteger(TickCount)
    Call outboundByteQueue.WriteInteger(TickInterval)
    Call outboundByteQueue.WriteInteger(SpellNumber)
    
    Call SendStateServerData(outboundByteQueue)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendDamageOverTimeMessage. User / Spell:( " & TargetName & " / " & SpellNumber & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Sub SendDamageOverTimeRemoveMessage(ByVal TargetType As eTypeTarget, ByVal TargetId As Long, ByVal TargetInstanceId As Long)
    On Error GoTo ErrHandler:
    
    Call outboundByteQueue.WriteByte(eStateServerRequestCodes.DOT_REMOVE)
    Call outboundByteQueue.WriteByte(TargetType)
    Call outboundByteQueue.WriteLong(TargetId)
    Call outboundByteQueue.WriteLong(TargetInstanceId)
    Call SendStateServerData(outboundByteQueue)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendDamageOverTimeRemoveMessage. IdUSer: " & TargetId & "). Error: : " & Err.Number & ": " & Err.Description)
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


Public Sub DamageOverTimeTick(ByVal OriginType As eTypeTarget, ByVal OriginId As Long, ByVal OriginInstanceId As Long, ByVal TargetType As eTypeTarget, ByVal TargetId As Long, ByVal TargetInstanceId As Long, ByVal SpellNumber As Integer, ByVal isLastTick As Boolean)
On Error GoTo ErrHandler:
    
    ' TODO: Check if user index passed is online. If not, then send a message to the state server
    ' to stop the DoT effect.
    
    If TargetType = eTypeTarget.isUser Then
        Call TickUser(TargetId, GetUserIndexFromUserId(TargetId), SpellNumber, GetUserIndexFromUserId(OriginId))
    Else
        If Npclist(TargetId).InstanceId <> TargetInstanceId Then
            Call SendDamageOverTimeRemoveMessage(TargetType, TargetId, TargetInstanceId)
        Else
            Call TickNpc(TargetId, GetUserIndexFromUserId(OriginId), SpellNumber, isLastTick)
        End If
    End If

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

Public Sub SendResourceToSpawn(ByVal Map As Integer, ByVal X As Byte, ByVal Y As Byte, ByVal ObjNumber As Integer, ByVal CooldownTime As Long)
On Error GoTo ErrHandler:

    Call outboundByteQueue.WriteByte(eStateServerRequestCodes.Resource)
    Call outboundByteQueue.WriteInteger(Map)
    Call outboundByteQueue.WriteByte(X)
    Call outboundByteQueue.WriteByte(Y)
    Call outboundByteQueue.WriteInteger(ObjNumber)
    Call outboundByteQueue.WriteLong(CooldownTime)
    
    Call SendStateServerData(outboundByteQueue)
    Exit Sub
    
ErrHandler:
    Call LogError("Error en SendResourceToSpawn. MAP-X-Y:( " & Map & "-" & X & "-" & Y & "), Object: " & ObjNumber & "Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Sub ResourceRespawn(ByVal Map As Integer, ByVal tX As Byte, ByVal tY As Byte, ByVal ObjIndex As Integer)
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
        If MapInfo(Map).MapResources.ResourceGroupQty = 0 Then
            Exit Sub
        End If
        
        'Try to respawn in a random empty slot, avoiding to respawn in the same original position but checking if its the only one
        Dim ValidSlotFound As Boolean
        ValidSlotFound = False
        
        Dim I As Integer
        Dim IterationCut As Integer
      
        For I = 1 To MapInfo(Map).MapResources.ResourceGroupQty
            With MapInfo(Map).MapResources
                If .ResourceGroup(I).ObjNumber = ObjIndex Then
                    ' Get a random element from the list. If there's no empty resources, then quit.
                    ' This should never happen if the system is working correctly.
                    If .ResourceGroup(I).EmptyResourceQty = 0 Then
                        Exit Sub
                    End If
                    
                    TreeToReplace = RandomNumber(1, .ResourceGroup(I).EmptyResourceQty)
                    
                    X = .ResourceGroup(I).EmptyResourcePositions(TreeToReplace).X
                    Y = .ResourceGroup(I).EmptyResourcePositions(TreeToReplace).Y
                    
                    ValidSlotFound = True
                    
                    ' Remove the "Empty" element from the list in that group
                    .ResourceGroup(I).EmptyResourcePositions = RemoveItemFromArray(TreeToReplace, .ResourceGroup(I).EmptyResourcePositions)
                    .ResourceGroup(I).EmptyResourceQty = .ResourceGroup(I).EmptyResourceQty - 1
                    Exit For
                End If
            End With
        Next I
        
        ' If the slot we were looking for is not available, then we exit, as there was no "empty" space for creating the resource.
        If Not ValidSlotFound Then Exit Sub
    
        With MapData(Map, X, Y)
            ' Replace the empty slot with the full resource
            .ObjInfo.ObjIndex = ObjIndex
            .ObjInfo.PendingQty = ObjData(ObjIndex).MaxExtractedQuantity
            
            ReDim .ObjInfo.Resources(1 To ObjData(ObjIndex).NumResources)
            For ind = 1 To ObjData(ObjIndex).NumResources
                .ObjInfo.Resources(ind) = Resources(ObjData(ObjIndex).Resources(ind).ResourceNumber)
            Next ind
            
            'Send the Create Object to the client with the data of the new tree
            If .ObjInfo.ObjIndex > 0 Then
                If .Trigger <> eTrigger.zonaOscura Then
                    Call modSendData.SendToAreaByPos(Map, X, Y, PrepareMessageObjectCreate(ObjData(ObjIndex).GrhIndex, X, Y, ObjData(ObjIndex).Luminous, ObjData(ObjIndex).LightOffsetX, ObjData(ObjIndex).LightOffsetY, ObjData(ObjIndex).LightSize))
                Else
                    Call modSendData.SendToAreaByPosButCounselors(Map, X, Y, PrepareMessageObjectCreate(ObjData(ObjIndex).GrhIndex, X, Y, ObjData(ObjIndex).Luminous, ObjData(ObjIndex).LightOffsetX, ObjData(ObjIndex).LightOffsetY, ObjData(ObjIndex).LightSize))
                End If
            End If
                    
        End With
    
    End If
    
    Exit Sub
            
ErrHandler:
    Call LogError("Error en ResourceRespawn. MAP-X-Y:( " & Map & "-" & X & "-" & Y & ") for ObjNumber: " & ObjIndex & "(" & ObjData(ObjIndex).Name & "). Error: : " & Err.Number & ": " & Err.Description)
End Sub

Private Function RemoveItemFromArray(ByVal indexToRemove As Integer, intSrc() As WorldPos) As WorldPos()
  Dim intIndex As Integer
  Dim intDest() As WorldPos
  Dim intLBound As Integer, intUBound As Integer
  'find the boundaries of the source array
  intLBound = LBound(intSrc)
  intUBound = UBound(intSrc)
  
  If intUBound = 1 Then
    ' Return the empty array
    Exit Function
  End If
  'set boundaries for the resulting array
  ReDim intDest(intLBound To intUBound - 1) As WorldPos
  'copy items which remain
  For intIndex = intLBound To indexToRemove - 1
    intDest(intIndex) = intSrc(intIndex)
  Next intIndex
  'skip the removed item
  'and copy the remaining items, with destination index-1
  For intIndex = indexToRemove + 1 To intUBound
    intDest(intIndex - 1) = intSrc(intIndex)
  Next intIndex
  'return the result
  RemoveItemFromArray = intDest
End Function

Public Sub TickNpc(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal SpellNumber As Integer, ByVal isLastTick As Boolean)
On Error GoTo ErrHandler:
        

    Npclist(NpcIndex).flags.isAffectedByDOT = Not isLastTick

    If Npclist(NpcIndex).Stats.MinHp <= 0 Then
        Call SendDamageOverTimeRemoveMessage(eTypeTarget.isNpc, NpcIndex, Npclist(NpcIndex).InstanceId)
        Exit Sub
    End If
    
    With Hechizos(SpellNumber)
        ' Sound & fx
        Call modTriggers.SendSpellEffects(0, NpcIndex, .WAV, .FXgrh, .Loops, 0, 0)
        ' Cast and damage Npc.
        Call modTriggers.CastSpellNpc(NpcIndex, SpellNumber, 0, 10, 15, False, UserIndex)

    End With

    Exit Sub

ErrHandler:
    Call LogError("Error en TickNpc. Error: : " & Err.Number & ": " & Err.Description)
End Sub

Public Sub TickUser(ByVal UserID As Integer, ByVal UserIndex As Integer, ByVal SpellNumber As Integer, ByVal OriginIndex As Integer)
On Error GoTo ErrHandler:
    
    With Hechizos(SpellNumber)
        If UserList(UserIndex).ID <> UserID Then
            Exit Sub
        End If
        
        If UserList(UserIndex).Stats.MinHp <= 0 Then
            Call SendDamageOverTimeRemoveMessage(eTypeTarget.isUser, UserID, UserList(UserIndex).InstanceId)
            Exit Sub
        End If
        
        Call CancelExit(UserIndex)
        ' Sound & fx
        Call modTriggers.SendSpellEffects(UserIndex, 0, .WAV, .FXgrh, .Loops, 0, 0)
        ' Cast and damage user.
        Call CastSpellUser(UserIndex, SpellNumber, 0, 10, 15, False, OriginIndex)
    End With

    Exit Sub
    
ErrHandler:
    Call LogError("Error en TickUser. Error: : " & Err.Number & ": " & Err.Description)
End Sub


 
            
