Attribute VB_Name = "modSendData"
'**************************************************************
' SendData.bas - Has all methods to send data to different user groups.
' Makes use of the modAreas module.
'
' Implemented by Juan Martín Sotuyo Dodero (Maraxus) (juansotuyo@gmail.com)
'**************************************************************

'**************************************************************************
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

''
' Contains all methods to send data to different user groups.
' Makes use of the modAreas module.
'
' @author Juan Martín Sotuyo Dodero (Maraxus) juansotuyo@gmail.com
' @version 1.0.0
' @date 20070107

Option Explicit

Public Enum SendTarget
    ToUser
    ToAll
    toMap
    ToPCArea
    ToAllButIndex
    ToMapButIndex
    ToGM
    ToNPCArea
    ToNPCAreaButCounselors
    ToGuildMembers
    ToAdmins
    ToPCAreaButIndex
    ToAdminsAreaButConsejeros
    ToDiosesYclan
    ToConsejo
    ToClanArea
    ToConsejoCaos
    ToRolesMasters
    ToDeadArea
    ToCiudadanos
    ToCriminales
    ToPartyArea
    ToReal
    ToCaos
    ToCiudadanosYRMs
    ToCriminalesYRMs
    ToRealYRMs
    ToCaosYRMs
    ToHigherAdmins
    ToGMsAreaButRmsOrCounselors
    ToUsersAreaButGMs
    ToUsersAndRmsAndCounselorsAreaButGMs
    ToAdminsButCounselorsAndRms
    ToHigherAdminsButRMs
    ToAdminsButCounselors
    ToRMsAndHigherAdmins
    ToAdminsButRMs
    ToDuelo
End Enum

Public Sub SendData(ByVal sndRoute As SendTarget, ByVal sndIndex As Integer, ByVal sndData As String, _
                    Optional ByVal IsDenounce As Boolean = False)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus) - Rewrite of original
'Last Modify Date: 14/11/2010
'Last modified by: ZaMa
'14/11/2010: ZaMa - Now denounces can be desactivated.
'**************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next
    Dim LoopC As Long
    
    Select Case sndRoute
        Case SendTarget.ToUser
            If Not UserList(sndIndex).conn Is Nothing Then
                Call UserList(sndIndex).conn.Send(Protocol.Writer)
            End If
            
        Case SendTarget.ToPCArea
            Call SendToUserArea(sndIndex, sndData)
            
        Case SendTarget.ToAdmins
            For LoopC = 1 To LastUser
                If Not UserList(LoopC).conn Is Nothing Then
                    If UserList(LoopC).flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios Or PlayerType.SemiDios Or PlayerType.Consejero) Then
                        ' Denounces can be desactivated
                        If IsDenounce Then
                            If UserList(LoopC).flags.SendDenounces Then
                                Call UserList(LoopC).conn.Send(Protocol.Writer)
                            End If
                        Else
                            Call UserList(LoopC).conn.Send(Protocol.Writer)
                        End If
                   End If
                End If
            Next LoopC

        Case SendTarget.ToAll
            For LoopC = 1 To LastUser
                If Not UserList(LoopC).conn Is Nothing Then
                    If UserList(LoopC).flags.UserLogged Then 'Esta logeado como usuario?
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        
        Case SendTarget.ToAllButIndex
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) And (LoopC <> sndIndex) Then
                    If UserList(LoopC).flags.UserLogged Then 'Esta logeado como usuario?
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC
        
        Case SendTarget.toMap
            Call SendToMap(sndIndex, sndData)

        Case SendTarget.ToMapButIndex
            Call SendToMapButIndex(sndIndex, sndData)

        Case SendTarget.ToGuildMembers
            Call SendToGuildMembers(sndIndex, sndData)

        Case SendTarget.ToDeadArea
            Call SendToDeadUserArea(sndIndex, sndData)
        
        Case SendTarget.ToPCAreaButIndex
            Call SendToUserAreaButindex(sndIndex, sndData)
        
        Case SendTarget.ToClanArea
            Call SendToUserGuildArea(sndIndex, sndData)
        
        Case SendTarget.ToPartyArea
            Call SendToUserPartyArea(sndIndex, sndData)

        Case SendTarget.ToAdminsAreaButConsejeros
            Call SendToAdminsButConsejerosArea(sndIndex, sndData)

        Case SendTarget.ToNPCArea
            Call SendToNpcArea(sndIndex, sndData)

        Case SendTarget.ToNPCAreaButCounselors
            Call SendToNpcAreaButCounselors(sndIndex, sndData)
        
        Case SendTarget.ToDiosesYclan
            Call SendToDiosesYclan(sndIndex, sndData)

        Case SendTarget.ToConsejo
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).flags.Privilegios And PlayerType.RoyalCouncil Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToConsejoCaos
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).flags.Privilegios And PlayerType.ChaosCouncil Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToRolesMasters
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).flags.Privilegios And PlayerType.RoleMaster Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToCiudadanos
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If Not criminal(LoopC) Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToCriminales
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If criminal(LoopC) Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToReal
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).Faccion.ArmadaReal = 1 Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC
        
        Case SendTarget.ToCaos
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).Faccion.FuerzasCaos = 1 Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToCiudadanosYRMs
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If Not criminal(LoopC) Or (UserList(LoopC).flags.Privilegios And PlayerType.RoleMaster) <> 0 Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC
        
        Case SendTarget.ToCriminalesYRMs
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If criminal(LoopC) Or (UserList(LoopC).flags.Privilegios And PlayerType.RoleMaster) <> 0 Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToRealYRMs
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).Faccion.ArmadaReal = 1 Or (UserList(LoopC).flags.Privilegios And PlayerType.RoleMaster) <> 0 Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToCaosYRMs
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).Faccion.FuerzasCaos = 1 Or (UserList(LoopC).flags.Privilegios And PlayerType.RoleMaster) <> 0 Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC
 
        Case SendTarget.ToHigherAdmins
            For LoopC = 1 To LastUser
                If Not UserList(LoopC).conn Is Nothing Then
                    If UserList(LoopC).flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios) Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                   End If
                End If
            Next LoopC

        Case SendTarget.ToGMsAreaButRmsOrCounselors
            Call SendToGMsAreaButRmsOrCounselors(sndIndex, sndData)

        Case SendTarget.ToUsersAreaButGMs
            Call SendToUsersAreaButGMs(sndIndex, sndData)

        Case SendTarget.ToUsersAndRmsAndCounselorsAreaButGMs
            Call SendToUsersAndRmsAndCounselorsAreaButGMs(sndIndex, sndData)

        Case SendTarget.ToAdminsButCounselorsAndRms
            For LoopC = 1 To LastUser
                With UserList(LoopC)
                    If Not .conn Is Nothing Then
                        If .flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios Or PlayerType.SemiDios) Then
                            If (.flags.Privilegios And (PlayerType.RoleMaster)) = 0 Then
                                Call UserList(LoopC).conn.Send(Protocol.Writer)
                            End If
                       End If
                    End If
                End With
            Next LoopC

        Case SendTarget.ToHigherAdminsButRMs
            For LoopC = 1 To LastUser
                With UserList(LoopC)
                    If Not .conn Is Nothing Then
                        If .flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios) Then
                            If (.flags.Privilegios And (PlayerType.RoleMaster)) = 0 Then
                                Call UserList(LoopC).conn.Send(Protocol.Writer)
                            End If
                       End If
                    End If
                End With
            Next LoopC
  
        Case SendTarget.ToAdminsButCounselors
            For LoopC = 1 To LastUser
                With UserList(LoopC)
                    If Not .conn Is Nothing Then
                        If .flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios Or PlayerType.SemiDios) Or _
                            ((.flags.Privilegios And (PlayerType.RoleMaster)) <> 0 And (.flags.Privilegios And (PlayerType.Consejero)) <> 0) Then
                            Call UserList(LoopC).conn.Send(Protocol.Writer)
                       End If
                    End If
                End With
            Next LoopC
  
        Case SendTarget.ToRMsAndHigherAdmins
            For LoopC = 1 To LastUser
                If (Not UserList(LoopC).conn Is Nothing) Then
                    If UserList(LoopC).flags.Privilegios And (PlayerType.RoleMaster Or PlayerType.Admin Or PlayerType.Dios) Then
                        Call UserList(LoopC).conn.Send(Protocol.Writer)
                    End If
                End If
            Next LoopC

        Case SendTarget.ToAdminsButRMs
            For LoopC = 1 To LastUser
                With UserList(LoopC)
                    If Not .conn Is Nothing Then
                        If UserList(LoopC).flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios Or PlayerType.SemiDios Or PlayerType.Consejero) Then
                            If (.flags.Privilegios And (PlayerType.RoleMaster)) = 0 Then
                                Call UserList(LoopC).conn.Send(Protocol.Writer)
                            End If
                       End If
                    End If
                End With
            Next LoopC

        Case SendTarget.ToDuelo
            If sndIndex > 0 Then
                For LoopC = 1 To LastUser
                    If (Not UserList(LoopC).conn Is Nothing) Then
                        If UserList(LoopC).flags.DueloIndex = sndIndex Then
                            Call UserList(LoopC).conn.Send(Protocol.Writer)
                        End If
                    End If
                Next LoopC
            End If

    End Select

ErrHandler:
    Protocol.Writer.Clear

    If Err.Number <> 0 Then
        Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendData de modSendData.bas")
    End If
End Sub

Private Sub SendToUserArea(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Lucio N. Tourrilhes (DuNga)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                If UserList(tempIndex).ConnIDValida Then
                    Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToUserArea de modSendData.bas")
End Sub

Private Sub SendToUserAreaButindex(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Lucio N. Tourrilhes (DuNga)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim TempInt As Integer
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY

    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
            
        TempInt = UserList(tempIndex).AreasInfo.AreaReciveX And AreaX
        If TempInt Then  'Esta en el area?
            TempInt = UserList(tempIndex).AreasInfo.AreaReciveY And AreaY
            If TempInt Then
                If tempIndex <> UserIndex Then
                    If UserList(tempIndex).ConnIDValida Then
                        Call UserList(tempIndex).conn.Send(Protocol.Writer)
                    End If
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToUserAreaButindex de modSendData.bas")
End Sub

Private Sub SendToDeadUserArea(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                'Dead and admins read
                If UserList(tempIndex).ConnIDValida = True And (UserList(tempIndex).flags.Muerto = 1 Or (UserList(tempIndex).flags.Privilegios And (PlayerType.Admin Or PlayerType.Dios Or PlayerType.SemiDios Or PlayerType.Consejero)) <> 0) Then
                    Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToDeadUserArea de modSendData.bas")
End Sub

Private Sub SendToUserGuildArea(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    If UserList(UserIndex).GuildIndex = 0 Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                If UserList(tempIndex).ConnIDValida And (UserList(tempIndex).GuildIndex = UserList(UserIndex).GuildIndex Or ((UserList(tempIndex).flags.Privilegios And PlayerType.Dios) And (UserList(tempIndex).flags.Privilegios And PlayerType.RoleMaster) = 0)) Then
                    Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToUserGuildArea de modSendData.bas")
End Sub

Private Sub SendToUserPartyArea(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    If UserList(UserIndex).PartyIndex = 0 Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                If UserList(tempIndex).ConnIDValida And UserList(tempIndex).PartyIndex = UserList(UserIndex).PartyIndex Then
                    Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToUserPartyArea de modSendData.bas")
End Sub

Private Sub SendToAdminsButConsejerosArea(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                If UserList(tempIndex).ConnIDValida Then
                    If UserList(tempIndex).flags.Privilegios And (PlayerType.SemiDios Or PlayerType.Dios Or PlayerType.Admin) Then _
                        Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToAdminsButConsejerosArea de modSendData.bas")
End Sub

Private Sub SendToNpcArea(ByVal NpcIndex As Long, ByVal sdData As String)
'**************************************************************
'Author: Lucio N. Tourrilhes (DuNga)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim TempInt As Integer
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = Npclist(NpcIndex).Pos.Map
    AreaX = Npclist(NpcIndex).AreasInfo.AreaPerteneceX
    AreaY = Npclist(NpcIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        TempInt = UserList(tempIndex).AreasInfo.AreaReciveX And AreaX
        If TempInt Then  'Esta en el area?
            TempInt = UserList(tempIndex).AreasInfo.AreaReciveY And AreaY
            If TempInt Then
                If UserList(tempIndex).ConnIDValida Then
                    Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToNpcArea de modSendData.bas")
End Sub

Private Sub SendToNpcAreaButCounselors(ByVal NpcIndex As Long, ByVal sdData As String)
'**************************************************************
'Author: Lex
'Last Modify Date: 31/03/2012
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim TempInt As Integer
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = Npclist(NpcIndex).Pos.Map
    AreaX = Npclist(NpcIndex).AreasInfo.AreaPerteneceX
    AreaY = Npclist(NpcIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        TempInt = UserList(tempIndex).AreasInfo.AreaReciveX And AreaX
        If TempInt Then  'Esta en el area?
            TempInt = UserList(tempIndex).AreasInfo.AreaReciveY And AreaY
            If TempInt Then
                If UserList(tempIndex).ConnIDValida Then
                    If UserList(tempIndex).flags.Privilegios And (PlayerType.User Or PlayerType.Consejero) Then
                        Call UserList(tempIndex).conn.Send(Protocol.Writer)
                    End If
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToNpcAreaButCounselors de modSendData.bas")
End Sub

Public Sub SendToAreaByPos(ByVal Map As Integer, ByVal AreaX As Integer, ByVal AreaY As Integer, ByVal sdData As String)
'**************************************************************
'Author: Lucio N. Tourrilhes (DuNga)
'Last Modify Date: Unknow
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim TempInt As Integer
    Dim tempIndex As Integer
    
    AreaX = 2 ^ (AreaX \ 9)
    AreaY = 2 ^ (AreaY \ 9)
    
    If Not MapaValido(Map) Then Exit Sub

    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
            
        TempInt = UserList(tempIndex).AreasInfo.AreaReciveX And AreaX
        If TempInt Then  'Esta en el area?
            TempInt = UserList(tempIndex).AreasInfo.AreaReciveY And AreaY
            If TempInt Then
                If UserList(tempIndex).ConnIDValida Then
                    Call UserList(tempIndex).conn.Send(Protocol.Writer)
                End If
            End If
        End If
    Next LoopC
  
ErrHandler:

    Protocol.Writer.Clear
    
    If (Err.Number <> 0) Then
        Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToAreaByPos de modSendData.bas")
    End If
End Sub

Public Sub SendToAreaByPosButCounselors(ByVal Map As Integer, ByVal AreaX As Integer, ByVal AreaY As Integer, ByVal sdData As String)
'**************************************************************
'Author: Lex
'Last Modify Date: 31/03/2012
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim TempInt As Integer
    Dim tempIndex As Integer
    
    AreaX = 2 ^ (AreaX \ 9)
    AreaY = 2 ^ (AreaY \ 9)
    
    If Not MapaValido(Map) Then Exit Sub

    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
            
        TempInt = UserList(tempIndex).AreasInfo.AreaReciveX And AreaX
        If TempInt Then  'Esta en el area?
            TempInt = UserList(tempIndex).AreasInfo.AreaReciveY And AreaY
            If TempInt Then
                If UserList(tempIndex).ConnIDValida Then
                    If UserList(tempIndex).flags.Privilegios And (PlayerType.SemiDios Or PlayerType.Dios Or PlayerType.Admin) Then
                        Call UserList(tempIndex).conn.Send(Protocol.Writer)
                    End If
                End If
            End If
        End If
    Next LoopC
  
ErrHandler:

    Protocol.Writer.Clear
    
    If (Err.Number <> 0) Then
        Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToAreaByPosButCounselors de modSendData.bas")
    End If
End Sub

Private Sub SendToMap(ByVal Map As Integer, ByVal sdData As String)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 5/24/2007
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    If Not MapaValido(Map) Then Exit Sub

    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).ConnIDValida Then
            Call UserList(tempIndex).conn.Send(Protocol.Writer)
        End If
    Next LoopC
  
  Exit Sub
   
ErrHandler:

    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToMap de modSendData.bas")
End Sub

Private Sub SendToMapButIndex(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 5/24/2007
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim Map As Integer
    Dim tempIndex As Integer
    
    Map = UserList(UserIndex).Pos.Map
    
    If Not MapaValido(Map) Then Exit Sub

    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If tempIndex <> UserIndex And UserList(tempIndex).ConnIDValida Then
            Call UserList(tempIndex).conn.Send(Protocol.Writer)
        End If
    Next LoopC
  
  Exit Sub
   
ErrHandler:

    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToMapButIndex de modSendData.bas")
End Sub

Private Sub SendToGMsAreaButRmsOrCounselors(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Torres Patricio(Pato)
'Last Modify Date: 12/02/2010
'12/02/2010: ZaMa - Restrinjo solo a dioses, admins y gms.
'15/02/2010: ZaMa - Cambio el nombre de la funcion (viejo: ToGmsArea, nuevo: ToGmsAreaButRMsOrCounselors)
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        With UserList(tempIndex)
            If .AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
                If .AreasInfo.AreaReciveY And AreaY Then
                    If .ConnIDValida Then
                        ' Exclusivo para dioses, admins y gms
                        If (.flags.Privilegios And Not PlayerType.User And Not PlayerType.Consejero _
                            And Not PlayerType.RoleMaster) = .flags.Privilegios Then
                            Call UserList(tempIndex).conn.Send(Protocol.Writer)
                        End If
                    End If
                End If
            End If
        End With
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToGMsAreaButRmsOrCounselors de modSendData.bas")
End Sub

Private Sub SendToUsersAreaButGMs(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Torres Patricio(Pato)
'Last Modify Date: 10/17/2009
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                If UserList(tempIndex).ConnIDValida Then
                    If UserList(tempIndex).flags.Privilegios And PlayerType.User Then
                        Call UserList(tempIndex).conn.Send(Protocol.Writer)
                    End If
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToUsersAreaButGMs de modSendData.bas")
End Sub

Private Sub SendToUsersAndRmsAndCounselorsAreaButGMs(ByVal UserIndex As Integer, ByVal sdData As String)
'**************************************************************
'Author: Torres Patricio(Pato)
'Last Modify Date: 10/17/2009
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    
    Dim Map As Integer
    Dim AreaX As Integer
    Dim AreaY As Integer
    
    Map = UserList(UserIndex).Pos.Map
    AreaX = UserList(UserIndex).AreasInfo.AreaPerteneceX
    AreaY = UserList(UserIndex).AreasInfo.AreaPerteneceY
    
    If Not MapaValido(Map) Then Exit Sub
    
    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).AreasInfo.AreaReciveX And AreaX Then  'Esta en el area?
            If UserList(tempIndex).AreasInfo.AreaReciveY And AreaY Then
                If UserList(tempIndex).ConnIDValida Then
                    If UserList(tempIndex).flags.Privilegios And (PlayerType.User Or PlayerType.Consejero Or PlayerType.RoleMaster) Then
                        Call UserList(tempIndex).conn.Send(Protocol.Writer)
                    End If
                End If
            End If
        End If
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToUsersAndRmsAndCounselorsAreaButGMs de modSendData.bas")
End Sub

Public Sub AlertarFaccionarios(ByVal UserIndex As Integer)
'**************************************************************
'Author: ZaMa
'Last Modify Date: 17/11/2009
'Alerta a los faccionarios, dandoles una orientacion
'**************************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    Dim tempIndex As Integer
    Dim Map As Integer
    Dim Font As FontTypeNames
    
    If esCaos(UserIndex) Then
        Font = FontTypeNames.FONTTYPE_CONSEJOCAOS
    Else
        Font = FontTypeNames.FONTTYPE_CONSEJO
    End If
    
    Map = UserList(UserIndex).Pos.Map
    
    If Not MapaValido(Map) Then Exit Sub

    For LoopC = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(LoopC)
        
        If UserList(tempIndex).ConnIDValida Then
            If tempIndex <> UserIndex Then
                ' Solo se envia a los de la misma faccion
                If SameFaccion(UserIndex, tempIndex) Then
                
                    Call SendData(SendTarget.ToUser, tempIndex, _
                            PrepareMessageConsoleMsg("Escuchas el llamado de un compañero que proviene del " & _
                            GetDireccion(UserIndex, tempIndex), Font))
                End If
            End If
        End If
    Next LoopC

    Exit Sub
    
ErrHandler:

    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AlertarFaccionarios de modSendData.bas")
End Sub
