Attribute VB_Name = "modGuild_Functions"
'**************************************************************
' modGuilds.bas
'
' Implemented by Mariano Barrou (El Oso)
' Rewritten by ZaMa. Also apply DB.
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

Option Explicit

Sub LoadGuildConfiguration()

On Error GoTo ErrHandler
  
    With GuildConfiguration
        .RolsQty = Val(GetVar(DatPath & "Guild.dat", "INIT", "RolQty"))
        .MaxGuilds = Val(GetVar(DatPath & "Guild.dat", "INIT", "MaxGuildsQty"))
        
        .MemberQty = Val(GetVar(DatPath & "Guild.dat", "INIT", "MemberQty"))
        .BankSlotQty = Val(GetVar(DatPath & "Guild.dat", "INIT", "BankSlotQty"))
        .MaxGold = Val(GetVar(DatPath & "Guild.dat", "INIT", "MaxGold"))
        
        .CreationEnabled = Val(GetVar(DatPath & "Guild.dat", "CREATION", "Enabled"))
        .CreationLeaderRequiredLevel = Val(GetVar(DatPath & "Guild.dat", "CREATION", "LeaderRequiredLevel"))
        .CreationRigthHandRequiredLevel = Val(GetVar(DatPath & "Guild.dat", "CREATION", "RigthHandRequiredLevel"))
        .CreationRequiredGold = Val(GetVar(DatPath & "Guild.dat", "CREATION", "RequiredGold"))
        
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuildConst de modGuild_Functions.bas")
End Sub

Sub LoadGuilds()

On Error GoTo ErrHandler
  
    Dim GuildIndex As Integer
    Dim Rs As Recordset
    Dim MaxGuildQty As Integer
    
    Set Rs = GuildIdListDB()
    MaxGuildQty = SizeRS(Rs)
    
    If MaxGuildQty = 0 Then Exit Sub
    
    ReDim Preserve GuildList(1 To MaxGuildQty) As GuildType
    GuildIndex = 1
    
    While Not Rs.EOF
        With GuildList(GuildIndex)
            Call LoadGuildDB(GuildIndex, CInt(Rs.Fields("ID_GUILD")))
        End With
        GuildIndex = GuildIndex + 1
        Rs.MoveNext
    Wend
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadGuilds de modGuild_Functions.bas")
End Sub

Public Function HasPermission(ByVal UserIndex As Integer, ByVal Perm As EGuildPermission) As Boolean

On Error GoTo ErrHandler
  
    Dim I As Integer
    Dim GuildIndex As Integer
    
    HasPermission = False
    
    GuildIndex = UserList(UserIndex).Guild.GuildIndex
    
    If GuildIndex = 0 Then Exit Function
    
    With GuildList(GuildIndex)
        For I = 1 To .MemberCount
            If .Members(I).IdUser = UserList(UserIndex).ID Then
                HasPermission = .Roles(.Members(I).IdRole).RolePermission(Perm).IsEnabled
                Exit For
            End If
        Next I
    End With
    
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HasPermission de modGuild_Functions.bas")
End Function

Public Function GuildIndexOf(ByVal GuildId As Integer) As Integer

On Error GoTo ErrHandler

    Dim I As Integer
    GuildIndexOf = 0
    
    For I = 1 To UBound(GuildList)
        If (GuildList(I).IdGuild = GuildId) Then
            GuildIndexOf = I
            Exit Function
        End If
    Next I
   
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GuildIndexOf de modGuild_Functions.bas")
End Function

Public Function GuildNameIsUsed(ByVal GuildName As String) As Boolean

On Error GoTo ErrHandler

    Dim I As Integer
    
    GuildNameIsUsed = False
    
    If GuildLastIndex() = 0 Then
        GuildNameIsUsed = False
        Exit Function
    End If
    
    
    For I = 1 To UBound(GuildList)
        If (GuildList(I).Name = GuildName) Then
            GuildNameIsUsed = True
            Exit Function
        End If
    Next I
   
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GuildNameIsUsed de modGuild_Functions.bas")
End Function

Public Function GetGuildIndex(ByVal GuildName As String) As Boolean

On Error GoTo ErrHandler

    Dim I As Integer
    
    GetGuildIndex = False
    
    For I = 1 To UBound(GuildList)
        If (GuildList(I).Name = GuildName) Then
            GetGuildIndex = I
            Exit Function
        End If
    Next I
   
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetGuildIndex de modGuild_Functions.bas")
End Function


Public Sub AddOnlineMember(ByVal UserIndex As Long)
On Error GoTo ErrHandler

    Dim GuildIndex As Integer, QtyOnlineMember As Integer, I As Integer, UserId As Long
    
    If UserList(UserIndex).Guild.IdGuild <= 0 Then Exit Sub
    
    
    GuildIndex = UserList(UserIndex).Guild.GuildIndex
    
    With GuildList(GuildIndex)
        QtyOnlineMember = GuildLastMemberOnline(GuildIndex) + 1
        ReDim Preserve .OnlineMembers(1 To QtyOnlineMember) As GuildMembersOnline
        UserId = UserList(UserIndex).ID
        
        .OnlineMembers(QtyOnlineMember).IdUser = UserId
        .OnlineMembers(QtyOnlineMember).MemberUserIndex = UserIndex
        
        For I = 1 To UBound(.Members)
            If .Members(I).IdUser = UserId Then
                .OnlineMembers(QtyOnlineMember).IdRole = .Members(I).IdRole
                Exit For
            End If
        Next I
    End With

    Exit Sub

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AddOnlineMember de modGuild_Functions.bas")

End Sub

Public Sub NotifyMemberConnection(ByVal UserIndex As Long, ByVal Connected As Boolean)
    Dim I As Integer, GuildIndex As Integer
    Dim Message As String
    
    If UserList(UserIndex).Guild.IdGuild <= 0 Then Exit Sub
    
    GuildIndex = UserList(UserIndex).Guild.GuildIndex
    
    For I = 1 To GuildLastMemberOnline(GuildIndex)
        With GuildList(GuildIndex).OnlineMembers(I)
            If Connected Then
                Message = UserList(UserIndex).Name & " se ha conectado"
                Call WriteGuildMemberStatusChange(.MemberUserIndex, UserList(UserIndex).ID, eChangeMember.OnlineChange, 1, 0)
            Else
                Message = UserList(UserIndex).Name & " se ha desconectado"
                Call WriteGuildMemberStatusChange(.MemberUserIndex, UserList(UserIndex).ID, eChangeMember.OnlineChange, 0, 0)
            End If
            
            If .MemberUserIndex <> UserIndex Then
                Call WriteConsoleMsg(.MemberUserIndex, Message, FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
            End If
        End With
    Next I
    
    Exit Sub

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NotifyMembers de modGuild_Functions.bas")
End Sub

Public Sub RemoveOnlineMember(ByVal UserIndex As Long)
On Error GoTo ErrHandler

    Dim GuildIndex As Integer, QtyOnlineMember As Integer, I As Integer
    
    If UserList(UserIndex).Guild.IdGuild > 0 Then
        GuildIndex = UserList(UserIndex).Guild.GuildIndex
        
        QtyOnlineMember = GuildLastMemberOnline(GuildIndex)
        
        If QtyOnlineMember > 1 Then
            With GuildList(GuildIndex)
            
                For I = 1 To QtyOnlineMember
                    If .OnlineMembers(I).IdUser = UserList(UserIndex).ID Then
                        .OnlineMembers(I).IdUser = 0
                        .OnlineMembers(I).MemberUserIndex = 0
                        .OnlineMembers(I).IdRole = 0
                        Exit For
                    End If
                Next I
                
                If I <> QtyOnlineMember Then
                    For I = I To QtyOnlineMember - 1
                        .OnlineMembers(I).IdUser = .OnlineMembers(I + 1).IdUser
                        .OnlineMembers(I).MemberUserIndex = .OnlineMembers(I + 1).MemberUserIndex
                        .OnlineMembers(I).IdRole = .OnlineMembers(I + 1).IdRole
                    Next I
                End If
               
            End With
            
            ReDim Preserve GuildList(GuildIndex).OnlineMembers(1 To QtyOnlineMember - 1) As GuildMembersOnline
            
        Else
        
             Erase GuildList(GuildIndex).OnlineMembers
        
        End If
    End If
    
    Exit Sub

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function RemoveOnlineMember de modGuild_Functions.bas")

End Sub

Public Function GuildLastMemberOnline(ByVal GuildIndex As Integer) As Integer

On Error GoTo ErrHandler

    If ((Not GuildList(GuildIndex).OnlineMembers) = -1) Then
        GuildLastMemberOnline = 0
    Else
        GuildLastMemberOnline = UBound(GuildList(GuildIndex).OnlineMembers)
    End If

  Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GuildLastIndex de modGuild_Functions.bas")
End Function

Public Function IsMemberOnline(ByVal GuildIndex As Integer, ByVal UserId As Long) As Boolean
On Error GoTo ErrHandler

    Dim I As Integer
    Dim ret As Boolean
    
    ret = False
    
    For I = 1 To GuildLastMemberOnline(GuildIndex)
        If GuildList(GuildIndex).OnlineMembers(I).IdUser = UserId Then
            ret = True
        End If
    Next I
    
    IsMemberOnline = ret
    
    Exit Function

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IsMemberOnline de modGuild_Functions.bas")
End Function
Sub UserWithdrawItemFromGuildBank(ByVal UserIndex As Integer, ByVal SlotIndex As Integer, ByVal Quantity As Integer, ByVal Box As Integer, ByVal GuildIndex As Integer)

On Error GoTo ErrHandler

    Dim ObjIndex As Integer
    
    'Dead people can't withdraw
    If UserList(UserIndex).flags.Muerto = 1 Then
        Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!!", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
        
    If Quantity < 1 Then Exit Sub

    If GuildList(GuildIndex).Bank(SlotIndex).Amount > 0 Then
    
        If Quantity > GuildList(GuildIndex).Bank(SlotIndex).Amount Then _
            Quantity = GuildList(GuildIndex).Bank(SlotIndex).Amount
            
        ObjIndex = GuildList(GuildIndex).Bank(SlotIndex).IdObject
        
        Call UserReciveObjFromGB(UserIndex, CInt(SlotIndex), Quantity, Box, GuildIndex)
        
        If ObjData(ObjIndex).Log = 1 Then
            Call LogDesarrollo(UserList(UserIndex).Name & " retiró del Guildbank de " & GuildList(GuildIndex).Name & " la cantidad " & Quantity & " " & _
                ObjData(ObjIndex).Name & "[" & ObjIndex & "]")
        End If
    End If
   

ErrHandler:

End Sub


Sub UserReciveObjFromGB(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, ByVal Quantity As Integer, ByVal Box As Integer, ByVal GuildIndex As Integer)
On Error GoTo ErrHandler
  

Dim Slot As Integer
Dim ObjectIndex As Integer

With UserList(UserIndex)
    If GuildList(GuildIndex).Bank(ObjIndex).Amount <= 0 Then Exit Sub
    
    ObjectIndex = GuildList(GuildIndex).Bank(ObjIndex).IdObject
    
    '¿Ya tiene un objeto de este tipo?
    Slot = 1
    Do Until .Invent.Object(Slot).ObjIndex = ObjectIndex And _
       .Invent.Object(Slot).Amount + Quantity <= MAX_INVENTORY_OBJS
        
        Slot = Slot + 1
        If Slot > .CurrentInventorySlots Then
            Exit Do
        End If
    Loop
    
    'Sino se fija por un slot vacio
    If Slot > .CurrentInventorySlots Then
        Slot = 1
        Do Until .Invent.Object(Slot).ObjIndex = 0
            Slot = Slot + 1

            If Slot > .CurrentInventorySlots Then
                Call WriteConsoleMsg(UserIndex, "No podés tener mas objetos.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        Loop
        .Invent.NroItems = .Invent.NroItems + 1
    End If
    
    If .Invent.Object(Slot).Amount + Quantity <= MAX_INVENTORY_OBJS Then
        .Invent.Object(Slot).ObjIndex = ObjectIndex
        .Invent.Object(Slot).Amount = .Invent.Object(Slot).Amount + Quantity
        
        Call WithdrawItemFromGB(UserIndex, CByte(ObjIndex), Quantity, Box, GuildIndex)
        
        Call UpdateUserInv(False, UserIndex, Slot)
    Else
        Call WriteConsoleMsg(UserIndex, "No podés tener mas objetos.", FontTypeNames.FONTTYPE_INFO)
    End If
End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UserReciveObjFromGB de modGuild_Functions.bas")
End Sub

Sub WithdrawItemFromGB(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Quantity As Integer, ByVal Box As Integer, ByVal GuildIndex As Integer)
On Error GoTo ErrHandler

    Dim ObjIndex As Integer, I As Integer

    With GuildList(GuildIndex)
        ObjIndex = .Bank(Slot).IdObject
    
        .Bank(Slot).Amount = .Bank(Slot).Amount - Quantity
        
        If .Bank(Slot).Amount <= 0 Then
            .Bank(Slot).IdObject = 0
            .Bank(Slot).Amount = 0
        End If
        
        For I = 1 To GuildLastMemberOnline(GuildIndex)
            With GuildList(GuildIndex).OnlineMembers(I)
                If UserList(.MemberUserIndex).ID = .IdUser Then
                    Call UpdateGuildBankInv(False, .MemberUserIndex, Slot, GuildIndex)
                End If
            End With
        Next I
        
    End With
        
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WithdrawItemFromGB de modBanco.bas")
End Sub

Sub UpdateGuildBankInv(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal GuildIndex As Integer)
On Error GoTo ErrHandler
  

    Dim LoopC As Long
    Dim ObjIndex As Integer
    Dim Box As Integer
    Dim Amount As Integer
    Dim CanUse As Boolean
    
    With UserList(UserIndex)
        'Actualiza un solo slot
        If Not UpdateAll Then
            'Actualiza el inventario
            ObjIndex = GuildList(GuildIndex).Bank(Slot).IdObject
            Box = GuildList(GuildIndex).Bank(Slot).Box
            If ObjIndex > 0 Then
                Amount = GuildList(GuildIndex).Bank(Slot).Amount
                CanUse = General.checkCanUseItem(UserIndex, ObjIndex)
            End If
            Call WriteGuildBankChangeSlot(UserIndex, Slot, ObjIndex, Amount, Box, CanUse)
        Else
            ' Limpio todos en el cliente
            Call WriteGuildBankChangeSlot(UserIndex, 0, 0, 0, 0, True)
            
            'Actualiza todos los slots
            Call WriteGuildBankList(UserIndex)
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateBanUserInv de modBanco.bas")
End Sub

Sub UserDepositItemInGuildBank(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Quantity As Integer, ByVal Box As Integer, ByVal GuildIndex As Integer)
On Error GoTo ErrHandler

    With UserList(UserIndex)

        'Dead people can't Deposit
        If .flags.Muerto = 1 Then
            Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!!", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        'User deposita el item del slot
        Call UserDepositItemGB(UserIndex, Slot, Quantity, Box, GuildIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HandleBankDeposit de Protocol.bas")
End Sub


Sub UserDepositItemGB(ByVal UserIndex As Integer, ByVal SlotIndex As Integer, ByVal Quantity As Integer, ByVal Box As Integer, ByVal GuildIndex As Integer)

On Error GoTo ErrHandler

    Dim ObjIndex As Integer
    
    With UserList(UserIndex)
        If .Invent.Object(SlotIndex).Amount > 0 And Quantity > 0 Then
        
            If Quantity > .Invent.Object(SlotIndex).Amount Then _
                Quantity = .Invent.Object(SlotIndex).Amount
            
            ObjIndex = .Invent.Object(SlotIndex).ObjIndex
            
            'Agregamos el obj que deposita al banco
            Call UserDepositObjInGB(UserIndex, CInt(SlotIndex), Quantity, GuildIndex)
            
            If ObjData(ObjIndex).Log = 1 Then
                Call LogDesarrollo(.Name & " depositó en Guildbank de " & GuildList(GuildIndex).Name & " la cantidad " & Quantity & " " & _
                    ObjData(ObjIndex).Name & "[" & ObjIndex & "]")
            End If
        End If
    End With
    
ErrHandler:
End Sub

Sub UserDepositObjInGB(ByVal UserIndex As Integer, ByVal SlotIndex As Integer, ByVal Quantity As Integer, ByVal GuildIndex As Integer)
On Error GoTo ErrHandler
  

    Dim Slot As Integer
    Dim obji As Integer
    Dim I As Integer
    
    If Quantity < 1 Then Exit Sub
    
    With UserList(UserIndex)
        obji = .Invent.Object(SlotIndex).ObjIndex
        
        '¿Ya tiene un objeto de este tipo?
        Slot = 1
        Do Until GuildList(GuildIndex).Bank(Slot).IdObject = obji And _
            GuildList(GuildIndex).Bank(Slot).Amount + Quantity <= MAX_INVENTORY_OBJS
            Slot = Slot + 1
            
            If Slot > GuildConfiguration.BankSlotQty Then
                Exit Do
            End If
        Loop
        
        'Sino se fija por un slot vacio antes del slot devuelto
        If Slot > GuildConfiguration.BankSlotQty Then
            Slot = 1
            Do Until GuildList(GuildIndex).Bank(Slot).IdObject = 0
                Slot = Slot + 1
                ' aca explota
                If Slot > GuildConfiguration.BankSlotQty Then
                    Call WriteConsoleMsg(UserIndex, "No tienes mas espacio en el banco!!", FontTypeNames.FONTTYPE_INFO)
                    Exit Sub
                End If
            Loop
        End If
        
        If Slot <= GuildConfiguration.BankSlotQty Then 'Slot valido
            'Mete el obj en el slot
            If GuildList(GuildIndex).Bank(Slot).Amount + Quantity <= MAX_INVENTORY_OBJS Then
                
                'Menor que MAX_INV_OBJS
                GuildList(GuildIndex).Bank(Slot).IdObject = obji
                GuildList(GuildIndex).Bank(Slot).Amount = GuildList(GuildIndex).Bank(Slot).Amount + Quantity
                
                Call QuitarUserInvItem(UserIndex, CByte(SlotIndex), Quantity)
                
                For I = 1 To GuildLastMemberOnline(GuildIndex)
                    With GuildList(GuildIndex).OnlineMembers(I)
                        If UserList(.MemberUserIndex).ID = .IdUser Then
                            Call UpdateGuildBankInv(False, .MemberUserIndex, Slot, GuildIndex)
                        End If
                    End With
                Next I
                
            Else
                Call WriteConsoleMsg(UserIndex, "El banco no puede cargar tantos objetos.", FontTypeNames.FONTTYPE_INFO)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UserDepositObjInGB de modBanco.bas")
End Sub


Public Function GetMemberIndexOf(ByVal UserIndex As Integer) As Integer
On Error GoTo ErrHandler

    Dim I As Integer, IndexMember As Integer, GuildIndex As Integer
    
    GuildIndex = UserList(UserIndex).Guild.GuildIndex
        
    For I = 1 To GuildList(GuildIndex).MemberCount
        If GuildList(GuildIndex).Members(I).IdUser = UserList(UserIndex).ID Then
            GetMemberIndexOf = I
            Exit Function
        End If
    Next I
    
    GetMemberIndexOf = 0
    
    Exit Function
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetMemberIndexOf de modBanco.bas")
End Function


Public Sub GuildMemberAdd(ByVal GuildIndex As Long, ByVal MemberRequestIndex As Long, ByVal TargetRequestIndex As Integer, ByVal RoleId As Integer)
On Error GoTo ErrHandler

    Dim I  As Integer
    
    Call GuildMemberAddDB(GuildList(GuildIndex).IdGuild, UserList(MemberRequestIndex).ID, UserList(TargetRequestIndex).ID, RoleId)

    UserList(TargetRequestIndex).Guild.IdGuild = GuildList(GuildIndex).IdGuild
    UserList(TargetRequestIndex).Guild.GuildIndex = GuildIndex
    UserList(TargetRequestIndex).Guild.GuildMemberIndex = GuildList(GuildIndex).MemberCount
    
    Call WriteGuildInfo(TargetRequestIndex)
    Call WriteGuildRolesList(TargetRequestIndex)
    Call WriteGuildMembersList(TargetRequestIndex)
    Call WriteGuildBankList(TargetRequestIndex)

    Call AddOnlineMember(TargetRequestIndex)
    
    Call NotifyMemberJoin(TargetRequestIndex)
    
    Call RefreshCharStatus(TargetRequestIndex, False)
    
    With GuildList(GuildIndex)
        For I = 1 To UBound(.OnlineMembers)
            Call WriteGuildMembersList(.OnlineMembers(I).MemberUserIndex)
        Next I
    End With
    
    Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberAdd de modGuild_Functions.bas")
End Sub


Public Sub GuildMemberKick(ByVal GuildIndex As Long, ByVal UserId As Long)
On Error GoTo ErrHandler
    
    Dim I As Integer, Size As Integer, KickedIndex As Integer, ExMemberIndex As Integer
    Dim Flag As Boolean
    Dim KickedName As String

    Call GuildMemberDeleteDB(GuildList(GuildIndex).IdGuild, UserId)
    
    Flag = False
    Size = GuildList(GuildIndex).MemberCount - 1
    
    If GuildList(GuildIndex).IdRightHand = UserId Then
        GuildList(GuildIndex).IdRightHand = 0
    End If
    
    For I = 1 To GuildList(GuildIndex).MemberCount
        If GuildList(GuildIndex).Members(I).IdUser = UserId Then
            Flag = True
            KickedName = GuildList(GuildIndex).Members(I).NameUser
        End If
        
        If Flag = True And I > 1 And I <= Size Then
            GuildList(GuildIndex).Members(I) = GuildList(GuildIndex).Members(I + 1)
        End If
    Next I
    
    ReDim Preserve GuildList(GuildIndex).Members(1 To Size) As GuildMemberType
    GuildList(GuildIndex).MemberCount = Size
    
    ' if he's online when he's kicked out
    KickedIndex = NameIndex(KickedName)
    If KickedIndex > 0 Then
        Call RemoveOnlineMember(KickedIndex)
        UserList(KickedIndex).Guild.IdGuild = 0
        UserList(KickedIndex).Guild.GuildMemberIndex = 0
        
        Call WriteConsoleMsg(KickedIndex, "Has sido expulsado del clan ", FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
        Call WriteGuildMemberKicked(KickedIndex)
        Call RefreshCharStatus(KickedIndex, False)
    End If
    
    ' notify
    For I = 1 To GuildLastMemberOnline(GuildIndex)
        With GuildList(GuildIndex).OnlineMembers(I)
            If UserList(.MemberUserIndex).ID = .IdUser Then
                Call WriteGuildMembersList(.MemberUserIndex)
                Call WriteGuildInfo(.MemberUserIndex)
                ' agregar el caso de expulsion a member status change
                'Call WriteGuildMemberStatusChange(.MemberUserIndex, .MemberUserIndex, eChangeMember.OnlineChange, 0, 0)
                Call WriteConsoleMsg(.MemberUserIndex, KickedName & " ha sido expulsado", FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
            End If
        End With
    Next I
    
    Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberKick de modGuild_Functions.bas")
End Sub

Public Sub GuildMemberUpdate(ByVal GuildIndex As Long, ByVal MemberRequestIndex As Long, ByVal TargetRequestIndex As Integer, ByVal RolMemberIndex As Integer, ByVal AcuContrubution As Long)
On Error GoTo ErrHandler

    Dim I As Integer
    Dim LastRole As Integer
    
    Call GuildMemberUpdateDB(GuildList(GuildIndex).IdGuild, UserList(MemberRequestIndex).ID, UserList(TargetRequestIndex).ID, GuildList(GuildIndex).Roles(RolMemberIndex).IdRole, AcuContrubution)

    For I = 1 To UBound(GuildList(GuildIndex).Members)
    
        If GuildList(GuildIndex).Members(I).IdUser = UserList(TargetRequestIndex).ID Then
            
            GuildList(GuildIndex).Members(I).RoleAssignedBy = UserList(MemberRequestIndex).ID
            LastRole = GuildList(GuildIndex).Members(I).IdRole
            GuildList(GuildIndex).Members(I).IdRole = GuildList(GuildIndex).Roles(RolMemberIndex).IdRole
            GuildList(GuildIndex).Members(I).ContributionEarner = AcuContrubution
            
            UserList(TargetRequestIndex).Guild.IdGuild = GuildList(GuildIndex).IdGuild
            Exit Sub
        End If
    Next I
    
    'TODO notificar a miembros si cambia de rol?
    If LastRole <> GuildList(GuildIndex).Members(I).IdRole Then
    
    End If
    
    Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberUpdate de modGuild_Functions.bas")
End Sub


Public Function GetGuildRoleId(ByVal GuildIndex As Integer, ByVal UserIndex As Integer)
On Error GoTo ErrHandler
    
    If GuildIndex > 0 And UserList(UserIndex).Guild.GuildMemberIndex > 0 Then
        GetGuildRoleId = GuildList(GuildIndex).Members(UserList(UserIndex).Guild.GuildMemberIndex).IdRole
    End If
    
    Exit Function
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetGuildRoleId de modGuild_Functions.bas")
End Function


Public Function ChangeUserRole(ByVal GuildIndex As Integer, ByVal UserId As Long, ByVal UserRole As Integer, ByVal AssignedBy As Long)
      
      Dim I As Integer
      
      With GuildList(GuildIndex)
      
        For I = 1 To .MemberCount
            If .Members(I).IdUser = UserId Then
                .Members(I).IdRole = UserRole
                .Members(I).RoleAssignedBy = AssignedBy
                .Members(I).IsDirty = True
                Exit Function
            End If
        Next I
      
      End With

End Function


Public Sub GuildMemberLeave(ByVal GuildIndex As Long, ByVal UserId As Long, ByVal UserIndex As Integer)
On Error GoTo ErrHandler
    
    Dim I As Integer, NewGuildSize As Integer, KickedIndex As Integer, ExMemberIndex As Integer
    Dim Found As Boolean
    Dim KickedName As String
    

    'Found = False
    'NewGuildSize = GuildList(GuildIndex).MemberCount - 1
    
    ' Get the name of the user that will be kicked
    For I = 1 To GuildList(GuildIndex).MemberCount
        If GuildList(GuildIndex).Members(I).IdUser = UserId Then
            Found = True
            KickedName = GuildList(GuildIndex).Members(I).NameUser
        End If
        If Found = True And I < GuildList(GuildIndex).MemberCount Then
            GuildList(GuildIndex).Members(I) = GuildList(GuildIndex).Members(I + 1)
        End If
    Next I
    
    ' Resize the member's array
    GuildList(GuildIndex).MemberCount = GuildList(GuildIndex).MemberCount - 1
    ReDim Preserve GuildList(GuildIndex).Members(1 To GuildList(GuildIndex).MemberCount) As GuildMemberType
    
    ' Remove the member from the database
    Call GuildMemberDeleteDB(GuildList(GuildIndex).IdGuild, UserId)
    
    'If NewGuildSize < 1 Then Exit Sub
    
    'ReDim Preserve GuildList(GuildIndex).Members(1 To NewGuildSize) As GuildMemberType
    'GuildList(GuildIndex).MemberCount = NewGuildSize
    

    'KickedIndex =
    
    If UserIndex = 0 Then UserIndex = GetUserIndexFromUserId(UserId)

    'KickedIndex = NameIndex(KickedName)
    If UserIndex > 0 Then
    'If KickedIndex > 0 Then
        Call RemoveOnlineMember(UserIndex)
        Call ResetGuildInfo(UserIndex)
        Call WriteConsoleMsg(UserIndex, "Has salido del clan ", FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
        Call WriteGuildMemberKicked(UserIndex)
        Call RefreshCharStatus(UserIndex, False)
    End If
    
    Dim TempMemberIndex As Integer
    'For I = 1 To GuildLastMemberOnline(GuildIndex)

    'Next I
    
    ' notify
    For I = 1 To GuildLastMemberOnline(GuildIndex)
    
        ' Reassign the Member Index of the online members. This value is for easlily identify a member in the list of members
        TempMemberIndex = GuildList(GuildIndex).OnlineMembers(I).MemberUserIndex
        UserList(TempMemberIndex).Guild.GuildMemberIndex = I
        
        With GuildList(GuildIndex).OnlineMembers(I)
            If UserList(.MemberUserIndex).ID = .IdUser Then
                Call WriteGuildMembersList(.MemberUserIndex)
                Call WriteConsoleMsg(.MemberUserIndex, KickedName & " ha salido del clan", FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
            End If
        End With
    Next I
    
    Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberLeave de modGuild_Functions.bas")
End Sub

Public Sub GuildMemberRemove(ByVal GuildIndex As Integer, ByVal MemberId As Long)

On Error GoTo ErrHandler
    Dim CurrentLeaderId As Long
    Dim CurrentRightHandId As Long
    Dim UserIndex As Integer
    Dim NewLeaderId As Long
    Dim I As Integer
        
    CurrentLeaderId = GuildList(GuildIndex).IdLeader
    CurrentRightHandId = GuildList(GuildIndex).IdRightHand
    
    If CurrentLeaderId = MemberId Then

        ' If there's a righthand in the guild, he will become the new leader
        If CurrentRightHandId > 0 Then
            NewLeaderId = CurrentRightHandId
        Else
            ' If the leader was not the
            If GuildList(GuildIndex).MemberCount > 1 Then
                ' Pick the next available member other than the leader
                For I = 1 To GuildList(GuildIndex).MemberCount
                    If GuildList(GuildIndex).Members(I).IdUser <> CurrentLeaderId Then
                        NewLeaderId = GuildList(GuildIndex).Members(I).IdUser
                        Exit For
                    End If
                Next I
            End If
        End If
        
        ' If we couldn't find a new leader, then let's leave the previous one
        If NewLeaderId = 0 Then
            NewLeaderId = CurrentLeaderId
        End If
        
         ' Clean the right hand role
        GuildList(GuildIndex).IdLeader = NewLeaderId
        GuildList(GuildIndex).IdRightHand = 0
        
        ' Is the new leader online?
        Dim NewLeaderIndex As Integer
        Dim UserName As String
        Dim RoleName As String
        Dim Message As String
        Dim RoleId As Integer
        
        NewLeaderIndex = GetUserIndexFromUserId(GuildList(GuildIndex).IdLeader)
        
        ' Is user online?
        If NewLeaderIndex > 0 Then
            UserList(NewLeaderIndex).Guild.IdGuild = GuildList(GuildIndex).IdGuild
            UserList(NewLeaderIndex).Guild.GuildIndex = GuildIndex
            UserList(NewLeaderIndex).Guild.GuildMemberIndex = GetMemberIndexOf(NewLeaderIndex)
            UserList(NewLeaderIndex).Guild.RoleId = ID_ROLE_LEADER
            Call WriteGuildInfo(NewLeaderIndex)
            UserName = UserList(NewLeaderIndex).Name
            RoleId = UserList(NewLeaderIndex).Guild.RoleId
        Else
            For I = 1 To GuildList(GuildIndex).MemberCount
                If GuildList(GuildIndex).Members(I).IdUser = GuildList(GuildIndex).IdLeader Then
                    UserName = GuildList(GuildIndex).Members(I).NameUser
                    RoleId = GuildList(GuildIndex).Members(I).IdRole
                End If
            Next I
        End If
        
        RoleName = GuildList(GuildIndex).Roles(ID_ROLE_LEADER).RoleName
        
        ' Assign the leader role to the current righthand
        Call modGuild_DB.AssignRoleFromDB(CurrentLeaderId, GuildList(GuildIndex).IdGuild, NewLeaderId, ID_ROLE_LEADER)
        Call modGuild_Functions.ChangeUserRole(GuildIndex, NewLeaderId, ID_ROLE_LEADER, CurrentLeaderId)
        
        ' Update guild leadership again
        Call UpdateGuildLeadership(GuildList(GuildIndex).IdGuild, NewLeaderId, GuildList(GuildIndex).IdRightHand)
        
        For I = 1 To UBound(GuildList(GuildIndex).OnlineMembers)
            Message = UserName & " ha sido cambiado al rol " & RoleName & "."
            If GuildList(GuildIndex).OnlineMembers(I).IdUser = NewLeaderId Then
                'affected user is online, update his info
                Message = "Has sido cambiado al rol " & RoleName & "."
            End If
            Call WriteGuildMemberStatusChange(GuildList(GuildIndex).OnlineMembers(I).MemberUserIndex, NewLeaderId, eChangeMember.RoleChange, RoleId, 0)
            're-send guild info at all members
            Call WriteGuildInfo(GuildList(GuildIndex).OnlineMembers(I).MemberUserIndex)
            If NewLeaderIndex > 0 Then
                If UserList(NewLeaderIndex).Guild.RoleId = ID_ROLE_LEADER Then
                    Call WriteConsoleMsg(GuildList(GuildIndex).OnlineMembers(I).MemberUserIndex, Message, FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
                End If
            End If
        Next I
    End If
    
    ' right hand leave
    If CurrentRightHandId = MemberId Then
        GuildList(GuildIndex).IdRightHand = 0
        For I = 1 To UBound(GuildList(GuildIndex).OnlineMembers)
            'updated info of leader if is online
            If GuildList(GuildIndex).OnlineMembers(I).IdUser = GuildList(GuildIndex).IdLeader Then
                Call WriteGuildInfo(GuildList(GuildIndex).OnlineMembers(I).MemberUserIndex)
            End If
        Next I
    End If

    ' Expell the old member
    Call GuildMemberLeave(GuildIndex, MemberId, 0)
    
    ' notify all the members again
    For I = 1 To GuildLastMemberOnline(GuildIndex)
        With GuildList(GuildIndex).OnlineMembers(I)
            'If UserList(.MemberUserIndex).ID = .IdUser Then
                Call WriteGuildMembersList(.MemberUserIndex)
            'End If
        End With
    Next I
    
    GuildList(GuildIndex).IsDirty = True
        
    Exit Sub
ErrHandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuildMemberRemove de modGuilds.bas")
End Sub

Public Sub SendToDiosesYclan(ByVal GuildIndex As Integer, ByRef sndData As String, Optional ByVal IsUrgent As Boolean = False)
On Error GoTo ErrHandler
  
    
    ' Send to members
    Call SendToGuildMembers(GuildIndex, sndData, IsUrgent)
    ' Send to admins
    Call SendToOnlineAdmins(GuildIndex, sndData, IsUrgent)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendToDiosesYclan de modGuilds.bas")
End Sub

Public Sub SendToGuildMembers(ByVal GuildIndex As Integer, ByRef sndData As String, Optional ByVal IsUrgent As Boolean = False)
On Error GoTo ErrHandler

    Dim I As Integer
    Dim UserIndex As Integer
    
    For I = 1 To UBound(GuildList(GuildIndex).OnlineMembers)
        UserIndex = GuildList(GuildIndex).OnlineMembers(I).MemberUserIndex
        
        If (UserList(UserIndex).ConnIDValida) Then
            'Call SendData(ToUser, UserIndex, sndData)
            TCP.Send UserIndex, IsUrgent
        End If
    Next I
        
    Exit Sub
    
ErrHandler:
End Sub

Private Sub SendToOnlineAdmins(ByVal GuildIndex As Integer, ByRef sndData As String, Optional ByVal IsUrgent As Boolean = False)
On Error GoTo ErrHandler

    ' TODO: Add a way for administrators to listen to messages sent by other guilds.
    ' This should work in a way that when the admin requests listening on a given guild
    ' a list of "listening" admins should be populated on the guild, and then send the
    ' messages to them also.
    
    Exit Sub
    
ErrHandler:
End Sub
Public Sub NotifyMemberJoin(ByVal UserIndex As Long)
    Dim I As Integer, GuildIndex As Integer
    Dim Message As String
    
    If UserList(UserIndex).Guild.IdGuild <= 0 Then Exit Sub
    
    GuildIndex = UserList(UserIndex).Guild.GuildIndex
    
    For I = 1 To GuildLastMemberOnline(GuildIndex)
        With GuildList(GuildIndex).OnlineMembers(I)
                Message = UserList(UserIndex).Name & " se unio al clan."
                Call WriteGuildMemberStatusChange(.MemberUserIndex, UserList(UserIndex).ID, eChangeMember.OnlineChange, 1, 0)
            
            If .MemberUserIndex <> UserIndex Then
                Call WriteConsoleMsg(.MemberUserIndex, Message, FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
            Else
                Call WriteConsoleMsg(.MemberUserIndex, "Te has unido al clan " & GuildList(GuildIndex).Name, FontTypeNames.FONTTYPE_GUILD, eMessageType.Guild)
            End If
        End With
    Next I
    
    Exit Sub

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function NotifyMembers de modGuild_Functions.bas")
End Sub
