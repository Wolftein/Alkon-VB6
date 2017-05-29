Attribute VB_Name = "modBanco"
'**************************************************************
' modBanco.bas - Handles the character's bank accounts.
'
' Implemented by Kevin Birmingham (NEB)
' kbneb@hotmail.com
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

Sub IniciarDeposito(ByVal userIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

'Hacemos un Update del inventario del usuario
Call UpdateBanUserInv(True, userIndex, 0)
'Actualizamos el dinero
Call WriteUpdateUserStats(userIndex)
'Mostramos la ventana pa' comerciar y ver ladear la osamenta. jajaja
Call WriteBankInit(userIndex)
UserList(userIndex).flags.Comerciando = TRADING_BANK

ErrHandler:

End Sub

Sub UpdateBanUserInv(ByVal UpdateAll As Boolean, ByVal userIndex As Integer, ByVal Slot As Byte)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim LoopC As Long
    Dim objIndex As Integer
    Dim Amount As Integer
    Dim canUse As Boolean
    
    With UserList(userIndex)
        'Actualiza un solo slot
        If Not UpdateAll Then
            'Actualiza el inventario
            objIndex = .BancoInvent.Object(Slot).objIndex
            If objIndex > 0 Then
                Amount = .BancoInvent.Object(Slot).Amount
                canUse = General.checkCanUseItem(userIndex, objIndex)
            End If
            Call WriteChangeBankSlot(userIndex, Slot, objIndex, Amount, canUse)
        Else
            ' Limpio todos en el cliente
            Call WriteChangeBankSlot(userIndex, 0, 0, 0, True)
            
            'Actualiza todos los slots
            For LoopC = 1 To MAX_BANCOINVENTORY_SLOTS
                
                objIndex = .BancoInvent.Object(LoopC).objIndex
                canUse = General.checkCanUseItem(userIndex, objIndex)
                If objIndex > 0 Then
                    Call WriteChangeBankSlot(userIndex, CByte(LoopC), objIndex, .BancoInvent.Object(LoopC).Amount, canUse)
                End If
            Next LoopC
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateBanUserInv de modBanco.bas")
End Sub

Sub UserRetiraItem(ByVal userIndex As Integer, ByVal SlotIndex As Integer, ByVal Cantidad As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim objIndex As Integer

    If Cantidad < 1 Then Exit Sub
    
    Call WriteUpdateUserStats(userIndex)

    If UserList(userIndex).BancoInvent.Object(SlotIndex).Amount > 0 Then
    
        If Cantidad > UserList(userIndex).BancoInvent.Object(SlotIndex).Amount Then _
            Cantidad = UserList(userIndex).BancoInvent.Object(SlotIndex).Amount
            
        objIndex = UserList(userIndex).BancoInvent.Object(SlotIndex).objIndex
        
        'Agregamos el obj que compro al inventario
        Call UserReciveObj(userIndex, CInt(SlotIndex), Cantidad)
        
        If ObjData(objIndex).Log = 1 Then
            Call LogDesarrollo(UserList(userIndex).Name & " retiró " & Cantidad & " " & _
                ObjData(objIndex).Name & "[" & objIndex & "]")
        End If
    End If
    
    'Actualizamos la ventana de comercio
    'Call UpdateVentanaBanco(UserIndex)

ErrHandler:

End Sub

Sub UserReciveObj(ByVal userIndex As Integer, ByVal objIndex As Integer, ByVal Cantidad As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

Dim Slot As Integer
Dim obji As Integer

With UserList(userIndex)
    If .BancoInvent.Object(objIndex).Amount <= 0 Then Exit Sub
    
    obji = .BancoInvent.Object(objIndex).objIndex
    
    
    '¿Ya tiene un objeto de este tipo?
    Slot = 1
    Do Until .Invent.Object(Slot).objIndex = obji And _
       .Invent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS
        
        Slot = Slot + 1
        If Slot > .CurrentInventorySlots Then
            Exit Do
        End If
    Loop
    
    'Sino se fija por un slot vacio
    If Slot > .CurrentInventorySlots Then
        Slot = 1
        Do Until .Invent.Object(Slot).objIndex = 0
            Slot = Slot + 1

            If Slot > .CurrentInventorySlots Then
                Call WriteConsoleMsg(userIndex, "No podés tener mas objetos.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        Loop
        .Invent.NroItems = .Invent.NroItems + 1
    End If
    
    'Mete el obj en el slot
    If .Invent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS Then
        'Menor que MAX_INV_OBJS
        .Invent.Object(Slot).objIndex = obji
        .Invent.Object(Slot).Amount = .Invent.Object(Slot).Amount + Cantidad
        
        Call QuitarBancoInvItem(userIndex, CByte(objIndex), Cantidad)
        Call UpdateUserInv(False, userIndex, Slot)
    Else
        Call WriteConsoleMsg(userIndex, "No podés tener mas objetos.", FontTypeNames.FONTTYPE_INFO)
    End If
End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UserReciveObj de modBanco.bas")
End Sub

Sub QuitarBancoInvItem(ByVal userIndex As Integer, ByVal Slot As Byte, ByVal Cantidad As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

Dim objIndex As Integer

With UserList(userIndex)
    objIndex = .BancoInvent.Object(Slot).objIndex

    'Quita un Obj
    .BancoInvent.Object(Slot).Amount = .BancoInvent.Object(Slot).Amount - Cantidad
    
    If .BancoInvent.Object(Slot).Amount <= 0 Then
        .BancoInvent.NroItems = .BancoInvent.NroItems - 1
        .BancoInvent.Object(Slot).objIndex = 0
        .BancoInvent.Object(Slot).Amount = 0
    End If
    
    Call UpdateBanUserInv(False, userIndex, Slot)
End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub QuitarBancoInvItem de modBanco.bas")
End Sub

Sub UpdateVentanaBanco(ByVal userIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Call WriteBankOK(userIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateVentanaBanco de modBanco.bas")
End Sub

Sub UserDepositaItem(ByVal userIndex As Integer, ByVal SlotIndex As Integer, ByVal Cantidad As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim objIndex As Integer
    
    If UserList(userIndex).flags.DueloIndex > 0 Then
        If DuelData.Duelo(UserList(userIndex).flags.DueloIndex).Drop Then
            Call WriteConsoleMsg(userIndex, "No puedes depositar objetos mientras tienes una petición de duelo por drop.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
    End If
    
    With UserList(userIndex)
        If .Invent.Object(SlotIndex).Amount > 0 And Cantidad > 0 Then
        
            If Cantidad > .Invent.Object(SlotIndex).Amount Then _
                Cantidad = .Invent.Object(SlotIndex).Amount
            
            objIndex = .Invent.Object(SlotIndex).objIndex
            
            'Agregamos el obj que deposita al banco
            Call UserDejaObj(userIndex, CInt(SlotIndex), Cantidad)
            
            If ObjData(objIndex).Log = 1 Then
                Call LogDesarrollo(.Name & " depositó " & Cantidad & " " & _
                    ObjData(objIndex).Name & "[" & objIndex & "]")
            End If
        End If
    End With
    
    'Actualizamos la ventana del banco
    'Call UpdateVentanaBanco(UserIndex)
ErrHandler:
End Sub

Sub UserDejaObj(ByVal userIndex As Integer, ByVal objIndex As Integer, ByVal Cantidad As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Integer
    Dim obji As Integer
    
    If Cantidad < 1 Then Exit Sub
    
    With UserList(userIndex)
        obji = .Invent.Object(objIndex).objIndex
        
        '¿Ya tiene un objeto de este tipo?
        Slot = 1
        Do Until .BancoInvent.Object(Slot).objIndex = obji And _
            .BancoInvent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS
            Slot = Slot + 1
            
            If Slot > MAX_BANCOINVENTORY_SLOTS Then
                Exit Do
            End If
        Loop
        
        'Sino se fija por un slot vacio antes del slot devuelto
        If Slot > MAX_BANCOINVENTORY_SLOTS Then
            Slot = 1
            Do Until .BancoInvent.Object(Slot).objIndex = 0
                Slot = Slot + 1
                
                If Slot > MAX_BANCOINVENTORY_SLOTS Then
                    Call WriteConsoleMsg(userIndex, "No tienes mas espacio en el banco!!", FontTypeNames.FONTTYPE_INFO)
                    Exit Sub
                End If
            Loop
            
            .BancoInvent.NroItems = .BancoInvent.NroItems + 1
        End If
        
        If Slot <= MAX_BANCOINVENTORY_SLOTS Then 'Slot valido
            'Mete el obj en el slot
            If .BancoInvent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS Then
                
                'Menor que MAX_INV_OBJS
                .BancoInvent.Object(Slot).objIndex = obji
                .BancoInvent.Object(Slot).Amount = .BancoInvent.Object(Slot).Amount + Cantidad
                
                Call QuitarUserInvItem(userIndex, CByte(objIndex), Cantidad)
                Call UpdateBanUserInv(False, userIndex, Slot)
            Else
                Call WriteConsoleMsg(userIndex, "El banco no puede cargar tantos objetos.", FontTypeNames.FONTTYPE_INFO)
            End If
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UserDejaObj de modBanco.bas")
End Sub

Sub SendUserBovedaTxt(ByVal sendIndex As Integer, ByVal userIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

On Error Resume Next
Dim j As Integer

Call WriteConsoleMsg(sendIndex, UserList(userIndex).Name, FontTypeNames.FONTTYPE_INFO)
Call WriteConsoleMsg(sendIndex, "Tiene " & UserList(userIndex).BancoInvent.NroItems & " objetos.", FontTypeNames.FONTTYPE_INFO)

For j = 1 To MAX_BANCOINVENTORY_SLOTS
    If UserList(userIndex).BancoInvent.Object(j).objIndex > 0 Then
        Call WriteConsoleMsg(sendIndex, "Objeto " & j & " " & ObjData(UserList(userIndex).BancoInvent.Object(j).objIndex).Name & " Cantidad:" & UserList(userIndex).BancoInvent.Object(j).Amount, FontTypeNames.FONTTYPE_INFO)
    End If
Next

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserBovedaTxt de modBanco.bas")
End Sub

Sub SendUserBovedaTxtFromChar(ByVal sendIndex As Integer, ByVal charName As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim j As Integer
    Dim CharFile As String, Tmp As String
    Dim ObjInd As Long, ObjCant As Long
    
#If USE_DB = 1 Then
    Dim userID As Long
    userID = GetUserID(charName)
    
    If userID <> 0 Then
        Call SendUserBovedaTxtFromDB(sendIndex, userID, charName)
#Else
    CharFile = CharPath & charName & ".chr"
    If FileExist(CharFile, vbNormal) Then
        Call WriteConsoleMsg(sendIndex, "Items en bóveda de " & charName, FontTypeNames.FONTTYPE_INFO)
        Call WriteConsoleMsg(sendIndex, "Tiene " & GetVar(CharFile, "BancoInventory", "CantidadItems") & " objetos.", FontTypeNames.FONTTYPE_INFO)
        For j = 1 To MAX_BANCOINVENTORY_SLOTS
            Tmp = GetVar(CharFile, "BancoInventory", "Obj" & j)
            ObjInd = ReadField(1, Tmp, Asc("-"))
            ObjCant = ReadField(2, Tmp, Asc("-"))
            If ObjInd > 0 Then
                Call WriteConsoleMsg(sendIndex, "Objeto " & j & " " & ObjData(ObjInd).Name & " Cantidad:" & ObjCant, FontTypeNames.FONTTYPE_INFO)
            End If
        Next
#End If
    Else
        Call WriteConsoleMsg(sendIndex, "Usuario inexistente: " & charName, FontTypeNames.FONTTYPE_INFO)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendUserBovedaTxtFromChar de modBanco.bas")
End Sub

Public Sub MoveBankItem(ByVal userIndex As Integer, ByVal nOriginalSlot As Integer, ByVal nNewSlot As Integer)
'***************************************************
'Author: D'Artagnan
'Last Modification: 07/08/2014
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim previousObject As UserOBJ
    
    With UserList(userIndex)
        ' Save item in target slot.
        previousObject = .BancoInvent.Object(nNewSlot)
        
        ' Store dragged item in the target slot.
        .BancoInvent.Object(nNewSlot) = .BancoInvent.Object(nOriginalSlot)
        
        ' Store replaced item in the original slot (if any).
        .BancoInvent.Object(nOriginalSlot) = previousObject
    End With
    
    Call UpdateBanUserInv(False, userIndex, nOriginalSlot)
    Call UpdateBanUserInv(False, userIndex, nNewSlot)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MoveBankItem de modBanco.bas")
End Sub
