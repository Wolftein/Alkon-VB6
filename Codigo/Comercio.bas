Attribute VB_Name = "modSistemaComercio"
'*****************************************************
'Sistema de Comercio para Argentum Online
'Programado por Nacho (Integer)
'integer-x@hotmail.com
'*****************************************************

'**************************************************************************
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'(at your option) any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'**************************************************************************

Option Explicit

Enum eModoComercio
    Compra = 1
    Venta = 2
End Enum

Public Const REDUCTOR_PRECIOVENTA As Single = 1.5

''
' Makes a trade. (Buy or Sell)
'
' @param Modo The trade type (sell or buy)
' @param UserIndex Specifies the index of the user
' @param NpcIndex specifies the index of the npc
' @param Slot Specifies which slot are you trying to sell / buy
' @param Cantidad Specifies how many items in that slot are you trying to sell / buy
Public Sub Comercio(ByVal Modo As eModoComercio, ByVal userIndex As Integer, ByVal NpcIndex As Integer, ByVal Slot As Integer, ByVal Cantidad As Integer)
'*************************************************
'Author: Nacho (Integer)
'Last modified: 10/04/2015
'27/07/08 (MarKoxX) | New changes in the way of trading (now when you buy it rounds to ceil and when you sell it rounds to floor)
'  - 06/13/08 (NicoNZ)
'07/06/2010: ZaMa - Los objetos se loguean si superan la cantidad de 1k (antes era solo si eran 1k).
'10/04/2012: ZaMa - Muevo una conidición para que los sastres reales compren cualquier objeto real.
'10/04/2015: D'Artagnan - The "commerce" skill affects no longer the item price.
'*************************************************
On Error GoTo ErrHandler
  
    Dim Precio As Long
    Dim Objeto As Obj
    
    If Cantidad < 1 Or Slot < 1 Then Exit Sub
    
    If Modo = eModoComercio.Compra Then
        If Slot > MAX_INVENTORY_SLOTS Then
            Exit Sub
        ElseIf Cantidad > MAX_INVENTORY_OBJS Then
            Call SendData(SendTarget.ToAll, 0, PrepareMessageConsoleMsg(UserList(userIndex).Name & " ha sido baneado por el sistema anti-cheats.", FontTypeNames.FONTTYPE_FIGHT))
            Call LogBan(UserList(userIndex).Name, "Sistema Anti Cheats", "Intentar hackear el sistema de comercio. Quiso comprar demasiados ítems:" & Cantidad)
            UserList(userIndex).flags.Ban = 1
            Call WriteErrorMsg(userIndex, "Has sido baneado por el Sistema AntiCheat.")
            Call FlushBuffer(userIndex)
            Call CloseSocket(userIndex)
            Exit Sub
        ElseIf Not Npclist(NpcIndex).Invent.Object(Slot).Amount > 0 Then
            Exit Sub
        End If
        
        If Cantidad > Npclist(NpcIndex).Invent.Object(Slot).Amount Then Cantidad = Npclist(NpcIndex).Invent.Object(Slot).Amount
        
        Objeto.Amount = Cantidad
        Objeto.objIndex = Npclist(NpcIndex).Invent.Object(Slot).objIndex
        
        'El precio, cuando nos venden algo, lo tenemos que redondear para arriba.
        'Es decir, 1.1 = 2, por lo cual se hace de la siguiente forma Precio = Clng(PrecioFinal + 0.5) Siempre va a darte el proximo numero. O el "Techo" (MarKoxX)
        Precio = CLng((ObjData(Npclist(NpcIndex).Invent.Object(Slot).objIndex).Valor * Cantidad) + 0.5)

        If UserList(userIndex).Stats.GLD < Precio Then
            Call WriteConsoleMsg(userIndex, "No tienes suficiente dinero.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        If MeterItemEnInventario(userIndex, Objeto) = False Then
            'Call WriteConsoleMsg(UserIndex, "No puedes cargar mas objetos.", FontTypeNames.FONTTYPE_INFO)
            'Call WriteTradeOK(UserIndex)
            Exit Sub
        End If
        
        UserList(userIndex).Stats.GLD = UserList(userIndex).Stats.GLD - Precio
        
        Call QuitarNpcInvItem(NpcIndex, CByte(Slot), Cantidad)
        Call UpdateNpcInv(NpcIndex, CByte(Slot))
        
        'Bien, ahora logueo de ser necesario. Pablo (ToxicWaste) 07/09/07
        'Es un Objeto que tenemos que loguear?
        If ObjData(Objeto.objIndex).Log = 1 Then
            Call LogDesarrollo(UserList(userIndex).Name & " compró del NPC " & Objeto.Amount & " " & ObjData(Objeto.objIndex).Name)
        ElseIf Objeto.Amount >= 1000 Then 'Es mucha cantidad?
            'Si no es de los prohibidos de loguear, lo logueamos.
            If ObjData(Objeto.objIndex).NoLog <> 1 Then
                Call LogDesarrollo(UserList(userIndex).Name & " compró del NPC " & Objeto.Amount & " " & ObjData(Objeto.objIndex).Name)
            End If
        End If
        
        'Agregado para que no se vuelvan a vender las llaves si se recargan los .dat.
        If ObjData(Objeto.objIndex).OBJType = otLlaves Then
            Call WriteVar(DatPath & "NPCs.dat", "NPC" & Npclist(NpcIndex).Numero, "obj" & Slot, Objeto.objIndex & "-0")
            Call logVentaCasa(UserList(userIndex).Name & " compró " & ObjData(Objeto.objIndex).Name)
        End If
        
    ElseIf Modo = eModoComercio.Venta Then
        
        If Cantidad > UserList(userIndex).Invent.Object(Slot).Amount Then Cantidad = UserList(userIndex).Invent.Object(Slot).Amount
        
        Objeto.Amount = Cantidad
        Objeto.objIndex = UserList(userIndex).Invent.Object(Slot).objIndex
        
        If Objeto.objIndex = 0 Then
            Exit Sub
        
        ElseIf IsSecondaryArmour(Objeto.objIndex) Or ObjData(Objeto.objIndex).Intransferible = 1 Or _
               ObjData(Objeto.objIndex).NoComerciable = 1 Then
            Call WriteConsoleMsg(userIndex, "No puedes vender este tipo de objeto.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        ElseIf (Npclist(NpcIndex).TipoItems <> ObjData(Objeto.objIndex).OBJType And Npclist(NpcIndex).TipoItems <> eOBJType.otCualquiera) Or Objeto.objIndex = ConstantesItems.Oro Then
            If ObjData(Objeto.objIndex).Real = 0 And ObjData(Objeto.objIndex).Caos = 0 Then
                Call WriteConsoleMsg(userIndex, "Lo siento, no estoy interesado en este tipo de objetos.", FontTypeNames.FONTTYPE_INFO)
                'Call WriteTradeOK(UserIndex)
                Exit Sub
            End If
        End If
        
        If ObjData(Objeto.objIndex).Real <> 0 Then
            If Npclist(NpcIndex).Name <> "SR" Then
                Call WriteConsoleMsg(userIndex, "Las armaduras y equipo del ejército real sólo pueden ser vendidos a los sastres reales.", FontTypeNames.FONTTYPE_INFO)
                'Call WriteTradeOK(UserIndex)
                Exit Sub
            End If
        ElseIf ObjData(Objeto.objIndex).Caos <> 0 Then
            If Npclist(NpcIndex).Name <> "SC" Then
                Call WriteConsoleMsg(userIndex, "Las armaduras y equipo de la legión oscura sólo pueden ser vendidos a los sastres del demonio.", FontTypeNames.FONTTYPE_INFO)
                'Call WriteTradeOK(UserIndex)
                Exit Sub
            End If
        ElseIf UserList(userIndex).Invent.Object(Slot).Amount < 0 Or Cantidad = 0 Then
            Exit Sub
        ElseIf Slot < LBound(UserList(userIndex).Invent.Object()) Or Slot > UBound(UserList(userIndex).Invent.Object()) Then
            Exit Sub
        ElseIf UserList(userIndex).flags.Privilegios And PlayerType.Consejero Then
            Call WriteConsoleMsg(userIndex, "No puedes vender ítems.", FontTypeNames.FONTTYPE_WARNING)
            'Call WriteTradeOK(UserIndex)
            Exit Sub
        ElseIf UserList(userIndex).flags.DueloIndex > 0 Then
            If DuelData.Duelo(UserList(userIndex).flags.DueloIndex).Drop Then
                Call WriteConsoleMsg(userIndex, "No puedes vender objetos mientras tienes una petición de duelo por drop.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        End If
        
        Call QuitarUserInvItem(userIndex, Slot, Cantidad)
        
        'Precio = Round(ObjData(Objeto.ObjIndex).valor / REDUCTOR_PRECIOVENTA * Cantidad, 0)
        Precio = Fix(SalePrice(Objeto.objIndex) * Cantidad)
        UserList(userIndex).Stats.GLD = UserList(userIndex).Stats.GLD + Precio
        
        If UserList(userIndex).Stats.GLD > ConstantesBalance.MaxOro Then _
            UserList(userIndex).Stats.GLD = ConstantesBalance.MaxOro
        
        Dim NpcSlot As Integer
        NpcSlot = SlotEnNPCInv(NpcIndex, Objeto.objIndex, Objeto.Amount)
        
        If NpcSlot <= MAX_INVENTORY_SLOTS Then 'Slot valido
            'Mete el obj en el slot
            Npclist(NpcIndex).Invent.Object(NpcSlot).objIndex = Objeto.objIndex
            Npclist(NpcIndex).Invent.Object(NpcSlot).Amount = Npclist(NpcIndex).Invent.Object(NpcSlot).Amount + Objeto.Amount
            If Npclist(NpcIndex).Invent.Object(NpcSlot).Amount > MAX_INVENTORY_OBJS Then
                Npclist(NpcIndex).Invent.Object(NpcSlot).Amount = MAX_INVENTORY_OBJS
            End If
            
            Call UpdateNpcInv(NpcIndex, CByte(NpcSlot))
        End If
        
        'Bien, ahora logueo de ser necesario. Pablo (ToxicWaste) 07/09/07
        'Es un Objeto que tenemos que loguear?
        If ObjData(Objeto.objIndex).Log = 1 Then
            Call LogDesarrollo(UserList(userIndex).Name & " vendió al NPC " & Objeto.Amount & " " & ObjData(Objeto.objIndex).Name)
        ElseIf Objeto.Amount >= 1000 Then 'Es mucha cantidad?
            'Si no es de los prohibidos de loguear, lo logueamos.
            If ObjData(Objeto.objIndex).NoLog <> 1 Then
                Call LogDesarrollo(UserList(userIndex).Name & " vendió al NPC " & Objeto.Amount & " " & ObjData(Objeto.objIndex).Name)
            End If
        End If
    End If
    
    Call WriteUpdateUserStats(userIndex)
    'Call WriteTradeOK(UserIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Comercio de Comercio.bas")
End Sub

Public Sub IniciarComercioNPC(ByVal userIndex As Integer)
'*************************************************
'Author: Nacho (Integer)
'Last modified: 2/8/06
'*************************************************
On Error GoTo ErrHandler
  
    Call EnviarNpcInv(userIndex, UserList(userIndex).flags.TargetNPC)
    UserList(userIndex).flags.Comerciando = UserList(userIndex).flags.TargetNPC
    Call WriteCommerceInit(userIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub IniciarComercioNPC de Comercio.bas")
End Sub

Private Function SlotEnNPCInv(ByVal NpcIndex As Integer, ByVal Objeto As Integer, ByVal Cantidad As Integer) As Integer
'*************************************************
'Author: Nacho (Integer)
'Last modified: 2/8/06
'*************************************************
On Error GoTo ErrHandler
  
    SlotEnNPCInv = 1
    Do Until Npclist(NpcIndex).Invent.Object(SlotEnNPCInv).objIndex = Objeto _
      And Npclist(NpcIndex).Invent.Object(SlotEnNPCInv).Amount + Cantidad <= MAX_INVENTORY_OBJS
        
        SlotEnNPCInv = SlotEnNPCInv + 1
        If SlotEnNPCInv > MAX_INVENTORY_SLOTS Then Exit Do
        
    Loop
    
    If SlotEnNPCInv > MAX_INVENTORY_SLOTS Then
    
        SlotEnNPCInv = 1
        
        Do Until Npclist(NpcIndex).Invent.Object(SlotEnNPCInv).objIndex = 0
            SlotEnNPCInv = SlotEnNPCInv + 1
            If SlotEnNPCInv > MAX_INVENTORY_SLOTS Then Exit Do
        Loop
        
        If SlotEnNPCInv <= MAX_INVENTORY_SLOTS Then Npclist(NpcIndex).Invent.NroItems = Npclist(NpcIndex).Invent.NroItems + 1
    End If
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SlotEnNPCInv de Comercio.bas")
End Function

''
' Send the inventory of the Npc to the user
'
' @param userIndex The index of the User
' @param npcIndex The index of the NPC

Private Sub EnviarNpcInv(ByVal userIndex As Integer, ByVal NpcIndex As Integer)
'*************************************************
'Author: Nacho (Integer)
'Last Modified: 10/04/2015
'Last Modified By: ZaMa
'03/05/2012: ZaMa - Solo envío los slots con items
'10/04/2015: D'Artagnan - Take off removed.
'*************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Long
    Dim Price As Single
    Dim objIndex As Integer
    Dim canUse As Boolean
    
    ' Reset
    Call WriteChangeNPCInventorySlot(userIndex, 0, 0, 0, 0, True)
    
    For Slot = 1 To MAX_NORMAL_INVENTORY_SLOTS
        
        objIndex = Npclist(NpcIndex).Invent.Object(Slot).objIndex
        
        If objIndex > 0 Then
            Price = ObjData(objIndex).Valor
            canUse = General.checkCanUseItem(userIndex, objIndex)
            Call WriteChangeNPCInventorySlot(userIndex, CByte(Slot), Npclist(NpcIndex).Invent.Object(Slot).Amount, _
                                                                          Price, objIndex, canUse)
        End If
    Next Slot
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EnviarNpcInv de Comercio.bas")
End Sub

Private Sub UpdateNpcInv(ByVal NpcIndex As Integer, ByVal NpcSlot As Byte)
'*************************************************
'Author: Torres Patricio (Pato)
'Last Modified: 10/04/2015
'10/04/2015: D'Artagnan - Take off removed.
'*************************************************
On Error GoTo ErrHandler
  

    Dim Price As Single
    Dim objIndex As Integer
    Dim I As Long
    Dim Map As Integer
    Dim tempIndex As Integer
    Dim canUse As Boolean
    
    Map = Npclist(NpcIndex).Pos.Map
    
    If Not MapaValido(Map) Then Exit Sub
    
    objIndex = Npclist(NpcIndex).Invent.Object(NpcSlot).objIndex
    
    For I = 1 To ConnGroups(Map).CountEntrys
        tempIndex = ConnGroups(Map).UserEntrys(I)
        
        If getTradingNPC(tempIndex) = NpcIndex Then
            If UserList(tempIndex).ConnIDValida Then
                
                If objIndex > 0 Then
                    Price = ObjData(objIndex).Valor
                    canUse = General.checkCanUseItem(tempIndex, objIndex)
                End If
                
                Call WriteChangeNPCInventorySlot(tempIndex, NpcSlot, Npclist(NpcIndex).Invent.Object(NpcSlot).Amount, _
                                                                                Price, objIndex, canUse)
                        
                ''Call WriteTradeOK(tempIndex)
                Call FlushBuffer(tempIndex)
            End If
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateNpcInv de Comercio.bas")
End Sub

''
' Devuelve el valor de venta del objeto
'
' @param ObjIndex  El número de objeto al cual le calculamos el precio de venta

Public Function SalePrice(ByVal objIndex As Integer) As Single
'*************************************************
'Author: Nicolás (NicoNZ)
'
'*************************************************
On Error GoTo ErrHandler
  
    If objIndex < 1 Or objIndex > UBound(ObjData) Then Exit Function
    If ItemNewbie(objIndex) Then Exit Function
    
    SalePrice = ObjData(objIndex).Valor / REDUCTOR_PRECIOVENTA
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function SalePrice de Comercio.bas")
End Function
