Attribute VB_Name = "Trabajo"
'Argentum Online 0.14.0
'Copyright (C) 2002 Márquez Pablo Ignacio
'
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
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Option Explicit

Private Const GASTO_ENERGIA_TRABAJADOR As Byte = 2
Private Const GASTO_ENERGIA_NO_TRABAJADOR As Byte = 6


Public Sub DoPermanecerOculto(ByVal UserIndex As Integer)
'********************************************************
'Autor: Nacho (Integer)
'Last Modif: 11/19/2009
'Chequea si ya debe mostrarse
'Pablo (ToxicWaste): Cambie los ordenes de prioridades porque sino no andaba.
'13/01/2010: ZaMa - Now hidden on boat pirats recover the proper boat body.
'13/01/2010: ZaMa - Arreglo condicional para que el bandido camine oculto.
'17/03/2015: Luke - Hunter no longer needs Armor to hide permanently. Only needs 100 skill points.
'********************************************************
On Error GoTo ErrHandler
    With UserList(UserIndex)
        .Counters.TiempoOculto = .Counters.TiempoOculto - 1
        If .Counters.TiempoOculto <= 0 Then
            If .clase = eClass.Warrior And GetSkills(UserIndex, eSkill.Ocultarse) = 100 Then
                .Counters.TiempoOculto = IntervaloOculto
                Exit Sub
            End If
            .Counters.TiempoOculto = 0
            .flags.Oculto = 0
            
            If Not ThiefRestoreBoatAppearance(UserIndex) And .flags.invisible = 0 Then
                Call WriteConsoleMsg(UserIndex, "Has vuelto a ser visible.", FontTypeNames.FONTTYPE_INFO)
                
                'Si está en el oscuro no lo hacemos visible
                If MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger <> eTrigger.zonaOscura Then
                    Call UsUaRiOs.SetInvisible(UserIndex, .Char.CharIndex, False)
                End If
            End If
        End If
    End With
    
    Exit Sub

ErrHandler:
    Call LogError("Error en Sub DoPermanecerOculto")


End Sub

Public Sub DoOcultarse(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 13/01/2010 (ZaMa)
'Pablo (ToxicWaste): No olvidar agregar IntervaloOculto=500 al Server.ini.
'Modifique la fórmula y ahora anda bien.
'13/01/2010: ZaMa - El pirata se transforma en galeon fantasmal cuando se oculta en agua.
'***************************************************

On Error GoTo ErrHandler

    Dim Suerte As Double
    Dim res As Integer
    Dim skill As Integer
    
    With UserList(UserIndex)
        skill = GetSkills(UserIndex, eSkill.Ocultarse)
        
        Suerte = (((0.000002 * skill - 0.0002) * skill + 0.0064) * skill + 0.1124) * 100
        
        res = RandomNumber(1, 100)
        
        If res <= Suerte Then
        
            .flags.Oculto = 1
            Suerte = (-0.000001 * (100 - skill) ^ 3)
            Suerte = Suerte + (0.00009229 * (100 - skill) ^ 2)
            Suerte = Suerte + (-0.0088 * (100 - skill))
            Suerte = Suerte + (0.9571)
            Suerte = Suerte * IntervaloOculto
            
            If .clase = eClass.Bandit Then
                .Counters.TiempoOculto = Int(Suerte / 2)
            Else
                .Counters.TiempoOculto = Suerte
            End If
            
            ' No es pirata o es uno sin barca
            If .flags.Navegando = 0 Then
                Call UsUaRiOs.SetInvisible(UserIndex, .Char.CharIndex, True)
        
                Call WriteConsoleMsg(UserIndex, "¡Te has escondido entre las sombras!", FontTypeNames.FONTTYPE_INFO)
            ' Es un pirata navegando
            Else
                ' Le cambiamos el body a galeon fantasmal
                .Char.body = ConstantesGRH.FragataFantasmal
                ' Actualizamos clientes
                Call ChangeUserChar(UserIndex, .Char.body, .Char.head, .Char.heading, ConstantesGRH.NingunArma, _
                                    ConstantesGRH.NingunEscudo, ConstantesGRH.NingunCasco)
                
                Call WriteConsoleMsg(UserIndex, "¡Has adquirido una apariencia fantasmal!", FontTypeNames.FONTTYPE_INFO)
            End If
            
            Call SubirSkill(UserIndex, eSkill.Ocultarse, True)
        Else
            '[CDT 17-02-2004]
            If Not .flags.UltimoMensaje = 4 Then
                Call WriteConsoleMsg(UserIndex, "¡No has logrado esconderte!", FontTypeNames.FONTTYPE_INFO)
                .flags.UltimoMensaje = 4
            End If
            '[/CDT]
            
            Call SubirSkill(UserIndex, eSkill.Ocultarse, False)
        End If
        
        .Counters.Ocultando = .Counters.Ocultando + 1
    End With
    
    Exit Sub

ErrHandler:
    Call LogError("Error en Sub DoOcultarse")

End Sub

Public Sub DoNavega(ByVal UserIndex As Integer, ByRef Barco As ObjData, ByVal Slot As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 07/02/2015 (D'Artagnan)
'13/01/2010: ZaMa - El pirata pierde el ocultar si desequipa barca.
'16/09/2010: ZaMa - Ahora siempre se va el invi para los clientes al equipar la barca (Evita cortes de cabeza).
'10/12/2010: Pato - Limpio las variables del inventario que hacen referencia a la barca, sino el pirata que la última barca que equipo era el galeón no explotaba(Y capaz no la tenía equipada :P).
'07/02/2015: D'Artagnan - Restore secondary armour.
'***************************************************
On Error GoTo ErrHandler
  

    Dim ModNave As Single
    
    With UserList(UserIndex)
        ModNave = ModNavegacion(.clase, UserIndex)
        
        If .Stats.ELV < 25 Then
            Call WriteConsoleMsg(UserIndex, "No tienes suficiente nivel para navegar.", FontTypeNames.FONTTYPE_INFO)
            If ModNave = 2 And Barco.MinSkill <> 35 Then
                Call WriteConsoleMsg(UserIndex, "Tu clase no puede usar esta embarcación.", FontTypeNames.FONTTYPE_INFO)
            End If
            Exit Sub
        End If
        
        ' No estaba navegando
        If .flags.Navegando = 0 Then
            .Invent.BarcoObjIndex = .Invent.Object(Slot).ObjIndex
            .Invent.BarcoSlot = Slot
            
            .Char.head = 0
            
            ' No esta muerto
            If .flags.Muerto = 0 Then
                
                ' Cheks if remains mimetized
                If .flags.Mimetizado <> 0 Then
                    If .flags.MimetizadoType = eMimeType.ieTerrain Then
                        Call EndMimic(UserIndex, False, True)
                    End If
                End If
                
                Call ToggleBoatBody(UserIndex)
                
                ' Pierde el ocultar
                If .flags.Oculto = 1 Then
                    .flags.Oculto = 0
                    Call UsUaRiOs.SetInvisible(UserIndex, .Char.CharIndex, False)
                    Call WriteConsoleMsg(UserIndex, "¡Has vuelto a ser visible!", FontTypeNames.FONTTYPE_INFO)
                End If
                
                ' Disable the Berzerk
                If HasPassiveAssigned(UserIndex, Berserk) Then
                    If HasPassiveEnabled(UserIndex, Berserk) Then
                        Call EnablePassive(UserIndex, Berserk, False)
                        Call SendBerserkEffect(UserIndex, Berserk, False)
                    End If
                End If
               
                ' Siempre se ve la barca (Nunca esta invisible), pero solo para el cliente.
                If .flags.invisible = 1 Then
                    Call UsUaRiOs.SetInvisible(UserIndex, .Char.CharIndex, False)
                End If
                
            ' Esta muerto
            Else
                .Char.body = ConstantesGRH.FragataFantasmal
                .Char.ShieldAnim = ConstantesGRH.NingunEscudo
                .Char.WeaponAnim = ConstantesGRH.NingunArma
                .Char.CascoAnim = ConstantesGRH.NingunCasco
            End If
            
            ' Comienza a navegar
            .flags.Navegando = 1
        
        ' Estaba navegando
        Else
            .Invent.BarcoObjIndex = 0
            .Invent.BarcoSlot = 0
            
            If .flags.Mimetizado = 1 Then
                .Counters.Mimetismo = IntervaloInvisible
                Call EfectoMimetismo(UserIndex)
            End If
            
        
            ' No esta muerto
            If .flags.Muerto = 0 Then
                .Char.head = .OrigChar.head
                
                ' Cheks if remains mimetized
                If (.flags.Mimetizado <> 0) Then
                    If .flags.MimetizadoType = eMimeType.ieAquatic Then
                        Call EndMimic(UserIndex, False, True)
                    End If
                End If
                
                If .clase = eClass.Thief Then
                    If .flags.Oculto = 1 Then
                        ' Al desequipar barca, perdió el ocultar
                        .flags.Oculto = 0
                        .Counters.Ocultando = 0
                        Call WriteConsoleMsg(UserIndex, "¡Has recuperado tu apariencia normal!", FontTypeNames.FONTTYPE_INFO)
                    End If
                End If
                
                If .Invent.ArmourEqpObjIndex > 0 Then
                    ' Restore secondary armour.
                    If .Invent.FactionArmourEqpObjIndex > 0 Then
                        .Char.body = ObjData(.Invent.FactionArmourEqpObjIndex).Ropaje
                    Else
                        .Char.body = ObjData(.Invent.ArmourEqpObjIndex).Ropaje
                    End If
                Else
                    Call DarCuerpoDesnudo(UserIndex)
                End If
                
                If .Invent.EscudoEqpObjIndex > 0 Then _
                    .Char.ShieldAnim = ObjData(.Invent.EscudoEqpObjIndex).ShieldAnim
                If .Invent.WeaponEqpObjIndex > 0 Then _
                    .Char.WeaponAnim = GetWeaponAnim(UserIndex, .Invent.WeaponEqpObjIndex)
                If .Invent.CascoEqpObjIndex > 0 Then _
                    .Char.CascoAnim = ObjData(.Invent.CascoEqpObjIndex).CascoAnim
                
                
                ' Al dejar de navegar, si estaba invisible actualizo los clientes
                If .flags.invisible = 1 Then
                    Call UsUaRiOs.SetInvisible(UserIndex, .Char.CharIndex, True)
                End If
                

            ' Esta muerto
            Else
                .Char.body = ConstantesGRH.CuerpoMuerto
                .Char.head = ConstantesGRH.CabezaMuerto
                .Char.ShieldAnim = ConstantesGRH.NingunEscudo
                .Char.WeaponAnim = ConstantesGRH.NingunArma
                .Char.CascoAnim = ConstantesGRH.NingunCasco
            End If
            
            ' Termina de navegar
            .flags.Navegando = 0
            
            ' Enable Berserk
            If HasPassiveAssigned(UserIndex, Berserk) Then
                If BerzerkConditionMet(UserIndex) Then
                    Call EnablePassive(UserIndex, Berserk)
                    Call SendBerserkEffect(UserIndex, Berserk, True)
                End If
            End If
        End If
        
        ' Actualizo clientes
        Call ChangeUserChar(UserIndex, .Char.body, .Char.head, .Char.heading, .Char.WeaponAnim, .Char.ShieldAnim, .Char.CascoAnim)
    End With
    
    Call WriteNavigateToggle(UserIndex)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoNavega de Trabajo.bas")
End Sub

Public Sub FundirMineral(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    With UserList(UserIndex)
        If .flags.TargetObjInvIndex > 0 Then
           If ObjData(.flags.TargetObjInvIndex).OBJType = eOBJType.otMinerales And _
                ObjData(.flags.TargetObjInvIndex).MinSkill <= GetSkills(UserIndex, eSkill.Mineria) / ModFundicion(.clase) Then
                Call DoLingotes(UserIndex)
           Else
                Call WriteConsoleMsg(UserIndex, "No tienes conocimientos de minería suficientes para trabajar este mineral.", FontTypeNames.FONTTYPE_INFO)
           End If
        
        End If
    End With

    Exit Sub

ErrHandler:
    Call LogError("Error en FundirMineral. Error " & Err.Number & " : " & Err.Description)

End Sub

Public Sub FundirArmas(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler
    With UserList(UserIndex)
        If .flags.TargetObjInvIndex > 0 Then
            If ObjData(.flags.TargetObjInvIndex).OBJType = eOBJType.otWeapon Then
                If ObjData(.flags.TargetObjInvIndex).SkHerreria <= GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(.clase) Then
                    Call DoFundir(UserIndex)
                Else
                    Call WriteConsoleMsg(UserIndex, "No tienes los conocimientos suficientes en herrería para fundir este objeto.", FontTypeNames.FONTTYPE_INFO)
                End If
            Else
                Call WriteConsoleMsg(UserIndex, "Solo puedes fundir armas.", FontTypeNames.FONTTYPE_INFO)
            End If
        End If
    End With
    
    Exit Sub
ErrHandler:
    Call LogError("Error en FundirArmas. Error " & Err.Number & " : " & Err.Description)
End Sub

Function TieneObjetos(ByVal ItemIndex As Integer, ByVal cant As Long, ByVal UserIndex As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 10/07/2010
'10/07/2010: ZaMa - Ahora cant es long para evitar un overflow.
'***************************************************
On Error GoTo ErrHandler
  

    Dim I As Integer
    Dim Total As Long
    For I = 1 To UserList(UserIndex).CurrentInventorySlots
        If UserList(UserIndex).Invent.Object(I).ObjIndex = ItemIndex Then
            Total = Total + UserList(UserIndex).Invent.Object(I).Amount
        End If
    Next I
    
    If cant <= Total Then
        TieneObjetos = True
        Exit Function
    End If
        
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function TieneObjetos de Trabajo.bas")
End Function

Public Sub QuitarObjetos(ByVal ItemIndex As Integer, ByVal cant As Long, ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 05/08/09
'05/08/09: Pato - Cambie la funcion a procedimiento ya que se usa como procedimiento siempre, y fixie el bug 2788199
'***************************************************
On Error GoTo ErrHandler
  

    Dim I As Integer
    For I = 1 To UserList(UserIndex).CurrentInventorySlots
        With UserList(UserIndex).Invent.Object(I)
            If .ObjIndex = ItemIndex Then
                If .Amount <= cant And .Equipped = 1 Then Call Desequipar(UserIndex, I, True)
                
                .Amount = .Amount - cant
                If .Amount <= 0 Then
                    cant = Abs(.Amount)
                    UserList(UserIndex).Invent.NroItems = UserList(UserIndex).Invent.NroItems - 1
                    .Amount = 0
                    .ObjIndex = 0
                Else
                    cant = 0
                End If
                
                Call UpdateUserInv(False, UserIndex, I)
                
                If cant = 0 Then Exit Sub
            End If
        End With
    Next I

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub QuitarObjetos de Trabajo.bas")
End Sub

Sub HerreroQuitarMateriales(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal CantidadItems As Long)
'***************************************************
'Author: Unknown
'Last Modification: 16/11/2009
'16/11/2009: ZaMa - Ahora considera la cantidad de items a construir
'***************************************************
On Error GoTo ErrHandler
  
    With ObjData(ItemIndex)
        If .LingH > 0 Then Call QuitarObjetos(ConstantesItems.LingoteHierro, .LingH * CantidadItems, UserIndex)
        If .LingP > 0 Then Call QuitarObjetos(ConstantesItems.LingotePlata, .LingP * CantidadItems, UserIndex)
        If .LingO > 0 Then Call QuitarObjetos(ConstantesItems.LingoteOro, .LingO * CantidadItems, UserIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HerreroQuitarMateriales de Trabajo.bas")
End Sub

Sub CarpinteroQuitarMateriales(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal CantidadItems As Long)
'***************************************************
'Author: Unknown
'Last Modification: 16/11/2009
'16/11/2009: ZaMa - Ahora quita tambien madera elfica
'***************************************************
On Error GoTo ErrHandler
  
    With ObjData(ItemIndex)
        If .Madera > 0 Then Call QuitarObjetos(ConstantesItems.Leña, .Madera * CantidadItems, UserIndex)
        If .MaderaElfica > 0 Then Call QuitarObjetos(ConstantesItems.LeñaElfica, .MaderaElfica * CantidadItems, UserIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CarpinteroQuitarMateriales de Trabajo.bas")
End Sub

Function CarpinteroTieneMateriales(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal Cantidad As Long, Optional ByVal ShowMsg As Boolean = False) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 16/11/2009
'16/11/2009: ZaMa - Agregada validacion a madera elfica.
'16/11/2009: ZaMa - Ahora considera la cantidad de items a construir
'***************************************************
On Error GoTo ErrHandler
  
    
    With ObjData(ItemIndex)
        If .Madera > 0 Then
            If Not TieneObjetos(ConstantesItems.Leña, .Madera * Cantidad, UserIndex) Then
                If ShowMsg Then Call WriteConsoleMsg(UserIndex, "No tienes suficiente madera.", FontTypeNames.FONTTYPE_INFO)
                CarpinteroTieneMateriales = False
                Exit Function
            End If
        End If
        
        If .MaderaElfica > 0 Then
            If Not TieneObjetos(ConstantesItems.LeñaElfica, .MaderaElfica * Cantidad, UserIndex) Then
                If ShowMsg Then Call WriteConsoleMsg(UserIndex, "No tienes suficiente madera élfica.", FontTypeNames.FONTTYPE_INFO)
                CarpinteroTieneMateriales = False
                Exit Function
            End If
        End If
    
    End With
    CarpinteroTieneMateriales = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CarpinteroTieneMateriales de Trabajo.bas")
End Function
 
Function HerreroTieneMateriales(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal CantidadItems As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 16/11/2009
'16/11/2009: ZaMa - Agregada validacion a madera elfica.
'***************************************************
On Error GoTo ErrHandler
  
    With ObjData(ItemIndex)
        If .LingH > 0 Then
            If Not TieneObjetos(ConstantesItems.LingoteHierro, .LingH * CantidadItems, UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficientes lingotes de hierro.", FontTypeNames.FONTTYPE_INFO)
                HerreroTieneMateriales = False
                Exit Function
            End If
        End If
        If .LingP > 0 Then
            If Not TieneObjetos(ConstantesItems.LingotePlata, .LingP * CantidadItems, UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficientes lingotes de plata.", FontTypeNames.FONTTYPE_INFO)
                HerreroTieneMateriales = False
                Exit Function
            End If
        End If
        If .LingO > 0 Then
            If Not TieneObjetos(ConstantesItems.LingoteOro, .LingO * CantidadItems, UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficientes lingotes de oro.", FontTypeNames.FONTTYPE_INFO)
                HerreroTieneMateriales = False
                Exit Function
            End If
        End If
    End With
    HerreroTieneMateriales = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HerreroTieneMateriales de Trabajo.bas")
End Function

Function TieneMaterialesUpgrade(ByVal UserIndex As Integer, ByVal ItemIndex As Integer) As Boolean
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 12/08/2009
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim ItemUpgrade As Integer
    
    ItemUpgrade = ObjData(ItemIndex).Upgrade
    
    With ObjData(ItemUpgrade)
        If .LingH > 0 Then
            If Not TieneObjetos(ConstantesItems.LingoteHierro, CInt(.LingH - ObjData(ItemIndex).LingH * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficientes lingotes de hierro.", FontTypeNames.FONTTYPE_INFO)
                TieneMaterialesUpgrade = False
                Exit Function
            End If
        End If
        
        If .LingP > 0 Then
            If Not TieneObjetos(ConstantesItems.LingotePlata, CInt(.LingP - ObjData(ItemIndex).LingP * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficientes lingotes de plata.", FontTypeNames.FONTTYPE_INFO)
                TieneMaterialesUpgrade = False
                Exit Function
            End If
        End If
        
        If .LingO > 0 Then
            If Not TieneObjetos(ConstantesItems.LingoteOro, CInt(.LingO - ObjData(ItemIndex).LingO * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficientes lingotes de oro.", FontTypeNames.FONTTYPE_INFO)
                TieneMaterialesUpgrade = False
                Exit Function
            End If
        End If
        
        If .Madera > 0 Then
            If Not TieneObjetos(ConstantesItems.Leña, CInt(.Madera - ObjData(ItemIndex).Madera * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficiente madera.", FontTypeNames.FONTTYPE_INFO)
                TieneMaterialesUpgrade = False
                Exit Function
            End If
        End If
        
        If .MaderaElfica > 0 Then
            If Not TieneObjetos(ConstantesItems.LeñaElfica, CInt(.MaderaElfica - ObjData(ItemIndex).MaderaElfica * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex) Then
                Call WriteConsoleMsg(UserIndex, "No tienes suficiente madera élfica.", FontTypeNames.FONTTYPE_INFO)
                TieneMaterialesUpgrade = False
                Exit Function
            End If
        End If
    End With
    
    TieneMaterialesUpgrade = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function TieneMaterialesUpgrade de Trabajo.bas")
End Function

Sub QuitarMaterialesUpgrade(ByVal UserIndex As Integer, ByVal ItemIndex As Integer)
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 12/08/2009
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim ItemUpgrade As Integer
    
    ItemUpgrade = ObjData(ItemIndex).Upgrade
    
    With ObjData(ItemUpgrade)
        If .LingH > 0 Then Call QuitarObjetos(ConstantesItems.LingoteHierro, CInt(.LingH - ObjData(ItemIndex).LingH * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex)
        If .LingP > 0 Then Call QuitarObjetos(ConstantesItems.LingotePlata, CInt(.LingP - ObjData(ItemIndex).LingP * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex)
        If .LingO > 0 Then Call QuitarObjetos(ConstantesItems.LingoteOro, CInt(.LingO - ObjData(ItemIndex).LingO * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex)
        If .Madera > 0 Then Call QuitarObjetos(ConstantesItems.Leña, CInt(.Madera - ObjData(ItemIndex).Madera * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex)
        If .MaderaElfica > 0 Then Call QuitarObjetos(ConstantesItems.LeñaElfica, CInt(.MaderaElfica - ObjData(ItemIndex).MaderaElfica * ConstantesTrabajo.PorcentajeMaterialesUpgrade), UserIndex)
    End With
    
    Call QuitarObjetos(ItemIndex, 1, UserIndex)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub QuitarMaterialesUpgrade de Trabajo.bas")
End Sub

Public Function PuedeConstruir(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal CantidadItems As Long) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 24/08/2009
'24/08/2008: ZaMa - Validates if the player has the required skill
'16/11/2009: ZaMa - Validates if the player has the required amount of materials, depending on the number of items to make
'***************************************************
On Error GoTo ErrHandler
  
    PuedeConstruir = HerreroTieneMateriales(UserIndex, ItemIndex, CantidadItems) And _
                     Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(UserList(UserIndex).clase), 0) _
                     >= ObjData(ItemIndex).SkHerreria
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function PuedeConstruir de Trabajo.bas")
End Function

Public Function PuedeConstruirHerreria(ByVal ItemIndex As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
Dim I As Long

For I = 1 To UBound(ArmasHerrero)
    If ArmasHerrero(I) = ItemIndex Then
        PuedeConstruirHerreria = True
        Exit Function
    End If
Next I
For I = 1 To UBound(ArmadurasHerrero)
    If ArmadurasHerrero(I) = ItemIndex Then
        PuedeConstruirHerreria = True
        Exit Function
    End If
Next I
PuedeConstruirHerreria = False
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function PuedeConstruirHerreria de Trabajo.bas")
End Function

Public Sub HerreroConstruirItem(ByVal UserIndex As Integer, ByVal ItemIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 30/05/2010
'16/11/2009: ZaMa - Implementado nuevo sistema de construccion de items.
'22/05/2010: ZaMa - Los caos ya no suben plebe al trabajar.
'30/05/2010: ZaMa - Los pks no suben plebe al trabajar.
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler
  
Dim CantidadItems As Long
Dim TieneMateriales As Boolean
Dim OtroUserIndex As Integer

With UserList(UserIndex)
    If isTradingWithUser(UserIndex) Then
        OtroUserIndex = getTradingUser(UserIndex)
            
        If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
            Call WriteConsoleMsg(UserIndex, "¡¡Comercio cancelado, no puedes comerciar mientras trabajas!!", FontTypeNames.FONTTYPE_TALK)
            Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
            
            Call LimpiarComercioSeguro(UserIndex)
            Call Protocol.FlushBuffer(OtroUserIndex)
        End If
    End If
        
    CantidadItems = .Construir.PorCiclo
    
    If .Construir.Cantidad < CantidadItems Then _
        CantidadItems = .Construir.Cantidad
        
    If .Construir.Cantidad > 0 Then _
        .Construir.Cantidad = .Construir.Cantidad - CantidadItems
        
    If CantidadItems = 0 Then
        Call WriteStopWorking(UserIndex)
        Exit Sub
    End If
    
    If PuedeConstruirHerreria(ItemIndex) Then
        
        While CantidadItems > 0 And Not TieneMateriales
            If PuedeConstruir(UserIndex, ItemIndex, CantidadItems) Then
                TieneMateriales = True
            Else
                CantidadItems = CantidadItems - 1
            End If
        Wend
        
        ' Chequeo si puede hacer al menos 1 item
        If Not TieneMateriales Then
            Call WriteConsoleMsg(UserIndex, "No tienes suficientes materiales.", FontTypeNames.FONTTYPE_INFO)
            Call WriteStopWorking(UserIndex)
            Exit Sub
        End If
        
        'Sacamos energía
        If .clase = eClass.Worker Then
            'Chequeamos que tenga los puntos antes de sacarselos
            If .Stats.MinSta >= GASTO_ENERGIA_TRABAJADOR Then
                .Stats.MinSta = .Stats.MinSta - GASTO_ENERGIA_TRABAJADOR
                Call WriteUpdateSta(UserIndex)
            Else
                Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        Else
            'Chequeamos que tenga los puntos antes de sacarselos
            If .Stats.MinSta >= GASTO_ENERGIA_NO_TRABAJADOR Then
                .Stats.MinSta = .Stats.MinSta - GASTO_ENERGIA_NO_TRABAJADOR
                Call WriteUpdateSta(UserIndex)
            Else
                Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        End If
        
        Call HerreroQuitarMateriales(UserIndex, ItemIndex, CantidadItems)
        ' AGREGAR FX
        
        Select Case ObjData(ItemIndex).OBJType
        
            Case eOBJType.otWeapon
                Call WriteConsoleMsg(UserIndex, "Has construido " & IIf(CantidadItems > 1, CantidadItems & " armas!", "el arma!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case eOBJType.otESCUDO
                Call WriteConsoleMsg(UserIndex, "Has construido " & IIf(CantidadItems > 1, CantidadItems & " escudos!", "el escudo!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case Is = eOBJType.otCASCO
                Call WriteConsoleMsg(UserIndex, "Has construido " & IIf(CantidadItems > 1, CantidadItems & " cascos!", "el casco!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case eOBJType.otArmadura
                Call WriteConsoleMsg(UserIndex, "Has construido " & IIf(CantidadItems > 1, CantidadItems & " armaduras", "la armadura!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
        
        End Select
        
        Dim MiObj As Obj
        
        MiObj.Amount = CantidadItems
        MiObj.ObjIndex = ItemIndex
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(.Pos, MiObj)
        End If
        
        'Log de construcción de Items. Pablo (ToxicWaste) 10/09/07
        If ObjData(MiObj.ObjIndex).Log = 1 Then
            Call LogDesarrollo(.Name & " ha construído " & MiObj.Amount & " " & ObjData(MiObj.ObjIndex).Name)
        End If
        
        Call SubirSkill(UserIndex, eSkill.Herreria, True)
        Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(MartilloHerrero, .Pos.X, .Pos.Y))
        
        If Not criminal(UserIndex) Or .flags.Seguro = False Then
            .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
            If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
                .Reputacion.PlebeRep = ConstantesBalance.MaxRep
        End If
        
        .Counters.Trabajando = .Counters.Trabajando + 1
    End If
End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HerreroConstruirItem de Trabajo.bas")
End Sub

Public Function PuedeConstruirCarpintero(ByVal ItemIndex As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
Dim I As Long

For I = 1 To UBound(ObjCarpintero)
    If ObjCarpintero(I) = ItemIndex Then
        PuedeConstruirCarpintero = True
        Exit Function
    End If
Next I
PuedeConstruirCarpintero = False

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function PuedeConstruirCarpintero de Trabajo.bas")
End Function

Public Sub CarpinteroConstruirItem(ByVal UserIndex As Integer, ByVal ItemIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 28/05/2010
'24/08/2008: ZaMa - Validates if the player has the required skill
'16/11/2009: ZaMa - Implementado nuevo sistema de construccion de items
'22/05/2010: ZaMa - Los caos ya no suben plebe al trabajar.
'28/05/2010: ZaMa - Los pks no suben plebe al trabajar.
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler

    Dim CantidadItems As Long
    Dim TieneMateriales As Boolean
    Dim WeaponIndex As Integer
    Dim OtroUserIndex As Integer
    
    With UserList(UserIndex)
        If isTradingWithUser(UserIndex) Then
            OtroUserIndex = getTradingUser(UserIndex)
                
            If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
                Call WriteConsoleMsg(UserIndex, "¡¡Comercio cancelado, no puedes comerciar mientras trabajas!!", FontTypeNames.FONTTYPE_TALK)
                Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
                
                Call LimpiarComercioSeguro(UserIndex)
                Call Protocol.FlushBuffer(OtroUserIndex)
            End If
        End If
        
        WeaponIndex = .Invent.WeaponEqpObjIndex
    
        If WeaponIndex <> ConstantesItems.SerruchoCarpintero And WeaponIndex <> ConstantesItems.SerruchoCarpinteroNW Then
            Call WriteConsoleMsg(UserIndex, "Debes tener equipado el serrucho para trabajar.", FontTypeNames.FONTTYPE_INFO)
            Call WriteStopWorking(UserIndex)
            Exit Sub
        End If
        
        CantidadItems = .Construir.PorCiclo
        
        If .Construir.Cantidad < CantidadItems Then _
            CantidadItems = .Construir.Cantidad
            
        If .Construir.Cantidad > 0 Then _
            .Construir.Cantidad = .Construir.Cantidad - CantidadItems
            
        If CantidadItems = 0 Then
            Call WriteStopWorking(UserIndex)
            Exit Sub
        End If
    
        If Round(GetSkills(UserIndex, eSkill.Carpinteria) \ ModCarpinteria(.clase), 0) >= _
           ObjData(ItemIndex).SkCarpinteria And _
           PuedeConstruirCarpintero(ItemIndex) Then
           
            ' Calculo cuantos item puede construir
            While CantidadItems > 0 And Not TieneMateriales
                If CarpinteroTieneMateriales(UserIndex, ItemIndex, CantidadItems) Then
                    TieneMateriales = True
                Else
                    CantidadItems = CantidadItems - 1
                End If
            Wend
            
            ' No tiene los materiales ni para construir 1 item?
            If Not TieneMateriales Then
                ' Para que muestre el mensaje
                Call CarpinteroTieneMateriales(UserIndex, ItemIndex, 1, True)
                Call WriteStopWorking(UserIndex)
                Exit Sub
            End If
           
            'Sacamos energía
            If .clase = eClass.Worker Then
                'Chequeamos que tenga los puntos antes de sacarselos
                If .Stats.MinSta >= GASTO_ENERGIA_TRABAJADOR Then
                    .Stats.MinSta = .Stats.MinSta - GASTO_ENERGIA_TRABAJADOR
                    Call WriteUpdateSta(UserIndex)
                Else
                    Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
                    Exit Sub
                End If
            Else
                'Chequeamos que tenga los puntos antes de sacarselos
                If .Stats.MinSta >= GASTO_ENERGIA_NO_TRABAJADOR Then
                    .Stats.MinSta = .Stats.MinSta - GASTO_ENERGIA_NO_TRABAJADOR
                    Call WriteUpdateSta(UserIndex)
                Else
                    Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
                    Exit Sub
                End If
            End If
            
            Call CarpinteroQuitarMateriales(UserIndex, ItemIndex, CantidadItems)
            Call WriteConsoleMsg(UserIndex, "Has construido " & CantidadItems & _
                                IIf(CantidadItems = 1, " objeto!", " objetos!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            
            Dim MiObj As Obj
            MiObj.Amount = CantidadItems
            MiObj.ObjIndex = ItemIndex
            If Not MeterItemEnInventario(UserIndex, MiObj) Then
                Call TirarItemAlPiso(.Pos, MiObj)
            End If
            
            'Log de construcción de Items. Pablo (ToxicWaste) 10/09/07
            If ObjData(MiObj.ObjIndex).Log = 1 Then
                Call LogDesarrollo(.Name & " ha construído " & MiObj.Amount & " " & ObjData(MiObj.ObjIndex).Name)
            End If
            
            Call SubirSkill(UserIndex, eSkill.Carpinteria, True)
            Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(LABUROCARPINTERO, .Pos.X, .Pos.Y))
            
            If Not criminal(UserIndex) Or .flags.Seguro = False Then
                .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
                If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
                    .Reputacion.PlebeRep = ConstantesBalance.MaxRep
            End If
            
            .Counters.Trabajando = .Counters.Trabajando + 1
        End If
    End With
    
    Exit Sub
ErrHandler:
    Call LogError("Error en CarpinteroConstruirItem. Error " & Err.Number & " : " & Err.Description & ". UserIndex:" & UserIndex & ". ItemIndex:" & ItemIndex)
End Sub

Private Function MineralesParaLingote(ByVal Lingote As iMinerales) As Integer
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
    Select Case Lingote
        Case iMinerales.HierroCrudo
            MineralesParaLingote = 7
        Case iMinerales.PlataCruda
            MineralesParaLingote = 20
        Case iMinerales.OroCrudo
            MineralesParaLingote = 35
        Case Else
            MineralesParaLingote = 10000
    End Select
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function MineralesParaLingote de Trabajo.bas")
End Function


Public Sub DoLingotes(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 16/11/2009
'16/11/2009: ZaMa - Implementado nuevo sistema de construccion de items
'***************************************************
'    Call LogTarea("Sub DoLingotes")
On Error GoTo ErrHandler
  
    Dim Slot As Integer
    Dim obji As Integer
    Dim CantidadItems As Integer
    Dim TieneMinerales As Boolean
    Dim OtroUserIndex As Integer
    
    With UserList(UserIndex)
        If isTradingWithUser(UserIndex) Then
            OtroUserIndex = getTradingUser(UserIndex)
                
            If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
                Call WriteConsoleMsg(UserIndex, "¡¡Comercio cancelado, no puedes comerciar mientras trabajas!!", FontTypeNames.FONTTYPE_TALK)
                Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
                
                Call LimpiarComercioSeguro(UserIndex)
                Call Protocol.FlushBuffer(OtroUserIndex)
            End If
        End If
        
        CantidadItems = MaximoInt(1, CInt((.Stats.ELV - 4) / 5))

        Slot = .flags.TargetObjInvSlot
        obji = .Invent.Object(Slot).ObjIndex
        
        Dim NumLingotes As Integer
        NumLingotes = MineralesParaLingote(obji)
        While (CantidadItems > 0) And (Not TieneMinerales)
            If .Invent.Object(Slot).Amount >= (NumLingotes * CantidadItems) Then
                TieneMinerales = True
            Else
                CantidadItems = CantidadItems - 1
            End If
        Wend
        
        If (Not TieneMinerales) Or (ObjData(obji).OBJType <> eOBJType.otMinerales) Then
            Call WriteConsoleMsg(UserIndex, "No tienes suficientes minerales para hacer un lingote.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        Call QuitarUserInvItem(UserIndex, Slot, MineralesParaLingote(obji) * CantidadItems)
        
        Dim MiObj As Obj
        
        MiObj.Amount = CantidadItems
        MiObj.ObjIndex = ObjData(.flags.TargetObjInvIndex).LingoteIndex
        
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(.Pos, MiObj)
        End If
        
        Call WriteConsoleMsg(UserIndex, "¡Has obtenido " & CantidadItems & " lingote" & _
                            IIf(CantidadItems = 1, "", "s") & "!", FontTypeNames.FONTTYPE_INFO)
    
        .Counters.Trabajando = .Counters.Trabajando + 1
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoLingotes de Trabajo.bas")
End Sub

Public Sub DoFundir(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 03/06/2010
'03/06/2010 - Pato: Si es el último ítem a fundir y está equipado lo desequipamos.
'11/03/2010 - ZaMa: Reemplazo división por producto para uan mejor performanse.
'***************************************************
On Error GoTo ErrHandler
  
Dim I As Integer
Dim num As Integer
Dim Slot As Byte
Dim Lingotes(2) As Integer
Dim OtroUserIndex As Integer
Dim ItemIndex As Integer
 
    With UserList(UserIndex)
        If isTradingWithUser(UserIndex) Then
            OtroUserIndex = getTradingUser(UserIndex)
                
            If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
                Call WriteConsoleMsg(UserIndex, "¡¡Comercio cancelado, no puedes comerciar mientras trabajas!!", FontTypeNames.FONTTYPE_TALK)
                Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
                
                Call LimpiarComercioSeguro(UserIndex)
                Call Protocol.FlushBuffer(OtroUserIndex)
            End If
        End If
        
        Slot = .flags.TargetObjInvSlot
        
        If Slot > 1 And Slot < .CurrentInventorySlots Then _
            ItemIndex = .Invent.Object(Slot).ObjIndex
        
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
        num = RandomNumber(10, 25)
        
        Lingotes(0) = Int((ObjData(.flags.TargetObjInvIndex).LingH * num) * 0.01)
        Lingotes(1) = Int((ObjData(.flags.TargetObjInvIndex).LingP * num) * 0.01)
        Lingotes(2) = Int((ObjData(.flags.TargetObjInvIndex).LingO * num) * 0.01)
    
        Dim MiObj(2) As Obj
        
        For I = 0 To 2
            MiObj(I).Amount = Lingotes(I)
            MiObj(I).ObjIndex = ConstantesItems.LingoteHierro + I 'Una gran negrada pero práctica
            
            If MiObj(I).Amount > 0 Then
                If Not MeterItemEnInventario(UserIndex, MiObj(I)) Then
                    Call TirarItemAlPiso(.Pos, MiObj(I))
                End If
            End If
        Next I
        
        Call WriteConsoleMsg(UserIndex, "¡Has obtenido el " & num & "% de los lingotes utilizados para la construcción del objeto!", FontTypeNames.FONTTYPE_INFO)
        
        If ItemIndex > 0 Then
            If ObjData(ItemIndex).Log = 1 Then _
                Call LogDesarrollo(.Name & " ha fundido el ítem " & ObjData(ItemIndex).Name)
        End If
        
        .Counters.Trabajando = .Counters.Trabajando + 1
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoFundir de Trabajo.bas")
End Sub

Public Sub DoUpgrade(ByVal UserIndex As Integer, ByVal ItemIndex As Integer)
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 12/08/2009
'12/08/2009: Pato - Implementado nuevo sistema de mejora de items
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler
  
Dim ItemUpgrade As Integer
Dim WeaponIndex As Integer
Dim OtroUserIndex As Integer

ItemUpgrade = ObjData(ItemIndex).Upgrade

With UserList(UserIndex)
    If isTradingWithUser(UserIndex) Then
        OtroUserIndex = getTradingUser(UserIndex)
            
        If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
            Call WriteConsoleMsg(UserIndex, "¡¡Comercio cancelado, no puedes comerciar mientras trabajas!!", FontTypeNames.FONTTYPE_TALK)
            Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
            
            Call LimpiarComercioSeguro(UserIndex)
            Call Protocol.FlushBuffer(OtroUserIndex)
        End If
    End If
        
    'Sacamos energía
    If .clase = eClass.Worker Then
        'Chequeamos que tenga los puntos antes de sacarselos
        If .Stats.MinSta >= GASTO_ENERGIA_TRABAJADOR Then
            .Stats.MinSta = .Stats.MinSta - GASTO_ENERGIA_TRABAJADOR
            Call WriteUpdateSta(UserIndex)
        Else
            Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
    Else
        'Chequeamos que tenga los puntos antes de sacarselos
        If .Stats.MinSta >= GASTO_ENERGIA_NO_TRABAJADOR Then
            .Stats.MinSta = .Stats.MinSta - GASTO_ENERGIA_NO_TRABAJADOR
            Call WriteUpdateSta(UserIndex)
        Else
            Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
    End If
    
    If ItemUpgrade <= 0 Then Exit Sub
    If Not TieneMaterialesUpgrade(UserIndex, ItemIndex) Then Exit Sub
    
    If PuedeConstruirHerreria(ItemUpgrade) Then
        
        WeaponIndex = .Invent.WeaponEqpObjIndex
    
        If WeaponIndex <> ConstantesItems.MartilloHerrero And WeaponIndex <> ConstantesItems.MartilloHerreroNW Then
            Call WriteConsoleMsg(UserIndex, "Debes equiparte el martillo de herrero.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        If Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(.clase), 0) < ObjData(ItemUpgrade).SkHerreria Then
            Call WriteConsoleMsg(UserIndex, "No tienes suficientes skills.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        Select Case ObjData(ItemIndex).OBJType
            Case eOBJType.otWeapon
                Call WriteConsoleMsg(UserIndex, "Has mejorado el arma!", FontTypeNames.FONTTYPE_INFO)
                
            Case eOBJType.otESCUDO 'Todavía no hay, pero just in case
                Call WriteConsoleMsg(UserIndex, "Has mejorado el escudo!", FontTypeNames.FONTTYPE_INFO)
            
            Case eOBJType.otCASCO
                Call WriteConsoleMsg(UserIndex, "Has mejorado el casco!", FontTypeNames.FONTTYPE_INFO)
            
            Case eOBJType.otArmadura
                Call WriteConsoleMsg(UserIndex, "Has mejorado la armadura!", FontTypeNames.FONTTYPE_INFO)
        End Select
        
        Call SubirSkill(UserIndex, eSkill.Herreria, True)
        Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(MartilloHerrero, .Pos.X, .Pos.Y))
    
    ElseIf PuedeConstruirCarpintero(ItemUpgrade) Then
        
        WeaponIndex = .Invent.WeaponEqpObjIndex
        If WeaponIndex <> ConstantesItems.SerruchoCarpintero And WeaponIndex <> ConstantesItems.SerruchoCarpinteroNW Then
            Call WriteConsoleMsg(UserIndex, "Debes equiparte un serrucho.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        If Round(GetSkills(UserIndex, eSkill.Carpinteria) \ ModCarpinteria(.clase), 0) < ObjData(ItemUpgrade).SkCarpinteria Then
            Call WriteConsoleMsg(UserIndex, "No tienes suficientes skills.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        Select Case ObjData(ItemIndex).OBJType
            Case eOBJType.otFlechas
                Call WriteConsoleMsg(UserIndex, "Has mejorado la flecha!", FontTypeNames.FONTTYPE_INFO)
                
            Case eOBJType.otWeapon
                Call WriteConsoleMsg(UserIndex, "Has mejorado el arma!", FontTypeNames.FONTTYPE_INFO)
                
            Case eOBJType.otBarcos
                Call WriteConsoleMsg(UserIndex, "Has mejorado el barco!", FontTypeNames.FONTTYPE_INFO)
        End Select
        
        Call SubirSkill(UserIndex, eSkill.Carpinteria, True)
        Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(LABUROCARPINTERO, .Pos.X, .Pos.Y))
    Else
        Exit Sub
    End If
    
    Call QuitarMaterialesUpgrade(UserIndex, ItemIndex)
    
    Dim MiObj As Obj
    MiObj.Amount = 1
    MiObj.ObjIndex = ItemUpgrade
    
    If Not MeterItemEnInventario(UserIndex, MiObj) Then
        Call TirarItemAlPiso(.Pos, MiObj)
    End If
    
    If ObjData(ItemIndex).Log = 1 Then _
        Call LogDesarrollo(.Name & " ha mejorado el ítem " & ObjData(ItemIndex).Name & " a " & ObjData(ItemUpgrade).Name)
    
    If Not criminal(UserIndex) Or .flags.Seguro = False Then
        .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
        If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
            .Reputacion.PlebeRep = ConstantesBalance.MaxRep
    End If
    
    .Counters.Trabajando = .Counters.Trabajando + 1
End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoUpgrade de Trabajo.bas")
End Sub

Function ModNavegacion(ByVal clase As eClass, ByVal UserIndex As Integer) As Single
'***************************************************
'Autor: Unknown (orginal version)
'Last Modification: 27/11/2009
'27/11/2009: ZaMa - A worker can navigate before only if it's an expert fisher
'12/04/2010: ZaMa - Arreglo modificador de pescador, para que navegue con 60 skills.
'17/03/2015: Luke - Los skills ya no se checkean. Solo Worker y Thief/Pirate usan galeon/galera.
'***************************************************
On Error GoTo ErrHandler
  
Select Case clase
    Case eClass.Thief
        ModNavegacion = 1
    Case eClass.Worker
        ModNavegacion = 1
    Case Else
        ModNavegacion = 2
End Select

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ModNavegacion de Trabajo.bas")
End Function


Function ModFundicion(ByVal clase As eClass) As Single
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

Select Case clase
    Case eClass.Worker
        ModFundicion = 1
    Case Else
        ModFundicion = 3
End Select

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ModFundicion de Trabajo.bas")
End Function

Function ModCarpinteria(ByVal clase As eClass) As Integer
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

Select Case clase
    Case eClass.Worker
        ModCarpinteria = 1
    Case Else
        ModCarpinteria = 3
End Select

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ModCarpinteria de Trabajo.bas")
End Function

Function ModHerreriA(ByVal clase As eClass) As Single
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
Select Case clase
    Case eClass.Worker
        ModHerreriA = 1
    Case Else
        ModHerreriA = 4
End Select

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ModHerreriA de Trabajo.bas")
End Function

Function FreeMascotaIndex(ByVal UserIndex As Integer) As Integer
'***************************************************
'Author: Unknown
'Last Modification: 02/03/09
'02/03/09: ZaMa - Busca un indice libre de mascotas, revisando los types y no los indices de los npcs
'***************************************************
On Error GoTo ErrHandler
  
    Dim j As Integer
    For j = 1 To ConstantesBalance.MaxMascotas
        If UserList(UserIndex).MascotasType(j) = 0 Then
            FreeMascotaIndex = j
            Exit Function
        End If
    Next j
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function FreeMascotaIndex de Trabajo.bas")
End Function

Sub DoDomar(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
'***************************************************
'Author: Nacho (Integer)
'Last Modification: 25/05/2015
'12/15/2008: ZaMa - Limits the number of the same type of pet to 2.
'02/03/2009: ZaMa - Las criaturas domadas en zona segura, esperan afuera (desaparecen).
'01/05/2010: ZaMa - Agrego bonificacion 11% para domar con flauta magica.
'25/05/2015: Nightw - Added a new formula that uses the balance modificators
'08/07/2016: Anagrama - Removida la bonificacion de 20% a domar con flauta elfica.
'***************************************************

On Error GoTo ErrHandler

    Dim puntosDomar As Integer
    Dim puntosRequeridos As Integer
    Dim CanStay As Boolean
    Dim petType As Integer
    Dim NroPets As Integer
    
    
    If Npclist(NpcIndex).MaestroUser = UserIndex Then
        Call WriteConsoleMsg(UserIndex, "Ya domaste a esa criatura.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    With UserList(UserIndex)
        If .NroMascotas < ConstantesBalance.MaxMascotas Then
                
            If Npclist(NpcIndex).flags.ItemToTame <> 0 And Npclist(NpcIndex).flags.ItemToTame <> .Invent.AnilloEqpObjIndex Then
                Call WriteConsoleMsg(UserIndex, "No posees el objeto necesario para domar esta criatura.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        
            If Npclist(NpcIndex).MaestroNpc > 0 Or Npclist(NpcIndex).MaestroUser > 0 Then
                Call WriteConsoleMsg(UserIndex, "La criatura ya tiene amo.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
            
            If Not PuedeDomarMascota(UserIndex, NpcIndex) Then
                Call WriteConsoleMsg(UserIndex, "No puedes domar más criaturas del mismo tipo.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
                        
            'Nueva fórmula para doma que usa un modificador de clase: [Skills en doma*Carisma*Modificador]: Puntos de doma
            puntosDomar = CInt(GetSkills(UserIndex, eSkill.Domar)) * CInt(.Stats.UserAtributos(eAtributos.Carisma)) * _
                          ModDoma(.clase)

            ' 20% de bonificacion
            'If .Invent.AnilloEqpObjIndex = FLAUTAELFICA Then
            '    puntosRequeridos = Npclist(NpcIndex).flags.Domable * 0.8
            'End If
            
            ' 11% de bonificacion
            If .Invent.AnilloEqpObjIndex = ConstantesItems.FlautaMagica Then
                puntosRequeridos = Npclist(NpcIndex).flags.Domable * 0.89
            Else
                puntosRequeridos = Npclist(NpcIndex).flags.Domable
            End If
            
            If puntosRequeridos <= puntosDomar And RandomNumber(1, 5) = 1 Then
                
                Dim index As Integer
                
                'El user que lo domo tiene otras mascotas?
                If .NroMascotas > 0 Then
                    For index = 1 To ConstantesBalance.MaxMascotas
                        If .MascotasIndex(index) > 0 Then
                            ' Si estaba atacando a la nueva mascota, deja de atacar
                            If Npclist(.MascotasIndex(index)).TargetNPC = NpcIndex Then
                                Call FollowAmo(.MascotasIndex(index))
                            End If
                        End If
                    Next index
                End If
                
                If .flags.AtacadoPorNpc = NpcIndex Then .flags.AtacadoPorNpc = 0
                .NroMascotas = .NroMascotas + 1
                
                index = FreeMascotaIndex(UserIndex)
                .MascotasIndex(index) = NpcIndex
                .MascotasType(index) = Npclist(NpcIndex).Numero
                
                Npclist(NpcIndex).MaestroUser = UserIndex
                Npclist(NpcIndex).MenuIndex = eMenues.ieMascota
                
                Call FollowAmo(NpcIndex)
                Call ReSpawnNpc(Npclist(NpcIndex))
                
                Call WriteConsoleMsg(UserIndex, "La criatura te ha aceptado como su amo.", FontTypeNames.FONTTYPE_INFO)
                
                ' Set the last tamed npc
                .flags.LastTamedPet = Npclist(NpcIndex).Numero
                
                ' Es zona segura?
                CanStay = (MapInfo(.Pos.Map).Pk = True)
                
                If Not CanStay Then
                    petType = Npclist(NpcIndex).Numero
                    NroPets = .NroMascotas
                    
                    Call QuitarNPC(NpcIndex)
                    
                    .MascotasType(index) = petType
                    .NroMascotas = NroPets
                    
                    Call WriteConsoleMsg(UserIndex, "No se permiten mascotas en zona segura. Éstas te esperarán afuera.", FontTypeNames.FONTTYPE_INFO)
                End If
                
                Call SubirSkill(UserIndex, eSkill.Domar, True)
        
            Else
                If Not .flags.UltimoMensaje = 5 Then
                    Call WriteConsoleMsg(UserIndex, "No has logrado domar la criatura.", FontTypeNames.FONTTYPE_INFO)
                    .flags.UltimoMensaje = 5
                End If
                
                Call SubirSkill(UserIndex, eSkill.Domar, False)
            End If
        Else
            Call WriteConsoleMsg(UserIndex, "No puedes controlar más criaturas.", FontTypeNames.FONTTYPE_INFO)
        End If
    End With
    
    Exit Sub

ErrHandler:
    Call LogError("Error en DoDomar. Error " & Err.Number & " : " & Err.Description)

End Sub

''
' Checks if the user can tames a pet.
'
' @param integer userIndex The user id from who wants tame the pet.
' @param integer NPCindex The index of the npc to tome.
' @return boolean True if can, false if not.
Private Function PuedeDomarMascota(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'This function checks how many NPCs of the same type have
'been tamed by the user.
'Returns True if that amount is less than two.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim numMascotas As Long
    
    For I = 1 To ConstantesBalance.MaxMascotas
        If UserList(UserIndex).MascotasType(I) = Npclist(NpcIndex).Numero Then
            numMascotas = numMascotas + 1
        End If
    Next I
    
    If numMascotas < 1 Then PuedeDomarMascota = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function PuedeDomarMascota de Trabajo.bas")
End Function

Sub DoAdminInvisible(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 12/01/2010 (ZaMa)
'Makes an admin invisible o visible.
'13/07/2009: ZaMa - Now invisible admins' chars are erased from all clients, except from themselves.
'12/01/2010: ZaMa - Los druidas pierden la inmunidad de ser atacados cuando pierden el efecto del mimetismo.
'***************************************************
On Error GoTo ErrHandler
  
    
    With UserList(UserIndex)
        If .flags.AdminInvisible = 0 Then
            ' Sacamos el mimetizmo
            If .flags.Mimetizado <> 0 Then
                Call EndMimic(UserIndex, False, False)
            End If
            
            .flags.AdminInvisible = 1
            .flags.invisible = 1
            .flags.Oculto = 1
            .flags.OldBody = .Char.body
            .flags.OldHead = .Char.head
            .Char.body = 0
            .Char.head = 0
            
            ' Solo el admin sabe que se hace invi
            Call EnviarDatosASlot(UserIndex, PrepareMessageSetInvisible(.Char.CharIndex, True))
            'Le mandamos el mensaje para que borre el personaje a los clientes que estén cerca
            Call SendData(SendTarget.ToPCAreaButIndex, UserIndex, PrepareMessageCharacterRemove(.Char.CharIndex))
        Else
            .flags.AdminInvisible = 0
            .flags.invisible = 0
            .flags.Oculto = 0
            .Counters.TiempoOculto = 0
            .Char.body = .flags.OldBody
            .Char.head = .flags.OldHead
            
            ' Solo el admin sabe que se hace visible
            Call EnviarDatosASlot(UserIndex, PrepareMessageCharacterChange(.Char.body, .Char.head, .Char.heading, _
            .Char.CharIndex, .Char.WeaponAnim, .Char.ShieldAnim, .Char.FX, .Char.Loops, .Char.CascoAnim))
            Call EnviarDatosASlot(UserIndex, PrepareMessageSetInvisible(.Char.CharIndex, False))
             
            'Le mandamos el mensaje para crear el personaje a los clientes que estén cerca
            Call MakeUserChar(True, .Pos.Map, UserIndex, .Pos.Map, .Pos.X, .Pos.Y, True)
        End If
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoAdminInvisible de Trabajo.bas")
End Sub

Sub TratarDeHacerFogata(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

Dim Suerte As Byte
Dim exito As Byte
Dim Obj As Obj
Dim posMadera As WorldPos

If Not LegalPos(Map, X, Y) Then Exit Sub

With posMadera
    .Map = Map
    .X = X
    .Y = Y
End With

If MapData(Map, X, Y).ObjInfo.ObjIndex <> ConstantesItems.Leña And MapData(Map, X, Y).ObjInfo.ObjIndex <> ConstantesItems.LeñaElfica Then
    Call WriteConsoleMsg(UserIndex, "Necesitas clickear sobre leña para hacer ramitas.", FontTypeNames.FONTTYPE_INFO)
    Exit Sub
End If

If Distancia(posMadera, UserList(UserIndex).Pos) > 2 Then
    Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos para prender la fogata.", FontTypeNames.FONTTYPE_INFO)
    Exit Sub
End If

If UserList(UserIndex).flags.Muerto = 1 Then
    Call WriteConsoleMsg(UserIndex, "No puedes hacer fogatas estando muerto.", FontTypeNames.FONTTYPE_INFO)
    Exit Sub
End If

If MapData(Map, X, Y).ObjInfo.Amount < 3 Then
    Call WriteConsoleMsg(UserIndex, "Necesitas por lo menos tres troncos para hacer una fogata.", FontTypeNames.FONTTYPE_INFO)
    Exit Sub
End If

Dim SupervivenciaSkill As Byte

SupervivenciaSkill = GetSkills(UserIndex, eSkill.Supervivencia)

If SupervivenciaSkill < 6 Then
    Suerte = 3
ElseIf SupervivenciaSkill <= 34 Then
    Suerte = 2
Else
    Suerte = 1
End If

exito = RandomNumber(1, Suerte)

If exito = 1 Then
    If MapData(Map, X, Y).ObjInfo.ObjIndex = ConstantesItems.Leña Then
        Obj.ObjIndex = ConstantesItems.FogataApagada
    Else
        Obj.ObjIndex = ConstantesItems.RamitaElfica
    End If
    
    Obj.Amount = MapData(Map, X, Y).ObjInfo.Amount \ 3
    
    Call WriteConsoleMsg(UserIndex, "Has hecho " & Obj.Amount & " fogata.", FontTypeNames.FONTTYPE_INFO)
    
    Call MakeObj(Obj, Map, X, Y)
    
    'Seteamos la fogata como el nuevo TargetObj del user
    UserList(UserIndex).flags.TargetObj = ConstantesItems.FogataApagada
    
    Call SubirSkill(UserIndex, eSkill.Supervivencia, True)
Else
    '[CDT 17-02-2004]
    If Not UserList(UserIndex).flags.UltimoMensaje = 10 Then
        Call WriteConsoleMsg(UserIndex, "No has podido hacer la fogata.", FontTypeNames.FONTTYPE_INFO)
        UserList(UserIndex).flags.UltimoMensaje = 10
    End If
    '[/CDT]
    
    Call SubirSkill(UserIndex, eSkill.Supervivencia, False)
    
    
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub TratarDeHacerFogata de Trabajo.bas")
End Sub

Public Sub DoPescar(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 24/01/2015
'16/11/2009: ZaMa - Implementado nuevo sistema de extraccion.
'11/05/2010: ZaMa - Arreglo formula de maximo de items contruibles/extraibles.
'05/13/2010: Pato - Refix a la formula de maximo de items construibles/extraibles.
'22/05/2010: ZaMa - Los caos ya no suben plebe al trabajar.
'28/05/2010: ZaMa - Los pks no suben plebe al trabajar.
'24/01/2015: D'Artagnan - Fishing rod and code optimization.
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler

Dim Suerte As Integer
Dim res As Integer
Dim CantidadItems As Integer
Dim skill As Integer
Dim nAmount As Integer

With UserList(UserIndex)
    If .clase = eClass.Worker Then
        Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoPescarPescador)
    Else
        Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoPescarGeneral)
    End If
    
    skill = GetSkills(UserIndex, eSkill.Pesca)
    Suerte = Int(-0.00125 * skill * skill - 0.3 * skill + 49)
    
    res = RandomNumber(1, Suerte)
    
    If res <= 6 Then
        If .clase = eClass.Worker Then
            CantidadItems = MaxItemsExtraibles(.Stats.ELV)
            nAmount = RandomNumber(1, CantidadItems)
        Else
            nAmount = 1
        End If
        
        Call AddInventoryItem(UserIndex, Pescado, nAmount)
        Call WriteConsoleMsg(UserIndex, "¡Has pescado un lindo pez!", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
        
        ' Fishing rod.
        If RandomNumber(1, 10000) = 5000 Then
            Call AddInventoryItem(UserIndex, RED_PESCA, 1)
            Call WriteConsoleMsg(UserIndex, "¡Has obtenido una red de pesca!", FontTypeNames.FONTTYPE_INFO, _
                                 eMessageType.Trabajo)
        End If
        
        Call SubirSkill(UserIndex, eSkill.Pesca, True)
    Else
        '[CDT 17-02-2004]
        If Not .flags.UltimoMensaje = 6 Then
          Call WriteConsoleMsg(UserIndex, "¡No has pescado nada!", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
          .flags.UltimoMensaje = 6
        End If
        '[/CDT]
        
        Call SubirSkill(UserIndex, eSkill.Pesca, False)
    End If
    
    If Not criminal(UserIndex) Or .flags.Seguro = False Then
        .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
        If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
            .Reputacion.PlebeRep = ConstantesBalance.MaxRep
    End If
    
    .Counters.Trabajando = .Counters.Trabajando + 1
End With

Exit Sub

ErrHandler:
    Call LogError("Error en DoPescar. Error " & Err.Number & " : " & Err.Description)
End Sub

Public Sub DoPescarRed(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 24/01/2015
'12/10/2014: D'Artagnan - Surprise items.
'24/01/2015: D'Artagnan - New logic and code optimization.
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler

    Dim iSkill As Integer
    Dim Suerte As Integer
    Dim res As Integer
    Dim EsPescador As Boolean
    Dim CantidadItems As Integer
    Dim nAmount As Integer
    Dim nItemID As Integer
    
    With UserList(UserIndex)
    
        If .clase = eClass.Worker Then
            Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoPescarPescador)
            EsPescador = True
        Else
            Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoPescarGeneral)
            EsPescador = False
        End If
        
        iSkill = GetSkills(UserIndex, eSkill.Pesca)
        
        ' m = (60-11)/(1-10)
        ' y = mx - m*10 + 11
        
        Suerte = Int(-0.00125 * iSkill * iSkill - 0.3 * iSkill + 49)

        If Suerte > 0 Then
            res = RandomNumber(1, Suerte)
            
            If res <= 6 Then
                If EsPescador Then
                    CantidadItems = MaxItemsExtraibles(.Stats.ELV)
                    nAmount = RandomNumber(1, CantidadItems)
                Else
                    nAmount = 1
                End If
                
                If RandomNumber(0, 100) < 50 Then
                    nItemID = 544  ' "Pez dorado"
                ElseIf RandomNumber(0, 100) < 25 Then
                    nItemID = 546  ' "Merluza"
                ElseIf RandomNumber(0, 100) < 12 Then
                    nItemID = 545  ' "Pez espada"
                ElseIf RandomNumber(1, 10000) = 5000 Then
                    nItemID = 775  ' "Hipocampo"
                Else
                    nItemID = Pescado
                End If
                
                Call AddInventoryItem(UserIndex, nItemID, nAmount)
                Call WriteConsoleMsg(UserIndex, "¡Has pescado algunos peces!", FontTypeNames.FONTTYPE_INFO)
                
                ' Surprise items.
                If .flags.Navegando = 1 Then
                    If RandomNumber(0, 20000) < 5 Then
                        If .Pos.Map = 201 Or .Pos.Map = 283 Or .Pos.Map = 284 Or _
                           .Pos.Map = 285 Or .Pos.Map = 132 Then
                            ' Pirate chest.
                            nItemID = 1127
                        Else
                            ' Simple chest.
                            nItemID = 1126
                        End If
                
                        Call AddInventoryItem(UserIndex, nItemID, 1)
                        Call WriteConsoleMsg(UserIndex, _
                            "¡Has obtenido un cofre" & IIf(nItemID = 1127, " pirata", "") & "!", _
                            FontTypeNames.FONTTYPE_INFOBOLD)
                    End If
                End If
                
                Call SubirSkill(UserIndex, eSkill.Pesca, True)
            Else
                If Not .flags.UltimoMensaje = 6 Then
                  Call WriteConsoleMsg(UserIndex, "¡No has pescado nada!", FontTypeNames.FONTTYPE_INFO)
                  .flags.UltimoMensaje = 6
                End If
                
                Call SubirSkill(UserIndex, eSkill.Pesca, False)
            End If
        End If
        
        If Not criminal(UserIndex) Or .flags.Seguro = False Then
            .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
            If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then .Reputacion.PlebeRep = ConstantesBalance.MaxRep
        End If
     .Counters.Trabajando = .Counters.Trabajando + 1
    End With
    
    Exit Sub

ErrHandler:
    Call LogError("Error en DoPescarRed")
End Sub

''
' Try to steal an item / gold to another character
'
' @param LadrOnIndex Specifies reference to user that stoles
' @param VictimaIndex Specifies reference to user that is being stolen

Public Sub DoRobar(ByVal LadrOnIndex As Integer, ByVal VictimaIndex As Integer)
'*************************************************
'Author: Unknown
'Last modified: 05/04/2010
'Last Modification By: ZaMa
'24/07/08: Marco - Now it calls to WriteUpdateGold(VictimaIndex and LadrOnIndex) when the thief stoles gold. (MarKoxX)
'27/11/2009: ZaMa - Optimizacion de codigo.
'18/12/2009: ZaMa - Los ladrones ciudas pueden robar a pks.
'01/04/2010: ZaMa - Los ladrones pasan a robar oro acorde a su nivel.
'05/04/2010: ZaMa - Los armadas no pueden robarle a ciudadanos jamas.
'23/04/2010: ZaMa - No se puede robar mas sin energia.
'23/04/2010: ZaMa - El alcance de robo pasa a ser de 1 tile.
'08/11/2015: D'Artagnan - On failure, earn skill experience as it would on success.
'*************************************************

On Error GoTo ErrHandler

    Dim OtroUserIndex As Integer

    If Not MapInfo(UserList(VictimaIndex).Pos.Map).Pk Then Exit Sub
    
    If UserList(VictimaIndex).flags.EnConsulta Then
        Call WriteConsoleMsg(LadrOnIndex, "¡¡¡No puedes robar a usuarios en consulta!!!", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    With UserList(LadrOnIndex)
    
        If Not criminal(LadrOnIndex) And .flags.Seguro Then
            If Not criminal(VictimaIndex) Then
                Call WriteConsoleMsg(LadrOnIndex, "Debes quitarte el seguro para robarle a un ciudadano.", FontTypeNames.FONTTYPE_FIGHT)
                Exit Sub
            End If
        Else
            If .Faccion.ArmadaReal = 1 Then
                If Not criminal(VictimaIndex) Then
                    Call WriteConsoleMsg(LadrOnIndex, "Los miembros del ejército real no tienen permitido robarle a ciudadanos.", FontTypeNames.FONTTYPE_FIGHT)
                    Exit Sub
                End If
            End If
        End If
        
        ' Caos robando a caos?
        If UserList(VictimaIndex).Faccion.FuerzasCaos = 1 And .Faccion.FuerzasCaos = 1 Then
            Call WriteConsoleMsg(LadrOnIndex, "No puedes robar a otros miembros de la legión oscura.", FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        
        If TriggerZonaPelea(LadrOnIndex, VictimaIndex) <> TRIGGER6_AUSENTE Then Exit Sub
    
        
        ' Tiene energia?
        If .Stats.MinSta < 15 Then
            If .Genero = eGenero.Hombre Then
                Call WriteConsoleMsg(LadrOnIndex, "Estás muy cansado para robar.", FontTypeNames.FONTTYPE_INFO)
            Else
                Call WriteConsoleMsg(LadrOnIndex, "Estás muy cansada para robar.", FontTypeNames.FONTTYPE_INFO)
            End If
            
            Exit Sub
        End If
        
        ' Quito energia
        Call QuitarSta(LadrOnIndex, 15)
        
        Dim GuantesHurto As Boolean
    
        If .Invent.AnilloEqpObjIndex = ConstantesItems.GuanteHurto Then GuantesHurto = True
        
        If UserList(VictimaIndex).flags.Privilegios And PlayerType.User Then
            
            Dim Suerte As Integer
            Dim res As Integer
            Dim RobarSkill As Byte
            
            RobarSkill = GetSkills(LadrOnIndex, eSkill.Robar)
                
            If RobarSkill <= 10 Then
                Suerte = 35
            ElseIf RobarSkill <= 20 Then
                Suerte = 30
            ElseIf RobarSkill <= 30 Then
                Suerte = 28
            ElseIf RobarSkill <= 40 Then
                Suerte = 24
            ElseIf RobarSkill <= 50 Then
                Suerte = 22
            ElseIf RobarSkill <= 60 Then
                Suerte = 20
            ElseIf RobarSkill <= 70 Then
                Suerte = 18
            ElseIf RobarSkill <= 80 Then
                Suerte = 15
            ElseIf RobarSkill <= 90 Then
                Suerte = 10
            ElseIf RobarSkill < 100 Then
                Suerte = 7
            Else
                Suerte = 5
            End If
            
            res = RandomNumber(1, Suerte)
                
            If res < 3 Then 'Exito robo
                If isTradingWithUser(VictimaIndex) Then
                    OtroUserIndex = getTradingUser(VictimaIndex)
                    
                    If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
                        Call WriteConsoleMsg(VictimaIndex, "¡¡Comercio cancelado, te están robando!!", FontTypeNames.FONTTYPE_TALK)
                        Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
                        
                        Call LimpiarComercioSeguro(VictimaIndex)
                        Call Protocol.FlushBuffer(OtroUserIndex)
                    End If
                End If
               
                If (RandomNumber(1, 50) < 25) And (.clase = eClass.Thief) Then
                    If TieneObjetosRobables(VictimaIndex) Then
                        Call RobarObjeto(LadrOnIndex, VictimaIndex)
                    Else
                        Call WriteConsoleMsg(LadrOnIndex, UserList(VictimaIndex).Name & " no tiene objetos.", FontTypeNames.FONTTYPE_INFO)
                    End If
                Else 'Roba oro
                    If UserList(VictimaIndex).Stats.GLD > 0 Then
                        Dim N As Long
                        
                        If .clase = eClass.Thief Then
                        ' Si no tine puestos los guantes de hurto roba un 50% menos. Pablo (ToxicWaste)
                            If GuantesHurto Then
                                N = RandomNumber(.Stats.ELV * 50, .Stats.ELV * 100)
                            Else
                                N = RandomNumber(.Stats.ELV * 25, .Stats.ELV * 50)
                            End If
                        Else
                            N = RandomNumber(1, 100)
                        End If
                        If N > UserList(VictimaIndex).Stats.GLD Then N = UserList(VictimaIndex).Stats.GLD
                        UserList(VictimaIndex).Stats.GLD = UserList(VictimaIndex).Stats.GLD - N
                        
                        .Stats.GLD = .Stats.GLD + N
                        If .Stats.GLD > ConstantesBalance.MaxOro Then _
                            .Stats.GLD = ConstantesBalance.MaxOro
                        
                        Call WriteConsoleMsg(LadrOnIndex, "Le has robado " & N & " monedas de oro a " & UserList(VictimaIndex).Name, FontTypeNames.FONTTYPE_INFO)
                        Call WriteUpdateGold(LadrOnIndex) 'Le actualizamos la billetera al ladron
                        
                        Call WriteUpdateGold(VictimaIndex) 'Le actualizamos la billetera a la victima
                        Call FlushBuffer(VictimaIndex)
                    Else
                        Call WriteConsoleMsg(LadrOnIndex, UserList(VictimaIndex).Name & " no tiene oro.", FontTypeNames.FONTTYPE_INFO)
                    End If
                End If
            Else
                Call WriteConsoleMsg(LadrOnIndex, "¡No has logrado robar nada!", FontTypeNames.FONTTYPE_INFO)
                Call WriteConsoleMsg(VictimaIndex, "¡" & .Name & " ha intentado robarte!", FontTypeNames.FONTTYPE_INFO)
                Call FlushBuffer(VictimaIndex)
            End If
            
            Call SubirSkill(LadrOnIndex, eSkill.Robar, True)
        
            If Not criminal(LadrOnIndex) Then
                If Not criminal(VictimaIndex) Then
                    Call VolverCriminal(LadrOnIndex)
                End If
            End If
            
            ' Se pudo haber convertido si robo a un ciuda
            If criminal(LadrOnIndex) Then
                .Reputacion.LadronesRep = .Reputacion.LadronesRep + ConstantesReputacion.Ladron
                If .Reputacion.LadronesRep > ConstantesBalance.MaxRep Then _
                    .Reputacion.LadronesRep = ConstantesBalance.MaxRep
            End If
        End If
    End With

Exit Sub

ErrHandler:
    Call LogError("Error en DoRobar. Error " & Err.Number & " : " & Err.Description)

End Sub

''
' Check if one item is stealable
'
' @param VictimaIndex Specifies reference to victim
' @param Slot Specifies reference to victim's inventory slot
' @return If the item is stealable
Public Function ObjEsRobable(ByVal VictimaIndex As Integer, ByVal Slot As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
' Agregué los barcos
' Esta funcion determina qué objetos son robables.
' 22/05/2010: Los items newbies ya no son robables.
' 28/02/2015: D'Artagnan - Factional items can be stolen.
'***************************************************
On Error GoTo ErrHandler
  

    Dim OI As Integer
    
    OI = UserList(VictimaIndex).Invent.Object(Slot).ObjIndex
    
    With ObjData(OI)
        ObjEsRobable = _
            .OBJType <> eOBJType.otLlaves And _
            UserList(VictimaIndex).Invent.Object(Slot).Equipped = 0 And _
            .OBJType <> eOBJType.otBarcos And _
            Not ItemNewbie(OI) And _
            .Intransferible = 0 And _
            .NoRobable = 0 And _
            Not IsSecondaryArmour(OI)
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ObjEsRobable de Trabajo.bas")
End Function

Public Function ThiefRestoreBoatAppearance(ByVal UserIndex As Integer) As Boolean
'***************************************************
'Author: D'Artagnan
'Last Modification: 13/01/2010
'Switch from ghostly boat to normal appearance.
'Retrun True if succeed, False otherwise.
'***************************************************
On Error GoTo ErrHandler
  
    With UserList(UserIndex)
        ' Must be Thief and sailing.
        If .flags.Navegando = 1 And .clase = eClass.Thief Then
            ' Switch to normal boat body.
            Call ToggleBoatBody(UserIndex)
            ' Update client.
            Call ChangeUserChar(UserIndex, .Char.body, .Char.head, .Char.heading, ConstantesGRH.NingunArma, _
                                ConstantesGRH.NingunEscudo, ConstantesGRH.NingunCasco)
            Call WriteConsoleMsg(UserIndex, "¡Has recuperado tu apariencia normal!", _
                                 FontTypeNames.FONTTYPE_INFO)
            ThiefRestoreBoatAppearance = True
        End If
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ThiefRestoreBoatAppearance de Trabajo.bas")
End Function

''
' Try to steal an item to another character
'
' @param LadrOnIndex Specifies reference to user that stoles
' @param VictimaIndex Specifies reference to user that is being stolen
Public Sub RobarObjeto(ByVal LadrOnIndex As Integer, ByVal VictimaIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 02/04/2010
'02/04/2010: ZaMa - Modifico la cantidad de items robables por el ladron.
'***************************************************
On Error GoTo ErrHandler
  

Dim flag As Boolean
Dim I As Integer

flag = False

With UserList(VictimaIndex)
    If RandomNumber(1, 12) < 6 Then 'Comenzamos por el principio o el final?
        I = 1
        Do While Not flag And I <= .CurrentInventorySlots
            'Hay objeto en este slot?
            If .Invent.Object(I).ObjIndex > 0 Then
               If ObjEsRobable(VictimaIndex, I) Then
                     If RandomNumber(1, 10) < 4 Then flag = True
               End If
            End If
            If Not flag Then I = I + 1
        Loop
    Else
        I = .CurrentInventorySlots
        Do While Not flag And I > 0
          'Hay objeto en este slot?
          If .Invent.Object(I).ObjIndex > 0 Then
             If ObjEsRobable(VictimaIndex, I) Then
                   If RandomNumber(1, 10) < 4 Then flag = True
             End If
          End If
          If Not flag Then I = I - 1
        Loop
    End If
    
    If flag Then
        Dim MiObj As Obj
        Dim num As Integer
        Dim ObjAmount As Integer
        
        ObjAmount = .Invent.Object(I).Amount
        
        'Cantidad al azar entre el 5% y el 10% del total, con minimo 1.
        num = MaximoInt(1, RandomNumber(ObjAmount * 0.05, ObjAmount * 0.1))
                                    
        MiObj.Amount = num
        MiObj.ObjIndex = .Invent.Object(I).ObjIndex
        
        Call QuitarUserInvItem(VictimaIndex, I, num)
                    
        If Not MeterItemEnInventario(LadrOnIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(LadrOnIndex).Pos, MiObj)
        End If
        
        If UserList(LadrOnIndex).clase = eClass.Thief Then
            Call WriteConsoleMsg(LadrOnIndex, "Has robado " & MiObj.Amount & " " & ObjData(MiObj.ObjIndex).Name, FontTypeNames.FONTTYPE_INFO)
        Else
            Call WriteConsoleMsg(LadrOnIndex, "Has hurtado " & MiObj.Amount & " " & ObjData(MiObj.ObjIndex).Name, FontTypeNames.FONTTYPE_INFO)
        End If
    Else
        Call WriteConsoleMsg(LadrOnIndex, "No has logrado robar ningún objeto.", FontTypeNames.FONTTYPE_INFO)
    End If

    'If exiting, cancel de quien es robado
    Call CancelExit(VictimaIndex)
End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RobarObjeto de Trabajo.bas")
End Sub

Public Sub DoApuñalar(ByVal UserIndex As Integer, ByVal VictimNpcIndex As Integer, ByVal VictimUserIndex As Integer, ByVal daño As Long, Optional ByVal head As Byte = 0)
'***************************************************
'Autor: Nacho (Integer) & Unknown (orginal version)
'Last Modification: 04/17/08 - (NicoNZ)
'Simplifique la cuenta que hacia para sacar la suerte
'y arregle la cuenta que hacia para sacar el daño
'***************************************************
On Error GoTo ErrHandler
  
    Dim Suerte As Integer
    Dim skill As Integer
    Dim tmpDaño As Integer
    
    skill = GetSkills(UserIndex, eSkill.Apuñalar)
    
    Select Case UserList(UserIndex).clase
        Case eClass.Assasin
            If VictimUserIndex <> 0 Then
                Suerte = Int(((0.00003 * skill - 0.002) * skill + 0.098) * skill + 4.25)
            Else
                Suerte = ConstantesCombate.AssassinNpcStabChance '24
            End If
        Case eClass.Cleric, eClass.Thief
            Suerte = Int(((0.000003 * skill + 0.0006) * skill + 0.0107) * skill + 4.93)
        
        Case eClass.Bard, eClass.Paladin
            Suerte = Int(((0.000002 * skill + 0.0002) * skill + 0.032) * skill + 4.81)
        
        Case Else
            Suerte = Int(0.0361 * skill + 4.39)
    End Select
    
    
    If RandomNumber(0, 100) < Suerte Then
        If VictimUserIndex <> 0 Then
            If UserList(UserIndex).clase = eClass.Assasin Then
                tmpDaño = daño + Round((daño * UserList(UserIndex).Stats.ELV * 1.15) / 100)
                If tmpDaño > Round(daño * 1.4) Then
                    daño = Round(daño * 1.4, 0)
                Else
                    daño = tmpDaño
                End If
             Else
                tmpDaño = daño + Round((daño * UserList(UserIndex).Stats.ELV * 1.43) / 100)
                If tmpDaño > Round(daño * 1.5) Then
                    daño = Round(daño * 1.5, 0)
                Else
                    daño = tmpDaño
                End If
            End If
            
            With UserList(VictimUserIndex)
                If head = 0 Then
                    If .Invent.EscudoEqpObjIndex > 0 Then
                        daño = daño - ObjData(.Invent.EscudoEqpObjIndex).ReduccionApu
                    End If
                End If
                .Stats.MinHp = .Stats.MinHp - daño
                Call WriteConsoleMsg(UserIndex, "Has apuñalado a " & .Name & " por " & daño, FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
                Call WriteConsoleMsg(VictimUserIndex, "Te ha apuñalado " & UserList(UserIndex).Name & " por " & daño, FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
            End With
            
            Call FlushBuffer(VictimUserIndex)
        Else
            Npclist(VictimNpcIndex).Stats.MinHp = Npclist(VictimNpcIndex).Stats.MinHp - Int(daño * 2)
            Call WriteConsoleMsg(UserIndex, "Has apuñalado la criatura por " & Int(daño * 2), FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
            '[Alejo]
            Call CalcularDarExp(UserIndex, VictimNpcIndex, daño * 2)
        End If
        
        Call SubirSkill(UserIndex, eSkill.Apuñalar, True)
    Else
        Call WriteConsoleMsg(UserIndex, "¡No has logrado apuñalar a tu enemigo!", FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
        Call SubirSkill(UserIndex, eSkill.Apuñalar, False)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoApuñalar de Trabajo.bas")
End Sub

Public Sub DoAcuchillar(ByVal UserIndex As Integer, ByVal VictimNpcIndex As Integer, ByVal VictimUserIndex As Integer, ByVal daño As Integer)
'***************************************************
'Autor: ZaMa
'Last Modification: 12/01/2010
'***************************************************
On Error GoTo ErrHandler
  

    If RandomNumber(1, 100) <= ConstantesCombate.ProbAcuchillar Then
        daño = Int(daño * ConstantesCombate.DañoAcuchillar)
        
        If VictimUserIndex <> 0 Then
        
            With UserList(VictimUserIndex)
                .Stats.MinHp = .Stats.MinHp - daño
                Call WriteConsoleMsg(UserIndex, "Has acuchillado a " & .Name & " por " & daño, FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
                Call WriteConsoleMsg(VictimUserIndex, UserList(UserIndex).Name & " te ha acuchillado por " & daño, FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
            End With
            
        Else
        
            Npclist(VictimNpcIndex).Stats.MinHp = Npclist(VictimNpcIndex).Stats.MinHp - daño
            Call WriteConsoleMsg(UserIndex, "Has acuchillado a la criatura por " & daño, FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
            Call CalcularDarExp(UserIndex, VictimNpcIndex, daño)
        
        End If
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoAcuchillar de Trabajo.bas")
End Sub

Public Sub DoGolpeCritico(ByVal UserIndex As Integer, ByVal VictimNpcIndex As Integer, ByVal VictimUserIndex As Integer, ByVal daño As Long)
'***************************************************
'Autor: Pablo (ToxicWaste)
'Last Modification: 28/01/2007
'01/06/2010: ZaMa - Valido si tiene arma equipada antes de preguntar si es vikinga.
'***************************************************
On Error GoTo ErrHandler
  
    Dim Suerte As Integer
    Dim skill As Integer
    Dim WeaponIndex As Integer
    
    With UserList(UserIndex)
        ' Es bandido?
        If .clase <> eClass.Bandit Then Exit Sub
        
        WeaponIndex = .Invent.WeaponEqpObjIndex
    End With
    
    ' Only allowed to do critical hits with a weapon
    If WeaponIndex <= 0 Then Exit Sub
      
        ' Si no es 2 filos, mazo de juicio o espada de plata no hay critico
    If ObjData(WeaponIndex).Critical Then
    
            skill = GetSkills(UserIndex, eSkill.Wrestling)
    
    
        Suerte = Int((((0.00000003 * skill + 0.000006) * skill + 0.000107) * skill + 0.0893) * 100)
    
        If RandomNumber(1, 100) <= Suerte Then
    
            daño = Int(daño * 0.75)
        
            If VictimUserIndex <> 0 Then
            
                With UserList(VictimUserIndex)
                    .Stats.MinHp = .Stats.MinHp - daño
                    Call WriteConsoleMsg(UserIndex, "Has golpeado críticamente a " & .Name & " por " & daño & ".", FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
                    Call WriteConsoleMsg(VictimUserIndex, UserList(UserIndex).Name & " te ha golpeado críticamente por " & daño & ".", FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
                End With
            
            Else
        
                Npclist(VictimNpcIndex).Stats.MinHp = Npclist(VictimNpcIndex).Stats.MinHp - daño
                Call WriteConsoleMsg(UserIndex, "Has golpeado críticamente a la criatura por " & daño & ".", FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
                Call CalcularDarExp(UserIndex, VictimNpcIndex, daño)
            
            End If
        
        End If
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoGolpeCritico de Trabajo.bas")
End Sub

Public Sub QuitarSta(ByVal UserIndex As Integer, ByVal Cantidad As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    UserList(UserIndex).Stats.MinSta = UserList(UserIndex).Stats.MinSta - Cantidad
    If UserList(UserIndex).Stats.MinSta < 0 Then UserList(UserIndex).Stats.MinSta = 0
    Call WriteUpdateSta(UserIndex)
    
Exit Sub

ErrHandler:
    Call LogError("Error en QuitarSta. Error " & Err.Number & " : " & Err.Description)
    
End Sub

Public Sub DoTalar(ByVal UserIndex As Integer, Optional ByVal DarMaderaElfica As Boolean = False)
'***************************************************
'Autor: Unknown
'Last Modification: 28/05/2010
'16/11/2009: ZaMa - Ahora Se puede dar madera elfica.
'16/11/2009: ZaMa - Implementado nuevo sistema de extraccion.
'11/05/2010: ZaMa - Arreglo formula de maximo de items contruibles/extraibles.
'05/13/2010: Pato - Refix a la formula de maximo de items construibles/extraibles.
'22/05/2010: ZaMa - Los caos ya no suben plebe al trabajar.
'28/05/2010: ZaMa - Los pks no suben plebe al trabajar.
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler

Dim Suerte As Integer
Dim res As Integer
Dim CantidadItems As Integer
Dim skill As Integer

With UserList(UserIndex)
    If .clase = eClass.Worker Then
        Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoTalarLeñador)
    Else
        Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoTalarGeneral)
    End If
    
    skill = GetSkills(UserIndex, eSkill.Talar)
    Suerte = Int(-0.00125 * skill * skill - 0.3 * skill + 49)
    
    res = RandomNumber(1, Suerte)
    
    If res <= 6 Then
        Dim MiObj As Obj
        
        If .clase = eClass.Worker Then
            CantidadItems = MaxItemsExtraibles(.Stats.ELV)
            
            MiObj.Amount = RandomNumber(1, CantidadItems)
        Else
            MiObj.Amount = 1
        End If
        
        MiObj.ObjIndex = IIf(DarMaderaElfica, ConstantesItems.LeñaElfica, ConstantesItems.Leña)
        
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(.Pos, MiObj)
        End If
        
        Call WriteConsoleMsg(UserIndex, "¡Has conseguido algo de leña!", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
        
        Call SubirSkill(UserIndex, eSkill.Talar, True)
    Else
        '[CDT 17-02-2004]
        If Not .flags.UltimoMensaje = 8 Then
            Call WriteConsoleMsg(UserIndex, "¡No has obtenido leña!", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            .flags.UltimoMensaje = 8
        End If
        '[/CDT]
        Call SubirSkill(UserIndex, eSkill.Talar, False)
    End If
    
    If Not criminal(UserIndex) Or .flags.Seguro = False Then
        .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
        If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
            .Reputacion.PlebeRep = ConstantesBalance.MaxRep
    End If
    
    .Counters.Trabajando = .Counters.Trabajando + 1
End With

Exit Sub

ErrHandler:
    Call LogError("Error en DoTalar")

End Sub

Public Sub DoMineria(ByVal UserIndex As Integer)
'***************************************************
'Autor: Unknown
'Last Modification: 28/05/2010
'16/11/2009: ZaMa - Implementado nuevo sistema de extraccion.
'11/05/2010: ZaMa - Arreglo formula de maximo de items contruibles/extraibles.
'05/13/2010: Pato - Refix a la formula de maximo de items construibles/extraibles.
'22/05/2010: ZaMa - Los caos ya no suben plebe al trabajar.
'28/05/2010: ZaMa - Los pks no suben plebe al trabajar.
'09/07/2016: Anagrama - Ahora la plebe no sube solo si es criminal y tiene seguro activado.
'***************************************************
On Error GoTo ErrHandler

Dim Suerte As Integer
Dim res As Integer
Dim CantidadItems As Integer

With UserList(UserIndex)
    If .clase = eClass.Worker Then
        Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoExcavarMinero)
    Else
        Call QuitarSta(UserIndex, ConstantesTrabajo.EsfuerzoExcavarGeneral)
    End If
    
    Dim skill As Integer
    skill = GetSkills(UserIndex, eSkill.Mineria)
    Suerte = Int(-0.00125 * skill * skill - 0.3 * skill + 49)
    
    res = RandomNumber(1, Suerte)
    
    If res <= 5 Then
        Dim MiObj As Obj
        
        If .flags.TargetObj = 0 Then Exit Sub
        
        MiObj.ObjIndex = ObjData(.flags.TargetObj).MineralIndex
        
        If .clase = eClass.Worker Then
            CantidadItems = MaxItemsExtraibles(.Stats.ELV)
            
            MiObj.Amount = RandomNumber(1, CantidadItems)
        Else
            MiObj.Amount = 1
        End If
        
        If Not MeterItemEnInventario(UserIndex, MiObj) Then _
            Call TirarItemAlPiso(.Pos, MiObj)
        
        Call WriteConsoleMsg(UserIndex, "¡Has extraido algunos minerales!", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
        
        Call SubirSkill(UserIndex, eSkill.Mineria, True)
    Else
        '[CDT 17-02-2004]
        If Not .flags.UltimoMensaje = 9 Then
            Call WriteConsoleMsg(UserIndex, "¡No has conseguido nada!", FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            .flags.UltimoMensaje = 9
        End If
        '[/CDT]
        Call SubirSkill(UserIndex, eSkill.Mineria, False)
    End If
    
    If Not criminal(UserIndex) Or .flags.Seguro = False Then
        .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
        If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
            .Reputacion.PlebeRep = ConstantesBalance.MaxRep
    End If
    
    .Counters.Trabajando = .Counters.Trabajando + 1
End With

Exit Sub

ErrHandler:
    Call LogError("Error en Sub DoMineria")

End Sub

Public Sub DoMeditar(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 26/04/2015
'26/04/2015: D'Artagnan - Interval changed.
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        .Counters.IdleCount = 0
        
        Dim Suerte As Integer
        Dim res As Integer
        Dim cant As Integer
        Dim MeditarSkill As Byte
    
    
        'Barrin 3/10/03
        'Esperamos a que se termine de concentrar
        Dim TActual As Long
        TActual = GetTickCount() And &H7FFFFFFF
        
        Dim iInterval As Integer
        
        If .Stats.ELV <= 18 Then
            iInterval = 0
        ElseIf .Stats.ELV <= 27 Then
            iInterval = 500
        Else
            iInterval = 1000
        End If
        
        If GetInterval(TActual, .Counters.tInicioMeditar) < iInterval Then  ' [TEMPORAL] TIEMPO_INICIOMEDITAR Then
            Exit Sub
        End If
        
        If .Counters.bPuedeMeditar = False Then
            .Counters.bPuedeMeditar = True
        End If
            
        If .Stats.MinMAN >= .Stats.MaxMan Then
            Call WriteConsoleMsg(UserIndex, "Has terminado de meditar.", FontTypeNames.FONTTYPE_INFO)
            Call WriteMeditateToggle(UserIndex)
            .flags.Meditando = False
            .Char.FX = 0
            .Char.Loops = 0
            Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessageCreateFX(.Char.CharIndex, 0, 0, , 0))
            Exit Sub
        End If
        
        MeditarSkill = GetSkills(UserIndex, eSkill.Meditar)
        
        If MeditarSkill <= 10 Then
            Suerte = 35
        ElseIf MeditarSkill <= 20 Then
            Suerte = 30
        ElseIf MeditarSkill <= 30 Then
            Suerte = 28
        ElseIf MeditarSkill <= 40 Then
            Suerte = 24
        ElseIf MeditarSkill <= 50 Then
            Suerte = 22
        ElseIf MeditarSkill <= 60 Then
            Suerte = 20
        ElseIf MeditarSkill <= 70 Then
            Suerte = 18
        ElseIf MeditarSkill <= 80 Then
            Suerte = 15
        ElseIf MeditarSkill <= 90 Then
            Suerte = 10
        ElseIf MeditarSkill < 100 Then
            Suerte = 7
        Else
            Suerte = 5
        End If
        res = RandomNumber(1, Suerte)
        
        If res = 1 Then
            
            cant = Porcentaje(.Stats.MaxMan, PorcentajeRecuperoMana)
            If cant <= 0 Then cant = 1
            .Stats.MinMAN = .Stats.MinMAN + cant
            If .Stats.MinMAN > .Stats.MaxMan Then _
                .Stats.MinMAN = .Stats.MaxMan
            
            If Not .flags.UltimoMensaje = 22 Then
                Call WriteConsoleMsg(UserIndex, "¡Has recuperado " & cant & " puntos de maná!", FontTypeNames.FONTTYPE_INFO)
                .flags.UltimoMensaje = 22
            End If
            
            Call WriteUpdateMana(UserIndex)
            Call SubirSkill(UserIndex, eSkill.Meditar, True)
        Else
            Call SubirSkill(UserIndex, eSkill.Meditar, False)
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoMeditar de Trabajo.bas")
End Sub

Public Sub DoDesequipar(ByVal UserIndex As Integer, ByVal VictimIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modif: 15/04/2010
'Unequips either shield, weapon or helmet from target user.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Probabilidad As Integer
    Dim Resultado As Integer
    Dim WrestlingSkill As Byte
    Dim AlgoEquipado As Boolean
    
    With UserList(UserIndex)
        ' Si no tiene guantes de hurto no desequipa.
        If .Invent.AnilloEqpObjIndex <> ConstantesItems.GuanteHurto Then Exit Sub
        
        ' Si no esta solo con manos, no desequipa tampoco.
        If .Invent.WeaponEqpObjIndex > 0 Then Exit Sub
        
        WrestlingSkill = GetSkills(UserIndex, eSkill.Wrestling)
        
        Probabilidad = WrestlingSkill * 0.2 + .Stats.ELV * 0.66
   End With
   
   With UserList(VictimIndex)
        ' Si tiene escudo, intenta desequiparlo
        If .Invent.EscudoEqpObjIndex > 0 Then
            
            Resultado = RandomNumber(1, 100)
            
            If Resultado <= Probabilidad Then
                ' Se lo desequipo
                Call Desequipar(VictimIndex, .Invent.EscudoEqpSlot, True)
                
                Call WriteConsoleMsg(UserIndex, "Has logrado desequipar el escudo de tu oponente!", FontTypeNames.FONTTYPE_FIGHT)
                
                If .Stats.ELV < 20 Then
                    Call WriteConsoleMsg(VictimIndex, "¡Tu oponente te ha desequipado el escudo!", FontTypeNames.FONTTYPE_FIGHT)
                End If
                
                Call FlushBuffer(VictimIndex)
                
                Exit Sub
            End If
            
            AlgoEquipado = True
        End If
        
        ' No tiene escudo, o fallo desequiparlo, entonces trata de desequipar arma
        If .Invent.WeaponEqpObjIndex > 0 Then
            
            Resultado = RandomNumber(1, 100)
            
            If Resultado <= Probabilidad Then
                ' Se lo desequipo
                Call Desequipar(VictimIndex, .Invent.WeaponEqpSlot, True)
                
                Call WriteConsoleMsg(UserIndex, "¡Has logrado desarmar a tu oponente!", FontTypeNames.FONTTYPE_FIGHT)
                
                If .Stats.ELV < 20 Then
                    Call WriteConsoleMsg(VictimIndex, "¡Tu oponente te ha desarmado!", FontTypeNames.FONTTYPE_FIGHT)
                End If
                
                Call FlushBuffer(VictimIndex)
                
                Exit Sub
            End If
            
            AlgoEquipado = True
        End If
        
        ' No tiene arma, o fallo desequiparla, entonces trata de desequipar casco
        If .Invent.CascoEqpObjIndex > 0 Then
            
            Resultado = RandomNumber(1, 100)
            
            If Resultado <= Probabilidad Then
                ' Se lo desequipo
                Call Desequipar(VictimIndex, .Invent.CascoEqpSlot, True)
                
                Call WriteConsoleMsg(UserIndex, "Has logrado desequipar el casco de tu oponente!", FontTypeNames.FONTTYPE_FIGHT)
                
                If .Stats.ELV < 20 Then
                    Call WriteConsoleMsg(VictimIndex, "¡Tu oponente te ha desequipado el casco!", FontTypeNames.FONTTYPE_FIGHT)
                End If
                
                Call FlushBuffer(VictimIndex)
                
                Exit Sub
            End If
            
            AlgoEquipado = True
        End If
    
        If AlgoEquipado Then
            Call WriteConsoleMsg(UserIndex, "Tu oponente no tiene equipado items!", FontTypeNames.FONTTYPE_FIGHT)
        Else
            Call WriteConsoleMsg(UserIndex, "No has logrado desequipar ningún item a tu oponente!", FontTypeNames.FONTTYPE_FIGHT)
        End If
    
    End With


  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoDesequipar de Trabajo.bas")
End Sub

Public Sub DoHurtar(ByVal UserIndex As Integer, ByVal VictimaIndex As Integer)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modif: 03/03/2010
'Implements the pick pocket skill of the Bandit :)
'03/03/2010 - Pato: Sólo se puede hurtar si no está en trigger 6 :)
'***************************************************
On Error GoTo ErrHandler
  
Dim OtroUserIndex As Integer

If TriggerZonaPelea(UserIndex, VictimaIndex) <> TRIGGER6_AUSENTE Then Exit Sub

If UserList(UserIndex).clase <> eClass.Bandit Then Exit Sub
'Esto es precario y feo, pero por ahora no se me ocurrió nada mejor.
'Uso el slot de los anillos para "equipar" los guantes.
'Y los reconozco porque les puse DefensaMagicaMin y Max = 0
If UserList(UserIndex).Invent.AnilloEqpObjIndex <> ConstantesItems.GuanteHurto Then Exit Sub

Dim res As Integer
res = RandomNumber(1, 100)
If (res < 20) Then
    If TieneObjetosRobables(VictimaIndex) Then
    
        If isTradingWithUser(VictimaIndex) Then
            OtroUserIndex = getTradingUser(VictimaIndex)
                
            If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
                Call WriteConsoleMsg(VictimaIndex, "¡¡Comercio cancelado, te están robando!!", FontTypeNames.FONTTYPE_TALK)
                Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
                
                Call LimpiarComercioSeguro(VictimaIndex)
                Call Protocol.FlushBuffer(OtroUserIndex)
            End If
        End If
                
        Call RobarObjeto(UserIndex, VictimaIndex)
        Call WriteConsoleMsg(VictimaIndex, "¡" & UserList(UserIndex).Name & " es un Bandido!", FontTypeNames.FONTTYPE_INFO)
    Else
        Call WriteConsoleMsg(UserIndex, UserList(VictimaIndex).Name & " no tiene objetos.", FontTypeNames.FONTTYPE_INFO)
    End If
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoHurtar de Trabajo.bas")
End Sub

Public Sub DoHandInmo(ByVal UserIndex As Integer, ByVal VictimaIndex As Integer)
'***************************************************
'Author: Pablo (ToxicWaste)
'Last Modif: 17/02/2007
'Implements the special Skill of the Thief
'***************************************************
On Error GoTo ErrHandler
  
    If UserList(VictimaIndex).flags.Paralizado = 1 Then Exit Sub
    
    If Not PuedeAcuchillar(UserIndex) Then Exit Sub
    
    Dim res As Integer
    res = RandomNumber(0, 100)
    
    Debug.Print ("Formula: " & GetSkills(UserIndex, eSkill.Wrestling) * 0.2 + UserList(UserIndex).Stats.ELV * 0.75)
    
    If res < (GetSkills(UserIndex, eSkill.Wrestling) * 0.2 + UserList(UserIndex).Stats.ELV * 0.75) Then
    
        If HasPassiveAssigned(VictimaIndex, Berserk) And HasPassiveEnabled(VictimaIndex, Berserk) Then
            Call WriteConsoleMsg(UserIndex, "Las habilidades de " & UserList(VictimaIndex).Name & " lo protegen de tu habilidad inmovilizante.", FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
            Call WriteConsoleMsg(VictimaIndex, "Tu habilidades te protegen del hechizo inmovilizante de " & UserList(UserIndex).Name & ".", FontTypeNames.FONTTYPE_FIGHT, eMessageType.Combate)
            Exit Sub
        End If
    
        UserList(VictimaIndex).flags.Paralizado = 1
        UserList(VictimaIndex).Counters.Paralisis = IntervaloParalizado / 2
        
        UserList(VictimaIndex).flags.ParalizedByIndex = UserIndex
        UserList(VictimaIndex).flags.ParalizedBy = UserList(UserIndex).Name
        
        Call WriteParalizeOK(VictimaIndex)
        Call WriteConsoleMsg(UserIndex, "Tu golpe ha dejado inmóvil a tu oponente", FontTypeNames.FONTTYPE_INFO)
        Call WriteConsoleMsg(VictimaIndex, "¡El golpe te ha dejado inmóvil!", FontTypeNames.FONTTYPE_INFO)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoHandInmo de Trabajo.bas")
End Sub

Public Sub DoHandInmoNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modif: 05/09/2012
'Implements the special Skill of the Thief
'***************************************************
On Error GoTo ErrHandler
  
    
    With Npclist(NpcIndex)
        If .flags.Paralizado = 1 Then Exit Sub
        If .flags.Inmovilizado = 1 Then Exit Sub
        If .flags.AfectaParalisis = 1 Then Exit Sub
        
        If Not PuedeAcuchillar(UserIndex) Then Exit Sub
            
        Dim res As Integer
        res = RandomNumber(0, 100)
        If res < (GetSkills(UserIndex, eSkill.Wrestling) / 4) Then
        
            .flags.Inmovilizado = 1
            .flags.Paralizado = 0
            .Contadores.Paralisis = IntervaloParalizado * 4
            
            Call WriteConsoleMsg(UserIndex, "Tu golpe ha dejado inmóvil a la criatura", FontTypeNames.FONTTYPE_INFO)
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoHandInmoNpc de Trabajo.bas")
End Sub

Public Sub Desarmar(ByVal UserIndex As Integer, ByVal VictimIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 29/09/2015
'02/04/2010: ZaMa - Nueva formula para desarmar.
'29/09/2015: D'Artagnan - Abort if victim has no weapon.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Probabilidad As Integer
    Dim Resultado As Integer
    Dim WrestlingSkill As Byte
    
    If Not PuedeAcuchillar(UserIndex) Or _
       UserList(VictimIndex).Invent.WeaponEqpObjIndex = 0 Then Exit Sub
    
    With UserList(UserIndex)
        WrestlingSkill = GetSkills(UserIndex, eSkill.Wrestling)
        
        Probabilidad = WrestlingSkill * 0.2 + .Stats.ELV * 0.66
        
        Resultado = RandomNumber(1, 100)
        
        If Resultado <= Probabilidad Then
            Call Desequipar(VictimIndex, UserList(VictimIndex).Invent.WeaponEqpSlot, True)
            Call WriteConsoleMsg(UserIndex, "¡Has logrado desarmar a tu oponente!", FontTypeNames.FONTTYPE_FIGHT)
            If UserList(VictimIndex).Stats.ELV < 20 Then
                Call WriteConsoleMsg(VictimIndex, "¡Tu oponente te ha desarmado!", FontTypeNames.FONTTYPE_FIGHT)
            End If
            Call FlushBuffer(VictimIndex)
        End If
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Desarmar de Trabajo.bas")
End Sub

Public Function MaxItemsConstruibles(ByVal UserIndex As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 29/01/2010
'11/05/2010: ZaMa - Arreglo formula de maximo de items contruibles/extraibles.
'05/13/2010: Pato - Refix a la formula de maximo de items construibles/extraibles.
'***************************************************
On Error GoTo ErrHandler
  
    
    With UserList(UserIndex)
        If .clase = eClass.Worker Then
            MaxItemsConstruibles = MaximoInt(1, CInt((.Stats.ELV - 2) * 0.2))
        Else
            MaxItemsConstruibles = 1
        End If
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function MaxItemsConstruibles de Trabajo.bas")
End Function

Public Function MaxItemsExtraibles(ByVal UserLevel As Integer) As Integer
'***************************************************
'Author: ZaMa
'Last Modification: 14/05/2010
'***************************************************
On Error GoTo ErrHandler
  
    MaxItemsExtraibles = MaximoInt(1, CInt((UserLevel - 2) * 0.2)) + 1
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function MaxItemsExtraibles de Trabajo.bas")
End Function

Public Sub ImitateNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 20/11/2010
'Copies body, head and desc from previously clicked npc.
'13/07/2016: Anagrama - Ahora se copia casco, escudo y arma tambien.
'***************************************************
On Error GoTo ErrHandler
  
    
    With UserList(UserIndex)
        
        ' Copy desc
        .DescRM = Npclist(NpcIndex).Name
        
        ' Remove Anims (Npcs don't use equipment anims yet)
        ' 13/07/2016: They do now.
        .Char.CascoAnim = Npclist(NpcIndex).Char.CascoAnim
        .Char.ShieldAnim = Npclist(NpcIndex).Char.ShieldAnim
        .Char.WeaponAnim = Npclist(NpcIndex).Char.WeaponAnim
        
        ' If admin is invisible the store it in old char
        If .flags.AdminInvisible = 1 Or .flags.invisible = 1 Or .flags.Oculto = 1 Then
            
            .flags.OldBody = Npclist(NpcIndex).Char.body
            .flags.OldHead = Npclist(NpcIndex).Char.head
        Else
            .Char.body = Npclist(NpcIndex).Char.body
            .Char.head = Npclist(NpcIndex).Char.head
            
            Call ChangeUserChar(UserIndex, .Char.body, .Char.head, .Char.heading, .Char.WeaponAnim, .Char.ShieldAnim, .Char.CascoAnim)
        End If
    
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ImitateNpc de Trabajo.bas")
End Sub

Public Sub PerformMenuAction(ByVal UserIndex As Integer, ByVal iAction As Integer, ByVal Slot As Byte)
'***************************************************
'Author: ZaMa
'Last Modification: 23/03/2012
'Performs menu action.
'***************************************************
On Error GoTo ErrHandler

    With UserList(UserIndex)
        
        ' Dead is invalid
        If (.flags.Muerto = 1) Then Exit Sub
    
        If Slot > 0 And Slot <= .CurrentInventorySlots Then
            .flags.TargetObjInvSlot = Slot
            .flags.TargetObjInvIndex = .Invent.Object(Slot).ObjIndex
        End If

        Select Case iAction
            
            Case eMenuAction.ieBlacksmith
                If CanBlacksmith(UserIndex) Then
                    Call EnivarArmasConstruibles(UserIndex)
                    Call EnivarArmadurasConstruibles(UserIndex)
                    Call WriteShowBlacksmithForm(UserIndex)
                End If
                
            Case eMenuAction.ieMakeLingot
                If CanMelt(UserIndex, True) Then
                    Call FundirMineral(UserIndex)
                End If
                
            Case eMenuAction.ieMeltDown
                If CanMelt(UserIndex, False) Then
                    If ObjData(.Invent.Object(.flags.TargetObjInvSlot).ObjIndex).SkHerreria > 0 Then
                        Call FundirArmas(UserIndex)
                    End If
                End If
                
            Case eMenuAction.ieTameNpc
                
                Dim NpcIndex As Integer
                NpcIndex = .flags.TargetNPC
                If NpcIndex > 0 Then
                    If CanTameNpc(UserIndex, NpcIndex) Then
                        Call DoDomar(UserIndex, NpcIndex)
                    End If
                End If
                
            Case eMenuAction.ieMakeFireWood
                If CanMakeFireWood(UserIndex, Slot) Then
                    Call TratarDeHacerFogata(.flags.TargetObjMap, .flags.TargetObjX, .flags.TargetObjY, UserIndex)
                End If
                
            Case eMenuAction.ieLightFire
                If .flags.TargetObj = ConstantesItems.FogataApagada Or .flags.TargetObj = ConstantesItems.RamitaElfica Then
                    'If the passiveskill is not assigned, do nothing
                    If .flags.TargetObj = ConstantesItems.RamitaElfica And Not HasPassiveAssigned(UserIndex, VitalRestoration) Then
                             If (.clase = eClass.Thief Or .clase = eClass.Worker Or .clase = eClass.Warrior) Then
                                Call WriteConsoleMsg(UserIndex, "Debes tener la habilidad pasiva restauración vital.", FontTypeNames.FONTTYPE_INFO)
                            Else
                                Call WriteConsoleMsg(UserIndex, "Tu clase no te permite realizar fogatas élficas", FontTypeNames.FONTTYPE_INFO)
                            End If
                        Exit Sub
                    End If
                
                    Call AccionParaRamita(.flags.TargetObjMap, .flags.TargetObjX, .flags.TargetObjY, UserIndex)
                End If
        End Select
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error en PerformMenuAction. Userindex: " & UserIndex & " Action: " & iAction & " Slot: " & Slot)
End Sub

Public Function CanTameNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 23/03/2012
'Checks if user can tame npc.
'***************************************************
On Error GoTo ErrHandler
  

    With Npclist(NpcIndex)
        If .flags.Domable = 0 Then
            Call WriteConsoleMsg(UserIndex, "No puedes domar a esa criatura.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
    
        If Abs(UserList(UserIndex).Pos.X - .Pos.X) + Abs(UserList(UserIndex).Pos.Y - .Pos.Y) > 2 Then
            Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        If LenB(.flags.AttackedBy) <> 0 Then
            Call WriteConsoleMsg(UserIndex, "No puedes domar una criatura que está luchando con un jugador.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
    End With
    
    CanTameNpc = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanTameNpc de Trabajo.bas")
End Function

Public Function CanMelt(ByVal UserIndex As Integer, ByVal ValidarMinerales As Boolean) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 23/03/2012
'Checks if user can melt weapon or mineral.
'***************************************************
On Error GoTo ErrHandler
  

    'Check interval
    If Not IntervaloPermiteTrabajar(UserIndex) Then Exit Function
    
    Dim ObjIndex As Integer
    
    'Check there is a proper item there
    With UserList(UserIndex)
        
        ObjIndex = .flags.TargetObj
    
        If ObjIndex = 0 Then
            Call WriteConsoleMsg(UserIndex, "Ahí no hay ninguna fragua.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        If ObjData(ObjIndex).OBJType <> eOBJType.otFragua Then
            Call WriteConsoleMsg(UserIndex, "Ahí no hay ninguna fragua.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
            
        Dim TargetObjInvSlot As Integer
        TargetObjInvSlot = .flags.TargetObjInvSlot
    
        'Validate other items
        If TargetObjInvSlot < 1 Or TargetObjInvSlot > .CurrentInventorySlots Then
            Exit Function
        End If
        
        Dim ObjSlotIndex As Integer
        ObjSlotIndex = .Invent.Object(TargetObjInvSlot).ObjIndex
        
        If ObjSlotIndex = 0 Then
            Exit Function
        End If
        
        ''chequeamos que no se zarpe duplicando oro
        If ValidarMinerales Then
            If (ObjData(ObjSlotIndex).OBJType = eOBJType.otMinerales) Then
                If .Invent.Object(TargetObjInvSlot).ObjIndex <> .flags.TargetObjInvIndex Then
                    If .Invent.Object(TargetObjInvSlot).ObjIndex = 0 Or .Invent.Object(TargetObjInvSlot).Amount = 0 Then
                        Call WriteConsoleMsg(UserIndex, "No tienes más minerales.", FontTypeNames.FONTTYPE_INFO)
                        Exit Function
                    End If
                    
                    ''FUISTE
                    Call WriteErrorMsg(UserIndex, "Has sido expulsado por el sistema anti cheats.")
                    Call FlushBuffer(UserIndex)
                    Call CloseSocket(UserIndex)
                    Exit Function
                End If
            Else
                Call WriteConsoleMsg(UserIndex, "Debes seleccionar algún mineral para hacer lingotes.", FontTypeNames.FONTTYPE_INFO)
                Exit Function
            End If
        End If
    End With
    
    CanMelt = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanMelt de Trabajo.bas")
End Function

Public Function CanBlacksmith(ByRef UserIndex As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 23/03/2012
'Checks if user can blackmith.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Integer

    With UserList(UserIndex)
        
        Slot = .flags.TargetObjInvSlot
        
        If Slot < 1 Or Slot > .CurrentInventorySlots Then Exit Function
    
        If .flags.TargetObj = 0 Then
            Call WriteConsoleMsg(UserIndex, "Ahí no hay ningún yunque.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        If ObjData(.flags.TargetObj).OBJType <> eOBJType.otYunque Then
            Call WriteConsoleMsg(UserIndex, "Ahí no hay ningún yunque.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        ' Using hammer?
        If (.Invent.Object(Slot).ObjIndex <> ConstantesItems.MartilloHerrero And .Invent.Object(Slot).ObjIndex <> ConstantesItems.MartilloHerreroNW) Then
            Call WriteConsoleMsg(UserIndex, "Debes seleccionar el martillo de herrero para usar el yunque.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        ' Equiped?
        If (.Invent.Object(Slot).Equipped = 0) Then
            Call WriteConsoleMsg(UserIndex, "Antes de usar la herramienta deberías equipartela.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If

    End With
    
    CanBlacksmith = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanBlacksmith de Trabajo.bas")
End Function

Public Function CanMakeFireWood(ByVal UserIndex As Integer, ByVal Slot As Integer) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 06/04/2017
'Checks if user can make FireWood.
'06/04/2017 - G Toyz - Los chequeos para la leña élfica los hago acá.
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
    
        If (.flags.Meditando) Then
            Exit Function    'The error message should have been provided by the client.
        End If

        ' Target is wood?
        If (.flags.TargetObj <> ConstantesItems.Leña And .flags.TargetObj <> ConstantesItems.LeñaElfica) Then
            Call WriteConsoleMsg(UserIndex, "Debes clickear sobre los troncos.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        ' Using dagger?
        If (.Invent.Object(Slot).ObjIndex <> ConstantesItems.Daga) Then
            Call WriteConsoleMsg(UserIndex, "Debes seleccionar una daga común no newbie para hacer ramitas.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        ' Valid interval?
        If Not IntervaloPermiteUsar(UserIndex) Then
            Exit Function
        End If
        
        ' Equiped?
        If (.Invent.Object(Slot).Equipped = 0) Then
            Call WriteConsoleMsg(UserIndex, "Antes de usar la herramienta deberías equipartela.", FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        
        If .flags.TargetObj = ConstantesItems.LeñaElfica Then
            If Not HasPassiveAssigned(UserIndex, ePassiveSpells.VitalRestoration) Then
                If (.clase = eClass.Thief Or .clase = eClass.Worker Or .clase = eClass.Warrior) Then
                    Call WriteConsoleMsg(UserIndex, "Debes tener la habilidad pasiva restauración vital.", FontTypeNames.FONTTYPE_INFO)
                Else
                    Call WriteConsoleMsg(UserIndex, "Tu clase no te permite realizar fogatas élficas", FontTypeNames.FONTTYPE_INFO)
                End If
                Exit Function
            End If
        End If
    End With
    
    CanMakeFireWood = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CanMakeFireWood de Trabajo.bas")
End Function
