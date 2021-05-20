Attribute VB_Name = "Acciones"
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

''
' Modulo para manejar las acciones (doble click) de los carteles, foro, puerta, ramitas
'

''
' Ejecuta la accion del doble click
'
' @param UserIndex UserIndex
' @param Map Numero de mapa
' @param X X
' @param Y Y

Sub Accion(ByVal UserIndex As Integer, ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim tempIndex As Integer
    
On Error Resume Next
    '¿Rango Visión? (ToxicWaste)
    If (Abs(UserList(UserIndex).Pos.Y - Y) > RANGO_VISION_Y) Or (Abs(UserList(UserIndex).Pos.X - X) > RANGO_VISION_X) Then
        Exit Sub
    End If
    
    '¿Posicion valida?
    If InMapBounds(Map, X, Y) Then
        With UserList(UserIndex)
            If MapData(Map, X, Y).UserIndex > 0 Then     'Acciones Usuarios
                tempIndex = MapData(Map, X, Y).UserIndex
                
                If tempIndex = 0 Then Exit Sub
                
                If UserList(tempIndex).CraftingStore.IsOpen Then
                    Call WriteWorkerStore_Show(UserIndex, tempIndex)
                End If
            
            End If
        
            If MapData(Map, X, Y).NpcIndex > 0 Then     'Acciones NPCs
                tempIndex = MapData(Map, X, Y).NpcIndex
                
                'Set the target NPC
                .flags.TargetNPC = tempIndex
                
                If Npclist(tempIndex).Comercia = 1 Then
                    If Not CommerceAllowed(UserIndex) Then Exit Sub
                    
                    If Distancia(Npclist(tempIndex).Pos, .Pos) > 3 Then
                        Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos del vendedor.", FontTypeNames.FONTTYPE_INFO)
                        Exit Sub
                    End If
                    
                    'Iniciamos la rutina pa' comerciar.
                    Call IniciarComercioNPC(UserIndex)
                
                ElseIf Npclist(tempIndex).NPCtype = eNPCType.Banquero Then
                    If Not CommerceAllowed(UserIndex) Then Exit Sub
                    
                    If Distancia(Npclist(tempIndex).Pos, .Pos) > 3 Then
                        Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos del vendedor.", FontTypeNames.FONTTYPE_INFO)
                        Exit Sub
                    End If
                    
                    'A depositar de una
                    Call IniciarDeposito(UserIndex)
                
                ElseIf Npclist(tempIndex).NPCtype = eNPCType.Revividor Or Npclist(tempIndex).NPCtype = eNPCType.ResucitadorNewbie Then
                    If Distancia(.Pos, Npclist(tempIndex).Pos) > 10 Then
                        Call WriteConsoleMsg(UserIndex, "El sacerdote no puede curarte debido a que estás demasiado lejos.", FontTypeNames.FONTTYPE_INFO)
                        Exit Sub
                    End If
                    
                    'Revivimos si es necesario
                    If .flags.Muerto = 1 And (Npclist(tempIndex).NPCtype = eNPCType.Revividor Or EsNewbie(UserIndex)) Then
                        Call RevivirUsuario(UserIndex)
                    End If
                    
                    If Npclist(tempIndex).NPCtype = eNPCType.Revividor Or EsNewbie(UserIndex) Then
                        'curamos totalmente
                        .Stats.MinHp = .Stats.MaxHp
                        Call WriteUpdateUserStats(UserIndex)
                    End If
                ElseIf Npclist(tempIndex).NPCtype = eNPCType.Entrenador Then
                    '¿Esta el user muerto? Si es asi no puede sacar npcs
                    If .flags.Muerto = 1 Then
                        Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!!", FontTypeNames.FONTTYPE_INFO)
                        Exit Sub
                    End If
                    
                    Call WriteTrainerCreatureList(UserIndex, .flags.TargetNPC)
                ElseIf Npclist(tempIndex).MasteryStarter Then
                    If .flags.Muerto = 1 Then
                        Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!!", FontTypeNames.FONTTYPE_INFO)
                        Exit Sub
                    End If
                    
                    If .Stats.ELV < ConstantesBalance.MaxLvl Then
                        Call WriteChatOverHead(UserIndex, "No eres lo suficientemente poderoso como para aprender una maestría. Regresa cuando seas nivel " & ConstantesBalance.MaxLvl, Npclist(tempIndex).Char.CharIndex, vbWhite)
                        Exit Sub
                    End If
                    
                    Call WriteSendMasteries(UserIndex, eSendMasteryType.ClassMasteries)
                    Call WriteSendMasteries(UserIndex, eSendMasteryType.CharacterMasteries)

                ElseIf Npclist(tempIndex).NPCtype = eNPCType.GuildMaster Then
                    If UserList(UserIndex).Guild.IdGuild = 0 Then
                        Call WriteShowGuildCreate(UserIndex)
                    Else
                        Call WriteShowGuildForm(UserIndex)
                    End If
                    
                                        
                End If
                
            
            End If
            
            'Hay un obj?
            If MapData(Map, X, Y).ObjInfo.ObjIndex > 0 Then
                tempIndex = MapData(Map, X, Y).ObjInfo.ObjIndex
                
                .flags.TargetObj = tempIndex
                
                Select Case ObjData(tempIndex).OBJType
                    Case eOBJType.otPuertas 'Es una puerta
                        Call AccionParaPuerta(Map, X, Y, UserIndex)
                    Case eOBJType.otCarteles 'Es un cartel
                        Call AccionParaCartel(Map, X, Y, UserIndex)
                    Case eOBJType.otForos 'Foro
                        Call AccionParaForo(Map, X, Y, UserIndex)
                    Case eOBJType.otLeña    'Leña
                        If (tempIndex = ConstantesItems.FogataApagada Or tempIndex = ConstantesItems.RamitaElfica) And .flags.Muerto = 0 Then
                            If tempIndex = ConstantesItems.RamitaElfica And Not HasPassiveAssigned(UserIndex, VitalRestoration) Then
                                If (.clase = eClass.Thief Or .clase = eClass.Worker Or .clase = eClass.Warrior) Then
                                    Call WriteConsoleMsg(UserIndex, "Debes tener la habilidad pasiva restauración vital.", FontTypeNames.FONTTYPE_INFO)
                                Else
                                    Call WriteConsoleMsg(UserIndex, "Tu clase no te permite realizar fogatas élficas", FontTypeNames.FONTTYPE_INFO)
                                End If
                                Exit Sub
                            End If
                            Call AccionParaRamita(Map, X, Y, UserIndex)
                        End If
                    Case eOBJType.otFogata
                        Call UserRest(UserIndex, True)
                    Case eOBJType.otTrampa
                        Call AccionParaTrampa(Map, X, Y, UserIndex)
                End Select
            '>>>>>>>>>>>OBJETOS QUE OCUPAM MAS DE UN TILE<<<<<<<<<<<<<
            ElseIf MapData(Map, X + 1, Y).ObjInfo.ObjIndex > 0 Then
                tempIndex = MapData(Map, X + 1, Y).ObjInfo.ObjIndex
                .flags.TargetObj = tempIndex
                
                Select Case ObjData(tempIndex).OBJType
                    
                    Case eOBJType.otPuertas 'Es una puerta
                        Call AccionParaPuerta(Map, X + 1, Y, UserIndex)
                    
                End Select
            
            ElseIf MapData(Map, X + 1, Y + 1).ObjInfo.ObjIndex > 0 Then
                tempIndex = MapData(Map, X + 1, Y + 1).ObjInfo.ObjIndex
                .flags.TargetObj = tempIndex
        
                Select Case ObjData(tempIndex).OBJType
                    Case eOBJType.otPuertas 'Es una puerta
                        Call AccionParaPuerta(Map, X + 1, Y + 1, UserIndex)
                End Select
            
            ElseIf MapData(Map, X, Y + 1).ObjInfo.ObjIndex > 0 Then
                tempIndex = MapData(Map, X, Y + 1).ObjInfo.ObjIndex
                .flags.TargetObj = tempIndex
                
                Select Case ObjData(tempIndex).OBJType
                    Case eOBJType.otPuertas 'Es una puerta
                        Call AccionParaPuerta(Map, X, Y + 1, UserIndex)
                End Select
            End If
        End With
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Accion de Acciones.bas")
End Sub

Public Sub AccionParaForo(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 02/01/2010
'02/01/2010: ZaMa - Agrego foros faccionarios
'***************************************************
On Error GoTo ErrHandler
  

On Error Resume Next

    Dim Pos As WorldPos
    
    Pos.Map = Map
    Pos.X = X
    Pos.Y = Y
    
    If Distancia(Pos, UserList(UserIndex).Pos) > 2 Then
        Call WriteConsoleMsg(UserIndex, "Estas demasiado lejos.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If SendPosts(UserIndex, ObjData(MapData(Map, X, Y).ObjInfo.ObjIndex).ForoID) Then
        Call WriteShowForumForm(UserIndex)
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccionParaForo de Acciones.bas")
End Sub

Sub AccionParaPuerta(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

On Error Resume Next

If Not (Distance(UserList(UserIndex).Pos.X, UserList(UserIndex).Pos.Y, X, Y) > 2) Then
    If ObjData(MapData(Map, X, Y).ObjInfo.ObjIndex).Llave = 0 Then

        Dim ObjIndex As Integer
        ObjIndex = MapData(Map, X, Y).ObjInfo.ObjIndex
        
        If ObjData(ObjIndex).Cerrada = 1 Then
                'Abre la puerta
                If ObjData(ObjIndex).Llave = 0 Then
                    
                    ObjIndex = ObjData(ObjIndex).IndexAbierta
                    MapData(Map, X, Y).ObjInfo.ObjIndex = ObjIndex
                    
                    Call SendToItemArea(Map, X, Y, PrepareMessageObjectCreate(ObjData(ObjIndex).GrhIndex, X, Y, ObjData(ObjIndex).ObjType, ObjData(ObjIndex).Cerrada, CanBeTransparent:=ObjData(ObjIndex).CanBeTransparent))
                    
                    'Desbloquea
                    MapData(Map, X, Y).Blocked = 0
                    MapData(Map, X - 1, Y).Blocked = 0
                    
                    'Bloquea todos los mapas
                    Call Bloquear(True, Map, X, Y, 0)
                    Call Bloquear(True, Map, X - 1, Y, 0)

                    'Sonido
                    Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(ConstantesSonidos.Puerta, X, Y))
                    
                Else
                     Call WriteConsoleMsg(UserIndex, "La puerta esta cerrada con llave.", FontTypeNames.FONTTYPE_INFO)
                End If
        Else
                'Cierra puerta
                ObjIndex = ObjData(ObjIndex).IndexCerrada
                MapData(Map, X, Y).ObjInfo.ObjIndex = ObjIndex
                
                Call SendToItemArea(Map, X, Y, PrepareMessageObjectCreate(ObjData(ObjIndex).GrhIndex, X, Y, ObjData(ObjIndex).ObjType, ObjData(ObjIndex).Cerrada, CanBeTransparent:=ObjData(ObjIndex).CanBeTransparent))
                          
                MapData(Map, X, Y).Blocked = 1
                MapData(Map, X - 1, Y).Blocked = 1
                
                Call Bloquear(True, Map, X - 1, Y, 1)
                Call Bloquear(True, Map, X, Y, 1)
                
                Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(ConstantesSonidos.Puerta, X, Y))
        End If
        
        UserList(UserIndex).flags.TargetObj = MapData(Map, X, Y).ObjInfo.ObjIndex
    Else
        Call WriteConsoleMsg(UserIndex, "La puerta está cerrada con llave.", FontTypeNames.FONTTYPE_INFO)
    End If
Else
    Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos.", FontTypeNames.FONTTYPE_INFO)
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccionParaPuerta de Acciones.bas")
End Sub

Sub AccionParaCartel(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

On Error Resume Next

If ObjData(MapData(Map, X, Y).ObjInfo.ObjIndex).OBJType = 8 Then
  
  If Len(ObjData(MapData(Map, X, Y).ObjInfo.ObjIndex).texto) > 0 Then
    Call WriteShowSignal(UserIndex, MapData(Map, X, Y).ObjInfo.ObjIndex)
  End If
  
End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccionParaCartel de Acciones.bas")
End Sub

Sub AccionParaRamita(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

On Error Resume Next

Dim Suerte As Byte
Dim exito As Byte
Dim ObjToSpawn As Obj

Dim SkillSupervivencia As Byte

Dim Pos As WorldPos
Pos.Map = Map
Pos.X = X
Pos.Y = Y

With UserList(UserIndex)
    If Distancia(Pos, .Pos) > 2 Then
        Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If MapData(Map, X, Y).Trigger = eTrigger.ZONASEGURA Or MapInfo(Map).Pk = False Then
        Call WriteConsoleMsg(UserIndex, "No puedes hacer fogatas en zona segura.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If HayAgua(Map, X, Y) Then
        Call WriteConsoleMsg(UserIndex, "No puedes encender una fogata en el agua.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    SkillSupervivencia = GetSkills(UserIndex, eSkill.Supervivencia)
    
    If SkillSupervivencia < 6 Then
        Suerte = 3
        
    ElseIf SkillSupervivencia <= 10 Then
        Suerte = 2
        
    Else
        Suerte = 1
    End If
    
    exito = RandomNumber(1, Suerte)
    
    If exito = 1 Then
        If MapInfo(.Pos.Map).Zona <> eTerrainZone.zone_ciudad Then
            
            ObjToSpawn.ObjIndex = ObjData(MapData(Map, X, Y).ObjInfo.ObjIndex).CampfireObj
            ObjToSpawn.Amount = 1
            ObjToSpawn.CurrentGrhIndex = ObjData(ObjToSpawn.ObjIndex).GrhIndex
            
            ' Spawn object
            Call MakeObj(ObjToSpawn, Map, X, Y)
            Call ModAreas.UpdateEntity(ModAreas.Pack(Map, X, Y), ENTITY_TYPE_OBJECT, Pos)
            
            Call WriteConsoleMsg(UserIndex, "Has encendido una fogata.", FontTypeNames.FONTTYPE_INFO)
                
            ' Raise survival skill
            Call SubirSkill(UserIndex, eSkill.Supervivencia, True)
            
            ' Send a message to the state server to make the campfire disappear
            Call SendAddCampfire(Map, X, Y, ObjData(ObjToSpawn.ObjIndex).DisappearTimeInSec)
            
        Else
            Call WriteConsoleMsg(UserIndex, "La ley impide realizar fogatas en las ciudades.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
    Else
        Call WriteConsoleMsg(UserIndex, "No has podido hacer fuego.", FontTypeNames.FONTTYPE_INFO)
        Call SubirSkill(UserIndex, eSkill.Supervivencia, False)
    End If

End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccionParaRamita de Acciones.bas")
End Sub

Sub AccionParaTrampa(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)

    Dim TrapPos  As WorldPos
    Dim ObjIndex As Integer
    
    On Error GoTo ErrHandler

    TrapPos.Map = Map
    TrapPos.X = X
    TrapPos.Y = Y
    
    If ConstantesBalance.MaxActiveTrapQty = 0 Then
        Call WriteConsoleMsg(UserIndex, "El servidor tiene las trampas desactivadas.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If Distancia(TrapPos, UserList(UserIndex).Pos) > 2 Then
        Call WriteConsoleMsg(UserIndex, "Estás demasiado lejos.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If UserList(UserIndex).clase <> eClass.Hunter Then
        Call WriteConsoleMsg(UserIndex, "Tu clase no puede usar activar trampas.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If UserList(UserIndex).flags.Muerto = 1 Then
        Call WriteConsoleMsg(UserIndex, "No puedes activar trampas estando muerto.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If MapInfo(UserList(UserIndex).Pos.Map).Zona = eTerrainZone.zone_ciudad Or MapData(Map, X, Y).Trigger = eTrigger.ZONASEGURA Or MapInfo(Map).Pk = False Then
        Call WriteConsoleMsg(UserIndex, "No se pueden activar trampas en ciudades o zonas seguras.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If HayAgua(Map, X, Y) Then
        Call WriteConsoleMsg(UserIndex, "No puedes activar una trampa en el agua.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If MapData(Map, X, Y).ObjInfo.Amount <> 1 Then
        Call WriteConsoleMsg(UserIndex, "Solo puedes activar 1 trampa a la vez.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
        
    ObjIndex = MapData(Map, X, Y).ObjInfo.ObjIndex
    
    ' If the object is not defined then do nothing
    If ObjIndex <= 0 Then
        Exit Sub
    End If

    With ObjData(ObjIndex)

        ' If the object is not defined then do nothing
        If .TrapActivatedObject <= 0 Then Exit Sub
   
        If .OBJType = eOBJType.otTrampa Then
           
            If .TrapActivable Then
                If (UserList(UserIndex).Stats.ELV < .TrapActivableLevelActivate) Then
                    Call WriteConsoleMsg(UserIndex, "Necesitas ser nivel " & .TrapActivableLevelActivate & " o superior para armar esta trampa..", FontTypeNames.FONTTYPE_INFOBOLD)
                    Exit Sub
                End If
            Else
                If (UserList(UserIndex).Stats.ELV < .TrapActivableLevelDeactivate) Then
                    Call WriteConsoleMsg(UserIndex, "Necesitas ser nivel : " & .TrapActivableLevelDeactivate & " o superior para desactivar esta trampa.", FontTypeNames.FONTTYPE_INFO)
                    Exit Sub
                End If
            End If
           
            Dim Obj As Obj
            Obj.ObjIndex = .TrapActivatedObject
            Obj.Amount = 1
            Obj.ActivatedByUser = UserList(UserIndex).ID
        
            ' Create the trigger item in the same position
            Call MakeObj(Obj, Map, X, Y)
            Call ModAreas.UpdateEntity(ModAreas.Pack(Map, X, Y), ENTITY_TYPE_OBJECT, TrapPos)
        
            If .TrapActivable Then
                Call AddTrapToList(UserIndex, Map, X, Y)
                Call WriteConsoleMsg(UserIndex, "Activaste una trampa.", FontTypeNames.FONTTYPE_INFOBOLD)
            Else
                Call DelTrapFromList(UserIndex, Map, X, Y)
                Call WriteConsoleMsg(UserIndex, "Desactivaste una trampa.", FontTypeNames.FONTTYPE_INFOBOLD)
            End If
        End If
        
    End With
    
    Exit Sub
  
ErrHandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccionParaRamita de Acciones.bas")

End Sub

Public Sub UserRest(ByVal UserIndex As Integer, Optional ByVal FromClick As Boolean = False)
'***************************************************
'Author: Lex
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler

    With UserList(UserIndex)
        
        'Dead users can't use pets
        If .flags.Muerto = 1 Then
            Call WriteConsoleMsg(UserIndex, "¡¡Estás muerto!! Solo puedes usar ítems cuando estás vivo.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
                    
        If Not .flags.Descansar Then
            Dim foundPoss As WorldPos
                        
            If FromClick Then
                'if Distancia(.Pos, .selected
                Dim clickedPos As WorldPos
                clickedPos.Map = .flags.TargetMap
                clickedPos.X = .flags.TargetX
                clickedPos.Y = .flags.TargetY
                
                If Distancia(.Pos, clickedPos) > 2 Then
                    Call WriteConsoleMsg(UserIndex, "La fogata se encuentra muy lejos.", FontTypeNames.FONTTYPE_INFO)
                    Exit Sub
                End If
                
                foundPoss = clickedPos
                
            Else
                ' Search for a given object based on a given distance range.
                If Not SearchObjectNearPlayer(ConstantesItems.Fogata, .Pos, foundPoss) = True Then
                    Call WriteConsoleMsg(UserIndex, "No hay ninguna fogata junto a la cual descansar.", FontTypeNames.FONTTYPE_INFO)
                    Exit Sub
                End If
            End If
            

            
            .RestObjectCoords = foundPoss
            
            Call WriteConsoleMsg(UserIndex, "Te acomodás junto a la fogata y comienzas a descansar.", FontTypeNames.FONTTYPE_INFO)
        Else
        
            Call WriteConsoleMsg(UserIndex, "Te levantas.", FontTypeNames.FONTTYPE_INFO)
            .RestObjectCoords.Map = 0
            .RestObjectCoords.X = 0
            .RestObjectCoords.Y = 0
        End If
            
        Call WriteRestOK(UserIndex)
        .flags.Descansar = Not .flags.Descansar
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccionParaFogata de Acciones.bas")
End Sub
