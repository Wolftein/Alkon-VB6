Attribute VB_Name = "General"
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

Public Running As Boolean

Sub DarCuerpoDesnudo(ByVal UserIndex As Integer, Optional ByVal Mimetizado As Boolean = False)
'***************************************************
'Autor: Nacho (Integer)
'Last Modification: 03/14/07
'Da cuerpo desnudo a un usuario
'23/11/2009: ZaMa - Optimizacion de codigo.
'***************************************************
On Error GoTo ErrHandler
  

    Dim CuerpoDesnudo As Integer
    
    With UserList(UserIndex)
        Select Case .Genero
            Case eGenero.Hombre
                Select Case .raza
                    Case eRaza.Humano
                        CuerpoDesnudo = 21
                    Case eRaza.Drow
                        CuerpoDesnudo = 32
                    Case eRaza.Elfo
                        CuerpoDesnudo = 210
                    Case eRaza.Gnomo
                        CuerpoDesnudo = 222
                    Case eRaza.Enano
                        CuerpoDesnudo = 53
                End Select
            Case eGenero.Mujer
                Select Case .raza
                    Case eRaza.Humano
                        CuerpoDesnudo = 39
                    Case eRaza.Drow
                        CuerpoDesnudo = 40
                    Case eRaza.Elfo
                        CuerpoDesnudo = 259
                    Case eRaza.Gnomo
                        CuerpoDesnudo = 260
                    Case eRaza.Enano
                        CuerpoDesnudo = 60
                End Select
        End Select
        
        If Mimetizado Then
            .OrigChar.body = CuerpoDesnudo
        Else
            .Char.body = CuerpoDesnudo
        End If
        
        .flags.Desnudo = 1
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DarCuerpoDesnudo de General.bas")
End Sub

Sub Bloquear(ByVal toMap As Boolean, ByVal sndIndex As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal b As Boolean)
'***************************************************
'Author: Unknown
'Last Modification: -
'b ahora es boolean,
'b=true bloquea el tile en (x,y)
'b=false desbloquea el tile en (x,y)
'toMap = true -> Envia los datos a todo el mapa
'toMap = false -> Envia los datos al user
'Unifique los tres parametros (sndIndex,sndMap y map) en sndIndex... pero de todas formas, el mapa jamas se indica.. eso esta bien asi?
'Puede llegar a ser, que se quiera mandar el mapa, habria que agregar un nuevo parametro y modificar.. lo quite porque no se usaba ni aca ni en el cliente :s
'***************************************************
On Error GoTo ErrHandler
  

    If toMap Then
        Call SendData(SendTarget.toMap, sndIndex, PrepareMessageBlockPosition(X, Y, b))
    Else
        Call WriteBlockPosition(sndIndex, X, Y, b)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Bloquear de General.bas")
End Sub

Function HayAgua(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    If Map > 0 And Map < NumMaps + 1 And X > 0 And X < 101 And Y > 0 And Y < 101 Then
        With MapData(Map, X, Y)
            If ((.Graphic(1) >= 1505 And .Graphic(1) <= 1520) Or _
            (.Graphic(1) >= 5665 And .Graphic(1) <= 5680) Or _
            (.Graphic(1) >= 13547 And .Graphic(1) <= 13562)) And _
               .Graphic(2) = 0 Then
                    HayAgua = True
            Else
                    HayAgua = False
            End If
        End With
    Else
      HayAgua = False
    End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HayAgua de General.bas")
End Function

Private Function HayLava(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
'***************************************************
'Autor: Nacho (Integer)
'Last Modification: 03/12/07
'***************************************************
On Error GoTo ErrHandler
  
    If Map > 0 And Map < NumMaps + 1 And X > 0 And X < 101 And Y > 0 And Y < 101 Then
        If MapData(Map, X, Y).Graphic(1) >= 5837 And MapData(Map, X, Y).Graphic(1) <= 5852 Then
            HayLava = True
        Else
            HayLava = False
        End If
    Else
      HayLava = False
    End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HayLava de General.bas")
End Function

Public Function IsPortal(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    Dim ObjIndex As Integer
    
    ObjIndex = MapData(Map, X, Y).ObjInfo.ObjIndex
    
    If ObjIndex <> 0 Then
        IsPortal = ObjData(ObjIndex).OBJType = eOBJType.otTeleport
    End If
    
End Function


Sub LimpiarMundo()
'***************************************************
'Author: Unknow
'Last Modification: 04/15/2008
'01/14/2008: Marcos Martinez (ByVal) - La funcion FOR estaba mal. En ves de i habia un 1.
'04/15/2008: (NicoNZ) - La funcion FOR estaba mal, de la forma que se hacia tiraba error.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Integer
    Dim d As cGarbage
    Set d = New cGarbage
    
    For I = TrashCollector.Count To 1 Step -1
        Set d = TrashCollector(I)
        Call EraseObj(1, d.Map, d.X, d.Y)
        Call TrashCollector.Remove(I)
        Set d = Nothing
    Next I
    
    Call SecurityIp.IpSecurityMantenimientoLista
    
    Exit Sub

ErrHandler:
    Call LogError("Error producido en el sub LimpiarMundo: " & Err.Description)
End Sub

Sub EnviarSpawnList(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim k As Long
    Dim npcNames() As String
    
    ReDim npcNames(1 To UBound(Declaraciones.SpawnList)) As String
    
    For k = 1 To UBound(Declaraciones.SpawnList)
        npcNames(k) = Declaraciones.SpawnList(k).NpcName
    Next k
    
    Call WriteSpawnList(UserIndex, npcNames())

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EnviarSpawnList de General.bas")
End Sub

Sub Main()
'***************************************************
'Author: Unknown
'Last Modification: 15/03/2011
'15/03/2011: ZaMa - Modularice todo, para que quede mas claro.
'***************************************************
On Error GoTo ErrHandler
  

On Error Resume Next
    
#If SOLO_COMPILAR = 1 Then
    End
#End If
    
    ChDir App.Path
    ChDrive App.Path
    
    ' Initialize the Rnd seed
    Call Randomize
    
     ' Server.ini & Apuestas.dat
    frmCargando.Label1(2).Caption = "Cargando Server.ini"
    Call LoadSini
    
    If Not AreResourcesPathsSet Then
        Call InitResourcesPaths
        Exit Sub
    End If
    
    Call LoadMotd
    Call BanIpCargar
    
    frmMain.Caption = frmMain.Caption & " V." & App.Major & "." & App.Minor & "." & App.Revision
    
    ' Start loading..
    frmCargando.Show
    
    ' Constants & vars
    frmCargando.Label1(2).Caption = "Cargando constantes..."
    Call LoadConstants
    DoEvents
    
    ' DB
    frmCargando.Label1(2).Caption = "Conectando a db..."
    If Not ConnectDB Then End
    mysql_requery_time = 20
    
    ' Updates
    frmCargando.Label1(2).Caption = "Actualizando DB..."
    If CBool(GetVar(IniPath & "Server.ini", "DATABASE", "Updates")) Then
        Call RunStartupSQL
    End If
    
    DoEvents
    
    frmCargando.Label1(2).Caption = "Cargando lista de penas..."
    Call LoadPunishmentList
    
    ' Arrays
    frmCargando.Label1(2).Caption = "Iniciando Arrays..."
    Call LoadArrays
    
    ' Gameserver intervals
    Call LoadIntervals
    
    Call CargaApuestas
    
    ' Classes.dat
    frmCargando.Label1(2).Caption = "Cargando Classes.dat"
    Call LoadClasses
    
    'Professions.dat
    frmCargando.Label1(2).Caption = "Cargando Professions.Dat"
    Call LoadProfessions
    
    'Resources.dat
    frmCargando.Label1(2).Caption = "Cargando Resources.Dat"
    Call LoadResources
    
    ' Hechizos.dat
    frmCargando.Label1(2).Caption = "Cargando Hechizos.Dat"
    Call CargarHechizos

    ' Obj.dat
    frmCargando.Label1(2).Caption = "Cargando Obj.Dat"
    Call LoadOBJData
    
    ' Npcs.dat
    frmCargando.Label1(2).Caption = "Cargando NPCs.Dat"
    Call CargaNpcsDat
    
    ' Bosses.dat
    frmCargando.Label1(2).Caption = "Cargando Bosses.Dat"
    Call LoadBossData
    
    ' Quests
    frmCargando.Label1(2).Caption = "Iniciando lista de quests..."
    Call modQuestSystem2.LoadQuestData
       
    ' LightTransitions.dat
    frmCargando.Label1(2).Caption = "Cargando efectos ambientales"
    Call LoadLightTransitions
        
    ' Recetas de Crafteo
    frmCargando.Label1(2).Caption = "Cargando Recetas de Crafteo"
    Call LoadCraftingRecipes
    
    ' Estaciones de Crafteo
    frmCargando.Label1(2).Caption = "Cargando Estaciones de Crafteo"
    Call LoadCraftingStations
    
    ' Balance.dat
    frmCargando.Label1(2).Caption = "Cargando Balance.Dat"
    Call LoadBalance
    
    ' Armaduras faccionarias
    frmCargando.Label1(2).Caption = "Cargando ArmadurasFaccionarias.dat"
    Call LoadArmadurasFaccion
    
    ' Animaciones
    frmCargando.Label1(2).Caption = "Cargando Animaciones"
    Call LoadAnimations
    
    ' Pretorianos
    frmCargando.Label1(2).Caption = "Cargando Pretorianos.dat"
    Call LoadPretorianData

    ' Duelos
    frmCargando.Label1(2).Caption = "Cargando Duelos.dat"
    Call LoadDuelData
    
    ' Drops
    frmCargando.Label1(2).Caption = "Cargando Drops.dat"
    Call LoadDropData
    
    ' Mapas
    If BootDelBackUp Then
        frmCargando.Label1(2).Caption = "Cargando BackUp"
        Call CargarBackUp
    Else
        frmCargando.Label1(2).Caption = "Cargando Mapas"
        Call LoadMapData
    End If
    
    OUTDATED_VERSION = "Esta versión del juego es obsoleta, la versión correcta es la " & _
                       ULTIMAVERSION & ". La misma se encuentra disponible en www.comunidadargentum.com."
    
    ' Map Sounds
    Set SonidosMapas = New SoundMapInfo
    Call SonidosMapas.LoadSoundMapInfo
    
    ' Home distance
    Call generateMatrix
    
    'Init the protocol
#If SeguridadAlkon Then
    Call ProtocolPackets.InitProtocol
#Else
    Call Protocol.InitProtocol
#End If

    ' Connections
    Call ResetUsersConnections
    
    ' Timers
    Call InitMainTimers
    
    ' Redim Arrays
    Call InitUserArrays
    
    ' Boveda de cuenta
    Call InitAccBank
    
    ' Sockets
    Call SocketConfig
    
#If USE_MQ = 1 Then
    ' Start listening to the MQ
    Call frmMain.ListenMQ
    Call frmMain.ListenProxySender
    'Call frmMain.ConnectToWebOutboundSocket
#End If

    Call frmMain.ListenForRemoteTools

    
    ' End loading..
    Unload frmCargando
    
    'Log start time
    LogServerStartTime
    
    'Ocultar
    If HideMe = 1 Then
        Call frmMain.InitMain(1)
    Else
        Call frmMain.InitMain(0)
    End If
    
    tInicioServer = GetTickCount()
    Call InicializaEstadisticas
    
    'Spawn default pretorian clan
    If Not ClanPretoriano(1).Active Then
        Call ClanPretoriano(1).SpawnClan(163, 35, 25, 1)
    End If
    
    ' Account Session System
    Call InitSessionSystem
            
    Running = True
    
    While (Running)
        DoEvents

        Call AuroraIO.Poll(0)
    Wend

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Main de General.bas")
End Sub

Private Sub LoadConstants()
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Loads all constants and general parameters.
'*****************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next
    Dim I As Byte
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
   
    LastBackup = Format(Now, "Short Time")
    Minutos = Format(Now, "Short Time")
    
    ' Paths
    CharPath = App.Path & "\Charfile\"
    
    ' Skills by level
    LevelSkill(1).LevelValue = 3
    LevelSkill(2).LevelValue = 5
    LevelSkill(3).LevelValue = 7
    LevelSkill(4).LevelValue = 10
    LevelSkill(5).LevelValue = 13
    LevelSkill(6).LevelValue = 15
    LevelSkill(7).LevelValue = 17
    LevelSkill(8).LevelValue = 20
    LevelSkill(9).LevelValue = 23
    LevelSkill(10).LevelValue = 25
    LevelSkill(11).LevelValue = 27
    LevelSkill(12).LevelValue = 30
    LevelSkill(13).LevelValue = 33
    LevelSkill(14).LevelValue = 35
    LevelSkill(15).LevelValue = 37
    LevelSkill(16).LevelValue = 40
    LevelSkill(17).LevelValue = 43
    LevelSkill(18).LevelValue = 45
    LevelSkill(19).LevelValue = 47
    LevelSkill(20).LevelValue = 50
    LevelSkill(21).LevelValue = 53
    LevelSkill(22).LevelValue = 55
    LevelSkill(23).LevelValue = 57
    LevelSkill(24).LevelValue = 60
    LevelSkill(25).LevelValue = 63
    LevelSkill(26).LevelValue = 65
    LevelSkill(27).LevelValue = 67
    LevelSkill(28).LevelValue = 70
    LevelSkill(29).LevelValue = 73
    LevelSkill(30).LevelValue = 75
    LevelSkill(31).LevelValue = 77
    LevelSkill(32).LevelValue = 80
    LevelSkill(33).LevelValue = 83
    LevelSkill(34).LevelValue = 85
    LevelSkill(35).LevelValue = 87
    LevelSkill(36).LevelValue = 90
    LevelSkill(37).LevelValue = 93
    LevelSkill(38).LevelValue = 95
    LevelSkill(39).LevelValue = 97
    LevelSkill(40).LevelValue = 100
    LevelSkill(41).LevelValue = 100
    LevelSkill(42).LevelValue = 100
    LevelSkill(43).LevelValue = 100
    LevelSkill(44).LevelValue = 100
    LevelSkill(45).LevelValue = 100
    LevelSkill(46).LevelValue = 100
    LevelSkill(47).LevelValue = 100
    LevelSkill(48).LevelValue = 100
    LevelSkill(49).LevelValue = 100
    LevelSkill(50).LevelValue = 100
    
    ' Races
    ListaRazas(eRaza.Humano) = "Humano"
    ListaRazas(eRaza.Elfo) = "Elfo"
    ListaRazas(eRaza.Drow) = "Drow"
    ListaRazas(eRaza.Gnomo) = "Gnomo"
    ListaRazas(eRaza.Enano) = "Enano"
    
    ' Classes
    ListaClases(eClass.Mage) = "Mago"
    ListaClases(eClass.Cleric) = "Clerigo"
    ListaClases(eClass.Warrior) = "Guerrero"
    ListaClases(eClass.Assasin) = "Asesino"
    ListaClases(eClass.Thief) = "Ladron"
    ListaClases(eClass.Bard) = "Bardo"
    ListaClases(eClass.Druid) = "Druida"
    ListaClases(eClass.Bandit) = "Bandido"
    ListaClases(eClass.Paladin) = "Paladin"
    ListaClases(eClass.Worker) = "Trabajador"
    ListaClases(eClass.Hunter) = "Cazador"
    
    ' Skills
    SkillsNames(eSkill.Magia) = "Magia"
    SkillsNames(eSkill.Robar) = "Robar"
    SkillsNames(eSkill.Tacticas) = "Evasión en combate"
    SkillsNames(eSkill.Armas) = "Combate con armas"
    SkillsNames(eSkill.Meditar) = "Meditar"
    SkillsNames(eSkill.Apuñalar) = "Apuñalar"
    SkillsNames(eSkill.Ocultarse) = "Ocultarse"
    SkillsNames(eSkill.Supervivencia) = "Supervivencia"
    SkillsNames(eSkill.Talar) = "Talar"
    SkillsNames(eSkill.Defensa) = "Defensa con escudos"
    SkillsNames(eSkill.Pesca) = "Pesca"
    SkillsNames(eSkill.Mineria) = "Mineria"
    SkillsNames(eSkill.Carpinteria) = "Carpinteria"
    SkillsNames(eSkill.Herreria) = "Herreria"
    SkillsNames(eSkill.Domar) = "Domar animales"
    SkillsNames(eSkill.Proyectiles) = "Combate a distancia"
    SkillsNames(eSkill.Wrestling) = "Combate sin armas"
    
    ' Attributes
    ListaAtributos(eAtributos.Fuerza) = "Fuerza"
    ListaAtributos(eAtributos.Agilidad) = "Agilidad"
    ListaAtributos(eAtributos.Inteligencia) = "Inteligencia"
    ListaAtributos(eAtributos.Carisma) = "Carisma"
    ListaAtributos(eAtributos.Constitucion) = "Constitucion"
    
    Call Leer.Initialize(DatPath & "Constantes.dat")
    
    With Constantes
        .GoHomePenalty = Val(Leer.GetValue("Misc", "GoHomePenalty"))
        .MaxPrivateMessages = Val(Leer.GetValue("Misc", "MaxPrivateMessages"))
        .TiempoCarcelPiquete = Val(Leer.GetValue("Misc", "TiempoCarcelPiquete"))
        .MaxNpcDrops = Val(Leer.GetValue("Misc", "MaxNpcDrops"))
        .MaxDenuncias = Val(Leer.GetValue("Misc", "MaxDenuncias"))
        .MaxPartyMembers = Val(Leer.GetValue("Misc", "MaxPartyMembers"))
        .MaxPartyDifLevel = Val(Leer.GetValue("Misc", "MaxPartyDifLevel"))
        .MaxMensajesForo = Val(Leer.GetValue("Misc", "MaxMensajesForo"))
        .MaxAnunciosForo = Val(Leer.GetValue("Misc", "MaxAnunciosForo"))
        .GuildLevelMax = Val(Leer.GetValue("Misc", "GuildLevelMax"))
        .MinGuildMembers = Val(Leer.GetValue("Misc", "MinGuildMembers"))
        .MaxGuildMembers = Val(Leer.GetValue("Misc", "MaxGuildMembers"))
        .ElfCampfireDuration = Val(Leer.GetValue("Misc", "ElfCampfireDuration"))
        .NormalCampfireDuration = Val(Leer.GetValue("Misc", "NormalCampfireDuration"))
    End With
    
    With ConstantesFX
        .FxSangre = Val(Leer.GetValue("FX", "Sangre"))
        .FxWarp = Val(Leer.GetValue("FX", "Warp"))
        .FxMeditarChico = Val(Leer.GetValue("FX", "MeditarChico"))
        .FxMeditarMediano = Val(Leer.GetValue("FX", "MeditarMediano"))
        .FxMeditarGrande = Val(Leer.GetValue("FX", "MeditarGrande"))
        .FxMeditarXGrande = Val(Leer.GetValue("FX", "MeditarXGrande"))
        .FxMeditarXXGrande = Val(Leer.GetValue("FX", "MeditarXXGrande"))
    End With
    
    With ConstantesGRH
        .FragataFantasmal = Val(Leer.GetValue("GRH", "FragataFantasmal"))
        .FragataReal = Val(Leer.GetValue("GRH", "FragataReal"))
        .FragataCaos = Val(Leer.GetValue("GRH", "FragataCaos"))
        .Barca = Val(Leer.GetValue("GRH", "Barca"))
        .Galera = Val(Leer.GetValue("GRH", "Galera"))
        .Galeon = Val(Leer.GetValue("GRH", "Galeon"))
        .BarcaCiuda = Val(Leer.GetValue("GRH", "BarcaCiuda"))
        .BarcaCiudaAtacable = Val(Leer.GetValue("GRH", "BarcaCiudaAtacable"))
        .GaleraCiuda = Val(Leer.GetValue("GRH", "GaleraCiuda"))
        .GaleraCiudaAtacable = Val(Leer.GetValue("GRH", "GaleraCiudaAtacable"))
        .GaleonCiuda = Val(Leer.GetValue("GRH", "GaleonCiuda"))
        .GaleonCiudaAtacable = Val(Leer.GetValue("GRH", "GaleonCiudaAtacable"))
        .BarcaReal = Val(Leer.GetValue("GRH", "BarcaReal"))
        .BarcaRealAtacable = Val(Leer.GetValue("GRH", "BarcaRealAtacable"))
        .GaleraReal = Val(Leer.GetValue("GRH", "GaleraReal"))
        .GaleraRealAtacable = Val(Leer.GetValue("GRH", "GaleraRealAtacable"))
        .GaleonReal = Val(Leer.GetValue("GRH", "GaleonReal"))
        .GaleonRealAtacable = Val(Leer.GetValue("GRH", "GaleonRealAtacable"))
        .BarcaPk = Val(Leer.GetValue("GRH", "BarcaPk"))
        .GaleraPk = Val(Leer.GetValue("GRH", "GaleraPk"))
        .GaleonPk = Val(Leer.GetValue("GRH", "GaleonPk"))
        .BarcaCaos = Val(Leer.GetValue("GRH", "BarcaCaos"))
        .GaleraCaos = Val(Leer.GetValue("GRH", "GaleraCaos"))
        .GaleonCaos = Val(Leer.GetValue("GRH", "GaleonCaos"))
        .NingunEscudo = Val(Leer.GetValue("GRH", "NingunEscudo"))
        .NingunCasco = Val(Leer.GetValue("GRH", "NingunCasco"))
        .NingunArma = Val(Leer.GetValue("GRH", "NingunArma"))
        .CuerpoMuerto = Val(Leer.GetValue("GRH", "CuerpoMuerto"))
        .CabezaMuerto = Val(Leer.GetValue("GRH", "CabezaMuerto"))
        .HumanoHPrimerCabeza = Val(Leer.GetValue("GRH", "HumanoHPrimerCabeza"))
        .HumanoHUltimaCabeza = Val(Leer.GetValue("GRH", "HumanoHUltimaCabeza"))
        .ElfoHPrimerCabeza = Val(Leer.GetValue("GRH", "ElfoHPrimerCabeza"))
        .ElfoHUltimaCabeza = Val(Leer.GetValue("GRH", "ElfoHUltimaCabeza"))
        .DrowHPrimerCabeza = Val(Leer.GetValue("GRH", "DrowHPrimerCabeza"))
        .DrowHUltimaCabeza = Val(Leer.GetValue("GRH", "DrowHUltimaCabeza"))
        .EnanoHPrimerCabeza = Val(Leer.GetValue("GRH", "EnanoHPrimerCabeza"))
        .EnanoHUltimaCabeza = Val(Leer.GetValue("GRH", "EnanoHUltimaCabeza"))
        .GnomoHPrimerCabeza = Val(Leer.GetValue("GRH", "GnomoHPrimerCabeza"))
        .GnomoHUltimaCabeza = Val(Leer.GetValue("GRH", "GnomoHUltimaCabeza"))
        .HumanoMPrimerCabeza = Val(Leer.GetValue("GRH", "HumanoMPrimerCabeza"))
        .HumanoMUltimaCabeza = Val(Leer.GetValue("GRH", "HumanoMUltimaCabeza"))
        .ElfoMPrimerCabeza = Val(Leer.GetValue("GRH", "ElfoMPrimerCabeza"))
        .ElfoMUltimaCabeza = Val(Leer.GetValue("GRH", "ElfoMUltimaCabeza"))
        .DrowMPrimerCabeza = Val(Leer.GetValue("GRH", "DrowMPrimerCabeza"))
        .DrowMUltimaCabeza = Val(Leer.GetValue("GRH", "DrowMUltimaCabeza"))
        .EnanoMPrimerCabeza = Val(Leer.GetValue("GRH", "EnanoMPrimerCabeza"))
        .EnanoMUltimaCabeza = Val(Leer.GetValue("GRH", "EnanoMUltimaCabeza"))
        .GnomoMPrimerCabeza = Val(Leer.GetValue("GRH", "GnomoMPrimerCabeza"))
        .GnomoMUltimaCabeza = Val(Leer.GetValue("GRH", "GnomoMUltimaCabeza"))
    End With
    
    With ConstantesItems
        .EspadaMataDragones = Val(Leer.GetValue("Items", "EspadaMataDragones"))
        .LaudMagico = Val(Leer.GetValue("Items", "LaudMagico"))
        .LaudElfico = Val(Leer.GetValue("Items", "LaudElfico"))
        .FlautaMagica = Val(Leer.GetValue("Items", "FlautaMagica"))
        .FlautaElfica = Val(Leer.GetValue("Items", "FlautaElfica"))
        .AnilloResMagica = Val(Leer.GetValue("Items", "AnilloResMagica"))
        .AnilloDefMagica = Val(Leer.GetValue("Items", "AnilloDefMagica"))
        .AnilloDisMagica = Val(Leer.GetValue("Items", "AnilloDisMagica"))
        .AmuletoLigero = Val(Leer.GetValue("Items", "AmuletoLigero"))
        .Engarzado = Val(Leer.GetValue("Items", "Engarzado"))
        .LingoteHierro = Val(Leer.GetValue("Items", "LingoteHierro"))
        .LingotePlata = Val(Leer.GetValue("Items", "LingotePlata"))
        .LingoteOro = Val(Leer.GetValue("Items", "LingoteOro"))
        .Leña = Val(Leer.GetValue("Items", "Leña"))
        .LeñaElfica = Val(Leer.GetValue("Items", "LeñaElfica"))
        .HachaLeñador = Val(Leer.GetValue("Items", "HachaLeñador"))
        .HachaLeñaElfica = Val(Leer.GetValue("Items", "HachaLeñaElfica"))
        .PiqueteMinero = Val(Leer.GetValue("Items", "PiqueteMinero"))
        .HachaLeñadorNW = Val(Leer.GetValue("Items", "HachaLeñadorNW"))
        .PiqueteMineroNW = Val(Leer.GetValue("Items", "PiqueteMineroNW"))
        .CañaPescaNW = Val(Leer.GetValue("Items", "CañaPescaNW"))
        .SerruchoCarpinteroNW = Val(Leer.GetValue("Items", "SerruchoCarpinteroNW"))
        .MartilloHerreroNW = Val(Leer.GetValue("Items", "MartilloHerreroNW"))
        .Daga = Val(Leer.GetValue("Items", "Daga"))
        .FogataApagada = Val(Leer.GetValue("Items", "FogataApagada"))
        .Fogata = Val(Leer.GetValue("Items", "Fogata"))
        .FogataElfica = Val(Leer.GetValue("Items", "FogataElfica"))
        .RamitaElfica = Val(Leer.GetValue("Items", "RamitaElfica"))
        .MartilloHerrero = Val(Leer.GetValue("Items", "MartilloHerrero"))
        .SerruchoCarpintero = Val(Leer.GetValue("Items", "SerruchoCarpintero"))
        .RedPesca = Val(Leer.GetValue("Items", "RedPesca"))
        .CañaPesca = Val(Leer.GetValue("Items", "CañaPesca"))
        .Flecha = Val(Leer.GetValue("Items", "Flecha"))
        .Flecha1 = Val(Leer.GetValue("Items", "Flecha1"))
        .Flecha2 = Val(Leer.GetValue("Items", "Flecha2"))
        .Flecha3 = Val(Leer.GetValue("Items", "Flecha3"))
        .FlechaNewbie = Val(Leer.GetValue("Items", "FlechaNewbie"))
        .Cuchillas = Val(Leer.GetValue("Items", "Cuchillas"))
        .Oro = Val(Leer.GetValue("Items", "Oro"))
        .NumPescados = Val(Leer.GetValue("Items", "NumPescados"))
        .Pescado1 = Val(Leer.GetValue("Items", "Pescado1"))
        .Pescado2 = Val(Leer.GetValue("Items", "Pescado2"))
        .Pescado3 = Val(Leer.GetValue("Items", "Pescado3"))
        .Pescado4 = Val(Leer.GetValue("Items", "Pescado4"))
        .Telep = Val(Leer.GetValue("Items", "Telep"))
        .GuanteHurto = Val(Leer.GetValue("Items", "GuanteHurto"))
        .RequiredGuildItem = Val(Leer.GetValue("Items", "RequiredGuildItem"))
        .RequiredGuildItemCant = Val(Leer.GetValue("Items", "RequiredGuildItemCant"))
    End With
    
    With ConstantesHechizos
        .Apocalipsis = Val(Leer.GetValue("Hechizos", "Apocalipsis"))
        .Descarga = Val(Leer.GetValue("Hechizos", "Descarga"))
        .EleFuego = Val(Leer.GetValue("Hechizos", "EleFuego"))
        .EleTierra = Val(Leer.GetValue("Hechizos", "EleTierra"))
        .EleAgua = Val(Leer.GetValue("Hechizos", "EleAgua"))
    End With
    
    With ConstantesCombate
        .ProbAcuchillar = Val(Leer.GetValue("Combate", "ProbAcuchillar"))
        .DañoAcuchillar = Val(Leer.GetValue("Combate", "DañoAcuchillar"))
        .AssassinNpcStabChance = Val(Leer.GetValue("Combate", "AssassinNpcStabChance"))
    End With
    
    With ConstantesTrabajo
        .EsfuerzoTalarGeneral = Val(Leer.GetValue("Trabajo", "EsfuerzoTalarGeneral"))
        .EsfuerzoTalarLeñador = Val(Leer.GetValue("Trabajo", "EsfuerzoTalarLeñador"))
        .EsfuerzoPescarGeneral = Val(Leer.GetValue("Trabajo", "EsfuerzoPescarGeneral"))
        .EsfuerzoPescarPescador = Val(Leer.GetValue("Trabajo", "EsfuerzoPescarPescador"))
        .EsfuerzoExcavarGeneral = Val(Leer.GetValue("Trabajo", "EsfuerzoExcavarGeneral"))
        .EsfuerzoExcavarMinero = Val(Leer.GetValue("Trabajo", "EsfuerzoExcavarMinero"))
        .PorcentajeMaterialesUpgrade = Val(Leer.GetValue("Trabajo", "PorcentajeMaterialesUpgrade"))
    End With
    
    With ConstantesNPCs
        .EleFuego = Val(Leer.GetValue("NPCs", "EleFuego"))
        .EleTierra = Val(Leer.GetValue("NPCs", "EleTierra"))
        .EleAgua = Val(Leer.GetValue("NPCs", "EleAgua"))
    End With
    
    With ConstantesReputacion
        .Asalto = Val(Leer.GetValue("Reputacion", "Asalto"))
        .Asesino = Val(Leer.GetValue("Reputacion", "Asesino"))
        .AsesinoGuardiaBueno = Val(Leer.GetValue("Reputacion", "AsesinoGuardiaBueno"))
        .AsesinoNPCMalo = Val(Leer.GetValue("Reputacion", "AsesinoNPCMalo"))
        .AsesinoCiuda = Val(Leer.GetValue("Reputacion", "AsesinoCiuda"))
        .AtacoNPCMalo = Val(Leer.GetValue("Reputacion", "AtacoNPCMalo"))
        .Cazador = Val(Leer.GetValue("Reputacion", "Cazador"))
        .Noble = Val(Leer.GetValue("Reputacion", "Noble"))
        .Ladron = Val(Leer.GetValue("Reputacion", "Ladron"))
        .RestarLadron = Val(Leer.GetValue("Reputacion", "RestarLadron"))
        .Proleta = Val(Leer.GetValue("Reputacion", "Proleta"))
    End With
    
    With ConstantesSonidos
        .Swing = Val(Leer.GetValue("Sonidos", "Swing"))
        .Talar = Val(Leer.GetValue("Sonidos", "Talar"))
        .Pescar = Val(Leer.GetValue("Sonidos", "Pescar"))
        .Minero = Val(Leer.GetValue("Sonidos", "Minero"))
        .Warp = Val(Leer.GetValue("Sonidos", "Warp"))
        .Puerta = Val(Leer.GetValue("Sonidos", "Puerta"))
        .Nivel = Val(Leer.GetValue("Sonidos", "Nivel"))
        .UserMuere = Val(Leer.GetValue("Sonidos", "UserMuere"))
        .Impacto = Val(Leer.GetValue("Sonidos", "Impacto"))
        .Impacto2 = Val(Leer.GetValue("Sonidos", "Impacto2"))
        .Leñador = Val(Leer.GetValue("Sonidos", "Leñador"))
        .Fogata = Val(Leer.GetValue("Sonidos", "Fogata"))
        .Ave = Val(Leer.GetValue("Sonidos", "Ave"))
        .Ave2 = Val(Leer.GetValue("Sonidos", "Ave2"))
        .Ave3 = Val(Leer.GetValue("Sonidos", "Ave3"))
        .Grillo = Val(Leer.GetValue("Sonidos", "Grillo"))
        .Grillo2 = Val(Leer.GetValue("Sonidos", "Grillo2"))
        .SacarArma = Val(Leer.GetValue("Sonidos", "SacarArma"))
        .Escudo = Val(Leer.GetValue("Sonidos", "Escudo"))
        .MartilloHerrero = Val(Leer.GetValue("Sonidos", "MartilloHerrero"))
        .TrabajoCarpintero = Val(Leer.GetValue("Sonidos", "TrabajoCarpintero"))
        .Tomar = Val(Leer.GetValue("Sonidos", "Tomar"))
    End With
    
    With ConstantesBosses
        .BossDMCastPutrefaccion = Val(Leer.GetValue("Bosses", "BossDMCastPutrefaccion"))
        .BossDMCastAparicion = Val(Leer.GetValue("Bosses", "BossDMCastAparicion"))
        .BossDMSpellAparicion = Val(Leer.GetValue("Bosses", "BossDMSpellAparicion"))
        .BossDMSpellPutrefaccion = Val(Leer.GetValue("Bosses", "BossDMSpellPutrefaccion"))
        .BossDVDistance = Val(Leer.GetValue("Bosses", "BossDVDistance"))
        .BossDVChangeTarget = Val(Leer.GetValue("Bosses", "BossDVChangeTarget"))
        .BossDVCastPetrificar = Val(Leer.GetValue("Bosses", "BossDVCastPetrificar"))
        .BossDVCastTormenta = Val(Leer.GetValue("Bosses", "BossDVCastTormenta"))
        .BossDVCastDescarga = Val(Leer.GetValue("Bosses", "BossDVCastDescarga"))
        .BossDVSpellPetrificar = Val(Leer.GetValue("Bosses", "BossDVSpellPetrificar"))
        .BossDVSpellTormenta = Val(Leer.GetValue("Bosses", "BossDVSpellTormenta"))
        .BossDVSpellDescarga = Val(Leer.GetValue("Bosses", "BossDVSpellDescarga"))
        .BossDINumDebuff = Val(Leer.GetValue("Bosses", "BossDINumDebuff"))
        ReDim .BossDISpellDebuff(1 To .BossDINumDebuff) As Integer
        For I = 1 To .BossDINumDebuff
            .BossDISpellDebuff(I) = Val(Leer.GetValue("Bosses", "BossDISpellDebuff" & I))
        Next I
        .BossDISpellBola = Val(Leer.GetValue("Bosses", "BossDISpellBola"))
        .BossDACastTorrente = Val(Leer.GetValue("Bosses", "BossDACastTorrente"))
        .BossDACastTentaculo = Val(Leer.GetValue("Bosses", "BossDACastTentaculo"))
        .BossDACastAtraer = Val(Leer.GetValue("Bosses", "BossDACastAtraer"))
        .BossDACastAplastar = Val(Leer.GetValue("Bosses", "BossDACastAplastar"))
        .BossDAAplastarArea = Val(Leer.GetValue("Bosses", "BossDAAplastarArea"))
        .BossDASpellTorrente = Val(Leer.GetValue("Bosses", "BossDASpellTorrente"))
        .BossDASpellTentaculo = Val(Leer.GetValue("Bosses", "BossDASpellTentaculo"))
        .BossDASpellAtraer = Val(Leer.GetValue("Bosses", "BossDASpellAtraer"))
    End With
    
    Set Leer = Nothing
    
    ReDim ListaPeces(1 To ConstantesItems.NumPescados) As Integer
    
    ' Fishes
    ListaPeces(1) = ConstantesItems.Pescado1
    ListaPeces(2) = ConstantesItems.Pescado2
    ListaPeces(3) = ConstantesItems.Pescado3
    ListaPeces(4) = ConstantesItems.Pescado4

    'Bordes del mapa
    MinXBorder = XMinMapSize + (XWindow \ 2)
    MaxXBorder = XMaxMapSize - (XWindow \ 2)
    MinYBorder = YMinMapSize + (YWindow \ 2)
    MaxYBorder = YMaxMapSize - (YWindow \ 2)
    
    Set Ayuda = New cCola
    Set Denuncias = New cCola
    Denuncias.MaxLenght = Constantes.MaxDenuncias

    With Prision
        .Map = 66
        .X = 75
        .Y = 47
    End With
    
    With Libertad
        .Map = 66
        .X = 75
        .Y = 65
    End With

    ' Initialize classes
    Protocol.InitAuxiliarBuffer
#If SeguridadAlkon Then
    Set aDos = New clsAntiDoS
#End If

    Set aClon = New clsAntiMassClon
    Set TrashCollector = New Collection

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadConstants de General.bas")
End Sub

Private Sub LoadArrays()
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Loads all arrays
'*****************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next
    ' Load Records
    Call LoadRecords
    ' Load guilds info
    Call LoadGuilds
    ' Load spawn list
    Call CargarSpawnList
    ' Load forbidden words
    Call CargarForbidenWords
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadArrays de General.bas")
End Sub

Private Sub ResetUsersConnections()
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Resets Users Connections.
'*****************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next

    Dim LoopC As Long
    For LoopC = 1 To MaxUsers
        Set UserList(LoopC).conn = Nothing
        UserList(LoopC).ConnIDValida = False
    Next LoopC
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ResetUsersConnections de General.bas")
End Sub


Public Sub InitUserArrays()
On Error GoTo ErrHandler:

    Dim LoopC
    For LoopC = 1 To MaxUsers
        With UserList(LoopC)
            'Pets
            
            
            'ReDim .MascotasIndex(1 To ConstantesBalance.MaxMascotas)
            'ReDim .MascotasType(1 To ConstantesBalance.MaxMascotas)
            'ReDim .MascotasLife(1 To ConstantesBalance.MaxMascotas)
            
            ReDim .TammedPets(1 To ConstantesBalance.MaxMascotas)
            ReDim .InvokedPets(1 To ConstantesBalance.MaxMascotas)
            
            'Private Messages
            ReDim .Mensajes(1 To Constantes.MaxPrivateMessages)
        End With
    Next LoopC
    Exit Sub
    
ErrHandler:
    Call LogError("Error en InitUserArrays: " & Err.Description)
    
End Sub

Private Sub InitMainTimers()
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Initializes Main Timers.
'*****************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next

    With frmMain
        .AutoSave.Enabled = True
        .tLluvia.Enabled = True
        .tPiqueteC.Enabled = True
        .GameTimer.Enabled = True
        .tLluviaEvent.Enabled = True
        .FX.Enabled = True
        .Auditoria.Enabled = True
        .KillLog.Enabled = True
        .TIMER_AI.Enabled = True
        '.npcataca.Enabled = True
        
#If SeguridadAlkon Then
        .securityTimer.Enabled = True
#End If
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitMainTimers de General.bas")
End Sub

Private Sub SocketConfig()
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Sets socket config.
'*****************************************************************
On Error GoTo ErrHandler
  
On Error Resume Next

    Call SecurityIp.InitIpTables(1000)
    
    Set TCP.Listener = New cSessionListener
    TCP.Listener.Listen "0.0.0.0", CStr(Puerto)
    
    If frmMain.Visible Then frmMain.txStatus.Caption = "Escuchando conexiones entrantes ..."
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SocketConfig de General.bas")
End Sub

Private Sub LogServerStartTime()
'*****************************************************************
'Author: ZaMa
'Last Modify Date: 15/03/2011
'Logs Server Start Time.
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim N As Integer
    N = FreeFile
    Open ServerConfiguration.ResourcesPaths.Logs & "Main.log" For Append Shared As #N
    Print #N, Date & " " & Time & " server iniciado " & App.Major & "."; App.Minor & "." & App.Revision
    Close #N

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogServerStartTime de General.bas")
End Sub

Function FileExist(ByVal File As String, Optional FileType As VbFileAttribute = vbNormal) As Boolean
'*****************************************************************
'Se fija si existe el archivo
'*****************************************************************
On Error GoTo ErrHandler
  

    FileExist = LenB(dir$(File, FileType)) <> 0
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function FileExist de General.bas")
End Function

Function ReadField(ByVal Pos As Integer, ByRef Text As String, ByVal SepASCII As Byte) As String
'*****************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 11/15/2004
'Gets a field from a delimited string
'*****************************************************************
On Error GoTo ErrHandler
  

    Dim I As Long
    Dim lastPos As Long
    Dim CurrentPos As Long
    Dim delimiter As String * 1
    
    delimiter = Chr$(SepASCII)
    
    For I = 1 To Pos
        lastPos = CurrentPos
        CurrentPos = InStr(lastPos + 1, Text, delimiter, vbBinaryCompare)
    Next I
    
    If CurrentPos = 0 Then
        ReadField = mid$(Text, lastPos + 1, Len(Text) - lastPos)
    Else
        ReadField = mid$(Text, lastPos + 1, CurrentPos - lastPos - 1)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ReadField de General.bas")
End Function

Function MapaValido(ByVal Map As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    MapaValido = Map >= 1 And Map <= NumMaps
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function MapaValido de General.bas")
End Function

Sub MostrarNumUsers()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    frmMain.txtNumUsers.Text = NumUsers

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MostrarNumUsers de General.bas")
End Sub

Public Sub LogCriticEvent(desc As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Call SaveCriticEventDB(desc)

    Exit Sub

ErrHandler:

End Sub

Public Sub LogEjercitoReal(desc As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "EjercitoReal.log" For Append Shared As #nfile
    Print #nfile, desc
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Public Sub LogEjercitoCaos(desc As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "EjercitoCaos.log" For Append Shared As #nfile
    Print #nfile, desc
    Close #nfile

Exit Sub

ErrHandler:

End Sub

Public Sub LogIndex(ByVal index As Integer, ByVal desc As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & index & ".log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & desc
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Public Sub LogError(desc As String)

    desc = "AO: " & desc
    Call OutputDebugString(desc)
    'Call SaveErrorDB(desc)

End Sub

Public Sub LogStatic(desc As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "Stats.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & desc
    Close #nfile

Exit Sub

ErrHandler:

End Sub

Public Sub LogErrorDB(desc As String, Sql As String)
'***************************************************
'Author: ZaMa
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "erroresDB.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & desc & "; Sql: " & Sql
    Close #nfile

    Exit Sub

ErrHandler:

End Sub

Public Sub LogTarea(desc As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile(1) ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "haciendo.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & desc
    Close #nfile

Exit Sub

ErrHandler:


End Sub

Public Sub LogClanes(ByVal str As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "clanes.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & str
    Close #nfile

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogClanes de General.bas")
End Sub

Public Sub LogIP(ByVal str As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "IP.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & str
    Close #nfile

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogIP de General.bas")
End Sub

Public Sub LogDesarrollo(ByVal str As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "desarrollo" & Month(Date) & Year(Date) & ".log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & str
    Close #nfile

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogDesarrollo de General.bas")
End Sub

Public Sub LogGM(Nombre As String, texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    'Guardamos todo en el mismo lugar. Pablo (ToxicWaste) 18/05/07
    Open ServerConfiguration.ResourcesPaths.Logs & Nombre & ".log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & texto
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Public Sub LogAsesinato(texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler
    Dim nfile As Integer
    
    nfile = FreeFile ' obtenemos un canal
    
    Open ServerConfiguration.ResourcesPaths.Logs & "asesinatos.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & texto
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Public Sub logVentaCasa(ByVal texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    
    Open ServerConfiguration.ResourcesPaths.Logs & "propiedades.log" For Append Shared As #nfile
    Print #nfile, "----------------------------------------------------------"
    Print #nfile, Date & " " & Time & " " & texto
    Print #nfile, "----------------------------------------------------------"
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub
Public Sub LogHackAttemp(texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "HackAttemps.log" For Append Shared As #nfile
    Print #nfile, "----------------------------------------------------------"
    Print #nfile, Date & " " & Time & " " & texto
    Print #nfile, "----------------------------------------------------------"
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Public Sub LogCheating(texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "CH.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & texto
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub


Public Sub LogCriticalHackAttemp(texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "CriticalHackAttemps.log" For Append Shared As #nfile
    Print #nfile, "----------------------------------------------------------"
    Print #nfile, Date & " " & Time & " " & texto
    Print #nfile, "----------------------------------------------------------"
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Public Sub LogAntiCheat(texto As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "AntiCheat.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & texto
    Print #nfile, ""
    Close #nfile
    
    Exit Sub

ErrHandler:

End Sub

Function ValidInputNP(ByVal cad As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim Arg As String
    Dim I As Integer
    
    
    For I = 1 To 33
    
    Arg = ReadField(I, cad, 44)
    
    If LenB(Arg) = 0 Then Exit Function
    
    Next I
    
    ValidInputNP = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ValidInputNP de General.bas")
End Function


Sub Restart()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

'Se asegura de que los sockets estan cerrados e ignora cualquier err
On Error Resume Next

    If frmMain.Visible Then frmMain.txStatus.Caption = "Reiniciando."
    
    Dim LoopC As Long
    
    'Cierra el socket de escucha
    Set TCP.Listener = Nothing
    
    'Inicia el socket de escucha
    Set TCP.Listener = New cSessionListener
    TCP.Listener.Listen "0.0.0.0", CStr(Puerto)
    
    For LoopC = 1 To MaxUsers
        Call CloseSocket(LoopC)
    Next

    ReDim UserList(1 To MaxUsers) As User
    
    For LoopC = 1 To MaxUsers
        Set UserList(LoopC).conn = Nothing
        UserList(LoopC).ConnIDValida = False
    Next LoopC
    
    LastUser = 0
    NumUsers = 0
    
    Call InitUserArrays
    
    Call FreeNPCs
    Call FreeCharIndexes
    
    Call LoadSini
    
    Call ResetForums
    Call LoadOBJData
    
    Call LoadMapData
    
    Call CargarHechizos
    
    If frmMain.Visible Then frmMain.txStatus.Caption = "Escuchando conexiones entrantes ..."
    
    'Log it
    Dim N As Integer
    N = FreeFile
    Open ServerConfiguration.ResourcesPaths.Logs & "Main.log" For Append Shared As #N
    Print #N, Date & " " & Time & " servidor reiniciado."
    Close #N
    
    'Ocultar
    
    If HideMe = 1 Then
        Call frmMain.InitMain(1)
    Else
        Call frmMain.InitMain(0)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Restart de General.bas")
End Sub


Public Function Intemperie(ByVal UserIndex As Integer) As Boolean
'**************************************************************
'Author: Unknown
'Last Modify Date: 15/11/2009
'15/11/2009: ZaMa - La lluvia no quita stamina en las arenas.
'23/11/2009: ZaMa - Optimizacion de codigo.
'**************************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If MapInfo(.Pos.Map).Zona <> eTerrainZone.zone_dungeon Then
            If MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger <> 1 And _
               MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger <> 2 And _
               MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger <> 4 Then Intemperie = True
        Else
            Intemperie = False
        End If
    End With
    
    'En las arenas no te afecta la lluvia
    If IsArena(UserIndex) Then Intemperie = False
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Intemperie de General.bas")
End Function

Public Sub EfectoLluvia(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

On Error GoTo ErrHandler

    If UserList(UserIndex).flags.UserLogged Then
        If Intemperie(UserIndex) Then
            Dim modifi As Long
            modifi = Porcentaje(UserList(UserIndex).Stats.MaxSta, 3)
            Call QuitarSta(UserIndex, modifi)
            'Call FlushBuffer(UserIndex)
        End If
    End If
    
    Exit Sub
ErrHandler:
    LogError ("Error en EfectoLluvia")
End Sub

Public Sub TiempoInvocacion(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim I As Integer
    For I = 1 To ConstantesBalance.MaxMascotas
        With UserList(UserIndex)
            If .InvokedPets(I).NpcIndex > 0 Then
                If Npclist(.InvokedPets(I).NpcIndex).Contadores.TiempoExistencia > 0 Then
                    Npclist(.InvokedPets(I).NpcIndex).Contadores.TiempoExistencia = _
                    Npclist(.InvokedPets(I).NpcIndex).Contadores.TiempoExistencia - 1
                    
                    If Npclist(.InvokedPets(I).NpcIndex).Contadores.TiempoExistencia = 0 Then
                        Call MuereNpc(.InvokedPets(I).NpcIndex, 0)
                        
                        .InvokedPets(I).IsInvoked = False
                        .InvokedPets(I).NpcIndex = 0
                        .InvokedPets(I).NpcNumber = 0
                        .InvokedPets(I).RemainingLife = 0
                        
                        .InvokedPetsCount = .InvokedPetsCount - 1
                        
                        
                    End If
                    
                End If
            End If
        End With
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub TiempoInvocacion de General.bas")
End Sub

Public Sub EfectoFrio(ByVal UserIndex As Integer)
'***************************************************
'Autor: Unkonwn
'Last Modification: 23/11/2009
'If user is naked and it's in a cold map, take health points from him
'23/11/2009: ZaMa - Optimizacion de codigo.
'***************************************************
On Error GoTo ErrHandler
  
    Dim modifi As Integer
    
    With UserList(UserIndex)
        If .Counters.Frio < IntervaloFrio Then
            .Counters.Frio = .Counters.Frio + 1
        Else
            If MapInfo(.Pos.Map).Terreno = eTerrainZone.terrain_nieve Then
                Call WriteConsoleMsg(UserIndex, "¡¡Estás muriendo de frío, abrigate o morirás!!", FontTypeNames.FONTTYPE_INFO)
                 modifi = MinimoInt(Porcentaje(.Stats.MaxHp, 5), 15)
                .Stats.MinHp = .Stats.MinHp - modifi
                
                If .Stats.MinHp < 1 Then
                    Call WriteConsoleMsg(UserIndex, "¡¡Has muerto de frío!!", FontTypeNames.FONTTYPE_INFO)
                    .Stats.MinHp = 0
                    Call UserDie(UserIndex)
                End If
                
                Call WriteUpdateHP(UserIndex)
            Else
                modifi = Porcentaje(.Stats.MaxSta, 5)
                Call QuitarSta(UserIndex, modifi)
                Call WriteUpdateSta(UserIndex)
            End If
            
            .Counters.Frio = 0
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoFrio de General.bas")
End Sub

Public Sub EfectoLava(ByVal UserIndex As Integer)
'***************************************************
'Autor: Nacho (Integer)
'Last Modification: 23/11/2009
'If user is standing on lava, take health points from him
'23/11/2009: ZaMa - Optimizacion de codigo.
'***************************************************
On Error GoTo ErrHandler
  
    With UserList(UserIndex)
        If .Counters.Lava < IntervaloFrio Then 'Usamos el mismo intervalo que el del frio
            .Counters.Lava = .Counters.Lava + 1
        Else
            If HayLava(.Pos.Map, .Pos.X, .Pos.Y) Then
                Call WriteConsoleMsg(UserIndex, "¡¡Quitate de la lava, te estás quemando!!", FontTypeNames.FONTTYPE_INFO)
                .Stats.MinHp = .Stats.MinHp - Porcentaje(.Stats.MaxHp, 5)
                
                If .Stats.MinHp < 1 Then
                    Call WriteConsoleMsg(UserIndex, "¡¡Has muerto quemado!!", FontTypeNames.FONTTYPE_INFO)
                    .Stats.MinHp = 0
                    Call UserDie(UserIndex)
                End If
                
                Call WriteUpdateHP(UserIndex)

            End If
            
            .Counters.Lava = 0
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoLava de General.bas")
End Sub

''
' Maneja  el efecto del estado atacable
'
' @param UserIndex  El index del usuario a ser afectado por el estado atacable
'

Public Sub EfectoEstadoAtacable(ByVal UserIndex As Integer)
'******************************************************
'Author: ZaMa
'Last Update: 18/09/2010 (ZaMa)
'18/09/2010: ZaMa - Ahora se activa el seguro cuando dejas de ser atacable.
'******************************************************
On Error GoTo ErrHandler
  

    ' Si ya paso el tiempo de penalizacion
    If Not IntervaloEstadoAtacable(UserIndex) Then
        ' Deja de poder ser atacado
        UserList(UserIndex).flags.AtacablePor = 0
        
        ' Activo el seguro si deja de estar atacable
        If Not UserList(UserIndex).flags.Seguro Then
            Call WriteMultiMessage(UserIndex, eMessages.SafeModeOn)
        End If
        
        ' Send nick normal
        Call RefreshCharStatus(UserIndex, False)
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoEstadoAtacable de General.bas")
End Sub

''
' Maneja el tiempo de arrivo al hogar
'
' @param UserIndex  El index del usuario a ser afectado por el /hogar
'

Public Sub TravelingEffect(ByVal UserIndex As Integer)
'******************************************************
'Author: ZaMa
'Last Update: 01/06/2010 (ZaMa)
'******************************************************
On Error GoTo ErrHandler
  

    ' Si ya paso el tiempo de penalizacion
    If IntervaloGoHome(UserIndex) Then
        Call HomeArrival(UserIndex)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub TravelingEffect de General.bas")
End Sub

''
' Maneja el tiempo y el efecto del mimetismo
'
' @param UserIndex  El index del usuario a ser afectado por el mimetismo
'

Public Sub EfectoMimetismo(ByVal UserIndex As Integer)
'******************************************************
'Author: Unknown
'Last Update: 16/09/2010 (ZaMa)
'12/01/2010: ZaMa - Los druidas pierden la inmunidad de ser atacados cuando pierden el efecto del mimetismo.
'16/09/2010: ZaMa - Se recupera la apariencia de la barca correspondiente despues de terminado el mimetismo.
'******************************************************
On Error GoTo ErrHandler
  
    
    With UserList(UserIndex)
        If .Counters.Mimetismo < IntervaloInvisible Then
            .Counters.Mimetismo = .Counters.Mimetismo + 1
        Else
            Call EndMimic(UserIndex, True, True)
            
            With .Char
                Call ChangeUserChar(UserIndex, .body, .head, .heading, .WeaponAnim, .ShieldAnim, .CascoAnim)
            End With
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoMimetismo de General.bas")
End Sub

Public Sub EfectoInvisibilidad(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 16/09/2010 (ZaMa)
'16/09/2010: ZaMa - Al perder el invi cuando navegas, no se manda el mensaje de sacar invi (ya estas visible).
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If .Counters.Invisibilidad < IntervaloInvisible Then
            .Counters.Invisibilidad = .Counters.Invisibilidad + 1
        Else
            .Counters.Invisibilidad = RandomNumber(-100, 100) ' Invi variable :D
            .flags.invisible = 0
            If .flags.Oculto = 0 Then
                Call WriteConsoleMsg(UserIndex, "Has vuelto a ser visible.", FontTypeNames.FONTTYPE_INFO)
                
                ' Si navega ya esta visible..
                If Not ThiefRestoreBoatAppearance(UserIndex) Then
                    'Si está en un oscuro no lo hacemos visible
                    If MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger <> eTrigger.zonaOscura Then
                        Call UsUaRiOs.SetInvisible(UserIndex, .Char.CharIndex, False)
                    End If
                End If
                
            End If
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoInvisibilidad de General.bas")
End Sub

Public Sub EfectoParalisisNpc(ByVal NpcIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    With Npclist(NpcIndex)
        If .Contadores.Paralisis > 0 Then
            .Contadores.Paralisis = .Contadores.Paralisis - 1
        Else
            .flags.Paralizado = 0
            .flags.Inmovilizado = 0
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoParalisisNpc de General.bas")
End Sub

Public Sub EfectoCegueEstu(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If .Counters.Ceguera > 0 Then
            .Counters.Ceguera = .Counters.Ceguera - 1
        Else
            If .flags.Ceguera = 1 Then
                .flags.Ceguera = 0
                Call WriteBlindNoMore(UserIndex)
            End If
            If .flags.Estupidez = 1 Then
                .flags.Estupidez = 0
                Call WriteDumbNoMore(UserIndex)
            End If
        
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoCegueEstu de General.bas")
End Sub

Public Sub EfectoParalisisUser(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 02/12/2010
'02/12/2010: ZaMa - Now non-magic clases lose paralisis effect under certain circunstances.
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If .flags.Putrefaccion Then Exit Sub
        If .flags.Petrificado Then Exit Sub
        
        If .Counters.Paralisis > 0 Then
            
            Dim CasterIndex As Integer
            CasterIndex = .flags.ParalizedByIndex
        
            ' Only aplies to non-magic clases
            If .Stats.MaxMan = 0 Then
                ' Paralized by user?
                If CasterIndex <> 0 Then
                
                    ' Close? => Remove Paralisis
                    If UserList(CasterIndex).Name <> .flags.ParalizedBy Then
                        Call RemoveParalisis(UserIndex)
                        Exit Sub
                        
                    ' Caster dead? => Remove Paralisis
                    ElseIf UserList(CasterIndex).flags.Muerto = 1 Then
                        Call RemoveParalisis(UserIndex)
                        Exit Sub
                    
                    ElseIf .Counters.Paralisis > IntervaloParalizadoReducido Then
                        ' Out of vision range? => Reduce paralisis counter
                        If Not InVisionRangeAndMap(UserIndex, UserList(CasterIndex).Pos) Then
                            ' Aprox. 1500 ms
                            .Counters.Paralisis = IntervaloParalizadoReducido
                            Exit Sub
                        End If
                    End If
                
                ' Npc?
                Else
                    CasterIndex = .flags.ParalizedByNpcIndex
                    
                    ' Paralized by npc?
                    If CasterIndex <> 0 Then
                    
                        If .Counters.Paralisis > IntervaloParalizadoReducido Then
                            ' Out of vision range? => Reduce paralisis counter
                            If Not InVisionRangeAndMap(UserIndex, Npclist(CasterIndex).Pos) Then
                                ' Aprox. 1500 ms
                                .Counters.Paralisis = IntervaloParalizadoReducido
                                Exit Sub
                            End If
                        End If
                    End If
                    
                End If
            End If
            
            .Counters.Paralisis = .Counters.Paralisis - 1

        Else
            Call RemoveParalisis(UserIndex)
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoParalisisUser de General.bas")
End Sub

Public Sub RemoveParalisis(ByVal UserIndex As Integer)
'***************************************************
'Author: ZaMa
'Last Modification: 20/11/2010
'Removes paralisis effect from user.
'***************************************************
On Error GoTo ErrHandler
  
    With UserList(UserIndex)
        .flags.Paralizado = 0
        .flags.Inmovilizado = 0
        .flags.ParalizedBy = vbNullString
        .flags.ParalizedByIndex = 0
        .flags.ParalizedByNpcIndex = 0
        .flags.Putrefaccion = 0
        .flags.Petrificado = 0
        .Counters.Paralisis = 0
        .Counters.Putrefaccion = 0
        Call WriteParalizeOK(UserIndex)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RemoveParalisis de General.bas")
End Sub

Public Sub RecStamina(ByVal UserIndex As Integer, ByRef EnviarStats As Boolean, ByVal Intervalo As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 1 And _
           MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 2 And _
           MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 4 Then Exit Sub
        
        
        Dim massta As Integer
        If .Stats.MinSta < .Stats.MaxSta Then
            If .Counters.STACounter < Intervalo Then
                .Counters.STACounter = .Counters.STACounter + 1
            Else
                .Counters.STACounter = 0
                If .flags.Desnudo Then Exit Sub 'Desnudo no sube energía. (ToxicWaste)
                
                EnviarStats = True
                
                ' If the user is resting, then it should be next to a campfire
                ' Use the campfire properties to determine what's the percentage of recovery configured
                If .flags.Descansar Then
                    
                    Dim CampfireObj As Integer
                    CampfireObj = MapData(.RestObjectCoords.Map, .RestObjectCoords.X, .RestObjectCoords.Y).ObjInfo.ObjIndex
                    
                    If ObjData(CampfireObj).OBJType = otFogata Then
                        massta = RandomNumber(1, Porcentaje(.Stats.MaxSta, ObjData(CampfireObj).MaxStaRecoveryPerc))
                    End If
                    
                Else
                    massta = RandomNumber(1, Porcentaje(.Stats.MaxSta, 2))
                End If
                
                .Stats.MinSta = .Stats.MinSta + massta
                If .Stats.MinSta > .Stats.MaxSta Then
                    .Stats.MinSta = .Stats.MaxSta
                End If
            End If
        End If
    End With
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RecStamina de General.bas")
End Sub

Public Sub EfectoPetrificado(ByVal UserIndex As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 03/09/2016
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim Daño As Integer
    
    With UserList(UserIndex)
        If .Counters.Petrificado > 0 Then
            .Counters.Petrificado = .Counters.Petrificado - 1
        Else
            .flags.Petrificado = 0
            .flags.Paralizado = 0
            Call WriteParalizeOK(UserIndex)
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoPetrificado de General.bas")
End Sub

Public Sub EfectoPutrefaccion(ByVal UserIndex As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 03/09/2016
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim Daño As Integer
    
    With UserList(UserIndex)
        If .Counters.Putrefaccion > 0 Then
            .Counters.Putrefaccion = .Counters.Putrefaccion - 1
            
            If .Counters.Putrefaccion Mod 25 = 0 Then
              Daño = RandomNumber(Hechizos(.flags.Putrefaccion).MinHp, Hechizos(.flags.Putrefaccion).MaxHp)
              .Stats.MinHp = .Stats.MinHp - Daño
            
              Call WriteConsoleMsg(UserIndex, "La putrefacción te ha quitado " & Daño & " de vida.", FontTypeNames.FONTTYPE_FIGHT, _
                                  eMessageType.Combate)
                                 
              If .Stats.MinHp < 1 Then Call UserDie(UserIndex)
              Call WriteUpdateHP(UserIndex)
            End If
        Else
            .flags.Putrefaccion = 0
            .flags.Paralizado = 0
            Call WriteParalizeOK(UserIndex)
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoPutrefaccion de General.bas")
End Sub

Public Sub EfectoVeneno(ByVal UserIndex As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim N As Integer
    
    With UserList(UserIndex)
        If .Counters.Veneno < IntervaloVeneno Then
          .Counters.Veneno = .Counters.Veneno + 1
        Else
          Call WriteConsoleMsg(UserIndex, "Estás envenenado, si no te curas morirás.", FontTypeNames.FONTTYPE_VENENO, _
                               eMessageType.Combate)
          .Counters.Veneno = 0
          N = RandomNumber(1, 5)
          .Stats.MinHp = .Stats.MinHp - N
          If .Stats.MinHp < 1 Then Call UserDie(UserIndex)
          Call WriteUpdateHP(UserIndex)
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EfectoVeneno de General.bas")
End Sub

Public Sub DuracionPociones(ByVal UserIndex As Integer)
'***************************************************
'Author: ??????
'Last Modification: 08/06/11 (CHOTS)
'Le agregué que avise antes cuando se te está por ir
'
'Cuando se pierde el efecto de la poción updatea fz y agi (No me gusta que ambos atributos aunque se haya modificado solo uno, pero bueno :p)
'***************************************************
On Error GoTo ErrHandler
  

Const SEGUNDOS_AVISO As Byte = 5
'CHOTS | Los segundos antes que se te acabe que te avisa

    With UserList(UserIndex)
        'Controla la duracion de las pociones
        If .flags.DuracionEfecto > 0 Then
            .flags.DuracionEfecto = .flags.DuracionEfecto - 1
            If ((.flags.DuracionEfecto / 25) <= SEGUNDOS_AVISO) And (Not .flags.bStrDextRunningOutNotified) Then
            
                If .Stats.UserAtributos(eAtributos.Agilidad) > .Stats.UserAtributosBackUP(eAtributos.Agilidad) Or .Stats.UserAtributos(eAtributos.Fuerza) > .Stats.UserAtributosBackUP(eAtributos.Fuerza) Then
                    Call WriteStrDextRunningOut(UserIndex)
                    '.flags.UltimoMensaje = 221
                    .flags.bStrDextRunningOutNotified = True
                End If
            End If
            If .flags.DuracionEfecto = 0 Then
                .flags.UltimoMensaje = 222
                .flags.TomoPocion = False
                .flags.TipoPocion = 0
                'volvemos los atributos al estado normal
                Dim loopX As Integer
                
                For loopX = 1 To NUMATRIBUTOS
                    .Stats.UserAtributos(loopX) = .Stats.UserAtributosBackUP(loopX)
                Next loopX
                
                Call WriteUpdateStrenghtAndDexterity(UserIndex)
                .flags.bStrDextRunningOutNotified = False
                
                ' Disable the Berzerk
                If HasPassiveAssigned(UserIndex, Berserk) Then
                    If HasPassiveEnabled(UserIndex, Berserk) Then
                        Call EnablePassive(UserIndex, Berserk, False)
                        Call SendBerserkEffect(UserIndex, Berserk, False)
                    End If
                End If
                
           End If
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DuracionPociones de General.bas")
End Sub

Public Sub HambreYSed(ByVal UserIndex As Integer, ByRef fenviarAyS As Boolean)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If Not .flags.Privilegios And PlayerType.User Then Exit Sub
        
        'Sed
        If .Stats.MinAGU > 0 Then
            If .Counters.AGUACounter < IntervaloSed Then
                .Counters.AGUACounter = .Counters.AGUACounter + 1
            Else
                .Counters.AGUACounter = 0
                .Stats.MinAGU = .Stats.MinAGU - 10
                
                If .Stats.MinAGU <= 0 Then
                    .Stats.MinAGU = 0
                    .flags.Sed = 1
                End If
                
                fenviarAyS = True
            End If
        End If
        
        'hambre
        If .Stats.MinHam > 0 Then
           If .Counters.COMCounter < IntervaloHambre Then
                .Counters.COMCounter = .Counters.COMCounter + 1
           Else
                .Counters.COMCounter = 0
                .Stats.MinHam = .Stats.MinHam - 10
                If .Stats.MinHam <= 0 Then
                       .Stats.MinHam = 0
                       .flags.Hambre = 1
                End If
                fenviarAyS = True
            End If
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub HambreYSed de General.bas")
End Sub

Public Sub Sanar(ByVal UserIndex As Integer, ByRef EnviarStats As Boolean, ByVal Intervalo As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 1 And _
           MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 2 And _
           MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 4 Then Exit Sub
        
        If Not .flags.Privilegios And PlayerType.User Then Exit Sub
        
        
        Dim rnd As Integer
        'con el paso del tiempo va sanando....pero muy lentamente ;-)
        If .Stats.MinHp < .Stats.MaxHp Then
            If .Counters.HPCounter < Intervalo Then
                .Counters.HPCounter = .Counters.HPCounter + 1
            Else
                rnd = RandomNumber(2, Porcentaje(.Stats.MaxSta, 5))
                
                .Counters.HPCounter = 0
                .Stats.MinHp = .Stats.MinHp + rnd
                If .Stats.MinHp > .Stats.MaxHp Then .Stats.MinHp = .Stats.MaxHp
                Call WriteConsoleMsg(UserIndex, "Has sanado.", FontTypeNames.FONTTYPE_INFO)
                EnviarStats = True
            End If
        End If
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Sanar de General.bas")
End Sub

Public Sub DoRegeneration(ByVal UserIndex As Integer, ByRef EnviarStats As Boolean, ByVal Intervalo As Integer)
'***************************************************
'Author: Nightw
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex)
        If MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 1 And _
           MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 2 And _
           MapData(.Pos.Map, .Pos.X, .Pos.Y).Trigger = 4 Then Exit Sub
        
        Dim rnd As Integer
        
        If (.Stats.MinHp < .Stats.MaxHp) Or (.Stats.UserAtributos(eAtributos.Agilidad) <= MinimoInt(ConstantesBalance.MaxAtributos, .Stats.UserAtributosBackUP(Agilidad) * 2) And .Stats.UserAtributos(eAtributos.Fuerza) <= MinimoInt(ConstantesBalance.MaxAtributos, .Stats.UserAtributosBackUP(Fuerza) * 2)) Then
            If .Counters.RegenerationCounter < Intervalo Then
                .Counters.RegenerationCounter = .Counters.RegenerationCounter + 1
            Else
                .Counters.RegenerationCounter = 0
                If .Stats.MinHp < .Stats.MaxHp Then
                    rnd = RandomNumber(1, Porcentaje(.Stats.MaxSta, 5))
                    .Stats.MinHp = .Stats.MinHp + rnd
                    
                    If .Stats.MinHp > .Stats.MaxHp Then .Stats.MinHp = .Stats.MaxHp
                End If

                If .Stats.UserAtributos(eAtributos.Agilidad) <= MinimoInt(ConstantesBalance.MaxAtributos, .Stats.UserAtributosBackUP(Agilidad) * 2) And .Stats.UserAtributos(eAtributos.Fuerza) <= MinimoInt(ConstantesBalance.MaxAtributos, .Stats.UserAtributosBackUP(Fuerza) * 2) Then
                    rnd = RandomNumber(2, 4)
                    
                    .flags.TomoPocion = True
                    .flags.DuracionEfecto = 1200
                
                    .Stats.UserAtributos(eAtributos.Agilidad) = .Stats.UserAtributos(eAtributos.Agilidad) + rnd
                    If .Stats.UserAtributos(eAtributos.Agilidad) > ConstantesBalance.MaxAtributos Then _
                        .Stats.UserAtributos(eAtributos.Agilidad) = ConstantesBalance.MaxAtributos
                    If .Stats.UserAtributos(eAtributos.Agilidad) > 2 * .Stats.UserAtributosBackUP(Agilidad) Then .Stats.UserAtributos(eAtributos.Agilidad) = 2 * .Stats.UserAtributosBackUP(Agilidad)
                    
                    .Stats.UserAtributos(eAtributos.Fuerza) = .Stats.UserAtributos(eAtributos.Fuerza) + rnd
                    If .Stats.UserAtributos(eAtributos.Fuerza) > ConstantesBalance.MaxAtributos Then _
                        .Stats.UserAtributos(eAtributos.Fuerza) = ConstantesBalance.MaxAtributos
                    If .Stats.UserAtributos(eAtributos.Fuerza) > 2 * .Stats.UserAtributosBackUP(Fuerza) Then .Stats.UserAtributos(eAtributos.Fuerza) = 2 * .Stats.UserAtributosBackUP(Fuerza)
                    
                    Call WriteUpdateStrenghtAndDexterity(UserIndex)
                    
                End If
                
                Call WriteConsoleMsg(UserIndex, "Te has regenerado.", FontTypeNames.FONTTYPE_INFO)
                EnviarStats = True
            End If
        End If

    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoRegeneration de General.bas")
End Sub

Public Sub CargaNpcsDat()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim LoopC As Long
    Dim ln As String
    Dim tmpValue As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    Call Leer.Initialize(DatPath & "NPCs.dat")
    
    'Dim NumNpcs As Long
    NumNpcsDat = CInt(Val(Leer.GetValue("INIT", "NumNPCs")))
    
    If NumNpcsDat <> 0 Then _
        ReDim NpcData(1 To NumNpcsDat)
    
    Dim NpcNumber As Long
    For NpcNumber = 1 To NumNpcsDat
        
        If Leer.KeyExists("NPC" & NpcNumber) Then
            With NpcData(NpcNumber)
                .Name = Leer.GetValue("NPC" & NpcNumber, "Name")
                .desc = Leer.GetValue("NPC" & NpcNumber, "Desc")
                .Tag = Leer.GetValue("NPC" & NpcNumber, "Tag")
                
                .Movement = Val(Leer.GetValue("NPC" & NpcNumber, "Movement"))
                .PathFinding = Val(Leer.GetValue("NPC" & NpcNumber, "PathFinding"))
                
                .NumInvocaciones = Val(Leer.GetValue("NPC" & NpcNumber, "NumInvocaciones"))
                If .NumInvocaciones > 0 Then
                    ReDim .NpcsInvocables(1 To .NumInvocaciones) As Integer
                    For LoopC = 1 To .NumInvocaciones
                        .NpcsInvocables(LoopC) = Val(Leer.GetValue("NPC" & NpcNumber, "Invocacion" & LoopC))
                    Next LoopC
                End If
                .flags.MaxInvocaciones = Val(Leer.GetValue("NPC" & NpcNumber, "MaxInvocaciones"))
                
                .ExtraBodies = Val(Leer.GetValue("NPC" & NpcNumber, "ExtraBodies"))
                If .ExtraBodies > 0 Then
                    ReDim .ExtraBody(1 To .ExtraBodies) As Integer
                    For LoopC = 1 To .ExtraBodies
                        .ExtraBody(LoopC) = Val(Leer.GetValue("NPC" & NpcNumber, "ExtraBody" & LoopC))
                    Next LoopC
                End If
         
                .flags.AguaValida = Val(Leer.GetValue("NPC" & NpcNumber, "AguaValida"))
                .flags.TierraInvalida = Val(Leer.GetValue("NPC" & NpcNumber, "TierraInValida"))
                .flags.Faccion = Val(Leer.GetValue("NPC" & NpcNumber, "Faccion"))
                .flags.AtacaDoble = Val(Leer.GetValue("NPC" & NpcNumber, "AtacaDoble"))
                
                .NPCtype = Val(Leer.GetValue("NPC" & NpcNumber, "NpcType"))
                
                .Char.body = Val(Leer.GetValue("NPC" & NpcNumber, "Body"))
                .Char.head = Val(Leer.GetValue("NPC" & NpcNumber, "Head"))
                .Char.heading = Val(Leer.GetValue("NPC" & NpcNumber, "Heading"))
                
                tmpValue = Val(Leer.GetValue("NPC" & NpcNumber, "EquippedShield"))
                If tmpValue > 0 Then
                    .Char.ShieldAnim = ObjData(tmpValue).ShieldAnim
                End If
                
                tmpValue = Val(Leer.GetValue("NPC" & NpcNumber, "EquippedHelmet"))
                If tmpValue > 0 Then
                    .Char.CascoAnim = ObjData(tmpValue).CascoAnim
                End If
                
                tmpValue = Val(Leer.GetValue("NPC" & NpcNumber, "EquippedWeapon"))
                If tmpValue > 0 Then
                    .Char.WeaponAnim = ObjData(tmpValue).WeaponAnim
                End If

                .Attackable = Val(Leer.GetValue("NPC" & NpcNumber, "Attackable"))
                .Comercia = Val(Leer.GetValue("NPC" & NpcNumber, "Comercia"))
                .Hostile = Val(Leer.GetValue("NPC" & NpcNumber, "Hostile"))
                
                .GiveEXP = Val(Leer.GetValue("NPC" & NpcNumber, "GiveEXP")) ' * 20
                .GiveEXPTierra = Val(Leer.GetValue("NPC" & NpcNumber, "GiveEXPTierra"))
                
                If .GiveEXPTierra = 0 Then .GiveEXPTierra = .GiveEXP ' / 20
                
                .Veneno = Val(Leer.GetValue("NPC" & NpcNumber, "Veneno"))
                
                .flags.Domable = Val(Leer.GetValue("NPC" & NpcNumber, "Domable"))
                .flags.ItemToTame = Val(Leer.GetValue("NPC" & NpcNumber, "ItemToTame"))

                .GiveGLD = Val(Leer.GetValue("NPC" & NpcNumber, "GiveGLD"))
                
                ' Load quests
                Dim NumQuests As Integer
                NumQuests = Val(Leer.GetValue("NPC" & NpcNumber, "NumQuests"))
                .NumQuests = NumQuests
                
                If NumQuests <> 0 Then
                    ReDim .Quest(1 To NumQuests) As Integer
                    
                    For LoopC = 1 To NumQuests
                        .Quest(LoopC) = Val(Leer.GetValue("NPC" & NpcNumber, "Quest" & LoopC))
                    Next LoopC
                End If
        
                
                .PoderAtaque = Val(Leer.GetValue("NPC" & NpcNumber, "PoderAtaque"))
                .PoderEvasion = Val(Leer.GetValue("NPC" & NpcNumber, "PoderEvasion"))
                
                .InvReSpawn = Val(Leer.GetValue("NPC" & NpcNumber, "InvReSpawn"))
                
                With .Stats
                    .MaxHp = Val(Leer.GetValue("NPC" & NpcNumber, "MaxHP"))
                    .MinHp = Val(Leer.GetValue("NPC" & NpcNumber, "MinHP"))
                    .MaxHit = Val(Leer.GetValue("NPC" & NpcNumber, "MaxHIT"))
                    .MinHit = Val(Leer.GetValue("NPC" & NpcNumber, "MinHIT"))
                    .def = Val(Leer.GetValue("NPC" & NpcNumber, "DEF"))
                    .defM = Val(Leer.GetValue("NPC" & NpcNumber, "DEFm"))
                    .Alineacion = Val(Leer.GetValue("NPC" & NpcNumber, "Alineacion"))
                End With
                
                .Invent.NroItems = Val(Leer.GetValue("NPC" & NpcNumber, "NROITEMS"))
                For LoopC = 1 To .Invent.NroItems
                    ln = Leer.GetValue("NPC" & NpcNumber, "Obj" & LoopC)
                    .Invent.Object(LoopC).ObjIndex = Val(ReadField(1, ln, 45))
                    .Invent.Object(LoopC).Amount = Val(ReadField(2, ln, 45))
                Next LoopC
                
                .NroDrops = Val(Leer.GetValue("NPC" & NpcNumber, "NroDrops"))
                If .NroDrops > 0 Then
                    ReDim .Drop(1 To .NroDrops) As tDrops
                    For LoopC = 1 To .NroDrops
                        ln = Leer.GetValue("NPC" & NpcNumber, "Drop" & LoopC)
                        .Drop(LoopC).DropIndex = Val(ReadField(1, ln, 45))
                        .Drop(LoopC).Probabilidad = Val(ReadField(2, ln, 45))
                        .Drop(LoopC).NoExcluyente = Val(ReadField(3, ln, 45))
                    Next LoopC
                End If
                
                With .Intervalos
                    .Walk = Val(Leer.GetValue("NPC" & NpcNumber, "IntWalk"))
                    .Hit = Val(Leer.GetValue("NPC" & NpcNumber, "IntHit"))
                End With
                
                .flags.LanzaSpells = Val(Leer.GetValue("NPC" & NpcNumber, "LanzaSpells"))
                If .flags.LanzaSpells > 0 Then ReDim .Spells(1 To .flags.LanzaSpells)
                For LoopC = 1 To .flags.LanzaSpells
                    .Spells(LoopC) = Val(Leer.GetValue("NPC" & NpcNumber, "Sp" & LoopC))
                Next LoopC
                
                If .NPCtype = eNPCType.Entrenador Then
                    .NroCriaturas = Val(Leer.GetValue("NPC" & NpcNumber, "NroCriaturas"))
                    ReDim .Criaturas(1 To .NroCriaturas) As tCriaturasEntrenador
                    For LoopC = 1 To .NroCriaturas
                        .Criaturas(LoopC).NpcIndex = Leer.GetValue("NPC" & NpcNumber, "CI" & LoopC)
                        .Criaturas(LoopC).NpcName = Leer.GetValue("NPC" & NpcNumber, "CN" & LoopC)
                    Next LoopC
                End If
                
                With .flags
                    .Respawn = Val(Leer.GetValue("NPC" & NpcNumber, "ReSpawn"))
                    
                    .ShowName = Val(Leer.GetValue("NPC" & NpcNumber, "ShowName"))
                    
                    .BackUp = Val(Leer.GetValue("NPC" & NpcNumber, "BackUp"))
                    .RespawnOrigPos = Val(Leer.GetValue("NPC" & NpcNumber, "OrigPos"))
                    .AfectaParalisis = Val(Leer.GetValue("NPC" & NpcNumber, "AfectaParalisis"))
                    
                    .DistanciaMaxima = Val(Leer.GetValue("NPC" & NpcNumber, "DistanciaMaxima"))
                    
                    .Snd1 = Val(Leer.GetValue("NPC" & NpcNumber, "Snd1"))
                    .Snd2 = Val(Leer.GetValue("NPC" & NpcNumber, "Snd2"))
                    .Snd3 = Val(Leer.GetValue("NPC" & NpcNumber, "Snd3"))
                End With
                
                '<<<<<<<<<<<<<< Expresiones >>>>>>>>>>>>>>>>
                .NroExpresiones = Val(Leer.GetValue("NPC" & NpcNumber, "NROEXP"))
                If .NroExpresiones > 0 Then ReDim .Expresiones(1 To .NroExpresiones) As String
                For LoopC = 1 To .NroExpresiones
                    .Expresiones(LoopC) = Leer.GetValue("NPC" & NpcNumber, "Exp" & LoopC)
                Next LoopC
                '<<<<<<<<<<<<<< Expresiones >>>>>>>>>>>>>>>>
                
                ' Menu desplegable p/npc
                Select Case .NPCtype
                    Case eNPCType.Banquero
                        .MenuIndex = eMenues.ieBanquero
                        
                    Case eNPCType.Entrenador
                        .MenuIndex = eMenues.ieEntrenador
                        
                    Case eNPCType.Gobernador
                        .MenuIndex = eMenues.ieGobernador
                        
                    Case eNPCType.Noble
                        .MenuIndex = eMenues.ieEnlistadorFaccion
                        
                    Case eNPCType.ResucitadorNewbie, eNPCType.Revividor
                        .MenuIndex = eMenues.ieSacerdote
                        
                    Case eNPCType.Timbero
                        .MenuIndex = eMenues.ieApostador
                        
                    Case Else
                        If .flags.Domable <> 0 Then
                            If .flags.Follow Then
                                .MenuIndex = eMenues.ieMascota
                            Else
                                .MenuIndex = eMenues.ieNpcDomable
                            End If
                        End If
                End Select
                
                If .Comercia = 1 Then .MenuIndex = eMenues.ieComerciante
                
                'Tipo de items con los que comercia
                .TipoItems = Val(Leer.GetValue("NPC" & NpcNumber, "TipoItems"))
                
                .Ciudad = Val(Leer.GetValue("NPC" & NpcNumber, "Ciudad"))
                
                .Exists = True
                .level = Val(Leer.GetValue("NPC" & NpcNumber, "Level"))
                .OffsetReducedExp = Val(Leer.GetValue("NPC" & NpcNumber, "OffsetReducedExp"))
                .OffsetModificator = Val(Leer.GetValue("NPC" & NpcNumber, "OffsetModificator"))
            End With
        End If
    Next NpcNumber
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargaNpcsDat de General.bas")
End Sub

Sub PasarSegundo()
'***************************************************
'Author: Unknown
'Last Modification: 18/06/2014
'18/06/2014: D'Artagnan - Show the account form when logged out.
'***************************************************

On Error GoTo ErrHandler
    Dim I As Long
    
    For I = 1 To LastUser
        With UserList(I)
            If .flags.UserLogged Then
                'Cerrar usuario
                If .Counters.Saliendo Then
                    .Counters.Salir = .Counters.Salir - 1
                    If .Counters.Salir <= 0 Then
                        Call WriteConsoleMsg(I, "Gracias por jugar Argentum Online", FontTypeNames.FONTTYPE_INFO)
                        Call WriteDisconnect(I)
                        
                        If .bShowAccountForm Then
                            ' Save user first to update data.
                            'If .PartyIndex > 0 Then Call mdParty.SalirDeParty(I)
                            'Call SaveUserDB(I, True, False, vbNullString)
                            ' Show the account form when logged out.
                            Call modAccount.connect(I, .AccountName, vbNullString, vbNullString, False, .ClientTempCode)
                        ElseIf .bForceCloseAccount Then
                            Call WriteLoginScreenShow(I)
                        End If
                                         
                        Call FlushBuffer(I)
                        Call CloseSocket(I, True)
                    End If
                End If
            End If
        End With
    Next I
    
Exit Sub

ErrHandler:
    Call LogError("Error en PasarSegundo. Err: " & Err.Description & " - " & Err.Number & " - UserIndex: " & I)
    Resume Next
End Sub

Public Function ReiniciarAutoUpdate() As Double
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  
    ReiniciarAutoUpdate = Shell(App.Path & "\autoupdater\aoau.exe", vbMinimizedNoFocus)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ReiniciarAutoUpdate de General.bas")
End Function
 
Public Sub ReiniciarServidor(Optional ByVal EjecutarLauncher As Boolean = True)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    'WorldSave
    Call ES.DoBackUp

    'commit experiencias
    Call mdParty.ActualizaExperiencias

    'Guardar Pjs
    Call GuardarUsuarios
    
    If EjecutarLauncher Then Shell (App.Path & "\launcher.exe")

    'Chauuu
    Unload frmMain

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ReiniciarServidor de General.bas")
End Sub

 
Sub GuardarUsuarios()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    haciendoBK = True
    
    Call SendData(SendTarget.ToAll, 0, PrepareMessagePauseToggle())
    Call SendData(SendTarget.ToAll, 0, PrepareMessageConsoleMsg("Servidor> Grabando Personajes", FontTypeNames.FONTTYPE_SERVER, eMessageType.Admin))
    
    Dim I As Integer
    For I = 1 To LastUser
        If UserList(I).flags.UserLogged Then
            Call SaveUserDB(I, False, False, "")
        End If
    Next I
    
    'se guardan los seguimientos
    Call SaveRecords
    
    Call SendData(SendTarget.ToAll, 0, PrepareMessageConsoleMsg("Servidor> Personajes Grabados", FontTypeNames.FONTTYPE_SERVER, eMessageType.Admin))
    Call SendData(SendTarget.ToAll, 0, PrepareMessagePauseToggle())

    haciendoBK = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GuardarUsuarios de General.bas")
End Sub


Sub InicializaEstadisticas()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo ErrHandler
  

    Dim Ta As Long
    Ta = GetTickCount()
    
    Set EstadisticasWeb = New clsEstadisticasIPC
    Call EstadisticasWeb.Inicializa(frmMain.hWnd)
    Call EstadisticasWeb.Informar(CANTIDAD_MAPAS, NumMaps)
    Call EstadisticasWeb.Informar(CANTIDAD_ONLINE, NumUsers)
    Call EstadisticasWeb.Informar(UPTIME_SERVER, (Ta - tInicioServer) / 1000)
    Call EstadisticasWeb.Informar(RECORD_USUARIOS, RECORDusuarios)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InicializaEstadisticas de General.bas")
End Sub

Public Sub FreeNPCs()
'***************************************************
'Autor: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Releases all NPC Indexes
'***************************************************
On Error GoTo ErrHandler
  
    Dim LoopC As Long
    
    ' Free all NPC indexes
    For LoopC = 1 To MAXNPCS
        Npclist(LoopC).flags.NPCActive = False
    Next LoopC
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FreeNPCs de General.bas")
End Sub

Public Sub FreeCharIndexes()
'***************************************************
'Autor: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/17/06
'Releases all char indexes
'***************************************************
    ' Free all char indexes (set them all to 0)
On Error GoTo ErrHandler
  
    Call ZeroMemory(charList(1), MAXCHARS * Len(charList(1)))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FreeCharIndexes de General.bas")
End Sub

Public Function isTrading(ByVal UserIndex As Integer) As Boolean
'***************************************************
'Autor: Torres Patricio (Pato)
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler
  
    
    isTrading = (UserList(UserIndex).flags.Comerciando <> 0)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function isTrading de General.bas")
End Function


Public Function isTradingWithUser(ByVal UserIndex As Integer) As Boolean
'***************************************************
'Autor: Torres Patricio (Pato)
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler
  
    
    isTradingWithUser = (UserList(UserIndex).flags.Comerciando < 0)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function isTradingWithUser de General.bas")
End Function

Public Function isTradingWithNPC(ByVal UserIndex As Integer) As Boolean
'***************************************************
'Autor: Torres Patricio (Pato)
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler
  
    
    isTradingWithNPC = (UserList(UserIndex).flags.Comerciando > 0)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function isTradingWithNPC de General.bas")
End Function

Public Function isTradingWithBank(ByVal UserIndex As Integer) As Boolean
'***************************************************
'Autor: Torres Patricio (Pato)
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler
  
    
    isTradingWithBank = (UserList(UserIndex).flags.Comerciando = (MAXNPCS + 1))
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function isTradingWithBank de General.bas")
End Function

Public Function getTradingUser(ByVal UserIndex As Integer) As Integer
'***************************************************
'Autor: Torres Patricio (Pato)
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler
  
    
    getTradingUser = (Not UserList(UserIndex).flags.Comerciando)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getTradingUser de General.bas")
End Function

Public Function getTradingNPC(ByVal UserIndex As Integer) As Integer
'***************************************************
'Autor: Torres Patricio (Pato)
'Last Modification: 05/04/12
'
'***************************************************
On Error GoTo ErrHandler
  
    
    getTradingNPC = UserList(UserIndex).flags.Comerciando
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getTradingNPC de General.bas")
End Function

Function complexNameToSimple(ByVal str As String, ByVal isGuild As Boolean) As String
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 06/12/2011
'
'***************************************************
On Error GoTo ErrHandler
  
Dim I As Long
Dim aux As String

    For I = 1 To Len(CAR_ESPECIALES)
    aux = mid$(CAR_ESPECIALES, I, 1)
        If InStr(1, str, aux) Then
            str = Replace(str, aux, mid$(CAR_COMUNES, I, 1))
        End If
    Next I
    
    If isGuild Then
    
        For I = 1 To Len(CAR_ESPECIALES_CLANES)
        aux = mid$(CAR_ESPECIALES_CLANES, I, 1)
            If InStr(1, str, aux) Then
                str = Replace(str, aux, mid$(CAR_COMUNES_CLANES, I, 1))
            End If
        Next I
    End If
    
    complexNameToSimple = str
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function complexNameToSimple de General.bas")
End Function

Public Function GetUnixTime() As Long
'***************************************************
'Author: D'Artagnan
'Last Modification: 31/03/2015
'Time elapsed (in seconds) since 01/01/1970.
'***************************************************
On Error GoTo ErrHandler
  
    GetUnixTime = (Now() - #1/1/1970#) * 86400
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetUnixTime de General.bas")
End Function

Public Function GenerateRandomCode(ByVal lenght As Byte) As String
'******************************************
' Author: Nightw
' Date: 01/04/2015
' Mejorar.
'******************************************
On Error GoTo ErrHandler
  
    Randomize
    Dim rgch As String
    Dim returnData As String
    rgch = "abcdefghijklmnopqrstuvwxyz"
    rgch = rgch & UCase(rgch) & "0123456789"

    Dim I As Long
    For I = 1 To lenght
        returnData = returnData & mid$(rgch, Int(rnd() * Len(rgch) + 1), 1)
    Next
    
    GenerateRandomCode = returnData
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GenerateRandomCode de General.bas")
End Function



Public Sub RemoveSavedPacket(ByVal UserIndex As Integer, ByVal Slot As Integer)
On Error GoTo ErrHandler
    Dim I As Integer
    
    With UserList(UserIndex)
        If Slot = UBound(.SavedPackets) Then
            .SavedPackets(Slot).data = vbNullString
            Exit Sub
        End If
        For I = Slot To UBound(.SavedPackets) - 1
            .SavedPackets(I).data = .SavedPackets(I + 1).data
            .SavedPackets(I).Time = .SavedPackets(I + 1).Time
        Next I
        ReDim Preserve .SavedPackets(1 To UBound(.SavedPackets) - 1) As tSavedPackets
    End With
    
    Exit Sub
    
ErrHandler:
    UserList(UserIndex).flags.SavingPackets = 0
    ReDim UserList(UserIndex).SavedPackets(1 To 1) As tSavedPackets
End Sub

Public Sub LogPackets(ByVal UserIndex As Integer)
On Error GoTo ErrHandler
    Dim I As Integer
    Dim FileName As String
    Dim oFile As Integer
    
    Do
        I = I + 1
        FileName = App.Path & "\Paquetes\" & UserList(UserIndex).Name & I & ".log"
        If FileExist(FileName) Then FileName = vbNullString
    Loop While FileName = vbNullString
    
    I = 0
    oFile = FreeFile
    
    Open FileName For Output As #oFile
        With UserList(UserIndex)
            For I = 1 To UBound(.SavedPackets) - 1
                If .SavedPackets(I).data <> vbNullString Then
                    Print #oFile, "Hora: " & .SavedPackets(I).Time & " - Bytes: " & .SavedPackets(I).data
                End If
            Next I
        End With
    Close #oFile
    
    Exit Sub
    
ErrHandler:
    UserList(UserIndex).flags.SavingPackets = 0
    ReDim UserList(UserIndex).SavedPackets(1 To 1) As tSavedPackets
End Sub

Public Function GetMillisecondsFromCurrentHour() As Long
On Error GoTo ErrHandler
  
    Dim minute As Byte
    Dim second As Byte
    
    Dim ms As Long
    minute = datePart("n", Now)
    second = datePart("s", Now)
    
    GetMillisecondsFromCurrentHour = CLng((CLng((minute * 60)) + second) * 1000)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetMillisecondsFromCurrentHour de General.bas")
End Function

Public Function checkCanUseItem(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Boolean
    
    With ObjData(ObjIndex)
        If Not .OBJType = otAnillo And .OBJType = otArmadura And .OBJType = otBarcos And .OBJType = otCASCO _
                                        And .OBJType = otESCUDO And .OBJType = otFlechas And .OBJType = otWeapon Then
            checkCanUseItem = True
            Exit Function
        End If
        
        If Not ClasePuedeUsarItem(UserIndex, ObjIndex) Then Exit Function
        If Not SexoPuedeUsarItem(UserIndex, ObjIndex) Then Exit Function
        If .OBJType = otArmadura Then: If Not CheckRazaUsaRopa(UserIndex, ObjIndex) Then Exit Function
        If Not FaccionPuedeUsarItem(UserIndex, ObjIndex) Then Exit Function
    End With
    
    checkCanUseItem = True
End Function

Public Sub InitSessionSystem()
    If ServerConfiguration.Session.Lifetime <= 0 Or ServerConfiguration.Session.MaxQuantity <= 0 Or ServerConfiguration.Session.TokenSize <= 1 Then
        Call MsgBox("La configuración del sistema de sesiones de cuenta posee valores invalidos")
        End
    End If

    Call modSession.InitializeSessionSystem
End Sub

Public Function GetTickCount() As Long
    GetTickCount = GetRealTickCount() And &H7FFFFFFF
End Function

Public Function GetUserIndexFromUserId(ByVal UserID As Long) As Integer
On Error GoTo ErrHandler
    Dim I As Integer
    
    For I = 1 To LastUser
        If UserList(I).ID = UserID Then
            GetUserIndexFromUserId = I
            Exit Function
        End If
    Next I
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetUserIndexFromUserId del Módulo General")
End Function

