Attribute VB_Name = "Declaraciones"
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
' Modulo de declaraciones. Aca hay de todo.
'

' Debug
Public Declare Sub OutputDebugString Lib "kernel32" Alias "OutputDebugStringA" (ByVal lpOutputString As String)

' Tipos de present effect para enviar al cliente.
Public Enum ePresentEffect
    SpawnBoss
End Enum

'Si el tiempo de inactividad esta desactivado.
Public IdleOff As Boolean

' Light Transitions
Public Type RGBColor
    Red As Integer
    Green As Integer
    Blue As Integer
End Type

Public Type tLightTransition
    TransitionRGB As RGBColor
    StartHour As Byte
    duration As Long
    transitionStarted As Boolean
End Type

Public LightTransitionsCount As Integer
Public LightTransitions() As tLightTransition
Public PreviousLightTransition As tLightTransition
Public CurrentLightTransition As tLightTransition
Public DefaultLight As tLightTransition

#If EnableSecurity Then
Public aDos As clsAntiDoS
#End If

Public aClon As clsAntiMassClon
Public TrashCollector As Collection


Public Const MAXSPAWNATTEMPS = 60
Public Const INFINITE_LOOPS As Integer = -1
Public Const FxSangre = 14

''
' The maximum number of private messages.
Public Const MAX_PRIVATE_MESSAGES As Byte = 5

''
' The color of chats over head of dead characters.
Public Const CHAT_COLOR_DEAD_CHAR As Long = &HC0C0C0

''
' The color of yells made by any kind of game administrator.
Public Const CHAT_COLOR_GM_YELL As Long = &HF82FF


' Punishment type ids for reserved types.
Public Enum PunishmentStaticIds
    UnBanChar = 1
    PermanentBan = 2
End Enum


''
' Coordinates for normal sounds (not 3D, like rain)
Public Const NO_3D_SOUND As Byte = 0

Public Const iFragataFantasmal = 87
Public Const iFragataReal = 190
Public Const iFragataCaos = 189
Public Const iBarca = 84
Public Const iGalera = 85
Public Const iGaleon = 86

' Embarcaciones ciudas
Public Const iBarcaCiuda = 395
Public Const iBarcaCiudaAtacable = 552
Public Const iGaleraCiuda = 397
Public Const iGaleraCiudaAtacable = 560
Public Const iGaleonCiuda = 399
Public Const iGaleonCiudaAtacable = 556

' Embarcaciones reales
Public Const iBarcaReal = 550
Public Const iBarcaRealAtacable = 553
Public Const iGaleraReal = 558
Public Const iGaleraRealAtacable = 561
Public Const iGaleonReal = 554
Public Const iGaleonRealAtacable = 557

' Embarcaciones pk
Public Const iBarcaPk = 396
Public Const iGaleraPk = 398
Public Const iGaleonPk = 400

' Embarcaciones caos
Public Const iBarcaCaos = 551
Public Const iGaleraCaos = 559
Public Const iGaleonCaos = 555

Public Enum eMenues
    ieComerciante = 1
    ieSacerdote
    ieGobernador
    ieMascota
    ieMascotaQuieta
    ieEntrenador
    ieFogata
    ieFogataDescansando
    ieBanquero
    ieEnlistadorFaccion
    ieApostador
    ieYunque
    ieFragua
    ieOtroUser
    ieOtroUserCompartiendoNpc
    ieNpcDomable
    ieLenia
    ieRamas
End Enum

Public Enum eMenuAction
    ieCommerce = 1
    iePriestHeal
    ieHogar
    iePetStand
    iePetFollow
    ieReleasePet
    ieTrain
    ieSummonLastNpc
    ieRestToggle
    ieBank
    ieFactionEnlist
    ieFactionReward
    ieFactionWithdraw
    ieFactionInfo
    ieGamble
    ieBlacksmith
    ieMakeLingot
    ieMeltDown
    ieShareNpc
    ieStopSharingNpc
    ieTameNpc
    ieMakeFireWood
    ieLightFire
End Enum

Public Enum eMimeType
    ieNone
    ieTerrain
    ieAquatic
    ieBoth
End Enum

Public Enum iMinerales
    HierroCrudo = 192
    PlataCruda = 193
    OroCrudo = 194
    LingoteDeHierro = 386
    LingoteDePlata = 387
    LingoteDeOro = 388
End Enum

Public Enum PlayerType
    User = &H1
    Consejero = &H2
    SemiDios = &H4
    Dios = &H8
    Admin = &H10
    RoleMaster = &H20
    ChaosCouncil = &H40
    RoyalCouncil = &H80
End Enum

Public Enum ePrivileges
    Admin = 1
    Dios
    Especial
    SemiDios
    Consejero
    RoleMaster
End Enum

Public Enum eClass
    Mage = 1       'Mago
    Cleric      'Clérigo
    Warrior     'Guerrero
    Assasin     'Asesino
    Thief       'Ladrón
    Bard        'Bardo
    Druid       'Druida
    Bandit      'Bandido
    Paladin     'Paladín
    Worker      'Trabajador
    Hunter      'Cazador
End Enum

Public Enum eCiudad
    cUllathorpe = 1
    cNix
    cBanderbill
    cLindos
    cArghal
    cArkhein
    cLastCity
End Enum

Public Enum eRaza
    Humano = 1
    Elfo
    Drow
    Gnomo
    Enano
End Enum

Enum eGenero
    Hombre = 1
    Mujer
End Enum

Public Enum eClanType
    ct_RoyalArmy
    ct_Evil
    ct_Neutral
    ct_GM
    ct_Legal
    ct_Criminal
End Enum

Public Enum eMoveType
    Inventory = 1
    Bank
End Enum

Public Const LimiteNewbie As Byte = 12

Public Type tCabecera 'Cabecera de los con
    desc As String * 255
    crc As Long
    MagicWord As Long
End Type

Public MiCabecera As tCabecera

'Barrin 3/10/03
'Cambiado a 2 segundos el 30/11/07
Public Const TIEMPO_INICIOMEDITAR As Integer = 2000

Public Const NingunEscudo As Integer = 2
Public Const NingunCasco As Integer = 2
Public Const NingunArma As Integer = 2

Public Const EspadaMataDragonesIndex As Integer = 402











Public Const APOCALIPSIS_SPELL_INDEX As Integer = 25
Public Const DESCARGA_SPELL_INDEX As Integer = 23
Public Const FIRE_ELEMENTAL_SPELL_INDEX As Integer = 26
Public Const WATER_ELEMENTAL_SPELL_INDEX As Integer = 27
Public Const EARTH_ELEMENTAL_SPELL_INDEX As Integer = 28

Public Const SLOTS_POR_FILA As Byte = 5

Public Const PROB_ACUCHILLAR As Byte = 20
Public Const DAÑO_ACUCHILLAR As Single = 0.2

Public Const MaxMascotasEntrenador As Byte = 7

Public Enum FXIDs
    FxWarp = 1
    FxMeditarChico = 4
    FxMeditarMediano = 5
    FxMeditarGrande = 6
    FxMeditarXGrande = 16
    FxMeditarXXGrande = 34
End Enum

Public Const TIEMPO_CARCEL_PIQUETE As Long = 10

''
' TRIGGERS
'
' @param NADA nada
' @param BAJOTECHO bajo techo
' @param trigger_2 ???
' @param POSINVALIDA los npcs no pueden pisar tiles con este trigger
' @param ZONASEGURA no se puede robar o pelear desde este trigger
' @param ANTIPIQUETE
' @param ZONAPELEA al pelear en este trigger no se caen las cosas y no cambia el estado de ciuda o crimi
' @param ZONAOSCURA lo que haya en este trigger no será visible
' @param CASA todo lo que tenga este trigger forma parte de una casa
'
Public Enum eTrigger
    NADA = 0
    BAJOTECHO = 1
    trigger_2 = 2
    POSINVALIDA = 3
    ZONASEGURA = 4
    ANTIPIQUETE = 5
    ZONAPELEA = 6
    zonaOscura = 7
    CASA = 8
End Enum

''
' constantes para el trigger 6
'
' @see eTrigger
' @param TRIGGER6_PERMITE TRIGGER6_PERMITE
' @param TRIGGER6_PROHIBE TRIGGER6_PROHIBE
' @param TRIGGER6_AUSENTE El trigger no aparece
'
Public Enum eTrigger6
    TRIGGER6_PERMITE = 1
    TRIGGER6_PROHIBE = 2
    TRIGGER6_AUSENTE = 3
End Enum

Public Enum eTerrainZone
    terrain_bosque = 0
    terrain_nieve = 1
    terrain_desierto = 2
    zone_ciudad = 3
    zone_campo = 4
    zone_dungeon = 5
End Enum

Public Enum eRestrict
    restrict_no = 0
    restrict_newbie = 1
    restrict_armada = 2
    restrict_caos = 3
    restrict_faccion = 4
End Enum
' <<<<<< Targets >>>>>>
Public Enum TargetType
    uUsuarios = 1
    uNPC = 2
    uUsuariosYnpc = 3
    uTerreno = 4
End Enum

Public Enum eReviveTarget
    User = 1
    Pet
End Enum

' <<<<<< Acciona sobre >>>>>>
Public Enum TipoHechizo
    uPropiedades = 1
    uEstado = 2
    uMaterializa = 3    'Nose usa
    uInvocacion = 4
End Enum

Public Const MAXUSERHECHIZOS As Byte = 35
Public Const MAXUSERPASSIVES As Byte = 6

' TODO: Y ESTO ? LO CONOCE GD ?
Public Const EsfuerzoTalarGeneral As Byte = 4
Public Const EsfuerzoTalarLeñador As Byte = 2

Public Const EsfuerzoPescarPescador As Byte = 1
Public Const EsfuerzoPescarGeneral As Byte = 3

Public Const EsfuerzoExcavarMinero As Byte = 2
Public Const EsfuerzoExcavarGeneral As Byte = 5

Public Const FX_TELEPORT_INDEX As Integer = 1

Public Const PORCENTAJE_MATERIALES_UPGRADE As Single = 0.85

' La utilidad de esto es casi nula, sólo se revisa si fue a la cabeza...
Public Enum PartesCuerpo
    bCabeza = 1
    bPiernaIzquierda = 2
    bPiernaDerecha = 3
    bBrazoDerecho = 4
    bBrazoIzquierdo = 5
    bTorso = 6
End Enum

Public Const Guardias As Integer = 6

Public Const MAX_ORO_EDIT As Long = 5000000
Public Const MAX_VIDA_EDIT As Long = 30000

Public Const MAX_PP_EDIT As Long = 100000
Public Const MIN_PP_EDIT As Long = -100000

Public Const STANDARD_BOUNTY_HUNTER_MESSAGE As String = "Se te ha otorgado un premio por ayudar al proyecto reportando bugs, el mismo está disponible en tu bóveda."
Public Const TAG_USER_INVISIBLE As String = "[INVISIBLE]"
Public Const TAG_CONSULT_MODE As String = "[CONSULTA]"

Public Const MaxRep As Long = 6000000
Public Const MaxOro As Long = 90000000
Public Const MaxExp As Long = 999999999

Public Const MAXUSERMATADOS As Long = 65000

Public Const MaxAtributos As Byte = 40
Public Const MinAtributos As Byte = 6

Public Const LingoteHierro As Integer = 386
Public Const LingotePlata As Integer = 387
Public Const LingoteOro As Integer = 388
Public Const Leña As Integer = 58
Public Const LeñaElfica As Integer = 1006

Public Const MAXNPCS As Integer = 10000
Public Const MAXCHARS As Integer = 10000

Public Const HACHA_LEÑADOR As Integer = 127
Public Const HACHA_LEÑA_ELFICA As Integer = 1005
Public Const PIQUETE_MINERO As Integer = 187

Public Const HACHA_LEÑADOR_NEWBIE As Integer = 561
Public Const PIQUETE_MINERO_NEWBIE As Integer = 562
Public Const CAÑA_PESCA_NEWBIE As Integer = 563
Public Const SERRUCHO_CARPINTERO_NEWBIE As Integer = 564
Public Const MARTILLO_HERRERO_NEWBIE As Integer = 565

Public Const Daga As Integer = 15
Public Const FOGATA_APAG As Integer = 136
Public Const Fogata As Integer = 63
Public Const FOGATA_ELFICA As Integer = 1144
Public Const RAMITA_ELFICA As Integer = 1147
Public Const ORO_MINA As Integer = 194
Public Const PLATA_MINA As Integer = 193
Public Const HIERRO_MINA As Integer = 192
Public Const MARTILLO_HERRERO As Integer = 389
Public Const SERRUCHO_CARPINTERO As Integer = 198
Public Const ObjArboles As Integer = 4
Public Const RED_PESCA As Integer = 543
Public Const CAÑA_PESCA As Integer = 138

Public Const NUM_FLECHA As Integer = 480
Public Const NUM_FLECHA_UNO As Integer = 551
Public Const NUM_FLECHA_DOS As Integer = 552
Public Const NUM_FLECHA_TRES As Integer = 553

Public Enum eNPCType
    Comun = 0
    Revividor = 1
    GuardiaReal = 2
    Entrenador = 3
    Banquero = 4
    Noble = 5
    DRAGON = 6
    Timbero = 7
    GuardiasCaos = 8
    ResucitadorNewbie = 9
    Pretoriano = 10
    Gobernador = 11
    GuildMaster = 12
End Enum

'********** CONSTANTANTES ***********

''
' Cantidad de skills
Public Const NUMSKILLS As Byte = 17

''
' Cantidad de Atributos
Public Const NUMATRIBUTOS As Byte = 5

''
' Cantidad de Clases
Public Const NUMCLASES As Byte = 11

''
' Cantidad de Razas
Public Const NUMRAZAS As Byte = 5


''
' Valor maximo de cada skill
Public Const MAXSKILLPOINTS As Byte = 100

''
' Cantidad de Ciudades
Public Const NUMCIUDADES As Byte = 6

'Número de pjs por cuenta.
Public Const MAX_ACCOUNT_CHARS As Byte = 8

''
'Direccion
'
' @param NORTH Norte
' @param EAST Este
' @param SOUTH Sur
' @param WEST Oeste
'
Public Enum eHeading
    NORTH = 1
    EAST = 2
    SOUTH = 3
    WEST = 4
End Enum

'%%%%%%%%%% CONSTANTES DE INDICES %%%%%%%%%%%%%%%
Public Const vlASALTO As Integer = 100
Public Const vlASESINO As Integer = 1000
Public Const vlCAZADOR As Integer = 5
Public Const vlNoble As Integer = 5
Public Const vlLadron As Integer = 25
Public Const vlProleta As Integer = 2

'%%%%%%%%%% CONSTANTES DE INDICES %%%%%%%%%%%%%%%
Public Const iCuerpoMuerto As Integer = 8
Public Const iCabezaMuerto As Integer = 500


Public Const iORO As Byte = 12
Public Const Pescado As Byte = 139

Public Enum PECES_POSIBLES
    Pescado1 = 139
    Pescado2 = 544
    Pescado3 = 545
    Pescado4 = 546
End Enum

Public Const NUM_PECES As Integer = 4
Public ListaPeces() As Integer


'%%%%%%%%%% CONSTANTES DE INDICES %%%%%%%%%%%%%%%
Public Enum eSkill
    Magia = 1
    Robar = 2
    Tacticas = 3
    Armas = 4
    Meditar = 5
    Apuñalar = 6
    Ocultarse = 7
    Supervivencia = 8
    Talar = 9
    Defensa = 10
    Pesca = 11
    Mineria = 12
    Carpinteria = 13
    Herreria = 14
    Domar = 15
    Proyectiles = 16
    Wrestling = 17
End Enum

Public Enum eMochilas
    Mediana = 1
    Grande = 2
End Enum

Public Const FundirMetal = 88

Public Enum eAtributos
    Fuerza = 1
    Agilidad = 2
    Inteligencia = 3
    Carisma = 4
    Constitucion = 5
End Enum

Public Const AdicionalHPGuerrero As Byte = 2 'HP adicionales cuando sube de nivel
Public Const AdicionalHPCazador As Byte = 1 'HP adicionales cuando sube de nivel

Public Const AumentoSTDef As Byte = 15
Public Const AumentoStBandido As Byte = AumentoSTDef + 3
Public Const AumentoSTLadron As Byte = AumentoSTDef + 3
Public Const AumentoSTMago As Byte = AumentoSTDef - 1
Public Const AumentoSTTrabajador As Byte = AumentoSTDef + 25

'Tamaño del mapa
Public Const XMaxMapSize As Byte = 100
Public Const XMinMapSize As Byte = 1
Public Const YMaxMapSize As Byte = 100
Public Const YMinMapSize As Byte = 1

'Tamaño del tileset
Public Const TileSizeX As Byte = 32
Public Const TileSizeY As Byte = 32

'Tamaño en Tiles de la pantalla de visualizacion
Public Const XWindow As Byte = 17
Public Const YWindow As Byte = 13

'Sonidos
Public Const SND_SWING As Byte = 2
Public Const SND_TALAR As Byte = 13
Public Const SND_PESCAR As Byte = 14
Public Const SND_MINERO As Byte = 15
Public Const SND_WARP As Byte = 3
Public Const SND_PUERTA As Byte = 5
Public Const SND_NIVEL As Byte = 6

Public Const SND_USERMUERTE As Byte = 11
Public Const SND_IMPACTO As Byte = 10
Public Const SND_IMPACTO2 As Byte = 12
Public Const SND_LEÑADOR As Byte = 13
Public Const SND_FOGATA As Byte = 14
Public Const SND_AVE As Byte = 21
Public Const SND_AVE2 As Byte = 22
Public Const SND_AVE3 As Byte = 34
Public Const SND_GRILLO As Byte = 28
Public Const SND_GRILLO2 As Byte = 29
Public Const SND_SACARARMA As Byte = 25
Public Const SND_ESCUDO As Byte = 37
Public Const MartilloHerrero As Byte = 41
Public Const LABUROCARPINTERO As Byte = 42
Public Const SND_BEBER As Byte = 46

''
' Cantidad maxima de objetos por slot de inventario
Public Const MAX_INVENTORY_OBJS As Integer = 10000

''
' Cantidad de "slots" en el inventario con mochila
Public Const MAX_INVENTORY_SLOTS As Byte = 30

''
' Cantidad de "slots" en el inventario sin mochila
Public Const MAX_NORMAL_INVENTORY_SLOTS As Byte = 20

''
' Cantidad de "slots" en el inventario de quest
Public Const MAX_QUEST_INVENTORY_SLOTS As Byte = 20

''
' Constante para indicar que se esta usando ORO
Public Const FLAGORO As Integer = MAX_INVENTORY_SLOTS + 1


' CATEGORIAS PRINCIPALES
Public Enum eOBJType
    otUseOnce = 1
    otWeapon = 2
    otArmadura = 3
    otArboles = 4
    otGuita = 5
    otPuertas = 6
    otContenedores = 7
    otCarteles = 8
    otLlaves = 9
    otForos = 10
    otPociones = 11
    otBebidas = 13
    otLeña = 14
    otFogata = 15
    otESCUDO = 16
    otCASCO = 17
    otAnillo = 18
    otTeleport = 19
    otYacimiento = 22
    otMinerales = 23
    otPergaminos = 24
    otInstrumentos = 26
    otYunque = 27
    otFragua = 28
    otBarcos = 31
    otFlechas = 32
    otBotellaVacia = 33
    otBotellaLlena = 34
    otManchas = 35          'No se usa
    otArbolElfico = 36
    otMochilas = 37
    otYacimientoPez = 38
    otTrigger = 39
    otSurpriseBox = 40
    otGuildBook = 42
    otCraftingMaterial = 43
    otTrampa = 44
    otResource = 45         ' Extractable Resouces (Trees, Mines, Fish pools, etc)
    otTool = 46             ' Tools used to extract resources. TODO: Make the crafting tools to use this type
    otCualquiera = 1000
End Enum

'Texto
Public Const FONTTYPE_TALK As String = "~255~255~255~0~0"
Public Const FONTTYPE_FIGHT As String = "~255~0~0~1~0"
Public Const FONTTYPE_WARNING As String = "~32~51~223~1~1"
Public Const FONTTYPE_INFO As String = "~65~190~156~0~0"
Public Const FONTTYPE_INFOBOLD As String = "~65~190~156~1~0"
Public Const FONTTYPE_EJECUCION As String = "~130~130~130~1~0"
Public Const FONTTYPE_PARTY As String = "~255~180~255~0~0"
Public Const FONTTYPE_VENENO As String = "~0~255~0~0~0"
Public Const FONTTYPE_GUILD As String = "~255~255~255~1~0"
Public Const FONTTYPE_SERVER As String = "~0~185~0~0~0"
Public Const FONTTYPE_GUILDMSG As String = "~228~199~27~0~0"
Public Const FONTTYPE_CONSEJO As String = "~130~130~255~1~0"
Public Const FONTTYPE_CONSEJOCAOS As String = "~255~60~00~1~0"
Public Const FONTTYPE_CONSEJOVesA As String = "~0~200~255~1~0"
Public Const FONTTYPE_CONSEJOCAOSVesA As String = "~255~50~0~1~0"
Public Const FONTTYPE_CENTINELA As String = "~0~255~0~1~0"

'Estadisticas
Public Const STAT_MAXELV As Byte = 42
Public Const STAT_MAXHP As Integer = 999
Public Const STAT_MAXSTA As Integer = 999
Public Const STAT_MAXMAN As Integer = 9999
Public Const STAT_MAXHIT_UNDER36 As Byte = 99
Public Const STAT_MAXHIT_OVER36 As Integer = 999
Public Const STAT_MAXDEF As Byte = 99

Public Const ELU_SKILL_INICIAL As Byte = 200
Public Const EXP_ACIERTO_SKILL As Byte = 50
Public Const EXP_FALLO_SKILL As Byte = 20

' **************************************************************
' **************************************************************
' ************************ TIPOS *******************************
' **************************************************************
' **************************************************************

Public Type tObservacion
    Creador As String
    Fecha As Date
    
    Detalles As String
End Type

Public Type tRecord
    Usuario As String
    Motivo As String
    Creador As String
    Fecha As Date
    
    NumObs As Byte
    Obs() As tObservacion
End Type

Private Type tDamagerOverTimeData
    IsDot As Boolean
    WaitForFirstTick As Boolean
    TickCount As Integer
    TickInterval As Long
End Type

Public Type tHechizo
    Nombre As String
    desc As String
    PalabrasMagicas As String
    
    HechizeroMsg As String
    TargetMsg As String
    PropioMsg As String
    
'    Resis As Byte
    
    Putrefaccion As Byte
    Teletransportacion As Byte
    Salta As Byte
    DistanciaSalto As Byte
    Petrificar As Byte
    Area As Byte
    Atraer As Byte
    ByPassPassive As Byte
    
    Tipo As TipoHechizo
    
    WAV As Integer
    FXgrh As Integer
    Loops As Byte
    
    SubeHP As Byte
    MinHp As Integer
    MaxHp As Integer
    
    SubeMana As Byte
    MinMana As Integer
    MaxMana As Integer
    
    SubeSta As Byte
    MinSta As Integer
    MaxSta As Integer
    
    SubeHam As Byte
    MinHam As Integer
    MaxHam As Integer
    
    SubeSed As Byte
    MinSed As Integer
    MaxSed As Integer
    
    SubeAgilidad As Byte
    MinAgilidad As Integer
    MaxAgilidad As Integer
    
    SubeFuerza As Byte
    MinFuerza As Integer
    MaxFuerza As Integer
    
    SubeCarisma As Byte
    MinCarisma As Integer
    MaxCarisma As Integer
    
    Invisibilidad As Byte
    Paraliza As Byte
    Inmoviliza As Byte
    RemoverParalisis As Byte
    RemoverEstupidez As Byte
    CuraVeneno As Byte
    Envenena As Byte
    Maldicion As Byte
    RemoverMaldicion As Byte
    Bendicion As Byte
    Estupidez As Byte
    Ceguera As Byte
    Revivir As eReviveTarget
    Morph As Byte
    Mimetiza As Byte
    RemueveInvisibilidadParcial As Byte
    LifeLeechPerc As Byte
    
    Warp As Byte
    Invoca As Byte
    NumNpc As Integer
    cant As Integer

'    Materializa As Byte
'    ItemIndex As Byte
    
    MinSkill As Integer
    ManaRequerido As Integer
    RequireFullMana As Byte

    'Barrin 29/9/03
    StaRequerido As Integer

    Target As TargetType
    
    MagicCastPowerRequired As Integer
    
    MinLevel As Byte
    
    DamageOverTime As tDamagerOverTimeData
    IgnoreMagicDefensePerc As Byte
End Type

Public Type LevelSkill
    LevelValue As Integer
End Type

Public Type UserOBJ
    ObjIndex As Integer
    Amount As Integer
    Equipped As Byte
End Type

Public Type Inventario
    Object(1 To MAX_INVENTORY_SLOTS) As UserOBJ
    WeaponEqpObjIndex As Integer
    WeaponEqpSlot As Byte
    ArmourEqpObjIndex As Integer
    ArmourEqpSlot As Byte
    EscudoEqpObjIndex As Integer
    EscudoEqpSlot As Byte
    CascoEqpObjIndex As Integer
    CascoEqpSlot As Byte
    MunicionEqpObjIndex As Integer
    MunicionEqpSlot As Byte
    AnilloEqpObjIndex As Integer
    AnilloEqpSlot As Byte
    BarcoObjIndex As Integer
    BarcoSlot As Byte
    MochilaEqpObjIndex As Integer
    MochilaEqpSlot As Byte
    FactionArmourEqpObjIndex As Integer
    FactionArmourEqpSlot As Byte
    NroItems As Integer
End Type

Public Type tPartyData
    PIndex As Integer
    RemXP As Double 'La exp. en el server se cuenta con Doubles
    TargetUser As Integer 'Para las invitaciones
End Type

Public Type Position
    X As Integer
    Y As Integer
End Type

Public Type WorldPos
    Map As Integer
    X As Integer
    Y As Integer
End Type

Public Type FXdata
    Nombre As String
    GrhIndex As Integer
    Delay As Integer
End Type

'Datos de user o npc
Public Type Char
    CharIndex As Integer
    head As Integer
    body As Integer
    
    WeaponAnim As Integer
    ShieldAnim As Integer
    CascoAnim As Integer
    
    FX As Integer
    Loops As Integer
    
    heading As eHeading
End Type

Private Type tTriggerSpell
    index As Integer    ' Spell Index
    
    WAV As Integer      ' Overrides spell-wav
    FXgrh As Integer    ' Overrides spell-fx
    Loops As Byte       ' Overrides spell-Loops
    Interval As Long    ' Overrides spell-interval
    MinHit As Integer   ' Overrides spell-MinHit
    MaxHit As Integer   ' Overrides spell-MaxHit
    
    InvokeNpcIndex As Integer ' Invokes npc
    
    DamageOverTime As tDamagerOverTimeData
    
End Type

' Trigger Data
Private Type tTriggerData
    Visible As Byte ' Users can see it or not
    Dissapears As Byte ' Dissapears when stepping on it?
    Animation As Integer ' Has own animation (-1 no animation)
    CanDetect As Byte ' Can be detected on click?
    CanDisarm As Byte ' Can be Disarm?
    CanTake As Byte ' Can be taken in order to use it again.
    
    AffectNpc As Boolean
    AffectUser As Boolean
    
    ActivationMessage As String
    
    NumSpells As Byte
    Spells() As tTriggerSpell
    
    ' Damage over time triggers
End Type

Public Type tAttackPosition
    ReducedDamageFromSplash As Boolean
    Pos As WorldPos
End Type

Public Const PROB_MULTIPLIER As Long = 10000000
Public Const MAX_DIGIT_SB_RND As Long = 100 * PROB_MULTIPLIER

Public Type tSurpriseObj 'No uso el del drop complejo de npc porque aca tmb llevan probabilidad
    ObjIndex As Integer
    Amount As Long
    prob As Long
End Type
    
Public Type tSurpriseDrops
    NroItems As Long
    Drop() As tSurpriseObj
End Type

'Profesiones
Public Type tProfession
    Name As String
    Enabled As Boolean
    SkillNumber As Byte
    SkillExpSuccess As Byte
    SkillExpFailure As Byte
    RequiredStaminaWorker As Byte
    RequiredStaminaOther As Byte
    MinRemovableResourcesPercent As Byte
    MaxRemovableResourcesPercent As Byte
    EnabledInSafeZone As Boolean
End Type

'Recursos
Public Type tResource
    ResourceNumber As Integer
    ObjIndex As Integer
    ExtractionProbability As Single
    MinPerTickWorker As Integer
    MaxPerTickWorker As Integer
    MinPerTickOther As Integer
    MaxPerTickOther As Integer
    MaxAvailableQuantity As Integer
    UnlimitedResource As Boolean
    MinToolPower As Byte
End Type


'Tipos de objetos
Public Type ObjData
    Name As String 'Nombre del obj
    
    OBJType As eOBJType 'Tipo enum que determina cuales son las caract del obj
    
    GrhIndex As Integer ' Indice del grafico que representa el obj
    GrhSecundario As Integer
    
    'Solo contenedores
    MaxItems As Integer
    Conte As Inventario
    Apuñala As Byte
    Acuchilla As Byte
    
    Cupos As Byte 'Cupos que le da al clan al usarlo
    
    TrapActivatedObject As Integer
    TrapActivableLevelActivate As Integer
    TrapActivableLevelDeactivate As Integer
    TrapActivable As Byte
    
    ReduccionApu As Byte
    
    HechizoIndex As Integer
    
    ForoID As String
    
    MinHp As Integer ' Minimo puntos de vida
    MaxHp As Integer ' Maximo puntos de vida
    
    
    MineralIndex As Integer
    LingoteInex As Integer
    
    
    proyectil As Integer
    Municion As Integer
    
    Crucial As Byte
    Newbie As Integer
    ItemGM As Byte
    
    'Puntos de Stamina que da
    MinSta As Integer ' Minimo puntos de stamina
    
    'Pociones
    TipoPocion As Byte
    MaxModificador As Integer
    MinModificador As Integer
    DuracionEfecto As Long
    MinSkill As Integer
    LingoteIndex As Integer
    
    MinHit As Integer 'Minimo golpe
    MaxHit As Integer 'Maximo golpe
    
    MinHam As Integer
    MinSed As Integer
    
    def As Integer
    MinDef As Integer ' Armaduras
    MaxDef As Integer ' Armaduras
    
    Ropaje As Integer 'Indice del grafico del ropaje
    
    NumRopajeGenerico As Integer
    NumRopajeMujerAlto As Integer
    NumRopajeHombreAlto As Integer
    NumRopajeMujerBajo As Integer
    NumRopajeHombreBajo As Integer
    NumRopajeMujerDrow As Integer
    NumRopajeHombreDrow As Integer
    
    WeaponAnim As Integer ' Apunta a una anim de armas
    WeaponRazaEnanaAnim As Integer
    ShieldAnim As Integer ' Apunta a una anim de escudo
    CascoAnim As Integer
    
    Valor As Long     ' Precio
    SalePrice As Long ' Precio de venta
    
    Cerrada As Integer
    Llave As Byte
    clave As Long 'si clave=llave la puerta se abre o cierra
    
    Radio As Integer ' Para teleps: El radio para calcular el random de la pos destino
    
    MochilaType As Byte 'Tipo de Mochila (1 la chica, 2 la grande)
    
    Guante As Byte ' Indica si es un guante o no.
    Critical As Byte ' Critical damage?
    
    IndexAbierta As Integer
    IndexCerrada As Integer
    IndexCerradaLlave As Integer
    
    Mujer As Byte
    Hombre As Byte
    
    Envenena As Byte
    Paraliza As Byte
    
    Agarrable As Byte
    
    Luminous As Boolean
    LightOffsetX As Integer
    LightOffsetY As Integer
    LightSize As Integer
    
    LingH As Integer
    LingO As Integer
    LingP As Integer
    Madera As Integer
    MaderaElfica As Integer
    
    SkHerreria As Integer
    SkCarpinteria As Integer
    
    texto As String
    
    'Clases que no tienen permitido usar este obj
    ClaseProhibida(1 To NUMCLASES) As eClass
    
    RazaProhibida(1 To NUMRAZAS) As eRaza
    
    Snd1 As Integer
    Snd2 As Integer
    Snd3 As Integer
    
    Real As Integer
    Caos As Integer
    
    NoSeCae As Integer
    NoSeTira As Integer
    NoRobable As Integer
    NoComerciable As Integer
    Intransferible As Integer
    
    MagicCastPower As Integer
    MagicDamageBonus As Integer
    
    DefensaMagicaMax As Integer
    DefensaMagicaMin As Integer
    Refuerzo As Byte
    TwoHanded As Byte
    
    ImpideParalizar As Byte
    ImpideInmobilizar As Byte
    ImpideAturdir As Byte
    ImpideCegar As Byte

    Log As Byte 'es un objeto que queremos loguear? Pablo (ToxicWaste) 07/09/07
    NoLog As Byte 'es un objeto que esta prohibido loguear?
    
    Upgrade As Integer
    
    MenuIndex As Byte
    ItemQuest As Byte
    
    Trigger As tTriggerData ' Trigger info
    
    SurpriseDrops As tSurpriseDrops
    
    ' Resource Extraction System
    DepletedGrhIndex As Integer 'ObjIndex to use when the resource is emptied
    SoundNumber As Integer 'WAV to play after the resource is emptied
    MaxExtractedQuantity As Long 'Max resource qty to gather
    RespawnCooldown As Long 'Time to respawn after emptied. Used by State Server
    NumResources As Byte ' Amount of resources that will be loaded
    Resources() As tResource 'Resources that can be extracted from this object
    ProfessionType As Byte 'Profession index
    ToolPower As Byte 'For tools, determines the power to extract certain resources.
    ' /Resource Extraction System
    
    MaxStaRecoveryPerc As Byte ' Maximum stamina recovery percentage. Used by campfires
    DisappearTimeInSec As Integer ' Time that is considered by the state server to remove the object after it was created. Used by campfires
    
    CampfireObj As Integer ' Object to be used when spawning a new campfire.
    
    MaxDistanceFromTarget As Byte
    RequiredStamina As Integer
    
    SplashDamage As Boolean
    SplashDamageType As Byte
    SplashDamageReduction As Double

End Type

Public Type Obj
    ObjIndex As Integer
    Amount As Integer
    
    PendingQty As Long 'Pending qty, decreased when workers use the resource
    Resources() As tResource 'Resources that can be extracted from this object
    ActivatedByUser As Integer 'Hunter who active
End Type

'''''''
' QUEST
'''''''
Public Type tQuestNpc
    NpcIndex As Integer
    Amount As Integer
    DropQuestObjIndex As Integer
    DropProbability As Byte
End Type

Public Type tFrags
    NumCitizens As Integer
    NumPks As Integer
    NumArmies As Integer
    NumChaos As Integer
End Type


Public Type tUserQuest
    NPCsKilled(1 To MAX_QUEST_NPC_KILLS) As Integer
    Frags As tFrags
    
    QuestIndex As Integer
    CurrentStage As Byte
    
    QuestTime As Long
    StageTime As Long
    
    StageTimeLimit As Long
    QuestTimeLimit As Long
    
    AceptedQuestTime As Date
End Type

#If NewQuest = 1 Then
    Public Type tQuestSkills
        skill As Byte
        Amount As Byte
    End Type
    
    Public Type tQuestRewards
        RewardGLD As Long
        RewardEXP As Long
        
        RewardSkills As Byte
        RewardSkill() As tQuestSkills
        
        RewardOBJs As Byte
        RewardOBJ() As Obj
    End Type
    
    Private Type tQuestStat
        Amount As Long
        Obtained As Long
    End Type
    
    Private Type tRequirementInfo
        index As Integer
        Name As String
        Stat As tQuestStat
    End Type
    
    Private Type tNPCRequirementInfo
        index As Integer
        cant As Integer
    End Type
    
    Private Type tStage
        ' Stage info
        index As Integer
        Name As String
        desc As String
        
        ' Requirements
        RequiredObjs As Byte
        RequiredObj() As Obj
        
        RequiredNpcs As Byte
        RequiredNpc() As tNPCRequirementInfo
        
        RequiredPk As tQuestStat
        RequiredCitizens As tQuestStat
        RequiredArmys As tQuestStat
        RequiredChaos As tQuestStat
        
        Time As tQuestStat
        
        NpcDestIndex As Integer
        NpcDest As String
        NpcOrigIndex As Integer
        
        ' Recompensas
        Rewards As tQuestRewards
    End Type
    
    
    Private Type tQuest
    
        Number As Integer
        Nombre As String
        desc As String
        
        NpcOrig As Long
        
        ' Requisitos
        RequiredLevelMin As Byte
        RequiredLevelMax As Byte
        RequiredStatus As Byte
        RequiredQuest As String
        RequiredRace As Byte
        RequiredClass As Byte
        RequiredGender As Byte
        RequiredFaction As Byte
    
        ' Limitaciones
        ForbiddenQuest As String
        ForbiddenRace As Byte
        ForbiddenClass As Byte
    
        Time As Long
        Repeatable As Byte
        
        ' Recompensas
        Rewards As tQuestRewards
        
        ' Stages
        NumStages As Integer
        Stages() As tStage
        
    End Type
    
    Public Type tQuestNPCs
        QuestsPresentAmount As Integer
        QuestsPresent() As Integer
    End Type
    
    
    Public Type tQuestStats
        Quest As tUserQuest
        NumInvItems As Integer
        QuestInvent(1 To MAX_QUEST_INVENTORY_SLOTS) As Obj
        NumQuestsDone As Integer
        QuestsDone() As Integer
    End Type
    
    Public QuestNPCList() As tQuestNPCs
    Public QuestList() As tQuest
#End If



#If NewQuest = 0 Then
Public QuestList() As tQuest
Public StagesList() As tStage

Public Type tQuestNpc
    NpcIndex As Integer
    Amount As Integer
    DropQuestObjIndex As Integer
    DropProbability As Byte
End Type

Public Type tFrags
    NumCitizens As Integer
    NumPks As Integer
    NumArmies As Integer
    NumChaos As Integer
End Type

Public Type tUserQuest
    NPCsKilled(1 To MAX_QUEST_NPC_KILLS) As Integer
    Frags As tFrags
    
    QuestIndex As Integer
    CurrentStage As Byte
    
    QuestTime As Long
    StageTime As Long
    
    StageTimeLimit As Long
    QuestTimeLimit As Long
    
    AceptedQuestTime As Date
End Type

Public Type tQuestStats
    Quest As tUserQuest
    NumInvItems As Integer
    QuestInvent(1 To MAX_QUEST_INVENTORY_SLOTS) As Obj
    NumQuestsDone As Integer
    QuestsDone() As Integer
End Type

Public Type tQuestSkills
    skill As Byte
    Amount As Byte
End Type

Public Enum eQuestUpdateInfo
    ieNpCs
    ieCitizens
    iePks
    ieArmies
    ieChaos
    ieQuestTime
    ieStageTime
End Enum
#End If

Public Type tModClassRace
    StartingHealth As Integer
    HealthPerLevelMin As Integer
    HealthPerLevelMax As Integer
    
    ExtraHealthAtLevel() As Integer
End Type

'[Pablo ToxicWaste]
Public Type ModClase
    Evasion As Double
    AtaqueArmas As Double
    AtaqueProyectiles As Double
    AtaqueWrestling As Double
    DamageWeapons As Double
    DamageProjectiles As Double
    DamageWrestling As Double
    PhysicalDamage As Double
    Escudo As Double
    Taming As Double
    Work As Double
    
    DistanceDmgReduction As Double
    DistanceDamageReductionStart As Byte
    
    StabChance As Byte
    StabDamageMultiplier As Double
    
    ManaPerLevelMultiplier As Double
    ManaStarterMultiplier As Double
    
    HealthPerLevelMin As Byte
    HealthPerLevelMax As Byte
    
    StaminaPerLevel As Integer
    StaminaStarter As Integer
    
    SkillsPerLevel As Integer
    SkillsStarter As Integer
    
    MagicDamageBonus As Integer
    MagicCastPower As Integer
    
    MaxInvokedPets As Integer
    MaxTammedPets As Integer
    MaxActivePets As Integer
    
    StartingHealth As Integer
    
End Type

Public Type ModRaza
    Fuerza As Single
    Agilidad As Single
    Inteligencia As Single
    Carisma As Single
    Constitucion As Single
End Type
'[/Pablo ToxicWaste]

'[KEVIN]
'Banco Objs
Public Const MAX_BANCOINVENTORY_SLOTS As Byte = 40
'[/KEVIN]

'[KEVIN]
Public Type BancoInventario
    Object(1 To MAX_BANCOINVENTORY_SLOTS) As UserOBJ
    NroItems As Integer
End Type
'[/KEVIN]

' Determina el color del nick
Public Enum eNickColor
    ieCriminal = &H1
    ieCiudadano = &H2
    ieAtacable = &H4
End Enum

'*******
'FOROS *
'*******

' Tipos de mensajes
Public Enum eForumMsgType
    ieGeneral
    ieGENERAL_STICKY
    ieREAL
    ieREAL_STICKY
    ieCAOS
    ieCAOS_STICKY
End Enum

' Indica los privilegios para visualizar los diferentes foros
Public Enum eForumVisibility
    ieGENERAL_MEMBER = &H1
    ieREAL_MEMBER = &H2
    ieCAOS_MEMBER = &H4
End Enum

' Indica el tipo de foro
Public Enum eForumType
    ieGeneral
    ieREAL
    ieCAOS
End Enum

' Limite de posts
Public Const MAX_STICKY_POST As Byte = 10
Public Const MAX_GENERAL_POST As Byte = 35

' Estructura contenedora de mensajes
'Public Type tForo
    'StickyTitle(1 To Constantes.MaxStickyPost) As String
    'StickyPost(1 To Constantes.MaxStickyPost) As String
    'GeneralTitle(1 To Constantes.MaxGeneralPost) As String
    'GeneralPost(1 To Constantes.MaxGeneralPost) As String
'End Type

#If NewQuest = 0 Then

'*********************************************************
'*********************************************************
'*********************************************************
'*********************************************************
'******* T I P O S   D E    U S U A R I O S **************
'*********************************************************
'*********************************************************
'*********************************************************
'*********************************************************

Public Type tQuestRewards
    RewardGLD As Long
    RewardEXP As Long
    
    RewardSkills As Byte
    RewardSkill() As tQuestSkills
    
    RewardOBJs As Byte
    RewardOBJ() As Obj
    
    RewardSpells As Byte
    RewardSpell() As Byte
End Type

Public Type tStage

    desc As String
    ' Final npc (End of stage; if = 0 => automatic reward)
    NpcDest As Integer
    TimeLimit As Long
    
    ' Requirements / objectives
    RequiredObjs As Byte
    RequiredObj() As Obj
    
    RequiredNpcs As Byte
    RequiredNpc() As tQuestNpc
    
    RequiredPk As Byte
    RequiredCitizens As Byte
    RequiredArmys As Byte
    RequiredChaos As Byte

    ' Rewards
    Rewards As tQuestRewards
End Type

Public Type tQuest

    Nombre As String
    desc As String
    
    ' Requisitos
    RequiredLevelMin As Byte
    RequiredLevelMax As Byte
    RequiredStatus As Byte
    RequiredQuest As Integer
    RequiredRace As Byte
    RequiredClass As Byte
    RequiredGender As Byte
    RequiredFaction As Byte

    ' Limitaciones
    ForbiddenQuest As Byte
    ForbiddenRace As Byte
    ForbiddenClass As Byte

    Time As Long

    Repeatable As Byte
    
    ' Etapas
    NumStages As Integer
    Stages() As tStage
        
    ' Recompensas
    Rewards As tQuestRewards
End Type
#End If


Public Type tReputacion 'Fama del usuario
    NobleRep As Long
    BurguesRep As Long
    PlebeRep As Long
    LadronesRep As Long
    BandidoRep As Long
    AsesinoRep As Long
    Promedio As Long
End Type

' Passive skill type
Public Type PassiveSkill
    ID As Integer
    Name As String
    Enabled As Boolean
End Type


'Estadisticas de los usuarios
Public Type UserStats
    GLD As Long 'Dinero
    Banco As Long
    
    MaxHp As Integer
    MinHp As Integer
    
    MaxSta As Integer
    MinSta As Integer
    MaxMan As Integer
    MinMAN As Integer

    MaxHam As Integer
    MinHam As Integer
    
    MaxAGU As Integer
    MinAGU As Integer
        
    def As Integer
    Exp As Double
    ELV As Byte
    ELU As Long
    MasteryPoints As Integer
    
    DuelosGanados As Long
    DuelosPerdidos As Long
    OroDuelos As Long
    
    UserAtributos(1 To NUMATRIBUTOS) As Byte
    UserAtributosBackUP(1 To NUMATRIBUTOS) As Byte
    UserHechizos(1 To MAXUSERHECHIZOS) As Integer
    UsuariosMatados As Long
    CriminalesMatados As Long
    NPCsMuertos As Long
    
    SkillPts As Integer
    
    ExpSkills(1 To NUMSKILLS) As Long
    EluSkills(1 To NUMSKILLS) As Long
    
    ' Don't use these attributes directly.
    ' Use the modSkills' functions.
    AssignedSkills(1 To NUMSKILLS) As Byte
    NaturalSkills(1 To NUMSKILLS) As Byte
    
    PlayerPoints As Long
    
    UserPassives(1 To MAXUSERPASSIVES) As PassiveSkill
    
End Type

'Flags
Public Type UserFlags
    Muerto As Byte '¿Esta muerto?
    Escondido As Byte '¿Esta escondido?
    Comerciando As Integer   ' 4 Ops. 1) MAXNPCS +1 = Bank, 1) > 0 trading with npc, 3) < 0 trading with user, 4) = 0 no trading.
    UserLogged As Boolean '¿Esta online?
    Meditando As Boolean
    Descuento As String
    Hambre As Byte
    Sed As Byte
    PuedeMoverse As Byte
    TimerLanzarSpell As Long
    PuedeTrabajar As Byte
    Envenenado As Byte
    Paralizado As Byte
    Inmovilizado As Byte
    Estupidez As Byte
    Ceguera As Byte
    Inmunidad As Byte
    invisible As Byte
    Maldicion As Byte
    Bendicion As Byte
    Oculto As Byte
    Desnudo As Byte
    Descansar As Boolean
    Hechizo As Integer
    TomoPocion As Boolean
    TipoPocion As Byte
    Putrefaccion As Integer
    Petrificado As Byte
    
    AccountBank As Integer
    
    NoPuedeSerAtacado As Boolean
    AtacablePor As Integer
    ShareNpcWith As Integer
    
    DueloPublico As Integer
    DueloIndex As Byte
    DueloTeam As Byte
    
    Vuela As Byte
    Navegando As Byte
    Seguro As Boolean
    SeguroResu As Boolean
    
    DuracionEfecto As Long
    TargetNPC As Integer ' Npc señalado por el usuario
    TargetNpcTipo As eNPCType ' Tipo del npc señalado
    OwnedNpc As Integer ' Npc que le pertenece (no puede ser atacado)
    NpcInv As Integer

    Ban As Byte
    AdministrativeBan As Byte
    
    TargetUser As Integer ' Usuario señalado
    
    TargetObj As Integer ' Obj señalado
    TargetObjMap As Integer
    TargetObjX As Integer
    TargetObjY As Integer
    
    TargetMap As Integer
    TargetX As Integer
    TargetY As Integer
    
    TargetObjInvIndex As Integer
    TargetObjInvSlot As Integer
    
    AtacadoPorNpc As Integer
    AtacadoPorUser As Integer
    NPCAtacado As Integer
    Ignorado As Boolean
    
    HelpMode As Boolean
    HelpingUser As Integer
    HelpingUserName As String
    HelpedBy As Integer
    HelpedByUserName As String
    'EnConsulta As Boolean
    
    SendDenounces As Boolean
    
    StatsChanged As Byte
    Privilegios As PlayerType
    PrivEspecial As Boolean
    
    ValCoDe As Integer
    
    LastCrimMatado As String
    LastCiudMatado As String
    
    OldBody As Integer
    OldHead As Integer
    AdminInvisible As Byte
    AdminPerseguible As Boolean
    
    ChatColor As Long
    
    '[el oso]
    MD5Reportado As String
    '[/el oso]
    
    '[Barrin 30-11-03]
    TimesWalk As Long
    StartWalk As Long
    CountSH As Long
    '[/Barrin 30-11-03]
    
    '[CDT 17-02-04]
    UltimoMensaje As Byte
    '[/CDT]
    
    Silenciado As Byte
    
    Mimetizado As Byte
    MimetizadoType As Byte
    
    lastMap As Integer
    Traveling As Byte 'Travelin Band ¿?
    
    CountQuestTime As Boolean
    ParalizedBy As String
    ParalizedByIndex As Integer
    ParalizedByNpcIndex As Integer
    LastNpcInvoked As Integer
    
    TournamentState As Byte
    bStrDextRunningOutNotified As Boolean
    nCommerceSourceUser As Integer
    LastTamedPet As Integer
    
#If EnableSecurity Then
    SecurityFlags As tSecurityFlags
#End If
    ActiveTraps() As WorldPos
End Type

Public Type UserCounters
    IdleCount As Long
    AttackCounter As Integer
    HPCounter As Integer
    RegenerationCounter As Integer
    STACounter As Integer
    Frio As Integer
    Lava As Integer
    COMCounter As Integer
    AGUACounter As Integer
    Veneno As Integer
    Paralisis As Integer
    Ceguera As Integer
    Estupidez As Integer
    Putrefaccion As Integer
    Petrificado As Integer
    
    Inmunidad As Integer
    Invisibilidad As Integer
    TiempoOculto As Integer
    
    Mimetismo As Integer
    PiqueteC As Long
    Pena As Long
    SendMapCounter As WorldPos
    '[Gonzalo]
    Saliendo As Boolean
    Salir As Integer
    '[/Gonzalo]
    
    'Barrin 3/10/03
    tInicioMeditar As Long
    bPuedeMeditar As Boolean
    'Barrin
    
    TimerLanzarSpell As Long
    TimerPuedeAtacar As Long
    TimerPuedeUsarArco As Long
    TimerPuedeTrabajar As Long
    TimerUsar As Long
    TimerMagiaGolpe As Long
    TimerGolpeMagia As Long
    TimerGolpeUsar As Long
    TimerPuedeSerAtacado As Long
    TimerPerteneceNpc As Long
    TimerEstadoAtacable As Long
    TimerHide As Long
    
    failedUsageAttempts As Long
    
    goHome As Long
    
#If EnableSecurity Then
    SecurityCounters As tSecurityCounters
#End If
End Type

'Cosas faccionarias.
Public Type tFacciones
    ArmadaReal As Byte
    FuerzasCaos As Byte
    CriminalesMatados As Long
    CiudadanosMatados As Long
    RecompensasReal As Long
    RecompensasCaos As Long
    RecibioExpInicialReal As Byte
    RecibioExpInicialCaos As Byte
    RecibioArmaduraReal As Byte
    RecibioArmaduraCaos As Byte
    Reenlistadas As Byte
    NivelIngreso As Integer
    FechaIngreso As Date
    MatadosIngreso As Integer 'Para Armadas nada mas
    NextRecompensa As Integer
End Type

Public Type tCrafting
    Cantidad As Long
    PorCiclo As Integer
End Type

Public Type tUserMensaje
    Contenido As String
    Nuevo As Boolean
End Type

Private Type tTrainningData
    startTick As Long
    trainningTime As Long
End Type

Public Type tPet
    NpcIndex As Integer     ' The Index of the NPC in the server
    NpcNumber As Integer    ' The NPC Number. Previously known as PetType
    RemainingLife As Integer      ' The remaining life of the NPC.
    IsInvoked As Boolean
End Type

Public Type tAccountData
    ID As Long
    Name As String
    Email As String
    Password As String
    Token As String
    Status As Byte
    BanDetail As String
    CreationDate As String
    BankGold As Long
    BankPassword As String
End Type

Public Type tUserPunishment
    ID As Long
    Punisher As String
    Reason As String
    EndDate As Date
End Type

Public Type tUserGuild
    IdGuild As Integer
    GuildIndex As Integer
    
    GuildRange As Byte

    RoleId As Integer
    RoleIndex As Integer
    
    GuildMemberIndex As Integer
End Type

Public Enum eCraftingStoreMaterialProvider
    StoreOwnerMaterials
    CustomerMaterials
End Enum

Public Type tCraftingStoreItem
    Recipe As Integer
    RecipeItem As Integer
    ConstructionPrice As Long
    MaterialsPrice As Long

    AmountCrafted As Long
    MoneyEarned As Double
End Type

Public Type tCraftingStore
    Items() As tCraftingStoreItem
    ItemsQty As Integer
    StoreType As eCraftingStoreMaterialProvider
    IsOpen As Boolean
    
    CraftedObjectsQty As Long
    MoneyEarned As Double
    LastCraftedObjectAt As Long
End Type

Public Type tUserCraftingRecipes
    Calculated As Boolean

    CarpentryItemsQty As Integer
    CarpentryItems() As Integer
    
    BlacksmithWeaponsQty As Integer
    BlacksmithWeapons() As Integer
    
    BlacksmithArmorsQty As Integer
    BlacksmithArmors() As Integer
End Type

'Tipo de los Usuarios
Public Type User
    Name As String
    secName As String
    ID As Long
    
    CraftingStore As tCraftingStore
    
    OverHeadIcon As Integer

    LastCompletedPacket As Integer

    RestObjectCoords As WorldPos

    AccountName As String
    AccountId As Long
    AccountCharNames(1 To MAX_ACCOUNT_CHARS) As String
    nSessionId As Integer
    ClientTempCode As String
    bIsPremium As Boolean
    
    ShowName As Boolean 'Permite que los GMs oculten su nick con el comando /SHOWNAME
    
    Char As Char 'Define la apariencia
    OrigChar As Char
    
    desc As String ' Descripcion
    DescRM As String
    
    clase As eClass
    raza As eRaza
    Genero As eGenero
    Email As String
    Hogar As eCiudad
        
    Invent As Inventario
    
    Pos As WorldPos
    VolverDueloPos As WorldPos
    
    'Outgoing and incoming messages
    ConnIDValida As Boolean
    IP           As String
    IPLong       As Long
    

    '[KEVIN]
    BancoInvent As BancoInventario
    '[/KEVIN]
    
    Counters As UserCounters
    bShowAccountForm As Boolean
    bForceCloseAccount As Boolean
    
    Construir As tCrafting
    
    TammedPets() As tPet
    TammedPetsCount As Integer
    
    InvokedPets() As tPet
    InvokedPetsCount As Integer
    
    
    'MascotasIndex() As Integer
    'MascotasType() As Integer
    'MascotasLife() As Integer
    
    'NroMascotas As Integer
    PetAliveCount As Integer
    
    SelectedPet As Byte
    
    Stats As UserStats
    flags As UserFlags
    
    Reputacion As tReputacion
    
    Faccion As tFacciones
    
    CraftableElements As tUserCraftingRecipes
    
#If EnableSecurity Then
    Security As SecurityData
#End If

#If ConUpTime Then
    LogOnTime As Date
    UpTime As Long
#End If

    ComUsu As tCOmercioUsuario
    Challenge As t_challenge
    
    Guild As tUserGuild
   
    'FundandoGuildAlineacion As ALINEACION_GUILD     'esto esta aca hasta que se parchee el cliente y se pongan cadenas de datos distintas para cada alineacion
    EscucheClan As Integer
    AspiranteA As Integer
    
    PartyIndex As Integer   'index a la party q es miembro
    PartySolicitud As Integer   'index a la party q solicito
    
    KeyCrypt As Integer
    
    AreasInfo As AreaInfo

    ' Quest
    QuestStats As tQuestStats
    
    CurrentInventorySlots As Byte
    
    trainningData As tTrainningData
    
    Mensajes() As tUserMensaje
    UltimoMensaje As Byte
    
    InstanceId As Long 'unique identifier for user
    
    Punishment As tUserPunishment
    
    DbConnectionEventId As Long
    
    Masteries As tUserMasteryBoost
End Type


'*********************************************************
'*********************************************************
'*********************************************************
'*********************************************************
'**  T I P O S   D E    N P C S **************************
'*********************************************************
'*********************************************************
'*********************************************************
'*********************************************************

Public Type tIntervalos
    Walk As Integer
    Hit As Integer
    MoveAttack As Integer
End Type

Public Type NPCStats
    Alineacion As Integer
    MaxHp As Long
    MinHp As Long
    MaxHit As Integer
    MinHit As Integer
    def As Integer
    defM As Integer
End Type

Public Type NpcCounters
    Paralisis As Integer
    TiempoExistencia As Long
End Type

Public Type NPCFlags
    AfectaParalisis As Byte
    Domable As Integer
    ItemToTame As Integer
    Respawn As Byte
    NPCActive As Boolean '¿Esta vivo?
    Follow As Boolean
    Faccion As Byte
    AtacaDoble As Byte
    LanzaSpells As Byte
    
    ShowName As Byte
    
    Boss As Byte
    
    KeepHeading As Byte
    
    Invocador As Integer
    Invocacion() As Integer
    MaxInvocaciones As Byte
    
    ExpCount As Long
    
    OldMovement As TipoAI
    OldHostil As Byte
    
    DistanciaMaxima As Byte
    VolviendoOrig As Byte
    VolviendoInt As Byte
    
    AguaValida As Byte
    TierraInvalida As Byte
    
    Sound As Integer
    AttackedBy As String
    AttackedFirstBy As String
    BackUp As Byte
    RespawnOrigPos As Byte
    
    Envenenado As Byte
    Paralizado As Byte
    Inmovilizado As Byte
    invisible As Byte
    Maldicion As Byte
    Bendicion As Byte
    
    Snd1 As Integer
    Snd2 As Integer
    Snd3 As Integer
    
    isAffectedByDOT As Boolean
End Type

Public Type tCriaturasEntrenador
    NpcIndex As Integer
    NpcName As String
    tmpIndex As Integer
End Type

' New type for holding the pathfinding info
Public Type NpcPathFindingInfo
    Path() As tVertice      ' This array holds the path
    Target As Position      ' The location where the NPC has to go
    PathLenght As Integer   ' Number of steps *
    CurPos As Integer       ' Current location of the npc
    TargetUser As Integer   ' UserIndex chased
    NoPath As Boolean       ' If it is true there is no path to the target location
    
    '* By setting PathLenght to 0 we force the recalculation
    '  of the path, this is very useful. For example,
    '  if a NPC or a User moves over the npc's path, blocking
    '  its way, the function NpcLegalPos set PathLenght to 0
    '  forcing the seek of a new path.
    
End Type
' New type for holding the pathfinding info

Public Type tDrops
    DropIndex As Integer
    Probabilidad As Single
    NoExcluyente As Byte
End Type


Public Type Char_Acc_Data
    ID               As Long
    Nick_Name        As String
    Character        As Char
    Nivel            As Byte
    Pos_Map          As String
    Muerto           As Boolean
    bSailing         As Boolean
End Type

Public Const MAX_NPC_DROPS As Byte = 5

Public Type npc
    Name As String
    Char As Char 'Define como se vera
    desc As String
    
    ExtraBodies As Byte
    ExtraBody() As Integer
    ActualBody As Byte
    
    Tag As String
    
    NumInvocaciones As Byte
    NpcsInvocables() As Integer
    
    NPCtype As eNPCType
    Numero As Integer

    InvReSpawn As Byte

    Comercia As Integer
    Target As Long
    TargetNPC As Long
    TipoItems As Integer

    Veneno As Byte

    Pos As WorldPos 'Posicion
    Orig As WorldPos
    SkillDomar As Integer

    PathFinding As Byte 'Tipo de PathFinding que usa
    
    Intervalos As tIntervalos
    Timers As clsTimers
    
    Movement As TipoAI
    Attackable As Byte
    Hostile As Byte
    PoderAtaque As Long
    PoderEvasion As Long

    ' Quest
    NumQuests As Integer
    Quest() As Integer
    
    Owner As Integer

    GiveEXP As Long
    GiveEXPTierra As Long
    
    GiveGLD As Long
    Drop() As tDrops
    NroDrops As Integer
    
    'Flecha en NPC
    TengoFlechas(1 To 6) As Integer
    
    Stats As NPCStats
    flags As NPCFlags
    Contadores As NpcCounters
    
    Invent As Inventario
    CanAttack As Byte
    
    NroExpresiones As Byte
    Expresiones() As String ' le da vida ;)
    
    NroSpells As Byte
    Spells() As Integer  ' le da vida ;)
    
    '<<<<Entrenadores>>>>>
    NroCriaturas As Integer
    Criaturas() As tCriaturasEntrenador
    MaestroUser As Integer
    MaestroNpc As Integer
    Mascotas As Integer
    
    ' New!! Needed for pathfindig
    PFINFO As NpcPathFindingInfo
    AreasInfo As AreaInfo
    
    'Hogar
    Ciudad As Byte
    
    MenuIndex As Byte
    
    'Para diferenciar entre clanes
    ClanIndex As Integer
    
    Exists As Boolean
    
    level As Byte
    OffsetReducedExp As Byte
    OffsetModificator As Single
    
    MasteryStarter As Boolean
    OverHeadIcon As Integer
    
    InstanceId As Long 'unique identifier for npc
End Type

'**********************************************************
'**********************************************************
'******************** Tipos del mapa **********************
'**********************************************************
'**********************************************************
'Spawn Pos
Public Type tNpcSpawnPos
    Pos() As Position
End Type

'Tile
Public Type MapBlock
    Blocked As Byte
    Graphic(1 To 4) As Integer
    UserIndex As Integer
    NpcIndex As Integer
    ObjInfo As Obj
    TileExit As WorldPos
    Trigger As eTrigger
End Type

' Extractable Resource System
Type tExtractableResourceGroup
    ObjNumber As Integer ' The ObjNumber associated to the resource
    
    ResourceList() As WorldPos ' A list of all the resource positions in the map
    ResourceQty As Integer ' The amount of resources of the same type
    
    EmptyResourcePositions() As WorldPos ' A list of positions where the resources are empty
    EmptyResourceQty As Integer ' The amount of empty resources
End Type

Type tMapExtractableResourceData
    ResourceGroup() As tExtractableResourceGroup ' A list of grouped resources
    ResourceGroupQty As Integer ' Amount of resource groups (grouped by obj number)
End Type
' / Extractable Resource System

'Info del mapa
Type MapInfo
    NumUsers As Integer
    
    NpcSpawnPos(0 To 1) As tNpcSpawnPos
    
    NumMusic As Byte
    Music() As String
    
    Name As String
    StartPos As WorldPos
    OnDeathGoTo As WorldPos
    
    MapVersion As Integer
    Pk As Boolean
    MagiaSinEfecto As Byte
    NoEncriptarMP As Byte
    MismoBando As Byte
    
    ' Anti Magias/Habilidades
    InviSinEfecto As Byte
    ResuSinEfecto As Byte
    OcultarSinEfecto As Byte
    InvocarSinEfecto As Byte
    InmovilizarSinEfecto As Byte
    
    RoboNpcsPermitido As Byte
    
    MapaTierra As Byte
    
    Terreno As Byte
    Zona As Byte
    Restringir As Byte
    BackUp As Byte
    
    MapResources As tMapExtractableResourceData    ' Holds all the information about resources in the map.
End Type

'********** V A R I A B L E S     P U B L I C A S ***********

Public SERVERONLINE As Boolean
Public ULTIMAVERSION As String
Public OUTDATED_VERSION As String
Public BackUp As Boolean ' TODO: Se usa esta variable ?

Public ListaRazas(1 To NUMRAZAS) As String
Public SkillsNames(1 To NUMSKILLS) As String
Public ListaClases(1 To NUMCLASES) As String
Public ListaAtributos(1 To NUMATRIBUTOS) As String


Public RECORDusuarios As Long

'
'Directorios
'

''
'Ruta base del server, en donde esta el "server.ini"
Public IniPath As String

''
'Ruta base para guardar los chars
Public CharPath As String

''
'Ruta base para los archivos de mapas
Public MapPath As String

''
'Ruta base para los DATs
Public DatPath As String

''
'Bordes del mapa
Public MinXBorder As Byte
Public MaxXBorder As Byte
Public MinYBorder As Byte
Public MaxYBorder As Byte

''
'Numero de usuarios actual
Public NumUsers As Integer
Public LastUser As Integer
Public LastChar As Integer
Public NumChars As Integer
Public LastNPC As Integer
Public NumNpcs As Integer
Public NumFX As Integer
Public NumMaps As Integer
Public NumObjDatas As Integer
Public NumNpcsDat As Integer
Public NumeroHechizos As Integer
Public AllowMultiLogins As Byte
Public IdleLimit As Integer
Public MaxUsers As Integer
Public HideMe As Byte
Public LastBackup As String
Public Minutos As String
Public haciendoBK As Boolean
Public PuedeCrearPersonajes As Integer
Public ServerSoloGMs As Integer
Public NumRecords As Integer
Public HappyHour As Single
Public HappyHourActivated As Boolean
Public HappyHourDays(1 To 7) As Single
Public lNumHappyDays As Long

''
'Esta activada la verificacion MD5 ?
Public MD5ClientesActivado As Byte


Public EnPausa As Boolean
Public EnTesting As Boolean


'*****************ARRAYS PUBLICOS*************************
Public UserList() As User 'USUARIOS
Public Npclist(1 To MAXNPCS) As npc 'NPCS
Public MapData() As MapBlock
Public MapInfo() As MapInfo
Public Hechizos() As tHechizo
Public charList(1 To MAXCHARS) As Integer
Public ObjData() As ObjData
Public NpcData() As npc
Public FX() As FXdata
Public SpawnList() As tCriaturasEntrenador
Public LevelSkill(1 To 50) As LevelSkill
Public ForbidenNames() As String
Public MD5s() As String
Public BanIps As Collection
Public Parties(1 To MAX_PARTIES) As clsParty
Public ModRaza(1 To NUMRAZAS) As ModRaza
Public ModTrabajo(1 To NUMCLASES) As Double
Public TablaExperiencia(1 To 50) As Long
Public DistribucionEnteraVida(1 To 5) As Integer
Public DistribucionSemienteraVida(1 To 4) As Integer
Public Ciudades(1 To NUMCIUDADES) As WorldPos
Public ListaCiudades(1 To NUMCIUDADES) As String
Public distanceToCities() As HomeDistance
Public Records() As tRecord
Public Professions() As tProfession
Public Resources() As tResource
'*********************************************************

Type HomeDistance
    distanceToCity(1 To NUMCIUDADES) As Integer
End Type

Public Nix As WorldPos
Public Ullathorpe As WorldPos
Public Banderbill As WorldPos
Public Lindos As WorldPos
Public Arghal As WorldPos
Public Arkhein As WorldPos
Public Nemahuak As WorldPos

Public Prision As WorldPos
Public Libertad As WorldPos

Public Ayuda As cCola
Public Denuncias As cCola
Public ConsultaPopular As ConsultasPopulares
Public SonidosMapas As SoundMapInfo

Public Declare Function GetRealTickCount Lib "kernel32" Alias "GetTickCount" () As Long

Public Declare Function writeprivateprofilestring Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationname As String, ByVal lpKeyname As Any, ByVal lpString As String, ByVal lpfilename As String) As Long
Public Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationname As String, ByVal lpKeyname As Any, ByVal lpdefault As String, ByVal lpreturnedstring As String, ByVal nsize As Long, ByVal lpfilename As String) As Long

Public Declare Sub ZeroMemory Lib "kernel32.dll" Alias "RtlZeroMemory" (ByRef destination As Any, ByVal length As Long)

Public Enum e_ObjetosCriticos
    Manzana = 1
    Manzana2 = 2
    ManzanaNewbie = 467
End Enum

Public Enum eMessages
    DontSeeAnything
    NPCSwing
    NPCKillUser
    BlockedWithShieldUser
    BlockedWithShieldother
    UserSwing
    SafeModeOn
    SafeModeOff
    ResuscitationSafeOff
    ResuscitationSafeOn
    NobilityLost
    CantUseWhileMeditating
    NPCHitUser
    UserHitNPC
    UserAttackedSwing
    UserHittedByUser
    UserHittedUser
    WorkRequestTarget
    HaveKilledUser
    UserKill
    EarnExp
    Home
    CancelHome
    FinishHome
End Enum

Public Enum eGMCommands
    GMMessage = 1           '/GMSG
    ShowName                '/SHOWNAME
    OnlineRoyalArmy         '/ONLINEREAL
    OnlineChaosLegion       '/ONLINECAOS
    GoNearby                '/IRCERCA
    comment                 '/REM
    serverTime              '/HORA
    Where                   '/DONDE
    CreaturesInMap          '/NENE
    WarpMeToTarget          '/TELEPLOC
    WarpChar                '/TELEP
    Silence                 '/SILENCIAR
    SOSShowList             '/SHOW SOS
    SOSRemove               'SOSDONE
    GoToChar                '/IRA
    invisible               '/INVISIBLE
    GMPanel                 '/PANELGM
    RequestUserList         'LISTUSU
    Jail                    '/CARCEL
    KillNPC                 '/RMATA
    WarnUser                '/ADVERTENCIA
    EditChar                '/MOD
    RequestCharInfo         '/INFO
    RequestCharStats        '/STAT
    RequestCharGold         '/BAL
    RequestCharInventory    '/INV
    RequestCharBank         '/BOV
    RequestCharSkills       '/SKILLS
    ReviveChar              '/REVIVIR
    OnlineGM                '/ONLINEGM
    OnlineMap               '/ONLINEMAP
    Forgive                 '/PERDON
    Kick                    '/ECHAR
    Execute                 '/EJECUTAR
    BanChar                 '/BAN
    UnBanChar               '/UNBAN
    NPCFollow               '/SEGUIR
    SummonChar              '/SUM
    SpawnListRequest        '/CC
    SpawnCreature           'SPA
    ResetNPCInventory       '/RESETINV
    CleanWorld              '/LIMPIAR
    ServerMessage           '/RMSG
    NickToIP                '/NICK2IP
    IPToNick                '/IP2NICK
    GuildOnlineMembers      '/ONCLAN
    TeleportCreate          '/CT
    TeleportDestroy         '/DT
    RainToggle              '/LLUVIA
    SetCharDescription      '/SETDESC
    ForceMIDIToMap          '/FORCEMIDIMAP
    ForceWAVEToMap          '/FORCEWAVMAP
    RoyalArmyMessage        '/REALMSG
    ChaosLegionMessage      '/CAOSMSG
    CitizenMessage          '/CIUMSG
    CriminalMessage         '/CRIMSG
    TalkAsNPC               '/TALKAS
    DestroyAllItemsInArea   '/MASSDEST
    AcceptRoyalCouncilMember '/ACEPTCONSE
    AcceptChaosCouncilMember '/ACEPTCONSECAOS
    ItemsInTheFloor         '/PISO
    MakeDumb                '/ESTUPIDO
    MakeDumbNoMore          '/NOESTUPIDO
    DumpIPTables            '/DUMPSECURITY
    CouncilKick             '/KICKCONSE
    SetTrigger              '/TRIGGER
    AskTrigger              '/TRIGGER with no args
    BannedIPList            '/BANIPLIST
    BannedIPReload          '/BANIPRELOAD
    GuildMemberList         '/MIEMBROSCLAN
    GuildBan                '/BANCLAN
    BanIP                   '/BANIP
    UnbanIP                 '/UNBANIP
    CreateItem              '/CI
    DestroyItems            '/DEST
    ChaosLegionKick         '/NOCAOS
    RoyalArmyKick           '/NOREAL
    ForceMIDIAll            '/FORCEMIDI
    ForceWAVEAll            '/FORCEWAV
    RemovePunishment        '/BORRARPENA
    TileBlockedToggle       '/BLOQ
    KillNPCNoRespawn        '/MATA
    KillAllNearbyNPCs       '/MASSKILL
    LastIP                  '/LASTIP
    ChangeMOTD              '/MOTDCAMBIA
    SetMOTD                 'ZMOTD
    SystemMessage           '/SMSG
    CreateNPC               '/ACC
    CreateNPCWithRespawn    '/RACC
    ImperialArmour          '/AI1 - 4
    ChaosArmour             '/AC1 - 4
    NavigateToggle          '/NAVE
    ServerOpenToUsersToggle '/HABILITAR
    TurnOffServer           '/APAGAR
    TurnCriminal            '/CONDEN
    ResetFactions           '/RAJAR
    RemoveCharFromGuild     '/RAJARCLAN
    RequestCharMail         '/LASTEMAIL
    AlterPassword           '/APASS
    AlterMail               '/AEMAIL
    AlterName               '/ANAME
    DoBackUp                '/DOBACKUP
    ShowGuildMessages       '/SHOWCMSG
    SaveMap                 '/GUARDAMAPA
    ChangeMapInfoPK         '/MODMAPINFO PK
    ChangeMapInfoBackup     '/MODMAPINFO BACKUP
    ChangeMapInfoRestricted '/MODMAPINFO RESTRINGIR
    ChangeMapInfoNoMagic    '/MODMAPINFO MAGIASINEFECTO
    ChangeMapInfoNoInvi     '/MODMAPINFO INVISINEFECTO
    ChangeMapInfoNoResu     '/MODMAPINFO RESUSINEFECTO
    ChangeMapInfoLand       '/MODMAPINFO TERRENO
    ChangeMapInfoZone       '/MODMAPINFO ZONA
    ChangeMapInfoStealNpc   '/MODMAPINFO ROBONPC
    ChangeMapInfoNoOcultar  '/MODMAPINFO OCULTARSINEFECTO
    ChangeMapInfoNoInvocar  '/MODMAPINFO INVOCARSINEFECTO
    SaveChars               '/GRABAR
    CleanSOS                '/BORRAR SOS
    ShowServerForm          '/SHOW INT
    night                   '/NOCHE
    KickAllChars            '/ECHARTODOSPJS
    ReloadNPCs              '/RELOADNPCS
    ReloadServerIni         '/RELOADSINI
    ReloadSpells            '/RELOADHECHIZOS
    ReloadObjects           '/RELOADOBJ
    Restart                 '/REINICIAR
    ResetAutoUpdate         '/AUTOUPDATE
    ChatColor               '/CHATCOLOR
    Ignored                 '/IGNORADO
    CheckSlot               '/SLOT
    SetIniVar               '/SETINIVAR LLAVE CLAVE VALOR
    CreatePretorianClan     '/CREARPRETORIANOS
    RemovePretorianClan     '/ELIMINARPRETORIANOS
    EnableDenounces         '/DENUNCIAS
    ShowDenouncesList       '/SHOW DENUNCIAS
    MapMessage              '/MAPMSG
    SetDialog               '/SETDIALOG
    Impersonate             '/IMPERSONAR
    Imitate                 '/MIMETIZAR
    RecordAdd
    RecordRemove
    RecordAddObs
    RecordListRequest
    RecordDetailsRequest
    PMSend
    PMDeleteUser
    PMListUser
    RequestTournamentCompetitors
    Descalificar            '/DESCALIFICAR
    Pelea                   '/PELEA Nick@Nick
    CerrarTorneo            '/CERRARTORNEO
    IniciarTorneo           '/HTORNEO
    TorunamentEdit
    RequestTournamentConfig
    AlterGuildName
    HigherAdminsMessage
    GetPunishmentTypeList   ' Get the list of punishment type enabled in the server.
    AdminChangeGuildAlign
    ChangeMapInfoNoInmo
    ChangeMapInfoMismoBando
    SpawnBoss
End Enum

Public Const GOHOME_PENALTY As Integer = 5
Public Const GM_MAP As Integer = 49

Public Const TELEP_OBJ_INDEX As Integer = 1012

Public Const HUMANO_H_PRIMER_CABEZA As Integer = 1
Public Const HUMANO_H_ULTIMA_CABEZA As Integer = 40 'En verdad es hasta la 51, pero como son muchas estas las dejamos no seleccionables

Public Const ELFO_H_PRIMER_CABEZA As Integer = 101
Public Const ELFO_H_ULTIMA_CABEZA As Integer = 122

Public Const DROW_H_PRIMER_CABEZA As Integer = 201
Public Const DROW_H_ULTIMA_CABEZA As Integer = 221

Public Const ENANO_H_PRIMER_CABEZA As Integer = 301
Public Const ENANO_H_ULTIMA_CABEZA As Integer = 319

Public Const GNOMO_H_PRIMER_CABEZA As Integer = 401
Public Const GNOMO_H_ULTIMA_CABEZA As Integer = 416
'**************************************************
Public Const HUMANO_M_PRIMER_CABEZA As Integer = 70
Public Const HUMANO_M_ULTIMA_CABEZA As Integer = 89

Public Const ELFO_M_PRIMER_CABEZA As Integer = 170
Public Const ELFO_M_ULTIMA_CABEZA As Integer = 188

Public Const DROW_M_PRIMER_CABEZA As Integer = 270
Public Const DROW_M_ULTIMA_CABEZA As Integer = 288

Public Const ENANO_M_PRIMER_CABEZA As Integer = 370
Public Const ENANO_M_ULTIMA_CABEZA As Integer = 384

Public Const GNOMO_M_PRIMER_CABEZA As Integer = 470
Public Const GNOMO_M_ULTIMA_CABEZA As Integer = 484

' Por ahora la dejo constante.. SI se quisiera extender la propiedad de paralziar, se podria hacer
' una nueva variable en el dat.
Public Const GUANTE_HURTO As Integer = 873

Public Const HACHA_BARBARO As Integer = 159
Public Const HACHA_2FILOS As Integer = 129
Public Const MAZO_JUICIO As Integer = 990
Public Const ESPADA_VIKINGA As Integer = 123
Public Const ESPADA_PLATA As Integer = 403
'''''''
'' Pretorianos
'''''''
Public ClanPretoriano() As clsClanPretoriano

Public Const MAX_DENOUNCES As Integer = 20

'Mensajes de los NPCs enlistadores (Nobles):
Public Const MENSAJE_REY_CAOS As String = "¿Esperabas pasar desapercibido, intruso? Los servidores del Demonio no son bienvenidos, ¡Guardias, a él!"
Public Const MENSAJE_REY_CRIMINAL_NOENLISTABLE As String = "Tus pecados son grandes, pero aún así puedes redimirte. El pasado deja huellas, pero aún puedes limpiar tu alma."
Public Const MENSAJE_REY_CRIMINAL_ENLISTABLE As String = "Limpia tu reputación y paga por los delitos cometidos. Un miembro de la Armada Real debe tener un comportamiento ejemplar."

Public Const MENSAJE_DEMONIO_REAL As String = "Lacayo de Tancredo, ve y dile a tu gente que nadie pisará estas tierras si no se arrodilla ante mi."
Public Const MENSAJE_DEMONIO_CIUDADANO_NOENLISTABLE As String = "Tu indecisión te ha condenado a una vida sin sentido, aún tienes elección... Pero ten mucho cuidado, mis hordas nunca descansan."
Public Const MENSAJE_DEMONIO_CIUDADANO_ENLISTABLE As String = "Siento el miedo por tus venas. Deja de ser escoria y únete a mis filas, sabrás que es el mejor camino."

Public Administradores As clsIniManager

Public Const MIN_AMOUNT_LOG As Integer = 1000
Public Const MIN_VALUE_LOG As Long = 50000
Public Const MIN_GOLD_AMOUNT_LOG As Long = 10000

'Modificador de defensa para armaduras de segunda jerarquía.
Public Const MOD_DEF_SEG_JERARQUIA As Single = 1.25

Public AnimHogar(1 To 4) As Integer
Public AnimHogarNavegando(1 To 4) As Integer

'Caracteres
Public Const CAR_COMUNES = "aaaaAAAAeeeeEEEEiiiiIIIIooooOOOOuuuuUUUUnN            "
Public Const CAR_ESPECIALES = "áàäâÁÀÄÂéèëêÉÈËÊíìïîÍÌÏÎóòöôÓÒÖÔúùüûÚÙÜÛñÑ.,:;()¡!¿?-_"
Public Const CAR_ESPECIALES_CLANES = ".;,'"
Public Const CAR_COMUNES_CLANES = "    "


''
' Constante para indicar que estamos bovedeando
Public Const TRADING_BANK As Integer = MAXNPCS + 1


' PUNISHMENT SUBTYTPES
Public listBanTypes() As tPunishmentType
Public listJailTypes() As tPunishmentType

Public Const PUNISHMENT_SUBTYPE_JAIL As Byte = 1
Public Const PUNISHMENT_SUBTYPE_BAN As Byte = 2

Public Type tPunishmentRule
    Count As Integer
    severity As Integer
End Type


Public Type tPunishmentType
    ID As Integer
    Name As String
    BaseType As Byte
    Rules() As tPunishmentRule
    EndDate As Date
    AddJail As Boolean
    AddBan As Boolean
    NextPunishment As Integer
End Type

' Let's try to avoid the MySQL Timeout
Public mysql_requery_time As Byte

Public Const Assassin_NPC_Stab_Chance As Integer = 24

'Passive skills Enum

Public Enum ePassiveSpells
    ParalysisImmunity = 1
    IndomitableWill
    Regeneration
    VitalRestoration
    Berserk
End Enum

'Constantes del servidor.

Public Type tConstantes
    MaxPrivateMessages As Byte
    TiempoCarcelPiquete As Byte
    MaxNpcDrops As Byte
    GoHomePenalty As Byte
    MaxDenuncias As Byte
    MaxPartyMembers As Byte
    MaxPartyDifLevel As Byte
    MaxMensajesForo As Byte
    MaxAnunciosForo As Byte
    GuildLevelMax As Byte
    MinGuildMembers As Integer
    MaxGuildMembers As Integer
    ElfCampfireDuration As Long
    NormalCampfireDuration As Long
    MinStaRecoveryPerc As Long
    MaxStaRecoveryPerc As Long
    CraftingStoreMap As Integer
    CraftingStoreOverheadIcon As Integer
End Type

Public Constantes As tConstantes

Public Type tConstantesBalance
    LimiteNewbie As Byte
    MaxRep As Long
    MaxOro As Double
    MaxExp As Double
    MaxUsersMatados As Long
    MaxAtributos As Byte
    MinAtributos As Byte
    MaxLvl As Byte
    MaxHp As Integer
    MaxSta As Integer
    MaxMan As Integer
    EluSkillInicial As Integer
    ExpAciertoSkill As Byte
    ExpFalloSkill As Byte
    ModDefSegJerarquia As Single
    MinCrearPartyLevel As Byte
    IntMoveAttack As Integer
    ModGoldMultiplier As Double
    ModExpMultiplier As Double
    ModTrainingExpMultiplier As Double
    MaxActiveTrapQty As Integer
End Type

Public ConstantesBalance As tConstantesBalance

Public Type tConstantesFX
    FxSangre As Byte
    FxWarp As Byte
    FxMeditarChico As Byte
    FxMeditarMediano As Byte
    FxMeditarGrande As Byte
    FxMeditarXGrande As Byte
    FxMeditarXXGrande As Byte
End Type

Public ConstantesFX As tConstantesFX

Public Type tConstantesGRH
    FragataFantasmal As Integer
    FragataReal As Integer
    FragataCaos As Integer
    Barca As Integer
    Galera As Integer
    Galeon As Integer
    BarcaCiuda As Integer
    BarcaCiudaAtacable As Integer
    GaleraCiuda As Integer
    GaleraCiudaAtacable As Integer
    GaleonCiuda As Integer
    GaleonCiudaAtacable As Integer
    BarcaReal As Integer
    BarcaRealAtacable As Integer
    GaleraReal As Integer
    GaleraRealAtacable As Integer
    GaleonReal As Integer
    GaleonRealAtacable As Integer
    BarcaPk As Integer
    GaleraPk As Integer
    GaleonPk As Integer
    BarcaCaos As Integer
    GaleraCaos As Integer
    GaleonCaos As Integer
    NingunEscudo As Byte
    NingunCasco As Byte
    NingunArma As Byte
    CuerpoMuerto As Integer
    CabezaMuerto As Integer
    HumanoHPrimerCabeza As Integer
    HumanoHUltimaCabeza As Integer
    ElfoHPrimerCabeza As Integer
    ElfoHUltimaCabeza As Integer
    DrowHPrimerCabeza As Integer
    DrowHUltimaCabeza As Integer
    EnanoHPrimerCabeza As Integer
    EnanoHUltimaCabeza As Integer
    GnomoHPrimerCabeza As Integer
    GnomoHUltimaCabeza As Integer
    HumanoMPrimerCabeza As Integer
    HumanoMUltimaCabeza As Integer
    ElfoMPrimerCabeza As Integer
    ElfoMUltimaCabeza As Integer
    DrowMPrimerCabeza As Integer
    DrowMUltimaCabeza As Integer
    EnanoMPrimerCabeza As Integer
    EnanoMUltimaCabeza As Integer
    GnomoMPrimerCabeza As Integer
    GnomoMUltimaCabeza As Integer
End Type

Public ConstantesGRH As tConstantesGRH

Public Type tConstantesItems
    EspadaMataDragones As Integer
    LingoteHierro As Integer
    LingotePlata As Integer
    LingoteOro As Integer
    Leña As Integer
    LeñaElfica As Integer
    HachaLeñador As Integer
    HachaLeñaElfica As Integer
    PiqueteMinero As Integer
    HachaLeñadorNW As Integer
    PiqueteMineroNW As Integer
    CañaPescaNW As Integer
    SerruchoCarpinteroNW As Integer
    MartilloHerreroNW As Integer
    Daga As Integer
    FogataApagada As Integer
    Fogata As Integer
    FogataElfica As Integer
    RamitaElfica As Integer
    MartilloHerrero As Integer
    SerruchoCarpintero As Integer
    RedPesca As Integer
    CañaPesca As Integer
    Flecha As Integer
    Flecha1 As Integer
    Flecha2 As Integer
    Flecha3 As Integer
    FlechaNewbie As Integer
    Cuchillas As Integer
    Oro As Integer
    NumPescados As Integer
    Pescado1 As Integer
    Pescado2 As Integer
    Pescado3 As Integer
    Pescado4 As Integer
    Telep As Integer
    GuanteHurto As Integer
    RequiredGuildItem As Integer
    RequiredGuildItemCant As Integer
End Type

Public ConstantesItems As tConstantesItems

Public Type tConstantesHechizos
    Apocalipsis As Byte
    Descarga As Byte
    EleFuego As Byte
    EleAgua As Byte
    EleTierra As Byte
End Type

Public ConstantesHechizos As tConstantesHechizos

Public Type tConstantesCombate
    ProbAcuchillar As Byte
    DañoAcuchillar As Single
    AssassinNpcStabChance As Byte
End Type

Public ConstantesCombate As tConstantesCombate

Public Type tConstantesTrabajo
    EsfuerzoTalarGeneral As Byte
    EsfuerzoTalarLeñador As Byte
    EsfuerzoPescarGeneral As Byte
    EsfuerzoPescarPescador As Byte
    EsfuerzoExcavarGeneral As Byte
    EsfuerzoExcavarMinero As Byte
    PorcentajeMaterialesUpgrade As Single
End Type

Public ConstantesTrabajo As tConstantesTrabajo

Public Type tConstantesNPCs
    EleFuego As Integer
    EleTierra As Integer
    EleAgua As Integer
End Type

Public ConstantesNPCs As tConstantesNPCs

Public Type tConstantesReputacion
    Asalto As Integer
    Asesino As Integer
    AsesinoGuardiaBueno As Integer
    AsesinoNPCMalo As Integer
    AsesinoCiuda As Integer
    AtacoNPCMalo As Integer
    Cazador As Integer
    Noble As Integer
    Ladron As Integer
    RestarLadron As Integer
    Proleta As Integer
End Type

Public ConstantesReputacion As tConstantesReputacion

Public Type tConstantesSonidos
    Swing As Integer
    Talar As Integer
    Pescar As Integer
    Minero As Integer
    Warp As Integer
    Puerta As Integer
    Nivel As Integer
    UserMuere As Integer
    Impacto As Integer
    Impacto2 As Integer
    Leñador As Integer
    Fogata As Integer
    Ave As Integer
    Ave2 As Integer
    Ave3 As Integer
    Grillo As Integer
    Grillo2 As Integer
    SacarArma As Integer
    Escudo As Integer
    MartilloHerrero As Integer
    TrabajoCarpintero As Integer
    Tomar As Integer
End Type

Public ConstantesSonidos As tConstantesSonidos

Public Type tConstantesBosses
    BossDMCastPutrefaccion As Byte
    BossDMCastAparicion As Byte
    BossDMSpellPutrefaccion As Integer
    BossDMSpellAparicion As Integer
    BossDVDistance As Byte
    BossDVChangeTarget As Byte
    BossDVCastDescarga As Byte
    BossDVCastTormenta As Byte
    BossDVCastPetrificar As Byte
    BossDVSpellDescarga As Integer
    BossDVSpellTormenta As Integer
    BossDVSpellPetrificar As Integer
    BossDINumDebuff As Byte
    BossDISpellDebuff() As Integer
    BossDISpellBola As Integer
    BossDACastTorrente As Byte
    BossDACastTentaculo As Byte
    BossDACastAtraer As Byte
    BossDACastAplastar As Byte
    BossDAAplastarArea As Byte
    BossDASpellTorrente As Integer
    BossDASpellTentaculo As Integer
    BossDASpellAtraer As Integer
End Type

Public ConstantesBosses As tConstantesBosses

Public Enum ClientPresentEffects
    BossAppears = 0
    ENUMSIZE
End Enum


' Configuration

Public Type ExternalToolConfigurationPreperties
    Enabled As Boolean
    ListenPort As Long
    ExePath As String
End Type

Public Type ExternalToolsConfiguration
    StateServer As ExternalToolConfigurationPreperties
    ProxyServer As ExternalToolConfigurationPreperties
End Type

Public Type AccountSessionConfigType
    Lifetime As Long
    MaxQuantity As Integer
    TokenSize As Byte
End Type

Public Type ResourcesPathsConfigType
    Dats As String
    Maps As String
    Logs As String
    WorldBackup As String
End Type

Public Type ServerConfigurationType
    ExternalTools As ExternalToolsConfiguration
    Session As AccountSessionConfigType
    ResourcesPaths As ResourcesPathsConfigType
End Type

Public ServerConfiguration As ServerConfigurationType

Public Enum eTypeTarget
    isUser = 1
    isNpc
End Enum

Public Type eTypeClassStartingItem
    ItemNumber As Integer
    Quantity As Integer
    Equipped As Byte
End Type

Public Type eTypeClassConfiguration
    Name As String
    Enabled As Boolean
    
    StartingItemsQty As Integer
    StartingItems() As eTypeClassStartingItem
    
    StartingSpellsQty As Integer
    StartingSpells() As Integer
    
    ClassMods As ModClase 'We should move the old class mods here
    
    RaceMods() As tModClassRace
        
    MasteryGroupsQty As Integer
    MasteryGroups() As tMasteryBoostGroupConfig
End Type

Public Enum eSplashDamageType
    None = 0
    Swing
    Lance
    Pike
End Enum

Public Classes() As eTypeClassConfiguration

Public MasteriesQty As Integer
Public Masteries() As tMasteryBoost
Public Type PermissionType
    IdPermission As Long
    Key As String
    PermissionName As String
    IsEnabled As Boolean
End Type

Public PermissionConfig() As PermissionType

Public Type GuildRoleType
    IdRole As Long
    RoleName As String
    PermissionCount As Integer
    RolePermission() As PermissionType
    IsDeleteable As Boolean
    IsDirty As Boolean
End Type

Public Type GuildConfigurationType
    MemberQty As Integer
    BankSlotQty As Integer
    MaxGold As Long
    
    MaxGuilds As Integer
    RolsQty As Integer
    
    CreationEnabled As Boolean
    CreationLeaderRequiredLevel As Byte
    CreationRigthHandRequiredLevel As Byte
    CreationRequiredGold As Long
End Type

Public GuildConfiguration As GuildConfigurationType

Public Type GuildBankType
    Box As Integer
    Slot As Integer
    IdObject As Long
    Amount As Integer
End Type

Public Type GuildMemberType
    IdUser As Long
    NameUser As String
    JoinDate As Date
    IdRole As Long
    RoleAssignedBy As Long
    ContributionEarner As Long
    IsDirty As Boolean
End Type

Public Type GuildQuestCompletedType
    IdContribution As Long
    IdQuest As Long
    CompletedDate As Date
    MembersContributed As Long
    ContributionGained As Long
End Type

Public Type GuildUpgradeType
    IdUpgrade As Integer
    UpgradeLevel As Integer
    UpgradeDate As Date
    UpgradeBy As Long
    IsEnabled As Boolean
End Type

Public Type GuildMembersOnline
    IdUser As Long
    MemberUserIndex As Integer
    IdRole As Long
End Type

Public Enum eGuildAlignment
    IsNeutral = 1
    IsReal
    IsEvil
End Enum

Public Type GuildType
    'guild info
    IdGuild As Long
    Name As String
    Description As String
    Alignment As Integer
    CreationTime As Date
    Status As Integer
    IdLeader As Long
    IdRightHand As Long
    MemberCount As Integer
    ContributionEarned As Long
    ContributionAvailable As Long
    ' guild quest
    QuestCompleted() As GuildQuestCompletedType
    IdCurrentQuest As Integer
    QuestStartedDate As Date
    BankGold As Long
    IdDefaultRole As Long
    
    IsDirty As Boolean ' this field is used for save

    Bank() As GuildBankType
    Members() As GuildMemberType
    Roles() As GuildRoleType
    Upgrades() As GuildUpgradeType
    
    OnlineMembers() As GuildMembersOnline
End Type

Public GuildList() As GuildType

Public Const ID_ROLE_LEADER As Integer = 1
Public Const ID_ROLE_RIGHTHAND As Integer = 2

Public Enum EGuildPermission
    EDIT_GUILD_DESC = 1
    RIGHT_HAND_ASSIGN
    ROLE_ASSIGN
    ROLE_CREATE_DELETE
    ROLE_MODIFY
    BANK_DEPOSIT_ITEM
    BANK_WITHDRAW_ITEM
    BANK_DEPOSIT_GOLD
    BANK_WITHDRAW_GOLD
    MEMBER_ACCEPT
    MEMBER_KICK
End Enum

Public Enum eChangeMember
    OnlineChange = 1
    RoleChange
    GoldGBChange
End Enum

Public Enum eWorkerStoreAction
    WorkerStoreGetRecipes
    WorkerStoreCreate
    WorkerStoreClose
    WorkerStoreCraftItem
End Enum


'''' QPT

Public Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
            
Public Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long


Public Function CalculateExecutionTime(ByVal started As Currency, ByVal ended As Currency, ByVal frequency As Currency) As Long
    CalculateExecutionTime = (ended - started) * 1000 / frequency
End Function


'''' END QPT




