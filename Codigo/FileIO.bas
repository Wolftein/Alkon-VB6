Attribute VB_Name = "ES"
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

Public Sub CargarSpawnList()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  
    Dim Path As String
    Path = ServerConfiguration.ResourcesPaths.Dats
    Dim N As Integer, LoopC As Integer
    N = Val(GetVar(Path & "Invokar.dat", "INIT", "NumNPCs"))
    ReDim Declaraciones.SpawnList(N) As tCriaturasEntrenador
    For LoopC = 1 To N
        Declaraciones.SpawnList(LoopC).NpcIndex = Val(GetVar(Path & "Invokar.dat", "LIST", "NI" & LoopC))
        Declaraciones.SpawnList(LoopC).NpcName = GetVar(Path & "Invokar.dat", "LIST", "NN" & LoopC)
    Next LoopC
    
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarSpawnList de FileIO.bas")
End Sub

Function EsAdmin(ByRef Name As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 27/03/2011
'27/03/2011 - ZaMa: Utilizo la clase para saber los datos.
'***************************************************
On Error GoTo Errhandler
  
    EsAdmin = (Val(Administradores.GetValue("Admin", Name)) = 1)
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsAdmin de FileIO.bas")
End Function

Function EsDios(ByRef Name As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 27/03/2011
'27/03/2011 - ZaMa: Utilizo la clase para saber los datos.
'***************************************************
On Error GoTo Errhandler
  
    EsDios = (Val(Administradores.GetValue("Dios", Name)) = 1)
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsDios de FileIO.bas")
End Function

Function EsSemiDios(ByRef Name As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 27/03/2011
'27/03/2011 - ZaMa: Utilizo la clase para saber los datos.
'***************************************************
On Error GoTo Errhandler
  
    EsSemiDios = (Val(Administradores.GetValue("SemiDios", Name)) = 1)
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsSemiDios de FileIO.bas")
End Function

Function EsGmEspecial(ByRef Name As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 27/03/2011
'27/03/2011 - ZaMa: Utilizo la clase para saber los datos.
'***************************************************
On Error GoTo Errhandler
  
    EsGmEspecial = (Val(Administradores.GetValue("Especial", Name)) = 1)
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsGmEspecial de FileIO.bas")
End Function

Function EsConsejero(ByRef Name As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 27/03/2011
'27/03/2011 - ZaMa: Utilizo la clase para saber los datos.
'***************************************************
On Error GoTo Errhandler
  
    EsConsejero = (Val(Administradores.GetValue("Consejero", Name)) = 1)
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsConsejero de FileIO.bas")
End Function

Function EsRolesMaster(ByRef Name As String) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: 27/03/2011
'27/03/2011 - ZaMa: Utilizo la clase para saber los datos.
'***************************************************
On Error GoTo Errhandler
  
    EsRolesMaster = (Val(Administradores.GetValue("RM", Name)) = 1)
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsRolesMaster de FileIO.bas")
End Function

Public Function EsGmChar(ByRef Name As String) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 27/03/2011
'Returns true if char is administrative user.
'***************************************************
On Error GoTo Errhandler
  
    
    Dim EsGm As Boolean
    
    ' Admin?
    EsGm = EsAdmin(Name)
    ' Dios?
    If Not EsGm Then EsGm = EsDios(Name)
    ' Semidios?
    If Not EsGm Then EsGm = EsSemiDios(Name)
    ' Consejero?
    If Not EsGm Then EsGm = EsConsejero(Name)

    EsGmChar = EsGm

  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsGmChar de FileIO.bas")
End Function


Public Sub loadAdministrativeUsers()
'Admines     => Admin
'Dioses      => Dios
'SemiDioses  => SemiDios
'Especiales  => Especial
'Consejeros  => Consejero
'RoleMasters => RM
On Error GoTo Errhandler
  

    'Si esta mierda tuviese array asociativos el código sería tan lindo.
    Dim buf As Integer
    Dim I As Long
    Dim Name As String
       
    ' Public container
    Set Administradores = New clsIniManager
    
    ' Server ini info file
    Dim ServerIni As clsIniManager
    Set ServerIni = New clsIniManager
    
    Call ServerIni.Initialize(IniPath & "Server.ini")
    
       
    ' Admines
    buf = Val(ServerIni.GetValue("INIT", "Admines"))
    
    For I = 1 To buf
        Name = UCase$(ServerIni.GetValue("Admines", "Admin" & I))
        
        If Left$(Name, 1) = "*" Or Left$(Name, 1) = "+" Then Name = Right$(Name, Len(Name) - 1)
        
        ' Add key
        Call Administradores.ChangeValue("Admin", Name, "1")

    Next I
    
    ' Dioses
    buf = Val(ServerIni.GetValue("INIT", "Dioses"))
    
    For I = 1 To buf
        Name = UCase$(ServerIni.GetValue("Dioses", "Dios" & I))
        
        If Left$(Name, 1) = "*" Or Left$(Name, 1) = "+" Then Name = Right$(Name, Len(Name) - 1)
        
        ' Add key
        Call Administradores.ChangeValue("Dios", Name, "1")
        
    Next I
    
    ' Especiales
    buf = Val(ServerIni.GetValue("INIT", "Especiales"))
    
    For I = 1 To buf
        Name = UCase$(ServerIni.GetValue("Especiales", "Especial" & I))
        
        If Left$(Name, 1) = "*" Or Left$(Name, 1) = "+" Then Name = Right$(Name, Len(Name) - 1)
        
        ' Add key
        Call Administradores.ChangeValue("Especial", Name, "1")
        
    Next I
    
    ' SemiDioses
    buf = Val(ServerIni.GetValue("INIT", "SemiDioses"))
    
    For I = 1 To buf
        Name = UCase$(ServerIni.GetValue("SemiDioses", "SemiDios" & I))
        
        If Left$(Name, 1) = "*" Or Left$(Name, 1) = "+" Then Name = Right$(Name, Len(Name) - 1)
        
        ' Add key
        Call Administradores.ChangeValue("SemiDios", Name, "1")
        
    Next I
    
    ' Consejeros
    buf = Val(ServerIni.GetValue("INIT", "Consejeros"))
        
    For I = 1 To buf
        Name = UCase$(ServerIni.GetValue("Consejeros", "Consejero" & I))
        
        If Left$(Name, 1) = "*" Or Left$(Name, 1) = "+" Then Name = Right$(Name, Len(Name) - 1)
        
        ' Add key
        Call Administradores.ChangeValue("Consejero", Name, "1")
        
    Next I
    
    ' RolesMasters
    buf = Val(ServerIni.GetValue("INIT", "RolesMasters"))
        
    For I = 1 To buf
        Name = UCase$(ServerIni.GetValue("RolesMasters", "RM" & I))
        
        If Left$(Name, 1) = "*" Or Left$(Name, 1) = "+" Then Name = Right$(Name, Len(Name) - 1)
        
        ' Add key
        Call Administradores.ChangeValue("RM", Name, "1")
    Next I
    
    Set ServerIni = Nothing
    
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub loadAdministrativeUsers de FileIO.bas")
End Sub

Public Function GetCharPrivs(ByRef UserName As String) As PlayerType
'****************************************************
'Author: ZaMa
'Last Modification: 18/11/2010
'Reads the user's charfile and retrieves its privs.
'***************************************************
On Error GoTo Errhandler
  

    Dim Privs As PlayerType

    If EsAdmin(UserName) Then
        Privs = PlayerType.Admin
        
    ElseIf EsDios(UserName) Then
        Privs = PlayerType.Dios

    ElseIf EsSemiDios(UserName) Then
        Privs = PlayerType.SemiDios
        
    ElseIf EsConsejero(UserName) Then
        Privs = PlayerType.Consejero
    
    Else
        Privs = PlayerType.User
    End If

    GetCharPrivs = Privs

  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetCharPrivs de FileIO.bas")
End Function

Public Function TxtDimension(ByVal Name As String) As Long
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    Dim N As Integer, cad As String, Tam As Long
    N = FreeFile(1)
    Open Name For Input As #N
    Tam = 0
    Do While Not EOF(N)
        Tam = Tam + 1
        Line Input #N, cad
    Loop
    Close N
    TxtDimension = Tam
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function TxtDimension de FileIO.bas")
End Function

Public Sub CargarForbidenWords()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    ReDim ForbidenNames(1 To TxtDimension(DatPath & "NombresInvalidos.txt"))
    Dim N As Integer, I As Integer
    N = FreeFile(1)
    Open DatPath & "NombresInvalidos.txt" For Input As #N
    
    For I = 1 To UBound(ForbidenNames)
        Line Input #N, ForbidenNames(I)
    Next I
    
    Close N

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarForbidenWords de FileIO.bas")
End Sub

Public Sub CargarHechizos()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

'###################################################
'#               ATENCION PELIGRO                  #
'###################################################
'
'  ¡¡¡¡ NO USAR GetVar PARA LEER Hechizos.dat !!!!
'
'El que ose desafiar esta LEY, se las tendrá que ver
'con migo. Para leer Hechizos.dat se deberá usar
'la nueva clase clsLeerInis.
'
'Alejo
'
'###################################################

On Error GoTo Errhandler

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando Hechizos."
    
    Dim Hechizo As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    
    Call Leer.Initialize(DatPath & "Hechizos.dat")
    
    'obtiene el numero de hechizos
    NumeroHechizos = Val(Leer.GetValue("INIT", "NumeroHechizos"))
    
    ReDim Hechizos(1 To NumeroHechizos) As tHechizo
    
    frmCargando.cargar.min = 0
    frmCargando.cargar.Max = NumeroHechizos
    frmCargando.cargar.value = 0
    
    'Llena la lista
    For Hechizo = 1 To NumeroHechizos
        With Hechizos(Hechizo)
            .Nombre = Leer.GetValue("Hechizo" & Hechizo, "Nombre")
            .desc = Leer.GetValue("Hechizo" & Hechizo, "Desc")
            .PalabrasMagicas = Leer.GetValue("Hechizo" & Hechizo, "PalabrasMagicas")
            
            .HechizeroMsg = Leer.GetValue("Hechizo" & Hechizo, "HechizeroMsg")
            .TargetMsg = Leer.GetValue("Hechizo" & Hechizo, "TargetMsg")
            .PropioMsg = Leer.GetValue("Hechizo" & Hechizo, "PropioMsg")
            
            .Tipo = Val(Leer.GetValue("Hechizo" & Hechizo, "Tipo"))
            .WAV = Val(Leer.GetValue("Hechizo" & Hechizo, "WAV"))
            .FXgrh = Val(Leer.GetValue("Hechizo" & Hechizo, "Fxgrh"))
            
            .Loops = Val(Leer.GetValue("Hechizo" & Hechizo, "Loops"))
            
        '    .Resis = val(Leer.GetValue("Hechizo" & Hechizo, "Resis"))
            
            .SubeHP = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeHP"))
            .MinHp = Val(Leer.GetValue("Hechizo" & Hechizo, "MinHP"))
            .MaxHp = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxHP"))
            
            .SubeMana = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeMana"))
            .MinMana = Val(Leer.GetValue("Hechizo" & Hechizo, "MinMana"))
            .MaxMana = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxMana"))
            
            .SubeSta = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeSta"))
            .MinSta = Val(Leer.GetValue("Hechizo" & Hechizo, "MinSta"))
            .MaxSta = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxSta"))
            
            .SubeHam = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeHam"))
            .MinHam = Val(Leer.GetValue("Hechizo" & Hechizo, "MinHam"))
            .MaxHam = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxHam"))
            
            .SubeSed = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeSed"))
            .MinSed = Val(Leer.GetValue("Hechizo" & Hechizo, "MinSed"))
            .MaxSed = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxSed"))
            
            .SubeAgilidad = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeAG"))
            .MinAgilidad = Val(Leer.GetValue("Hechizo" & Hechizo, "MinAG"))
            .MaxAgilidad = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxAG"))
            
            .SubeFuerza = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeFU"))
            .MinFuerza = Val(Leer.GetValue("Hechizo" & Hechizo, "MinFU"))
            .MaxFuerza = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxFU"))
            
            .SubeCarisma = Val(Leer.GetValue("Hechizo" & Hechizo, "SubeCA"))
            .MinCarisma = Val(Leer.GetValue("Hechizo" & Hechizo, "MinCA"))
            .MaxCarisma = Val(Leer.GetValue("Hechizo" & Hechizo, "MaxCA"))
            
            
            .Invisibilidad = Val(Leer.GetValue("Hechizo" & Hechizo, "Invisibilidad"))
            .Paraliza = Val(Leer.GetValue("Hechizo" & Hechizo, "Paraliza"))
            .Inmoviliza = Val(Leer.GetValue("Hechizo" & Hechizo, "Inmoviliza"))
            .RemoverParalisis = Val(Leer.GetValue("Hechizo" & Hechizo, "RemoverParalisis"))
            .RemoverEstupidez = Val(Leer.GetValue("Hechizo" & Hechizo, "RemoverEstupidez"))
            .RemueveInvisibilidadParcial = Val(Leer.GetValue("Hechizo" & Hechizo, "RemueveInvisibilidadParcial"))
            
            .Putrefaccion = Val(Leer.GetValue("Hechizo" & Hechizo, "Putrefaccion"))
            .Teletransportacion = Val(Leer.GetValue("Hechizo" & Hechizo, "Teletransportacion"))
            .Salta = Val(Leer.GetValue("Hechizo" & Hechizo, "Salta"))
            .DistanciaSalto = Val(Leer.GetValue("Hechizo" & Hechizo, "DistanciaSalto"))
            .Petrificar = Val(Leer.GetValue("Hechizo" & Hechizo, "Petrificar"))
            .Area = Val(Leer.GetValue("Hechizo" & Hechizo, "Area"))
            .Atraer = Val(Leer.GetValue("Hechizo" & Hechizo, "Atraer"))
            .ByPassPassive = Val(Leer.GetValue("Hechizo" & Hechizo, "ByPassPassive"))
            
            .CuraVeneno = Val(Leer.GetValue("Hechizo" & Hechizo, "CuraVeneno"))
            .Envenena = Val(Leer.GetValue("Hechizo" & Hechizo, "Envenena"))
            .Maldicion = Val(Leer.GetValue("Hechizo" & Hechizo, "Maldicion"))
            .RemoverMaldicion = Val(Leer.GetValue("Hechizo" & Hechizo, "RemoverMaldicion"))
            .Bendicion = Val(Leer.GetValue("Hechizo" & Hechizo, "Bendicion"))
            .Revivir = Val(Leer.GetValue("Hechizo" & Hechizo, "Revivir"))
            
            .Ceguera = Val(Leer.GetValue("Hechizo" & Hechizo, "Ceguera"))
            .Estupidez = Val(Leer.GetValue("Hechizo" & Hechizo, "Estupidez"))
            
            .Warp = Val(Leer.GetValue("Hechizo" & Hechizo, "Warp"))
            
            .Invoca = Val(Leer.GetValue("Hechizo" & Hechizo, "Invoca"))
            .NumNpc = Val(Leer.GetValue("Hechizo" & Hechizo, "NumNpc"))
            .cant = Val(Leer.GetValue("Hechizo" & Hechizo, "Cant"))
            .Mimetiza = Val(Leer.GetValue("hechizo" & Hechizo, "Mimetiza"))
            
        '    .Materializa = val(Leer.GetValue("Hechizo" & Hechizo, "Materializa"))
        '    .ItemIndex = val(Leer.GetValue("Hechizo" & Hechizo, "ItemIndex"))
            
            .MinSkill = Val(Leer.GetValue("Hechizo" & Hechizo, "MinSkill"))
            .ManaRequerido = Val(Leer.GetValue("Hechizo" & Hechizo, "ManaRequerido"))
            .RequireFullMana = Val(Leer.GetValue("Hechizo" & Hechizo, "RequiereManaCompleta"))
            
            'Barrin 30/9/03
            .StaRequerido = Val(Leer.GetValue("Hechizo" & Hechizo, "StaRequerido"))
            
            .Target = Val(Leer.GetValue("Hechizo" & Hechizo, "Target"))
            frmCargando.cargar.value = frmCargando.cargar.value + 1
            
            .MagicCastPowerRequired = Val(Leer.GetValue("Hechizo" & Hechizo, "MagicCastPowerRequired"))
            
            .MinLevel = CByte(Val(Leer.GetValue("Hechizo" & Hechizo, "MinLevel")))
            
            
            .DamageOverTime.IsDot = CBool(Val(Leer.GetValue("Hechizo" & Hechizo, "IsDamageOverTime")))
            .DamageOverTime.TickCount = CInt(Val(Leer.GetValue("Hechizo" & Hechizo, "DotTickCount")))
            .DamageOverTime.TickInterval = CLng(Val(Leer.GetValue("Hechizo" & Hechizo, "DotTickInterval")))
            .DamageOverTime.WaitForFirstTick = CBool(Val(Leer.GetValue("Hechizo" & Hechizo, "DotWaitForFirstTick")))
            
            .IgnoreMagicDefensePerc = CByte(Val(Leer.GetValue("Hechizo" & Hechizo, "IgnoreMagicDefensePerc")))
            
            .LifeLeechPerc = CByte(Val(Leer.GetValue("Hechizo" & Hechizo, "LifeLeechPerc")))
        End With
    Next Hechizo
    
    Set Leer = Nothing
    
    Exit Sub

Errhandler:
    MsgBox "Error cargando hechizos.dat " & Err.Number & ": " & Err.Description
 
End Sub

Sub LoadMotd()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    Dim I As Integer
    
    MaxLines = Val(GetVar(ServerConfiguration.ResourcesPaths.Dats & "Motd.ini", "INIT", "NumLines"))
    
    ReDim MOTD(1 To MaxLines)
    For I = 1 To MaxLines
        MOTD(I).texto = GetVar(ServerConfiguration.ResourcesPaths.Dats & "Motd.ini", "Motd", "Line" & I)
        MOTD(I).Formato = vbNullString
    Next I

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadMotd de FileIO.bas")
End Sub

Public Sub DoBackUp()

    '***************************************************
    'Author: Unknown
    'Last Modification: -
    '
    '***************************************************
    On Error GoTo Errhandler

    haciendoBK = True
    
    Call SendData(SendTarget.ToAll, 0, PrepareMessagePauseToggle())
    
    Call LimpiarMundo
    Call WorldSave
    'Call modGuilds.CheckGuildsElections
    
    Call SendData(SendTarget.ToAll, 0, PrepareMessagePauseToggle(), IsUrgent:=True)
    
    haciendoBK = False
    
    'Log
    On Error Resume Next

    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open ServerConfiguration.ResourcesPaths.Logs & "BackUps.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time
    Close #nfile
  
    Exit Sub
  
Errhandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DoBackUp de FileIO.bas")
End Sub

Public Sub GrabarMapa(ByVal Map As Long, ByRef MAPFILE As String)
'***************************************************
'Author: Unknown
'Last Modification: 12/01/2011
'10/08/2010 - Pato: Implemento el clsByteBuffer para el grabado de mapas
'28/10/2010:ZaMa - Ahora no se hace backup de los pretorianos.
'***************************************************
On Error GoTo Errhandler
  

On Error Resume Next
    Dim FreeFileMap As Long
    Dim I As Long
    Dim Y As Long
    Dim X As Long
    Dim ByFlags As Byte
    Dim LoopC As Long
    Dim MapWriter As Network.Writer
    Dim InfWriter As Network.Writer
    Dim IniManager As clsIniManager
    Dim NpcInvalido As Boolean
    
    Set MapWriter = New Network.Writer
    Set InfWriter = New Network.Writer
    Set IniManager = New clsIniManager
    
    If FileExist(MAPFILE & ".map", vbNormal) Then
        Kill MAPFILE & ".map"
    End If
    
    If FileExist(MAPFILE & ".inf", vbNormal) Then
        Kill MAPFILE & ".inf"
    End If

    Dim Bytes() As Byte

    'map Header
    Call MapWriter.WriteInt16(MapInfo(Map).MapVersion)
    Call MapWriter.Write(StrConv(MiCabecera.desc, vbFromUnicode), Len(MiCabecera.desc))
    Call MapWriter.WriteInt32(MiCabecera.crc)
    Call MapWriter.WriteInt32(MiCabecera.MagicWord)
    Call MapWriter.WriteReal64(0#)
    
    'inf Header
    Call InfWriter.WriteReal64(0#)
    Call InfWriter.WriteInt16(0)
    
    'Write .map file
    For Y = YMinMapSize To YMaxMapSize
        For X = XMinMapSize To XMaxMapSize
            With MapData(Map, X, Y)
                ByFlags = 0
                
                If .Blocked Then ByFlags = ByFlags Or 1
                If .Graphic(2) Then ByFlags = ByFlags Or 2
                If .Graphic(3) Then ByFlags = ByFlags Or 4
                If .Graphic(4) Then ByFlags = ByFlags Or 8
                If .Trigger Then ByFlags = ByFlags Or 16
                
                Call MapWriter.WriteInt8(ByFlags)
                
                Call MapWriter.WriteInt16(.Graphic(1))
                
                For LoopC = 2 To 4
                    If .Graphic(LoopC) Then _
                        Call MapWriter.WriteInt16(.Graphic(LoopC))
                Next LoopC
                
                If .Trigger Then _
                    Call MapWriter.WriteInt16(CInt(.Trigger))
                
                '.inf file
                ByFlags = 0
                
                If .ObjInfo.ObjIndex > 0 Then
                   If ObjData(.ObjInfo.ObjIndex).OBJType = eOBJType.otFogata Then
                        .ObjInfo.ObjIndex = 0
                        .ObjInfo.Amount = 0
                    End If
                End If
    
                If .TileExit.Map Then ByFlags = ByFlags Or 1
                
                ' No hacer backup de los NPCs inválidos (Pretorianos, Mascotas e Invocados)
                If .NpcIndex Then
                    NpcInvalido = (Npclist(.NpcIndex).NPCtype = eNPCType.Pretoriano) Or (Npclist(.NpcIndex).MaestroUser > 0)
                    
                    If Not NpcInvalido Then ByFlags = ByFlags Or 2
                End If
                
                If .ObjInfo.ObjIndex Then ByFlags = ByFlags Or 4
                
                Call InfWriter.WriteInt8(ByFlags)
                
                If .TileExit.Map Then
                    Call InfWriter.WriteInt16(.TileExit.Map)
                    Call InfWriter.WriteInt16(.TileExit.X)
                    Call InfWriter.WriteInt16(.TileExit.Y)
                End If
                
                If .NpcIndex And Not NpcInvalido Then _
                    Call InfWriter.WriteInt16(Npclist(.NpcIndex).Numero)
                
                If .ObjInfo.ObjIndex Then
                    Call InfWriter.WriteInt16(.ObjInfo.ObjIndex)
                    Call InfWriter.WriteInt16(.ObjInfo.Amount)
                End If
                
                NpcInvalido = False
            End With
        Next X
    Next Y
      
    'Open .map file
    FreeFileMap = FreeFile
     
    Open MAPFILE & ".Map" For Binary As FreeFileMap
        Call MapWriter.GetData(Bytes)
        Put FreeFileMap, , Bytes
    Close FreeFileMap
        
    Open MAPFILE & ".inf" For Binary As FreeFileMap
        Call InfWriter.GetData(Bytes)
        Put FreeFileMap, , Bytes
    Close FreeFileMap
    
    Set MapWriter = Nothing
    Set InfWriter = Nothing
 
    With MapInfo(Map)
        'write .dat file
        Call IniManager.ChangeValue("Mapa" & Map, "Name", .Name)
        
        Call IniManager.ChangeValue("Mapa" & Map, "NumMusic", .NumMusic)
        
        For I = 1 To .NumMusic
            Call IniManager.ChangeValue("Mapa" & Map, "MusicNum" & I, .Music(I))
        Next I
        
        Call IniManager.ChangeValue("Mapa" & Map, "MagiaSinefecto", .MagiaSinEfecto)
        Call IniManager.ChangeValue("Mapa" & Map, "InviSinEfecto", .InviSinEfecto)
        Call IniManager.ChangeValue("Mapa" & Map, "ResuSinEfecto", .ResuSinEfecto)
        Call IniManager.ChangeValue("Mapa" & Map, "StartPos", .StartPos.Map & "-" & .StartPos.X & "-" & .StartPos.Y)
        Call IniManager.ChangeValue("Mapa" & Map, "OnDeathGoTo", .OnDeathGoTo.Map & "-" & .OnDeathGoTo.X & "-" & .OnDeathGoTo.Y)
        Call IniManager.ChangeValue("Mapa" & Map, "MismoBando", .MismoBando)
    
        Call IniManager.ChangeValue("Mapa" & Map, "Terreno", TerrainZoneByteToString(.Terreno))
        Call IniManager.ChangeValue("Mapa" & Map, "Zona", TerrainZoneByteToString(.Zona))
        Call IniManager.ChangeValue("Mapa" & Map, "Restringir", RestrictByteToString(.Restringir))
        Call IniManager.ChangeValue("Mapa" & Map, "BackUp", .BackUp)
    
        If .Pk Then
            Call IniManager.ChangeValue("Mapa" & Map, "Pk", "1")
        Else
            Call IniManager.ChangeValue("Mapa" & Map, "Pk", "0")
        End If
        
        Call IniManager.ChangeValue("Mapa" & Map, "OcultarSinEfecto", .OcultarSinEfecto)
        Call IniManager.ChangeValue("Mapa" & Map, "InvocarSinEfecto", .InvocarSinEfecto)
        Call IniManager.ChangeValue("Mapa" & Map, "InmovilizarSinEfecto", .InmovilizarSinEfecto)
        Call IniManager.ChangeValue("Mapa" & Map, "NoEncriptarMP", .NoEncriptarMP)
        Call IniManager.ChangeValue("Mapa" & Map, "RoboNpcsPermitido", .RoboNpcsPermitido)
        Call IniManager.ChangeValue("Mapa" & Map, "MapaTierra", .MapaTierra)
        
        Call IniManager.DumpFile(MAPFILE & ".dat")
    End With
    
    Set IniManager = Nothing
    
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GrabarMapa de FileIO.bas")
End Sub

'Sub LoadArmasHerreria()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
'On Error GoTo ErrHandler
  

'    Dim N As Integer, lc As Integer
    
'    N = Val(GetVar(DatPath & "ArmasHerrero.dat", "INIT", "NumArmas"))
    
'    ReDim Preserve ArmasHerrero(1 To N) As Integer
    
'    For lc = 1 To N
'        ArmasHerrero(lc) = Val(GetVar(DatPath & "ArmasHerrero.dat", "Arma" & lc, "Index"))
'    Next lc

  
'  Exit Sub
  
'ErrHandler:
'  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadArmasHerreria de FileIO.bas")
'End Sub

'Sub LoadArmadurasHerreria()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
'On Error GoTo ErrHandler
  

'    Dim N As Integer, lc As Integer
    
'    N = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "INIT", "NumArmaduras"))
    
'    ReDim Preserve ArmadurasHerrero(1 To N) As Integer
    
'    For lc = 1 To N
'        ArmadurasHerrero(lc) = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "Armadura" & lc, "Index"))
'    Next lc

  
'  Exit Sub
  
'ErrHandler:
'  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadArmadurasHerreria de FileIO.bas")
'End Sub

Sub LoadBalance()
'***************************************************
'Author: Unknown
'Last Modification: 15/04/2010
'15/04/2010: ZaMa - Agrego recompensas faccionarias.
'22/07/2016: Anagrama - Agregadas constantes generales.
'***************************************************
On Error GoTo Errhandler
  

    Dim I As Long
    
    'Valores Generales
    With ConstantesBalance
        .LimiteNewbie = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "LimiteNewbie"))
        .MaxRep = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxRep"))
        .MaxOro = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxOro"))
        .MaxExp = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxExp"))
        .MaxUsersMatados = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxUsersMatados"))
        .MaxAtributos = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxAtributos"))
        .MinAtributos = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MinAtributos"))
        .MaxLvl = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxLvl"))
        .MaxHp = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxHP"))
        .MaxSta = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxSta"))
        .MaxMan = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MaxMan"))
        
        .EluSkillInicial = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "EluSkillInicial"))
        .ExpAciertoSkill = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "ExpAciertoSkill"))
        .ExpFalloSkill = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "ExpFalloSkill"))
        .ModDefSegJerarquia = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "ModDefSegJerarquia"))
        .MinCrearPartyLevel = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "MinCrearPartyLevel"))
        .IntMoveAttack = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "IntMoveAttack"))
        
        .ModExpMultiplier = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "ModExpMultiplier"))
        .ModGoldMultiplier = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "ModGoldMultiplier"))
        .ModTrainingExpMultiplier = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "ModTrainingExpMultiplier"))
        
        ' Set the default values.
        If .ModExpMultiplier <= 0 Then .ModExpMultiplier = 1
        If .ModGoldMultiplier <= 0 Then .ModGoldMultiplier = 1
        If .ModTrainingExpMultiplier <= 0 Then .ModTrainingExpMultiplier = 1
        
        .MaxActiveTrapQty = Val(GetVar(DatPath & "Balance.dat", "GENERAL", "CantMaxTrapActivated"))
    End With
    
    'Modificadores de Raza
    For I = 1 To NUMRAZAS
        With ModRaza(I)
            .Fuerza = Val(GetVar(DatPath & "Balance.dat", "MODRAZA", ListaRazas(I) + "Fuerza"))
            .Agilidad = Val(GetVar(DatPath & "Balance.dat", "MODRAZA", ListaRazas(I) + "Agilidad"))
            .Inteligencia = Val(GetVar(DatPath & "Balance.dat", "MODRAZA", ListaRazas(I) + "Inteligencia"))
            .Carisma = Val(GetVar(DatPath & "Balance.dat", "MODRAZA", ListaRazas(I) + "Carisma"))
            .Constitucion = Val(GetVar(DatPath & "Balance.dat", "MODRAZA", ListaRazas(I) + "Constitucion"))
        End With
    Next I
        
    'Distribución de Vida
    For I = 1 To 5
        DistribucionEnteraVida(I) = Val(GetVar(DatPath & "Balance.dat", "DISTRIBUCION", "E" + CStr(I)))
    Next I
    For I = 1 To 4
        DistribucionSemienteraVida(I) = Val(GetVar(DatPath & "Balance.dat", "DISTRIBUCION", "S" + CStr(I)))
    Next I
    

    
    'Extra
    PorcentajeRecuperoMana = Val(GetVar(DatPath & "Balance.dat", "EXTRA", "PorcentajeRecuperoMana"))

    'Party
    ExponenteNivelParty = Val(GetVar(DatPath & "Balance.dat", "PARTY", "ExponenteNivelParty"))
    
    ' Recompensas faccionarias
    For I = 1 To NUM_RANGOS_FACCION
        RecompensaFacciones(I - 1) = Val(GetVar(DatPath & "Balance.dat", "RECOMPENSAFACCION", "Rango" & I))
    Next I
    
    ' Experiencia p/Nivel
    For I = 1 To 50
        TablaExperiencia(I) = CLng(Val(GetVar(DatPath & "Balance.dat", "EXPERIENCIA", "Nivel" & I)))
    Next I
    

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadBalance de FileIO.bas")
End Sub

'Sub LoadObjCarpintero()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
'On Error GoTo ErrHandler
  

'    Dim N As Integer, lc As Integer
    
'    N = Val(GetVar(DatPath & "ObjCarpintero.dat", "INIT", "NumObjs"))
    
'    ReDim Preserve ObjCarpintero(1 To N) As Integer
    
'    For lc = 1 To N
'        ObjCarpintero(lc) = Val(GetVar(DatPath & "ObjCarpintero.dat", "Obj" & lc, "Index"))
'    Next lc

  
'  Exit Sub
  
'ErrHandler:
'  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadObjCarpintero de FileIO.bas")
'End Sub

Sub LoadResources()
On Error GoTo Errhandler

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando base de datos de recursos extraibles."
    
    '*****************************************************************
    'Carga la lista de objetos
    '*****************************************************************
    Dim Index As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    
    Dim NumResources As Integer
    
    Call Leer.Initialize(DatPath & "Resources.dat")
    
    NumResources = Val(Leer.GetValue("INIT", "NumResources"))
    
    frmCargando.cargar.min = 0
    frmCargando.cargar.Max = NumResources
    frmCargando.cargar.value = 0
    
    ReDim Preserve Resources(1 To NumResources) As tResource
    
    For Index = 1 To NumResources

        With Resources(Index)
            .ResourceNumber = Index
            .ObjIndex = Val(Leer.GetValue("Resource" & Index, "ObjIndex"))
            .ExtractionProbability = Val(Leer.GetValue("Resource" & Index, "ExtractionProbability"))
            .MinPerTickWorker = Val(Leer.GetValue("Resource" & Index, "MinPerTickWorker"))
            .MaxPerTickWorker = Val(Leer.GetValue("Resource" & Index, "MaxPerTickWorker"))
            .MinPerTickOther = Val(Leer.GetValue("Resource" & Index, "MinPerTickOther"))
            .MaxPerTickOther = Val(Leer.GetValue("Resource" & Index, "MaxPerTickOther"))
            .MaxAvailableQuantity = Val(Leer.GetValue("Resource" & Index, "MaxAvailableQuantity"))
            .MinToolPower = Val(Leer.GetValue("Resource" & Index, "MinToolPower"))
            
            If .MaxAvailableQuantity <= 0 Then .UnlimitedResource = True
        End With
        
        frmCargando.cargar.value = frmCargando.cargar.value + 1
    Next Index
    
    Set Leer = Nothing

    Exit Sub


Errhandler:
    MsgBox "error cargando recurso " & Index & ": " & Err.Number & ": " & Err.Description

End Sub
Sub LoadProfessions()
'***************************************************
On Error GoTo Errhandler

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando base de datos de las profesiones."
    
    '*****************************************************************
    'Carga la lista de objetos
    '*****************************************************************
    Dim Index As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    
    Dim NumProfessions As Integer
    
    Call Leer.Initialize(DatPath & "Professions.dat")
    
    NumProfessions = Val(Leer.GetValue("INIT", "NumProfessions"))
    
    frmCargando.cargar.min = 0
    frmCargando.cargar.Max = NumProfessions
    frmCargando.cargar.value = 0
    
    
    ReDim Preserve Professions(1 To NumProfessions) As tProfession
    
    For Index = 1 To NumProfessions

        With Professions(Index)
            .Name = Leer.GetValue("Profession" & Index, "Name")
            .Enabled = Val(Leer.GetValue("Profession" & Index, "Enabled"))
            .SkillNumber = Val(Leer.GetValue("Profession" & Index, "SkillNumber"))
            .SkillExpSuccess = Val(Leer.GetValue("Profession" & Index, "SkillExpSuccess"))
            .SkillExpFailure = Val(Leer.GetValue("Profession" & Index, "SkillExpFailure"))
            .RequiredStaminaWorker = Val(Leer.GetValue("Profession" & Index, "RequiredStaminaWorker"))
            .RequiredStaminaOther = Val(Leer.GetValue("Profession" & Index, "RequiredStaminaOther"))
            .MinRemovableResourcesPercent = Val(Leer.GetValue("Profession" & Index, "MinRemovableResourcesPercent"))
            .MaxRemovableResourcesPercent = Val(Leer.GetValue("Profession" & Index, "MaxRemovableResourcesPercent"))
            .EnabledInSafeZone = Val(Leer.GetValue("Profession" & Index, "EnabledInSafeZone"))
        End With
        
        frmCargando.cargar.value = frmCargando.cargar.value + 1
    Next Index
    
    
    Set Leer = Nothing

    Exit Sub


Errhandler:
    MsgBox "Error cargando profesion " & Index & ": " & Err.Number & ": " & Err.Description
End Sub

Sub LoadOBJData()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

'###################################################
'#               ATENCION PELIGRO                  #
'###################################################
'
'¡¡¡¡ NO USAR GetVar PARA LEER DESDE EL OBJ.DAT !!!!
'
'El que ose desafiar esta LEY, se las tendrá que ver
'con migo. Para leer desde el OBJ.DAT se deberá usar
'la nueva clase clsLeerInis.
'
'Alejo
'
'###################################################

'Call LogTarea("Sub LoadOBJData")

On Error GoTo Errhandler

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando base de datos de los objetos."
    
    '*****************************************************************
    'Carga la lista de objetos
    '*****************************************************************
    Dim I As Integer
    Dim N As Integer
    Dim S As String
    
    Dim prob As Long
    
    Dim Object As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    
    Dim Counter As Long
    
    Call Leer.Initialize(DatPath & "Obj.dat")
    
    'obtiene el numero de obj
    NumObjDatas = Val(Leer.GetValue("INIT", "NumObjs"))
    
    frmCargando.cargar.min = 0
    frmCargando.cargar.Max = NumObjDatas
    frmCargando.cargar.value = 0
    
    
    ReDim Preserve ObjData(1 To NumObjDatas) As ObjData
    
    
    'Llena la lista
    For Object = 1 To NumObjDatas

        With ObjData(Object)
            .Name = Leer.GetValue("OBJ" & Object, "Name")
            
            'Pablo (ToxicWaste) Log de Objetos.
            .Log = Val(Leer.GetValue("OBJ" & Object, "Log"))
            .NoLog = Val(Leer.GetValue("OBJ" & Object, "NoLog"))
            '07/09/07
            
            .GrhIndex = Val(Leer.GetValue("OBJ" & Object, "GrhIndex"))
            If .GrhIndex = 0 Then
                .GrhIndex = .GrhIndex
            End If
            
            .OBJType = Val(Leer.GetValue("OBJ" & Object, "ObjType"))

            .Newbie = Val(Leer.GetValue("OBJ" & Object, "Newbie"))
            .Agarrable = Val(Leer.GetValue("OBJ" & Object, "Agarrable"))
            
            .Luminous = Val(Leer.GetValue("OBJ" & Object, "Luminous"))
            .ItemGM = Val(Leer.GetValue("OBJ" & Object, "ItemGM"))
            
            If .Luminous Then
                .LightOffsetX = CInt(Val(Leer.GetValue("OBJ" & Object, "LightOffsetX")))
                .LightOffsetY = CInt(Val(Leer.GetValue("OBJ" & Object, "LightOffsetY")))
                .LightSize = CInt(Val(Leer.GetValue("OBJ" & Object, "LightSize")))
            End If
            
            Select Case .OBJType
                Case eOBJType.otArmadura
                    .Real = Val(Leer.GetValue("OBJ" & Object, "Real"))
                    .Caos = Val(Leer.GetValue("OBJ" & Object, "Caos"))
                    .LingH = Val(Leer.GetValue("OBJ" & Object, "LingH"))
                    .LingP = Val(Leer.GetValue("OBJ" & Object, "LingP"))
                    .LingO = Val(Leer.GetValue("OBJ" & Object, "LingO"))
                    .SkHerreria = Val(Leer.GetValue("OBJ" & Object, "SkHerreria"))
                
                Case eOBJType.otESCUDO
                    .ShieldAnim = Val(Leer.GetValue("OBJ" & Object, "Anim"))
                    .LingH = Val(Leer.GetValue("OBJ" & Object, "LingH"))
                    .LingP = Val(Leer.GetValue("OBJ" & Object, "LingP"))
                    .LingO = Val(Leer.GetValue("OBJ" & Object, "LingO"))
                    .SkHerreria = Val(Leer.GetValue("OBJ" & Object, "SkHerreria"))
                    .Real = Val(Leer.GetValue("OBJ" & Object, "Real"))
                    .Caos = Val(Leer.GetValue("OBJ" & Object, "Caos"))
                    .ReduccionApu = Val(Leer.GetValue("OBJ" & Object, "ReduccionApu"))
                    
                Case eOBJType.otCASCO
                    .CascoAnim = Val(Leer.GetValue("OBJ" & Object, "Anim"))
                    .LingH = Val(Leer.GetValue("OBJ" & Object, "LingH"))
                    .LingP = Val(Leer.GetValue("OBJ" & Object, "LingP"))
                    .LingO = Val(Leer.GetValue("OBJ" & Object, "LingO"))
                    .SkHerreria = Val(Leer.GetValue("OBJ" & Object, "SkHerreria"))
                    .Real = Val(Leer.GetValue("OBJ" & Object, "Real"))
                    .Caos = Val(Leer.GetValue("OBJ" & Object, "Caos"))
                
                Case eOBJType.otWeapon
                    .WeaponAnim = Val(Leer.GetValue("OBJ" & Object, "Anim"))
                    .Apuñala = Val(Leer.GetValue("OBJ" & Object, "Apuñala"))
                    .Envenena = Val(Leer.GetValue("OBJ" & Object, "Envenena"))
                    .MaxHit = Val(Leer.GetValue("OBJ" & Object, "MaxHIT"))
                    .MinHit = Val(Leer.GetValue("OBJ" & Object, "MinHIT"))
                    .proyectil = Val(Leer.GetValue("OBJ" & Object, "Proyectil"))
                    .Municion = Val(Leer.GetValue("OBJ" & Object, "Municiones"))
                    .MagicCastPower = Val(Leer.GetValue("OBJ" & Object, "MagicCastPower"))
                    .MagicDamageBonus = Val(Leer.GetValue("OBJ" & Object, "MagicDamageBonus"))
                    .Refuerzo = Val(Leer.GetValue("OBJ" & Object, "Refuerzo"))
                    .TwoHanded = Val(Leer.GetValue("OBJ" & Object, "TwoHanded"))
                    
                    .LingH = Val(Leer.GetValue("OBJ" & Object, "LingH"))
                    .LingP = Val(Leer.GetValue("OBJ" & Object, "LingP"))
                    .LingO = Val(Leer.GetValue("OBJ" & Object, "LingO"))
                    .SkHerreria = Val(Leer.GetValue("OBJ" & Object, "SkHerreria"))
                    .Real = Val(Leer.GetValue("OBJ" & Object, "Real"))
                    .Caos = Val(Leer.GetValue("OBJ" & Object, "Caos"))
                    
                    .WeaponRazaEnanaAnim = Val(Leer.GetValue("OBJ" & Object, "RazaEnanaAnim"))
                    .RequiredStamina = Val(Leer.GetValue("OBJ" & Object, "RequiredStamina"))
                    
                    .SplashDamage = CBool(Val(Leer.GetValue("OBJ" & Object, "SplashDamage")))
                    .SplashDamageType = Val(Leer.GetValue("OBJ" & Object, "SplashDamageType"))
                    .SplashDamageReduction = Val(Leer.GetValue("OBJ" & Object, "SplashDamageReduction"))
                
                Case eOBJType.otInstrumentos
                    .Snd1 = Val(Leer.GetValue("OBJ" & Object, "SND1"))
                    .Snd2 = Val(Leer.GetValue("OBJ" & Object, "SND2"))
                    .Snd3 = Val(Leer.GetValue("OBJ" & Object, "SND3"))
                    'Pablo (ToxicWaste)
                    .Real = Val(Leer.GetValue("OBJ" & Object, "Real"))
                    .Caos = Val(Leer.GetValue("OBJ" & Object, "Caos"))
                
                Case eOBJType.otMinerales
                    .MinSkill = Val(Leer.GetValue("OBJ" & Object, "MinSkill"))
                
                Case eOBJType.otPuertas, eOBJType.otBotellaVacia, eOBJType.otBotellaLlena
                    .IndexAbierta = Val(Leer.GetValue("OBJ" & Object, "IndexAbierta"))
                    .IndexCerrada = Val(Leer.GetValue("OBJ" & Object, "IndexCerrada"))
                    .IndexCerradaLlave = Val(Leer.GetValue("OBJ" & Object, "IndexCerradaLlave"))
                
                Case otPociones
                    .TipoPocion = Val(Leer.GetValue("OBJ" & Object, "TipoPocion"))
                    .MaxModificador = Val(Leer.GetValue("OBJ" & Object, "MaxModificador"))
                    .MinModificador = Val(Leer.GetValue("OBJ" & Object, "MinModificador"))
                    .DuracionEfecto = Val(Leer.GetValue("OBJ" & Object, "DuracionEfecto"))
                
                Case eOBJType.otBarcos
                    .MinSkill = Val(Leer.GetValue("OBJ" & Object, "MinSkill"))
                    .MaxHit = Val(Leer.GetValue("OBJ" & Object, "MaxHIT"))
                    .MinHit = Val(Leer.GetValue("OBJ" & Object, "MinHIT"))
                
                Case eOBJType.otFlechas
                    .MaxHit = Val(Leer.GetValue("OBJ" & Object, "MaxHIT"))
                    .MinHit = Val(Leer.GetValue("OBJ" & Object, "MinHIT"))
                    .Envenena = Val(Leer.GetValue("OBJ" & Object, "Envenena"))
                    .Paraliza = Val(Leer.GetValue("OBJ" & Object, "Paraliza"))
                    
                Case eOBJType.otAnillo 'Pablo (ToxicWaste)
                    .LingH = Val(Leer.GetValue("OBJ" & Object, "LingH"))
                    .LingP = Val(Leer.GetValue("OBJ" & Object, "LingP"))
                    .LingO = Val(Leer.GetValue("OBJ" & Object, "LingO"))
                    .SkHerreria = Val(Leer.GetValue("OBJ" & Object, "SkHerreria"))
                    .MaxHit = Val(Leer.GetValue("OBJ" & Object, "MaxHIT"))
                    .MinHit = Val(Leer.GetValue("OBJ" & Object, "MinHIT"))
                    .MagicCastPower = Val(Leer.GetValue("OBJ" & Object, "MagicCastPower"))
                    .MagicDamageBonus = Val(Leer.GetValue("OBJ" & Object, "MagicDamageBonus"))
                    
                Case eOBJType.otTeleport
                    .Radio = Val(Leer.GetValue("OBJ" & Object, "Radio"))
                    
                Case eOBJType.otMochilas
                    .MochilaType = Val(Leer.GetValue("OBJ" & Object, "MochilaType"))
                    
                Case eOBJType.otForos
                    Call AddForum(Leer.GetValue("OBJ" & Object, "ID"))
                    
                ' Menues desplegables p/objeto
                Case eOBJType.otYunque
                    .MenuIndex = eMenues.ieYunque
                    
                Case eOBJType.otFragua
                    .MenuIndex = eMenues.ieFragua
                    
                ' Triggers
                Case eOBJType.otTrigger, eOBJType.otTrampa

                    With .Trigger
                        .Visible = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerVisible")))
                        .Dissapears = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerDissapears")))
                        .Animation = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerAnim")))
                        .CanDetect = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerDetect")))
                        .CanDisarm = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerDisarm")))
                        .CanTake = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerCanTake")))
                        .AffectNpc = CBool(Val(Leer.GetValue("OBJ" & Object, "TriggerAffectNpc")))
                        .AffectUser = CBool(Val(Leer.GetValue("OBJ" & Object, "TriggerAffectUser")))
                        
                        .ActivationMessage = Leer.GetValue("OBJ" & Object, "TriggerMessage")
                        
                        .NumSpells = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerNumSpells")))
                        
                        If .NumSpells > 0 Then
                            
                            ReDim .Spells(1 To .NumSpells)
                            
                            For Counter = 1 To .NumSpells
                                With .Spells(Counter)
                                    .Index = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellIndex" & Counter)))
    
                                    .WAV = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellWav" & Counter)))
                                    If .WAV = 0 Then .WAV = Hechizos(.Index).WAV
                                    
                                    .FXgrh = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellFx" & Counter)))
                                    If .FXgrh = 0 Then .FXgrh = Hechizos(.Index).FXgrh
                                    
                                    .Loops = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellLoops" & Counter)))
                                    If .Loops = 0 Then .Loops = Hechizos(.Index).Loops
                                    
                                    .Interval = CLng(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellInterval" & Counter)))
                                    
                                    .MinHit = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellMinHit" & Counter)))
                                    If .MinHit = 0 Then .MinHit = Hechizos(.Index).MinHp
                                    
                                    .MaxHit = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellMaxHit" & Counter)))
                                    If .MaxHit = 0 Then .MaxHit = Hechizos(.Index).MaxHp
                                    
                                    .InvokeNpcIndex = CInt(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellInvokeNpc" & Counter)))
                                    
                                    .DamageOverTime.IsDot = Hechizos(.Index).DamageOverTime.IsDot
                                    .DamageOverTime.TickCount = Hechizos(.Index).DamageOverTime.TickCount
                                    .DamageOverTime.TickInterval = Hechizos(.Index).DamageOverTime.TickInterval
                                    '. = CByte(Val(Leer.GetValue("OBJ" & Object, "TriggerSpellIsDot" & Counter)))
                                    
                                End With
                            Next Counter
                        End If
                    End With
                    
                    .TrapActivatedObject = CInt(Val(Leer.GetValue("OBJ" & Object, "ActivateObject")))
                    .TrapActivableLevelActivate = CInt(Val(Leer.GetValue("OBJ" & Object, "TrapActivableLevelActivate")))
                    .TrapActivableLevelDeactivate = CInt(Val(Leer.GetValue("OBJ" & Object, "TrapActivableLevelDeactivate")))
                    .TrapActivable = CByte(Val(Leer.GetValue("OBJ" & Object, "TrapActivable")))
                    
                    If .OBJType = eOBJType.otTrigger Then
                        ' Can't pick up
                        .Agarrable = 1
                    End If
                    
                Case eOBJType.otSurpriseBox
                    With .SurpriseDrops
                        .NroItems = CLng(Val(Leer.GetValue("OBJ" & Object, "NroItems")))
                        
                        If .NroItems > 0 Then
                            ReDim .Drop(1 To .NroItems) As tSurpriseObj
                            
                            prob = 0
                            
                            For I = 1 To .NroItems
                                Dim str As String
                                .Drop(I).ObjIndex = CInt(Val(ReadField(1, Leer.GetValue("OBJ" & Object, "Item" & I), Asc("-"))))
                                .Drop(I).Amount = CLng(Val(ReadField(2, Leer.GetValue("OBJ" & Object, "Item" & I), Asc("-"))))
                                
                                'prob = PROB_MULTIPLIER
                                'prob = prob + Val(ReadField(3, Leer.GetValue("OBJ" & Object, "Item" & i), Asc("-"))) * PROB_MULTIPLIER
                                
                                '.Drop(i).prob = Val(ReadField(3, Leer.GetValue("OBJ" & Object, "Item" & i), Asc("-"))) * PROB_MULTIPLIER
                            Next I
                        End If
                    End With
                Case eOBJType.otGuildBook
                    .Cupos = CLng(Val(Leer.GetValue("OBJ" & Object, "Cupos")))
                    
                ' obj properties for the resource gather system.
                Case eOBJType.otResource
                    .DepletedGrhIndex = CInt(Val(Leer.GetValue("OBJ" & Object, "DepletedGrhIndex")))
                    .MaxExtractedQuantity = CLng(Val(Leer.GetValue("OBJ" & Object, "MaxExtractedQuantity")))
                    .RespawnCooldown = CLng(Val(Leer.GetValue("OBJ" & Object, "RespawnCooldown")))
                    .ProfessionType = CLng(Val(Leer.GetValue("OBJ" & Object, "ProfessionType")))
                    .SoundNumber = CLng(Val(Leer.GetValue("OBJ" & Object, "SoundNumber")))
                    
                    'Default values
                    If .MaxExtractedQuantity = 0 Then
                        .MaxExtractedQuantity = 10000
                    End If
                    
                    '30 seconds
                    If .RespawnCooldown = 0 Then
                        .RespawnCooldown = 30
                    End If
                    
                    .NumResources = CLng(Val(Leer.GetValue("OBJ" & Object, "NumResources")))
                    If .NumResources > 0 Then
                        ReDim .Resources(1 To .NumResources) As tResource
                        Dim ResourceIndex As Integer
                        For I = 1 To .NumResources
                            ResourceIndex = Val(Leer.GetValue("OBJ" & Object, "Resource" & I))
                            .Resources(I) = Resources(ResourceIndex)
                        Next I
                    End If
                    
                    
                Case eOBJType.otTool
                    .WeaponAnim = Val(Leer.GetValue("OBJ" & Object, "Anim"))
                    .MaxHit = Val(Leer.GetValue("OBJ" & Object, "MaxHIT"))
                    .MinHit = Val(Leer.GetValue("OBJ" & Object, "MinHIT"))
                    .ProfessionType = CByte(Val(Leer.GetValue("OBJ" & Object, "ProfessionType")))
                    .ToolPower = CByte(Val(Leer.GetValue("OBJ" & Object, "ToolPower")))
                    .SoundNumber = CLng(Val(Leer.GetValue("OBJ" & Object, "SoundNumber")))
                    .RequiredStamina = Leer.GetValue("OBJ" & Object, "RequiredStamina")
                    
                Case eOBJType.otFogata
                    .MaxStaRecoveryPerc = CByte(Val(Leer.GetValue("OBJ" & Object, "MaxStaRecoveryPerc")))
                    .DisappearTimeInSec = CByte(Val(Leer.GetValue("OBJ" & Object, "DisappearTimeInSec")))
                    
            End Select
            
            ' Menues desplegables p/objeto
            If Object = ConstantesItems.Leña Or Object = ConstantesItems.LeñaElfica Then
                .MenuIndex = eMenues.ieLenia
            ElseIf Object = ConstantesItems.Fogata Then
                .MenuIndex = eMenues.ieFogata
            ElseIf (Object = ConstantesItems.FogataApagada Or Object = ConstantesItems.RamitaElfica) Then
                .MenuIndex = eMenues.ieRamas
            End If
            
            .Ropaje = Val(Leer.GetValue("OBJ" & Object, "NumRopaje"))
            
            .NumRopajeGenerico = Val(Leer.GetValue("OBJ" & Object, "NumRopajeGenerico"))
            .NumRopajeMujerAlto = Val(Leer.GetValue("OBJ" & Object, "NumRopajeMujerAlto"))
            .NumRopajeHombreAlto = Val(Leer.GetValue("OBJ" & Object, "NumRopajeHombreAlto"))
            .NumRopajeMujerBajo = Val(Leer.GetValue("OBJ" & Object, "NumRopajeMujerBajo"))
            .NumRopajeHombreBajo = Val(Leer.GetValue("OBJ" & Object, "NumRopajeHombreBajo"))
            .NumRopajeMujerDrow = Val(Leer.GetValue("OBJ" & Object, "NumRopajeMujerDrow"))
            .NumRopajeHombreDrow = Val(Leer.GetValue("OBJ" & Object, "NumRopajeHombreDrow"))

            
            .HechizoIndex = Val(Leer.GetValue("OBJ" & Object, "HechizoIndex"))
            
            .LingoteIndex = Val(Leer.GetValue("OBJ" & Object, "LingoteIndex"))
            
            .MineralIndex = Val(Leer.GetValue("OBJ" & Object, "MineralIndex"))
            
            .MaxHp = Val(Leer.GetValue("OBJ" & Object, "MaxHP"))
            .MinHp = Val(Leer.GetValue("OBJ" & Object, "MinHP"))
            
            .Mujer = Val(Leer.GetValue("OBJ" & Object, "Mujer"))
            .Hombre = Val(Leer.GetValue("OBJ" & Object, "Hombre"))
            
            .MinHam = Val(Leer.GetValue("OBJ" & Object, "MinHam"))
            .MinSed = Val(Leer.GetValue("OBJ" & Object, "MinAgu"))
            
            .MinDef = Val(Leer.GetValue("OBJ" & Object, "MINDEF"))
            .MaxDef = Val(Leer.GetValue("OBJ" & Object, "MAXDEF"))
            .def = (.MinDef + .MaxDef) / 2
            
            .Valor = Val(Leer.GetValue("OBJ" & Object, "Valor"))
            .SalePrice = Val(Leer.GetValue("OBJ" & Object, "SalePrice"))
            
            .Crucial = Val(Leer.GetValue("OBJ" & Object, "Crucial"))
            
            .Cerrada = Val(Leer.GetValue("OBJ" & Object, "abierta"))
            If .Cerrada = 1 Then
                .Llave = Val(Leer.GetValue("OBJ" & Object, "Llave"))
                .clave = Val(Leer.GetValue("OBJ" & Object, "Clave"))
            End If
            
            'Puertas y llaves
            .clave = Val(Leer.GetValue("OBJ" & Object, "Clave"))
            
            .texto = Leer.GetValue("OBJ" & Object, "Texto")
            .GrhSecundario = Val(Leer.GetValue("OBJ" & Object, "VGrande"))
            
            .ForoID = Leer.GetValue("OBJ" & Object, "ID")
            
            .Acuchilla = Val(Leer.GetValue("OBJ" & Object, "Acuchilla"))
            .Critical = Val(Leer.GetValue("OBJ" & Object, "Critical"))
            
            .Guante = Val(Leer.GetValue("OBJ" & Object, "Guante"))
            
            .ItemQuest = Val(Leer.GetValue("OBJ" & Object, "ItemQuest"))
            
            'CHECK: !!! Esto es provisorio hasta que los de Dateo cambien los valores de string a numerico
            For I = 1 To NUMCLASES
                S = UCase$(Leer.GetValue("OBJ" & Object, "CP" & I))
                N = 1
                Do While LenB(S) > 0 And UCase$(ListaClases(N)) <> S
                    N = N + 1
                Loop
                .ClaseProhibida(I) = IIf(LenB(S) > 0, N, 0)
            Next I
            
            
            For I = 1 To NUMRAZAS
                S = UCase$(Leer.GetValue("OBJ" & Object, "RP" & I))
                N = 1
                 Do While LenB(S) > 0 And UCase$(ListaRazas(N)) <> S
                    N = N + 1
                Loop
                .RazaProhibida(I) = IIf(LenB(S) > 0, N, 0)
            Next I
            
            .DefensaMagicaMax = Val(Leer.GetValue("OBJ" & Object, "DefensaMagicaMax"))
            .DefensaMagicaMin = Val(Leer.GetValue("OBJ" & Object, "DefensaMagicaMin"))
            
            .SkCarpinteria = Val(Leer.GetValue("OBJ" & Object, "SkCarpinteria"))
            
            If .SkCarpinteria > 0 Then
                .Madera = Val(Leer.GetValue("OBJ" & Object, "Madera"))
                .MaderaElfica = Val(Leer.GetValue("OBJ" & Object, "MaderaElfica"))
            End If
            
            'Bebidas
            .MinSta = Val(Leer.GetValue("OBJ" & Object, "MinST"))
            
            .NoSeCae = Val(Leer.GetValue("OBJ" & Object, "NoSeCae"))
            .NoSeTira = Val(Leer.GetValue("OBJ" & Object, "NoSeTira"))
            .NoRobable = Val(Leer.GetValue("OBJ" & Object, "NoRobable"))
            .NoComerciable = Val(Leer.GetValue("OBJ" & Object, "NoComerciable"))
            .Intransferible = Val(Leer.GetValue("OBJ" & Object, "Intransferible"))
            
            .ImpideParalizar = CByte(Val(Leer.GetValue("OBJ" & Object, "ImpideParalizar")))
            .ImpideInmobilizar = CByte(Val(Leer.GetValue("OBJ" & Object, "ImpideInmobilizar")))
            .ImpideAturdir = CByte(Val(Leer.GetValue("OBJ" & Object, "ImpideAturdir")))
            .ImpideCegar = CByte(Val(Leer.GetValue("OBJ" & Object, "ImpideCegar")))

            .Upgrade = Val(Leer.GetValue("OBJ" & Object, "Upgrade"))
            
            .CampfireObj = Val(Leer.GetValue("OBJ" & Object, "CampfireObj"))
            .MaxDistanceFromTarget = CByte(Val(Leer.GetValue("OBJ" & Object, "MaxDistanceFromTarget")))
            
            frmCargando.cargar.value = frmCargando.cargar.value + 1
        End With
    Next Object
    
    
    Set Leer = Nothing
    
    ' Inicializo los foros faccionarios
    Call AddForum(FORO_CAOS_ID)
    Call AddForum(FORO_REAL_ID)
    
    Exit Sub

Errhandler:
    MsgBox "error cargando objeto " & Object & ": " & Err.Number & ": " & Err.Description

End Sub

Public Function GetGameTimerCycles(ByVal Miliseconds As Long) As Long
On Error GoTo ErrHandler
    GetGameTimerCycles = Round(Miliseconds / frmMain.GameTimer.Interval)
    Exit Function

ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetGameTimerCycles de FileIO.bas")
End Function


Sub LoadIntervals()
On Error GoTo Errhandler

    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
        
    Call Leer.Initialize(DatPath & "Intervals.dat")
    
    'Intervalos
    SanaIntervaloSinDescansar = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "SanaIntervaloSinDescansar")))
    FrmInterv.txtSanaIntervaloSinDescansar.Text = SanaIntervaloSinDescansar
    
    StaminaIntervaloSinDescansar = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "StaminaIntervaloSinDescansar")))
    FrmInterv.txtStaminaIntervaloSinDescansar.Text = StaminaIntervaloSinDescansar
    
    SanaIntervaloDescansar = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "SanaIntervaloDescansar")))
    FrmInterv.txtSanaIntervaloDescansar.Text = SanaIntervaloDescansar
    
    StaminaIntervaloDescansar = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "StaminaIntervaloDescansar")))
    FrmInterv.txtStaminaIntervaloDescansar.Text = StaminaIntervaloDescansar
    
    IntervaloSed = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloSed")))
    FrmInterv.txtIntervaloSed.Text = IntervaloSed
    
    IntervaloHambre = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloHambre")))
    FrmInterv.txtIntervaloHambre.Text = IntervaloHambre
    
    IntervaloVeneno = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloVeneno")))
    FrmInterv.txtIntervaloVeneno.Text = IntervaloVeneno
    
    IntervaloParalizado = GetGameTimerCycles(Val(Val(Leer.GetValue("INTERVALS", "IntervaloParalizado"))))
    FrmInterv.txtIntervaloParalizado.Text = IntervaloParalizado
    
    IntervaloInvisible = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloInvisible")))
    FrmInterv.txtIntervaloInvisible.Text = IntervaloInvisible
    
    IntervaloFrio = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloFrio")))
    FrmInterv.txtIntervaloFrio.Text = IntervaloFrio
    
    IntervaloInvocacion = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloInvocacion")))
    FrmInterv.txtInvocacion.Text = IntervaloInvocacion
    
    IntervaloParaConexion = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloParaConexion")))
    FrmInterv.txtIntervaloParaConexion.Text = IntervaloParaConexion
    
    IntervaloOcultar = Val(Leer.GetValue("INTERVALS", "IntervaloOcultar"))
    FrmInterv.txtIntervaloOcultar.Text = IntervaloOcultar
    
    IntervaloInmunidad = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloInmunidad")))
    FrmInterv.txtIntervaloInmunidad.Text = IntervaloInmunidad
    
    '&&&&&&&&&&&&&&&&&&&&& TIMERS &&&&&&&&&&&&&&&&&&&&&&&
    
    IntervaloPuedeSerAtacado = Val(Leer.GetValue("INTERVALS", "IntervaloPuedeSerAtacado"))
    IntervaloAtacable = Val(Leer.GetValue("INTERVALS", "IntervaloAtacable"))
    IntervaloOwnedNpc = Val(Leer.GetValue("INTERVALS", "IntervaloOwnedNpc"))
    
    IntervaloUserPuedeCastear = Val(Leer.GetValue("INTERVALS", "IntervaloLanzaHechizo"))
    FrmInterv.txtIntervaloLanzaHechizo.Text = IntervaloUserPuedeCastear
    
    frmMain.TIMER_AI.Interval = Val(Leer.GetValue("INTERVALS", "IntervaloNpcAI"))
    FrmInterv.txtAI.Text = frmMain.TIMER_AI.Interval
    
    frmMain.npcataca.Interval = Val(Leer.GetValue("INTERVALS", "IntervaloNpcPuedeAtacar"))
    FrmInterv.txtNPCPuedeAtacar.Text = frmMain.npcataca.Interval
    
    IntervaloUserPuedeTrabajar = Val(Leer.GetValue("INTERVALS", "IntervaloTrabajo"))
    FrmInterv.txtTrabajo.Text = IntervaloUserPuedeTrabajar
    
    IntervaloUserPuedeAtacar = Val(Leer.GetValue("INTERVALS", "IntervaloUserPuedeAtacar"))
    FrmInterv.txtPuedeAtacar.Text = IntervaloUserPuedeAtacar
    
    'TODO : Agregar estos intervalos al form!!!
    IntervaloMagiaGolpe = Val(Leer.GetValue("INTERVALS", "IntervaloMagiaGolpe"))
    IntervaloGolpeMagia = Val(Leer.GetValue("INTERVALS", "IntervaloGolpeMagia"))
    IntervaloGolpeUsar = Val(Leer.GetValue("INTERVALS", "IntervaloGolpeUsar"))
    
    frmMain.tLluvia.Interval = Val(Leer.GetValue("INTERVALS", "IntervaloPerdidaStaminaLluvia"))
    FrmInterv.txtIntervaloPerdidaStaminaLluvia.Text = frmMain.tLluvia.Interval
    
    MinutosWs = Val(Leer.GetValue("INTERVALS", "IntervaloWS"))
    If MinutosWs < 60 Then MinutosWs = 180
    
    MinutosMotd = Val(Leer.GetValue("INTERVALS", "MinutosMotd"))
    If MinutosMotd < 20 Then MinutosMotd = 20

    MinutosGuardarUsuarios = (Val(Leer.GetValue("INTERVALS", "IntervaloGuardarUsuarios")))
    
    IntervaloCerrarConexion = Val(Leer.GetValue("INTERVALS", "IntervaloCerrarConexion"))
    IntervaloUserPuedeUsar = Val(Leer.GetValue("INTERVALS", "IntervaloUserPuedeUsar"))
    IntervaloFlechasCazadores = Val(Leer.GetValue("INTERVALS", "IntervaloFlechasCazadores"))
    
    IntervaloOculto = GetGameTimerCycles(Val(Leer.GetValue("INTERVALS", "IntervaloOculto")))
    
    '&&&&&&&&&&&&&&&&&&&&& FIN TIMERS &&&&&&&&&&&&&&&&&&&&&&&
    
    
    Exit Sub

Errhandler:
    MsgBox "Error cargando intervalos. " & Err.Number & ": " & Err.Description
    
End Sub

Sub LoadUserStats(ByVal UserIndex As Integer, ByRef UserFile As clsIniManager)
'*************************************************
'Author: Unknown
'Last modified: 11/19/2009
'11/19/2009: Pato - Load the EluSkills and ExpSkills
'*************************************************
On Error GoTo Errhandler
  
Dim LoopC As Long

With UserList(UserIndex)
    With .Stats
        For LoopC = 1 To NUMATRIBUTOS
            .UserAtributos(LoopC) = CInt(UserFile.GetValue("ATRIBUTOS", "AT" & LoopC))
            .UserAtributosBackUP(LoopC) = .UserAtributos(LoopC)
        Next LoopC
        
        For LoopC = 1 To NUMSKILLS
            .EluSkills(LoopC) = Val(UserFile.GetValue("SKILLS", "ELUSK" & LoopC))
            .ExpSkills(LoopC) = Val(UserFile.GetValue("SKILLS", "EXPSK" & LoopC))
        Next LoopC
        
        For LoopC = 1 To MAXUSERHECHIZOS
            .UserHechizos(LoopC) = Val(UserFile.GetValue("Hechizos", "H" & LoopC))
        Next LoopC
        
        .GLD = CLng(UserFile.GetValue("STATS", "GLD"))
        .Banco = CLng(UserFile.GetValue("STATS", "BANCO"))
        
        .MaxHp = CInt(UserFile.GetValue("STATS", "MaxHP"))
        .MinHp = CInt(UserFile.GetValue("STATS", "MinHP"))
        
        .MinSta = CInt(UserFile.GetValue("STATS", "MinSTA"))
        .MaxSta = CInt(UserFile.GetValue("STATS", "MaxSTA"))
        
        .MaxMan = CInt(UserFile.GetValue("STATS", "MaxMAN"))
        .MinMAN = CInt(UserFile.GetValue("STATS", "MinMAN"))
        
        .MaxAGU = CByte(UserFile.GetValue("STATS", "MaxAGU"))
        .MinAGU = CByte(UserFile.GetValue("STATS", "MinAGU"))
        
        .MaxHam = CByte(UserFile.GetValue("STATS", "MaxHAM"))
        .MinHam = CByte(UserFile.GetValue("STATS", "MinHAM"))
        
        .SkillPts = CInt(UserFile.GetValue("STATS", "SkillPtsLibres"))
        
        .Exp = CDbl(UserFile.GetValue("STATS", "EXP"))
        .ELU = CLng(UserFile.GetValue("STATS", "ELU"))
        .ELV = CByte(UserFile.GetValue("STATS", "ELV"))
        
        
        .UsuariosMatados = CLng(UserFile.GetValue("MUERTES", "UserMuertes"))
        .NPCsMuertos = CInt(UserFile.GetValue("MUERTES", "NpcsMuertes"))
        .PlayerPoints = CLng(Val(UserFile.GetValue("STATS", "PlayerPoints")))
    End With
    
    With .flags
        If CByte(UserFile.GetValue("CONSEJO", "PERTENECE")) Then _
            .Privilegios = .Privilegios Or PlayerType.RoyalCouncil
        
        If CByte(UserFile.GetValue("CONSEJO", "PERTENECECAOS")) Then _
            .Privilegios = .Privilegios Or PlayerType.ChaosCouncil
    End With
End With
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserStats de FileIO.bas")
End Sub

Sub LoadUserReputacion(ByVal UserIndex As Integer, ByRef UserFile As clsIniManager)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    With UserList(UserIndex).Reputacion
        .AsesinoRep = Val(UserFile.GetValue("REP", "Asesino"))
        .BandidoRep = Val(UserFile.GetValue("REP", "Bandido"))
        .BurguesRep = Val(UserFile.GetValue("REP", "Burguesia"))
        .LadronesRep = Val(UserFile.GetValue("REP", "Ladrones"))
        .NobleRep = Val(UserFile.GetValue("REP", "Nobles"))
        .PlebeRep = Val(UserFile.GetValue("REP", "Plebe"))
        .Promedio = Val(UserFile.GetValue("REP", "Promedio"))
    End With
    
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserReputacion de FileIO.bas")
End Sub

Sub LoadUserInit(ByVal UserIndex As Integer, ByRef UserFile As clsIniManager)
'*************************************************
'Author: Unknown
'Last modified: 19/11/2006
'Loads the Users RECORDs
'23/01/2007 Pablo (ToxicWaste) - Agrego NivelIngreso, FechaIngreso, MatadosIngreso y NextRecompensa.
'23/01/2007 Pablo (ToxicWaste) - Quito CriminalesMatados de Stats porque era redundante.
'*************************************************
On Error GoTo Errhandler
  
    Dim LoopC As Long
    Dim ln As String
    
    With UserList(UserIndex)
        With .Faccion
            .ArmadaReal = CByte(UserFile.GetValue("FACCIONES", "EjercitoReal"))
            .FuerzasCaos = CByte(UserFile.GetValue("FACCIONES", "EjercitoCaos"))
            .CiudadanosMatados = CLng(UserFile.GetValue("FACCIONES", "CiudMatados"))
            .CriminalesMatados = CLng(UserFile.GetValue("FACCIONES", "CrimMatados"))
            .RecibioArmaduraCaos = CByte(UserFile.GetValue("FACCIONES", "rArCaos"))
            .RecibioArmaduraReal = CByte(UserFile.GetValue("FACCIONES", "rArReal"))
            .RecibioExpInicialCaos = CByte(UserFile.GetValue("FACCIONES", "rExCaos"))
            .RecibioExpInicialReal = CByte(UserFile.GetValue("FACCIONES", "rExReal"))
            .RecompensasCaos = CLng(UserFile.GetValue("FACCIONES", "recCaos"))
            .RecompensasReal = CLng(UserFile.GetValue("FACCIONES", "recReal"))
            .Reenlistadas = CByte(UserFile.GetValue("FACCIONES", "Reenlistadas"))
            .NivelIngreso = CInt(UserFile.GetValue("FACCIONES", "NivelIngreso"))
            .FechaIngreso = UserFile.GetValue("FACCIONES", "FechaIngreso")
            .MatadosIngreso = CInt(UserFile.GetValue("FACCIONES", "MatadosIngreso"))
            .NextRecompensa = CInt(UserFile.GetValue("FACCIONES", "NextRecompensa"))
        End With
        
        With .flags
            .Muerto = CByte(UserFile.GetValue("FLAGS", "Muerto"))
            .Escondido = CByte(UserFile.GetValue("FLAGS", "Escondido"))
            
            .Hambre = CByte(UserFile.GetValue("FLAGS", "Hambre"))
            .Sed = CByte(UserFile.GetValue("FLAGS", "Sed"))
            .Desnudo = CByte(UserFile.GetValue("FLAGS", "Desnudo"))
            .Navegando = CByte(UserFile.GetValue("FLAGS", "Navegando"))
            .Envenenado = CByte(UserFile.GetValue("FLAGS", "Envenenado"))
            .Paralizado = CByte(UserFile.GetValue("FLAGS", "Paralizado"))
            
            'Matrix
            .lastMap = Val(UserFile.GetValue("FLAGS", "LastMap"))
        End With
        
        If .flags.Paralizado = 1 Then
            .Counters.Paralisis = IntervaloParalizado
        End If
        
        
        .Counters.Pena = CLng(UserFile.GetValue("COUNTERS", "Pena"))
        
        .Email = UserFile.GetValue("CONTACTO", "Email")
        
        .Genero = UserFile.GetValue("INIT", "Genero")
        .clase = UserFile.GetValue("INIT", "Clase")
        .raza = UserFile.GetValue("INIT", "Raza")
        .Hogar = UserFile.GetValue("INIT", "Hogar")
        .Char.heading = CInt(UserFile.GetValue("INIT", "Heading"))
        
        ' Trainning Data
        .trainningData.trainningTime = Val(UserFile.GetValue("RESEARCH", "TrainningTime"))
        .trainningData.startTick = GetTickCount()

        
        With .OrigChar
            .head = CInt(UserFile.GetValue("INIT", "Head"))
            .body = CInt(UserFile.GetValue("INIT", "Body"))
            .WeaponAnim = CInt(UserFile.GetValue("INIT", "Arma"))
            .ShieldAnim = CInt(UserFile.GetValue("INIT", "Escudo"))
            .CascoAnim = CInt(UserFile.GetValue("INIT", "Casco"))
            
            .heading = eHeading.SOUTH
        End With
        
        #If ConUpTime Then
            .UpTime = CLng(UserFile.GetValue("INIT", "UpTime"))
        #End If
        
        If .flags.Muerto = 0 Then
            .Char = .OrigChar
        Else
            .Char.body = ConstantesGRH.CuerpoMuerto
            .Char.head = ConstantesGRH.CabezaMuerto
            .Char.WeaponAnim = ConstantesGRH.NingunArma
            .Char.ShieldAnim = ConstantesGRH.NingunEscudo
            .Char.CascoAnim = ConstantesGRH.NingunCasco
        End If
        
        
        .desc = UserFile.GetValue("INIT", "Desc")
        
        .Pos.Map = CInt(ReadField(1, UserFile.GetValue("INIT", "Position"), 45))
        .Pos.X = CInt(ReadField(2, UserFile.GetValue("INIT", "Position"), 45))
        .Pos.Y = CInt(ReadField(3, UserFile.GetValue("INIT", "Position"), 45))
        
        .Invent.NroItems = CInt(UserFile.GetValue("Inventory", "CantidadItems"))
        
        '[KEVIN]--------------------------------------------------------------------
        '***********************************************************************************
        .BancoInvent.NroItems = CInt(UserFile.GetValue("BancoInventory", "CantidadItems"))
        'Lista de objetos del banco
        For LoopC = 1 To MAX_BANCOINVENTORY_SLOTS
            ln = UserFile.GetValue("BancoInventory", "Obj" & LoopC)
            .BancoInvent.Object(LoopC).ObjIndex = CInt(ReadField(1, ln, 45))
            .BancoInvent.Object(LoopC).Amount = CInt(ReadField(2, ln, 45))
        Next LoopC
        '------------------------------------------------------------------------------------
        '[/KEVIN]*****************************************************************************
        
        
        'Lista de objetos
        For LoopC = 1 To MAX_INVENTORY_SLOTS
            ln = UserFile.GetValue("Inventory", "Obj" & LoopC)
            .Invent.Object(LoopC).ObjIndex = Val(ReadField(1, ln, 45))
            .Invent.Object(LoopC).Amount = Val(ReadField(2, ln, 45))
            .Invent.Object(LoopC).Equipped = Val(ReadField(3, ln, 45))
        Next LoopC
        
        'Obtiene el indice-objeto del arma
        .Invent.WeaponEqpSlot = CByte(UserFile.GetValue("Inventory", "WeaponEqpSlot"))
        If .Invent.WeaponEqpSlot > 0 Then
            .Invent.WeaponEqpObjIndex = .Invent.Object(.Invent.WeaponEqpSlot).ObjIndex
        End If
        
        'Obtiene el indice-objeto del armadura
        .Invent.ArmourEqpSlot = CByte(UserFile.GetValue("Inventory", "ArmourEqpSlot"))
        If .Invent.ArmourEqpSlot > 0 Then
            .Invent.ArmourEqpObjIndex = .Invent.Object(.Invent.ArmourEqpSlot).ObjIndex
            .flags.Desnudo = 0
        Else
            .flags.Desnudo = 1
        End If
        
        'Obtiene el indice-objeto del escudo
        .Invent.EscudoEqpSlot = CByte(UserFile.GetValue("Inventory", "EscudoEqpSlot"))
        If .Invent.EscudoEqpSlot > 0 Then
            .Invent.EscudoEqpObjIndex = .Invent.Object(.Invent.EscudoEqpSlot).ObjIndex
        End If
        
        'Obtiene el indice-objeto del casco
        .Invent.CascoEqpSlot = CByte(UserFile.GetValue("Inventory", "CascoEqpSlot"))
        If .Invent.CascoEqpSlot > 0 Then
            .Invent.CascoEqpObjIndex = .Invent.Object(.Invent.CascoEqpSlot).ObjIndex
        End If
        
        'Obtiene el indice-objeto barco
        .Invent.BarcoSlot = CByte(UserFile.GetValue("Inventory", "BarcoSlot"))
        If .Invent.BarcoSlot > 0 Then
            .Invent.BarcoObjIndex = .Invent.Object(.Invent.BarcoSlot).ObjIndex
        End If
        
        'Obtiene el indice-objeto municion
        .Invent.MunicionEqpSlot = CByte(UserFile.GetValue("Inventory", "MunicionSlot"))
        If .Invent.MunicionEqpSlot > 0 Then
            .Invent.MunicionEqpObjIndex = .Invent.Object(.Invent.MunicionEqpSlot).ObjIndex
        End If
        
        '[Alejo]
        'Obtiene el indice-objeto anilo
        .Invent.AnilloEqpSlot = CByte(UserFile.GetValue("Inventory", "AnilloSlot"))
        If .Invent.AnilloEqpSlot > 0 Then
            .Invent.AnilloEqpObjIndex = .Invent.Object(.Invent.AnilloEqpSlot).ObjIndex
        End If
        
        .Invent.MochilaEqpSlot = Val(UserFile.GetValue("Inventory", "MochilaSlot"))
        If .Invent.MochilaEqpSlot > 0 Then
            .Invent.MochilaEqpObjIndex = .Invent.Object(.Invent.MochilaEqpSlot).ObjIndex
        End If
        
        .TammedPetsCount = CInt(UserFile.GetValue("MASCOTAS", "NroMascotas"))
        .SelectedPet = CInt(UserFile.GetValue("MASCOTAS", "SelectedPet"))
        
        For LoopC = 1 To Classes(.clase).ClassMods.MaxTammedPets
            .TammedPets(LoopC).NpcNumber = Val(UserFile.GetValue("MASCOTAS", "MAS" & LoopC))
        Next LoopC
        
        ln = UserFile.GetValue("Guild", "GUILDINDEX")
        If IsNumeric(ln) Then
            .Guild.IdGuild = CInt(ln)
        Else
            .Guild.IdGuild = 0
        End If
        
        .Guild.GuildRange = CByte(UserFile.GetValue("GUILD", "RANGE"))
        
        ln = UserFile.GetValue("Guild", "ASPIRANTEA")
        If IsNumeric(ln) Then
            .AspiranteA = CInt(ln)
        Else
            .AspiranteA = 0
        End If
    End With

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadUserInit de FileIO.bas")
End Sub

Function GetVar(ByVal File As String, ByVal Main As String, ByVal Var As String, Optional EmptySpaces As Long = 1024) As String
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    Dim sSpaces As String ' This will hold the input that the program will retrieve
    Dim szReturn As String ' This will be the defaul value if the string is not found
      
    szReturn = vbNullString
      
    sSpaces = Space$(EmptySpaces) ' This tells the computer how long the longest string can be
      
      
    GetPrivateProfileString Main, Var, szReturn, sSpaces, EmptySpaces, File
      
    GetVar = RTrim$(sSpaces)
    GetVar = Left$(GetVar, Len(GetVar) - 1)
  
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetVar de FileIO.bas")
End Function

Sub CargarBackUp()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando backup."
    
    Dim Map As Integer
    Dim tFileName As String
    
    On Error GoTo man
        
        NumMaps = Val(GetVar(DatPath & "Map.dat", "INIT", "NumMaps"))
        Call InitAreas
        
        frmCargando.cargar.min = 0
        frmCargando.cargar.Max = NumMaps
        frmCargando.cargar.value = 0
        
        MapPath = ServerConfiguration.ResourcesPaths.Maps
        
        ReDim MapData(1 To NumMaps, XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize) As MapBlock
        ReDim MapInfo(1 To NumMaps) As MapInfo
        
        For Map = 1 To NumMaps
            If Val(GetVar(MapPath & "Mapa" & Map & ".Dat", "Mapa" & Map, "BackUp")) <> 0 Then
                tFileName = ServerConfiguration.ResourcesPaths.WorldBackup & "\Mapa" & Map
                
                If Not FileExist(tFileName & ".*") Then 'Miramos que exista al menos uno de los 3 archivos, sino lo cargamos de la carpeta de los mapas
                    tFileName = MapPath & "Mapa" & Map
                End If
            Else
                tFileName = MapPath & "Mapa" & Map
            End If
            
            Call CargarMapa(Map, tFileName)
            
            frmCargando.cargar.value = frmCargando.cargar.value + 1
            DoEvents
        Next Map
    
    Exit Sub

man:
    MsgBox ("Error durante la carga de mapas, el mapa " & Map & " contiene errores")
    Call LogError(Date & " " & Err.Description & " " & Err.HelpContext & " " & Err.HelpFile & " " & Err.source)
 
End Sub

Sub LoadMapData()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando mapas..."
    
    Dim Map As Integer
    Dim tFileName As String
    
    On Error GoTo man
        
        NumMaps = Val(GetVar(DatPath & "Map.dat", "INIT", "NumMaps"))
        Call InitAreas
        
        frmCargando.cargar.min = 0
        frmCargando.cargar.Max = NumMaps
        frmCargando.cargar.value = 0
        
        MapPath = ServerConfiguration.ResourcesPaths.Maps
        
        
        ReDim MapData(1 To NumMaps, XMinMapSize To XMaxMapSize, YMinMapSize To YMaxMapSize) As MapBlock
        ReDim MapInfo(1 To NumMaps) As MapInfo
          
        For Map = 1 To NumMaps
            
            tFileName = MapPath & "Mapa" & Map
            Call CargarMapa(Map, tFileName)
            
            frmCargando.cargar.value = frmCargando.cargar.value + 1
            DoEvents
        Next Map
    
    Exit Sub

man:
    MsgBox ("Error durante la carga de mapas, el mapa " & Map & " contiene errores")
    Call LogError(Date & " " & Err.Description & " " & Err.HelpContext & " " & Err.HelpFile & " " & Err.source)

End Sub

Public Sub CargarMapa(ByVal Map As Long, ByRef MAPFl As String)
'***************************************************
'Author: Unknown
'Last Modification: 10/08/2010
'10/08/2010 - Pato: Implemento el clsByteBuffer y el clsIniManager para la carga de mapa
'***************************************************

On Error GoTo errh
    Dim hFile As Integer

    Dim X As Long
    Dim Y As Long
    Dim ByFlags As Byte
    Dim npcfile As String
    Dim Leer As clsIniManager
    Dim I As Long
    Dim MapReader As Network.Reader
    Dim InfReader As Network.Reader
    Dim Buff1() As Byte
    Dim Buff2() As Byte

    Dim PosType As Byte 'Si la posicion es de tierra (0) o agua (1).
    ReDim MapInfo(Map).NpcSpawnPos(0).Pos(0)
    ReDim MapInfo(Map).NpcSpawnPos(1).Pos(0)
    
    hFile = FreeFile

    Open MAPFl & ".map" For Binary As #hFile
        Seek hFile, 1

        ReDim Buff1(LOF(hFile) - 1) As Byte
    
        Get #hFile, , Buff1
    Close hFile
    
    Open MAPFl & ".inf" For Binary As #hFile
        Seek hFile, 1

        ReDim Buff2(LOF(hFile) - 1) As Byte
    
        Get #hFile, , Buff2
    Close hFile
      
    'map Header
    Set MapReader = New Network.Reader
    Call MapReader.SetData(Buff1)
    
    Set InfReader = New Network.Reader
    Call InfReader.SetData(Buff2)
    
    MapInfo(Map).MapVersion = MapReader.ReadInt16
    
    Dim Header(0 To 254) As Byte
    Call MapReader.Read(Header(0), 255)

    MiCabecera.desc = StrConv(Header, vbUnicode)
    MiCabecera.crc = MapReader.ReadInt32()
    MiCabecera.MagicWord = MapReader.ReadInt32()

    Call MapReader.Skip(8) ' Double

    'inf Header
    Call InfReader.Skip(10) ' Double + Int

    For Y = YMinMapSize To YMaxMapSize
        For X = XMinMapSize To XMaxMapSize
            With MapData(Map, X, Y)
                '.map file
                ByFlags = MapReader.ReadInt8

                If ByFlags And 1 Then .Blocked = 1

                .Graphic(1) = MapReader.ReadInt16

                'Layer 2 used?
                If ByFlags And 2 Then .Graphic(2) = MapReader.ReadInt16

                'Layer 3 used?
                If ByFlags And 4 Then .Graphic(3) = MapReader.ReadInt16

                'Layer 4 used?
                If ByFlags And 8 Then .Graphic(4) = MapReader.ReadInt16

                'Trigger used?
                If ByFlags And 16 Then .Trigger = MapReader.ReadInt16

                '.inf file
                ByFlags = InfReader.ReadInt8

                If ByFlags And 1 Then
                    .TileExit.Map = InfReader.ReadInt16
                    .TileExit.X = InfReader.ReadInt16
                    .TileExit.Y = InfReader.ReadInt16
                End If

                If ByFlags And 2 Then
                    'Get and make NPC
                     .NpcIndex = InfReader.ReadInt16

                    If .NpcIndex > 0 Then
                        .NpcIndex = OpenNPC(.NpcIndex, True, Map)
                        
                        
                        Npclist(.NpcIndex).Orig.Map = Map
                        Npclist(.NpcIndex).Orig.X = X
                        Npclist(.NpcIndex).Orig.Y = Y
                        Npclist(.NpcIndex).Pos.Map = Map
                        Npclist(.NpcIndex).Pos.X = X
                        Npclist(.NpcIndex).Pos.Y = Y

                        Call MakeNPCChar(True, 0, .NpcIndex, Map, X, Y)
                    End If
                End If

                If ByFlags And 4 Then
                    'Get and make Object
                    .ObjInfo.ObjIndex = InfReader.ReadInt16
                    .ObjInfo.Amount = InfReader.ReadInt16
                    
                    'If the obj is a tree, set the max resource qty's and save it in the resource list
                    If ObjData(.ObjInfo.ObjIndex).OBJType = eOBJType.otResource Then
                        Call AddResourceToGroup(Map, X, Y, .ObjInfo.ObjIndex)
        
                        'Max resource qty
                        '.ObjInfo.TotalQty = ObjData(.ObjInfo.ObjIndex).MaxExtractedQuantity
                        .ObjInfo.PendingQty = ObjData(.ObjInfo.ObjIndex).MaxExtractedQuantity
                        .ObjInfo.Resources = ObjData(.ObjInfo.ObjIndex).Resources
                    End If
                    
                End If
                
                'Se fija si la posicion es valida para un npc de agua o tierra y la guarda por separado.
                PosType = LegalNpcSpawnPos(Map, X, Y)
                If PosType > 0 Then
                    ReDim Preserve MapInfo(Map).NpcSpawnPos(PosType - 1).Pos(0 To UBound(MapInfo(Map).NpcSpawnPos(PosType - 1).Pos) + 1)
                    MapInfo(Map).NpcSpawnPos(PosType - 1).Pos(UBound(MapInfo(Map).NpcSpawnPos(PosType - 1).Pos)).X = X
                    MapInfo(Map).NpcSpawnPos(PosType - 1).Pos(UBound(MapInfo(Map).NpcSpawnPos(PosType - 1).Pos)).Y = Y
                End If
            End With
        Next X
    Next Y

    Set Leer = New clsIniManager
    Call Leer.Initialize(MAPFl & ".dat")

    With MapInfo(Map)
        .Name = Leer.GetValue("Mapa" & Map, "Name")
        
        If Val(Leer.GetValue("Mapa" & Map, "NumMusic")) > 0 Then
            .NumMusic = Leer.GetValue("Mapa" & Map, "NumMusic")
        
            ReDim .Music(1 To .NumMusic) As String
        
            For I = 1 To .NumMusic
                .Music(I) = Leer.GetValue("Mapa" & Map, "MusicNum" & I)
            Next I
        End If

        .StartPos.Map = Val(ReadField(1, Leer.GetValue("Mapa" & Map, "StartPos"), Asc("-")))
        .StartPos.X = Val(ReadField(2, Leer.GetValue("Mapa" & Map, "StartPos"), Asc("-")))
        .StartPos.Y = Val(ReadField(3, Leer.GetValue("Mapa" & Map, "StartPos"), Asc("-")))
        
        .OnDeathGoTo.Map = Val(ReadField(1, Leer.GetValue("Mapa" & Map, "OnDeathGoTo"), Asc("-")))
        .OnDeathGoTo.X = Val(ReadField(2, Leer.GetValue("Mapa" & Map, "OnDeathGoTo"), Asc("-")))
        .OnDeathGoTo.Y = Val(ReadField(3, Leer.GetValue("Mapa" & Map, "OnDeathGoTo"), Asc("-")))
        
        .MagiaSinEfecto = Val(Leer.GetValue("Mapa" & Map, "MagiaSinEfecto"))
        .InviSinEfecto = Val(Leer.GetValue("Mapa" & Map, "InviSinEfecto"))
        .ResuSinEfecto = Val(Leer.GetValue("Mapa" & Map, "ResuSinEfecto"))
        .OcultarSinEfecto = Val(Leer.GetValue("Mapa" & Map, "OcultarSinEfecto"))
        .InvocarSinEfecto = Val(Leer.GetValue("Mapa" & Map, "InvocarSinEfecto"))
        .InmovilizarSinEfecto = Val(Leer.GetValue("Mapa" & Map, "InmovilizarSinEfecto"))
        .MismoBando = Val(Leer.GetValue("Mapa" & Map, "MismoBando"))
        
        .NoEncriptarMP = Val(Leer.GetValue("Mapa" & Map, "NoEncriptarMP"))

        .RoboNpcsPermitido = Val(Leer.GetValue("Mapa" & Map, "RoboNpcsPermitido"))
        .MapaTierra = Val(Leer.GetValue("Mapa" & Map, "MapaTierra"))
        
        If Val(Leer.GetValue("Mapa" & Map, "Pk")) = 1 Then
            .Pk = True
        Else
            .Pk = False
        End If
        
        .Terreno = TerrainZoneStringToByte(Leer.GetValue("Mapa" & Map, "Terreno"))
        .Zona = TerrainZoneStringToByte(Leer.GetValue("Mapa" & Map, "Zona"))
        .Restringir = RestrictStringToByte(Leer.GetValue("Mapa" & Map, "Restringir"))
        .BackUp = Val(Leer.GetValue("Mapa" & Map, "BACKUP"))
    End With
    
    ' If there are any Extractable Resource in the map, the we generate the empty slots needed for respawn
    Call GenerateEmptyResources(Map)
Exit Sub

errh:
    Call LogError("Error cargando mapa: " & Map & " - Pos: " & X & "," & Y & "." & Err.Description)

End Sub


Public Sub GenerateEmptyResources(ByVal Map As Long)
    Dim I As Integer
    Dim J As Integer
    Dim ResourcesToRemoveQty As Integer
    Dim MinToRemove As Integer
    Dim MaxToRemove As Integer
    Dim Profession As Integer
    Dim CanExtractInMap As Boolean
    
    With MapInfo(Map).MapResources
        For I = 1 To .ResourceGroupQty
            Profession = ObjData(.ResourceGroup(I).ObjNumber).ProfessionType
            CanExtractInMap = MapInfo(Map).Pk = True Or (MapInfo(Map).Pk = False And Professions(Profession).EnabledInSafeZone)
            
            ' If the profession is disabled in safe zones and the map is safe, then we skip this
            If .ResourceGroup(I).ResourceQty > 0 And CanExtractInMap Then
                

                ' How many resources do we need to remove?
                If .ResourceGroup(I).ResourceQty > 1 Then
                    MinToRemove = Int((.ResourceGroup(I).ResourceQty / 100) * Professions(Profession).MinRemovableResourcesPercent)
                    MaxToRemove = Int((.ResourceGroup(I).ResourceQty / 100) * Professions(Profession).MaxRemovableResourcesPercent)
                    
                    MinToRemove = IIf(MinToRemove > 0, MinToRemove, 1)
                    MaxToRemove = IIf(MaxToRemove > 0, MaxToRemove, 1)
                    
                    ResourcesToRemoveQty = RandomNumber(MinToRemove, MaxToRemove)
                Else
                    ResourcesToRemoveQty = 0
                End If
                
                Dim Finished As Boolean
                Dim CantRemoved As Integer
                Dim ElementToRemove As Integer
                Dim ElementRemoved As Boolean
                Dim X As Integer
                Dim Y As Integer
                
                Do While .ResourceGroup(I).EmptyResourceQty < ResourcesToRemoveQty
                    ElementToRemove = RandomNumber(1, .ResourceGroup(I).ResourceQty - CantRemoved)
                    X = .ResourceGroup(I).ResourceList(ElementToRemove).X
                    Y = .ResourceGroup(I).ResourceList(ElementToRemove).Y
                    
                    ' If we successfully removed the element, then mark it as exhausted.
                    If AddEmptyResourceToGroup(I, Map, X, Y) Then
                        MapData(Map, X, Y).ObjInfo.PendingQty = 0
                    End If
                Loop
            End If
        Next I
        
    End With
End Sub

Public Function ExhaustResourceFromGroup(ByVal ObjIndex As Integer, ByVal Map As Integer, ByVal X As Byte, ByVal Y As Byte) As Boolean
    Dim I As Integer
    
    For I = 1 To MapInfo(Map).MapResources.ResourceGroupQty
        If MapInfo(Map).MapResources.ResourceGroup(I).ObjNumber = ObjIndex Then
            Call AddEmptyResourceToGroup(I, Map, X, Y)
            ExhaustResourceFromGroup = True
            Exit For
        End If
    Next I
    
End Function


Public Function AddEmptyResourceToGroup(ByVal ResourceGroupIndex As Integer, ByVal Map As Integer, ByVal X As Byte, ByVal Y As Byte) As Boolean
    
On Error GoTo Errhandler:
    Dim I As Integer
    With MapInfo(Map).MapResources.ResourceGroup(ResourceGroupIndex)
    
        ' We need to check first if the element exists in the list.
        For I = 1 To .EmptyResourceQty
            ' Element exists, so return false
            If .EmptyResourcePositions(I).Map = Map And .EmptyResourcePositions(I).X = X And .EmptyResourcePositions(I).Y = Y Then
                AddEmptyResourceToGroup = False
                Exit Function
            End If
        Next I

        ReDim Preserve .EmptyResourcePositions(1 To .EmptyResourceQty + 1)
        .EmptyResourceQty = .EmptyResourceQty + 1
        
        ' Assign values to the new element
        .EmptyResourcePositions(.EmptyResourceQty).Map = Map
        .EmptyResourcePositions(.EmptyResourceQty).X = X
        .EmptyResourcePositions(.EmptyResourceQty).Y = Y

    End With
    
    AddEmptyResourceToGroup = True
    
    Exit Function
Errhandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AddEmptyResourceToGroup de FileIO")
    AddEmptyResourceToGroup = False
End Function

Public Sub AddResourceToGroup(ByVal Map As Integer, ByVal X As Byte, ByVal Y As Byte, ByVal ObjNumber As Integer)
    On Error GoTo Errhandler:

    Dim J As Integer
    Dim FoundGroup As Integer
    FoundGroup = 0
    
    ' If there's no groups, then we add this to avoid looping through an empty array
    If MapInfo(Map).MapResources.ResourceGroupQty = 0 Then
        ReDim MapInfo(Map).MapResources.ResourceGroup(1 To 1)
        MapInfo(Map).MapResources.ResourceGroupQty = 1
        
        
        With MapInfo(Map).MapResources.ResourceGroup(1)
            .ObjNumber = ObjNumber
            ReDim .ResourceList(1 To 1)
            .ResourceQty = .ResourceQty + 1
            
            ' Assign values to the new element
            .ResourceList(.ResourceQty).Map = Map
            .ResourceList(.ResourceQty).X = X
            .ResourceList(.ResourceQty).Y = Y
        End With
        Exit Sub
    End If

    ' Loop through all the groups to see if there's one group for the given obj number
    For J = 1 To MapInfo(Map).MapResources.ResourceGroupQty
        ' Found a group based on this object?
        If MapInfo(Map).MapResources.ResourceGroup(J).ObjNumber = ObjNumber Then
            FoundGroup = J
            'Call LogError("Found group: " & FoundGroup)
            Exit For
        End If
    Next J
    
    ' If no group has been found, then we create one and then we add the resource to the group
    If FoundGroup = 0 Then
        MapInfo(Map).MapResources.ResourceGroupQty = MapInfo(Map).MapResources.ResourceGroupQty + 1
        ReDim Preserve MapInfo(Map).MapResources.ResourceGroup(1 To MapInfo(Map).MapResources.ResourceGroupQty)
        'ReDim Preserve MapInfo(Map).EmptyResourceGoups(1 To MapInfo(Map).EmptyGroupsQty)
        
        'Call LogError("Group not found. Created group : " & MapInfo(Map).EmptyGroupsQty & " - Item:" & ObjResource & ", X:" & X & ", Y: " & Y)
        
        With MapInfo(Map).MapResources.ResourceGroup(MapInfo(Map).MapResources.ResourceGroupQty)
            .ObjNumber = ObjNumber
            ReDim .ResourceList(1 To 1)
            .ResourceQty = 1
            
            ' Assign values to the new element
            .ResourceList(.ResourceQty).Map = Map
            .ResourceList(.ResourceQty).X = X
            .ResourceList(.ResourceQty).Y = Y

        End With
        Exit Sub
    Else
    ' A group has been found, so we add the empty resoure position to the group.
        With MapInfo(Map).MapResources.ResourceGroup(FoundGroup)
            'Call LogError("Assigning to found group: " & FoundGroup & " - Item:" & ObjResource & ", X:" & X & ", Y: " & Y)
            ReDim Preserve .ResourceList(1 To .ResourceQty + 1)
            .ResourceQty = .ResourceQty + 1

            ' Assign values to the new element
            .ResourceList(.ResourceQty).Map = Map
            .ResourceList(.ResourceQty).X = X
            .ResourceList(.ResourceQty).Y = Y
        End With
    End If
    
    Exit Sub
    
Errhandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GroupResource de FileIO")
End Sub


Public Function LegalNpcSpawnPos(ByVal Map As Long, ByVal X As Byte, ByVal Y As Byte) As Byte
'***************************************************
'Author: Anagrama
'Last Modification: 07/01/2017
'Revisa si la posición es válida para el spawn de un npc de tierra o agua de forma diferenciada.
'Luego devuelve si es válida, si es de tierra o agua.
'***************************************************
On Error GoTo Errhandler
    Dim IsLegal As Boolean
    With MapData(Map, X, Y)
        IsLegal = LegalPos(Map, X, Y, False, True, True)
        IsLegal = IsLegal And (.Trigger <> eTrigger.POSINVALIDA)
        IsLegal = IsLegal And InMapBounds(Map, X, Y)
        If IsLegal = True Then
            LegalNpcSpawnPos = 1
            Exit Function
        End If
        IsLegal = LegalPos(Map, X, Y, True, False, True)
        IsLegal = IsLegal And (.Trigger <> eTrigger.POSINVALIDA)
        IsLegal = IsLegal And InMapBounds(Map, X, Y)
        If IsLegal = True Then
            LegalNpcSpawnPos = 2
            Exit Function
        End If
    End With
    
    Exit Function
    
Errhandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function LegalNpcSpawnPos de FileIO")
End Function

Sub LoadSini()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  
    IniPath = App.Path & "\"
    
    Dim Temporal As Long
    
    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando info de inicio del server."
    
    BootDelBackUp = Val(GetVar(IniPath & "Server.ini", "INIT", "IniciarDesdeBackUp"))
    
    'Misc
    #If EnableSecurity Then
        Call Security.SetServerIp(GetVar(IniPath & "Server.ini", "INIT", "ServerIp"))
    #End If
    
    Puerto = Val(GetVar(IniPath & "Server.ini", "INIT", "StartPort"))
    HideMe = Val(GetVar(IniPath & "Server.ini", "INIT", "Hide"))
    AllowMultiLogins = Val(GetVar(IniPath & "Server.ini", "INIT", "AllowMultiLogins"))
    IdleLimit = Val(GetVar(IniPath & "Server.ini", "INIT", "IdleLimit"))
    'Lee la version correcta del cliente
    ULTIMAVERSION = GetVar(IniPath & "Server.ini", "INIT", "Version")
    
    PuedeCrearPersonajes = Val(GetVar(IniPath & "Server.ini", "INIT", "PuedeCrearPersonajes"))
    ServerSoloGMs = Val(GetVar(IniPath & "Server.ini", "init", "ServerSoloGMs"))
    HappyHour = Val(GetVar(IniPath & "Server.ini", "init", "HappyHour"))
    
    lNumHappyDays = 0
    Dim lDay As Long
    For lDay = 1 To Val(GetVar(IniPath & "Server.ini", "init", "HappyDays"))
        lNumHappyDays = lNumHappyDays + 1
        HappyHourDays(lDay) = Val(GetVar(IniPath & "Server.ini", "init", "HappyDay" & lNumHappyDays))
    Next lDay

    ArmaduraImperial1 = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraImperial1"))
    ArmaduraImperial2 = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraImperial2"))
    ArmaduraImperial3 = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraImperial3"))
    TunicaMagoImperial = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaMagoImperial"))
    TunicaMagoImperialEnanos = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaMagoImperialEnanos"))
    ArmaduraCaos1 = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraCaos1"))
    ArmaduraCaos2 = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraCaos2"))
    ArmaduraCaos3 = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraCaos3"))
    TunicaMagoCaos = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaMagoCaos"))
    TunicaMagoCaosEnanos = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaMagoCaosEnanos"))
    
    VestimentaImperialHumano = Val(GetVar(IniPath & "Server.ini", "INIT", "VestimentaImperialHumano"))
    VestimentaImperialEnano = Val(GetVar(IniPath & "Server.ini", "INIT", "VestimentaImperialEnano"))
    TunicaConspicuaHumano = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaConspicuaHumano"))
    TunicaConspicuaEnano = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaConspicuaEnano"))
    ArmaduraNobilisimaHumano = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraNobilisimaHumano"))
    ArmaduraNobilisimaEnano = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraNobilisimaEnano"))
    ArmaduraGranSacerdote = Val(GetVar(IniPath & "Server.ini", "INIT", "ArmaduraGranSacerdote"))
    
    VestimentaLegionHumano = Val(GetVar(IniPath & "Server.ini", "INIT", "VestimentaLegionHumano"))
    VestimentaLegionEnano = Val(GetVar(IniPath & "Server.ini", "INIT", "VestimentaLegionEnano"))
    TunicaLobregaHumano = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaLobregaHumano"))
    TunicaLobregaEnano = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaLobregaEnano"))
    TunicaEgregiaHumano = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaEgregiaHumano"))
    TunicaEgregiaEnano = Val(GetVar(IniPath & "Server.ini", "INIT", "TunicaEgregiaEnano"))
    SacerdoteDemoniaco = Val(GetVar(IniPath & "Server.ini", "INIT", "SacerdoteDemoniaco"))
    
    MAPA_PRETORIANO = Val(GetVar(IniPath & "Server.ini", "INIT", "MapaPretoriano"))
    
    EnTesting = Val(GetVar(IniPath & "Server.ini", "INIT", "Testing"))
      
    RECORDusuarios = Val(GetVar(IniPath & "Server.ini", "INIT", "RECORD"))
      
    'Max users
    Temporal = Val(GetVar(IniPath & "Server.ini", "INIT", "MaxUsers"))
    If MaxUsers = 0 Then
        MaxUsers = Temporal
        ReDim UserList(1 To MaxUsers) As User
    End If
    
    With ServerConfiguration
    ' %%%%%%%%%%%%%%%% REMOTE SERVERS %%%%%%%%%%%%%%%%
        .ExternalTools.StateServer.Enabled = Val(GetVar(IniPath & "Server.ini", "REMOTESERVERS", "StateServerEnabled"))
        .ExternalTools.StateServer.ListenPort = CStr(GetVar(IniPath & "Server.ini", "REMOTESERVERS", "StateServerListenPort"))
        .ExternalTools.StateServer.ExePath = CStr(GetVar(IniPath & "Server.ini", "REMOTESERVERS", "StateServerExeFullPath"))
        
        .ExternalTools.ProxyServer.Enabled = Val(GetVar(IniPath & "Server.ini", "REMOTESERVERS", "ProxyServerEnabled"))
        .ExternalTools.ProxyServer.ListenPort = CStr(GetVar(IniPath & "Server.ini", "REMOTESERVERS", "ProxyServerListenPort"))
        .ExternalTools.ProxyServer.ExePath = CStr(GetVar(IniPath & "Server.ini", "REMOTESERVERS", "ProxyServerExeFullPath"))
        
        ' %%%%%%%%%%%%%%%% SESSIONS %%%%%%%%%%%%%%%%
        .Session.Lifetime = Val(GetVar(IniPath & "Server.ini", "ACCOUNTSESSIONS", "Lifetime"))
        .Session.MaxQuantity = Val(GetVar(IniPath & "Server.ini", "ACCOUNTSESSIONS", "MaxQuantity"))
        .Session.TokenSize = Val(GetVar(IniPath & "Server.ini", "ACCOUNTSESSIONS", "TokenSize"))
        
        ' %%%%%%%%%%%%%%%% RESOURCES PATHS %%%%%%%%%%%%%%%%
        .ResourcesPaths.Dats = CStr(GetVar(IniPath & "Server.ini", "RECURSOS", "Dats"))
        .ResourcesPaths.Maps = CStr(GetVar(IniPath & "Server.ini", "RECURSOS", "Maps"))
        .ResourcesPaths.WorldBackup = CStr(GetVar(IniPath & "Server.ini", "RECURSOS", "WorldBackup"))
        .ResourcesPaths.Logs = CStr(GetVar(IniPath & "Server.ini", "RECURSOS", "Logs"))
    End With
    
    
    If Not AreResourcesPathsSet Then
        'cannot load next data
        Exit Sub
    End If
    
    DatPath = ServerConfiguration.ResourcesPaths.Dats
    
    Ullathorpe.Map = GetVar(DatPath & "Ciudades.dat", "Ullathorpe", "Mapa")
    Ullathorpe.X = GetVar(DatPath & "Ciudades.dat", "Ullathorpe", "X")
    Ullathorpe.Y = GetVar(DatPath & "Ciudades.dat", "Ullathorpe", "Y")
    
    Nix.Map = GetVar(DatPath & "Ciudades.dat", "Nix", "Mapa")
    Nix.X = GetVar(DatPath & "Ciudades.dat", "Nix", "X")
    Nix.Y = GetVar(DatPath & "Ciudades.dat", "Nix", "Y")
    
    Banderbill.Map = GetVar(DatPath & "Ciudades.dat", "Banderbill", "Mapa")
    Banderbill.X = GetVar(DatPath & "Ciudades.dat", "Banderbill", "X")
    Banderbill.Y = GetVar(DatPath & "Ciudades.dat", "Banderbill", "Y")
    
    Lindos.Map = GetVar(DatPath & "Ciudades.dat", "Lindos", "Mapa")
    Lindos.X = GetVar(DatPath & "Ciudades.dat", "Lindos", "X")
    Lindos.Y = GetVar(DatPath & "Ciudades.dat", "Lindos", "Y")
    
    Arghal.Map = GetVar(DatPath & "Ciudades.dat", "Arghal", "Mapa")
    Arghal.X = GetVar(DatPath & "Ciudades.dat", "Arghal", "X")
    Arghal.Y = GetVar(DatPath & "Ciudades.dat", "Arghal", "Y")
    
    Arkhein.Map = GetVar(DatPath & "Ciudades.dat", "Arkhein", "Mapa")
    Arkhein.X = GetVar(DatPath & "Ciudades.dat", "Arkhein", "X")
    Arkhein.Y = GetVar(DatPath & "Ciudades.dat", "Arkhein", "Y")
    
    Nemahuak.Map = GetVar(DatPath & "Ciudades.dat", "Nemahuak", "Mapa")
    Nemahuak.X = GetVar(DatPath & "Ciudades.dat", "Nemahuak", "X")
    Nemahuak.Y = GetVar(DatPath & "Ciudades.dat", "Nemahuak", "Y")

    
    Ciudades(eCiudad.cUllathorpe) = Ullathorpe
    Ciudades(eCiudad.cNix) = Nix
    Ciudades(eCiudad.cBanderbill) = Banderbill
    Ciudades(eCiudad.cLindos) = Lindos
    Ciudades(eCiudad.cArghal) = Arghal
    Ciudades(eCiudad.cArkhein) = Arkhein
    
    ListaCiudades(eCiudad.cUllathorpe) = "Ullathorpe"
    ListaCiudades(eCiudad.cNix) = "Nix"
    ListaCiudades(eCiudad.cBanderbill) = "Banderbill"
    ListaCiudades(eCiudad.cLindos) = "Lindos"
    ListaCiudades(eCiudad.cArghal) = "Arghal"
    ListaCiudades(eCiudad.cArkhein) = "Arkhein"
    
    IdleOff = Val(GetVar(IniPath & "Server.ini", "INIT", "IdleOff"))
    
    Call MD5sCarga
    
    Set ConsultaPopular = New ConsultasPopulares
    Call ConsultaPopular.LoadData
    
#If EnableSecurity Then
    Encriptacion.StringValidacion = Encriptacion.ArmarStringValidacion
#End If

#If SeguridadTesteo Then
    Call CargarListaPermitidos
#End If

    ' Admins
    Call loadAdministrativeUsers
    
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadSini de FileIO.bas")
End Sub


Sub InitResourcesPaths()
On Error GoTo Errhandler

  frmResources.Show
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitResourcesPaths de FileIO.bas")
End Sub

Sub WriteVar(ByVal File As String, ByVal Main As String, ByVal Var As String, ByVal value As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'Escribe VAR en un archivo
'***************************************************
On Error GoTo Errhandler
  

writeprivateprofilestring Main, Var, value, File
    
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteVar de FileIO.bas")
End Sub

Sub SaveUser(ByVal UserIndex As Integer, ByVal UserFile As String, Optional ByVal SaveTimeOnline As Boolean = True)
'*************************************************
'Author: Unknown
'Last modified: 10/10/2010 (Pato)
'Saves the Users RECORDs
'23/01/2007 Pablo (ToxicWaste) - Agrego NivelIngreso, FechaIngreso, MatadosIngreso y NextRecompensa.
'11/19/2009: Pato - Save the EluSkills and ExpSkills
'12/01/2010: ZaMa - Los druidas pierden la inmunidad de ser atacados cuando pierden el efecto del mimetismo.
'10/10/2010: Pato - Saco el WriteVar e implemento la clase clsIniManager
'*************************************************

'On Error GoTo ErrHandler
'
'Dim Manager As clsIniManager
'Dim Existe As Boolean
'
'With UserList(UserIndex)
'
'    'ESTO TIENE QUE EVITAR ESE BUGAZO QUE NO SE POR QUE GRABA USUARIOS NULOS
'    'clase=0 es el error, porq el enum empieza de 1!!
'    If .clase = 0 Or .Stats.ELV = 0 Then
'        Call LogCriticEvent("Estoy intentando guardar un usuario nulo de nombre: " & .Name)
'        Exit Sub
'    End If
'
'    Set Manager = New clsIniManager
'
'    If FileExist(UserFile) Then
'        Call Manager.Initialize(UserFile)
'
'        If FileExist(UserFile & ".bk") Then Call Kill(UserFile & ".bk")
'        Name UserFile As UserFile & ".bk"
'
'        Existe = True
'    End If
'
'    If .flags.Mimetizado <> 0 Then
'        Call EndMimic(UserIndex, False, False)
'    End If
'
'    Dim LoopC As Integer
'
'
'    Call Manager.ChangeValue("FLAGS", "Muerto", CStr(.flags.Muerto))
'    Call Manager.ChangeValue("FLAGS", "Escondido", CStr(.flags.Escondido))
'    Call Manager.ChangeValue("FLAGS", "Hambre", CStr(.flags.Hambre))
'    Call Manager.ChangeValue("FLAGS", "Sed", CStr(.flags.Sed))
'    Call Manager.ChangeValue("FLAGS", "Desnudo", CStr(.flags.Desnudo))
'    Call Manager.ChangeValue("FLAGS", "Ban", CStr(.flags.Ban))
'    Call Manager.ChangeValue("FLAGS", "Navegando", CStr(.flags.Navegando))
'    Call Manager.ChangeValue("FLAGS", "Envenenado", CStr(.flags.Envenenado))
'    Call Manager.ChangeValue("FLAGS", "Paralizado", CStr(.flags.Paralizado))
'    'Matrix
'    Call Manager.ChangeValue("FLAGS", "LastMap", CStr(.flags.lastMap))
'
'    Call Manager.ChangeValue("CONSEJO", "PERTENECE", IIf(.flags.Privilegios And PlayerType.RoyalCouncil, "1", "0"))
'    Call Manager.ChangeValue("CONSEJO", "PERTENECECAOS", IIf(.flags.Privilegios And PlayerType.ChaosCouncil, "1", "0"))
'
'
'    Call Manager.ChangeValue("COUNTERS", "Pena", CStr(.Counters.Pena))
'
'    Call Manager.ChangeValue("FACCIONES", "EjercitoReal", CStr(.Faccion.ArmadaReal))
'    Call Manager.ChangeValue("FACCIONES", "EjercitoCaos", CStr(.Faccion.FuerzasCaos))
'    Call Manager.ChangeValue("FACCIONES", "CiudMatados", CStr(.Faccion.CiudadanosMatados))
'    Call Manager.ChangeValue("FACCIONES", "CrimMatados", CStr(.Faccion.CriminalesMatados))
'    Call Manager.ChangeValue("FACCIONES", "rArCaos", CStr(.Faccion.RecibioArmaduraCaos))
'    Call Manager.ChangeValue("FACCIONES", "rArReal", CStr(.Faccion.RecibioArmaduraReal))
'    Call Manager.ChangeValue("FACCIONES", "rExCaos", CStr(.Faccion.RecibioExpInicialCaos))
'    Call Manager.ChangeValue("FACCIONES", "rExReal", CStr(.Faccion.RecibioExpInicialReal))
'    Call Manager.ChangeValue("FACCIONES", "recCaos", CStr(.Faccion.RecompensasCaos))
'    Call Manager.ChangeValue("FACCIONES", "recReal", CStr(.Faccion.RecompensasReal))
'    Call Manager.ChangeValue("FACCIONES", "Reenlistadas", CStr(.Faccion.Reenlistadas))
'    Call Manager.ChangeValue("FACCIONES", "NivelIngreso", CStr(.Faccion.NivelIngreso))
'    Call Manager.ChangeValue("FACCIONES", "FechaIngreso", .Faccion.FechaIngreso)
'    Call Manager.ChangeValue("FACCIONES", "MatadosIngreso", CStr(.Faccion.MatadosIngreso))
'    Call Manager.ChangeValue("FACCIONES", "NextRecompensa", CStr(.Faccion.NextRecompensa))
'
'
'    '¿Fueron modificados los atributos del usuario?
'    If Not .flags.TomoPocion Then
'        For LoopC = 1 To UBound(.Stats.UserAtributos)
'            Call Manager.ChangeValue("ATRIBUTOS", "AT" & LoopC, CStr(.Stats.UserAtributos(LoopC)))
'        Next LoopC
'    Else
'        For LoopC = 1 To UBound(.Stats.UserAtributos)
'            '.Stats.UserAtributos(LoopC) = .Stats.UserAtributosBackUP(LoopC)
'            Call Manager.ChangeValue("ATRIBUTOS", "AT" & LoopC, CStr(.Stats.UserAtributosBackUP(LoopC)))
'        Next LoopC
'    End If
'
'    For LoopC = 1 To NUMSKILLS
'        Call Manager.ChangeValue("SKILLS", "ELUSK" & LoopC, CStr(.Stats.EluSkills(LoopC)))
'        Call Manager.ChangeValue("SKILLS", "EXPSK" & LoopC, CStr(.Stats.ExpSkills(LoopC)))
'    Next LoopC
'
'
'    Call Manager.ChangeValue("CONTACTO", "Email", .Email)
'
'    Call Manager.ChangeValue("INIT", "Genero", .Genero)
'    Call Manager.ChangeValue("INIT", "Raza", .raza)
'    Call Manager.ChangeValue("INIT", "Hogar", .Hogar)
'    Call Manager.ChangeValue("INIT", "Clase", .clase)
'    Call Manager.ChangeValue("INIT", "Desc", .desc)
'
'    Call Manager.ChangeValue("INIT", "Heading", CStr(.Char.heading))
'    Call Manager.ChangeValue("INIT", "Head", CStr(.OrigChar.head))
'
'    If .flags.Muerto = 0 Then
'        If .Char.body <> 0 Then
'            Call Manager.ChangeValue("INIT", "Body", CStr(.Char.body))
'        End If
'    End If
'
'    Call Manager.ChangeValue("INIT", "Arma", CStr(.Char.WeaponAnim))
'    Call Manager.ChangeValue("INIT", "Escudo", CStr(.Char.ShieldAnim))
'    Call Manager.ChangeValue("INIT", "Casco", CStr(.Char.CascoAnim))
'
'    Call SaveQuestStats(UserIndex, Manager)
'
'#If ConUpTime Then
'
'    If SaveTimeOnline Then
'        Dim TempDate As Date
'        TempDate = Now - .LogOnTime
'        .LogOnTime = Now
'        .UpTime = .UpTime + (Abs(Day(TempDate) - 30) * 24 * 3600) + Hour(TempDate) * 3600 + Minute(TempDate) * 60 + Second(TempDate)
'        .UpTime = .UpTime
'        Call Manager.ChangeValue("INIT", "UpTime", .UpTime)
'    End If
'#End If
'
'    'First time around?
'    If Manager.GetValue("INIT", "LastIP1") = vbNullString Then
'        Call Manager.ChangeValue("INIT", "LastIP1", .IP & " - " & Date & ":" & Time)
'    'Is it a different ip from last time?
'    ElseIf .IP <> Left$(Manager.GetValue("INIT", "LastIP1"), InStr(1, Manager.GetValue("INIT", "LastIP1"), " ") - 1) Then
'        Dim i As Integer
'        For i = 5 To 2 Step -1
'            Call Manager.ChangeValue("INIT", "LastIP" & i, Manager.GetValue("INIT", "LastIP" & CStr(i - 1)))
'        Next i
'        Call Manager.ChangeValue("INIT", "LastIP1", .IP & " - " & Date & ":" & Time)
'    'Same ip, just update the date
'    Else
'        Call Manager.ChangeValue("INIT", "LastIP1", .IP & " - " & Date & ":" & Time)
'    End If
'
'
'
'    Call Manager.ChangeValue("INIT", "Position", .Pos.Map & "-" & .Pos.X & "-" & .Pos.Y)
'
'
'    Call Manager.ChangeValue("STATS", "GLD", CStr(.Stats.GLD))
'    Call Manager.ChangeValue("STATS", "BANCO", CStr(.Stats.Banco))
'
'    Call Manager.ChangeValue("STATS", "MaxHP", CStr(.Stats.MaxHp))
'    Call Manager.ChangeValue("STATS", "MinHP", CStr(.Stats.MinHp))
'
'    Call Manager.ChangeValue("STATS", "MaxSTA", CStr(.Stats.MaxSta))
'    Call Manager.ChangeValue("STATS", "MinSTA", CStr(.Stats.MinSta))
'
'    Call Manager.ChangeValue("STATS", "MaxMAN", CStr(.Stats.MaxMAN))
'    Call Manager.ChangeValue("STATS", "MinMAN", CStr(.Stats.MinMAN))
'
'    Call Manager.ChangeValue("STATS", "MaxHIT", CStr(.Stats.MaxHit))
'    Call Manager.ChangeValue("STATS", "MinHIT", CStr(.Stats.MinHit))
'
'    Call Manager.ChangeValue("STATS", "MaxAGU", CStr(.Stats.MaxAGU))
'    Call Manager.ChangeValue("STATS", "MinAGU", CStr(.Stats.MinAGU))
'
'    Call Manager.ChangeValue("STATS", "MaxHAM", CStr(.Stats.MaxHam))
'    Call Manager.ChangeValue("STATS", "MinHAM", CStr(.Stats.MinHam))
'
'    Call Manager.ChangeValue("STATS", "SkillPtsLibres", CStr(.Stats.SkillPts))
'
'    Call Manager.ChangeValue("STATS", "EXP", CStr(.Stats.Exp))
'    Call Manager.ChangeValue("STATS", "ELV", CStr(.Stats.ELV))
'
'
'    Call Manager.ChangeValue("STATS", "ELU", CStr(.Stats.ELU))
'    Call Manager.ChangeValue("MUERTES", "UserMuertes", CStr(.Stats.UsuariosMatados))
'    'Call Manager.ChangeValue( "MUERTES", "CrimMuertes", CStr(.Stats.CriminalesMatados))
'    Call Manager.ChangeValue("MUERTES", "NpcsMuertes", CStr(.Stats.NPCsMuertos))
'    Call Manager.ChangeValue("STATS", "PlayerPoints", CStr(.Stats.PlayerPoints))
'
'    '[KEVIN]----------------------------------------------------------------------------
'    '*******************************************************************************************
'    Call Manager.ChangeValue("BancoInventory", "CantidadItems", Val(.BancoInvent.NroItems))
'    Dim loopd As Integer
'    For loopd = 1 To MAX_BANCOINVENTORY_SLOTS
'        Call Manager.ChangeValue("BancoInventory", "Obj" & loopd, .BancoInvent.Object(loopd).ObjIndex & "-" & .BancoInvent.Object(loopd).Amount)
'    Next loopd
'    '*******************************************************************************************
'    '[/KEVIN]-----------
'
'    'Save Inv
'    Call Manager.ChangeValue("Inventory", "CantidadItems", Val(.Invent.NroItems))
'
'    For LoopC = 1 To MAX_INVENTORY_SLOTS
'        Call Manager.ChangeValue("Inventory", "Obj" & LoopC, .Invent.Object(LoopC).ObjIndex & "-" & .Invent.Object(LoopC).Amount & "-" & .Invent.Object(LoopC).Equipped)
'    Next LoopC
'
'    Call Manager.ChangeValue("Inventory", "WeaponEqpSlot", CStr(.Invent.WeaponEqpSlot))
'    Call Manager.ChangeValue("Inventory", "ArmourEqpSlot", CStr(.Invent.ArmourEqpSlot))
'    Call Manager.ChangeValue("Inventory", "CascoEqpSlot", CStr(.Invent.CascoEqpSlot))
'    Call Manager.ChangeValue("Inventory", "EscudoEqpSlot", CStr(.Invent.EscudoEqpSlot))
'    Call Manager.ChangeValue("Inventory", "BarcoSlot", CStr(.Invent.BarcoSlot))
'    Call Manager.ChangeValue("Inventory", "MunicionSlot", CStr(.Invent.MunicionEqpSlot))
'    Call Manager.ChangeValue("Inventory", "MochilaSlot", CStr(.Invent.MochilaEqpSlot))
'    '/Nacho
'
'    Call Manager.ChangeValue("Inventory", "AnilloSlot", CStr(.Invent.AnilloEqpSlot))
'
'
'    'Reputacion
'    Call Manager.ChangeValue("REP", "Asesino", CStr(.Reputacion.AsesinoRep))
'    Call Manager.ChangeValue("REP", "Bandido", CStr(.Reputacion.BandidoRep))
'    Call Manager.ChangeValue("REP", "Burguesia", CStr(.Reputacion.BurguesRep))
'    Call Manager.ChangeValue("REP", "Ladrones", CStr(.Reputacion.LadronesRep))
'    Call Manager.ChangeValue("REP", "Nobles", CStr(.Reputacion.NobleRep))
'    Call Manager.ChangeValue("REP", "Plebe", CStr(.Reputacion.PlebeRep))
'
'    Dim L As Long
'    L = (-.Reputacion.AsesinoRep) + _
'        (-.Reputacion.BandidoRep) + _
'        .Reputacion.BurguesRep + _
'        (-.Reputacion.LadronesRep) + _
'        .Reputacion.NobleRep + _
'        .Reputacion.PlebeRep
'    L = L / 6
'    Call Manager.ChangeValue("REP", "Promedio", CStr(L))
'
'    Dim cad As String
'
'    For LoopC = 1 To MAXUSERHECHIZOS
'        cad = .Stats.UserHechizos(LoopC)
'        Call Manager.ChangeValue("HECHIZOS", "H" & LoopC, cad)
'    Next
'
'    Dim NroMascotas As Long
'    NroMascotas = .NroMascotas
'
'    For LoopC = 1 To MAXMASCOTAS
'        ' Mascota valida?
'        If .MascotasIndex(LoopC) > 0 Then
'            ' Nos aseguramos que la criatura no fue invocada
'            If Npclist(.MascotasIndex(LoopC)).Contadores.TiempoExistencia = 0 Then
'                cad = .MascotasType(LoopC)
'            Else 'Si fue invocada no la guardamos
'                cad = "0"
'                NroMascotas = NroMascotas - 1
'            End If
'            Call Manager.ChangeValue("MASCOTAS", "MAS" & LoopC, cad)
'        Else
'            cad = .MascotasType(LoopC)
'            Call Manager.ChangeValue("MASCOTAS", "MAS" & LoopC, cad)
'        End If
'
'    Next
'
'    Call Manager.ChangeValue("MASCOTAS", "NroMascotas", CStr(NroMascotas))
'
'    'Guarda los mensajes privados del usuario.
'    Call GuardarMensajes(UserIndex, Manager)
'
'    'Devuelve el head de muerto
'    If .flags.Muerto = 1 Then
'        .Char.head = iCabezaMuerto
'    End If
'End With
'
'Call Manager.DumpFile(UserFile)
'
'Set Manager = Nothing
'
'If Existe Then Call Kill(UserFile & ".bk")
'
'Exit Sub
'
'ErrHandler:
'Call LogError("Error en SaveUser")
'Set Manager = Nothing


End Sub

Function criminal(ByVal UserIndex As Integer) As Boolean
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    Dim L As Long
    
    With UserList(UserIndex).Reputacion
        L = (-.AsesinoRep) + _
            (-.BandidoRep) + _
            .BurguesRep + _
            (-.LadronesRep) + _
            .NobleRep + _
            .PlebeRep
        L = L / 6
        criminal = (L < 0)
    End With

  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function criminal de FileIO.bas")
End Function

Sub BackUPnPc(ByVal NpcIndex As Integer, ByVal hFile As Integer)
'***************************************************
'Author: Unknown
'Last Modification: 10/09/2010
'10/09/2010 - Pato: Optimice el BackUp de NPCs
'13/07/2016: Anagrama - Ahora guarda el escudo, casco y arma del npc.
'***************************************************
On Error GoTo Errhandler
  

    Dim LoopC As Integer
    
    Print #hFile, "[NPC" & Npclist(NpcIndex).Numero & "]"
    
    With Npclist(NpcIndex)
        'General
        Print #hFile, "Name=" & .Name
        Print #hFile, "Desc=" & .desc
        Print #hFile, "Head=" & Val(.Char.head)
        Print #hFile, "Body=" & Val(.Char.body)
        Print #hFile, "Heading=" & Val(.Char.heading)
        Print #hFile, "Movement=" & Val(.Movement)
        Print #hFile, "Attackable=" & Val(.Attackable)
        Print #hFile, "Comercia=" & Val(.Comercia)
        Print #hFile, "TipoItems=" & Val(.TipoItems)
        Print #hFile, "Hostil=" & Val(.Hostile)
        Print #hFile, "GiveEXP=" & Val(.GiveEXP)
        Print #hFile, "GiveGLD=" & Val(.GiveGLD)
        Print #hFile, "InvReSpawn=" & Val(.InvReSpawn)
        Print #hFile, "NpcType=" & Val(.NPCtype)
        Print #hFile, "EquippedWeapon=" & Val(.Char.WeaponAnim)
        Print #hFile, "EquippedShield=" & Val(.Char.ShieldAnim)
        Print #hFile, "EquippedHelmet=" & Val(.Char.CascoAnim)
        
        'Stats
        Print #hFile, "Alineacion=" & Val(.Stats.Alineacion)
        Print #hFile, "DEF=" & Val(.Stats.def)
        Print #hFile, "MaxHit=" & Val(.Stats.MaxHit)
        Print #hFile, "MaxHp=" & Val(.Stats.MaxHp)
        Print #hFile, "MinHit=" & Val(.Stats.MinHit)
        Print #hFile, "MinHp=" & Val(.Stats.MinHp)
        
        'Flags
        Print #hFile, "ReSpawn=" & Val(.flags.Respawn)
        Print #hFile, "BackUp=" & Val(.flags.BackUp)
        Print #hFile, "Domable=" & Val(.flags.Domable)
        
        'Inventario
        Print #hFile, "NroItems=" & Val(.Invent.NroItems)
        If .Invent.NroItems > 0 Then
           For LoopC = 1 To .Invent.NroItems
                Print #hFile, "Obj" & LoopC & "=" & .Invent.Object(LoopC).ObjIndex & "-" & .Invent.Object(LoopC).Amount
           Next LoopC
        End If
        
        Print #hFile, ""
    End With

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub BackUPnPc de FileIO.bas")
End Sub

Sub CargarNpcBackUp(ByVal NpcIndex As Integer, ByVal NpcNumber As Integer)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    'Status
    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando backup Npc"
    
    Dim npcfile As String
    
    'If NpcNumber > 499 Then
    '    npcfile = DatPath & "bkNPCs-HOSTILES.dat"
    'Else
        npcfile = DatPath & "bkNPCs.dat"
    'End If
    
    With Npclist(NpcIndex)
    
        .Numero = NpcNumber
        .Name = GetVar(npcfile, "NPC" & NpcNumber, "Name")
        .desc = GetVar(npcfile, "NPC" & NpcNumber, "Desc")
        .Movement = Val(GetVar(npcfile, "NPC" & NpcNumber, "Movement"))
        .NPCtype = Val(GetVar(npcfile, "NPC" & NpcNumber, "NpcType"))
        
        .Char.body = Val(GetVar(npcfile, "NPC" & NpcNumber, "Body"))
        .Char.head = Val(GetVar(npcfile, "NPC" & NpcNumber, "Head"))
        .Char.heading = Val(GetVar(npcfile, "NPC" & NpcNumber, "Heading"))
        
        .Char.ShieldAnim = Val(GetVar(npcfile, "NPC" & NpcNumber, "EquippedShield"))
        .Char.CascoAnim = Val(GetVar(npcfile, "NPC" & NpcNumber, "EquippedHelmet"))
        .Char.WeaponAnim = Val(GetVar(npcfile, "NPC" & NpcNumber, "EquippedWeapon"))
        
        .Attackable = Val(GetVar(npcfile, "NPC" & NpcNumber, "Attackable"))
        .Comercia = Val(GetVar(npcfile, "NPC" & NpcNumber, "Comercia"))
        .Hostile = Val(GetVar(npcfile, "NPC" & NpcNumber, "Hostile"))
        .GiveEXP = Val(GetVar(npcfile, "NPC" & NpcNumber, "GiveEXP"))
        
        
        .GiveGLD = Val(GetVar(npcfile, "NPC" & NpcNumber, "GiveGLD"))
        
        .InvReSpawn = Val(GetVar(npcfile, "NPC" & NpcNumber, "InvReSpawn"))
        
        .Stats.MaxHp = Val(GetVar(npcfile, "NPC" & NpcNumber, "MaxHP"))
        .Stats.MinHp = Val(GetVar(npcfile, "NPC" & NpcNumber, "MinHP"))
        .Stats.MaxHit = Val(GetVar(npcfile, "NPC" & NpcNumber, "MaxHIT"))
        .Stats.MinHit = Val(GetVar(npcfile, "NPC" & NpcNumber, "MinHIT"))
        .Stats.def = Val(GetVar(npcfile, "NPC" & NpcNumber, "DEF"))
        .Stats.Alineacion = Val(GetVar(npcfile, "NPC" & NpcNumber, "Alineacion"))
        
        
        
        Dim LoopC As Integer
        Dim ln As String
        .Invent.NroItems = Val(GetVar(npcfile, "NPC" & NpcNumber, "NROITEMS"))
        If .Invent.NroItems > 0 Then
            For LoopC = 1 To MAX_INVENTORY_SLOTS
                ln = GetVar(npcfile, "NPC" & NpcNumber, "Obj" & LoopC)
                .Invent.Object(LoopC).ObjIndex = Val(ReadField(1, ln, 45))
                .Invent.Object(LoopC).Amount = Val(ReadField(2, ln, 45))
               
            Next LoopC
        Else
            For LoopC = 1 To MAX_INVENTORY_SLOTS
                .Invent.Object(LoopC).ObjIndex = 0
                .Invent.Object(LoopC).Amount = 0
            Next LoopC
        End If
        
        .NroDrops = Val(GetVar(npcfile, "NPC" & NpcNumber, "NRODROPS"))
        If .NroDrops > 0 Then
            ReDim .Drop(1 To .NroDrops) As tDrops
            For LoopC = 1 To .NroDrops
                ln = GetVar(npcfile, "NPC" & NpcNumber, "Drop" & LoopC)
                .Drop(LoopC).DropIndex = Val(ReadField(1, ln, 45))
                .Drop(LoopC).Probabilidad = Val(ReadField(2, ln, 45))
                .Drop(LoopC).NoExcluyente = Val(ReadField(3, ln, 45))
            Next LoopC
        End If
        
        .flags.NPCActive = True
        .flags.Respawn = Val(GetVar(npcfile, "NPC" & NpcNumber, "ReSpawn"))
        .flags.BackUp = Val(GetVar(npcfile, "NPC" & NpcNumber, "BackUp"))
        .flags.Domable = Val(GetVar(npcfile, "NPC" & NpcNumber, "Domable"))
        .flags.RespawnOrigPos = Val(GetVar(npcfile, "NPC" & NpcNumber, "OrigPos"))
        .flags.DistanciaMaxima = Val(GetVar(npcfile, "NPC" & NpcNumber, "DistanciaMaxima"))
        
        'Tipo de items con los que comercia
        .TipoItems = Val(GetVar(npcfile, "NPC" & NpcNumber, "TipoItems"))
    End With

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarNpcBackUp de FileIO.bas")
End Sub

Public Sub LogBan(ByRef BannedName As String, ByRef Baneador As String, ByRef Motivo As String)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  
    Dim UserId As Long
    UserId = GetUserID(BannedName)
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogBan de FileIO.bas")
End Sub

Public Sub CargaApuestas()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    Apuestas.Ganancias = Val(GetVar(DatPath & "apuestas.dat", "Main", "Ganancias"))
    Apuestas.Perdidas = Val(GetVar(DatPath & "apuestas.dat", "Main", "Perdidas"))
    Apuestas.Jugadas = Val(GetVar(DatPath & "apuestas.dat", "Main", "Jugadas"))

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargaApuestas de FileIO.bas")
End Sub

Public Sub generateMatrix()
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

    Dim I As Integer
    Dim J As Integer
    
    ReDim distanceToCities(1 To NumMaps) As HomeDistance
    
    For J = 1 To NUMCIUDADES
        For I = 1 To NumMaps
            distanceToCities(I).distanceToCity(J) = -1
        Next I
    Next J
    
    For J = 1 To NUMCIUDADES
        For I = 1 To 4
            Select Case I
                Case eHeading.NORTH
                    Call setDistance(getLimit(Ciudades(J).Map, eHeading.NORTH), J, I, 0, 1)
                Case eHeading.EAST
                    Call setDistance(getLimit(Ciudades(J).Map, eHeading.EAST), J, I, 1, 0)
                Case eHeading.SOUTH
                    Call setDistance(getLimit(Ciudades(J).Map, eHeading.SOUTH), J, I, 0, 1)
                Case eHeading.WEST
                    Call setDistance(getLimit(Ciudades(J).Map, eHeading.WEST), J, I, -1, 0)
            End Select
        Next I
    Next J

  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub generateMatrix de FileIO.bas")
End Sub

Public Sub setDistance(ByVal mapa As Integer, ByVal city As Byte, ByVal side As Integer, Optional ByVal X As Integer = 0, Optional ByVal Y As Integer = 0)
'***************************************************
'Author: Unknown
'Last Modification: -
'
'***************************************************
On Error GoTo Errhandler
  

Dim I As Integer
Dim lim As Integer

If mapa <= 0 Or mapa > NumMaps Then Exit Sub

If distanceToCities(mapa).distanceToCity(city) >= 0 Then Exit Sub

If mapa = Ciudades(city).Map Then
    distanceToCities(mapa).distanceToCity(city) = 0
Else
    distanceToCities(mapa).distanceToCity(city) = Abs(X) + Abs(Y)
End If

For I = 1 To 4
    lim = getLimit(mapa, I)
    If lim > 0 Then
        Select Case I
            Case eHeading.NORTH
                Call setDistance(lim, city, I, X, Y + 1)
            Case eHeading.EAST
                Call setDistance(lim, city, I, X + 1, Y)
            Case eHeading.SOUTH
                Call setDistance(lim, city, I, X, Y - 1)
            Case eHeading.WEST
                Call setDistance(lim, city, I, X - 1, Y)
        End Select
    End If
Next I
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub setDistance de FileIO.bas")
End Sub

Public Function getLimit(ByVal mapa As Integer, ByVal side As Byte) As Integer
'***************************************************
'Author: Budi
'Last Modification: 31/01/2010
'Retrieves the limit in the given side in the given map.
'TODO: This should be set in the .inf map file.
'***************************************************
On Error GoTo Errhandler
  
Dim X As Long
Dim Y As Long

If mapa <= 0 Then Exit Function

For X = 15 To 87
    For Y = 0 To 3
        Select Case side
            Case eHeading.NORTH
                getLimit = MapData(mapa, X, 7 + Y).TileExit.Map
            Case eHeading.EAST
                getLimit = MapData(mapa, 92 - Y, X).TileExit.Map
            Case eHeading.SOUTH
                getLimit = MapData(mapa, X, 94 - Y).TileExit.Map
            Case eHeading.WEST
                getLimit = MapData(mapa, 9 + Y, X).TileExit.Map
        End Select
        If getLimit > 0 Then Exit Function
    Next Y
Next X
  
  Exit Function
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getLimit de FileIO.bas")
End Function


Public Sub LoadArmadurasFaccion()
'***************************************************
'Author: ZaMa
'Last Modification: 15/04/2010
'
'***************************************************
On Error GoTo Errhandler
  
    Dim ClassIndex As Long
    
    Dim ArmaduraIndex As Integer
    
    
    For ClassIndex = 1 To NUMCLASES
    
        ' Defensa minima para armadas altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMinArmyAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Armada(eTipoDefArmors.ieBaja) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Armada(eTipoDefArmors.ieBaja) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Armada(eTipoDefArmors.ieBaja) = ArmaduraIndex
        
        ' Defensa minima para armadas bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMinArmyBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Armada(eTipoDefArmors.ieBaja) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Armada(eTipoDefArmors.ieBaja) = ArmaduraIndex
        
        ' Defensa minima para caos altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMinCaosAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Caos(eTipoDefArmors.ieBaja) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Caos(eTipoDefArmors.ieBaja) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Caos(eTipoDefArmors.ieBaja) = ArmaduraIndex
        
        ' Defensa minima para caos bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMinCaosBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Caos(eTipoDefArmors.ieBaja) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Caos(eTipoDefArmors.ieBaja) = ArmaduraIndex
    
    
        ' Defensa media para armadas altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMedArmyAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Armada(eTipoDefArmors.ieMedia) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Armada(eTipoDefArmors.ieMedia) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Armada(eTipoDefArmors.ieMedia) = ArmaduraIndex
        
        ' Defensa media para armadas bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMedArmyBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Armada(eTipoDefArmors.ieMedia) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Armada(eTipoDefArmors.ieMedia) = ArmaduraIndex
        
        ' Defensa media para caos altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMedCaosAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Caos(eTipoDefArmors.ieMedia) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Caos(eTipoDefArmors.ieMedia) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Caos(eTipoDefArmors.ieMedia) = ArmaduraIndex
        
        ' Defensa media para caos bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMedCaosBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Caos(eTipoDefArmors.ieMedia) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Caos(eTipoDefArmors.ieMedia) = ArmaduraIndex
    
    
        ' Defensa alta para armadas altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefAltaArmyAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Armada(eTipoDefArmors.ieAlta) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Armada(eTipoDefArmors.ieAlta) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Armada(eTipoDefArmors.ieAlta) = ArmaduraIndex
        
        ' Defensa alta para armadas bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefAltaArmyBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Armada(eTipoDefArmors.ieAlta) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Armada(eTipoDefArmors.ieAlta) = ArmaduraIndex
        
        ' Defensa alta para caos altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefAltaCaosAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Caos(eTipoDefArmors.ieAlta) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Caos(eTipoDefArmors.ieAlta) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Caos(eTipoDefArmors.ieAlta) = ArmaduraIndex
        
        ' Defensa alta para caos bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefAltaCaosBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Caos(eTipoDefArmors.ieAlta) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Caos(eTipoDefArmors.ieAlta) = ArmaduraIndex
    
        ' Defensa máxima para armadas altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMaxArmyAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Armada(eTipoDefArmors.ieMax) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Armada(eTipoDefArmors.ieMax) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Armada(eTipoDefArmors.ieMax) = ArmaduraIndex
        
        ' Defensa máxima para armadas bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMaxArmyBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Armada(eTipoDefArmors.ieMax) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Armada(eTipoDefArmors.ieMax) = ArmaduraIndex
        
        ' Defensa máxima para caos altos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMaxCaosAlto"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Drow).Caos(eTipoDefArmors.ieMax) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Elfo).Caos(eTipoDefArmors.ieMax) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Humano).Caos(eTipoDefArmors.ieMax) = ArmaduraIndex
        
        ' Defensa máxima para caos bajos
        ArmaduraIndex = Val(GetVar(DatPath & "ArmadurasFaccionarias.dat", "CLASE" & ClassIndex, "DefMaxCaosBajo"))
        
        ArmadurasFaccion(ClassIndex, eRaza.Enano).Caos(eTipoDefArmors.ieMax) = ArmaduraIndex
        ArmadurasFaccion(ClassIndex, eRaza.Gnomo).Caos(eTipoDefArmors.ieMax) = ArmaduraIndex

    Next ClassIndex
    
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadArmadurasFaccion de FileIO.bas")
End Sub

Public Sub LoadAnimations()
'***************************************************
'Author: ZaMa
'Last Modification: 11/06/2011
'
'***************************************************
On Error GoTo Errhandler
  
    AnimHogar(eHeading.NORTH) = 44
    AnimHogar(eHeading.EAST) = 45
    AnimHogar(eHeading.SOUTH) = 46
    AnimHogar(eHeading.WEST) = 47
    
    AnimHogarNavegando(eHeading.NORTH) = 48
    AnimHogarNavegando(eHeading.EAST) = 49
    AnimHogarNavegando(eHeading.SOUTH) = 50
    AnimHogarNavegando(eHeading.WEST) = 51
  
  Exit Sub
  
Errhandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadAnimations de FileIO.bas")
End Sub

Sub LoadClasses()
'***************************************************
On Error GoTo Errhandler

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando clases."
    
    '*****************************************************************
    'Carga la lista de objetos
    '*****************************************************************
    Dim Index As Integer
    Dim J As Integer
    Dim X As Integer
    Dim Leer As clsIniManager
    Dim ClassesQty As Integer
    Set Leer = New clsIniManager
    
    Call Leer.Initialize(DatPath & "Classes.dat")
    
    
    ClassesQty = Val(Leer.GetValue("INIT", "Classes"))
    
    frmCargando.cargar.min = 0
    frmCargando.cargar.Max = ClassesQty
    frmCargando.cargar.value = 0
    
    
    ReDim Preserve Classes(1 To ClassesQty) As eTypeClassConfiguration
    
    
    Dim StartingItem As String
    For Index = 1 To ClassesQty

        With Classes(Index)
            .Name = Leer.GetValue("CLASS" & Index, "Name")
            .Enabled = Val(Leer.GetValue("CLASS" & Index, "Enabled"))
            
            .StartingItemsQty = Val(Leer.GetValue("CLASS" & Index, "StartingItems"))
            .StartingSpellsQty = Val(Leer.GetValue("CLASS" & Index, "StartingSpells"))
            
            If .StartingItemsQty > 0 Then
                ReDim Preserve .StartingItems(1 To .StartingItemsQty) As eTypeClassStartingItem
                For J = 1 To .StartingItemsQty
                    StartingItem = Leer.GetValue("CLASS" & Index, "StartingItem" & J)
                
                    .StartingItems(J).ItemNumber = CInt(Val(ReadField(1, StartingItem, 45)))
                    .StartingItems(J).Quantity = CInt(Val(ReadField(2, StartingItem, 45)))
                    .StartingItems(J).Equipped = CByte(Val(ReadField(3, StartingItem, 45)))
                Next J
            End If
            
            If .StartingSpellsQty > 0 Then
                ReDim Preserve .StartingSpells(1 To .StartingSpellsQty) As Integer
                For J = 1 To .StartingSpellsQty
                    .StartingSpells(J) = CInt(Leer.GetValue("CLASS" & Index, "StartingSpell" & J))
                Next J
            End If
            
            .ClassMods.DistanceDmgReduction = Val(Leer.GetValue("CLASS" & Index, "DistanceDmgReduction"))
            .ClassMods.DistanceDamageReductionStart = CByte(Val(Leer.GetValue("CLASS" & Index, "DistanceDamageReductionStart")))
            
            .ClassMods.StabChance = Val(Leer.GetValue("CLASS" & Index, "StabChance"))
            .ClassMods.StabDamageMultiplier = CDbl(Val(Leer.GetValue("CLASS" & Index, "StabDamageMultiplier")))
            
            .ClassMods.ManaPerLevelMultiplier = CDbl(Val(Leer.GetValue("CLASS" & Index, "ManaPerLevelMultiplier")))
            .ClassMods.ManaStarterMultiplier = CDbl(Val(Leer.GetValue("CLASS" & Index, "ManaStarterMultiplier")))
            
            .ClassMods.HealthPerLevelMin = CByte(Val(Leer.GetValue("CLASS" & Index, "HealthPerLevelMin")))
            .ClassMods.HealthPerLevelMax = CByte(Val(Leer.GetValue("CLASS" & Index, "HealthPerLevelMax")))
            
            .ClassMods.StaminaStarter = CInt(Val(Leer.GetValue("CLASS" & Index, "StaminaStarter")))
            .ClassMods.StaminaPerLevel = CInt(Val(Leer.GetValue("CLASS" & Index, "StaminaPerLevel")))
                        
            .ClassMods.SkillsStarter = CInt(Val(Leer.GetValue("CLASS" & Index, "SkillsStarter")))
            .ClassMods.SkillsPerLevel = CInt(Val(Leer.GetValue("CLASS" & Index, "SkillsPerLevel")))
            
            .ClassMods.MagicDamageBonus = CInt(Val(Leer.GetValue("CLASS" & Index, "MagicDamageBonus")))
            .ClassMods.MagicCastPower = CInt(Val(Leer.GetValue("CLASS" & Index, "MagicCastPower")))
            
            .ClassMods.MaxInvokedPets = CInt(Val(Leer.GetValue("CLASS" & Index, "MaxInvokedPets")))
            .ClassMods.MaxTammedPets = CInt(Val(Leer.GetValue("CLASS" & Index, "MaxTammedPets")))
            .ClassMods.MaxActivePets = CInt(Val(Leer.GetValue("CLASS" & Index, "MaxActivePets")))
            
            ' This are the same mods that were previously stored in Balance.dat
            .ClassMods.Evasion = CDbl(Val(Leer.GetValue("CLASS" & Index, "Evasion")))
            .ClassMods.AtaqueArmas = CDbl(Val(Leer.GetValue("CLASS" & Index, "WeaponAttackMod")))
            .ClassMods.AtaqueProyectiles = CDbl(Val(Leer.GetValue("CLASS" & Index, "ProjectileAttackMod")))
            .ClassMods.AtaqueWrestling = CDbl(Val(Leer.GetValue("CLASS" & Index, "WrestlingAttackMod")))
            .ClassMods.PhysicalDamage = CDbl(Val(Leer.GetValue("CLASS" & Index, "PhyisicalDamageMod ")))
            
            
            .ClassMods.DamageWeapons = CDbl(Val(Leer.GetValue("CLASS" & Index, "WeaponDamageMod")))
            .ClassMods.DamageProjectiles = CDbl(Val(Leer.GetValue("CLASS" & Index, "ProjectileDamageMod")))
            .ClassMods.DamageWrestling = CDbl(Val(Leer.GetValue("CLASS" & Index, "WrestlingDamageMod")))
            
            .ClassMods.Escudo = CDbl(Val(Leer.GetValue("CLASS" & Index, "ShieldMod")))
            .ClassMods.Taming = CDbl(Val(Leer.GetValue("CLASS" & Index, "TamingMod")))
            .ClassMods.Work = CDbl(Val(Leer.GetValue("CLASS" & Index, "WorkMod")))
            
            ' Get the racial mods for this class.
            ReDim .RaceMods(1 To UBound(ListaRazas))
            For J = 1 To UBound(ListaRazas)
                .RaceMods(J).StartingHealth = CInt(Val(Leer.GetValue("CLASS" & Index, "Race" & ListaRazas(J) & "_StartingHealth")))
                .RaceMods(J).HealthPerLevelMin = CInt(Val(Leer.GetValue("CLASS" & Index, "Race" & ListaRazas(J) & "_HealthPerLevelMin")))
                .RaceMods(J).HealthPerLevelMax = CInt(Val(Leer.GetValue("CLASS" & Index, "Race" & ListaRazas(J) & "_HealthPerLevelMax")))
                
                ReDim .RaceMods(J).ExtraHealthAtLevel(1 To ConstantesBalance.MaxLvl)
                
                ' Now we can configure different bonuses to the health on different levels. This way we can give the character extra health
                ' when reaching certain levels
                For X = 1 To ConstantesBalance.MaxLvl
                    .RaceMods(J).ExtraHealthAtLevel(X) = CInt(Val(Leer.GetValue("CLASS" & Index, "Race" & ListaRazas(J) & "_ExtraHealthForLevel" & X)))
                Next X
            Next J
            
            ' Masteries assigned to the class
            .MasteryGroupsQty = CInt(Val(Leer.GetValue("CLASS" & Index, "MasteryGroups")))
            
            If .MasteryGroupsQty > 0 Then
                ReDim .MasteryGroups(1 To .MasteryGroupsQty)

                Dim UnsplitMasteries As String
                Dim SplitMasteries() As String
                
                For X = 1 To .MasteryGroupsQty
                    
                    UnsplitMasteries = Leer.GetValue("CLASS" & Index, "MasteryGroup" & X)
                    
                    If UnsplitMasteries <> vbNullString Then
                        
                        SplitMasteries = Split(UnsplitMasteries, "-")
                        .MasteryGroups(X).MasteriesQty = UBound(SplitMasteries) + 1
                        ReDim .MasteryGroups(X).Masteries(1 To .MasteryGroups(X).MasteriesQty)
                        
                        For J = 1 To .MasteryGroups(X).MasteriesQty
                            .MasteryGroups(X).Masteries(J) = CInt(SplitMasteries(J - 1))
                        Next J
                    
                    Else
                        .MasteryGroups(X).MasteriesQty = 0
                    End If
                
                Next X
            
            End If
            
        End With
        
        frmCargando.cargar.value = frmCargando.cargar.value + 1
    Next Index
    
    
    Set Leer = Nothing

    Exit Sub

Errhandler:
    MsgBox "error cargando clase " & Index & ": " & Err.Number & ": " & Err.Description

End Sub

Public Function AreResourcesPathsSet() As Boolean
    With ServerConfiguration.ResourcesPaths
        If Not FileExist(.Dats, vbDirectory) Or Trim(.Dats) = "" Then
            AreResourcesPathsSet = False
            Exit Function
        End If
         If Not FileExist(.Maps, vbDirectory) Or Trim(.Maps) = "" Then
            AreResourcesPathsSet = False
            Exit Function
        End If
        If Not FileExist(.Logs, vbDirectory) Or Trim(.Logs) = "" Then
            AreResourcesPathsSet = False
            Exit Function
        End If
        If Not FileExist(.WorldBackup, vbDirectory) Or Trim(.WorldBackup) = "" Then
            AreResourcesPathsSet = False
            Exit Function
        End If
    End With
        
    AreResourcesPathsSet = True
    Exit Function
End Function

Public Sub LoadMasteries()
    On Error GoTo Errhandler

    If frmMain.Visible Then frmMain.txStatus.Caption = "Cargando maestrías."
    
    Dim Index As Integer
    Dim J As Integer
    Dim Leer As clsIniManager
    Set Leer = New clsIniManager
    
    Call Leer.Initialize(ServerConfiguration.ResourcesPaths.Dats & "Masteries.dat")
    
    
    MasteriesQty = Val(Leer.GetValue("INIT", "Masteries"))
    
    If MasteriesQty = 0 Then
        Exit Sub
    End If
    
    frmCargando.cargar.min = 0
    frmCargando.cargar.Max = MasteriesQty
    frmCargando.cargar.value = 0
        
    ReDim Preserve Masteries(1 To MasteriesQty)
        
    Dim StartingItem As String
    For Index = 1 To MasteriesQty
    
        With Masteries(Index)
            .ID = Index
            .Name = Leer.GetValue("MASTERY" & Index, "Name")
            .Description = Leer.GetValue("MASTERY" & Index, "Description")
            .Enabled = Val(Leer.GetValue("MASTERY" & Index, "Enabled"))
                        
            .GoldRequired = Val(Leer.GetValue("MASTERY" & Index, "GoldRequired"))
            .PointsRequired = Val(Leer.GetValue("MASTERY" & Index, "PointsRequired"))
            .MasteryRequired = Val(Leer.GetValue("MASTERY" & Index, "MasteryRequired"))
            
            ' Additive masteries.
            .MagicSpellDamageLeechPerc = Val(Leer.GetValue("MASTERY" & Index, "MagicSpellDamageLeechPerc"))
            .MagicSpellManaConversionPerc = Val(Leer.GetValue("MASTERY" & Index, "MagicSpellManaConversionPerc"))

            .AddTamingPoints = Val(Leer.GetValue("MASTERY" & Index, "AddTamingPoints"))
                                    
            ' Masteries that impacts based on a list of criterias
            Dim TempValue As Integer
            Dim X As Integer
                                                    
            ' CanDissarmWithItem list calculation
            .CanDissarmWithItemQty = Val(Leer.GetValue("MASTERY" & Index, "CanDissarmWithItemQty"))
            If .CanDissarmWithItemQty > 0 Then
                ReDim Preserve .CanDissarmWithItem(1 To .CanDissarmWithItemQty)
                For X = 1 To .CanDissarmWithItemQty
                    .CanDissarmWithItem(X) = Val(Leer.GetValue("MASTERY" & Index, "CanDissarmWithItem" & X))
                Next X
            End If
            
            ' -==== Finished masteries ====-
            .EnableBerserkWhileSailing = CBool(Val(Leer.GetValue("MASTERY" & Index, "EnableBerserkWhileSailing")))
            .AddMagicLifeLeechPerc = Val(Leer.GetValue("MASTERY" & Index, "AddMagicLifeLeechPerc"))
            .AddMagicCastPower = Val(Leer.GetValue("MASTERY" & Index, "AddMagicCastPower"))
			.AddInviMinDuration = GetGameTimerCycles(Val(Leer.GetValue("MASTERY" & index, "AddInviMinDuration")))
            .AddInviMaxDuration = GetGameTimerCycles(Val(Leer.GetValue("MASTERY" & index, "AddInviMaxDuration")))
            .AddStabChanceWhenInviPerc = Val(Leer.GetValue("MASTERY" & Index, "AddStabChanceWhenInviPerc"))
            .AddBackstabDamageBonusPerc = Val(Leer.GetValue("MASTERY" & Index, "AddBackstabDamageBonusPerc"))
            
            .AddMaxHealth = Val(Leer.GetValue("MASTERY" & Index, "AddMaxHealth"))
            .AddMaxMana = Val(Leer.GetValue("MASTERY" & Index, "AddMaxMana"))
            .AddMaxManaPerc = Val(Leer.GetValue("MASTERY" & Index, "AddMaxManaPerc"))
            
            .AddBaseWeaponDamagePercent = Val(Leer.GetValue("MASTERY" & Index, "AddBaseWeaponDamagePercent"))
            .AddBaseWrestlingDamagePercent = Val(Leer.GetValue("MASTERY" & Index, "AddBaseWrestlingDamagePercent"))
            .AddBaseRangedDamagePercent = Val(Leer.GetValue("MASTERY" & Index, "AddBaseRangedDamagePercent"))
            .AddBaseMagicDamagePercent = Val(Leer.GetValue("MASTERY" & Index, "AddBaseMagicDamagePercent"))
            .AddEnergyRegeneration = Val(Leer.GetValue("MASTERY" & Index, "AddEnergyRegeneration"))
            .AddExtraHitChance = Val(Leer.GetValue("MASTERY" & Index, "AddExtraHitChance"))
            
            
            Dim TmpValues() As String
            
            ' BypassProhibitedClasses list calculation
            .BypassProhibitedClassesQty = Val(Leer.GetValue("MASTERY" & Index, "BypassProhibitedClassesQty"))
            If .BypassProhibitedClassesQty > 0 Then
                ReDim Preserve .BypassProhibitedClassesObjs(1 To .BypassProhibitedClassesQty)
                For X = 1 To .BypassProhibitedClassesQty
                    .BypassProhibitedClassesObjs(X) = Val(Leer.GetValue("MASTERY" & Index, "BypassProhibitedClassesObj" & X))
                Next X
            End If
            
            ' Mana Cost Reduction for spells
            .SpellManaCostReductionQty = Val(Leer.GetValue("MASTERY" & Index, "SpellManaCostReductionQty"))
            If .SpellManaCostReductionQty > 0 Then
                ReDim Preserve .SpellManaCostReduction(1 To .SpellManaCostReductionQty)
                For X = 1 To .SpellManaCostReductionQty
                    ' Format of this property value is SpellNumber-PercentOfManaReduction
                    TmpValues = Split(Leer.GetValue("MASTERY" & Index, "SpellManaCostReduction" & X), "-")
                    
                    .SpellManaCostReduction(X).Spell = CInt(TmpValues(0))
                    .SpellManaCostReduction(X).ValuePercent = CInt(TmpValues(1))
                Next X
            End If
            
            ' MagicBonusForSpell list calculation
            .MagicBonusForSpellQty = Val(Leer.GetValue("MASTERY" & Index, "MagicBonusForSpellQty"))
            If .MagicBonusForSpellQty > 0 Then
                ReDim Preserve .MagicBonusForSpell(1 To .MagicBonusForSpellQty)
                For X = 1 To .MagicBonusForSpellQty
                    ' Format of this property value is SpellNumber-PercentOfManaReduction
                    TmpValues = Split(Leer.GetValue("MASTERY" & Index, "MagicBonusForSpell" & X), "-")
                    
                    .MagicBonusForSpell(X).Spell = CInt(TmpValues(0))
                    .MagicBonusForSpell(X).ValuePercent = CInt(TmpValues(1))
                Next X
            End If
            
            ' ImmunityToSpell list calculation
            .ImmunityToSpellQty = Val(Leer.GetValue("MASTERY" & Index, "ImmunityToSpellQty"))
            If .ImmunityToSpellQty > 0 Then
                ReDim Preserve .ImmunityToSpell(1 To .ImmunityToSpellQty)
                For X = 1 To .ImmunityToSpellQty
                    .ImmunityToSpell(X) = CInt(Leer.GetValue("MASTERY" & Index, "ImmunityToSpell" & X))
                Next X
            End If
             
        
             ' -==== / Finished masteries ====-
        End With

        frmCargando.cargar.value = frmCargando.cargar.value + 1
    Next Index
    
    
    Set Leer = Nothing

    Exit Sub

Errhandler:
    MsgBox "Error cargando maestria " & Index & ": " & Err.Number & ": " & Err.Description
End Sub

