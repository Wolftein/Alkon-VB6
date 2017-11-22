Attribute VB_Name = "Mod_General"
'Argentum Online 0.11.6
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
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

Public iplst As String

Public bFogata As Boolean

Public bLluvia() As Byte ' Array para determinar si

Public LastDragDrop As clsGraphicalInventory

'debemos mostrar la animacion de la lluvia

Private lFrameTimer As Long

Public Function DirGraficos() As String
On Error GoTo ErrHandler
  
    DirGraficos = App.path & "\" & Config_Inicio.DirGraficos & "\"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DirGraficos de General.bas")
End Function

Public Function DirInterfaces() As String
On Error GoTo ErrHandler
  
    DirInterfaces = App.path & "\" & Config_Inicio.DirGraficos & "\Interfaces\"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DirInterfaces de General.bas")
End Function

Public Function DirSound() As String
On Error GoTo ErrHandler
  
    DirSound = App.path & "\" & Config_Inicio.DirSonidos & "\"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DirSound de General.bas")
End Function

Public Function DirMidi() As String
On Error GoTo ErrHandler
  
    DirMidi = App.path & "\" & Config_Inicio.DirMusica & "\"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DirMidi de General.bas")
End Function

Public Function DirMapas() As String
On Error GoTo ErrHandler
  
    DirMapas = App.path & "\" & Config_Inicio.DirMapas & "\"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DirMapas de General.bas")
End Function

Public Function DirExtras() As String
On Error GoTo ErrHandler
  
    DirExtras = App.path & "\EXTRAS\"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function DirExtras de General.bas")
End Function

Public Function RandomNumber(ByVal LowerBound As Long, ByVal UpperBound As Long) As Long
    'Initialize randomizer
On Error GoTo ErrHandler
  
    Randomize Timer
    
    'Generate random number
    RandomNumber = (UpperBound - LowerBound) * Rnd + LowerBound
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function RandomNumber de General.bas")
End Function

Public Function GetRawName(ByRef sName As String) As String
'***************************************************
'Author: ZaMa
'Last Modify Date: 13/01/2010
'Last Modified By: -
'Returns the char name without the clan name (if it has it).
'***************************************************
On Error GoTo ErrHandler
  

    Dim Pos As Integer
    
    Pos = InStr(1, sName, "<")
    
    If Pos > 0 Then
        GetRawName = Trim$(Left$(sName, Pos - 1))
    Else
        GetRawName = sName
    End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetRawName de General.bas")
End Function

Sub CargarAnimArmas()
On Error GoTo ErrHandler
  
On Error Resume Next

    Dim loopc As Long
    Dim arch As String
    
    arch = App.path & "\init\" & "armas.dat"
    
    NumWeaponAnims = Val(GetVar(arch, "INIT", "NumArmas"))
    
    ReDim WeaponAnimData(1 To NumWeaponAnims) As WeaponAnimData
    
    For loopc = 1 To NumWeaponAnims
        InitGrh WeaponAnimData(loopc).WeaponWalk(1), Val(GetVar(arch, "ARMA" & loopc, "Dir1")), 0
        InitGrh WeaponAnimData(loopc).WeaponWalk(2), Val(GetVar(arch, "ARMA" & loopc, "Dir2")), 0
        InitGrh WeaponAnimData(loopc).WeaponWalk(3), Val(GetVar(arch, "ARMA" & loopc, "Dir3")), 0
        InitGrh WeaponAnimData(loopc).WeaponWalk(4), Val(GetVar(arch, "ARMA" & loopc, "Dir4")), 0
    Next loopc
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarAnimArmas de General.bas")
End Sub
Sub CargarDialogos()
On Error GoTo ErrHandler
  
On Error Resume Next
'***************************************************
'Author: Juan Dalmasso (CHOTS)
'Last Modify Date: 11/06/2011
'***************************************************
Dim archivoC As String
    
    archivoC = App.path & "\init\dialogos.dat"
    
    If Not FileExist(archivoC, vbArchive) Then
'TODO : Si hay que reinstalar, porque no cierra???
        Call MsgBox("ERROR: no se ha podido cargar los diálogos. Falta el archivo dialogos.dat, reinstale el juego", vbCritical + vbOKOnly)
        Exit Sub
    End If
    
    Dim I As Byte
    
    For I = 1 To MAXCOLORESDIALOGOS
        ColoresDialogos(I).r = CByte(GetVar(archivoC, CStr(I), "R"))
        ColoresDialogos(I).g = CByte(GetVar(archivoC, CStr(I), "G"))
        ColoresDialogos(I).b = CByte(GetVar(archivoC, CStr(I), "B"))
    Next I
    

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarDialogos de General.bas")
End Sub
Sub CargarColores()
On Error GoTo ErrHandler
  
On Error Resume Next
    Dim archivoC As String
    
    archivoC = App.path & "\init\colores.dat"
    
    If Not FileExist(archivoC, vbArchive) Then
'TODO : Si hay que reinstalar, porque no cierra???
        Call MsgBox("ERROR: no se ha podido cargar los colores. Falta el archivo colores.dat, reinstale el juego", vbCritical + vbOKOnly)
        Exit Sub
    End If
    
    Dim I As Long
    
    For I = 0 To 48 '49 y 50 reservados para ciudadano y criminal
        ColoresPJ(I).r = CByte(GetVar(archivoC, CStr(I), "R"))
        ColoresPJ(I).g = CByte(GetVar(archivoC, CStr(I), "G"))
        ColoresPJ(I).b = CByte(GetVar(archivoC, CStr(I), "B"))
    Next I
    
    ' Crimi
    ColoresPJ(50).r = CByte(GetVar(archivoC, "CR", "R"))
    ColoresPJ(50).g = CByte(GetVar(archivoC, "CR", "G"))
    ColoresPJ(50).b = CByte(GetVar(archivoC, "CR", "B"))
    
    ' Ciuda
    ColoresPJ(49).r = CByte(GetVar(archivoC, "CI", "R"))
    ColoresPJ(49).g = CByte(GetVar(archivoC, "CI", "G"))
    ColoresPJ(49).b = CByte(GetVar(archivoC, "CI", "B"))
    
    ' Atacable
    ColoresPJ(48).r = CByte(GetVar(archivoC, "AT", "R"))
    ColoresPJ(48).g = CByte(GetVar(archivoC, "AT", "G"))
    ColoresPJ(48).b = CByte(GetVar(archivoC, "AT", "B"))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarColores de General.bas")
End Sub

#If SeguridadAlkon Then
Sub InitMI()
On Error GoTo ErrHandler
  
    Dim alternativos As Integer
    Dim CualMITemp As Integer
    
    alternativos = RandomNumber(1, 7368)
    
    Do
        CualMITemp = RandomNumber(1, 1233)
    Loop While CualMITemp = CualMI

    Set MI(CualMITemp) = New clsManagerInvisibles
    Call MI(CualMITemp).Inicializar(alternativos, 10000)
    
    If CualMI <> 0 Then
        Call MI(CualMITemp).CopyFrom(MI(CualMI))
        Set MI(CualMI) = Nothing
    End If
    CualMI = CualMITemp
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitMI de General.bas")
End Sub
#End If

Sub CargarAnimEscudos()
On Error GoTo ErrHandler
  
On Error Resume Next

    Dim loopc As Long
    Dim arch As String
    
    arch = App.path & "\init\" & "escudos.dat"
    
    NumEscudosAnims = Val(GetVar(arch, "INIT", "NumEscudos"))
    
    ReDim ShieldAnimData(1 To NumEscudosAnims) As ShieldAnimData
    
    For loopc = 1 To NumEscudosAnims
        InitGrh ShieldAnimData(loopc).ShieldWalk(1), Val(GetVar(arch, "ESC" & loopc, "Dir1")), 0
        InitGrh ShieldAnimData(loopc).ShieldWalk(2), Val(GetVar(arch, "ESC" & loopc, "Dir2")), 0
        InitGrh ShieldAnimData(loopc).ShieldWalk(3), Val(GetVar(arch, "ESC" & loopc, "Dir3")), 0
        InitGrh ShieldAnimData(loopc).ShieldWalk(4), Val(GetVar(arch, "ESC" & loopc, "Dir4")), 0
    Next loopc
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarAnimEscudos de General.bas")
End Sub

Sub AddtoRichTextBox(ByRef RichTextBox As RichTextBox, ByVal text As String, _
    Optional ByVal red As Integer = -1, Optional ByVal green As Integer, _
    Optional ByVal blue As Integer, Optional ByVal bold As Boolean = False, _
    Optional ByVal italic As Boolean = False, Optional ByVal bCrLf As Boolean = True, _
    Optional ByVal eeMessageType As eMessageType = eMessageType.None)
'******************************************
'Adds text to a Richtext box at the bottom.
'Automatically scrolls to new text.
'Text box MUST be multiline and have a 3D
'apperance!
'Pablo (ToxicWaste) 01/26/2007 : Now the list refeshes properly.
'Juan Martín Sotuyo Dodero (Maraxus) 03/29/2007 : Replaced ToxicWaste's code for extra performance.
'08/02/12 (D'Artagnan) - Multiple consoles.
'******************************************
On Error GoTo ErrHandler
  

On Error Resume Next

    With RichTextBox
    
        If .Name <> frmMain.RecTxt(0).Name Then
            If Len(.text) > 1000 Then
                'Get rid of first line
                .SelStart = InStr(1, .text, vbCrLf) + 1
                .SelLength = Len(.text) - .SelStart + 2
                .TextRTF = .SelRTF
            End If
                    
            .SelStart = Len(.text)
            .SelLength = 0
            .SelBold = bold
            .SelItalic = italic
                    
            If Not red = -1 Then .SelColor = RGB(red, green, blue)
                    
            If bCrLf And Len(.text) > 0 Then text = vbCrLf & text
            .SelText = text
            .Refresh
        Else
            
            ' Always to General
            Call AddtoConsole(frmMain.RecTxt(eConsoleType.General), text, red, green, blue, bold, italic, bCrLf)
            Call frmMain.NewMessageMainTab(eConsoleType.General)
            
            ' Determine which console to write in
            Dim vbConsoles(eConsoleType.Last - 1) As Boolean
                
            Select Case eeMessageType
                
                Case eMessageType.Info, eMessageType.m_MOTD
                    vbConsoles(eConsoleType.Custom) = (InfoMsg = 1)
                    
                Case eMessageType.Admin
                    vbConsoles(eConsoleType.Acciones) = True
                    vbConsoles(eConsoleType.Agrupaciones) = True
                    vbConsoles(eConsoleType.Custom) = (AdminMsg = 1)
                
                Case eMessageType.Party
                    vbConsoles(eConsoleType.Agrupaciones) = True
                    vbConsoles(eConsoleType.Custom) = (PartyMsg = 1)
                
                Case eMessageType.Guild
                    vbConsoles(eConsoleType.Agrupaciones) = True
                    vbConsoles(eConsoleType.Custom) = (GuildMsg = 1)
                    
                Case eMessageType.combate
                    vbConsoles(eConsoleType.Acciones) = True
                    vbConsoles(eConsoleType.Custom) = (CombateMsg = 1)
                    
                Case eMessageType.Trabajo
                    vbConsoles(eConsoleType.Acciones) = True
                    vbConsoles(eConsoleType.Custom) = (TrabajoMsg = 1)
                    
                Case eMessageType.Friends
                    vbConsoles(eConsoleType.Custom) = (AmigosMsg = 1)
                    vbConsoles(eConsoleType.Friends) = True
            End Select
            
            Dim Index As Long
            For Index = 1 To eConsoleType.Last - 1 ' Ignore general
                If vbConsoles(Index) Then
                    Call AddtoConsole(frmMain.RecTxt(Index), text, red, green, blue, bold, italic, bCrLf)
                    Call frmMain.NewMessageMainTab(Index)
             '       frmMain.RecTxt(Index).Refresh
                End If
            Next Index
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddtoRichTextBox de General.bas")
End Sub

Sub AddtoConsole(ByRef RichTextBox As RichTextBox, ByVal text As String, Optional ByVal red As Integer = -1, Optional ByVal green As Integer, Optional ByVal blue As Integer, Optional ByVal bold As Boolean = False, Optional ByVal italic As Boolean = False, Optional ByVal bCrLf As Boolean = True)
'******************************************
'Author: D'Artagnan
'Auxiliar sub for adding console messages
'******************************************
On Error GoTo ErrHandler
  
    With RichTextBox
        If Len(.text) > 1000 Then
            'Get rid of first line
            .SelStart = InStr(1, .text, vbCrLf) + 1
            .SelLength = Len(.text) - .SelStart + 2
            .TextRTF = .SelRTF
        End If
        
        .SelStart = Len(.text)
        .SelLength = 0
        .SelBold = bold
        .SelItalic = italic
        
        If Not red = -1 Then .SelColor = RGB(red, green, blue)
        
        If bCrLf And Len(.text) > 0 Then text = vbCrLf & text
        .SelText = text
        
        RichTextBox.Refresh
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AddtoConsole de General.bas")
End Sub

'TODO : Never was sure this is really necessary....
'TODO : 08/03/2006 - (AlejoLp) Esto hay que volarlo...
Public Sub RefreshAllChars()
'*****************************************************************
'Goes through the charlist and replots all the characters on the map
'Used to make sure everyone is visible
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim loopc As Long
    
    For loopc = 1 To LastChar
        If charlist(loopc).active = 1 Then
            MapData(charlist(loopc).Pos.x, charlist(loopc).Pos.y).CharIndex = loopc
        End If
    Next loopc
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RefreshAllChars de General.bas")
End Sub

Sub SaveGameini()
    'Grabamos los datos del usuario en el Game.ini
On Error GoTo ErrHandler
  
    Config_Inicio.Name = "BetaTester"
    Config_Inicio.Password = "DammLamers"
    Config_Inicio.Puerto = UserPort
    
    Call EscribirGameIni(Config_Inicio)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveGameini de General.bas")
End Sub

Function AsciiValidos(ByRef cad As String) As Boolean
On Error GoTo ErrHandler
  
    Dim car As Byte
    Dim I As Long
    Dim J As Long
    
    cad = LCase$(cad)
    
    
    For I = 1 To Len(cad)
        AsciiValidos = False
        car = Asc(mid$(cad, I, 1))
        If ((car >= 97 And car <= 122)) Or (car = 32) Or (car = 46) Or (car = 44) Or (car = 59) Then
            AsciiValidos = True
        Else
            For J = 1 To Len(CAR_ESPECIALES)
                If car = Asc(mid$(CAR_ESPECIALES, J, 1)) Then
                    AsciiValidos = True
                    Exit For
                End If
            Next J
        End If
        If Not AsciiValidos Then Exit Function
    Next I
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AsciiValidos de General.bas")
End Function

Function CheckUserData() As Boolean
    'Validamos los datos del user
On Error GoTo ErrHandler
  
    Dim loopc As Long
    Dim CharAscii As Integer
        
    If UserPassword = "" Then
        MsgBox ("Ingrese un password.")
        Exit Function
    End If
    
    For loopc = 1 To Len(UserPassword)
        CharAscii = Asc(mid$(UserPassword, loopc, 1))
        If Not LegalCharacter(CharAscii, False) Then
            MsgBox ("Password inválido. El caracter " & Chr$(CharAscii) & " no está permitido.")
            Exit Function
        End If
    Next loopc
    
    If UserName = "" Then
        MsgBox ("Ingrese un nombre de personaje.")
        Exit Function
    End If
    
    If Len(UserName) > 30 Then
        MsgBox ("El nombre debe tener menos de 30 letras.")
        Exit Function
    End If
    
    For loopc = 1 To Len(UserName)
        CharAscii = Asc(mid$(UserName, loopc, 1))
        If Not LegalCharacter(CharAscii, True) Then
            MsgBox ("Nombre inválido. El caractér " & Chr$(CharAscii) & " no está permitido.")
            Exit Function
        End If
    Next loopc
    
    CheckUserData = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CheckUserData de General.bas")
End Function

Sub UnloadAllForms()
On Error GoTo ErrHandler
  
On Error Resume Next

#If SeguridadAlkon Then
    Call UnprotectForm
#End If

    Dim mifrm As Form
    
    For Each mifrm In Forms
        Unload mifrm
    Next
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UnloadAllForms de General.bas")
End Sub

Function LegalCharacter(ByVal KeyAscii As Integer, ByVal inLogin As Boolean) As Boolean
'*****************************************************************
'Only allow characters that are Win 95 filename compatible
'*****************************************************************
On Error GoTo ErrHandler
  
Dim I As Long

    'if backspace allow
    If KeyAscii = 8 Then
        LegalCharacter = True
        Exit Function
    End If
    
    'Only allow space, numbers, letters and special characters
    If KeyAscii < 32 Or KeyAscii = 44 Then
        Exit Function
    End If
    
    If KeyAscii > 126 Then
        If inLogin Then 'Está chequeando un logueo
            For I = 1 To Len(CAR_ESPECIALES)
                If KeyAscii = Asc(mid$(CAR_ESPECIALES, I, 1)) Then
                    LegalCharacter = True
                    Exit Function
                End If
            Next I
            Exit Function
        Else
            Exit Function
        End If
    End If
    
    'Check for bad special characters in between
    If KeyAscii = 34 Or KeyAscii = 42 Or KeyAscii = 47 Or KeyAscii = 58 Or KeyAscii = 60 Or KeyAscii = 62 Or KeyAscii = 63 Or KeyAscii = 92 Or KeyAscii = 124 Then
        Exit Function
    End If
    
    'else everything is cool
    LegalCharacter = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function LegalCharacter de General.bas")
End Function

Sub SetConnected()
'*****************************************************************
'Sets the client to "Connect" mode
'*****************************************************************
    'Set Connected
On Error GoTo ErrHandler
  
    Connected = True
    
    Call SaveGameini
    
#If SeguridadAlkon Then
    'Unprotect character creation form
    Call UnprotectForm
#End If
    
    'Unload the connect form
    Unload frmCrearPersonaje
    Unload frmAccount
    Unload frmConnect
    
    frmMain.lblName.Caption = UserName
    'Load main form
    frmMain.Visible = True
    
    Call frmMain.ControlSM(eSMType.mSpells, False)
    Call frmMain.ControlSM(eSMType.mWork, False)
    Call frmMain.ControlSM(eSMType.mPets, True)
    
    FPSFLAG = True
#If SeguridadAlkon Then
    'Protect the main form
    Call ProtectForm(frmMain)
#End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetConnected de General.bas")
End Sub

Sub CargarTip()
On Error GoTo ErrHandler
  
    Dim N As Integer
    N = RandomNumber(1, UBound(Tips))
    
    frmtip.tip.Caption = Tips(N)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CargarTip de General.bas")
End Sub

Sub MoveTo(ByVal Direccion As E_Heading)
'***************************************************
'Author: Alejandro Santos (AlejoLp)
'Last Modify Date: 06/28/2008
'Last Modified By: Lucas Tavolaro Ortiz (Tavo)
' 06/03/2006: AlejoLp - Elimine las funciones Move[NSWE] y las converti a esta
' 12/08/2007: Tavo    - Si el usuario esta paralizado no se puede mover.
' 06/28/2008: NicoNZ - Saqué lo que impedía que si el usuario estaba paralizado se ejecute el sub.
'***************************************************
On Error GoTo ErrHandler
  
    Dim LegalOk As Boolean
    
    If Cartel Then Cartel = False
    
    Select Case Direccion
        Case E_Heading.NORTH
            LegalOk = MoveToLegalPos(UserPos.x, UserPos.y - 1)
        Case E_Heading.EAST
            LegalOk = MoveToLegalPos(UserPos.x + 1, UserPos.y)
        Case E_Heading.SOUTH
            LegalOk = MoveToLegalPos(UserPos.x, UserPos.y + 1)
        Case E_Heading.WEST
            LegalOk = MoveToLegalPos(UserPos.x - 1, UserPos.y)
    End Select
    
    If LegalOk And Not UserParalizado Then
        ' Hide user menu if showing any
        If DisplayingMenu <> 0 Then frmMain.HideMenu
    
        Call WriteWalk(Direccion)
        If Not UserDescansar And Not UserMeditar Then
            MoveCharbyHead UserCharIndex, Direccion
            MoveScreen Direccion
        End If
    Else
        If charlist(UserCharIndex).Heading <> Direccion Then
            If UserMeditar = False Then
                Call WriteChangeHeading(Direccion)
            End If
        End If
    End If
    
    If frmMain.macrotrabajo.Enabled Then Call frmMain.DesactivarMacroTrabajo
    
    ' Update 3D sounds!
    Call Audio.MoveListener(UserPos.x, UserPos.y)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MoveTo de General.bas")
End Sub

Sub RandomMove()
'***************************************************
'Author: Alejandro Santos (AlejoLp)
'Last Modify Date: 06/03/2006
' 06/03/2006: AlejoLp - Ahora utiliza la funcion MoveTo
'***************************************************
On Error GoTo ErrHandler
  
    Call MoveTo(RandomNumber(NORTH, WEST))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RandomMove de General.bas")
End Sub

Private Sub CheckKeys()
'*****************************************************************
'Checks keys and respond
'*****************************************************************
On Error GoTo ErrHandler
  
    Static LastMovement As Long
    
    'No input allowed while Argentum is not the active window and Autorun is disabled
    If Not Application.IsAppActive() And Not Autorun_Activado Then Exit Sub
       
    ' Form main visible?
    If Not frmMain.Visible Then Exit Sub
       
    'No walking when in commerce or banking.
    If Comerciando Then Exit Sub
    
    'No walking while writting in the forum.
    If MirandoForo Then Exit Sub
    
    'If game is paused, abort movement.
    If pausa Then Exit Sub
    
    'TODO: Debería informarle por consola?
    If Traveling Then Exit Sub

    'Control movement interval (this enforces the 1 step loss when meditating / resting client-side)
    If GetTickCount - LastMovement > 56 Then
        LastMovement = GetTickCount
    Else
        Exit Sub
    End If
    
    'Don't allow any these keys during movement..
    If UserMoving = 0 Then
        If frmMapa.OnFocus = 1 Then Exit Sub
        
        If Autorun_Activado Then
            If (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyUp)) < 0) Or _
               (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyRight)) < 0) Or _
               (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyDown)) < 0) Or _
               (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyLeft)) < 0) Then
                    Call CancelAutorun
            End If
        End If
                
        If Not UserEstupido Then
            'Move Up
            If (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyUp)) < 0) Or IsAutorun(eAutorun.arNorte) Then
                If frmMain.TrainingMacro.Enabled Then frmMain.DesactivarMacroHechizos
                Call MoveTo(NORTH)
                frmMain.Coord.Caption = UserMap & " X: " & UserPos.x & " Y: " & UserPos.y
                Exit Sub
            End If
            
            'Move Right
            If (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyRight)) < 0) Or IsAutorun(eAutorun.arEste) Then
                If frmMain.TrainingMacro.Enabled Then frmMain.DesactivarMacroHechizos
                Call MoveTo(EAST)
                frmMain.Coord.Caption = UserMap & " X: " & UserPos.x & " Y: " & UserPos.y
                Exit Sub
            End If
        
            'Move down
            If (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyDown)) < 0) Or IsAutorun(eAutorun.arSur) Then
                If frmMain.TrainingMacro.Enabled Then frmMain.DesactivarMacroHechizos
                Call MoveTo(SOUTH)
                frmMain.Coord.Caption = UserMap & " X: " & UserPos.x & " Y: " & UserPos.y
                Exit Sub
            End If
        
            'Move left
            If (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyLeft)) < 0) Or IsAutorun(eAutorun.arOeste) Then
                If frmMain.TrainingMacro.Enabled Then frmMain.DesactivarMacroHechizos
                Call MoveTo(WEST)
                frmMain.Coord.Caption = UserMap & " X: " & UserPos.x & " Y: " & UserPos.y
                Exit Sub
            End If
            
            ' We haven't moved - Update 3D sounds!
            Call Audio.MoveListener(UserPos.x, UserPos.y)
        Else
            Dim kp As Boolean
            kp = (GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyUp)) < 0) Or _
                GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyRight)) < 0 Or _
                GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyDown)) < 0 Or _
                GetKeyState(CustomKeys.BindedKey(eKeyType.mKeyLeft)) < 0
            
            If kp Then
                Call RandomMove
            Else
                ' We haven't moved - Update 3D sounds!
                Call Audio.MoveListener(UserPos.x, UserPos.y)
            End If
            
            If frmMain.TrainingMacro.Enabled Then frmMain.DesactivarMacroHechizos
            'frmMain.Coord.Caption = "(" & UserPos.x & "," & UserPos.y & ")"
            frmMain.Coord.Caption = "X: " & UserPos.x & " Y: " & UserPos.y
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CheckKeys de General.bas")
End Sub

'TODO : Si bien nunca estuvo allí, el mapa es algo independiente o a lo sumo dependiente del engine, no va acá!!!
Sub SwitchMap(ByVal Map As Integer)
'**************************************************************
'Formato de mapas optimizado para reducir el espacio que ocupan.
'Diseñado y creado por Juan Martín Sotuyo Dodero (Maraxus) (juansotuyo@hotmail.com)
'**************************************************************
On Error GoTo ErrHandler
  
    Dim y As Long
    Dim x As Long
    Dim tempint As Integer
    Dim ByFlags As Byte
    Dim handle As Integer
    
    handle = FreeFile()
    
    Open DirMapas & "Mapa" & Map & ".map" For Binary As handle
    Seek handle, 1
            
    'map Header
    Get handle, , MapInfo.MapVersion
    Get handle, , MiCabecera
    Get handle, , tempint
    Get handle, , tempint
    Get handle, , tempint
    Get handle, , tempint
    
    'Load arrays
    For y = YMinMapSize To YMaxMapSize
        For x = XMinMapSize To XMaxMapSize
            Get handle, , ByFlags
            
            MapData(x, y).Blocked = (ByFlags And 1)
            
            Get handle, , MapData(x, y).Graphic(1).GrhIndex
            InitGrh MapData(x, y).Graphic(1), MapData(x, y).Graphic(1).GrhIndex
            
            'Layer 2 used?
            If ByFlags And 2 Then
                Get handle, , MapData(x, y).Graphic(2).GrhIndex
                InitGrh MapData(x, y).Graphic(2), MapData(x, y).Graphic(2).GrhIndex
            Else
                MapData(x, y).Graphic(2).GrhIndex = 0
            End If
                
            'Layer 3 used?
            If ByFlags And 4 Then
                Get handle, , MapData(x, y).Graphic(3).GrhIndex
                InitGrh MapData(x, y).Graphic(3), MapData(x, y).Graphic(3).GrhIndex
            Else
                MapData(x, y).Graphic(3).GrhIndex = 0
            End If
                
            'Layer 4 used?
            If ByFlags And 8 Then
                Get handle, , MapData(x, y).Graphic(4).GrhIndex
                InitGrh MapData(x, y).Graphic(4), MapData(x, y).Graphic(4).GrhIndex
            Else
                MapData(x, y).Graphic(4).GrhIndex = 0
            End If
            
            'Trigger used?
            If ByFlags And 16 Then
                Get handle, , MapData(x, y).Trigger
            Else
                MapData(x, y).Trigger = 0
            End If
            
            'Erase NPCs
            If MapData(x, y).CharIndex > 0 Then
                Call EraseChar(MapData(x, y).CharIndex)
            End If
            
            'Erase OBJs
            MapData(x, y).ObjGrh.GrhIndex = 0
        Next x
    Next y
    
    Close handle
    
    MapInfo.Name = ""
    MapInfo.Music = ""
    
    CurMap = Map
    
    GenerarMiniMapa
    
    'Call MapBannerShow("Mazmorra putrefacta")
    'Call MapBannerShow("Mapa: " & Map)
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SwitchMap de General.bas")
End Sub

Function ReadField(ByVal Pos As Integer, ByRef text As String, ByVal SepASCII As Byte) As String
'*****************************************************************
'Gets a field from a delimited string
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 11/15/2004
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim lastPos As Long
    Dim CurrentPos As Long
    Dim delimiter As String * 1
    
    delimiter = Chr$(SepASCII)
    
    For I = 1 To Pos
        lastPos = CurrentPos
        CurrentPos = InStr(lastPos + 1, text, delimiter, vbBinaryCompare)
    Next I
    
    If CurrentPos = 0 Then
        ReadField = mid$(text, lastPos + 1, Len(text) - lastPos)
    Else
        ReadField = mid$(text, lastPos + 1, CurrentPos - lastPos - 1)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ReadField de General.bas")
End Function

Function FieldCount(ByRef text As String, ByVal SepASCII As Byte) As Long
'*****************************************************************
'Gets the number of fields in a delimited string
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 07/29/2007
'*****************************************************************
On Error GoTo ErrHandler
  
    Dim Count As Long
    Dim curPos As Long
    Dim delimiter As String * 1
    
    If LenB(text) = 0 Then Exit Function
    
    delimiter = Chr$(SepASCII)
    
    curPos = 0
    
    Do
        curPos = InStr(curPos + 1, text, delimiter)
        Count = Count + 1
    Loop While curPos <> 0
    
    FieldCount = Count
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function FieldCount de General.bas")
End Function

Function FileExist(ByVal File As String, ByVal FileType As VbFileAttribute) As Boolean
On Error GoTo ErrHandler
  
    FileExist = (Dir$(File, FileType) <> "")
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function FileExist de General.bas")
End Function

Sub WriteClientVer()
On Error GoTo ErrHandler
  
    Dim hFile As Integer
        
    hFile = FreeFile()
    Open App.path & "\init\Ver.bin" For Binary Access Write Lock Read As #hFile
    Put #hFile, , CLng(777)
    Put #hFile, , CLng(777)
    Put #hFile, , CLng(777)
    
    Put #hFile, , CInt(App.Major)
    Put #hFile, , CInt(App.Minor)
    Put #hFile, , CInt(App.Revision)
    
    Close #hFile
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteClientVer de General.bas")
End Sub

Public Function IsIp(ByVal Ip As String) As Boolean
On Error GoTo ErrHandler
  
    Dim I As Long
    
    For I = 1 To UBound(ServersLst)
        If ServersLst(I).Ip = Ip Then
            IsIp = True
            Exit Function
        End If
    Next I
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IsIp de General.bas")
End Function

Public Sub CargarServidores()
'********************************
'Author: Unknown
'Last Modification: 07/26/07
'Last Modified by: Rapsodius
'Added Instruction "CloseClient" before End so the mutex is cleared
'********************************
On Error GoTo errorH
    Dim f As String
    Dim c As Integer
    Dim I As Long
    
    f = App.path & "\init\sinfo.dat"
    c = Val(GetVar(f, "INIT", "Cant"))
    
    ReDim ServersLst(1 To c) As tServerInfo
    For I = 1 To c
        ServersLst(I).Desc = GetVar(f, "S" & I, "Desc")
        ServersLst(I).Ip = Trim$(GetVar(f, "S" & I, "Ip"))
        ServersLst(I).PassRecPort = CInt(GetVar(f, "S" & I, "P2"))
        ServersLst(I).Puerto = CInt(GetVar(f, "S" & I, "PJ"))
    Next I
    CurServer = 1
Exit Sub

errorH:
    Call MsgBox("Error cargando los servidores, actualicelos de la web", vbCritical + vbOKOnly, "Argentum Online")
    
    Call CloseClient
End Sub

Public Sub InitServersList()
On Error GoTo ErrHandler
  
On Error Resume Next
    Dim I As Integer
    Dim Cont As Integer
    
    I = 1
    
    Do While (ReadField(I, RawServersList, Asc(";")) <> "")
        I = I + 1
        Cont = Cont + 1
    Loop
    
    ReDim ServersLst(1 To Cont) As tServerInfo
    
    For I = 1 To Cont
        Dim cur$
        cur$ = ReadField(I, RawServersList, Asc(";"))
        ServersLst(I).Ip = ReadField(1, cur$, Asc(":"))
        ServersLst(I).Puerto = ReadField(2, cur$, Asc(":"))
        ServersLst(I).Desc = ReadField(4, cur$, Asc(":"))
        ServersLst(I).PassRecPort = ReadField(3, cur$, Asc(":"))
    Next I
    
    CurServer = 1
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitServersList de General.bas")
End Sub

Public Function CurServerPasRecPort() As Integer
On Error GoTo ErrHandler
  
    If CurServer <> 0 Then
        CurServerPasRecPort = 7667
    Else
        CurServerPasRecPort = CInt(frmConnect.PortTxt)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CurServerPasRecPort de General.bas")
End Function

Public Function CurServerIp() As String
On Error GoTo ErrHandler
  
    If CurServer <> 0 Then
        CurServerIp = ServersLst(CurServer).Ip
    Else
        CurServerIp = frmConnect.IPTxt.text
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CurServerIp de General.bas")
End Function

Public Function CurServerPort() As Integer
On Error GoTo ErrHandler
  
    If CurServer <> 0 Then
        CurServerPort = ServersLst(CurServer).Puerto
    Else
        CurServerPort = CInt(frmConnect.PortTxt.text)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CurServerPort de General.bas")
End Function

Sub Main()
' Compila sin ejecutar nada..
On Error GoTo ErrHandler
  
#If SOLO_COMPILAR = 1 Then
    End
#End If

    Call WriteClientVer
    
    'Load config file
    If FileExist(App.path & "\init\Inicio.con", vbNormal) Then
        Config_Inicio = LeerGameIni()
    Else
        Call LoadDefaultGamePaths
    End If
    
    'Load ao.dat config file
    Call LoadClientSetup
    Call GameIni.LoadUserConfig
    
    'Set the initial friends arrays to avoid errors.
    ReDim Amigos(1 To 1) As tAmigos
    ReDim AmigosPendientes(1 To 1) As tAmigos
    ReDim AmigosSolicitados(1 To 1) As tAmigos
    
    ' The surface manager will be always dynamic.
    Set SurfaceDB = New clsSurfaceManDyn
    
    'If ClientSetup.bDinamic Then
    '    Set SurfaceDB = New clsSurfaceManDyn
    'Else
    '    Set SurfaceDB = New clsSurfaceManStatic
    'End If
 
#If Testeo = 0 Then
    If FindPreviousInstance Then
        Call MsgBox("Argentum Online ya está corriendo! No es posible correr otra instancia del juego. Haga click en Aceptar para salir.", vbApplicationModal + vbInformation + vbOKOnly, "Error al ejecutar")
        End
    End If
#End If

    'Read command line. Do it AFTER config file is loaded to prevent this from
    'canceling the effects of "/nores" option.
    Call LeerLineaComandos
    
    'usaremos esto para ayudar en los parches
    Call SaveSetting("ArgentumOnlineCliente", "Init", "Path", App.path & "\")
    
    ChDrive App.path
    ChDir App.path
    
    RandomClientToken = RandomString(32)
    
#If SeguridadAlkon And (Testeo = 0) Then
    'Obtener el HushMD5
    Dim fMD5HushYo As String * 32
    
    Set MD5 = New clsMD5
    fMD5HushYo = MD5.GetMD5File(App.path & "\Argentum.exe")
    Call MD5.MD5Reset
    MD5HushYo = txtOffset(hexMd52Asc(fMD5HushYo), 55)
    
    'MD5HushYo = "12D09100938B77FD0037C57560FA0CBD"  'We aren't using a real MD5
    Debug.Print fMD5HushYo

#Else
    MD5HushYo = "0123456789AFSdef"  'We aren't using a real MD5
#End If
    DDEXInit
    
    If GuardandoPaquetes Then
        SavingPackets = 1
        ReDim SavedPackets(1 To 1) As tSavedPackets
    End If
    
    frmResolution.checked = Config_Inicio.CheckedResolution
    tipf = Config_Inicio.tip
    
    'Init the protocol
#If SeguridadAlkon Then
    Call ProtocolPackets.InitProtocol
#Else
    Call Protocol.InitProtocol
#End If

    If Not frmResolution.checked Then
        frmResolution.Show
    Else
        Call Resolution.SetResolution(Config_Inicio.SavedResolution)
        Call StartGame
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Main de General.bas")
End Sub

Public Sub StartGame()
    ' Load constants, classes, flags, graphics.
On Error GoTo ErrHandler
  
    LoadInitialConfig

#If Testeo <> 1 Then
    Dim PresPath As String
    PresPath = DirGraficos & "Presentacion" & RandomNumber(1, 4) & ".jpg"
    
    frmPres.Picture = LoadPicture(PresPath)
    frmPres.Show vbModal    'Es modal, así que se detiene la ejecución de Main hasta que se desaparece
#End If

#If UsarWrench = 1 Then
    frmMain.Socket1.Startup
#End If

    frmConnect.Visible = True
    
    'Inicialización de variables globales
    PrimeraVez = True
    prgRun = True
    pausa = False
    
    ' Intervals
    LoadTimerIntervals
    
    ' Initializes Autorun
    InicializarAutorun
        
    'Set the dialog's font
    'Dialogos.font = frmMain.font
    'DialogosClanes.font = frmMain.font
    
    lFrameTimer = GetTickCount
    
    ' Load the form for screenshots
    Call Load(frmScreenshots)
        
    Do While prgRun
        'Sólo dibujamos si la ventana no está minimizada
        If frmMain.WindowState <> 1 And frmMain.Visible Then
        ResetMiniMap
            Call ShowNextFrame(0, 0, frmMain.MouseX, frmMain.MouseY)
            RenderMiniMap
            'Play ambient sounds
            Call RenderSounds
       Else
            Sleep 1
        End If
        
        Call CheckKeys

        'FPS Counter - mostramos las FPS
        If GetTickCount - lFrameTimer >= 1000 Then
            If FPSFLAG Then frmMain.lblFPS.Caption = Mod_TileEngine.FPS
            
            lFrameTimer = GetTickCount
        End If
        
#If SeguridadAlkon Then
        Call CheckSecurity
#End If
        
        ' If there is anything to be sent, we send it
        Call FlushBuffer
        
        DoEvents
    Loop
    
    Call CloseClient
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub StartGame de General.bas")
End Sub

Private Sub LoadInitialConfig()
'***************************************************
'Author: ZaMa
'Last Modification: 15/03/2011
'15/03/2011: ZaMa - Initialize classes lazy way.
'***************************************************
On Error GoTo ErrHandler
  

    frmCargando.Show
    frmCargando.Refresh

    frmConnect.version = "v" & App.Major & "." & App.Minor & " Build: " & App.Revision
    
    '###########
    ' SERVIDORES
    'TODO : esto de ServerRecibidos no se podría sacar???
    Call CargarServidores
    ServersRecibidos = True

    '###########
    ' CONSTANTES
    Call SetInitialConfigStatusIcon(frmCargando.imgConstantes, False, "Constantes")
    
    Call InicializarNombres
    ' Initialize FONTTYPES
    Call Protocol.InitFonts
    
    With frmConnect
        .txtNombre = Config_Inicio.Name
        .txtNombre.SelStart = 0
        .txtNombre.SelLength = Len(.txtNombre)
    End With
    
    UserMap = 1
    
    ' Mouse Pointer (Loaded before opening any form with buttons in it)
    If FileExist(DirExtras & "Hand.ico", vbArchive) Then _
        Set picMouseIcon = LoadPicture(DirExtras & "Hand.ico")
    
    Call SetInitialConfigStatusIcon(frmCargando.imgConstantes, True, "Constantes")
    '#######
    ' CLASES
    Call SetInitialConfigStatusIcon(frmCargando.imgClases, False, "Clases")
    
    Set Dialogos = New clsDialogs

    Set Audio = New clsAudio

    Set Inventario = New clsGraphicalInventory

    Set frmMain.UserMenu = New clsMenuManager

    Set CustomKeys = New clsCustomKeys

    Set CustomMessages = New clsCustomMessages

    Set incomingData = New clsByteQueue

    Set outgoingData = New clsByteQueue

    Set MainTimer = New clsTimer

    Set clsForos = New clsForum

#If SeguridadAlkon Then
    Set MD5 = New clsMD5
#End If

    Set DirectX = New DirectX7
    Call SetInitialConfigStatusIcon(frmCargando.imgClases, True, "Clases")
    
    '#######
    ' DATS
    Call SetInitialConfigStatusIcon(frmCargando.imgDats, False, "Dats")
    Call InicializarDats
    Call SetInitialConfigStatusIcon(frmCargando.imgDats, True, "Dats")
    
    '##############
    ' MOTOR GRÁFICO
    Call SetInitialConfigStatusIcon(frmCargando.imgMotorGrafico, False, "Motor Gráfico")
    
    If Not InitTileEngine(frmMain.hwnd, 149, 13, 32, 32, 13, 17, 9, 8, 8, 0.018) Then
        Call CloseClient
    End If
    Call SetInitialConfigStatusIcon(frmCargando.imgMotorGrafico, True, "Motor Gráfico")
    
    '###################
    ' ANIMACIONES EXTRAS
    Call SetInitialConfigStatusIcon(frmCargando.imgAnimaciones, False, "Animaciones")
    Call CargarTips
    Call CargarArrayLluvia
    Call CargarAnimArmas
    Call CargarAnimEscudos
    Call CargarColores
    Call CargarDialogos
    Call LoadMenuInfo
    Call SetInitialConfigStatusIcon(frmCargando.imgAnimaciones, True, "Animaciones")
    
    '#############
    ' DIRECT SOUND
    Call SetInitialConfigStatusIcon(frmCargando.imgSonido, False, "Sonido")
    'Inicializamos el sonido
    Call Audio.Initialize(DirectX, frmMain.hwnd, App.path & "\" & Config_Inicio.DirSonidos & "\", App.path & "\" & Config_Inicio.DirMusica & "\")
    'Enable / Disable audio
    Audio.MusicActivated = Not ClientSetup.bNoMusic
    Audio.SoundActivated = Not ClientSetup.bNoSound
    Audio.SoundEffectsActivated = Not ClientSetup.bNoSoundEffects
    Call SetInitialConfigStatusIcon(frmCargando.imgSonido, True, "Sonido")
    
    
    'Inicializamos el inventario gráfico
    Call SetInitialConfigStatusIcon(frmCargando.imgExtras, False, "Extras")
    
    Call Audio.MusicMP3Play(App.path & "\MP3\" & MP3_Inicio & ".mp3", 1)
    Call frmMain.UserMenu.Initialize(frmMain.picMenu, frmMain.PicInv)
    Call SetInitialConfigStatusIcon(frmCargando.imgExtras, True, "Extras")
    Call modQuests.LoadQuestData
    Call InitializeMenues
    Call LoadIntMapInfo
    
    ' Inicializo aca para que se asigne bien el inventario
    Call frmMain.Inicializar
    
#If SeguridadAlkon Then
    CualMI = 0
    Call InitMI
#End If
    
    'Call AddtoRichTextBox(frmCargando.Status, "                    ¡Bienvenido a Argentum Online!", 255, 255, 255, True, False, True)

    'Give the user enough time to read the welcome text
    Call Sleep(500)
    
    Unload frmCargando
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadInitialConfig de General.bas")
End Sub

Private Sub SetInitialConfigStatusIcon(ByRef Container As image, ByVal Enabled As Boolean, ByRef loadingText As String)
On Error GoTo ErrHandler
  
    If Enabled Then
        Container.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "IconConfigEnabled.gif")
    Else
        Container.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "IconConfigDisabled.gif")
    End If
    
    frmCargando.lblStatus = loadingText
    DoEvents
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetInitialConfigStatusIcon de General.bas")
End Sub

Private Sub LoadTimerIntervals()
'***************************************************
'Author: ZaMa
'Last Modification: 15/03/2011
'Set the intervals of timers
'***************************************************
On Error GoTo ErrHandler
  
    
    Call MainTimer.SetInterval(TimersIndex.Attack, INT_ATTACK)
    Call MainTimer.SetInterval(TimersIndex.Work, INT_WORK)
    Call MainTimer.SetInterval(TimersIndex.UseItemWithU, INT_USEITEMU)
    Call MainTimer.SetInterval(TimersIndex.UseItemWithDblClick, INT_USEITEMDCK)
    Call MainTimer.SetInterval(TimersIndex.SendRPU, INT_SENTRPU)
    Call MainTimer.SetInterval(TimersIndex.CastSpell, INT_CAST_SPELL)
    Call MainTimer.SetInterval(TimersIndex.Arrows, INT_ARROWS)
    Call MainTimer.SetInterval(TimersIndex.CastAttack, INT_CAST_ATTACK)
    
    frmMain.macrotrabajo.Interval = INT_MACRO_TRABAJO
    frmMain.macrotrabajo.Enabled = False
    
   'Init timers
    Call MainTimer.Start(TimersIndex.Attack)
    Call MainTimer.Start(TimersIndex.Work)
    Call MainTimer.Start(TimersIndex.UseItemWithU)
    Call MainTimer.Start(TimersIndex.UseItemWithDblClick)
    Call MainTimer.Start(TimersIndex.SendRPU)
    Call MainTimer.Start(TimersIndex.CastSpell)
    Call MainTimer.Start(TimersIndex.Arrows)
    Call MainTimer.Start(TimersIndex.CastAttack)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadTimerIntervals de General.bas")
End Sub

Sub WriteVar(ByVal File As String, ByVal Main As String, ByVal Var As String, ByVal value As String)
'*****************************************************************
'Writes a var to a text file
'*****************************************************************
On Error GoTo ErrHandler
  
    writeprivateprofilestring Main, Var, value, File
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WriteVar de General.bas")
End Sub

Function GetVar(ByVal File As String, ByVal Main As String, ByVal Var As String) As String
'*****************************************************************
'Gets a Var from a text file
'*****************************************************************
    Dim sSpaces As String ' This will hold the input that the program will retrieve
On Error GoTo ErrHandler
  
    
    sSpaces = Space$(500) ' This tells the computer how long the longest string can be. If you want, you can change the number 100 to any number you wish
    
    getprivateprofilestring Main, Var, vbNullString, sSpaces, Len(sSpaces), File
    
    GetVar = RTrim$(sSpaces)
    GetVar = Left$(GetVar, Len(GetVar) - 1)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetVar de General.bas")
End Function

'[CODE 002]:MatuX
'
'  Función para chequear el email
'
'  Corregida por Maraxus para que reconozca como válidas casillas con puntos antes de la arroba y evitar un chequeo innecesario
Public Function CheckMailString(ByVal sString As String) As Boolean
On Error GoTo errHnd
    Dim lPos  As Long
    Dim lX    As Long
    Dim iAsc  As Integer
    
    '1er test: Busca un simbolo @
    lPos = InStr(sString, "@")
    If (lPos <> 0) Then
        '2do test: Busca un simbolo . después de @ + 1
        If Not (InStr(lPos, sString, ".", vbBinaryCompare) > lPos + 1) Then _
            Exit Function
        
        '3er test: Recorre todos los caracteres y los valída
        For lX = 0 To Len(sString) - 1
            If Not (lX = (lPos - 1)) Then   'No chequeamos la '@'
                iAsc = Asc(mid$(sString, (lX + 1), 1))
                If Not CMSValidateChar_(iAsc) Then _
                    Exit Function
            End If
        Next lX
        
        'Finale
        CheckMailString = True
    End If
errHnd:
End Function

'  Corregida por Maraxus para que reconozca como válidas casillas con puntos antes de la arroba
Private Function CMSValidateChar_(ByVal iAsc As Integer) As Boolean
    CMSValidateChar_ = (iAsc >= 48 And iAsc <= 57) Or _
                        (iAsc >= 65 And iAsc <= 90) Or _
                        (iAsc >= 97 And iAsc <= 122) Or _
                        (iAsc = 95) Or (iAsc = 45) Or (iAsc = 46)
End Function

'TODO : como todo lo relativo a mapas, no tiene nada que hacer acá....
Function HayAgua(ByVal x As Integer, ByVal y As Integer) As Boolean
On Error GoTo ErrHandler
  
    HayAgua = ((MapData(x, y).Graphic(1).GrhIndex >= 1505 And MapData(x, y).Graphic(1).GrhIndex <= 1520) Or _
            (MapData(x, y).Graphic(1).GrhIndex >= 5665 And MapData(x, y).Graphic(1).GrhIndex <= 5680) Or _
            (MapData(x, y).Graphic(1).GrhIndex >= 13547 And MapData(x, y).Graphic(1).GrhIndex <= 13562)) And _
                MapData(x, y).Graphic(2).GrhIndex = 0
                
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function HayAgua de General.bas")
End Function

Public Sub ShowSendTxt()
On Error GoTo ErrHandler
  
    If Not frmCantidad.Visible Then
        frmMain.SendTxt.Visible = True
        frmMain.SendTxt.SetFocus
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowSendTxt de General.bas")
End Sub

Public Sub ShowSendCMSGTxt()
On Error GoTo ErrHandler
  
    If Not frmCantidad.Visible Then
        frmMain.SendCMSTXT.Visible = True
        frmMain.SendCMSTXT.SetFocus
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowSendCMSGTxt de General.bas")
End Sub

''
' Checks the command line parameters, if you are running Ao with /nores command and checks the AoUpdate parameters
'
'

Public Sub LeerLineaComandos()
'*************************************************
'Author: Unknown
'Last modified: 25/11/2008 (BrianPr)
'
'*************************************************
On Error GoTo ErrHandler
  
    Dim T() As String
    Dim I As Long
    
    Dim UpToDate As Boolean
    Dim TestEnvironment As Boolean
    
    'Parseo los comandos
    T = Split(Command, " ")
    For I = LBound(T) To UBound(T)
        Select Case UCase$(T(I))
            Case "/NORES" 'no cambiar la resolucion
                NoRes = True
            Case "/UPTODATE"
                UpToDate = True
            Case "/TEST" 'Use the test environment with the autoupdate.
                TestEnvironment = True
            Case "/GUARDANDOPAQUETES"
                GuardandoPaquetes = True
        End Select
    Next I
    
#If Testeo = 0 Then
    Call AoUpdate(UpToDate, NoRes, TestEnvironment)
#Else
    If App.LogMode = 0 Then NoRes = True
    If App.LogMode <> 0 Then Call AoUpdate(UpToDate, NoRes, TestEnvironment)
#End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LeerLineaComandos de General.bas")
End Sub

''
' Runs AoUpdate if we haven't updated yet, patches aoupdate and runs Client normally if we are updated.
'
' @param UpToDate Specifies if we have checked for updates or not
' @param NoREs Specifies if we have to set nores arg when running the client once again (if the AoUpdate is executed).

Private Sub AoUpdate(ByVal UpToDate As Boolean, ByVal NoRes As Boolean, ByVal TestEnvironment As Boolean)
'*************************************************
'Author: BrianPr
'Created: 25/11/2008
'Last modified: 25/11/2008
'
'*************************************************
On Error GoTo Error
    Dim extraArgs As String
    If Not UpToDate Then
        'No recibe update, ejecutar AU
        'Ejecuto el AoUpdate, sino me voy
        If Dir(App.path & "\AoUpdate.exe", vbArchive) = vbNullString Then
            MsgBox "No se encuentra el archivo de actualización AoUpdate.exe por favor descarguelo y vuelva a intentar", vbCritical
            End
        Else
            FileCopy App.path & "\AoUpdate.exe", App.path & "\AoUpdateTMP.exe"
            
            If NoRes Then
                extraArgs = " /nores"
            End If
            
            If TestEnvironment Then
                extraArgs = extraArgs & " /test"
            End If
            
            Call ShellExecute(0, "Open", App.path & "\AoUpdateTMP.exe", App.EXEName & ".exe" & extraArgs, App.path, SW_SHOWNORMAL)
            End
        End If
    Else
        If FileExist(App.path & "\AoUpdateTMP.exe", vbArchive) Then Kill App.path & "\AoUpdateTMP.exe"
    End If
Exit Sub

Error:
    If Err.Number = 75 Then 'Si el archivo AoUpdateTMP.exe está en uso, entonces esperamos 5 ms y volvemos a intentarlo hasta que nos deje.
        Sleep 5
        Resume
    Else
        MsgBox Err.Description & vbCrLf, vbInformation, "[ " & Err.Number & " ]" & " Error "
        End
    End If
End Sub


Private Sub LoadClientSetup()
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 11/19/09
'11/19/09: Pato - Is optional show the frmGuildNews form
'**************************************************************
On Error GoTo ErrHandler
  
    Dim fHandle As Integer
    
    If FileExist(App.path & "\init\ao.dat", vbArchive) Then
        fHandle = FreeFile
        
        Open App.path & "\init\ao.dat" For Binary Access Read Lock Write As fHandle
            Get fHandle, , ClientSetup
        Close fHandle
                
    Else
        'Use dynamic by default
        ClientSetup.bDinamic = True

    End If
        
    'If ClientSetup.ddexConfigured = False Then
    '    ClientSetup.ddexSelectedPlugin = "DDEX_DX9.dll"
    '    ClientSetup.ddexConfig.api = API_grafica.DX9
    '    ClientSetup.ddexConfig.memoria = MODO_MEMORIA.DX9_MEM_A
    '    ClientSetup.ddexConfig.Modo = Modo.DX9_HARD
    '    ClientSetup.ddexConfig.MODO2 = MODO2.DX9_VH
    '    ClientSetup.ddexConfig.vsync = True
    '    ClientSetup.ddexConfigured = True
    'End If
    
    'If ClientSetup.ddexSelectedPlugin = "" Then
    '    ClientSetup.ddexSelectedPlugin = "DDEX_DX9.dll"
    'End If
    
    NoRes = ClientSetup.bNoRes
    
    If InStr(1, ClientSetup.sGraficos, "Graficos") Then
        GraphicsFile = ClientSetup.sGraficos
    Else
        GraphicsFile = "Graficos3.ind"
    End If
    
    ClientSetup.bGuildNews = Not ClientSetup.bGuildNews
    Set DialogosClanes = New clsGuildDlg
    DialogosClanes.Activo = Not ClientSetup.bGldMsgConsole
    DialogosClanes.CantidadDialogos = ClientSetup.bCantMsgs
    
    rightClickActivated = Not ClientSetup.bRightClick
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadClientSetup de General.bas")
End Sub

Private Sub SaveClientSetup()
'**************************************************************
'Author: Torres Patricio (Pato)
'Last Modify Date: 03/11/10
'
'**************************************************************
On Error GoTo ErrHandler
  
    Dim fHandle As Integer
    
    fHandle = FreeFile
    
    ClientSetup.bNoMusic = Not Audio.MusicActivated
    ClientSetup.bNoSound = Not Audio.SoundActivated
    ClientSetup.bNoSoundEffects = Not Audio.SoundEffectsActivated
    ClientSetup.bGuildNews = Not ClientSetup.bGuildNews
    ClientSetup.bGldMsgConsole = Not DialogosClanes.Activo
    ClientSetup.bCantMsgs = DialogosClanes.CantidadDialogos
    
    Open App.path & "\init\ao.dat" For Binary As fHandle
        Put fHandle, , ClientSetup
    Close fHandle
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SaveClientSetup de General.bas")
End Sub

Private Sub InicializarNombres()
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 11/27/2005
'Inicializa los nombres de razas, ciudades, clases, skills, atributos, etc.
'**************************************************************
On Error GoTo ErrHandler
  
    Ciudades(eCiudad.cUllathorpe) = "Ullathorpe"
    Ciudades(eCiudad.cNix) = "Nix"
    Ciudades(eCiudad.cBanderbill) = "Banderbill"
    Ciudades(eCiudad.cLindos) = "Lindos"
    Ciudades(eCiudad.cArghal) = "Arghâl"
    
    ListaRazas(eRaza.Humano) = "Humano"
    ListaRazas(eRaza.Elfo) = "Elfo"
    ListaRazas(eRaza.ElfoOscuro) = "Elfo Oscuro"
    ListaRazas(eRaza.Gnomo) = "Gnomo"
    ListaRazas(eRaza.Enano) = "Enano"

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
    
    SkillsNames(eSkill.Magia) = "Magia"
    SkillsNames(eSkill.Robar) = "Robar"
    SkillsNames(eSkill.Tacticas) = "Evasión en combate"
    SkillsNames(eSkill.Armas) = "Combate cuerpo a cuerpo"
    SkillsNames(eSkill.Meditar) = "Meditar"
    SkillsNames(eSkill.Apuñalar) = "Apuñalar"
    SkillsNames(eSkill.Ocultarse) = "Ocultarse"
    SkillsNames(eSkill.Supervivencia) = "Supervivencia"
    SkillsNames(eSkill.Talar) = "Talar árboles"
    SkillsNames(eSkill.Defensa) = "Defensa con escudos"
    SkillsNames(eSkill.Pesca) = "Pesca"
    SkillsNames(eSkill.Mineria) = "Minería"
    SkillsNames(eSkill.Carpinteria) = "Carpintería"
    SkillsNames(eSkill.Herreria) = "Herrería"
    SkillsNames(eSkill.Domar) = "Domar animales"
    SkillsNames(eSkill.Proyectiles) = "Combate a distancia"
    SkillsNames(eSkill.Wrestling) = "Combate sin armas"

    AtributosNames(eAtributos.Fuerza) = "Fuerza"
    AtributosNames(eAtributos.Agilidad) = "Agilidad"
    AtributosNames(eAtributos.Inteligencia) = "Inteligencia"
    AtributosNames(eAtributos.Carisma) = "Carisma"
    AtributosNames(eAtributos.Constitucion) = "Constitucion"
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InicializarNombres de General.bas")
End Sub

Private Sub InicializarDats()
'**************************************************************
'Author: ZaMa
'Last Modify Date: 03/05/2012
'Inicializa los dats de objetos, npcs y quests.
'**************************************************************
On Error GoTo ErrHandler
  
    Dim sPath As String
    
    ' Obj.dat
    Set clsObjs = New clsIniManager
    sPath = App.path & DAT_PATH & "OBJ.DAT"
    
    If FileExist(sPath, vbArchive) Then
        clsObjs.Initialize sPath
    End If
    
    ' Npcs.dat
    Set clsNpcs = New clsIniManager
    sPath = App.path & DAT_PATH & "NPCS.DAT"
    
    If FileExist(sPath, vbArchive) Then
        clsNpcs.Initialize sPath
    End If
    
    ' Quests.dat
    Set clsQuests = New clsIniManager
    sPath = App.path & DAT_PATH & "QUESTS.DAT"
    
    If FileExist(sPath, vbArchive) Then
        clsQuests.Initialize sPath
    End If
    
    ' Quest System
    'Call modQuests.LoadQuestNPCData
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InicializarDats de General.bas")
End Sub


''
' Removes all text from the console and dialogs

Public Sub CleanDialogs()
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 11/27/2005
'Removes all text from the console and dialogs
'**************************************************************
    'Clean console and dialogs
On Error GoTo ErrHandler
  
    Dim Index As Long
    For Index = 0 To eConsoleType.Last - 1
        frmMain.RecTxt(Index).text = vbNullString
    Next Index
    
    Call DialogosClanes.RemoveDialogs
    
    Call Dialogos.RemoveAllDialogs
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CleanDialogs de General.bas")
End Sub

Public Sub CloseClient()
'**************************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modify Date: 8/14/2007
'Frees all used resources, cleans up and leaves
'**************************************************************
    ' Allow new instances of the client to be opened
On Error GoTo ErrHandler
  
    Call PrevInstance.ReleaseInstance
    
    EngineRun = False
    frmCargando.Show
    'Call AddtoRichTextBox(frmCargando.status, "Liberando recursos...", 0, 0, 0, 0, 0, 0)
    
    Call Resolution.ResetResolution
    
    'Stop tile engine
    Call DeinitTileEngine
    
    Call SaveClientSetup
    
    'Destruimos los objetos públicos creados
    Set CustomMessages = Nothing
    Set CustomKeys = Nothing
    Set SurfaceDB = Nothing
    Set Dialogos = Nothing
    Set DialogosClanes = Nothing
    Set Audio = Nothing
    Set Inventario = Nothing
    Set MainTimer = Nothing
    Set incomingData = Nothing
    Set outgoingData = Nothing
    
#If SeguridadAlkon Then
    Set MD5 = Nothing
#End If
    
    Call UnloadAllForms
    
    'Actualizar tip
    Config_Inicio.tip = tipf
    Call EscribirGameIni(Config_Inicio)
    End
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CloseClient de General.bas")
End Sub

Public Function esGM(CharIndex As Integer) As Boolean
On Error GoTo ErrHandler
  
esGM = False
If charlist(CharIndex).priv >= 1 And charlist(CharIndex).priv <= 5 Or charlist(CharIndex).priv = 25 Then _
    esGM = True

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function esGM de General.bas")
End Function

Public Function getTagPosition(ByVal Nick As String) As Integer
On Error GoTo ErrHandler
  
Dim buf As Integer
buf = InStr(Nick, "<")
If buf > 0 Then
    getTagPosition = buf
    Exit Function
End If
buf = InStr(Nick, "[")
If buf > 0 Then
    getTagPosition = buf
    Exit Function
End If
getTagPosition = Len(Nick) + 2
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getTagPosition de General.bas")
End Function

Public Sub checkText(ByVal text As String)
On Error GoTo ErrHandler
  
    If Right$(text, Len(MENSAJE_FRAGSHOOTER_TE_HA_MATADO)) = MENSAJE_FRAGSHOOTER_TE_HA_MATADO Then
        Call ScreenCapture(True)
        Exit Sub
    End If
    If Left$(text, Len(MENSAJE_FRAGSHOOTER_HAS_MATADO)) = MENSAJE_FRAGSHOOTER_HAS_MATADO Then
        EsperandoLevel = True
        Exit Sub
    End If
    If EsperandoLevel Then
        If Right$(text, Len(MENSAJE_FRAGSHOOTER_PUNTOS_DE_EXPERIENCIA)) = MENSAJE_FRAGSHOOTER_PUNTOS_DE_EXPERIENCIA Then
            If CInt(mid(text, Len(MENSAJE_FRAGSHOOTER_HAS_GANADO), (Len(text) - (Len(MENSAJE_FRAGSHOOTER_PUNTOS_DE_EXPERIENCIA) + Len(MENSAJE_FRAGSHOOTER_HAS_GANADO))))) / 2 > ClientSetup.byMurderedLevel Then
                Call ScreenCapture(True)
            End If
        End If
    End If
    EsperandoLevel = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub checkText de General.bas")
End Sub

Public Function getStrenghtColor(ByVal iFuerza As Integer) As Long
On Error GoTo ErrHandler
  

    Dim m As Long
    Dim green As Byte
    Dim red As Byte
    
    m = 255 / MAXATRIBUTOS
    If m * iFuerza > 255 Then
        green = 255
        red = 255
    Else
        green = CByte(m * iFuerza)
    End If
    
    getStrenghtColor = RGB(red, green, 0)

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getStrenghtColor de General.bas")
End Function

Public Function getDexterityColor(ByVal iAgilidad As Integer) As Long
On Error GoTo ErrHandler
  
    
    Dim m As Long
    Dim green As Byte
    m = 255 / MAXATRIBUTOS
    
    If m * iAgilidad > 255 Then green = 255 Else green = CByte(m * iAgilidad)
    
    getDexterityColor = RGB(255, green, 0)
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getDexterityColor de General.bas")
End Function

Public Function getCharIndexByName(ByVal Name As String) As Integer
On Error GoTo ErrHandler
  
Dim I As Long
For I = 1 To LastChar
    If charlist(I).Nombre = Name Then
        getCharIndexByName = I
        Exit Function
    End If
Next I
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function getCharIndexByName de General.bas")
End Function

Public Function EsAnuncio(ByVal ForumType As Byte) As Boolean
'***************************************************
'Author: ZaMa
'Last Modification: 22/02/2010
'Returns true if the post is sticky.
'***************************************************
On Error GoTo ErrHandler
  
    Select Case ForumType
        Case eForumMsgType.ieCAOS_STICKY
            EsAnuncio = True
            
        Case eForumMsgType.ieGENERAL_STICKY
            EsAnuncio = True
            
        Case eForumMsgType.ieREAL_STICKY
            EsAnuncio = True
            
    End Select
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function EsAnuncio de General.bas")
End Function

Public Function ForumAlignment(ByVal yForumType As Byte) As Byte
'***************************************************
'Author: ZaMa
'Last Modification: 01/03/2010
'Returns the forum alignment.
'***************************************************
On Error GoTo ErrHandler
  
    Select Case yForumType
        Case eForumMsgType.ieCAOS, eForumMsgType.ieCAOS_STICKY
            ForumAlignment = eForumType.ieCAOS
            
        Case eForumMsgType.ieGeneral, eForumMsgType.ieGENERAL_STICKY
            ForumAlignment = eForumType.ieGeneral
            
        Case eForumMsgType.ieREAL, eForumMsgType.ieREAL_STICKY
            ForumAlignment = eForumType.ieREAL
            
    End Select
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ForumAlignment de General.bas")
End Function

Public Sub ResetAllInfo()
'***************************************************
'Author: ZaMa
'Last Modification: 14/06/2011
'
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long

    ' Save config.ini
    SaveGameini
    
    ' Disable timers
    frmMain.Second.Enabled = False
    frmMain.macrotrabajo.Enabled = False
    frmMain.tmrBlink.Enabled = False
    If DisplayingMenu <> 0 Then frmMain.HideMenu
    
    Connected = False
    
    'Unload all forms except frmMain, frmConnect and frmCrearPersonaje
    Dim frm As Form
    For Each frm In Forms
        If frm.Name <> frmMain.Name And frm.Name <> frmConnect.Name And _
            frm.Name <> frmCrearPersonaje.Name And frm.Name <> frmAccount.Name And _
            frm.Name <> frmAccountChangePassword.Name Then
            
            Unload frm
        End If
    Next
    
    If Not frmAccount.Visible And Not frmConnect.Visible And _
       Not frmCrearPersonaje.Visible Then
        Call frmConnect.Show
    End If
    
    On Local Error GoTo 0
    
    ' Return to connection screen
    frmConnect.MousePointer = vbNormal
    frmMain.Visible = False
    
    'Stop audio
    Call Audio.StopWave
    frmMain.IsPlaying = PlayLoop.plNone

    
    ' Reset flags
    pausa = False
    UserMeditar = False
    UserEstupido = False
    UserCiego = False
    UserDescansar = False
    UserParalizado = False
    Traveling = False
    UserNavegando = False
    bRain = False
    bFogata = False
    Comerciando = False
    bShowTutorial = False
    LastNpcSummoned = 0
    iLastBet = 0
    
    If AmigosNuevoMensaje > 0 Then
        frmMain.ToggleBotonGrupo
        AmigosNuevoMensaje = 0
    End If
    
    MirandoAsignarSkills = False
    MirandoCarpinteria = False
    MirandoEstadisticas = False
    MirandoForo = False
    MirandoHerreria = False
    MirandoParty = False
    
    ' Pets related stuff
    For I = 1 To 3
        PetList(I) = 0
    Next I
    PetSelectedIndex = 0
    HasPets = False
    
    'Delete all kind of dialogs
    Call CleanDialogs
    
#If SeguridadAlkon Then
    LOGGING = False
    LOGSTRING = False
    segLastPressed = 0
    LastMouse = False
    LastAmount = 0
#End If

    'Reset some char variables...

    For I = 1 To LastChar
#If SeguridadAlkon Then
        Call MI(CualMI).ResetInvisible(I)
#Else
        charlist(I).invisible = False
#End If
    Next I

    ' Reset stats
    UserClase = 0
    UserSexo = 0
    UserRaza = 0
    UserHogar = 0
    UserEmail = ""
    SkillPoints = 0
    Alocados = 0
    
    ' Reset skills
    For I = 1 To NUMSKILLS
        Set UserSkills(I) = New clsSkill
        Call UserSkills(I).Initialize
    Next I

    ' Reset attributes
    For I = 1 To NUMATRIBUTOS
        UserAtributos(I) = 0
    Next I
    
    ' Resize the friends arrays
    ReDim Amigos(1 To 1) As tAmigos
    ReDim AmigosPendientes(1 To 1) As tAmigos
    ReDim AmigosSolicitados(1 To 1) As tAmigos
    
    ' Clear inventory slots
    Inventario.ClearAllSlots

#If SeguridadAlkon Then
    Call MI(CualMI).Inicializar(RandomNumber(1, 1000), 10000)
#End If

    ' Connection screen midi
    Call Audio.PlayMIDI("2.mid", -1, 1)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ResetAllInfo de General.bas")
End Sub

Public Sub InicializarAutorun()
'***************************************************
'Author: CHOTS
'Last Modification: 07/06/2011
'Put the AutoRun mode in "nada", which means that the Character is not using it
'***************************************************
On Error GoTo ErrHandler
  

    Autorun = arNada
    Autorun_Activado = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InicializarAutorun de General.bas")
End Sub

Public Sub SetAutorun(ByRef Direccion As eAutorun)
'***************************************************
'Author: CHOTS
'Last Modification: 07/06/2011
'Put the AutoRun mode in the direction passed by parameter
'***************************************************
On Error GoTo ErrHandler
  

    Autorun = Direccion
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SetAutorun de General.bas")
End Sub

Public Function IsAutorun(ByRef Direccion As eAutorun) As Boolean
'***************************************************
'Author: CHOTS
'Last Modification: 07/06/2011
'Returns TRUE if Autorun is setted with the direction passed by parameter
'***************************************************
On Error GoTo ErrHandler
  

    IsAutorun = (Autorun = Direccion)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IsAutorun de General.bas")
End Function

Public Sub ActivateAutorun()
'***************************************************
'Author: CHOTS
'Last Modification: 07/06/2011
'Activates the Autorun, when a character clicks, it call the Sub "SetAutorun()"
'***************************************************
On Error GoTo ErrHandler
  

    Call frmMain.ActivarAutorun
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ActivateAutorun de General.bas")
End Sub

Public Function ObtenerDireccion(ByVal clickX As Integer, ByVal clickY As Integer, ByVal posX As Integer, ByVal posY As Integer) As eAutorun
'***************************************************
'Author: CHOTS
'Last Modification: 08/06/2011
'Return the direction where the character is going to run at, depending on the screen click
'***************************************************
On Error GoTo ErrHandler
  
    Dim diferenciaX As Double
    Dim diferenciaY As Double
    Dim Resultado As eAutorun
    
    Resultado = arNada
    
    diferenciaX = clickX - posX
    diferenciaY = clickY - posY
    
    If diferenciaX = 0 And diferenciaY = 0 Then
        ObtenerDireccion = arNada
        Exit Function
    End If
    
    If Abs(diferenciaY) < Abs(diferenciaX) Then
        If diferenciaX > 0 Then
            Resultado = arEste
        Else
            Resultado = arOeste
        End If
    Else
        If diferenciaY > 0 Then
            Resultado = arSur
        Else
            Resultado = arNorte
        End If
    End If
    
    ObtenerDireccion = Resultado
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ObtenerDireccion de General.bas")
End Function

Public Sub CancelAutorun()
'***************************************************
'Author: CHOTS
'Last Modification: 07/06/2011
'Put the AutoRun mode in "nada" and call the method in frmMain, which put the message in console
'***************************************************
On Error GoTo ErrHandler
  
    If Autorun_Activado = False Then Exit Sub
    
    Autorun = arNada
    Call frmMain.DesactivarAutorun
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CancelAutorun de General.bas")
End Sub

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

Public Sub LoadCustomConsole()
'***************************************************
'Author: D'Artagnan
'Last Modification: 01/27/2012
'
'***************************************************
On Error GoTo ErrHandler
  
    AdminMsg = 1
    GuildMsg = GetVar(App.path & CustomPath, "CONFIG", "Clan")
    PartyMsg = GetVar(App.path & CustomPath, "CONFIG", "Party")
    CombateMsg = GetVar(App.path & CustomPath, "CONFIG", "Combate")
    TrabajoMsg = GetVar(App.path & CustomPath, "CONFIG", "Trabajo")
    InfoMsg = GetVar(App.path & CustomPath, "CONFIG", "Info")
    AmigosMsg = GetVar(App.path & CustomPath, "CONFIG", "Amigos")
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadCustomConsole de General.bas")
End Sub

Public Function UpdateUserClass(ByVal sClase As String) As eClass
'***************************************************
'Author: D'Artagnan
'Last Modification: 29/03/2012
'
'***************************************************
On Error GoTo ErrHandler
  

If UCase$(sClase) = "MAGO" Then
    UpdateUserClass = eClass.Mage
ElseIf UCase$(sClase) = "CLERIGO" Then
    UpdateUserClass = eClass.Cleric
ElseIf UCase$(sClase) = "GUERRERO" Then
    UpdateUserClass = eClass.Warrior
ElseIf UCase$(sClase) = "ASESINO" Then
    UpdateUserClass = eClass.Assasin
ElseIf UCase$(sClase) = "LADRON" Then
    UpdateUserClass = eClass.Thief
ElseIf UCase$(sClase) = "BARDO" Then
    UpdateUserClass = eClass.Druid
ElseIf UCase$(sClase) = "BANDIDO" Then
    UpdateUserClass = eClass.Bandit
ElseIf UCase$(sClase) = "PALADIN" Then
    UpdateUserClass = eClass.Paladin
ElseIf UCase$(sClase) = "TRABAJADOR" Then
    UpdateUserClass = eClass.Worker
End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function UpdateUserClass de General.bas")
End Function

Public Function ValidInput(ParamArray Args() As Variant) As Boolean
'***************************************************
'Author: D'Artagnan
'Last Modification: 07/11/2014
'Return True if all provided strings are not empty.
'False otherwise.
'Use ValidInput(arg1, arg2, ...).
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    
    For I = 0 To UBound(Args)
        If LenB(Args(I)) = 0 Then
            Exit Function
        End If
    Next I
    
    ValidInput = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ValidInput de General.bas")
End Function


Function Color_to_RGBA(color As Long) As tDDEXRGBA
'***************************************************
'Author: Nightw
'Last Modification: 25/01/2015
'Get a RGBA representation of a long Color
'***************************************************
On Error GoTo ErrHandler
  
  Dim rgbaColor As tDDEXRGBA
  With rgbaColor
    .r = color Mod 256
    .g = (color \ 256) Mod 256
    .b = (color \ 256 \ 256) Mod 256
    .a = 255
  End With
  
  Color_to_RGBA = rgbaColor
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function Color_to_RGBA de General.bas")
End Function

Public Function IsSecondaryArmour(ByVal nObjectIndex As Integer) As Boolean
'***************************************************
'Author: D'Artagnan
'Last Modification: 03/02/2015
'Return True if the specified object index belongs
'to a secondary armour. False otherwise.
'***************************************************
On Error GoTo ErrHandler
  
    Dim sKey As String
    
    sKey = "OBJ" & CStr(nObjectIndex)
    IsSecondaryArmour = clsObjs.GetValue(sKey, "Real") = "2" Or _
                        clsObjs.GetValue(sKey, "Caos") = "2"
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IsSecondaryArmour de General.bas")
End Function

Public Function RandomString(cb As Integer) As String
On Error GoTo ErrHandler
  

    Randomize
    Dim rgch As String
    rgch = "abcdefghijklmnopqrstuvwxyz"
    rgch = rgch & UCase(rgch) & "0123456789"

    Dim I As Long
    For I = 1 To cb
        RandomString = RandomString & mid$(rgch, Int(Rnd() * Len(rgch) + 1), 1)
    Next
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function RandomString de General.bas")
End Function

Public Sub RequestNewAudio(ByVal hwnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
'***************************************************
'Author: Anagrama
'Last Modification: 14/07/2016
'Handle del timer encargado de solicitar un nuevo audio al terminar de reproducirse la musica actual.
'***************************************************
On Error GoTo Err:
    Dim NewFile As Integer
    
    If Audio Is Nothing Then
        Call KillTimer(0, idEvent)
        Exit Sub
    End If
    
    Audio.TimerId = KillTimer(0, Audio.TimerId)
    If Audio.TimerId = 0 Then
       Debug.Print "couldn't kill the timer"
       Exit Sub
    End If
    
    NewFile = MusicFile(RandomNumber(1, UBound(MusicFile)))
    
    If FileExist(App.path & "\MP3\" & NewFile & ".mp3", vbNormal) Then
        Call Audio.MusicMP3Play(App.path & "\MP3\" & NewFile & ".mp3")
    Else
        Call Audio.PlayMIDI(CStr(NewFile) & ".mid")
    End If
    
    Exit Sub
    
Err:
    Debug.Print (Err.Description)
End Sub

Public Sub RemoveSavedPacket(ByVal slot As Integer)
On Error GoTo ErrHandler
  
    Dim I As Integer

    If slot = UBound(SavedPackets) Then
        SavedPackets(slot).data = vbNullString
        Exit Sub
    End If
    For I = slot To UBound(SavedPackets) - 1
        SavedPackets(I).data = SavedPackets(I + 1).data
        SavedPackets(I).Time = SavedPackets(I + 1).Time
    Next I
    ReDim Preserve SavedPackets(1 To UBound(SavedPackets) - 1) As tSavedPackets
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RemoveSavedPacket de General.bas")
End Sub

Public Sub LogPackets()
On Error GoTo ErrHandler
  
    Dim I As Integer
    Dim FileName As String
    Dim oFile As Integer
    
    Do
        I = I + 1
        FileName = App.path & "\" & UserName & I & ".log"
        If FileExist(FileName, vbArchive) Then FileName = vbNullString
    Loop While FileName = vbNullString
    
    I = 0
    oFile = FreeFile
    
    Open FileName For Output As #oFile
        For I = 1 To UBound(SavedPackets)
            If SavedPackets(I).data <> vbNullString Then
                Print #oFile, "Hora: " & SavedPackets(I).Time & " - Bytes: " & SavedPackets(I).data
            End If
        Next I
    Close #oFile

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogPackets de General.bas")
End Sub

Public Sub LogError(ByVal errStr As String)
On Error GoTo ErrHandler
  
    Dim path As String
    Dim oFile As Integer
    
    path = App.path & "\Errores_" & Format(Now, "yyyyMMdd") & ".log"
    oFile = FreeFile
    
    Open path For Append As #oFile
        Print #oFile, Time & " - " & errStr
    Close #oFile
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LogError de General.bas")
End Sub

