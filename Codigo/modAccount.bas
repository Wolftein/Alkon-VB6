Attribute VB_Name = "modAccount"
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

' Creado por Zama (Basado en código de maTih.-)

#If ACCOUNTS = 1 Then
 
Public Enum eAccountStatus
    ActivationPending = 0
    Activated = 1
    Banned = 2
End Enum
 
'Cuenta multi-logeable , 1 activado 0 desactivado.
Private Const MULTI_LOG As Byte = 0

Public Function AccountUpdateFromSession(ByVal nUserIndex As Integer, ByRef sToken As String) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 19/07/2014
'Update account information.
'Return True on succeed. False otherwise.
'******************************************
    Dim nSessionID As Integer
    
    ' Validate token.
    AccountUpdateFromSession = SessionIsValidToken(sToken, nSessionID)
    
    If AccountUpdateFromSession Then
        With UserList(nUserIndex)
            ' Update account data.
            .nSessionID = nSessionID
            .AccountName = SessionGetAccountName(nSessionID)
            .AccountID = GetAccountID(.AccountName)

        ' REMOVE THIS
        Call OutputDebugString("[DEBUG] Account " & .AccountName & " updated.")
        End With
    Else
        ' Invalid token, disconnect.
        Call WriteAccountClose(nUserIndex)
        Call FlushBuffer(nUserIndex)
        Call TCP.CloseSocket(nUserIndex)
        
        ' REMOVE THIS
        Call OutputDebugString("[DEBUG] Account update failed.")
    End If
End Function
 
Public Function CreateAccount(ByVal UserIndex As Integer, ByRef sName As String, _
    ByRef sPassword As String, ByRef sPregunta As String, _
    ByRef sRespuesta As String, ByRef sEmail As String) As Boolean
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Validates and creates Account
'***************************************************
     
    ' Valid info?
    Dim sError As String
    If Not AccountInfo_Validate(sName, sPassword, sPregunta, sRespuesta, sEmail, sError) Then
        Call Protocol.WriteErrorMsg(UserIndex, sError)
        Call Protocol.FlushBuffer(UserIndex)
        Call TCP.CloseSocket(UserIndex)
        
        Exit Function
    End If
    
    Dim AccountID As Long
#If USE_DB = 1 Then
    If Not SaveAccountInfoDB(AccountID, sName, sEmail, sPassword, sPregunta, sRespuesta, 0) Then
        Exit Function
    End If
#Else
    'Guarda el password & email.
    WriteVar GetAccountPath & sName & ".cuenta", "INIT", "EMail", sEmail
    WriteVar GetAccountPath & sName & ".cuenta", "INIT", "Password", sPassword
    
    'Guarda los datos de pregunta y respuesta.
    WriteVar GetAccountPath & sName & ".cuenta", "CONTACTO", "Pregunta", sPregunta
    WriteVar GetAccountPath & sName & ".cuenta", "CONTACTO", "Respuesta", sRespuesta
    
    'Llena la cuenta con pjs nulos.
    Dim Counter As Long
    For Counter = 1 To MAX_ACCOUNT_CHARS
        WriteVar GetAccountPath & sName & ".cuenta", "PERSONAJES", "PERSONAJE" & CStr(Counter), "NoUsado"
    Next Counter
#End If

    'Envia el formulario de cuenta vacía.
    Call Protocol.WriteAccountShow(UserIndex, vbNullString)
    
    CreateAccount = True
End Function
 
Public Sub ConectarNuevoPersonaje(ByVal UserIndex As Integer, ByVal sName As String, ByVal nGender As eGenero, _
                                  ByVal nRace As eRaza, ByVal nClass As eClass, ByVal nHead As Integer, ByVal nHome As Byte)
'***************************************************
'Author: Unknown
'Last Modification: 17/06/2014 (D'Artagnan)
'Conecta un nuevo personaje.
'02/06/2014: D'Artagnan - New arguments.
'***************************************************
 
 'FALTA_DB:
    With UserList(UserIndex)
        'Agrega el personaje a la cuenta.
        If Not Account_AddChar(UserIndex, .AccountName, sName, nGender, nRace, nClass, nHead, nHome) Then
            Call WriteErrorMsg(UserIndex, "Ha ocurrido un error durante la creación del personaje.")
            Call FlushBuffer(UserIndex)
            Call CloseSocket(UserIndex)
            Exit Sub
        End If
        
        Call ConnectUser(UserIndex, sName, "", sName, False)
    End With
 
End Sub
 
Public Sub ConnectChar(ByVal UserIndex As Integer, ByVal CharSlot As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 06/07/2014
'Validates and connects Account Char.
'06/07/2014: D'Artagnan - Solve special name.
'***************************************************
    
    Dim sUserName As String
    Dim sSpecialName As String
    
#If USE_DB = 1 Then
    sUserName = SessionGetAccountCharName(UserList(UserIndex).nSessionID, CharSlot)
#Else
    sUserName = GetAccountCharName(UserList(UserIndex).AccountName, CharSlot)
#End If

    If InStr(1, sUserName, vbNullChar) > 0 Then
        sSpecialName = ReadField(1, sUserName, Asc(vbNullChar))
        sUserName = ReadField(2, sUserName, Asc(vbNullChar))
    Else
        sSpecialName = sUserName
    End If

    'No hay personaje.
    If (LenB(sUserName) = 0) Then Exit Sub
    
    Call ConnectUser(UserIndex, sUserName, "", sSpecialName, False)
    
End Sub
 
Public Sub AccountChar_Delete(ByVal UserIndex As Integer, ByRef AccountName As String, ByVal CharSlot As Byte)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 02/07/2014 (D'Artagnan)
'Deletes char.
'02/07/2014: D'Artagnan - Remove all user info from db.
'***************************************************
     
    Dim sError As String
    If Not AccountCharDelete_Validate(UserIndex, AccountName, CharSlot, sError) Then
        Call Protocol.WriteErrorMsg(UserIndex, sError)
        Call Protocol.FlushBuffer(UserIndex)
        Call TCP.CloseSocket(UserIndex)
        
        Exit Sub
    End If

#If USE_DB = 1 Then
    'UserList(UserIndex).AccountCharNames(CharSlot) = vbNullString
    'FALTA_DB: ver como eliminar un pj
    
    Dim i As Integer
    Dim nUserID As Integer
    Dim asUserInfoTables() As String
    Dim sUserInfoTables As String
    
    ' Tables which contain user information
    sUserInfoTables = "account_char_share, guild_member, guild_request, guild_votation, statictics, " & _
                      "user_attributes, user_bank, user_ban_detail, user_faction, user_flags, " & _
                      "user_guild_petitions_record, user_guild_record, user_info, " & _
                      "user_inventory, user_messages, user_pets, user_polls, user_punishment, " & _
                      "user_quest_info, user_quest_inventory, user_quest_record, user_reputation, " & _
                      "user_skills, user_spells, user_stats"
    
    ' Store them in a new array
    asUserInfoTables = Split(sUserInfoTables, ", ")
    
    'nUserID = GetUserID(UserList(UserIndex).AccountCharNames(CharSlot))
    nUserID = GetUserID(SessionGetAccountCharName(UserList(UserIndex).nSessionID, CharSlot))
    
    ' Remove character from database: xecute deletion queries.
    For i = 0 To 24
        Call ExecuteSql("DELETE FROM " & asUserInfoTables(i) & " WHERE ID_USER=" & nUserID)
    Next i
    
    Call OutputDebugString("[DEBUG] Deleted " & SessionGetAccountCharName(UserList(UserIndex).nSessionID, CharSlot) & _
                           " at slot " & CharSlot & ".")
    
    ' Remove character from session.
    Call SessionSetAccountCharName(UserList(UserIndex).nSessionID, CharSlot, vbNullString)
#Else
    Kill CharPath & GetAccountCharName(AccountName, CharSlot) & ".chr"
    WriteVar GetAccountPath & AccountName & ".cuenta", "PERSONAJES", "PERSONAJE" & CStr(CharSlot), "NoUsado"
    Call CharList_Reorder(AccountName)
#End If
    
    Call Protocol.WriteErrorMsg(UserIndex, "El personaje ha sido borrado.")
    Dim EmptyChar  As Char_Acc_Data
    Call Protocol.WriteAccountPersonaje(UserIndex, CharSlot, EmptyChar)
    Call Protocol.FlushBuffer(UserIndex)
 
End Sub
 
Private Sub CharList_Reorder(ByRef AccountName As String)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Reorder account char list.
'***************************************************
 
    Dim FreeSlot As Integer
    Dim Slot As Integer
    Slot = 1
    
    Dim UserName As String
    Do While (Slot <= MAX_ACCOUNT_CHARS)
        
        UserName = GetAccountCharName(AccountName, CByte(Slot))
        
        'El slot está vacio y no tengo un slot.
        If (UserName = vbNullString) And (FreeSlot = 0) Then
            FreeSlot = Slot
            
        ElseIf (UserName <> vbNullString) And (FreeSlot <> 0) Then
            
            'En el slot libre guardo el temporal.
            WriteVar GetAccountPath & AccountName & ".cuenta", "PERSONAJES", "PERSONAJE" & CStr(FreeSlot), UserName
            
            'Reseteo el slot en el que estaba el anterior personaje.
            WriteVar GetAccountPath & AccountName & ".cuenta", "PERSONAJES", "PERSONAJE" & CStr(Slot), ""
            
            'Muevo la posicion del bucle a el ultimo slot encontrado.
            Slot = FreeSlot
            
            'Reseteo el slot libre
            FreeSlot = 0
        End If
       
       'Aumento el contador.
       Slot = Slot + 1
    Loop
 
End Sub
 
Public Function connect(ByVal UserIndex As Integer, ByVal AccountName As String, ByVal sPassword As String, _
                        Optional ByVal sPreviousToken As String = vbNullString, _
                        Optional ByVal bCheckPassword As Boolean = True) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 20/06/2014 (D'Artagnan)
'Conecta la cuenta.
'20/06/2014: D'Artagnan - Create new session.
'***************************************************
 
    
    Dim sError As String
    Dim sToken As String
    Dim AccountID As Long
    
    ' valid?
    If Not AccountLogin_Validate(AccountID, AccountName, sPassword, sError, bCheckPassword) Then
        Call Protocol.WriteErrorMsg(UserIndex, sError)
        Call Protocol.FlushBuffer(UserIndex)
        Call TCP.CloseSocket(UserIndex)
        
        Exit Function
    End If
    
    ' Create new session.
    UserList(UserIndex).nSessionID = SessionAppend(sPreviousToken, AccountID, AccountName, sToken)
     
    ' Send char List
    Call SendCharList(UserIndex, sToken, AccountName)
    
    connect = True
    
End Function
 
Public Function Account_AddChar(ByVal UserIndex As Integer, ByVal sAccountName As String, ByVal sName As String, _
                                ByVal nGender As eGenero, ByVal nRace As eRaza, ByVal nClass As eClass, _
                                ByVal nHead As Integer, ByVal nHome As Byte) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 02/06/2014 (D'Artagnan)
'Agrega un personaje a la cuenta.
'02/06/2014: D'Artagnan - Error handling and set user info into the db.
'***************************************************
 
 On Error GoTo ErrHandler
 
    ' Next free slot
    Dim CharSlot  As Byte
    CharSlot = GetFreeSlot(UserIndex)
     
    'Encuentra slot.
    If (CharSlot = 0) Then
        Call Protocol.WriteErrorMsg(UserIndex, "No tienes espacio para más personajes.")
        Call FlushBuffer(UserIndex)
        Call CloseSocket(UserIndex)
        
        Exit Function
    End If
    
    ' Look for valid input values.
    If Not ValidCharacterData(UserIndex, sName, nRace, nGender, nHead) Then
        Exit Function
    End If

#If USE_DB = 1 Then
    ' Append user info into the database.
    Call CreateCharacter(UserIndex, sName, "", nRace, nGender, nClass, "", nHome, nHead, GetAccountID(sAccountName))
    
    UserList(UserIndex).AccountCharNames(CharSlot) = sName
#Else
    'Agrega.
    WriteVar GetAccountPath & sAccountName & ".cuenta", "PERSONAJES", "PERSONAJE" & CByte(CharSlot), sName
#End If
    
    Account_AddChar = True
    Exit Function

ErrHandler:
    Call LogError("Account_AddChar failed. Error " & Err.Number & ": " & Err.Description & ".")
    Account_AddChar = False
    
End Function
 
Public Sub SendCharList(ByVal UserIndex As Integer, ByRef sToken As String, ByVal AccountName As String)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 20/06/2014 (D'Artagnan)
'Sends account char list.
'04/06/2014: D'Artagnan - Look for the user data in the database (if enabled).
'20/06/2014: D'Artagnan - Send the session token.
'***************************************************

    Dim Slot As Long
    Dim CharDetail As Char_Acc_Data
    
#If USE_DB = 1 Then
    Dim aCharactersData(1 To MAX_ACCOUNT_CHARS) As Char_Acc_Data
    
    Call GetAccountCharacters(UserIndex, AccountName, aCharactersData)
#End If
    
    ' Send information of each character
    For Slot = 1 To MAX_ACCOUNT_CHARS
    #If USE_DB <> 1 Then
        ' Any char in slot?
        If (GetAccountCharName(AccountName, CByte(Slot)) <> vbNullString) Then
            CharDetail = GetAccountCharDetail(AccountName, CByte(Slot))
            
            ' Send character to client.
            Call Protocol.WriteAccountPersonaje(UserIndex, CByte(Slot), CharDetail)
        End If
    #Else
        ' Make sure it's not an empty item
        If (aCharactersData(Slot).Nick_Name <> vbNullString) Then
            ' Store character in session.
            Call SessionSetAccountCharName(UserList(UserIndex).nSessionID, Slot, _
                                           aCharactersData(Slot).Nick_Name)
            ' Send character to client.
            Call OutputDebugString("[DEBUG] Sending character " & aCharactersData(Slot).Nick_Name)
            Call Protocol.WriteAccountPersonaje(UserIndex, CByte(Slot), aCharactersData(Slot))
        End If
    #End If
    Next Slot
    
    ' Shows account form.
    Call Protocol.WriteAccountShow(UserIndex, sToken)
 
End Sub
 
Public Function AccountCharDelete_Validate(ByVal UserIndex As Integer, ByRef AccountName As String, _
                                           ByVal CharSlot As Byte, ByRef sError As String) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 02/07/2014 (D'Artagnan)
'Validates account char delete
'02/07/2014: D'Artagnan - Get username from database.
'***************************************************
 
    ' Valid account?
    If (AccountName = vbNullString) Then
         sError = "Cuenta inválida."
         Exit Function
    End If
    
    ' Valid slot?
    If (CharSlot = 0) Or (CharSlot > MAX_ACCOUNT_CHARS) Then
        sError = "Personaje inválido!"
        Exit Function
    End If
    
    ' Valid char?
    Dim charName As String
#If USE_DB = 1 Then
    'charName = UserList(UserIndex).AccountCharNames(CharSlot)
    charName = SessionGetAccountCharName(UserList(UserIndex).nSessionID, CharSlot)
#Else
    charName = GetAccountCharName(AccountName, CharSlot)
#End If
    If LenB(charName) = 0 Then
        sError = "Personaje inválido!"
        Exit Function
    End If
    
    ' Exists?
    Dim UserID As Long
#If USE_DB = 1 Then
    UserID = GetUserID(charName)
    If UserID = 0 Then
#Else
    If Not PersonajeExiste(charName) Then
#End If
        sError = "Personaje inexistente!"
        Exit Function
    End If
    
    ' Online?
    Dim CharIndex As Integer
    CharIndex = NameIndex(charName)
    If (CharIndex <> 0) Then
       sError = "El personaje se encuentra logeado, no puede ser eliminado."
       Exit Function
    End If
    
    ' Has guild?
    Dim GuildIndex As Integer
#If USE_DB = 1 Then
    GuildIndex = Val(GetCharData("USER_INFO", "GUILD_INDEX", UserID))
#Else
    GuildIndex = Val(GetVar(CharPath & charName & ".chr", "GUILD", "GUILDINDEX"))
#End If
    
    If GuildIndex <> 0 Then
        sError = "El personaje se encuentra en un clan, no puede ser eliminado."
        Exit Function
    End If
                   
    AccountCharDelete_Validate = True
    
End Function
 
Public Function AccountInfo_Validate(ByRef sName As String, ByRef sPassword As String, _
    ByRef sPregunta As String, ByRef sRespuesta As String, _
    ByRef sEmail As String, ByRef sError As String) As Boolean
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Checkea la creación de una nueva cuenta.
'***************************************************
 
    ' Valid name?
    sName = Trim$(sName)
    If (sName = vbNullString) Then
        sError = "El nombre de la cuenta inválido!"
        Exit Function
    End If
    
    ' Valid Password?
    sPassword = Trim$(sPassword)
    If (sPassword = vbNullString) Then
        sError = "La contraseña es inválida!"
        Exit Function
    End If
    
    ' Valid Question?
    sPregunta = Trim$(sPregunta)
    If (sPregunta = vbNullString) Then
        sError = "Falta ingresar la pregunta!"
        Exit Function
    End If
    
    ' Valid Answer?
    sRespuesta = Trim$(sRespuesta)
    If (sRespuesta = vbNullString) Then
        sError = "Falta ingresar la respuesta!"
        Exit Function
    End If
    
    ' Valid email?
    sEmail = Trim$(sEmail)
    If (sEmail = vbNullString) Then
        sError = "Falta ingresar el email!"
        Exit Function
    End If
    
#If USE_DB = 1 Then
    If AccountEmailExists(sEmail) Then
        sError = "Ya existe una cuenta asociada al email!"
        Exit Function
    End If
#End If
    
    ' Valid name chars?
    If Not AsciiValidos(sName, False) Then
        sError = "El nombre posee carácteres inválidos."
        Exit Function
    End If
    
    ' Valid Question/Answer chars?
    If Not AsciiValidos(sPregunta, False) Or Not AsciiValidos(sRespuesta, False) Then
        sError = "La pregunta secreta o la respuesta poseen carácteres inválidos."
        Exit Function
    End If

    ' Already exists?
#If USE_DB = 1 Then
    Dim AccountID As Long
    AccountID = GetAccountID(sName)
    If AccountID <> 0 Then
#Else
    If FileExist(sName) Then
#End If
        sError = "Ya existe una cuenta con ese nombre."
        Exit Function
    End If
    
    AccountInfo_Validate = True
   
End Function
 
Public Function AccountLogin_Validate(ByRef AccountID As Long, ByRef AccountName As String, ByRef sPassword As String, _
                                      ByRef sError As String, Optional ByVal bCheckPassword As Boolean = True) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 18/06/2014
'Validates account login.
'18/06/2014: D'Artagnan - Optional password checking.
'***************************************************

    ' Valid name?
    AccountName = Trim$(AccountName)
    If (AccountName = vbNullString) Then
        sError = "El nombre de la es cuenta inválido."
        Exit Function
    End If
    
    ' Valid name chars?
    If Not AsciiValidos(AccountName, False) Then
        sError = "El nombre posee carácteres inválidos."
        Exit Function
    End If

    ' Exists?
    Dim CurrentPassword As String
    Dim Banned As Byte
    
#If USE_DB = 1 Then
    Dim iStatus As Integer
    AccountID = GetAccountID(AccountName, CurrentPassword, , , , iStatus)
    If AccountID <> 0 Then
        Banned = CByte(IIf(iStatus = eAccountStatus.Banned, 1, 0))
    Else
#Else
    If FileExist(AccountName) Then
        CurrentPassword = GetAccountPassword(AccountName, AccountID)
        Banned = GetAccountBanned(AccountName)
    Else
#End If
        sError = "No existe una cuenta con ese nombre."
        Exit Function
    End If
    
    ' Valid Password?
    If bCheckPassword Then
        sPassword = Trim$(sPassword)
        If (sPassword = vbNullString) Or CurrentPassword <> sPassword Then
            sError = "La contraseña es incorrecta."
            Exit Function
        End If
    End If
    
    ' Banned?
    If Banned = 1 Then
        sError = "La cuenta está baneada."
        Exit Function
    End If
    
    AccountLogin_Validate = True
               
End Function
 
Public Function GetAccountCharDetail(ByVal AccountName As String, ByVal CharSlot As Byte) As Char_Acc_Data
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns account char details.
'***************************************************
    
#If USE_DB = 1 Then
    'FALTA_DB: mandar todo desde db?
#Else
   
    Dim CharReader As New clsIniManager
    Dim UserName As String
     
    UserName = GetAccountCharName(AccountName, CharSlot)
     
    ' Char Exists?
    If Not FileExist(CharPath & UserName & ".chr") Then Exit Function
     
    ' Parse file.
    CharReader.Initialize CharPath & UserName & ".chr"
     
    With GetAccountCharDetail
        ' General
        .Nick_Name = UserName
        .Muerto = Val(CharReader.GetValue("FLAGS", "Muerto")) = 1
        .Nivel = Val(CharReader.GetValue("STATS", "ELV"))
        
        ' Position
        Dim Map As Integer
        Map = Val(ReadField(1, CharReader.GetValue("INIT", "Position"), Asc("-")))
        
        'Valid?
        If MapaValido(Map) Then
            If MapInfo(Map).Name <> vbNullString Then
                .Pos_Map = MapInfo(Map).Name
            Else
                .Pos_Map = "Mapa desconocido"
            End If
        End If
        
        ' Char data
        With .Character
            .body = Val(CharReader.GetValue("INIT", "Body"))
            .Head = Val(CharReader.GetValue("INIT", "Head"))
            .WeaponAnim = Val(CharReader.GetValue("INIT", "Arma"))
            .CascoAnim = Val(CharReader.GetValue("INIT", "Casco"))
            .ShieldAnim = Val(CharReader.GetValue("INIT", "Escudo"))
        End With
    End With

#End If
 
End Function

Public Function IsAccountLogged(ByRef AccountName As String, ByVal AccountID As Long) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Checkea si la cuenta está logeada.
'***************************************************
   
    ' Allow always
    If (MULTI_LOG <> 0) Then
        Exit Function
    End If
     
    Dim Counter As Long
    For Counter = 1 To LastUser
#If USE_DB = 1 Then
        If UserList(Counter).AccountID = AccountID Then
#Else
        If UCase$(UserList(Counter).AccountName) = UCase$(AccountName) Then
#End If
            IsAccountLogged = True
            Exit Function
        End If
    Next Counter
 
End Function
 
Public Function GetAccountPath() As String
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Dir de las cuentas.
'***************************************************
 
    GetAccountPath = App.Path & "\Accounts\"
     
    'No existe el directorio?
    If Not FileExist(GetAccountPath, vbDirectory) Then MkDir GetAccountPath
 
End Function
 
Private Function GetFreeSlot(ByVal UserIndex As Integer) As Byte
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns first free slot.
'***************************************************
 
    Dim AccountName As String
    AccountName = UserList(UserIndex).AccountName
    
    Dim charName As String
    Dim Slot As Long
    For Slot = 1 To MAX_ACCOUNT_CHARS
    
#If USE_DB = 1 Then
        'charName = UserList(UserIndex).AccountCharNames(Slot)
        charName = SessionGetAccountCharName(UserList(UserIndex).nSessionID, Slot)
#Else
        charName = GetAccountCharName(AccountName, CByte(Slot))
#End If
        If LenB(charName) = 0 Then
           GetFreeSlot = CByte(Slot)
           Exit Function
        End If
    Next Slot
    
End Function
 
Private Function GetAccountBanned(ByVal AccountName As String, ByVal AccountID As Long) As Byte
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Checkea si la cuenta está baneada.
'***************************************************

#If USE_DB = 1 Then
    GetAccountBanned = CByte(IIf(Val(GetAccountData("STATUS", AccountID)) = eAccountStatus.Banned, 1, 0))
#Else
    GetAccountBanned = Val(GetVar(GetAccountPath & AccountName & ".cuenta", "INIT", "Ban"))
#End If

End Function
 
Private Function GetAccountPassword(ByRef AccountName As String, ByVal AccountID As Long) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Devuelve la pass de una cuenta.
'***************************************************

#If USE_DB = 1 Then
    GetAccountPassword = GetAccountData("PASSWORD", AccountID)
#Else
    GetAccountPassword = GetVar(GetAccountPath & AccountName & ".cuenta", "INIT", "Password")
#End If

End Function
 
Public Function GetAccountQuestion(ByRef AccountName As String, ByVal AccountID As Long) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns secret question.
'***************************************************

#If USE_DB = 1 Then
    GetAccountQuestion = GetAccountData("SECRET_QUESTION", AccountID)
#Else
    GetAccountQuestion = GetVar(GetAccountPath & AccountName & ".cuenta", "CONTACTO", "Pregunta")
#End If

End Function
 
Public Function GetAccountAnswer(ByRef AccountName As String, ByVal AccountID As Long) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns secret question's answer.
'***************************************************
 
#If USE_DB = 1 Then
    GetAccountAnswer = GetAccountData("ANSWER", AccountID)
#Else
    GetAccountAnswer = GetVar(GetAccountPath & AccountName & ".cuenta", "CONTACTO", "Respuesta")
#End If
 
End Function

Private Sub GetAccountCharacters(ByVal nUserIndex As Integer, ByVal sAccountName As String, _
                                 ByRef aBuffer() As Char_Acc_Data)
'***************************************************
'Author: D'Artagnan
'Creation Date: 04/06/2014
'Last Modification: -
'Fill the buffer with the user(s) info stored in the specified account.
'***************************************************

On Error GoTo ErrHandler

    Dim nSlot As Integer
    Dim nAccountID As Integer
    Dim nCurrentCharacterID As Integer
    Dim currentCharacter As Char_Acc_Data
    Dim rsQuery(0 To 2) As Recordset
    
    ' Get Account ID by name
    nAccountID = GetAccountID(sAccountName)
    
    ' Get those characters which match with the account ID
    Set rsQuery(0) = ExecuteSql("SELECT ID_USER, NAME, LAST_POS, BODY, HEAD, WEAPON_ANIM, SHIELD_ANIM, " & _
                                "HELMET_ANIM FROM user_info WHERE ID_ACCOUNT=" & CStr(nAccountID))
    
    ' Iterate until reach the maximum slots
    For nSlot = 1 To MAX_ACCOUNT_CHARS
        ' Less than MAX_ACCOUNT_CHARS slots
        If rsQuery(0).EOF Then Exit Sub
        
        With currentCharacter
            ' User ID
            nCurrentCharacterID = CInt(rsQuery(0).Fields("ID_USER"))
            
            ' General
            .Nick_Name = CStr(rsQuery(0).Fields("NAME"))
            .Pos_Map = CStr(rsQuery(0).Fields("LAST_POS"))
            
            ' Level
            Set rsQuery(1) = ExecuteSql("SELECT NIVEL FROM user_stats WHERE ID_USER=" & _
                                        CStr(nCurrentCharacterID))
            .Nivel = CInt(rsQuery(1).Fields("NIVEL"))
            
            ' Dead flag
            Set rsQuery(1) = ExecuteSql("SELECT MUERTO FROM user_flags WHERE ID_USER=" & _
                                        CStr(nCurrentCharacterID))
            .Muerto = CInt(rsQuery(1).Fields("MUERTO"))
          
            ' Graphics
            .Character.body = CInt(rsQuery(0).Fields("BODY"))
            .Character.Head = CInt(rsQuery(0).Fields("HEAD"))
            .Character.WeaponAnim = CInt(rsQuery(0).Fields("WEAPON_ANIM"))
            .Character.ShieldAnim = CInt(rsQuery(0).Fields("SHIELD_ANIM"))
            .Character.CascoAnim = CInt(rsQuery(0).Fields("HELMET_ANIM"))
            
            If .Nick_Name <> vbNullString Then
                ' UserList(nUserIndex).AccountCharNames(nSlot) = .Nick_Name
                Call SessionSetAccountCharName(UserList(nUserIndex).nSessionID, _
                                               nSlot, .Nick_Name)
            End If
        End With
        
        ' Store data in the buffer
        aBuffer(nSlot) = currentCharacter
        
        ' Free
        Set rsQuery(1) = Nothing
        
        ' Next row
        rsQuery(0).MoveNext
    Next nSlot
    
    ' Free
    Set rsQuery(0) = Nothing
    
    Exit Sub

ErrHandler:
    Call LogError("Error " & Err.Number & " in GetAccountCharacters(). " & Err.Description)
    
End Sub

Private Function GetAccountCharName(ByRef AccountName As String, ByVal CharSlot As Byte) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns Account char name (if exists)
'***************************************************
 
    Dim sName As String
    sName = GetVar(GetAccountPath & AccountName & ".cuenta", "PERSONAJES", "PERSONAJE" & CStr(CharSlot))
    
    If (sName = "NoUsado") Then sName = vbNullString
    
    GetAccountCharName = sName
    
End Function

#End If ' ACCOUNTS
