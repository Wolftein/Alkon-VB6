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

Public Declare Sub OutputDebugString Lib "kernel32" Alias "OutputDebugStringA" (ByVal lpOutputString As String)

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
On Error GoTo ErrHandler
  
    Dim nSessionId As Integer
    
    ' Validate token.
    AccountUpdateFromSession = SessionIsValidToken(sToken, nSessionId, UserList(nUserIndex).ip, UserList(nUserIndex).ClientTempCode)

    If AccountUpdateFromSession Then
        With UserList(nUserIndex)
            ' Update account data.
            .AccountName = SessionGetAccountName(nSessionId)
            .accountId = GetAccountID(.AccountName)
            .nSessionId = nSessionId
            AccountUpdateFromSession = LenB(.AccountName) > 0
        End With
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountUpdateFromSession de modAccount.bas")
End Function

Public Function AccountIsPremium(ByVal nAccountID As Integer) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 29/04/2015
'
'******************************************
On Error GoTo ErrHandler
  
    Dim rsQuery As ADODB.Recordset
    
    Set rsQuery = ExecuteSql("SELECT COUNT(1) FROM PREMIUM_EMAILS AS PE " & _
                             "INNER JOIN ACCOUNT_INFO AS AI ON AI.ID_ACCOUNT=" & CStr(nAccountID) & _
                             " WHERE PE.EMAIL=AI.EMAIL")
    
    AccountIsPremium = CInt(rsQuery.Fields(0)) > 0
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountIsPremium de modAccount.bas")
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
On Error GoTo ErrHandler
  
     
    ' Valid info?
    Dim sError As String
    
#If USE_MQ Then
    ' Validate if the ProxySender is connected
    If frmMain.sckProxySender.State <> sckConnected Then
        Call Protocol.WriteErrorMsg(UserIndex, "No se puede crear una cuenta en este momento, intentelo nuevamente más tarde.", False)
        Exit Function
    End If
#End If
    
    
    If Not AccountInfo_Validate(sName, sPassword, sPregunta, sRespuesta, sEmail, sError) Then
        Call Protocol.WriteErrorMsg(UserIndex, sError, False)
        Exit Function
    End If
    
    Dim accountId As Long

    If SaveAccountInfoDB(accountId, sName, sEmail, sPassword, sPregunta, sRespuesta, 0) Then
        
        ' Get an active session and set the accountid and sessionid.
        Dim Token As Integer
        UserList(UserIndex).accountId = accountId
        UserList(UserIndex).nSessionId = SessionAppend(vbNullString, accountId, sName, "", "", "")
        
        #If USE_MQ Then
            'Send the confirmation email
            Dim randomCode As String
            randomCode = GenerateRandomCode(32)
            Call frmMain.sckProxySender.SendData(PrepareEmailMessageAccountCreate(sEmail, sName, randomCode, accountId))
        #End If

    Else
        Exit Function
    End If

    
    CreateAccount = True
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CreateAccount de modAccount.bas")
End Function
 
Public Sub ConectarNuevoPersonaje(ByVal UserIndex As Integer, ByVal sName As String, ByVal nGender As eGenero, _
                                  ByVal nRace As eRaza, ByVal nClass As eClass, ByVal nHead As Integer, ByVal nHome As Byte)
'***************************************************
'Author: Unknown
'Last Modification: 17/06/2014 (D'Artagnan)
'Conecta un nuevo personaje.
'02/06/2014: D'Artagnan - New arguments.
'***************************************************
On Error GoTo ErrHandler
  
 
 'FALTA_DB:
    With UserList(UserIndex)
        'Agrega el personaje a la cuenta.
        If Account_AddChar(UserIndex, .AccountName, sName, nGender, nRace, nClass, nHead, nHome) Then
            ' Now we are passing the .ID to the ConnectUser because that property is already filled with the right
            ' id after the creation of the character.
            Call ConnectUser(UserIndex, sName, .ID, sName, False)
        End If
    End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ConectarNuevoPersonaje de modAccount.bas")
End Sub
 
Public Function ConnectChar(ByVal UserIndex As Integer, ByVal CharSlot As Byte) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 28/10/2014
'Validates and connects Account Char.
'Return True if the character has been successfully connected.
'False otherwise.
'06/07/2014: D'Artagnan - Solve special name.
'28/10/2014: D'Artagnan - Return value.
'***************************************************
On Error GoTo ErrHandler
  
    Dim sUserName As String
    Dim sSpecialName As String

    Dim SessionCharacter As SessionCharacter
    SessionCharacter = SessionGetAccountCharacter(UserList(UserIndex).nSessionId, CharSlot)
    
    sUserName = SessionCharacter.charName

    If InStr(1, sUserName, vbNullChar) > 0 Then
        sSpecialName = ReadField(1, sUserName, Asc(vbNullChar))
        sUserName = ReadField(2, sUserName, Asc(vbNullChar))
    Else
        sSpecialName = sUserName
    End If

    'No hay personaje.
    If (LenB(sUserName) = 0) Then Exit Function
    
    ConnectChar = ConnectUser(UserIndex, sUserName, SessionCharacter.charId, sSpecialName, False)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ConnectChar de modAccount.bas")
End Function
 
Public Sub AccountChar_Delete(ByVal UserIndex As Integer, ByRef accountId As Long, ByVal CharSlot As Byte, ByRef AccountAnswer As String)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 02/07/2014 (D'Artagnan)
'Deletes char.
'02/07/2014: D'Artagnan - Remove user from database.
'***************************************************
On Error GoTo ErrHandler
  
    
    Dim sError As String
    If Not AccountCharDelete_Validate(UserIndex, UserList(UserIndex).AccountName, CharSlot, AccountAnswer, sError) Then
        Call Protocol.WriteErrorMsg(UserIndex, sError)
        Call Protocol.FlushBuffer(UserIndex)
        Call TCP.CloseSocket(UserIndex)
        
        Exit Sub
    End If
    
    Dim I As Integer
    Dim nUserID As Long
    Dim asUserInfoTables() As String
    Dim sUserInfoTables As String
    
    ' Get the char list
    Dim charList() As Char_Acc_Data
    ReDim charList(1 To MAX_ACCOUNT_CHARS)
    Call GetAccountCharacters(UserIndex, accountId, charList)
       
    nUserID = charList(CharSlot).ID
        
    If nUserID < 0 Then
        Call Protocol.WriteErrorMsg(UserIndex, "Error al eliminar el personaje. Contacte a un administrador.")
        Call Protocol.FlushBuffer(UserIndex)
        Call TCP.CloseSocket(UserIndex)
    End If
    
    
     Dim freq As Currency
            Dim ret As Long
            Dim started As Currency
            Dim ended As Currency
            
            ret = QueryPerformanceFrequency(freq)
            ret = QueryPerformanceCounter(started)
            
      

    'IglorioN 2018-09-15: Replaced the delete iteration with a stored procedure for better performance and single DB connection.
    ' Tables which contain user information.
    'sUserInfoTables = "account_char_share, guild_member, guild_request, guild_votation, statictics, " & _
                      "user_attributes, user_bank, user_ban_detail, user_faction, USER_FLAGS, " & _
                      "user_guild_petitions_record, user_guild_record, user_info, " & _
                      "user_inventory, user_messages, user_pets, user_polls, user_punishment, " & _
                      "user_quest_info, user_quest_inventory, user_quest_record, user_reputation, " & _
                      "user_skills, user_spells, user_stats"
                      
                      
    
    ' Store them in a new array.
    'asUserInfoTables = Split(UCase$(sUserInfoTables), ", ")
    


    'For I = 0 To UBound(asUserInfoTables)
        'Call ExecuteSql("DELETE FROM " & asUserInfoTables(I) & " WHERE ID_USER=" & nUserID)
    'Next I
    
    Dim Cmd As ADODB.Command
    Set Cmd = New ADODB.Command
    
    Cmd.CommandType = adCmdStoredProc
    Cmd.CommandText = "sp_deletechar"
    
    Cmd.Parameters.Append Cmd.CreateParameter("userID", adInteger, adParamInput, 1, nUserID)
    
    Call ExecuteSqlCommand(Cmd)
    
    Set Cmd = Nothing
    
    ' Remove character from session.
    Call SessionRemoveAccountCharName(UserList(UserIndex).nSessionId, CharSlot)
    
    Call WriteAccountRemoveChar(UserIndex, CharSlot)
    Call Protocol.FlushBuffer(UserIndex)

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccountChar_Delete de modAccount.bas")
End Sub
 
Private Sub CharList_Reorder(ByRef AccountName As String)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Reorder account char list.
'***************************************************
On Error GoTo ErrHandler
  
 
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
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CharList_Reorder de modAccount.bas")
End Sub
 
Public Function connect(ByVal UserIndex As Integer, ByRef AccountName As String, ByRef sPassword As String, _
                        Optional ByRef sPreviousToken As String = vbNullString, _
                        Optional ByVal bCheckPassword As Boolean = True, Optional ByRef ClientTempCode As String = "") As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 20/06/2014 (D'Artagnan)
'Conecta la cuenta.
'20/06/2014: D'Artagnan - Create new session.
'***************************************************
On Error GoTo ErrHandler
  
    Dim sError As String
    Dim sToken As String
    Dim accountId As Long
    Dim nSessionId As Integer
    
    ' valid?
    If Not AccountLogin_Validate(accountId, AccountName, sPassword, sError, bCheckPassword) Then
        Call Protocol.WriteErrorMsg(UserIndex, sError)
        Call Protocol.FlushBuffer(UserIndex)
        Call TCP.CloseSocket(UserIndex)
        
        Exit Function
    End If
    
    ' Create new session.
    nSessionId = SessionAppend(sPreviousToken, accountId, AccountName, sToken, UserList(UserIndex).ip, ClientTempCode)
    If nSessionId = -1 Then Exit Function
    UserList(UserIndex).nSessionId = nSessionId
    
    ' Send char List
    Call SendCharList(UserIndex, sToken, accountId)
    
    connect = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function connect de modAccount.bas")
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

    ' Append user info into the database.
    Call CreateCharacter(UserIndex, sName, "", nRace, nGender, nClass, "", nHome, nHead, GetAccountID(sAccountName))
    
    UserList(UserIndex).AccountCharNames(CharSlot) = sName
    
    Account_AddChar = True
    Exit Function

ErrHandler:
    Call LogError("Account_AddChar failed. Error " & Err.Number & ": " & Err.Description & ".")
    Account_AddChar = False
    
End Function
 
Public Sub SendCharList(ByVal UserIndex As Integer, ByRef sToken As String, ByVal accountId As Long)
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 20/06/2014 (D'Artagnan)
'Sends account char list.
'04/06/2014: D'Artagnan - Look for the user data in the database (if enabled).
'20/06/2014: D'Artagnan - Send the session token.
'***************************************************
On Error GoTo ErrHandler
  

    Dim Slot As Long
    Dim CharDetail As Char_Acc_Data
    
#If USE_DB = 1 Then
    Dim aCharactersData(1 To MAX_ACCOUNT_CHARS) As Char_Acc_Data
    
    Call GetAccountCharacters(UserIndex, accountId, aCharactersData)
#End If
    
    ' Send information of each character.
    For Slot = 1 To MAX_ACCOUNT_CHARS
        ' Make sure it's not an empty item.
        If (aCharactersData(Slot).Nick_Name <> vbNullString) Then
            ' Store character in session.
            Call SessionSetAccountCharacterData(UserList(UserIndex).nSessionId, Slot, _
                                           aCharactersData(Slot).Nick_Name, aCharactersData(Slot).ID)
                                           
            ' Send character to client.
            Call Protocol.WriteAccountPersonaje(UserIndex, CByte(Slot), aCharactersData(Slot))
        End If
    Next Slot
    
    ' Shows account form.
    Call Protocol.WriteAccountShow(UserIndex, sToken)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendCharList de modAccount.bas")
End Sub
 
Public Function AccountCharDelete_Validate(ByVal UserIndex As Integer, ByRef AccountName As String, _
                                           ByVal CharSlot As Byte, ByRef AccountAnswer As String, ByRef sError As String) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 29/10/2014 (D'Artagnan)
'Validates account char delete
'02/07/2014: D'Artagnan - Get username from database.
'29/10/2014: D'Artagnan - Ban check.
'***************************************************
On Error GoTo ErrHandler
  
 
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
    charName = SessionGetAccountCharName(UserList(UserIndex).nSessionId, CharSlot)
#Else
    charName = GetAccountCharName(AccountName, CharSlot)
#End If
    If LenB(charName) = 0 Then
        sError = "Personaje inválido!"
        Exit Function
    End If
    
    Dim userID As Long
    Dim sPassword As String
    Dim isBanned As Boolean
    
    Call GetCharInfo(charName, userID, sPassword, isBanned)
    
    
    ' Valid account answer?
    Dim nUserID As Long
    Dim StoredAccAnswer As String
    Dim nAccountID As Long
    nUserID = GetUserID(SessionGetAccountCharName(UserList(UserIndex).nSessionId, CharSlot))
    nAccountID = GetAccountIDByUserID(CLng(nUserID))
    StoredAccAnswer = GetAccountAnswer(AccountName, nAccountID)
    If StoredAccAnswer <> AccountAnswer Then
        sError = "El token ingresado es inválido."
        Exit Function
    End If
                   
    
    ' Exists?
#If USE_DB = 1 Then
    If userID = 0 Then
#Else
    If Not PersonajeExiste(charName) Then
#End If
        sError = "Personaje inexistente!"
        Exit Function
    End If
    
    ' Ban check
    If isBanned Then
        sError = "Este personaje no puede ser eliminado."
        Exit Function
    End If
    
    ' Online?
    Dim CharIndex As Integer
    CharIndex = NameIndex(charName)
    If (CharIndex <> 0) Then
       sError = "El personaje está conectado, no puede ser eliminado."
       Exit Function
    End If
    
    ' Has guild?
    Dim GuildIndex As Integer
#If USE_DB = 1 Then
    GuildIndex = Val(GetCharData("USER_INFO", "GUILD_INDEX", userID))
#Else
    GuildIndex = Val(GetVar(CharPath & charName & ".chr", "GUILD", "GUILDINDEX"))
#End If
    
    If GuildIndex <> 0 Then
        sError = "El personaje se encuentra en un clan, no puede ser eliminado."
        Exit Function
    End If
                   
    ' Is Level 30 or more
    Dim CharLevel As Integer
    CharLevel = Val(GetCharData("USER_STATS", "NIVEL", userID))
    If CharLevel > 30 Then
        sError = "No puedes borrar personajes nivel 30 a superiores."
        Exit Function
    End If
    
    AccountCharDelete_Validate = True
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountCharDelete_Validate de modAccount.bas")
End Function
 
Public Function AccountInfo_Validate(ByRef sName As String, ByRef sPassword As String, _
    ByRef sPregunta As String, ByRef sRespuesta As String, _
    ByRef sEmail As String, ByRef sError As String) As Boolean
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 07/11/2014 (D'Artagnan)
'Checkea la creación de una nueva cuenta.
'07/11/2014: D'Artagnan - Check maximum fields length.
'***************************************************
On Error GoTo ErrHandler
  
    AccountInfo_Validate = False
    
    ' Valid name?
    sName = Trim$(sName)
    If (sName = vbNullString) Then
        sError = "El nombre de la cuenta es inválido."
        Exit Function
    End If
    
    ' Maximum account name length.
    If Len(sName) > 30 Then
        sError = "El nombre de la cuenta es demasiado extenso."
        Exit Function
    End If
    
    ' Valid Password?
    sPassword = Trim$(sPassword)
    If (sPassword = vbNullString) Then
        sError = "La contraseña es inválida."
        Exit Function
    End If
    
    ' Maximum password length.
    If Len(sPassword) > 32 Then
        sError = "La contraseña es demasiado extensa."
        Exit Function
    End If
    
    ' Valid Question?
    sPregunta = Trim$(sPregunta)
    If (sPregunta = vbNullString) Then
        sError = "Falta ingresar la pregunta."
        Exit Function
    End If
    
    ' Maximum question length.
    If Len(sPregunta) > 50 Then
        sError = "La pregunta es demasiado extensa."
        Exit Function
    End If

    ' Maximum answer length.
    If Len(sEmail) > 50 Then
        sError = "La respuesta es demasiado extensa."
        Exit Function
    End If
    
    ' Valid email?
    sEmail = Trim$(sEmail)
    If (sEmail = vbNullString) Then
        sError = "Falta ingresar el email."
        Exit Function
    End If
    
    ' Maximum email length.
    If Len(sEmail) > 50 Then
        sError = "La dirección de correo es demasiado extensa."
        Exit Function
    End If
    
#If USE_DB = 1 Then
    If AccountEmailExists(sEmail) Then
        sError = "Ya existe una cuenta asociada al email."
        Exit Function
    End If
#End If
    
    ' Valid name chars?
    If Not AsciiValidos(sName, False, True, False) Then
        sError = "El nombre posee carácteres inválidos."
        Exit Function
    End If
    

    ' Already exists?
#If USE_DB = 1 Then
    Dim accountId As Long
    accountId = GetAccountID(sName)
    If accountId <> 0 Then
#Else
    If FileExist(sName) Then
#End If
        sError = "Ya existe una cuenta con ese nombre."
        Exit Function
    End If
    
    AccountInfo_Validate = True
   
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountInfo_Validate de modAccount.bas")
End Function
 
Public Function AccountLogin_Validate(ByRef accountId As Long, ByRef AccountName As String, ByRef sPassword As String, _
                                      ByRef sError As String, Optional ByVal bCheckPassword As Boolean = True) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 18/06/2014
'Validates account login.
'18/06/2014: D'Artagnan - Optional password checking.
'***************************************************
On Error GoTo ErrHandler

    Dim CurrentPassword As String
    Dim AccountData As tAccountData

    ' Valid name?
    AccountName = Trim$(AccountName)
    If (AccountName = vbNullString) Then
        sError = "El nombre de la cuenta es inválido."
        Exit Function
    End If
    
    ' Valid name chars?
    If Not AsciiValidos(AccountName, False, True) Then
        sError = "El nombre posee carácteres inválidos."
        Exit Function
    End If

    ' Exists?
    AccountData = GetAccount(AccountName)

    If bCheckPassword Then
        If AccountData.ID <= 0 Or AccountData.Password <> sPassword Then
            sError = "Los datos ingresados son incorrectos. Por favor, verifique el nombre de cuenta y " & _
                     "su clave de acceso e intente nuevamente."
            Exit Function
        End If
    End If
    
    ' Banned?
    If AccountData.Status = eAccountStatus.Banned Then
        sError = "La cuenta está baneada."
        Exit Function
    End If

    accountId = AccountData.ID
    AccountLogin_Validate = True
               
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountLogin_Validate de modAccount.bas")
End Function
 
Public Function GetAccountCharDetail(ByVal AccountName As String, ByVal CharSlot As Byte) As Char_Acc_Data
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns account char details.
'***************************************************
On Error GoTo ErrHandler
  
    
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
        .bSailing = Val(CharReader.GetValue("FLAGS", "Navegando")) = 1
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
            .head = Val(CharReader.GetValue("INIT", "Head"))
            .WeaponAnim = Val(CharReader.GetValue("INIT", "Arma"))
            .CascoAnim = Val(CharReader.GetValue("INIT", "Casco"))
            .ShieldAnim = Val(CharReader.GetValue("INIT", "Escudo"))
        End With
    End With

#End If
 
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountCharDetail de modAccount.bas")
End Function

Public Function IsAccountLogged(ByRef AccountName As String, ByVal accountId As Long) As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Checkea si la cuenta está logeada.
'***************************************************
On Error GoTo ErrHandler
  
   
    ' Allow always
    If (MULTI_LOG <> 0) Then
        Exit Function
    End If
     
    Dim Counter As Long
    For Counter = 1 To LastUser
#If USE_DB = 1 Then
        If UserList(Counter).accountId = accountId Then
#Else
        If UCase$(UserList(Counter).AccountName) = UCase$(AccountName) Then
#End If
            IsAccountLogged = True
            Exit Function
        End If
    Next Counter
 
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function IsAccountLogged de modAccount.bas")
End Function
 
Public Function GetAccountPath() As String
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Dir de las cuentas.
'***************************************************
On Error GoTo ErrHandler
  
 
    GetAccountPath = App.Path & "\Accounts\"
     
    'No existe el directorio?
    If Not FileExist(GetAccountPath, vbDirectory) Then MkDir GetAccountPath
 
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountPath de modAccount.bas")
End Function
 
Private Function GetFreeSlot(ByVal UserIndex As Integer) As Byte
'***************************************************
'Author: ZaMa
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns first free slot.
'***************************************************
On Error GoTo ErrHandler
  
 
    Dim AccountName As String
    AccountName = UserList(UserIndex).AccountName
    
    Dim charName As String
    Dim Slot As Long
    
    For Slot = 1 To MAX_ACCOUNT_CHARS
#If USE_DB = 1 Then
        charName = SessionGetAccountCharName(UserList(UserIndex).nSessionId, Slot)
#Else
        charName = GetAccountCharName(AccountName, CByte(Slot))
#End If
        If LenB(charName) = 0 Or charName = vbNullString Then
           GetFreeSlot = CByte(Slot)
           Exit Function
        End If
    Next Slot
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetFreeSlot de modAccount.bas")
End Function
 
Private Function GetAccountBanned(ByVal AccountName As String, ByVal accountId As Long) As Byte
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Checkea si la cuenta está baneada.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    GetAccountBanned = CByte(IIf(Val(GetAccountData("STATUS", accountId)) = eAccountStatus.Banned, 1, 0))
#Else
    GetAccountBanned = Val(GetVar(GetAccountPath & AccountName & ".cuenta", "INIT", "Ban"))
#End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountBanned de modAccount.bas")
End Function

Public Function GetAccount(ByRef AccountName As String) As tAccountData
On Error GoTo ErrHandler:
    
    Dim strQuery As String
    Dim rsQuery As Recordset
    Dim AccountData As tAccountData
    
    strQuery = "SELECT " & _
        "ID_ACCOUNT, " & _
        "NAME, " & _
        "EMAIL, " & _
        "PASSWORD, " & _
        "ANSWER AS TOKEN, " & _
        "ACTIVATION_CODE, " & _
        "STATUS, " & _
        "BAN_DETAIL, " & _
        "CREATION_DATE, " & _
        "CREATION_TIME, " & _
        "PROFILE_NAME, " & _
        "BANK_GOLD, " & _
        "BANK_PASSWORD " & _
    "FROM account_info " & _
    "WHERE NAME = '" & AccountName & "'"
    
    
    Set rsQuery = ExecuteSql(strQuery)
    
    If rsQuery.RecordCount <= 0 Then
        Exit Function
    End If
        
    With AccountData
        .ID = rsQuery.Fields("ID_ACCOUNT")
        .Name = rsQuery.Fields("NAME")
        .Email = rsQuery.Fields("EMAIL")
        .Password = rsQuery.Fields("PASSWORD")
        .Token = rsQuery.Fields("TOKEN")
        .ActivationCode = rsQuery.Fields("ACTIVATION_CODE")
        .Status = CByte(rsQuery.Fields("STATUS"))
        .BanDetail = rsQuery.Fields("BAN_DETAIL")
        .CreationDate = GetNormalizedDate(rsQuery.Fields("CREATION_DATE"), rsQuery.Fields("CREATION_TIME"))
        
        If Not IsNull(rsQuery.Fields("PROFILE_NAME")) Then
            .ProfileName = rsQuery.Fields("PROFILE_NAME")
        End If
        
        .BankGold = CLng(rsQuery.Fields("BANK_GOLD"))
        .BankPassword = rsQuery.Fields("BANK_PASSWORD")
    End With
    
    GetAccount = AccountData
        
    Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccount de modAccount.bas")
    
End Function

Private Function GetNormalizedDate(ByRef datePart As String, ByRef timePart As String) As String
    
    timePart = Replace$(timePart, "a.m.", "AM")
    timePart = Replace$(timePart, "p.m.", "PM")
    
    GetNormalizedDate = datePart & " " & timePart
    
End Function



Public Function GetAccountIDByUserID(ByVal nUserID As Long) As Long
'***************************************************
'Author: D'Artagnan
'Date: 05/01/2015
'Return the account ID associated with the specified user ID.
'***************************************************
On Error GoTo ErrHandler
  
    GetAccountIDByUserID = CLng(GetCharData("USER_INFO", "ID_ACCOUNT", nUserID))
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountIDByUserID de modAccount.bas")
End Function
 
Private Function GetAccountPassword(ByRef AccountName As String, ByVal accountId As Long) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Devuelve la pass de una cuenta.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    GetAccountPassword = GetAccountData("PASSWORD", accountId)
#Else
    GetAccountPassword = GetVar(GetAccountPath & AccountName & ".cuenta", "INIT", "Password")
#End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountPassword de modAccount.bas")
End Function
 
Public Function GetAccountQuestion(ByRef AccountName As String, ByVal accountId As Long) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns secret question.
'***************************************************
On Error GoTo ErrHandler
  

#If USE_DB = 1 Then
    GetAccountQuestion = GetAccountData("SECRET_QUESTION", accountId)
#Else
    GetAccountQuestion = GetVar(GetAccountPath & AccountName & ".cuenta", "CONTACTO", "Pregunta")
#End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountQuestion de modAccount.bas")
End Function
 
Public Function GetAccountAnswer(ByRef AccountName As String, ByVal accountId As Long) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns secret question's answer.
'***************************************************
On Error GoTo ErrHandler
  
 
#If USE_DB = 1 Then
    GetAccountAnswer = GetAccountData("ANSWER", accountId)
#Else
    GetAccountAnswer = GetVar(GetAccountPath & AccountName & ".cuenta", "CONTACTO", "Respuesta")
#End If
 
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountAnswer de modAccount.bas")
End Function

Private Sub GetAccountCharacters(ByVal nUserIndex As Integer, ByVal accountId As Long, _
                                 ByRef aBuffer() As Char_Acc_Data)
'***************************************************
'Author: D'Artagnan
'Creation Date: 04/06/2014
'Last Modification: -
'Fill the buffer with the user(s) info stored in the specified account.
'***************************************************
On Error GoTo ErrHandler
  



    Dim nSlot As Integer
    Dim nAccountID As Long
    Dim nCurrentCharacterID As Long
    Dim currentCharacter As Char_Acc_Data
    Dim sQuery As String
    Dim rsQuery As Recordset
    
    'nAccountID = GetAccountID(sAccountName)
    
    ' Get those characters which match with the account ID
    sQuery = "SELECT UI.ID_USER, UI.NAME, UI.LAST_POS, UI.BODY, UI.HEAD, UI.WEAPON_ANIM, " & _
             "UI.SHIELD_ANIM, UI.HELMET_ANIM, US.NIVEL, UF.Muerto, UF.Navegando FROM USER_INFO AS UI " & _
             "INNER JOIN USER_STATS AS US ON UI.ID_USER = US.ID_USER " & _
             "INNER JOIN USER_FLAGS AS UF ON UI.ID_USER = UF.ID_USER " & _
             "WHERE ID_ACCOUNT = " & CStr(accountId)
    
    Set rsQuery = ExecuteSql(sQuery)
    
    ' Iterate until reach the maximum slots
    For nSlot = 1 To MAX_ACCOUNT_CHARS
        If rsQuery.EOF Then Exit Sub
        
        With currentCharacter
            ' User ID
            nCurrentCharacterID = CLng(rsQuery.Fields("ID_USER"))
    
            ' General
            .ID = nCurrentCharacterID
            .Nick_Name = CStr(rsQuery.Fields("NAME"))
            .Pos_Map = CStr(rsQuery.Fields("LAST_POS"))
    
            ' Level
            .Nivel = CInt(rsQuery.Fields("NIVEL"))
    
            ' Flags
            .Muerto = CInt(rsQuery.Fields("MUERTO"))
            .bSailing = CInt(rsQuery.Fields("NAVEGANDO"))
    
            ' Graphics
            .Character.body = CInt(rsQuery.Fields("BODY"))
            .Character.head = CInt(rsQuery.Fields("HEAD"))
            .Character.WeaponAnim = CInt(rsQuery.Fields("WEAPON_ANIM"))
            .Character.ShieldAnim = CInt(rsQuery.Fields("SHIELD_ANIM"))
            .Character.CascoAnim = CInt(rsQuery.Fields("HELMET_ANIM"))
    
            If .Nick_Name <> vbNullString Then
                Call SessionSetAccountCharacterData(UserList(nUserIndex).nSessionId, _
                                               nSlot, .Nick_Name, .ID)
            End If
        End With
    
        ' Store data in the buffer
        aBuffer(nSlot) = currentCharacter
        
        rsQuery.MoveNext
    Next nSlot
    
    Exit Sub

ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub GetAccountCharacters de modAccount.bas")
End Sub

Public Function IsCharFromAccount(ByVal accountId As Integer, ByRef charName As String) As Boolean
    
On Error GoTo ErrHandler
    Dim sQuery As String
    Dim rsQuery As Recordset
    
    sQuery = "SELECT COUNT(1) as CharMatches FROM USER_INFO "
    sQuery = sQuery & " INNER JOIN ACCOUNT_INFO ON USER_INFO.ID_ACCOUNT = ACCOUNT_INFO.ID_ACCOUNT "
    sQuery = sQuery & " WHERE USER_INFO.NAME = '" & charName & "' and USER_INFO.ID_ACCOUNT = " & accountId
    
    Set rsQuery = ExecuteSql(sQuery)
    
    If rsQuery.EOF Then Exit Function

    IsCharFromAccount = CInt(rsQuery.Fields("CharMatches")) = 1
    
    Exit Function

ErrHandler:
    Call LogError("Error " & Err.Number & " in IsCharFromId(). " & Err.Description)
End Function

Private Function GetAccountCharName(ByRef AccountName As String, ByVal CharSlot As Byte) As String
'***************************************************
'Author: Zama
'Creation Date: 23/01/2014
'Last Modification: 23/01/2014
'Returns Account char name (if exists)
'***************************************************
On Error GoTo ErrHandler
  
 
    Dim sName As String
    sName = GetVar(GetAccountPath & AccountName & ".cuenta", "PERSONAJES", "PERSONAJE" & CStr(CharSlot))
    
    If (sName = "NoUsado") Then sName = vbNullString
    
    GetAccountCharName = sName
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetAccountCharName de modAccount.bas")
End Function
