Attribute VB_Name = "wskapiAO"
'**************************************************************
' wskapiAO.bas
'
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

''
' Modulo para manejar Winsock
'

'Si la variable esta en TRUE , al iniciar el WsApi se crea
'una ventana LABEL para recibir los mensajes. Al detenerlo,
'se destruye.
'Si es FALSE, los mensajes se envian al form frmMain (o el
'que sea).
#Const WSAPI_CREAR_LABEL = True

Private Const SD_BOTH As Long = &H2

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hwndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, lpParam As Any) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long

Private Const WS_CHILD = &H40000000
Private Const GWL_WNDPROC = (-4)

Private Const SIZE_RCVBUF As Long = 8192
Private Const SIZE_SNDBUF As Long = 8192

Private Const WM_USER As Long = &H400
Public Const WM_WINSOCK As Long = WM_USER + 1
' ====================================================================================
' ====================================================================================

Private OldWProc As Long
Private ActualWProc As Long
Public hWndMsg As Long

' ====================================================================================
' ====================================================================================

Public SockListen As Long

' ====================================================================================
' ====================================================================================


Public Sub IniciaWsApi(ByVal hwndParent As Long)
On Error GoTo ErrHandler
  
Call LogApiSock("IniciaWsApi")
Debug.Print "IniciaWsApi"

#If WSAPI_CREAR_LABEL Then
hWndMsg = CreateWindowEx(0, "STATIC", "AOMSG", WS_CHILD, 0, 0, 0, 0, hwndParent, 0, App.hInstance, ByVal 0&)
#Else
hWndMsg = hwndParent
#End If 'WSAPI_CREAR_LABEL

OldWProc = SetWindowLong(hWndMsg, GWL_WNDPROC, AddressOf WndProc)
ActualWProc = GetWindowLong(hWndMsg, GWL_WNDPROC)

Dim desc As String
Call StartWinsock(desc)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub IniciaWsApi de wskapiAO.bas")
End Sub

Public Sub LimpiaWsApi()
On Error GoTo ErrHandler
  
Call LogApiSock("LimpiaWsApi")

If WSAStartedUp Then
    Call EndWinsock
End If

If OldWProc <> 0 Then
    SetWindowLong hWndMsg, GWL_WNDPROC, OldWProc
    OldWProc = 0
End If

#If WSAPI_CREAR_LABEL Then
If hWndMsg <> 0 Then
    DestroyWindow hWndMsg
End If
#End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LimpiaWsApi de wskapiAO.bas")
End Sub

Public Function WndProc(ByVal hWnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandler
  
On Error Resume Next

    Dim ret As Long
    Dim Tmp() As Byte
    Dim S As Long
    Dim E As Long
    Dim N As Long
    Dim UltError As Long
    
    If msg = WM_WINSOCK Then
        S = wParam
        E = WSAGetSelectEvent(lParam)
        
        If E = FD_ACCEPT Then
            If S = SockListen Then
                Call EventoSockAccept(S)
            End If
        End If
    ElseIf (msg > WM_WINSOCK) And (msg <= (WM_WINSOCK + MaxUsers)) Then
        S = wParam
        E = WSAGetSelectEvent(lParam)

        N = msg - WM_WINSOCK
        Select Case E
            Case FD_READ
                'create appropiate sized buffer
                ReDim Preserve Tmp(SIZE_RCVBUF - 1) As Byte
                
                ret = recv(S, Tmp(0), SIZE_RCVBUF, 0)
                ' Comparo por = 0 ya que esto es cuando se cierra
                ' "gracefully". (mas abajo)
                If ret < 0 Then
                    UltError = Err.LastDllError
                    If UltError = WSAEMSGSIZE Then
                        Debug.Print "WSAEMSGSIZE"
                        ret = SIZE_RCVBUF
                    Else
                        Debug.Print "Error en Recv: " & GetWSAErrorString(UltError)
                        Call LogApiSock("Error en Recv: N=" & N & " S=" & S & " Str=" & GetWSAErrorString(UltError))
                        
                        'no hay q llamar a CloseSocket() directamente,
                        'ya q pueden abusar de algun error para
                        'desconectarse sin los 10segs. CREEME.
                        Call CloseSocketSL(N)
                        Call Cerrar_Usuario(N)
                        Exit Function
                    End If
                ElseIf ret = 0 Then
                    Call CloseSocketSL(N)
                    Call Cerrar_Usuario(N)
                Else
                    
                    If UserList(N).ConnID <> S Then
                        ' If we reached this point, the connection is trying to read information
                        ' on a UserIndex that is assigned to another user.
                        Dim remoteIp As String
                        Dim sockAddress As sockaddr
                        
                        ' Getting the IP address directly from the socket information
                        ' because at this point, the UserData is not reliable.
                        Call getsockname(S, sockAddress, sockaddr_size)
                        remoteIp = GetAscIP(sockAddress.sin_addr)
                    
                        Call LogError("El socket ID esperado es incorrecto. IP (" & remoteIp & ") - UserIndex (" & N & ")")
                        Call LogError("---> SocketId en UserData: " & UserList(N).ConnID & " - SocketId en Mensaje: " & S)
                        
                        Call WSApiCloseSocket(S, 0)
                        
                        Exit Function
                    End If
                    
                    ReDim Preserve Tmp(ret - 1) As Byte
                    Call EventoSockRead(N, Tmp)
                End If
                
            Case FD_WRITE
                Call FlushBuffer(N)
            
            Case FD_CLOSE
                Call apiclosesocket(S)
                
                If UserList(N).ConnID <> -1 Then 'Si se cerró bien el socket en esta instancia ConnID tendría que ser -1
                    UserList(N).ConnID = -1
                    UserList(N).ConnIDValida = False
                    Call EventoSockClose(N)
                End If
        End Select
    Else
        WndProc = CallWindowProc(OldWProc, hWnd, msg, wParam, lParam)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function WndProc de wskapiAO.bas")
End Function

'Retorna 0 cuando se envió o se metio en la cola,
'retorna <> 0 cuando no se pudo enviar o no se pudo meter en la cola
Public Function WsApiEnviar(ByVal Slot As Integer, ByRef str As String) As Long
On Error GoTo ErrHandler
  
    Dim ret As String
    Dim Retorno As Long
    Dim data() As Byte
    Dim length As Long
    
    ReDim Preserve data(Len(str) - 1) As Byte

    data = StrConv(str, vbFromUnicode)
    
#If SeguridadAlkon Then
    Call Security.DataSent(Slot, data)
#End If
    
    length = UBound(data) + 1 'No hago con len(str) porque tengo las esperanzas de cambiar el parametro string por un array de bytes
    
    If UserList(Slot).ConnID <> -1 And UserList(Slot).ConnIDValida Then
        ret = send(ByVal UserList(Slot).ConnID, data(0), ByVal length, ByVal 0)
        If ret < 0 Then
            ret = Err.LastDllError
            If ret = WSAEWOULDBLOCK Then
                
#If SeguridadAlkon Then
                Call Security.DataStored(Slot)
#End If
                
                ' WSAEWOULDBLOCK, put the data again in the outgoingData Buffer
                Call UserList(Slot).outgoingData.WriteASCIIStringFixed(str)
            End If
        ElseIf ret < length Then
            Dim Buff() As Byte
            
            ReDim Buff(ret - 1) As Byte
            
            data = StrConv(str, vbFromUnicode)
            
            Call CopyMemory(Buff(0), data(0), ret)
            
#If SeguridadAlkon Then
            Call Security.DataStored(Slot)
            Call Security.DataSent(Slot, Buff())
#End If
            
            ReDim Buff((length - ret) - 1) As Byte
            
            Call CopyMemory(Buff(0), data(ret), length - ret)
            
            Call UserList(Slot).outgoingData.WriteBlock(Buff())
        End If
    ElseIf UserList(Slot).ConnID <> -1 And Not UserList(Slot).ConnIDValida Then
        If Not UserList(Slot).Counters.Saliendo Then
            Retorno = -1
        End If
    End If
    
    WsApiEnviar = Retorno
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function WsApiEnviar de wskapiAO.bas")
End Function

Public Sub LogApiSock(ByVal str As String)

On Error GoTo ErrHandler

Dim nfile As Integer
nfile = FreeFile ' obtenemos un canal
Open App.Path & "\logs\wsapi.log" For Append Shared As #nfile
Print #nfile, Date & " " & Time & " " & str
Close #nfile

Exit Sub

ErrHandler:
End Sub

Public Sub EventoSockAccept(ByVal SockID As Long)
'==========================================================
'USO DE LA API DE WINSOCK
'========================
On Error GoTo ErrHandler
  
    
    Dim NewIndex As Integer
    Dim ret As Long
    Dim Tam As Long, sa As sockaddr
    Dim NuevoSock As Long
    Dim I As Long
    Dim str As String
    Dim data() As Byte
    
    Tam = sockaddr_size
    
    '=============================================
    'SockID es en este caso es el socket de escucha,
    'a diferencia de socketwrench que es el nuevo
    'socket de la nueva conn
    
'Modificado por Maraxus
    'ret = WSAAccept(SockID, sa, Tam, AddressOf CondicionSocket, 0)
    ret = accept(SockID, sa, Tam)

    If ret = INVALID_SOCKET Then
        I = Err.LastDllError
        Call LogCriticEvent("Error en Accept() API " & I & ": " & GetWSAErrorString(I))
        Exit Sub
    End If

    'If ret = INVALID_SOCKET Then
    '    If Err.LastDllError = 11002 Then
    '        ' We couldn't decide if to accept or reject the connection
    '        'Force reject so we can get it out of the queue
    '        ret = WSAAccept(SockID, sa, Tam, AddressOf CondicionSocket, 1)
    '        Call LogCriticEvent("Error en WSAAccept() API 11002: No se pudo decidir si aceptar o rechazar la conexión.")
    '    Else
    '        i = Err.LastDllError
    '        Call LogCriticEvent("Error en WSAAccept() API " & i & ": " & GetWSAErrorString(i))
    '        Exit Sub
    '    End If
    'End If

    NuevoSock = ret
    
    If setsockopt(NuevoSock, SOL_SOCKET, SO_LINGER, 0, 4) <> 0 Then
        I = Err.LastDllError
        Call LogCriticEvent("Error al setear lingers." & I & ": " & GetWSAErrorString(I))
    End If
    
    If Not SecurityIp.IpSecurityAceptarNuevaConexion(sa.sin_addr) Then
        Call WSApiCloseSocket(NuevoSock, 0)
        Exit Sub
    End If
    
    If SecurityIp.IPSecuritySuperaLimiteConexiones(sa.sin_addr) Then
        str = Protocol.PrepareMessageErrorMsg("Limite de conexiones para su IP alcanzado.")
        
        ReDim Preserve data(Len(str) - 1) As Byte
        
        data = StrConv(str, vbFromUnicode)
        
#If SeguridadAlkon Then
        Call Security.DataSent(Security.NO_SLOT, data)
#End If
        
        Call send(ByVal NuevoSock, data(0), ByVal UBound(data()) + 1, ByVal 0)
        Call WSApiCloseSocket(NuevoSock, 0)
        Exit Sub
    End If
    
    'Seteamos el tamaño del buffer de entrada
    If setsockopt(NuevoSock, SOL_SOCKET, SO_RCVBUFFER, SIZE_RCVBUF, 4) <> 0 Then
        I = Err.LastDllError
        Call LogCriticEvent("Error al setear el tamaño del buffer de entrada " & I & ": " & GetWSAErrorString(I))
    End If
    'Seteamos el tamaño del buffer de salida
    If setsockopt(NuevoSock, SOL_SOCKET, SO_SNDBUFFER, SIZE_SNDBUF, 4) <> 0 Then
        I = Err.LastDllError
        Call LogCriticEvent("Error al setear el tamaño del buffer de salida " & I & ": " & GetWSAErrorString(I))
    End If
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '   BIENVENIDO AL SERVIDOR!!!!!!!!
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    'Mariano: Baje la busqueda de slot abajo de CondicionSocket y limite x ip
    NewIndex = NextOpenUser ' Nuevo indice
    
    'Make sure both outgoing and incoming data buffers are clean
    Call UserList(NewIndex).incomingData.ReadASCIIStringFixed(UserList(NewIndex).incomingData.length)
    Call UserList(NewIndex).outgoingData.ReadASCIIStringFixed(UserList(NewIndex).outgoingData.length)
    
    If NewIndex <= MaxUsers Then
        
#If SeguridadAlkon Then
        Call Security.NewConnection(NewIndex)
#End If
        
        UserList(NewIndex).ip = GetAscIP(sa.sin_addr)
        'Busca si esta banneada la ip
        For I = 1 To BanIps.Count
            If BanIps.Item(I) = UserList(NewIndex).ip Then
                'Call apiclosesocket(NuevoSock)
                Call WriteErrorMsg(NewIndex, "Su IP se encuentra bloqueada en este servidor.")
                Call FlushBuffer(NewIndex)
                Call SecurityIp.IpRestarConexion(sa.sin_addr)
                Call WSApiCloseSocket(NuevoSock, 0)
                Exit Sub
            End If
        Next I
        
        If NewIndex > LastUser Then LastUser = NewIndex
        
        UserList(NewIndex).ConnID = NuevoSock
        UserList(NewIndex).ConnIDValida = True
        
        If WSAAsyncSelect(NuevoSock, hWndMsg, ByVal WM_WINSOCK + NewIndex, ByVal (FD_READ Or FD_WRITE Or FD_CLOSE)) Then
            Call WSApiCloseSocket(NuevoSock, 0)
        End If
    Else
        str = Protocol.PrepareMessageErrorMsg("El servidor se encuentra lleno en este momento. Disculpe las molestias ocasionadas.")
        
        ReDim Preserve data(Len(str) - 1) As Byte
        
        data = StrConv(str, vbFromUnicode)
        
#If SeguridadAlkon Then
        Call Security.DataSent(Security.NO_SLOT, data)
#End If
        
        Call send(ByVal NuevoSock, data(0), ByVal UBound(data()) + 1, ByVal 0)
        Call WSApiCloseSocket(NuevoSock, 0)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EventoSockAccept de wskapiAO.bas")
End Sub

Public Sub EventoSockRead(ByVal Slot As Integer, ByRef Datos() As Byte)
On Error GoTo ErrHandler
  
    With UserList(Slot)
        
    #If SeguridadAlkon Then
        Call Security.DataReceived(Slot, Datos)
    #End If
        
        Call .incomingData.WriteBlock(Datos)
        
        If .ConnID <> -1 Then
        
            Dim errorHandled As Integer
            Dim Amount As Long
            Amount = 0
            errorHandled = 0
        
            While UserList(Slot).incomingData.length > 0 And errorHandled = 0
                
                errorHandled = HandleIncomingData(Slot)
                Amount = Amount + 1
                'If amount > 1 Then Call OutputDebugString(.Name & " - Reprocess " & CStr(amount) & " - LastPacket: " & .LastCompletedPacket)
                
                If Amount >= 100 Then
                    OutputDebugString ("AO: " & .Name & "(" & .ip & ") - Reprocess " & CStr(Amount) & " - LastPacket: " & .LastCompletedPacket)
                    
                    If (.LastCompletedPacket = 137 Or .LastCompletedPacket = 138) And Amount >= 100 Then
                        Dim m As Integer
                        Dim I As Integer
               
                        Dim str As String
                        If UserList(Slot).incomingData.length >= 60 Then
                            m = 60
                        Else
                            m = UserList(Slot).incomingData.length
                        End If
                        
                        Dim buffer As clsByteQueue: Set buffer = New clsByteQueue
                        Call buffer.CopyBuffer(UserList(Slot).incomingData)
                        
                        str = ""
                        For I = 0 To m
                            str = str & CStr(buffer.ReadByte()) & " "
                        Next I
                        Call OutputDebugString("AO: " & str)
                        
                        Set buffer = Nothing
                    End If
                    
                    
                    Call CloseSocket(Slot)
                End If
            Wend
        Else
            Exit Sub
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EventoSockRead de wskapiAO.bas")
End Sub

Public Sub EventoSockClose(ByVal Slot As Integer)
    'Es el mismo user al que está revisando el centinela??
    'Si estamos acá es porque se cerró la conexión, no es un /salir, y no queremos banearlo....
On Error GoTo ErrHandler
  
    Dim CentinelaIndex As Byte
    CentinelaIndex = UserList(Slot).flags.CentinelaIndex
        
    If CentinelaIndex <> 0 Then
        Call modCentinela.CentinelaUserLogout(CentinelaIndex)
    End If
    
#If SeguridadAlkon Then
    Call Security.UserDisconnected(Slot)
#End If
    
    If UserList(Slot).flags.UserLogged Then
        Call CloseSocketSL(Slot)
        Call Cerrar_Usuario(Slot)
    Else
        Call CloseSocket(Slot)
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub EventoSockClose de wskapiAO.bas")
End Sub

Public Sub WSApiReiniciarSockets()
On Error GoTo ErrHandler
  
    Dim I As Long
    'Cierra el socket de escucha
    If SockListen >= 0 Then Call apiclosesocket(SockListen)
    
    'Cierra todas las conexiones
    For I = 1 To MaxUsers
        If UserList(I).ConnID <> -1 And UserList(I).ConnIDValida Then
            Call CloseSocket(I)
        End If
        
        'Call ResetUserSlot(i)
    Next I
    
    For I = 1 To MaxUsers
        Set UserList(I).incomingData = Nothing
        Set UserList(I).outgoingData = Nothing
    Next I
    
    ' No 'ta el PRESERVE :p
    ReDim UserList(1 To MaxUsers)
    For I = 1 To MaxUsers
        UserList(I).ConnID = -1
        UserList(I).ConnIDValida = False
        
        Set UserList(I).incomingData = New clsByteQueue
        Set UserList(I).outgoingData = New clsByteQueue
    Next I
    
    Call InitUserArrays
    
    LastUser = 1
    NumUsers = 0
    
    Call LimpiaWsApi
    Call Sleep(100)
    Call IniciaWsApi(frmMain.hWnd)
    SockListen = ListenForConnect(Puerto, hWndMsg, "")
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WSApiReiniciarSockets de wskapiAO.bas")
End Sub

Public Sub WSApiCloseSocket(ByVal Socket As Long, ByVal UserIndex As Long)
On Error GoTo ErrHandler
Dim retValue As Long

retValue = WSAAsyncSelect(Socket, hWndMsg, ByVal WM_WINSOCK + UserIndex, ByVal FD_CLOSE)

If retValue > 0 Then
    Call LogError("Error closing connection for socket: " & Socket & " - hWnd: " & hWndMsg & " - SocketError: " & WSAGetLastError())
End If

Call ShutDown(Socket, SD_BOTH)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub WSApiCloseSocket de wskapiAO.bas")
End Sub

Public Function CondicionSocket(ByRef lpCallerId As WSABUF, ByRef lpCallerData As WSABUF, ByRef lpSQOS As FLOWSPEC, ByVal Reserved As Long, ByRef lpCalleeId As WSABUF, ByRef lpCalleeData As WSABUF, ByRef Group As Long, ByVal dwCallbackData As Long) As Long
On Error GoTo ErrHandler
  
    Dim sa As sockaddr
    
    'Check if we were requested to force reject

    If dwCallbackData = 1 Then
        CondicionSocket = CF_REJECT
        Exit Function
    End If
    
     'Get the address

    CopyMemory sa, ByVal lpCallerId.lpBuffer, lpCallerId.dwBufferLen

    
    If Not SecurityIp.IpSecurityAceptarNuevaConexion(sa.sin_addr) Then
        CondicionSocket = CF_REJECT
        Exit Function
    End If

    CondicionSocket = CF_ACCEPT 'En realdiad es al pedo, porque CondicionSocket se inicializa a 0, pero así es más claro....
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function CondicionSocket de wskapiAO.bas")
End Function
