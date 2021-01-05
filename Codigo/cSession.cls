VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mConnection As AuroraIO.Session
Attribute mConnection.VB_VarHelpID = -1
Private mUser                  As Long

Private Sub Class_Terminate()
    If (Not mConnection Is Nothing) Then
        mConnection.Close
    End If
    
    Set mConnection = Nothing
End Sub

Public Property Get RemoteAddress() As String
    RemoteAddress = mConnection.GetRemoteAddress()
End Property
Public Property Get RemotePort() As Integer
    RemotePort = mConnection.GetRemotePort()
End Property

Public Sub Initialise(ByVal Connection As AuroraIO.Session, ByVal User As Long)
    Set mConnection = Connection
    mUser = User
End Sub

Public Sub Disconnect()
    mConnection.Close
End Sub

Public Sub Send(ByVal buffer As AuroraIO.Container)
    mConnection.Write buffer
End Sub

Public Sub Flush()
    mConnection.Flush
End Sub

Private Sub mConnection_OnClose(ByVal Code As Long)
    Debug.Print "CHAU CONEXION"
    'Es el mismo user al que está revisando el centinela??
    'Si estamos acá es porque se cerró la conexión, no es un /salir, y no queremos banearlo....
On Error GoTo ErrHandler
    
#If EnableSecurity Then
    Call Security.UserDisconnected(mUser)
#End If
    
    If UserList(mUser).flags.UserLogged Then
        Call CloseSocketSL(mUser)
        Call Cerrar_Usuario(mUser)
    Else
        Call CloseSocket(mUser)
    End If
  
    Set UserList(mUser).conn = Nothing
    
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub OnClose de cSession.cls")
End Sub

Private Sub mConnection_OnConnect()
    UserList(mUser).IP = mConnection.GetRemoteAddress
End Sub

Private Sub mConnection_OnRead(ByVal Transferred As Long, ByVal data As AuroraIO.Container)
    
    Set Reader = data
    
    ' Client may send all at once
    While (data.GetRemaining > 0)
        Call HandleIncomingData(mUser)
    Wend
    
    Set Reader = Nothing
    
End Sub

Private Sub mConnection_OnWrite(ByVal Transferred As Long)
    ' PLACEHOLDER
End Sub
