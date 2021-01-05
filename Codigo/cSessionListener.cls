VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSessionListener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mListener As AuroraIO.SessionListener
Attribute mListener.VB_VarHelpID = -1

Private Sub Class_Initialize()
    Set mListener = New AuroraIO.SessionListener
End Sub

Public Sub Listen(ByVal Address As String, ByVal Service As String)
    mListener.Listen Address, Service
End Sub

Public Sub Disconnect()
    mListener.Close
End Sub

Private Sub SendFlushAndClose(ByVal Session As AuroraIO.Session, ByVal data As String)
    Call Session.Write(Protocol.Writer)
    Call Session.Flush
    Call Session.Close
    
    Call Protocol.Writer.Clear
End Sub

Private Function mListener_OnConnection(ByVal Session As AuroraIO.Session) As Boolean
    On Error GoTo ErrHandler
  
    Dim IPLong As Long
    IPLong = GetLongIp(Session.GetRemoteAddress)
    
    If Not SecurityIp.IpSecurityAceptarNuevaConexion(IPLong) Then
        Call Session.Close
        mListener_OnConnection = False
        Exit Function
    End If
    
    If SecurityIp.IPSecuritySuperaLimiteConexiones(IPLong) Then
        Call SendFlushAndClose(Session, PrepareMessageErrorMsg("Limite de conexiones para su IP alcanzado."))
        Exit Function
    End If
    

    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '   BIENVENIDO AL SERVIDOR!!!!!!!!
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

    Dim UserIndex As Long
    UserIndex = NextOpenUser ' Nuevo indice

    Dim Client As New cSession
    Client.Initialise Session, UserIndex
    Set UserList(UserIndex).conn = Client
    UserList(UserIndex).ConnIDValida = True
    
    If UserIndex <= MaxUsers Then
        
#If EnableSecurity Then
        Call Security.NewConnection(UserIndex)
#End If
        
        Dim i As Long
        
        'Busca si esta banneada la ip
        For i = 1 To BanIps.Count
            If BanIps.Item(i) = Session.GetRemoteAddress Then
                Call SecurityIp.IpRestarConexion(IPLong)
                Call DisconnectWithMessage(UserIndex, "Su IP se encuentra bloqueada en este servidor.")
                 mListener_OnConnection = False
                Exit Function
            End If
        Next i
        
        If UserIndex > LastUser Then LastUser = UserIndex
        
    Else
        Call SendFlushAndClose(Session, PrepareMessageErrorMsg("El servidor se encuentra lleno en este momento. Disculpe las molestias ocasionadas."))
        Exit Function
    End If
  
    mListener_OnConnection = True
  Exit Function
  
ErrHandler:

  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub OnConnect de cSession.cls")
  
End Function

Private Sub mListener_OnError(ByVal Code As Long)
  Call LogError("Error" & Code & " en Sub OnError de cSessionListener.cls")
End Sub
