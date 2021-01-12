Attribute VB_Name = "modNetwork"

Option Explicit

Public Reader As Network.Reader ' @NOTE: need refactoring, this is so its easier to use in every handler
Public Writer As New Network.Writer ' @NOTE: same as above
Public Client As Network.Client
Public IsConnected As Boolean
Public ConnectedIP As String
Public ConnectedPort As String

Public Sub OnNetworkConnect()
    IsConnected = True

    Call Writer.Clear

    Call Protocol.HandleLogin
End Sub

Public Sub OnNetworkClose()
    IsConnected = False

    Call ResetAllInfo(True)
End Sub

Public Sub OnNetworkSend(ByVal Message As Network.Reader)
End Sub

Public Sub OnNetworkRecv(ByVal Message As Network.Reader)
   
    Set Reader = Message
    
    While (Message.GetAvailable > 0)
        Protocol.HandleIncomingData
    Wend

    Set Reader = Nothing
    
End Sub

Public Sub Initialise()
    Set Client = New Network.Client
    Call Client.Attach(AddressOf OnNetworkConnect, AddressOf OnNetworkClose, AddressOf OnNetworkSend, AddressOf OnNetworkRecv)
End Sub

Public Sub Connect(ByVal Address As String, ByVal Service As String)
    ConnectedIP = Address
    ConnectedPort = Service
    Call Client.Connect(Address, Service)

End Sub

Public Sub Disconnect()
    Call Client.Close
End Sub

Public Sub Flush()
    Call Client.Flush
End Sub

Public Sub Poll()
    Call Client.Poll
End Sub

Public Sub Send(ByVal Urgent As Boolean)
    Call Client.Send(Urgent, Writer)
    Call Writer.Clear
End Sub
