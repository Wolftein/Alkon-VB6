Attribute VB_Name = "modNetwork"

Option Explicit

Public Reader As Network.Reader ' @NOTE: need refactoring, this is so its easier to use in every handler
Public Writer As New Network.Writer ' @NOTE: same as above
Public Client As New Network.Client
Public IsConnected As Boolean

Private Sub OnNetworkConnect()
    IsConnected = True
    
    Call Writer.Clear
    
    Call Protocol.HandleLogin
End Sub

Private Sub OnNetworkClose()
    IsConnected = False
    
    Call ResetAllInfo(True)
End Sub

Private Sub OnNetworkSend(ByVal Message As Network.Reader)
    Dim Bytes() As Byte
    Call Message.GetData(Bytes)
    
    Dim Index As Long
    For Index = LBound(Bytes) To UBound(Bytes)
        Bytes(Index) = Bytes(Index) Xor 120
    Next Index
    
End Sub

Private Sub OnNetworkRecv(ByVal Message As Network.Reader)
    Dim Bytes() As Byte
    Call Message.GetData(Bytes)
    
    Dim Index As Long
    For Index = LBound(Bytes) To UBound(Bytes)
        Bytes(Index) = Bytes(Index) Xor 120
    Next Index
    
    Set Reader = Message

    While (Message.GetAvailable > 0)
        Protocol.HandleIncomingData
    Wend

    Set Reader = Nothing
    
End Sub

Public Sub Initialise()
    Call Client.Constructor
    Call Client.Attach(AddressOf OnNetworkConnect, AddressOf OnNetworkSend, AddressOf OnNetworkRecv, AddressOf OnNetworkClose)
End Sub

Public Sub Connect(ByVal Address As String, ByVal Service As String)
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
