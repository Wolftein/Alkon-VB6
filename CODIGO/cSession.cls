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
Private mConnected             As Boolean

Private Sub Class_Initialize()
    Set mConnection = New AuroraIO.Session
End Sub

Public Sub Connect(ByVal Address As String, ByVal Service As String)
    mConnection.Connect Address, Service
End Sub

Public Sub Disconnect()
    mConnection.Close
End Sub

Public Sub Send(ByVal Data As AuroraIO.Container)
    mConnection.Write Data
End Sub

Public Sub Flush()
    mConnection.Flush
End Sub

Public Function IsConnected() As Boolean
    IsConnected = mConnected
End Function

Private Sub mConnection_OnConnect()
Debug.Print "OnConnect"
    
    mConnected = True
    
    Protocol.Writer.Clear
    
    Call HandleLogin
End Sub

Private Sub mConnection_OnClose(ByVal code As Long)
    Debug.Print "OnClose"

    mConnected = False
    
    Call ResetAllInfo(True)
End Sub

Private Sub mConnection_OnRead(ByVal Transferred As Long, ByVal Data As AuroraIO.Container)
    
    Set Reader = Data

    While (Data.GetRemaining > 0)
        Call Protocol.HandleIncomingData
    Wend

    Set Reader = Nothing
End Sub

Private Sub mConnection_OnWrite(ByVal Transferred As Long)
    ' A
End Sub
