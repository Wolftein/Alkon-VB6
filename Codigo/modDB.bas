Attribute VB_Name = "modDB"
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
Option Explicit

#If USE_DB = 1 Then

' DB Connection
Private Conn As ADODB.Connection

Public Function ConnectDB() As Boolean
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Connects to DB
'***************************************************
On Error GoTo ErrHandler
    
    Dim ConectionString As String
    ConectionString = _
        "Driver={" & GetVar(IniPath & "Server.ini", "DATABASE", "Driver") & "};" & _
        "Server=" & GetVar(IniPath & "Server.ini", "DATABASE", "Server") & ";" & _
        "Database=" & GetVar(IniPath & "Server.ini", "DATABASE", "Database") & ";" & _
        "UID=" & GetVar(IniPath & "Server.ini", "DATABASE", "UID") & ";" & _
        "Password=" & GetVar(IniPath & "Server.ini", "DATABASE", "Password") & ";"
        
    Set Conn = New ADODB.Connection
    Conn.Open ConectionString
    
    ConnectDB = True
    
    Exit Function
ErrHandler:
    MsgBox "Imposible conectar a la DB: " & vbCrLf & _
        Err.Description
End Function

Public Function ExecuteSql(ByRef Sql As String) As ADODB.Recordset
'***************************************************
'Author: ZaMa
'Creation Date: 09/06/2012
'Last Modification: -
'Executes a given Sql and returns a recordset.
'***************************************************
    Dim nfile As Integer
    nfile = FreeFile ' obtenemos un canal
    Open App.Path & "\logs\queries.log" For Append Shared As #nfile
    Print #nfile, Date & " " & Time & " " & Sql
    Close #nfile

    Set ExecuteSql = Conn.Execute(Sql)
End Function

Public Function GetNewCommand(ByRef Sql As String) As ADODB.Command
    Dim Cmd As New ADODB.Command
        With Cmd
        .ActiveConnection = Conn
        .CommandText = Sql
        .CommandType = adCmdText
    End With
End Function


Public Sub AddStringParameter(ByRef Command As ADODB.Command, ByRef ParameterName As String, ByRef ParameterValue As String)
    Command.Parameters.Append Command.CreateParameter(ParameterName, adVarChar, adParamInput, 5, ParameterValue)
End Sub

Public Sub AddIntegerParameter(ByRef Command As ADODB.Command, ByRef ParameterName As String, ByRef ParameterValue As Integer)

    Command.Parameters.Append Command.CreateParameter(ParameterName, adInteger, adParamInput, 5, ParameterValue)
End Sub

Public Sub AddLongParameter(ByRef Command As ADODB.Command, ByRef ParameterName As String, ByRef ParameterValue As Long)

    Command.Parameters.Append Command.CreateParameter(ParameterName, adBigInt, adParamInput, 5, ParameterValue)
End Sub

Public Sub AddBooleanParameter(ByRef Command As ADODB.Command, ByRef ParameterName As String, ByRef ParameterValue As Boolean)
    Command.Parameters.Append Command.CreateParameter(ParameterName, adBoolean, adParamInput, 5, ParameterValue)
End Sub

Public Function ExecuteSqlFromCommand(ByRef Sql As String, ByRef Cmd As ADODB.Command) As ADODB.Recordset
    Dim Rs As New ADODB.Recordset
    
    With Rs
        .CursorType = adOpenStatic
        .CursorLocation = adUseClient
        .LockType = adLockOptimistic
        .Open Command
    End With

    Set ExecuteSqlFromCommand = Rs
End Function



#End If ' USE_DB
