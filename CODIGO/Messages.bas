Attribute VB_Name = "modMessages"
Option Explicit

Public Enum eMessageParam
    None = 0
    Number = 1
    text = 2
End Enum

Private Type tMessage
    Message As String
    ParamsQty As Integer
    Params() As eMessageParam
End Type

Public Messages() As tMessage

Private Sub ExtractParams(ByRef Message As tMessage)
    Dim I As Integer
    Dim ParamIndex As Integer
    Dim ParamType As String
    
    Do
        I = I + 1
        ParamIndex = InStr(Message.Message, "%")
        
        If ParamIndex = 0 Then Exit Sub
        
        ParamType = mid$(Message.Message, ParamIndex, 8)
        
        Message.ParamsQty = I
        ReDim Preserve Message.Params(1 To Message.ParamsQty)
        
        If ParamType = "%string%" Then
            Message.Params(I) = eMessageParam.text
        ElseIf ParamType = "%number%" Then
            Message.Params(I) = eMessageParam.Number
        Else
            ' Log error and kill client
            Dim Err As String
            
            Err = "El parametro del mensaje es incorrecto. Mensaje: " + Message.Message
            Call LogError(Err)
            Call MsgBox(Err)
            Call CloseClient
        End If
        
        ' Replace param type string for param id
        Message.Message = Replace(Message.Message, ParamType, "$" + CStr(I))
        
    Loop While (InStr(Message.Message, "%") > 0)
End Sub


Public Sub LoadMessages()
On Error GoTo ErrHandler
  
    Dim I As Integer
    Dim k As Integer
    Dim MessagesQty As Integer

    Dim clsMessages As clsIniManager
    Set clsMessages = New clsIniManager

    Call clsMessages.Initialize(App.path & DAT_PATH & "Messages.dat")
    
    MessagesQty = CInt(Val(clsMessages.GetValue("INIT", "MessagesQty")))
    ReDim Messages(1 To MessagesQty)
    
    For I = 1 To MessagesQty
        Messages(I).Message = CStr(clsMessages.GetValue("MESSAGES", "Message" + CStr(I)))
        Call ExtractParams(Messages(I))
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadMessages de modMessages.bas")
End Sub


Public Sub SetParam(ByRef Message As String, ByRef ParamId As Integer, ByRef value As Variant)
    Message = Replace(Message, "$" + CStr(ParamId), CStr(value))
End Sub

