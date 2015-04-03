Attribute VB_Name = "modProxySender"
Option Explicit

Public Function PrepareEmailMessageAccountCreate(ByRef Email As String, ByRef AccountName As String, ByRef verifyCode As String, ByVal accountId As Integer) As String
    Dim strMessage As String
    
    strMessage = "sendmail|account-create|"
    strMessage = strMessage + Email + "|"
    strMessage = strMessage + AccountName + "|"
    strMessage = strMessage + verifyCode + "|"
    strMessage = strMessage + CStr(accountId)

    PrepareEmailMessageAccountCreate = strMessage + "<EOF>"
End Function
