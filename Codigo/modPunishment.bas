Attribute VB_Name = "modPunishment"
Option Explicit

Public Function LoadPunishmentList()
On Error GoTo ErrHandler
  
    Dim query As String
    Dim JailCount As Integer
    Dim BanCount As Integer
    
    Call GetPunishmentTypeCount
  
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function LoadPunishmentList de modPunishment.bas")
End Function

