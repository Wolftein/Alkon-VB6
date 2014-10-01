Attribute VB_Name = "modPunishment"
Option Explicit

Public Function LoadPunishmentList()
    Dim query As String
    Dim JailCount As Integer
    Dim BanCount As Integer
    
    Call GetPunishmentTypeCount
    
    Call MsgBox(UBound(listBanTypes))
    'ReDim listBanTypes(BanCount)
    'ReDim listJailTypes(JailCount)
    
    
    
End Function

