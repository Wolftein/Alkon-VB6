Attribute VB_Name = "ModPunishments"
Public Const PUNISHMENT_SUBTYPE_JAIL As Byte = 1
Public Const PUNISHMENT_SUBTYPE_BAN As Byte = 2

Public Type tPunishmentRule
    Count As Integer
    Severity As Integer
End Type


Public Type tPunishmentType
    ID As String
    Name As String
    BaseType As Byte
    Rules() As tPunishmentRule
End Type

Public punishmentList() As tPunishmentType

