Attribute VB_Name = "modGraphicalMenues"
'---------------------------------------------------------------------------------------
' Module    : modGraphicalMenues
' Author    : Anagrama
' Date      : 29/09/2016
' Purpose   : Metodos y propiedades del sistema de menues graficos.
'---------------------------------------------------------------------------------------

Option Explicit

Public Enum eMenueType
    Party = 1
    Friends = 2
End Enum

Public Enum eMenueList
    Groups = 1
End Enum

Public Type tMenue
    Button() As Byte
End Type

Public Menue(1 To 1) As tMenue

Public Sub InitializeMenues()
On Error GoTo ErrHandler
  
    ReDim Menue(1).Button(1 To 2) As Byte
    Menue(1).Button(1) = eMenueType.Party
    Menue(1).Button(2) = eMenueType.Friends
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub InitializeMenues de modGraphicalMenues.bas")
End Sub


