Attribute VB_Name = "modPassiveSkills"
Public Function HasImmobilizationImmunity(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 16/04/2015
'Checks if the user has immobilization immunity when the caster is an NPC
'************************************************************************

    With UserList(UserIndex).Stats
  
        For Each Item In .UserPassives
            
            If Item = 1 Then
                HasImmobilizationImmunity = True
            End If
            
        Next
        
    End With
End Function

Public Function HasTurbationImmunity(ByVal TargetIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 22/04/2015
'Checks if the user has turbation immunity.
'************************************************************************

    With UserList(TargetIndex).Stats
  
        For Each Item In .UserPassives
            
            If Item = 1 Then
                HasTurbationImmunity = True
            End If
            
        Next
        
    End With
End Function
