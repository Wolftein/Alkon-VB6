Attribute VB_Name = "modPassiveSkills"
Public Function HasParalysisImmunity(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 16/04/2015
'Checks if the user has immobilization immunity when the caster is an NPC
'************************************************************************

    With UserList(UserIndex).Stats
  
        For Each Item In .UserPassives
            
            If Item = ePassiveSpells.ParalysisImmunity Then
                HasParalysisImmunity = True
            End If
            
        Next
        
        If HasPassive = False Then
            HasParalysisImmunity = False
        End If
            'End Function
        
        If .UserAtributos(eAtributos.Agilidad) = MinimoInt(MAXATRIBUTOS, .UserAtributosBackUP(Agilidad) * 2) And .UserAtributos(eAtributos.Fuerza) = MinimoInt(MAXATRIBUTOS, .UserAtributosBackUP(Fuerza) * 2) Then
            If HasPassive = True Then
                HasParalysisImmunity = True
            End If
        Else
            HasParalysisImmunity = False
        End If
        
    End With
End Function

Public Function HasIndomitableWill(ByVal TargetIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 22/04/2015
'Checks if the user has turbation immunity.
'************************************************************************

Dim HasPassive As Boolean

    With UserList(TargetIndex).Stats
  
        For Each Item In .UserPassives
            
            If Item = ePassiveSpells.IndomitableWill Then
                HasPassive = True
            End If
            
        Next
    
        If HasPassive = False Then
            HasIndomitableWill = False
        End If
            'End Function
        
        If .UserAtributos(eAtributos.Agilidad) = MinimoInt(MAXATRIBUTOS, .UserAtributosBackUP(Agilidad) * 2) And .UserAtributos(eAtributos.Fuerza) = MinimoInt(MAXATRIBUTOS, .UserAtributosBackUP(Fuerza) * 2) Then
            If HasPassive = True Then
                HasIndomitableWill = True
            End If
        Else
            HasIndomitableWill = False
        End If

    End With
End Function

Public Function HasRegeneration(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 10/06/2015
'Checks if the user has Regeneration passive skill
'************************************************************************
    
    With UserList(UserIndex).Stats
  
        For Each Item In .UserPassives
            
            If Item = ePassiveSpells.Regeneration Then
                HasRegeneration = True
            End If
            
        Next

    End With
    
End Function

Public Function HasVitalRestoration(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 10/06/2015
'Checks if the user has Vital Restoration passive skill
'************************************************************************
    With UserList(UserIndex).Stats
  
        For Each Item In .UserPassives
            
            If Item = ePassiveSpells.VitalRestoration Then
                HasVitalRestoration = True
            End If
            
        Next

    End With



End Function
