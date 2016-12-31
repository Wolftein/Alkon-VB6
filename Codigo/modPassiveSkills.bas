Attribute VB_Name = "modPassiveSkills"
Public Function HasParalysisImmunity(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 16/04/2015
'Checks if the user has immobilization immunity when the caster is an NPC
'************************************************************************
On Error GoTo ErrHandler
  

    With UserList(UserIndex).Stats
        Dim I As Integer
         For I = 1 To MAXUSERPASSIVES
            If .UserPassives(I).ID = ePassiveSpells.ParalysisImmunity Then
                HasPassive = True
            End If
         Next I
         
        'For Each Item In .UserPassives
        '
        '    If Item = ePassiveSpells.ParalysisImmunity Then
        '        HasParalysisImmunity = True
        '    End If
        '
        'Next
        
        If HasPassive = False Then
            HasParalysisImmunity = False
        End If
            'End Function
        
        If HasMaxAttributes(UserIndex) Then
            If HasPassive = True Then
                HasParalysisImmunity = True
            End If
        Else
            HasParalysisImmunity = False
        End If
        
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasParalysisImmunity de modPassiveSkills.bas")
End Function

Public Function HasPassiveAssigned(ByVal TargetIndex As Integer, ByVal Passive As ePassiveSpells) As Boolean
On Error GoTo ErrHandler
  
    HasPassiveAssigned = CheckPassiveAssigned(TargetIndex, Passive)
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasPassiveAssigned de modPassiveSkills.bas")
End Function

Public Function BerzerkConditionMet(ByVal TargetIndex As Integer) As Boolean
On Error GoTo ErrHandler
  
    Dim conditionMet As Boolean
    BerzerkConditionMet = False
    With UserList(TargetIndex)
    
        If .clase <> Warrior And .clase <> Worker Then
            Exit Function
        End If
        
        If .Invent.EscudoEqpSlot = 0 And .flags.Navegando = False And HasMaxAttributes(TargetIndex) = True Then
            If .Invent.WeaponEqpSlot = 0 Then
                BerzerkConditionMet = True
            Else
                BerzerkConditionMet = ObjData(.Invent.WeaponEqpObjIndex).proyectil = 0
            End If
        End If
        ' Last validation. Check for maxed str and agi
        'If BerzerkConditionMet Then
        '    BerzerkConditionMet = .Stats.UserAtributos(eAtributos.Agilidad) = MinimoInt(MAXATRIBUTOS, .Stats.UserAtributosBackUP(Agilidad) * 2) And .Stats.UserAtributos(eAtributos.Fuerza) = MinimoInt(MAXATRIBUTOS, .Stats.UserAtributosBackUP(Fuerza) * 2)
        'End If
    
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function BerzerkConditionMet de modPassiveSkills.bas")
End Function

Public Function PassiveConditionMet(ByVal TargetIndex As Integer, ByVal Passive As ePassiveSpells) As Boolean
On Error GoTo ErrHandler
  
    PassiveConditionMet = True
    
    With UserList(TargetIndex)

        Select Case Passive
            ' Berserker Conditions
            Case ePassiveSpells.Berserk
                If .clase <> Warrior Then
                    PassiveConditionMet = False
                    Exit Function
                End If

                If .Invent.EscudoEqpSlot = 0 And .flags.Navegando = False And HasMaxAttributes(TargetIndex) = True Then
                    If .Invent.WeaponEqpSlot = 0 Then
                        PassiveConditionMet = True
                    Else
                        PassiveConditionMet = ObjData(.Invent.WeaponEqpObjIndex).proyectil = 0
                    End If
                Else
                    PassiveConditionMet = False
                End If
            ' Protection Conditions
            Case ePassiveSpells.ParalysisImmunity
                If .clase <> eClass.Warrior And .clase <> eClass.Worker And .clase <> eClass.Thief Then
                    PassiveConditionMet = False
                    Exit Function
                End If
                
                If Not CheckPassiveAssigned(TargetIndex, ParalysisImmunity) Then
                    PassiveConditionMet = False
                    Exit Function
                End If
                
                PassiveConditionMet = HasMaxAttributes(TargetIndex)
                
                Exit Function
            ' IndomitableWill Conditions
            Case ePassiveSpells.IndomitableWill
                If .clase <> eClass.Warrior And .clase <> eClass.Worker And .clase <> eClass.Thief Then
                    PassiveConditionMet = False
                    Exit Function
                End If
                
                If Not CheckPassiveAssigned(TargetIndex, IndomitableWill) Then
                    PassiveConditionMet = False
                    Exit Function
                End If
               
                PassiveConditionMet = HasMaxAttributes(TargetIndex)
        
                Exit Function
            Case ePassiveSpells.Regeneration
                If .clase <> eClass.Warrior And .clase <> eClass.Worker And .clase <> eClass.Thief Then
                    PassiveConditionMet = False
                    Exit Function
                End If
                
            Case ePassiveSpells.VitalRestoration
                If .clase <> eClass.Warrior And .clase <> eClass.Worker And .clase <> eClass.Thief Then
                    PassiveConditionMet = False
                    Exit Function
                End If
            
        End Select
    
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function PassiveConditionMet de modPassiveSkills.bas")
End Function

Public Function ImmunityConditionMet(ByVal TargetIndex As Integer) As Boolean
On Error GoTo ErrHandler
  
    Dim conditionMet As Boolean
    
    With UserList(TargetIndex)
        
        If .Invent.EscudoEqpSlot <> 0 And .flags.Navegando = False And HasMaxAttributes(TargetIndex) = True Then
            If .Invent.WeaponEqpSlot = 0 Then
                conditionMet = True
            Else
                conditionMet = ObjData(.Invent.WeaponEqpObjIndex).proyectil = 0
            End If
        End If
    
    End With

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function ImmunityConditionMet de modPassiveSkills.bas")
End Function

Function HasMaxAttributes(ByVal TargetIndex As Integer) As Boolean
On Error GoTo ErrHandler
  

    HasMaxAttributes = UserList(TargetIndex).Stats.UserAtributos(eAtributos.Agilidad) = MinimoInt(ConstantesBalance.MaxAtributos, UserList(TargetIndex).Stats.UserAtributosBackUP(Agilidad) * 2) And UserList(TargetIndex).Stats.UserAtributos(eAtributos.Fuerza) = MinimoInt(ConstantesBalance.MaxAtributos, UserList(TargetIndex).Stats.UserAtributosBackUP(Fuerza) * 2)
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasMaxAttributes de modPassiveSkills.bas")
End Function

Public Function HasIndomitableWill(ByVal TargetIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 22/04/2015
'Checks if the user has turbation immunity.
'************************************************************************
On Error GoTo ErrHandler
  

Dim HasPassive As Boolean

    With UserList(TargetIndex).Stats
  
        'For Each Item In .UserPassives
        '
        '    If Item = ePassiveSpells.IndomitableWill Then
        '        HasPassive = True
        '    End If
        '
        'Next
        Dim I As Integer
         For I = 1 To MAXUSERPASSIVES
            If .UserPassives(I).ID = ePassiveSpells.ParalysisImmunity Then
                HasPassive = True
            End If
         Next I
    
        If HasPassive = False Then
            HasIndomitableWill = False
        End If
            'End Function
        
        If HasMaxAttributes(TargetIndex) Then
            If HasPassive = True Then
                HasIndomitableWill = True
            End If
        Else
            HasIndomitableWill = False
        End If

    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasIndomitableWill de modPassiveSkills.bas")
End Function

Public Function HasRegeneration(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 10/06/2015
'Checks if the user has Regeneration passive skill
'************************************************************************
On Error GoTo ErrHandler
  
    
    With UserList(UserIndex).Stats
  
        'For Each Item In .UserPassives
        '
        '    If Item = ePassiveSpells.Regeneration Then
        '        HasRegeneration = True
        '    End If
        '
        'Next

    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasRegeneration de modPassiveSkills.bas")
End Function

Public Function HasVitalRestoration(ByVal UserIndex As Integer) As Boolean
'************************************************************************
'Author: Lucas Figelj(Luke)
'Last Modification: 10/06/2015
'Checks if the user has Vital Restoration passive skill
'************************************************************************
On Error GoTo ErrHandler
  
    With UserList(UserIndex).Stats
  
        'For Each Item In .UserPassives
        '
        '    If Item = ePassiveSpells.VitalRestoration Then
        '        HasVitalRestoration = True
        '    End If
        '
        'Next

    End With

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasVitalRestoration de modPassiveSkills.bas")
End Function

Private Function CheckPassiveAssigned(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells) As Boolean
On Error GoTo ErrHandler
  

    CheckPassiveAssigned = False
    With UserList(UserIndex).Stats
        Dim I As Integer
         For I = 1 To MAXUSERPASSIVES
            If .UserPassives(I).ID = Passive Then
                CheckPassiveAssigned = True
            End If
         Next I
    End With
    
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CheckPassiveAssigned de modPassiveSkills.bas")
End Function

Public Function HasPassiveEnabled(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells) As Boolean
On Error GoTo ErrHandler
  
    HasPassiveEnabled = UserList(UserIndex).Stats.UserPassives(Passive).Enabled
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function HasPassiveEnabled de modPassiveSkills.bas")
End Function

Public Sub EnablePassive(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells, Optional ByVal Enabled As Boolean = True)
On Error GoTo ErrHandler
  
    UserList(UserIndex).Stats.UserPassives(Passive).Enabled = Enabled
     
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub EnablePassive de modPassiveSkills.bas")
End Sub

Public Sub SendBerserkEffect(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells, ByVal Enabled As Boolean)
On Error GoTo ErrHandler
  
    If Enabled Then
        Call WriteConsoleMsg(UserIndex, "La habilidad pasiva Berserk se activó automáticamente.", FontTypeNames.FONTTYPE_INFO)
        'TODO: Nightw - Change the FX to the corresponding glow effect.
        'Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessageCreateFX(UserList(UserIndex).Char.CharIndex, FXIDs.FXMEDITARCHICO, INFINITE_LOOPS, True))
    Else
        Call WriteConsoleMsg(UserIndex, "La habilidad pasiva Berserk se desactivó.", FontTypeNames.FONTTYPE_INFO)
        'Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessageCreateFX(UserList(UserIndex).Char.CharIndex, 0, INFINITE_LOOPS, True))
    End If
    
    Call WriteBerserkerEnabled(UserIndex, Enabled)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub SendBerserkEffect de modPassiveSkills.bas")
End Sub

Public Sub CheckPassivesEligibility(ByVal UserIndex As Integer, ByVal skill As Integer)
    ' If we raised the skill level, then check for the Passive skills
On Error GoTo ErrHandler
  

    Dim skillAmount As Integer
    skillAmount = GetSkills(UserIndex, skill)
 
    If skillAmount >= 100 Then
        Call LearnPassive(UserIndex, ePassiveSpells.Berserk)
    End If
    If skillAmount >= 80 Then
        Call LearnPassive(UserIndex, ePassiveSpells.VitalRestoration)
    End If
    If skillAmount >= 60 Then
        Call LearnPassive(UserIndex, ePassiveSpells.IndomitableWill)
    End If
    If skillAmount >= 40 Then
        Call LearnPassive(UserIndex, ePassiveSpells.ParalysisImmunity)
    End If
    If skillAmount >= 20 Then
        Call LearnPassive(UserIndex, ePassiveSpells.Regeneration)
    End If

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub CheckPassivesEligibility de modPassiveSkills.bas")
End Sub

Private Sub LearnPassive(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells)
On Error GoTo ErrHandler
  
    If Not HasPassiveAssigned(UserIndex, Passive) And CanLearnPassive(UserIndex, Passive) Then
        Call SaveUserPassiveDB(UserIndex, Passive)
        UserList(UserIndex).Stats.UserPassives(Passive).ID = Passive
        UserList(UserIndex).Stats.UserPassives(Passive).Enabled = PassiveConditionMet(UserIndex, Passive)
        
        Select Case Passive
            Case ePassiveSpells.Berserk
                Call WriteConsoleMsg(UserIndex, "¡Hás ganado la habilidad pasiva Berserk!", FontTypeNames.FONTTYPE_INFO)
            Case ePassiveSpells.IndomitableWill
                Call WriteConsoleMsg(UserIndex, "¡Hás ganado la habilidad pasiva Voluntad Inquebrantable!", FontTypeNames.FONTTYPE_INFO)
            Case ePassiveSpells.ParalysisImmunity
                Call WriteConsoleMsg(UserIndex, "¡Hás ganado la habilidad pasiva Protección!", FontTypeNames.FONTTYPE_INFO)
            Case ePassiveSpells.Regeneration
                Call WriteConsoleMsg(UserIndex, "¡Hás ganado la habilidad pasiva Regeneración!", FontTypeNames.FONTTYPE_INFO)
            Case ePassiveSpells.VitalRestoration
                Call WriteConsoleMsg(UserIndex, "¡Hás ganado la habilidad pasiva Restauración Vital!", FontTypeNames.FONTTYPE_INFO)
        End Select
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub LearnPassive de modPassiveSkills.bas")
End Sub

Private Function CanLearnPassive(ByVal UserIndex As Integer, ByVal Passive As ePassiveSpells) As Boolean
On Error GoTo ErrHandler
  
    CanLearnPassive = False
    
    With UserList(UserIndex)
        Select Case Passive
            Case ePassiveSpells.Berserk
                CanLearnPassive = .clase = eClass.Warrior
            Case Else
                CanLearnPassive = .clase = eClass.Warrior Or .clase = eClass.Thief Or .clase = eClass.Worker
        End Select
    End With
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function CanLearnPassive de modPassiveSkills.bas")
End Function

