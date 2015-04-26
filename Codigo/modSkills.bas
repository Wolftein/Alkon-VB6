Attribute VB_Name = "modSkills"
'**************************************************************************
'Argentum Online
'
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
'**************************************************************************

'
' Module author: D'Artagnan (14/04/2015)
'

Option Explicit

Public Sub AddAssignedSkills(ByVal nUserIndex As Integer, ByVal skill As eSkill, ByVal value As Byte)
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Add the specified amount of assigned skills.
'******************************************
    If GetSkills(nUserIndex, skill) >= 100 Then Exit Sub
    
    With UserList(nUserIndex)
        .Stats.AssignedSkills(skill) = .Stats.AssignedSkills(skill) + value
    End With
End Sub

Public Sub AddNaturalSkills(ByVal nUserIndex As Integer, ByVal skill As eSkill, ByVal value As Byte)
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Add the specified amount of natural skills.
'******************************************
    If GetSkills(nUserIndex, skill) >= 100 Then Exit Sub
    
    With UserList(nUserIndex)
        .Stats.NaturalSkills(skill) = .Stats.NaturalSkills(skill) + value
    End With
End Sub

Public Function FreeSkillsByClass(ByVal Class As eClass)
'***************************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Return the free skills earned per level for the specifiec class.
'***************************************************
    Select Case Class
        Case eClass.Mage, eClass.Bard, eClass.Cleric, eClass.Druid
            FreeSkillsByClass = 2
        
        Case eClass.Paladin, eClass.Assasin, eClass.Bandit
            FreeSkillsByClass = 3
        
        Case eClass.Warrior, eClass.Thief
            FreeSkillsByClass = 4
        
        Case eClass.Worker
            FreeSkillsByClass = 5
        
        Case Else
            FreeSkillsByClass = 3
    End Select
End Function

Public Function InitialSkillsByClass(ByVal Class As eClass)
'***************************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Return the initial skills earned for the specifiec class.
'***************************************************
    Select Case Class
        Case eClass.Mage
            InitialSkillsByClass = 2
        
        Case eClass.Druid, eClass.Assasin
            InitialSkillsByClass = 7
        
        Case eClass.Cleric
            InitialSkillsByClass = 15
        
        Case eClass.Paladin
            InitialSkillsByClass = 3
        
        Case eClass.Bandit
            InitialSkillsByClass = 10
        
        Case eClass.Warrior, eClass.Thief
            InitialSkillsByClass = 4
        
        Case eClass.Worker
            InitialSkillsByClass = 5
        
        Case Else
            InitialSkillsByClass = 3
    End Select
End Function

Public Function GetAssignedSkills(ByVal nUserIndex As Integer, ByVal skill As eSkill) As Byte
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'
'******************************************
    GetAssignedSkills = UserList(nUserIndex).Stats.AssignedSkills(skill)
End Function

Public Function GetNaturalSkills(ByVal nUserIndex As Integer, ByVal skill As eSkill) As Byte
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'
'******************************************
    GetNaturalSkills = UserList(nUserIndex).Stats.NaturalSkills(skill)
End Function

Public Function GetSkills(ByVal nUserIndex As Integer, ByVal skill As eSkill) As Byte
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Get the amount of skills including both natural and assigned.
'******************************************
    GetSkills = GetAssignedSkills(nUserIndex, skill) + GetNaturalSkills(nUserIndex, skill)
End Function

Public Function NaturalSkillsAvailable(ByVal nUserIndex As Integer, ByVal skill As eSkill) As Boolean
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Return True if the specified skill can be trained.
'False otherwise.
'******************************************
    With UserList(nUserIndex)
        NaturalSkillsAvailable = GetNaturalSkills(nUserIndex, skill) < LevelSkill(.Stats.ELV).LevelValue
    End With
End Function

Public Sub ZeroSkills(ByVal nUserIndex As Integer, ByVal skill As eSkill, _
                      Optional ByVal bNatural As Boolean = True, _
                      Optional ByVal bAssigned As Boolean = True)
'******************************************
'Author: D'Artagnan
'Date: 14/04/2015
'Reset the amount of the specified skills.
'******************************************
    With UserList(nUserIndex).Stats
        If bNatural Then .NaturalSkills(skill) = 0
        If bAssigned Then .AssignedSkills(skill) = 0
    End With
End Sub
