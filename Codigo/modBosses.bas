Attribute VB_Name = "modBosses"
'---------------------------------------------------------------------------------------
' Module    : modAmigos
' Author    : Anagrama
' Date      : No me acuerdo ponele que septiembre del 2016 yo que se no jodan.
' Purpose   : Metodos y propiedades del sistema de bosses, maneja el bosses.dat y el spawn.
'---------------------------------------------------------------------------------------

Option Explicit

Public Type tBossData
    NpcIndex As Integer
    SpawnPos As WorldPos
    Maps() As Integer
    Minions() As Integer
    MinAmount As Integer
    MaxAmount As Integer
    Amount As Integer
    Alive As Boolean
    CurAmount As Integer
End Type

Public BossData() As tBossData

Public Sub LoadBossData()
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumBosses As Byte
    Dim Tmp As String
    Dim TmpArray() As String
    
    NumBosses = Val(GetVar(DatPath & "Bosses.dat", "INIT", "NumBosses"))
    ReDim BossData(1 To NumBosses) As tBossData
    
    For I = 1 To NumBosses
        With BossData(I)
            .NpcIndex = Val(GetVar(DatPath & "Bosses.dat", "Boss" & I, "NpcIndex"))
            Tmp = GetVar(DatPath & "Bosses.dat", "Boss" & I, "SpawnPos")
            .SpawnPos.Map = Val(ReadField(1, Tmp, Asc("-")))
            .SpawnPos.X = Val(ReadField(2, Tmp, Asc("-")))
            .SpawnPos.Y = Val(ReadField(3, Tmp, Asc("-")))
            TmpArray = Split(GetVar(DatPath & "Bosses.dat", "Boss" & I, "Maps"), "-")
            ReDim .Maps(0 To UBound(TmpArray)) As Integer
            For a = 0 To UBound(TmpArray)
                .Maps(a) = Val(TmpArray(a))
            Next a
            TmpArray = Split(GetVar(DatPath & "Bosses.dat", "Boss" & I, "Minions"), "-")
            ReDim .Minions(0 To UBound(TmpArray)) As Integer
            For a = 0 To UBound(TmpArray)
                .Minions(a) = Val(TmpArray(a))
            Next a
            Tmp = GetVar(DatPath & "Bosses.dat", "Boss" & I, "Amount")
            .MinAmount = Val(ReadField(1, Tmp, Asc("-")))
            .MaxAmount = Val(ReadField(2, Tmp, Asc("-")))
            .Amount = RandomNumber(.MinAmount, .MaxAmount)
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadBossData del Módulo modBosses")
End Sub

Public Sub RestartBossSpawn(ByVal BossIndex As Byte)
On Error GoTo ErrHandler
    Dim Amount As Integer
    
    With BossData(BossIndex)
        .Amount = RandomNumber(.MinAmount, .MaxAmount)
        .Alive = False
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub RestartBossSpawn del Módulo modBosses")
End Sub

Public Sub CheckBossSpawn(ByVal NpcIndex As Integer)
On Error GoTo ErrHandler
    Dim I As Byte
    Dim j As Byte
    Dim BossIndex As Byte
    Dim BossNpcIndex As Integer
    Dim BossText As String
    
    BossIndex = GetBossIndexFromMap(Npclist(NpcIndex).Pos.Map)
    If BossIndex = 0 Then Exit Sub
    
    With BossData(BossIndex)
        For I = 0 To UBound(.Minions)
            If .Minions(I) = Npclist(NpcIndex).Numero Then
                If .CurAmount >= .Amount Then
                    .Alive = True
                    BossNpcIndex = SpawnNpc(.NpcIndex, .SpawnPos, False, False)
                    
                    BossText = "El jefe " & Npclist(BossNpcIndex).Name & " ha sido invocado"
                    
                    ' Send the Shake effect to the users located in the map where the boss should spawn.
                    Call SendData(toMap, .SpawnPos.Map, PrepareStartEffect(ClientPresentEffects.BossAppears, BossText))
                    
                    ' Send the Shake effect to the users in the maps where the NPCs should be killed
                    For j = 0 To UBound(.Maps)
                        If .SpawnPos.Map <> .Maps(j) Then
                            Call SendData(toMap, .Maps(j), PrepareStartEffect(ePresentEffect.SpawnBoss, BossText))
                        End If
                    Next j

                    Npclist(BossNpcIndex).flags.Boss = BossIndex
                    .CurAmount = 0
                    Exit Sub
                Else
                    If .Alive = False Then _
                        .CurAmount = .CurAmount + 1
                    Exit Sub
                End If
            End If
        Next I
    End With
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub CheckBossSpawn del Módulo modBosses")
End Sub

Public Function GetBossIndexFromMap(ByVal Map As Integer) As Byte
On Error GoTo ErrHandler
    Dim I As Byte
    Dim MapI As Byte
    
    For I = 1 To UBound(BossData)
        With BossData(I)
            For MapI = 0 To UBound(.Maps)
                If .Maps(MapI) = Map Then
                    GetBossIndexFromMap = I
                    Exit Function
                End If
            Next MapI
        End With
    Next I
    
    Exit Function
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Function GetBossIndexFromMap del Módulo modBosses")
End Function
