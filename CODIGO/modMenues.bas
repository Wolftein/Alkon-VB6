Attribute VB_Name = "modMenues"
Option Explicit

Public DisplayingMenu As Byte

Public Sub LoadMenuInfo()
On Error GoTo ErrHandler
  
On Error Resume Next

    Dim filePath As String
    
    filePath = App.path & "\init\Menu.dat"
    
    If Not FileExist(filePath, vbArchive) Then
        Call MsgBox("ERROR: no se ha podido cargar los menues. Falta el archivo menu.dat, reinstale el juego", vbCritical + vbOKOnly)
        Exit Sub
    End If
    
    Dim NumMenues As Long
    NumMenues = Val(GetVar(filePath, "INIT", "NumMenues"))
    
    If NumMenues > 0 Then ReDim MenuInfo(1 To NumMenues)
    
    Dim Index As Long
    Dim ActionIndex As Long
    Dim iTemp As Integer
    
    For Index = 1 To NumMenues
        
        iTemp = Val(GetVar(filePath, "MENU" & Index, "NumActions"))
        
        With MenuInfo(Index)
            .NumActions = CByte(iTemp)
        
            If iTemp > 0 Then
                ReDim .Actions(1 To iTemp)
                
                For ActionIndex = 1 To iTemp
                    .Actions(ActionIndex).ActionIndex = Val(GetVar(filePath, "MENU" & Index, "Action" & ActionIndex))
                    .Actions(ActionIndex).NormalGrh = Val(GetVar(filePath, "MENU" & Index, "NormalGrh" & ActionIndex))
                    .Actions(ActionIndex).FocusGrh = Val(GetVar(filePath, "MENU" & Index, "FocusGrh" & ActionIndex))
                Next ActionIndex
            End If
        End With
    Next Index
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadMenuInfo de modMenues.bas")
End Sub

Public Sub PerformMenuAction(ByVal Action As Byte)
On Error GoTo ErrHandler
  

    Debug.Print "Perform: " & Action
    Select Case Action
    
        Case eMenuAction.ieCommerce
            Call WriteCommerceStart
            
        Case eMenuAction.iePriestHeal
            'si está muerto resucita, sino cura
            If UserMinHP = 0 Then
                Call WriteResucitate
            Else
                Call WriteHeal
            End If
            
        Case eMenuAction.ieHogar
            Call WriteHome
            
        Case eMenuAction.iePetStand
            Call WritePetStand
            
        Case eMenuAction.iePetFollow
            Call WritePetFollow
            
        Case eMenuAction.ieReleasePet
            Call WriteReleasePet(False)
            
        Case eMenuAction.ieTrain
            Call WriteTrainList
            
        Case eMenuAction.ieSummonLastNpc
            If LastNpcSummoned <> 0 Then Call WriteTrain(LastNpcSummoned)
        
        Case eMenuAction.ieRestToggle
            'Call WriteRest
            Call WriteDoubleClick(frmMain.tx, frmMain.tY)
        
        Case eMenuAction.ieBank
            Call WriteBankStart
            
        Case eMenuAction.ieFactionEnlist
            Call WriteEnlist
            
        Case eMenuAction.ieFactionReward
            Call WriteReward
            
        Case eMenuAction.ieFactionWithdraw
            Call WriteLeaveFaction
            
        Case eMenuAction.ieFactionInfo
            Call WriteInformation
            
        Case eMenuAction.ieGamble
            If iLastBet <> 0 Then Call WriteGamble(iLastBet)
        
        Case eMenuAction.ieShareNpc
            Call WriteShareNpc
            
        Case eMenuAction.ieStopSharingNpc
            Call WriteStopSharingNpc
        
        Case eMenuAction.ieBlacksmith, eMenuAction.ieMakeLingot, eMenuAction.ieMeltDown, _
            eMenuAction.ieTameNpc, eMenuAction.ieMakeFireWood, eMenuAction.ieLightFire
            
            Call WriteMenuAction(Action, Inventario.SelectedItem)
    End Select
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub PerformMenuAction de modMenues.bas")
End Sub
