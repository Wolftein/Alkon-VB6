Attribute VB_Name = "modCrafting"
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Modulo contenedor de todos los metodos y propiedades que forman parte del sistema unificado de crafteo complejo.
'***************************************************
Option Explicit

Public Type tCraftStation
    RecipeIndex As Integer
    CraftingProbability As Byte
    BlacksmithSkillNeeded As Byte
    CarpenterSkillNeeded As Byte
End Type

Public Type tCraftingItem
    ObjIndex As Integer
    Amount As Integer
End Type

Public Type tCraftingRecipes
    ObjIndex As Integer
    CraftItem() As tCraftingItem
    
    CraftingProbability As Integer
    BlacksmithSkillNeeded As Integer
    CarpenterSkillNeeded As Integer
End Type

Public Enum eCraftingStation
    Herreria = 0
    Carpinteria = 1
End Enum

Public Enum eCraftingSubStation
    ArmasH = 0
    ArmadurasH
    ObjC
    LASTINDEX
End Enum

Public CraftingRecipes() As tCraftingRecipes
Public ArmasHerrero() As tCraftStation
Public ArmadurasHerrero() As tCraftStation
Public UpgradeHerrero() As tCraftStation
Public ObjCarpintero() As tCraftStation
Public UpgradeCarpintero() As tCraftStation

Public Sub LoadCraftingRecipes()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga de DATs las recetas de crafteo.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumRecipes As Byte
    Dim Tmp As String
    
    NumRecipes = Val(GetVar(DatPath & "CraftingRecipes.dat", "INIT", "Recipes"))
    ReDim CraftingRecipes(1 To NumRecipes) As tCraftingRecipes

    For I = 1 To NumRecipes
        With CraftingRecipes(I)
            .ObjIndex = Val(GetVar(DatPath & "CraftingRecipes.dat", "Recipe" & I, "Item"))
            ReDim .CraftItem(1 To Val(GetVar(DatPath & "CraftingRecipes.dat", "Recipe" & I, "CraftItems")))
            For a = 1 To UBound(.CraftItem)
                Tmp = GetVar(DatPath & "CraftingRecipes.dat", "Recipe" & I, "CraftItem" & a)
                .CraftItem(a).ObjIndex = Val(ReadField(1, Tmp, Asc("-")))
                .CraftItem(a).Amount = Val(ReadField(2, Tmp, Asc("-")))
                .BlacksmithSkillNeeded = Val(GetVar(DatPath & "CraftingRecipes.dat", "Recipe" & I, "BlacksmithSkillNeeded"))
                .CarpenterSkillNeeded = Val(GetVar(DatPath & "CraftingRecipes.dat", "Recipe" & I, "CarpenterSkillNeeded"))
            Next a
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadCraftingRecipes del Módulo modCrafting")
End Sub

Public Sub LoadCraftingStations()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga todos los dats relacionados al crafting.
'***************************************************
On Error GoTo ErrHandler

    Call LoadArmasHerrero
    Call LoadArmadurasHerrero
    'Call LoadUpgradeHerrero
    Call LoadObjCarpintero
    'Call LoadUpgradeCarpintero
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadCraftingStations del Módulo modCrafting")
End Sub

Public Sub LoadArmasHerrero()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga de DATs las armas de herreria.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumRecipes As Byte
    Dim Tmp As String
    
    NumRecipes = Val(GetVar(DatPath & "ArmasHerrero.dat", "INIT", "Recipes"))
    ReDim ArmasHerrero(1 To NumRecipes) As tCraftStation

    For I = 1 To NumRecipes
        With ArmasHerrero(I)
            .RecipeIndex = Val(GetVar(DatPath & "ArmasHerrero.dat", "Arma" & I, "RecipeIndex"))
            .CraftingProbability = Val(GetVar(DatPath & "ArmasHerrero.dat", "Arma" & I, "CraftingProbability"))
            .BlacksmithSkillNeeded = Val(GetVar(DatPath & "ArmasHerrero.dat", "Arma" & I, "BlacksmithSkillNeeded"))
            .CarpenterSkillNeeded = Val(GetVar(DatPath & "ArmasHerrero.dat", "Arma" & I, "CarpenterSkillNeeded"))
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadArmasHerrero del Módulo modCrafting")
End Sub

Public Sub LoadArmadurasHerrero()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga de DATs las armaduras de herreria.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumRecipes As Byte
    Dim Tmp As String
    
    NumRecipes = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "INIT", "Recipes"))
    ReDim ArmadurasHerrero(1 To NumRecipes) As tCraftStation

    For I = 1 To NumRecipes
        With ArmadurasHerrero(I)
            .RecipeIndex = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "Armadura" & I, "RecipeIndex"))
            .CraftingProbability = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "Armadura" & I, "CraftingProbability"))
            .BlacksmithSkillNeeded = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "Armadura" & I, "BlacksmithSkillNeeded"))
            .CarpenterSkillNeeded = Val(GetVar(DatPath & "ArmadurasHerrero.dat", "Armadura" & I, "CarpenterSkillNeeded"))
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadArmadurasHerrero del Módulo modCrafting")
End Sub

Public Sub LoadUpgradeHerrero()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga de DATs las mejoras de herreria.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumRecipes As Byte
    Dim Tmp As String
    
    NumRecipes = Val(GetVar(DatPath & "UpgradeHerrero.dat", "INIT", "Recipes"))
    ReDim UpgradeHerrero(1 To NumRecipes) As tCraftStation

    For I = 1 To NumRecipes
        With UpgradeHerrero(I)
            .RecipeIndex = Val(GetVar(DatPath & "UpgradeHerrero.dat", "Recipe" & I, "RecipeIndex"))
            .CraftingProbability = Val(GetVar(DatPath & "UpgradeHerrero.dat", "Recipe" & I, "CraftingProbability"))
            .BlacksmithSkillNeeded = Val(GetVar(DatPath & "UpgradeHerrero.dat", "Recipe" & I, "BlacksmithSkillNeeded"))
            .CarpenterSkillNeeded = Val(GetVar(DatPath & "UpgradeHerrero.dat", "Recipe" & I, "CarpenterSkillNeeded"))
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadUpgradeHerrero del Módulo modCrafting")
End Sub

Public Sub LoadObjCarpintero()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga de DATs los objetos de carpinteria.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumRecipes As Byte
    Dim Tmp As String
    
    NumRecipes = Val(GetVar(DatPath & "ObjCarpintero.dat", "INIT", "Recipes"))
    ReDim ObjCarpintero(1 To NumRecipes) As tCraftStation

    For I = 1 To NumRecipes
        With ObjCarpintero(I)
            .RecipeIndex = Val(GetVar(DatPath & "ObjCarpintero.dat", "OBJ" & I, "RecipeIndex"))
            .CraftingProbability = Val(GetVar(DatPath & "ObjCarpintero.dat", "OBJ" & I, "CraftingProbability"))
            .BlacksmithSkillNeeded = Val(GetVar(DatPath & "ObjCarpintero.dat", "OBJ" & I, "BlacksmithSkillNeeded"))
            .CarpenterSkillNeeded = Val(GetVar(DatPath & "ObjCarpintero.dat", "OBJ" & I, "CarpenterSkillNeeded"))
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadObjCarpintero del Módulo modCrafting")
End Sub

Public Sub LoadUpgradeCarpintero()
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Carga de DATs las mejoras de carpinteria.
'***************************************************
On Error GoTo ErrHandler

    Dim I As Byte
    Dim a As Byte
    Dim NumRecipes As Byte
    Dim Tmp As String
    
    NumRecipes = Val(GetVar(DatPath & "UpgradeCarpintero.dat", "INIT", "Recipes"))
    ReDim UpgradeCarpintero(1 To NumRecipes) As tCraftStation

    For I = 1 To NumRecipes
        With UpgradeCarpintero(I)
            .RecipeIndex = Val(GetVar(DatPath & "UpgradeCarpintero.dat", "Recipe" & I, "RecipeIndex"))
            .CraftingProbability = Val(GetVar(DatPath & "UpgradeCarpintero.dat", "Recipe" & I, "RecipeIndex"))
            .BlacksmithSkillNeeded = Val(GetVar(DatPath & "UpgradeCarpintero.dat", "Recipe" & I, "RecipeIndex"))
            .CarpenterSkillNeeded = Val(GetVar(DatPath & "UpgradeCarpintero.dat", "Recipe" & I, "RecipeIndex"))
        End With
    Next I
    
    Exit Sub
    
ErrHandler:
    Call LogError("Error " & Err.Number & " (" & Err.Description & ") en Sub LoadUpgradeCarpintero del Módulo modCrafting")
End Sub

Public Function PuedeConstruir(ByVal UserIndex As Integer, ByVal Station As Byte, ByVal StationRecipeIndex As Integer) As Boolean
'***************************************************
'Author: Anagrama
'Last Modification: 01/04/2017
'01/04/2017: Anagrama - Valida si el usuario puede construir los items solicitado, dentro de la estacion de crafteo solicitada.
'***************************************************
On Error GoTo ErrHandler
    Dim WeaponIndex As Integer
    
    If Station < 0 Or Station > eCraftingSubStation.LASTINDEX Then Exit Function
        
    Select Case Station
        Case eCraftingSubStation.ArmasH
            If StationRecipeIndex < 1 Or StationRecipeIndex > UBound(ArmasHerrero) Then Exit Function
            
            WeaponIndex = UserList(UserIndex).Invent.WeaponEqpObjIndex

            If WeaponIndex <> ConstantesItems.MartilloHerrero And WeaponIndex <> ConstantesItems.MartilloHerreroNW Then
                Call WriteConsoleMsg(UserIndex, "Debes tener equipado el martillo de herrero para trabajar.", FontTypeNames.FONTTYPE_INFO)
                Call WriteStopWorking(UserIndex)
                Exit Function
            End If
            
            ' Check if the user have the required skills
            If ArmasHerrero(StationRecipeIndex).BlacksmithSkillNeeded <= _
                Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(UserList(UserIndex).clase), 0) Then
                If Not ArmasHerrero(StationRecipeIndex).CarpenterSkillNeeded <= _
                    Round(GetSkills(UserIndex, eSkill.Carpinteria) / ModCarpinteria(UserList(UserIndex).clase), 0) Then
                        Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en carpintería!.", FontTypeNames.FONTTYPE_INFO)
                        Exit Function
                End If
            Else
                Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en herrería!.", FontTypeNames.FONTTYPE_INFO)
                Exit Function
            End If
        
            Call ConstruirObjeto(UserIndex, ArmasHerrero(StationRecipeIndex).RecipeIndex)
        Case eCraftingSubStation.ArmadurasH
            If StationRecipeIndex < 1 Or StationRecipeIndex > UBound(CraftingRecipes) Then Exit Function
            
            WeaponIndex = UserList(UserIndex).Invent.WeaponEqpObjIndex
        
            If WeaponIndex <> ConstantesItems.MartilloHerrero And WeaponIndex <> ConstantesItems.MartilloHerreroNW Then
                Call WriteConsoleMsg(UserIndex, "Debes tener equipado el martillo de herrero para trabajar.", FontTypeNames.FONTTYPE_INFO)
                Call WriteStopWorking(UserIndex)
                Exit Function
            End If
            
            If ArmadurasHerrero(StationRecipeIndex).BlacksmithSkillNeeded <= _
                Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(UserList(UserIndex).clase), 0) Then
                If Not ArmadurasHerrero(StationRecipeIndex).CarpenterSkillNeeded <= _
                    Round(GetSkills(UserIndex, eSkill.Carpinteria) / ModCarpinteria(UserList(UserIndex).clase), 0) Then
                        Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en carpintería!.", FontTypeNames.FONTTYPE_INFO)
                        Exit Function
                End If
            Else
                Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en herrería!.", FontTypeNames.FONTTYPE_INFO)
                Exit Function
            End If
            
            Call ConstruirObjeto(UserIndex, ArmadurasHerrero(StationRecipeIndex).RecipeIndex)
        'Case eCraftingSubStation.UpgradeH
        '    If StationRecipeIndex < 1 Or StationRecipeIndex > UBound(UpgradeHerrero) Then Exit Function
        '
        '    WeaponIndex = UserList(UserIndex).Invent.WeaponEqpObjIndex
        '
        '    If WeaponIndex <> ConstantesItems.MartilloHerrero And WeaponIndex <> ConstantesItems.MartilloHerreroNW Then
        '        Call WriteConsoleMsg(UserIndex, "Debes tener equipado el martillo de herrero para trabajar.", FontTypeNames.FONTTYPE_INFO)
        '        Call WriteStopWorking(UserIndex)
        '        Exit Function
        '    End If
        '
        '    If UpgradeHerrero(StationRecipeIndex).BlacksmithSkillNeeded <= _
        '        Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(UserList(UserIndex).clase), 0) Then
        '        If Not UpgradeHerrero(StationRecipeIndex).CarpenterSkillNeeded <= _
        '            Round(GetSkills(UserIndex, eSkill.Carpinteria) / ModCarpinteria(UserList(UserIndex).clase), 0) Then
        '                Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en carpintería!.", FontTypeNames.FONTTYPE_INFO)
        '                Exit Function
        '        End If
        '    Else
        '        Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en herrería!.", FontTypeNames.FONTTYPE_INFO)
        '        Exit Function
        '    End If
        '
        '    Call ConstruirObjeto(UserIndex, UpgradeHerrero(StationRecipeIndex).RecipeIndex)
        Case eCraftingSubStation.ObjC
            If StationRecipeIndex < 1 Or StationRecipeIndex > UBound(ObjCarpintero) Then Exit Function
            
            WeaponIndex = UserList(UserIndex).Invent.WeaponEqpObjIndex
        
            If WeaponIndex <> ConstantesItems.SerruchoCarpintero And WeaponIndex <> ConstantesItems.SerruchoCarpinteroNW Then
                Call WriteConsoleMsg(UserIndex, "Debes tener equipado el martillo de herrero para trabajar.", FontTypeNames.FONTTYPE_INFO)
                Call WriteStopWorking(UserIndex)
                Exit Function
            End If
            
            If ObjCarpintero(StationRecipeIndex).BlacksmithSkillNeeded <= _
                Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(UserList(UserIndex).clase), 0) Then
                If Not ObjCarpintero(StationRecipeIndex).CarpenterSkillNeeded <= _
                    Round(GetSkills(UserIndex, eSkill.Carpinteria) / ModCarpinteria(UserList(UserIndex).clase), 0) Then
                        Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en carpintería!.", FontTypeNames.FONTTYPE_INFO)
                        Exit Function
                End If
            Else
                Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en herrería!.", FontTypeNames.FONTTYPE_INFO)
                Exit Function
            End If
            
            Call ConstruirObjeto(UserIndex, ObjCarpintero(StationRecipeIndex).RecipeIndex)
        'Case eCraftingSubStation.UpgradeC
        '    If StationRecipeIndex < 1 Or StationRecipeIndex > UBound(UpgradeCarpintero) Then Exit Function
        '
        '    WeaponIndex = UserList(UserIndex).Invent.WeaponEqpObjIndex
        '
        '    If WeaponIndex <> ConstantesItems.SerruchoCarpintero And WeaponIndex <> ConstantesItems.SerruchoCarpinteroNW Then
        '        Call WriteConsoleMsg(UserIndex, "Debes tener equipado el martillo de herrero para trabajar.", FontTypeNames.FONTTYPE_INFO)
        '        Call WriteStopWorking(UserIndex)
        '        Exit Function
        '    End If
        '
        '    If UpgradeCarpintero(StationRecipeIndex).BlacksmithSkillNeeded <= _
        '        Round(GetSkills(UserIndex, eSkill.Herreria) / ModHerreriA(UserList(UserIndex).clase), 0) Then
        '        If Not UpgradeCarpintero(StationRecipeIndex).CarpenterSkillNeeded <= _
        '            Round(GetSkills(UserIndex, eSkill.Carpinteria) / ModCarpinteria(UserList(UserIndex).clase), 0) Then
        '                Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en carpintería!.", FontTypeNames.FONTTYPE_INFO)
        '                Exit Function
        '        End If
        '    Else
        '        Call WriteConsoleMsg(UserIndex, "¡No tienes skills suficientes en herrería!.", FontTypeNames.FONTTYPE_INFO)
        '        Exit Function
        '    End If
        '
        '    Call ConstruirObjeto(UserIndex, UpgradeCarpintero(StationRecipeIndex).RecipeIndex)
    End Select
    
    PuedeConstruir = True
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function PuedeConstruir de modCrafting.bas")
End Function

Public Function ConstruirObjeto(ByVal UserIndex As Integer, ByVal RecipeIndex As Integer) As Boolean
'***************************************************
'Author: Anagrama
'Last Modification: 01/04/2017
'01/04/2017: Anagrama - Construye el objeto indicado si es posible.
'***************************************************
On Error GoTo ErrHandler
    Dim CantidadItems As Integer
    Dim OtroUserIndex As Integer
    
    With UserList(UserIndex)
        If isTradingWithUser(UserIndex) Then
            OtroUserIndex = getTradingUser(UserIndex)
                
            If (OtroUserIndex > 0) And (OtroUserIndex <= MaxUsers) Then
                Call WriteConsoleMsg(UserIndex, "¡¡Comercio cancelado, no puedes comerciar mientras trabajas!!", FontTypeNames.FONTTYPE_TALK)
                Call WriteConsoleMsg(OtroUserIndex, "¡¡Comercio cancelado por el otro usuario!!", FontTypeNames.FONTTYPE_TALK)
                
                Call LimpiarComercioSeguro(UserIndex)
            End If
        End If
            
        CantidadItems = .Construir.Cantidad
        
        'If .Construir.Cantidad < CantidadItems Then _
        '    CantidadItems = .Construir.Cantidad
            
        'If .Construir.Cantidad > 0 Then _
        '    .Construir.Cantidad = .Construir.Cantidad - CantidadItems
        
        If CantidadItems < 0 Then CantidadItems = 0
        
        If CantidadItems > 10000 Then CantidadItems = 10000
            
        If CantidadItems = 0 Then
            Call WriteStopWorking(UserIndex)
            Exit Function
        End If

        While CantidadItems > 0 And Not TieneMateriales(UserIndex, RecipeIndex, CantidadItems)
            CantidadItems = CantidadItems - 1
        Wend
        
        If CantidadItems = 0 Then
            Call WriteConsoleMsg(UserIndex, "¡No tienes suficientes materiales para construir este objeto!.", FontTypeNames.FONTTYPE_INFO)
            Call WriteStopWorking(UserIndex)
            Exit Function
        End If
        
        'Sacamos energía
        If .clase = eClass.Worker Then
            'Chequeamos que tenga los puntos antes de sacarselos
            If .Stats.MinSta >= ConstantesTrabajo.EsfuerzoExcavarMinero Then
                .Stats.MinSta = .Stats.MinSta - ConstantesTrabajo.EsfuerzoExcavarMinero
                Call WriteUpdateSta(UserIndex)
            Else
                Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
                Exit Function
            End If
        Else
            'Chequeamos que tenga los puntos antes de sacarselos
            If .Stats.MinSta >= ConstantesTrabajo.EsfuerzoExcavarGeneral Then
                .Stats.MinSta = .Stats.MinSta - ConstantesTrabajo.EsfuerzoExcavarGeneral
                Call WriteUpdateSta(UserIndex)
            Else
                Call WriteConsoleMsg(UserIndex, "No tienes suficiente energía.", FontTypeNames.FONTTYPE_INFO)
                Exit Function
            End If
        End If
        
        Call QuitarMateriales(UserIndex, RecipeIndex, CantidadItems)
        
        ' AGREGAR FX
        
        Select Case ObjData(CraftingRecipes(RecipeIndex).ObjIndex).OBJType
        
            Case eOBJType.otWeapon
                Call WriteConsoleMsg(UserIndex, "¡Has construido " & IIf(CantidadItems > 1, CantidadItems & " armas!", "el arma!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case eOBJType.otESCUDO
                Call WriteConsoleMsg(UserIndex, "¡Has construido " & IIf(CantidadItems > 1, CantidadItems & " escudos!", "el escudo!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case Is = eOBJType.otCASCO
                Call WriteConsoleMsg(UserIndex, "¡Has construido " & IIf(CantidadItems > 1, CantidadItems & " cascos!", "el casco!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case eOBJType.otArmadura
                Call WriteConsoleMsg(UserIndex, "¡Has construido " & IIf(CantidadItems > 1, CantidadItems & " armaduras!", "la armadura!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
            Case Else
                Call WriteConsoleMsg(UserIndex, "¡Has construido " & IIf(CantidadItems > 1, CantidadItems & " objetos!", "el objeto!"), FontTypeNames.FONTTYPE_INFO, eMessageType.Trabajo)
        End Select
        
        Dim MiObj As Obj
        
        MiObj.Amount = CantidadItems
        MiObj.ObjIndex = CraftingRecipes(RecipeIndex).ObjIndex
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(.Pos, MiObj)
        End If
        
        'Log de construcción de Items. Pablo (ToxicWaste) 10/09/07
        If ObjData(MiObj.ObjIndex).Log = 1 Then
            Call LogDesarrollo(.Name & " ha construído " & MiObj.Amount & " " & ObjData(MiObj.ObjIndex).Name)
        End If
        
        If .Invent.WeaponEqpObjIndex = ConstantesItems.MartilloHerrero Or .Invent.WeaponEqpObjIndex = ConstantesItems.MartilloHerreroNW Then
            Call SubirSkill(UserIndex, eSkill.Herreria, True)
            Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(ConstantesSonidos.MartilloHerrero, .Pos.X, .Pos.Y, .Char.CharIndex))
        ElseIf .Invent.WeaponEqpObjIndex = ConstantesItems.SerruchoCarpintero Or .Invent.WeaponEqpObjIndex = ConstantesItems.SerruchoCarpinteroNW Then
            Call SubirSkill(UserIndex, eSkill.Carpinteria, True)
            Call SendData(SendTarget.ToPCArea, UserIndex, PrepareMessagePlayWave(ConstantesSonidos.TrabajoCarpintero, .Pos.X, .Pos.Y, .Char.CharIndex))
        End If
        
        If Not criminal(UserIndex) Or .flags.Seguro = False Then
            .Reputacion.PlebeRep = .Reputacion.PlebeRep + ConstantesReputacion.Proleta
            If .Reputacion.PlebeRep > ConstantesBalance.MaxRep Then _
                .Reputacion.PlebeRep = ConstantesBalance.MaxRep
        End If
                
        ConstruirObjeto = True
    End With

  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function ConstruirObjeto de modCrafting.bas")
End Function

Public Function TieneMateriales(ByVal UserIndex As Integer, ByVal RecipeIndex As Integer, ByVal CantidadItems As Integer) As Boolean
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Verifica si tiene materiales suficientes para fabricar la receta indicada.
'***************************************************
On Error GoTo ErrHandler:
    Dim I As Integer
    
    If RecipeIndex < 1 Or RecipeIndex > UBound(CraftingRecipes) Then Exit Function
    If CantidadItems < 1 Then Exit Function
    
    With CraftingRecipes(RecipeIndex)
        For I = 1 To UBound(.CraftItem)
            If Not TieneObjetos(.CraftItem(I).ObjIndex, .CraftItem(I).Amount * CantidadItems, UserIndex) Then
                Exit Function
            End If
        Next I
    End With
    
    TieneMateriales = True
    
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function TieneMateriales de modCrafting.bas")
End Function

Public Sub QuitarMateriales(ByVal UserIndex As Integer, ByVal RecipeIndex As Integer, ByVal CantidadItems As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Remueve los materiales necesarios para el objeto a construir.
'***************************************************
On Error GoTo ErrHandler:
    Dim I As Integer
    
    If RecipeIndex < 1 Or RecipeIndex > UBound(CraftingRecipes) Then Exit Sub
    If CantidadItems < 1 Then Exit Sub
    
    With CraftingRecipes(RecipeIndex)
        For I = 1 To UBound(.CraftItem)
            Call QuitarObjetos(.CraftItem(I).ObjIndex, .CraftItem(I).Amount * CantidadItems, UserIndex)
        Next I
    End With

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub QuitarMateriales de modCrafting.bas")
End Sub

Public Sub InitCraftStation(ByVal UserIndex As Integer, ByVal Station As Byte)
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Inicializa el crafteo de forma unificada.
'***************************************************
On Error GoTo ErrHandler:

    Select Case Station
        Case eCraftingStation.Herreria
            Call SendBlacksmithStation(UserIndex)
        Case eCraftingStation.Carpinteria
            Call SendCarpenterStation(UserIndex)
    End Select
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub InitCraftStation de modCrafting.bas")
End Sub

Public Sub SendBlacksmithStation(ByVal UserIndex As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Envia todos los paquetes para herreria.
'***************************************************
On Error GoTo ErrHandler:

    Call WriteBlacksmithWeapons(UserIndex)
    Call WriteBlacksmithArmors(UserIndex)
    'Call WriteBlacksmithUpgrades(UserIndex)
    Call WriteShowBlacksmithForm(UserIndex)
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendBlacksmithStation de modCrafting.bas")
End Sub

Public Sub SendCarpenterStation(ByVal UserIndex As Integer)
'***************************************************
'Author: Anagrama
'Last Modification: 05/04/2017
'05/04/2017: Anagrama - Envia todos los paquetes para carpinteria.
'***************************************************
On Error GoTo ErrHandler:

    Call WriteCarpenterObjects(UserIndex)
    'Call WriteCarpenterUpgrades(UserIndex)
    Call WriteShowCarpenterForm(UserIndex)
    
    Exit Sub
    
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendCarpenterStation de modCrafting.bas")
End Sub


Public Sub CloseWorkerStore(ByVal UserIndex)
On Error GoTo ErrHandler:

    With UserList(UserIndex)
        Erase .CraftingStore.Items
        
        Call WriteConsoleMsg(UserIndex, "Cerraste tu tienda de construcción.", FontTypeNames.FONTTYPE_INFO)
        
        If .CraftingStore.CraftedObjectsQty > 0 Then
            Call WriteConsoleMsg(UserIndex, "Mientras estuvo abierta, construíste " & .CraftingStore.CraftedObjectsQty & " objetos y ganaste " & .CraftingStore.MoneyEarned & " monedas de oro.", FontTypeNames.FONTTYPE_INFO)
        End If
        
        .CraftingStore.ItemsQty = 0
        .CraftingStore.IsOpen = False
        .CraftingStore.LastCraftedObjectAt = DateSerial(1900, 1, 1)
        .CraftingStore.MoneyEarned = 0
        .CraftingStore.CraftedObjectsQty = 0
        
        .OverheadIcon = 0
        

        
        ' Send the change
        Call ChangeUserChar(UserIndex, .Char.body, .Char.head, .Char.heading, .Char.WeaponAnim, .Char.ShieldAnim, .Char.CascoAnim)
    End With
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CloseWorkerStore de modCrafting.bas")
End Sub

Public Sub CreateWorkerStoreTest(ByVal UserIndex As Integer)

    Dim Items() As tCraftingStoreItem
    
    ReDim Items(1 To 2) As tCraftingStoreItem
    
    With Items(1)
        .Recipe = 1
        .ConstructionPrice = 100
    End With
    
    With Items(2)
        .Recipe = 2
        .ConstructionPrice = 200
    End With
    
    Call CreateWorkerStore(UserIndex, Items)
        
End Sub

Public Sub CloseWorkerStoreTest(ByVal UserIndex As Integer)
    Call CloseWorkerStore(UserIndex)
End Sub

Public Sub CreateWorkerStore(ByVal UserIndex As Integer, ByRef CraftingList() As tCraftingStoreItem)

On Error GoTo ErrHandler:

    With UserList(UserIndex)
        
        If .clase <> eClass.Worker Then
            Call WriteConsoleMsg(UserIndex, "Solo los trabajadores pueden abrir tiendas de construcción.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        If .CraftingStore.IsOpen Then
            Call WriteConsoleMsg(UserIndex, "Tu tienda ya se encuentra abierta.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
       
        Dim I As Integer
        Dim Cancel As Boolean
        Dim ValidationErrorMessage As String
        ReDim .CraftingStore.Items(1 To UBound(CraftingList))
        
        ' Validate the recipes
        For I = 1 To UBound(CraftingList)
        
            Dim Recipe As Integer
            Recipe = CraftingList(I).Recipe
            
            If Recipe > UBound(CraftingRecipes) Or Recipe < 1 Then
                ValidationErrorMessage = "Recipe inválido."
                Exit For
            End If
                       
            If CraftingRecipes(Recipe).BlacksmithSkillNeeded > GetSkills(UserIndex, eSkill.Herreria) Then
                ValidationErrorMessage = "No tienes los suficientes puntos de herrería."
                Exit For
            End If
            
            If CraftingRecipes(Recipe).CarpenterSkillNeeded > GetSkills(UserIndex, eSkill.Carpinteria) Then
                ValidationErrorMessage = "No tienes los suficientes puntos de carpintería."
                Exit For
            End If
            
            .CraftingStore.Items(I).Recipe = Recipe
            .CraftingStore.Items(I).RecipeItem = CraftingRecipes(Recipe).ObjIndex
            .CraftingStore.Items(I).ConstructionPrice = CraftingList(I).ConstructionPrice
            .CraftingStore.Items(I).MaterialsPrice = CraftingList(I).MaterialsPrice
            .CraftingStore.ItemsQty = .CraftingStore.ItemsQty + 1
        Next I
        
        If ValidationErrorMessage <> vbNullString Then
            Call WriteConsoleMsg(UserIndex, ValidationErrorMessage, FontTypeNames.FONTTYPE_INFO)
            ' Close and reset the crafting store because it's invalid at this point
            Call CloseWorkerStore(UserIndex)
            Exit Sub
        End If
                
        ' The store is now open!
        .CraftingStore.IsOpen = True
        .CraftingStore.CraftedObjectsQty = 0
        .CraftingStore.MoneyEarned = 0
    
        Call WriteConsoleMsg(UserIndex, "Tu tienda de construcción se encuentra abierta.", FontTypeNames.FONTTYPE_INFO)
        
        ' Write things related to the character icon
        .OverheadIcon = Constantes.CraftingStoreOverheadIcon
        
        ' Send the change
        Call ChangeUserChar(UserIndex, .Char.body, .Char.head, .Char.heading, .Char.WeaponAnim, .Char.ShieldAnim, .Char.CascoAnim)
        
        Call WriteWorkerStore_Open(UserIndex)
        
    End With
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CreateWorkerStore de modCrafting.bas")
End Sub

Public Sub CraftItemOnDemand(ByVal UserIndex As Integer, ByVal WorkerIndex As Integer, ByVal StoreRecipeIndex As Integer)
On Error GoTo ErrHandler:
    
    Dim SelectedRecipe As Integer
    Dim CraftingStoreItem As tCraftingStoreItem
    ' StoreRecipeIndex is the index of the element in WorkerIndex store, not the RecipeNumber
    
    WorkerIndex = UserList(UserIndex).flags.TargetUser
    
    If WorkerIndex <= 0 Then
        Exit Sub
    End If
    
    If WorkerIndex = UserIndex Then
        Call WriteConsoleMsg(UserIndex, "No pudes utilizar tu propia tienda.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    
    If FreeInventorySlots(UserIndex) = 0 Then
        Call WriteConsoleMsg(UserIndex, "No tienes suficiente espacio en el inventario.", FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
            
    ' Check if workerindex is online
    With UserList(WorkerIndex)
    
        If .clase <> Worker Then Exit Sub
    
        If Not .CraftingStore.IsOpen Then
            Call WriteConsoleMsg(UserIndex, "El usuario no tiene una tienda abierta.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        If .CraftingStore.ItemsQty = 0 Then
            Call WriteConsoleMsg(UserIndex, "Esta tienda no tiene objetos disponibles para construir.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        If StoreRecipeIndex < 1 Or StoreRecipeIndex > .CraftingStore.ItemsQty Then
            Call WriteConsoleMsg(UserIndex, "El objeto seleccionado para construir es inválido.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        CraftingStoreItem = .CraftingStore.Items(StoreRecipeIndex)
        
        ' Check if the worker has the required skills to craft this recipe.
        If CraftingRecipes(CraftingStoreItem.Recipe).BlacksmithSkillNeeded > GetSkills(WorkerIndex, eSkill.Herreria) Or _
            CraftingRecipes(CraftingStoreItem.Recipe).CarpenterSkillNeeded > GetSkills(WorkerIndex, eSkill.Carpinteria) Then
            
            Call WriteConsoleMsg(UserIndex, "El trabajador no tiene los skills suficientes para construir este objeto.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If

        Dim I As Integer
        Dim CraftObj As tCraftingItem
        Dim CraftObjInvIndex() As Byte
        Dim FullConstructionPrice As Long
        
        ReDim CraftObjInvIndex(1 To UBound(CraftingRecipes(CraftingStoreItem.Recipe).CraftItem))
        
        
        FullConstructionPrice = CraftingStoreItem.ConstructionPrice + CraftingStoreItem.MaterialsPrice
        
        ' Validate if the user has the required gold
        If UserList(UserIndex).Stats.GLD < FullConstructionPrice Then
            Call WriteConsoleMsg(UserIndex, "No tienes oro suficiente para pagar la contrucción de este objeto.", FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        
        ' Validate if it has all the objects required by the recipe
        Dim UserIndexMaterials As Integer
        UserIndexMaterials = IIf(.CraftingStore.StoreType = CustomerMaterials, UserIndex, WorkerIndex)
        
        For I = 1 To UBound(CraftingRecipes(CraftingStoreItem.Recipe).CraftItem)
        
            CraftObj = CraftingRecipes(CraftingStoreItem.Recipe).CraftItem(I)
            
            If Not TieneObjetos(CraftObj.ObjIndex, CraftObj.Amount, UserIndexMaterials) Then
                Call WriteConsoleMsg(UserIndex, "No hay materiales suficientes para la construcción de este objeto.", FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        Next I
        
        ' Remove the objects from the inventory
        For I = 1 To UBound(CraftingRecipes(CraftingStoreItem.Recipe).CraftItem)
            CraftObj = CraftingRecipes(CraftingStoreItem.Recipe).CraftItem(I)
            
            Call QuitarObjetos(CraftObj.ObjIndex, CraftObj.Amount, UserIndexMaterials)
        Next I
        
        ' Create the item and give it to the player
        Dim CraftedObj As Obj
        CraftedObj.ObjIndex = CraftingStoreItem.RecipeItem
        CraftedObj.Amount = 1
                    
        ' Substract the money required and give it to the worker
        UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - FullConstructionPrice
        Call WriteUpdateGold(UserIndex)
        
        UserList(WorkerIndex).Stats.GLD = UserList(WorkerIndex).Stats.GLD + FullConstructionPrice
        Call WriteUpdateGold(WorkerIndex)
        
        ' Increment historic values for this store instance
        UserList(WorkerIndex).CraftingStore.MoneyEarned = UserList(WorkerIndex).CraftingStore.MoneyEarned + FullConstructionPrice
        UserList(WorkerIndex).CraftingStore.CraftedObjectsQty = UserList(WorkerIndex).CraftingStore.CraftedObjectsQty + 1
        UserList(WorkerIndex).CraftingStore.LastCraftedObjectAt = GetTickCount()
        
        Call MeterItemEnInventario(UserIndex, CraftedObj)
        
        Call WriteErrorMsg(UserIndex, "Compraste un/a " & ObjData(CraftedObj.ObjIndex).Name & " en la tienda de construcción de " & UserList(WorkerIndex).Name)

        Call WriteWorkerStore_ItemCraftedNotification(WorkerIndex, UserList(UserIndex).Name, CraftedObj.ObjIndex, CraftedObj.Amount, FullConstructionPrice)
    
    End With
    
    Exit Sub
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CraftItemOnDemand de modCrafting.bas")
End Sub

Public Function GetCraftableArmors(ByVal UserIndex As Integer, ByRef Armors As tCraftStation) As Boolean
    Dim ObjsFound As Integer
    
End Function

Public Function GetCraftableWeapons(ByVal UserIndex As Integer, ByRef Weapons As tCraftStation) As Integer
    Dim ObjsFound As Integer
End Function

Public Function GetCraftableCarpenterItems(ByVal UserIndex As Integer, ByRef CarpenterItems As tCraftStation) As Boolean
    Dim ObjsFound As Integer
End Function

Public Function RecalculateCraftableElements(ByVal UserIndex As Integer)
On Error GoTo ErrHandler:

    Dim ObjsFound As Integer
    Dim RecipeIndex As Integer
    Dim CarpentrySkills As Byte
    Dim BlacksmithSkills As Byte
    Dim I As Integer
            
    CarpentrySkills = GetSkills(UserIndex, eSkill.Carpinteria)
    BlacksmithSkills = GetSkills(UserIndex, eSkill.Herreria)

    ' Carpenter Items
    ObjsFound = 0
    ReDim UserList(UserIndex).CraftableElements.CarpentryItems(1 To UBound(ObjCarpintero))
    
    For I = 1 To UBound(ObjCarpintero)
        RecipeIndex = ObjCarpintero(I).RecipeIndex
    
        With CraftingRecipes(RecipeIndex)
            
            If .BlacksmithSkillNeeded <= BlacksmithSkills And .CarpenterSkillNeeded <= CarpentrySkills Then
                ObjsFound = ObjsFound + 1
            
                UserList(UserIndex).CraftableElements.CarpentryItems(ObjsFound) = RecipeIndex
            
            End If
        End With
    Next I
    
    If ObjsFound > 0 Then
        ReDim Preserve UserList(UserIndex).CraftableElements.CarpentryItems(1 To ObjsFound)
    End If
    
    UserList(UserIndex).CraftableElements.CarpentryItemsQty = ObjsFound
    
    
    ' Blacksmith Weapons
    ObjsFound = 0
    ReDim UserList(UserIndex).CraftableElements.BlacksmithWeapons(1 To UBound(ArmasHerrero))
    
    For I = 1 To UBound(ArmasHerrero)
        RecipeIndex = ArmasHerrero(I).RecipeIndex
    
        With CraftingRecipes(RecipeIndex)
            
            If .BlacksmithSkillNeeded <= BlacksmithSkills And .CarpenterSkillNeeded <= CarpentrySkills Then
                ObjsFound = ObjsFound + 1
                UserList(UserIndex).CraftableElements.BlacksmithWeapons(ObjsFound) = RecipeIndex
            End If
        End With
    Next I
    
    If ObjsFound > 0 Then
        ReDim Preserve UserList(UserIndex).CraftableElements.BlacksmithWeapons(1 To ObjsFound)
    End If
    UserList(UserIndex).CraftableElements.BlacksmithWeaponsQty = ObjsFound
    
    
    
    ' Blacksmith Armors
    ObjsFound = 0
    ReDim UserList(UserIndex).CraftableElements.BlacksmithArmors(1 To UBound(ArmadurasHerrero))
    For I = 1 To UBound(ArmadurasHerrero)
        RecipeIndex = ArmadurasHerrero(I).RecipeIndex
    
        With CraftingRecipes(RecipeIndex)
            
            If .BlacksmithSkillNeeded <= BlacksmithSkills And .CarpenterSkillNeeded <= CarpentrySkills Then
                ObjsFound = ObjsFound + 1
                UserList(UserIndex).CraftableElements.BlacksmithArmors(ObjsFound) = RecipeIndex
            End If
        
        End With
    
    Next I
    
    If ObjsFound > 0 Then
        ReDim Preserve UserList(UserIndex).CraftableElements.BlacksmithArmors(1 To ObjsFound)
    End If
    UserList(UserIndex).CraftableElements.BlacksmithArmorsQty = ObjsFound

    Exit Function
    
ErrHandler:
    Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub RecalculateCraftableElements de modCrafting.bas")
End Function


