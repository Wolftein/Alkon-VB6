Attribute VB_Name = "modAccount"
' Programado por maTih.-
 
Option Explicit
 
'Máximos pjs por cuenta.
Public Const ACCPJS          As Byte = 8
 
Public Type Acc_Chars
       Body                  As Integer
       Head                  As Integer
       Arma                  As Integer
       Escudo                As Integer
       Casco                 As Integer
End Type
 
Public Type tAccChars
       Char_Name             As String
       Char_Map_Name         As String
       Char_Nivel            As Byte
       Char_Muerto           As Boolean
       Char_Character        As Acc_Chars
       bSailing              As Boolean
End Type
 
Public Type tAccData
       Acc_Char_Selected     As Byte
       Acc_Name              As String
       Acc_Password          As String
       Acc_New_Password      As String
       Acc_Email             As String
       Acc_Pregunta          As String
       Acc_Recovering        As Boolean
       Acc_Respuesta         As String
       Acc_Char(1 To ACCPJS) As tAccChars
       Acc_Token             As String
       Acc_Waiting_Response  As Boolean
       Acc_Waiting_CharName  As String
       nCharCount            As Integer
End Type
 
Public Acc_Data              As tAccData
Public EMPTY_CHAR_DATA As tAccChars

Private Sub AccountCleanGUISlot(ByVal nCharSlot As Byte)
'******************************************
'Author: D'Artagnan
'Date: 19/07/2014
'Clean character picture and info.
'******************************************
On Error GoTo ErrHandler
  
    With frmAccount
        .picPj(nCharSlot - 1).Cls
        .lblInfoChar(nCharSlot - 1).Caption = vbNullString
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccountCleanGUISlot de modAccount.bas")
End Sub

Public Function AccountGetToken() As String
'******************************************
'Author: D'Artagnan
'Date: 19/07/2014
'Return the current account token, if any.
'Otherwise, a null string is retrieved.
'******************************************
On Error GoTo ErrHandler
  
    If LenB(Acc_Data.Acc_Token) > 0 Then
        AccountGetToken = Acc_Data.Acc_Token
    Else
        ' Null character means there's no token available.
        AccountGetToken = Chr(0)
    End If
  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function AccountGetToken de modAccount.bas")
End Function

Public Sub AccountRemoveCharacter(ByVal nCharSlot As Byte)
'******************************************
'Author: D'Artagnan
'Date: 19/07/2014
'Remove the character at the specified slot.
'Reorder remaining characters to fill the free slot.
'Allways check last slot data and flush char name(Luke)
'23/06/2018: IglorioN - Clear slot while moving backwards after removing char
'******************************************
On Error GoTo ErrHandler
  
    Dim I As Integer
    Dim tempCharacter As tAccChars
    Dim emptyCharacter As tAccChars
    
    Call AccountCleanGUISlot(nCharSlot)
    
    ' Reorder array if necessary.
    If nCharSlot < Acc_Data.nCharCount Then
        For I = nCharSlot + 1 To Acc_Data.nCharCount
            ' Get character data at the current slot.
            tempCharacter = Acc_Data.Acc_Char(I)
            
            If tempCharacter.Char_Name <> vbNullString Then
                ' Store it in the previous slot.
                Acc_Data.Acc_Char(I - 1) = tempCharacter
                ' Clear the slot that is moving
                Acc_Data.Acc_Char(I) = emptyCharacter
                Call AccountCleanGUISlot(I)
            End If
        Next I
    Else
        Acc_Data.Acc_Char(nCharSlot) = emptyCharacter
    End If
    
    ' Cleaning last slot char data if it still has
    If Acc_Data.Acc_Char(8).Char_Name <> vbNullString Then
        Acc_Data.Acc_Char(8).Char_Name = vbNullString
    End If
    
    Acc_Data.nCharCount = Acc_Data.nCharCount - 1
    
    ' Deselect current slot.
    If Acc_Data.Acc_Char_Selected = nCharSlot Then
        Acc_Data.Acc_Char_Selected = 0
        'frmAccount.cmdLog.Enabled = False
    End If
    
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccountRemoveCharacter de modAccount.bas")
End Sub

Public Sub AccountReset()
'******************************************
'Author: D'Artagnan
'Date: 19/07/2014
'Reset account data.
'******************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim emptyData As tAccData
    Dim sToken As String
    
    sToken = Acc_Data.Acc_Token
    Acc_Data = emptyData
    Acc_Data.Acc_Token = sToken
    
    For I = 1 To ACCPJS
        Call AccountCleanGUISlot(I)
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub AccountReset de modAccount.bas")
End Sub

Public Sub Agregar_Personaje(ByVal char_Slot As Byte, ByRef acc_Type As tAccChars)
 
'
' @ Agrega un personaje a la cuenta.
On Error GoTo ErrHandler
  
 
With Acc_Data
     .Acc_Char(char_Slot) = acc_Type
     
     
     
     If (.Acc_Waiting_Response = True) Then
        If (.Acc_Waiting_CharName = .Acc_Char(char_Slot).Char_Name) Then
            Unload frmCrearPersonaje
            'frmAccount.SetFocus
            .Acc_Waiting_CharName = vbNullString
            .Acc_Waiting_Response = False
        End If
    End If
    
    If Acc_Data.Acc_Char_Selected = char_Slot Then
        Call frmAccount.DrawPictureBorder(char_Slot - 1, False)
    End If
End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Agregar_Personaje de modAccount.bas")
End Sub

Public Sub Prepare_And_Connect(ByVal state_Login As E_MODO, Optional ByRef sIPAddress As String = vbNullString, _
                               Optional ByVal nPort As Integer = 0)
On Error GoTo ErrHandler
  
 
    '
    ' @ Prepara y conecta el socket.
     
    EstadoLogin = state_Login
    
    Call frmConnect.CheckServers
    
    frmMain.Socket1.HostName = IIf(LenB(sIPAddress) > 0, sIPAddress, CurServerIp)
    frmMain.Socket1.RemotePort = IIf(nPort > 0, nPort, CurServerPort)
    frmMain.Socket1.Connect
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Prepare_And_Connect de modAccount.bas")
End Sub
 
Public Sub Set_Acc_Data_To_Create()
 
'
' @ Setea los datos de la cuenta a crearse.
On Error GoTo ErrHandler
  
 
With Acc_Data
 
    .Acc_Name = frmAccountCreate.txtName.text
    .Acc_Password = frmAccountCreate.txtPassword.text
#If SeguridadAlkon Then
    .Acc_Password = MD5.GetMD5String(.Acc_Password)
    Call MD5.MD5Reset
#End If
    .Acc_Email = frmAccountCreate.txtEmail.text
    .Acc_Pregunta = "0000000000"
    .Acc_Respuesta = frmAccountCreate.txtSecurityCode.text
End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Set_Acc_Data_To_Create de modAccount.bas")
End Sub
 
Public Sub Set_Acc_Data_To_Login()
 
'
' @ Setea los datos de la cuenta para conectarse.
On Error GoTo ErrHandler
  
    
With Acc_Data
     .Acc_Name = frmConnect.txtNombre.text
     .Acc_Password = frmConnect.txtPasswd.text
#If SeguridadAlkon Then
    .Acc_Password = MD5.GetMD5String(.Acc_Password)
    Call MD5.MD5Reset
#End If
End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Set_Acc_Data_To_Login de modAccount.bas")
End Sub
 
Public Sub Set_Acc_Data_To_Recover()
'
' @ Setea los datos de la cuenta para recuperar.
On Error GoTo ErrHandler
  
With Acc_Data
    .Acc_Name = frmAccountRecover.txtName.text
    .Acc_Token = frmAccountRecover.txtToken.text
End With
 
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Set_Acc_Data_To_Recover de modAccount.bas")
End Sub

Public Sub Set_Acc_Data_To_Delete()
'
' @ Set account token to validate char deletion on the server
On Error GoTo ErrHandler
  
With Acc_Data
    .Acc_Respuesta = frmDeleteCharValidation.txtToken.text
End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Set_Acc_Data_To_Delete de modAccount.bas")
End Sub
 
Public Sub Draw_All_Chars()
 
'
' @ Dibuja todos los personajes
On Error GoTo ErrHandler
  
    Dim gridX As Integer
    Dim gridY As Integer
    
    Dim OffsetX As Integer
    Dim OffsetY As Integer
    
    
    Dim Source As RECT
    Dim dest As RECT
    
    dest.Left = 0
    dest.Top = 0
    dest.Bottom = 100
    dest.Right = 100

    Dim I   As Long
    MainDDEX.MasterLight 120, 120, 120
    MainDDEX.ResetLights
    MainDDEX.RemoveScreenEffect -1
    MainDDEX.LimpiarPantalla
    
    For I = 1 To UBound(Acc_Data.Acc_Char())
        With Acc_Data.Acc_Char(I)
             If .Char_Name <> vbNullString Then
                Call Draw_Char_Slot(CByte(I))
             End If
        End With
    Next I

    Dim ld As DDEXLIGHTDRAW
    ld.r = Mod_TileEngine.GetAccountDrawRect(Acc_Data.Acc_Char_Selected)
    ld.image = 35554
    ld.type = 0
    
    ld.color.a = 255
    ld.color.r = 210
    ld.color.g = 210
    ld.color.b = 210
    
    MainDDEX.AddLight ld
    MainDDEX.DibujarScreen
    MainDDEX.MostrarPantalla

    For I = 1 To UBound(Acc_Data.Acc_Char())
        With Acc_Data.Acc_Char(I)
             If .Char_Name <> vbNullString Then
                MainDDEX.MostrarPantallaEx Mod_TileEngine.GetAccountDrawRect(I), dest, frmAccount.picPj(I - 1).hwnd
             End If
        End With
    Next I

  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Draw_All_Chars de modAccount.bas")
End Sub
 
Private Sub Draw_Char_Slot(ByVal char_Slot As Byte)
 
'
' @ Dibuja un personaje.
On Error GoTo ErrHandler
    Dim xOffset As Integer
    Dim yOffset As Integer
    
    xOffset = 12
    yOffset = 15
        
    With Acc_Data.Acc_Char(char_Slot)
        Dim s_Rect     As RECT
        Dim t_Grh      As Grh
        Dim t_Position As Integer
                
        'Setea el tamaño.
        With s_Rect
             .Left = 0
             .Top = 0
             .Bottom = frmAccount.picPj(char_Slot - 1).ScaleHeight
             .Right = frmAccount.picPj(char_Slot - 1).ScaleWidth
        End With
        
        frmAccount.lblInfoChar(char_Slot - 1).Caption = .Char_Name & vbNewLine
        
        'Char muerto?
        If (.Char_Muerto = True) Then
            t_Grh = BodyData(8).Walk(3)
            
            xOffset = xOffset - 2
            DrawGrh t_Grh, 18 + xOffset, 22 + yOffset, char_Slot
           
            'prepara el offset de la cabeza.
            t_Position = BodyData(8).HeadOffset.y + GrhData(t_Grh.grhIndex).pixelWidth + yOffset
           
            t_Grh = HeadData(CASPER_HEAD).Head(3)
           
            'Draw head.
            DrawGrh t_Grh, 24 + xOffset, (t_Position - 25), char_Slot
           
        Else
            Dim bSailing As Boolean
            Dim nHeadOffset As Integer
            
            bSailing = .bSailing
            
            'Está vivo, dibuja.
            With .Char_Character
                'Cuerpo
                If (.Body <> 0) And (.Body <= UBound(BodyData())) Then
                    'Prepara el grh del body.
                    t_Grh = BodyData(.Body).Walk(3)
                    t_Position = BodyData(.Body).HeadOffset.y + GrhData(t_Grh.grhIndex).pixelWidth + yOffset
                    nHeadOffset = BodyData(.Body).HeadOffset.y
                    
                    DrawGrh t_Grh, IIf(bSailing, 8, 19 + xOffset), IIf(bSailing, 0, 15 + yOffset), char_Slot
                End If
                 
                ' Just body if sailing.
                If Not bSailing Then
                    'Cabeza
                    If (.Head <> 0) And (.Head <= UBound(HeadData())) Then
                        'Prepara la cabeza.
                        t_Grh = HeadData(.Head).Head(3)
                        DrawGrh t_Grh, 23 + xOffset, t_Position - 15, char_Slot
                    End If
                  
                    'Arma.
                    If (.Arma <> 2) Then
                        t_Grh = WeaponAnimData(.Arma).WeaponWalk(3)
                        
                        DrawGrh t_Grh, 19 + xOffset, yOffset + 15, char_Slot
                    End If
                
                    'Casco
                    If (.Casco <> 2) Then
                        t_Grh = CascoAnimData(.Casco).Head(3)
                        
                        DrawGrh t_Grh, 23 + xOffset, 41 - GrhData(t_Grh.grhIndex).pixelHeight + nHeadOffset, char_Slot
                    End If
                    
                    'Escudo
                    If (.Escudo <> 2) Then
                        t_Grh = ShieldAnimData(.Escudo).ShieldWalk(3)
                        DrawGrh t_Grh, 19 + xOffset, 30, char_Slot
                    End If
                End If
            End With
        End If
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Draw_Char_Slot de modAccount.bas")
End Sub
 
 
Sub DrawGrh(Grh As Grh, ByVal x As Byte, ByVal y As Byte, ByVal char_Slot As Byte)
 
On Error GoTo ErrHandler
  
Dim N_Rect As RECT, AUX_Rect As RECT
Dim iGrhIndex As Integer
 
    If Grh.grhIndex <= 0 Then Exit Sub
   
    iGrhIndex = GrhData(Grh.grhIndex).Frames(Grh.FrameCounter)
       
    With N_Rect
        .Left = GrhData(iGrhIndex).sX
        .Top = GrhData(iGrhIndex).sY
        .Right = .Left + GrhData(iGrhIndex).pixelWidth
        .Bottom = .Top + GrhData(iGrhIndex).pixelHeight
    End With
   
    With AUX_Rect
        .Left = 0
        .Top = 0
        .Right = 84
        .Bottom = 84
    End With
   
    Call Mod_TileEngine.Draw_Account_Grh(char_Slot, x, y, GrhData(iGrhIndex).fileNum, N_Rect, AUX_Rect)
   
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub DrawGrh de modAccount.bas")
End Sub

