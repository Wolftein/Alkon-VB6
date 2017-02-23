VERSION 5.00
Begin VB.Form frmGuildLeader 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Administración del Clan"
   ClientHeight    =   7410
   ClientLeft      =   0
   ClientTop       =   -75
   ClientWidth     =   5955
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   494
   ScaleMode       =   0  'User
   ScaleWidth      =   313.421
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtFiltrarMiembros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   3080
      TabIndex        =   6
      Top             =   2340
      Width           =   2570
   End
   Begin VB.TextBox txtFiltrarClanes 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   260
      TabIndex        =   5
      Top             =   2340
      Width           =   2570
   End
   Begin VB.TextBox txtguildnews 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   690
      Left            =   215
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   3435
      Width           =   5465
   End
   Begin VB.ListBox solicitudes 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1395
      ItemData        =   "frmGuildLeader.frx":0000
      Left            =   245
      List            =   "frmGuildLeader.frx":0002
      TabIndex        =   2
      Top             =   4890
      Width           =   2600
   End
   Begin VB.ListBox members 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1395
      ItemData        =   "frmGuildLeader.frx":0004
      Left            =   3080
      List            =   "frmGuildLeader.frx":0006
      TabIndex        =   1
      Top             =   600
      Width           =   2585
   End
   Begin VB.ListBox guildslist 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1395
      ItemData        =   "frmGuildLeader.frx":0008
      Left            =   260
      List            =   "frmGuildLeader.frx":000A
      TabIndex        =   0
      Top             =   600
      Width           =   2585
   End
   Begin VB.Image imgCerrar 
      Height          =   195
      Left            =   5615
      Tag             =   "1"
      Top             =   165
      Width           =   185
   End
   Begin VB.Image imgPropuestasAlianzas 
      Height          =   375
      Left            =   3020
      Tag             =   "1"
      Top             =   6270
      Width           =   2705
   End
   Begin VB.Image imgPropuestasPaz 
      Height          =   375
      Left            =   3020
      Tag             =   "1"
      Top             =   5820
      Width           =   2705
   End
   Begin VB.Image imgEditarURL 
      Height          =   375
      Left            =   3020
      Tag             =   "1"
      Top             =   5370
      Width           =   2705
   End
   Begin VB.Image imgEditarCodex 
      Height          =   375
      Left            =   3020
      Tag             =   "1"
      Top             =   4920
      Width           =   2705
   End
   Begin VB.Image imgActualizar 
      Height          =   375
      Left            =   3020
      Tag             =   "1"
      Top             =   4245
      Width           =   2705
   End
   Begin VB.Image imgDetallesSolicitudes 
      Height          =   375
      Left            =   215
      Tag             =   "1"
      Top             =   6720
      Width           =   2705
   End
   Begin VB.Image imgDetallesMiembros 
      Height          =   375
      Left            =   3050
      Tag             =   "1"
      Top             =   2700
      Width           =   2705
   End
   Begin VB.Image imgDetallesClan 
      Height          =   375
      Left            =   200
      Tag             =   "1"
      Top             =   2700
      Width           =   2705
   End
   Begin VB.Image imgElecciones 
      Height          =   375
      Left            =   3020
      Tag             =   "1"
      Top             =   6720
      Width           =   2705
   End
   Begin VB.Label Miembros 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1865
      TabIndex        =   3
      Top             =   6420
      Width           =   245
   End
End
Attribute VB_Name = "frmGuildLeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.11.6
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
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
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Option Explicit

Private Const MAX_NEWS_LENGTH As Integer = 512
Private clsFormulario As clsFormMovementManager

Private cBotonElecciones As clsGraphicalButton
Private cBotonActualizar As clsGraphicalButton
Private cBotonDetallesClan As clsGraphicalButton
Private cBotonDetallesMiembros As clsGraphicalButton
Private cBotonDetallesSolicitudes As clsGraphicalButton
Private cBotonEditarCodex As clsGraphicalButton
Private cBotonEditarURL As clsGraphicalButton
Private cBotonPropuestasPaz As clsGraphicalButton
Private cBotonPropuestasAlianzas As clsGraphicalButton
Private cBotonCerrar As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private Sub Form_Load()
    ' Handles Form movement (drag and drop).
On Error GoTo ErrHandler
  
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaClanAdmin.jpg")
    
    Call LoadButtons
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmGuildLeader.frm")
End Sub

Private Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    Set cBotonElecciones = New clsGraphicalButton
    Set cBotonActualizar = New clsGraphicalButton
    Set cBotonDetallesClan = New clsGraphicalButton
    Set cBotonDetallesMiembros = New clsGraphicalButton
    Set cBotonDetallesSolicitudes = New clsGraphicalButton
    Set cBotonEditarCodex = New clsGraphicalButton
    Set cBotonEditarURL = New clsGraphicalButton
    Set cBotonPropuestasPaz = New clsGraphicalButton
    Set cBotonPropuestasAlianzas = New clsGraphicalButton
    Set cBotonCerrar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton
    
    
    Call cBotonElecciones.Initialize(imgElecciones, GrhPath & "BotonClanElecciones.jpg", _
                                    GrhPath & "BotonClanEleccionesRollover.jpg", _
                                    GrhPath & "BotonClanEleccionesClick.jpg", Me)

    Call cBotonActualizar.Initialize(imgActualizar, GrhPath & "BotonClanActualizar.jpg", _
                                    GrhPath & "BotonClanActualizarRollover.jpg", _
                                    GrhPath & "BotonClanActualizarClick.jpg", Me)

    Call cBotonDetallesClan.Initialize(imgDetallesClan, GrhPath & "BotonClanDetalles.jpg", _
                                    GrhPath & "BotonClanDetallesRollover.jpg", _
                                    GrhPath & "BotonClanDetallesClick.jpg", Me)

    Call cBotonDetallesMiembros.Initialize(imgDetallesMiembros, GrhPath & "BotonClanDetalles.jpg", _
                                    GrhPath & "BotonClanDetallesRollover.jpg", _
                                    GrhPath & "BotonClanDetallesClick.jpg", Me)
                                    
    Call cBotonDetallesSolicitudes.Initialize(imgDetallesSolicitudes, GrhPath & "BotonClanDetalles.jpg", _
                                    GrhPath & "BotonClanDetallesRollover.jpg", _
                                    GrhPath & "BotonClanDetallesClick.jpg", Me)

    Call cBotonEditarCodex.Initialize(imgEditarCodex, GrhPath & "BotonClanEditarCodex.jpg", _
                                    GrhPath & "BotonClanEditarCodexRollover.jpg", _
                                    GrhPath & "BotonClanEditarCodexClick.jpg", Me)

    Call cBotonEditarURL.Initialize(imgEditarURL, GrhPath & "BotonClanEditarUrl.jpg", _
                                    GrhPath & "BotonClanEditarUrlRollover.jpg", _
                                    GrhPath & "BotonClanEditarUrlClick.jpg", Me)

    Call cBotonPropuestasPaz.Initialize(imgPropuestasPaz, GrhPath & "BotonClanPaz.jpg", _
                                    GrhPath & "BotonClanPazRollover.jpg", _
                                    GrhPath & "BotonClanPazClick.jpg", Me)

    Call cBotonPropuestasAlianzas.Initialize(imgPropuestasAlianzas, GrhPath & "BotonClanAlianza.jpg", _
                                    GrhPath & "BotonClanAlianzaRollover.jpg", _
                                    GrhPath & "BotonClanAlianzaClick.jpg", Me)

    Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "BotonCerrarForm.jpg", _
                                    GrhPath & "BotonCerrarFormRollover.jpg", _
                                    GrhPath & "BotonCerrarForm.jpg", Me)


  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmGuildLeader.frm")
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub guildslist_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub imgActualizar_Click()
On Error GoTo ErrHandler
  
    Dim k As String

    k = Replace(txtguildnews, vbCrLf, "º")
    
    Call WriteGuildUpdateNews(k)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgActualizar_Click de frmGuildLeader.frm")
End Sub

Private Sub imgCerrar_Click()
    CerrarVentana
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub CerrarVentana()
On Error GoTo ErrHandler
  
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub CerrarVentana de frmGuildLeader.frm")
End Sub

Private Sub imgDetallesClan_Click()
On Error GoTo ErrHandler
  
    frmGuildBrief.EsLeader = True
    Call WriteGuildRequestDetails(guildslist.List(guildslist.ListIndex))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgDetallesClan_Click de frmGuildLeader.frm")
End Sub

Private Sub imgDetallesMiembros_Click()
On Error GoTo ErrHandler
  
    If members.ListIndex = -1 Then Exit Sub
    
    frmCharInfo.frmType = CharInfoFrmType.frmMembers
    Call WriteGuildMemberInfo(members.List(members.ListIndex))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgDetallesMiembros_Click de frmGuildLeader.frm")
End Sub

Private Sub imgDetallesSolicitudes_Click()
On Error GoTo ErrHandler
  
    If solicitudes.ListIndex = -1 Then Exit Sub
    
    frmCharInfo.frmType = CharInfoFrmType.frmMembershipRequests
    Call WriteGuildMemberInfo(solicitudes.List(solicitudes.ListIndex))
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgDetallesSolicitudes_Click de frmGuildLeader.frm")
End Sub

Private Sub imgEditarCodex_Click()
    Call frmGuildDetails.Show(vbModal, frmGuildLeader)
End Sub

Private Sub imgEditarURL_Click()
    Call frmGuildURL.Show(vbModeless, frmGuildLeader)
End Sub

Private Sub imgElecciones_Click()
    
On Error GoTo ErrHandler
  
    If MsgBox("Al abrir las elecciones los miembros del clan podrán votar un nuevo lider." & vbCrLf & _
        "Desea abrirlas de todas formas?", vbYesNo + vbInformation, "Abrir elecciones") = vbNo Then Exit Sub
    Call WriteGuildOpenElections
    Unload Me
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgElecciones_Click de frmGuildLeader.frm")
End Sub

Private Sub imgPropuestasAlianzas_Click()
    Call WriteGuildAlliancePropList
End Sub

Private Sub imgPropuestasPaz_Click()
    Call WriteGuildPeacePropList
End Sub

Private Sub members_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub solicitudes_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub txtguildnews_Change()
On Error GoTo ErrHandler
  
    If Len(txtguildnews.text) > MAX_NEWS_LENGTH Then _
        txtguildnews.text = Left$(txtguildnews.text, MAX_NEWS_LENGTH)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtguildnews_Change de frmGuildLeader.frm")
End Sub

Private Sub txtguildnews_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub txtFiltrarClanes_Change()
    Call FiltrarListaClanes(txtFiltrarClanes.text)
End Sub

Private Sub txtFiltrarClanes_GotFocus()
On Error GoTo ErrHandler
  
    With txtFiltrarClanes
        .SelStart = 0
        .SelLength = Len(.text)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtFiltrarClanes_GotFocus de frmGuildLeader.frm")
End Sub

Private Sub FiltrarListaClanes(ByRef sCompare As String)
On Error GoTo ErrHandler
  

    Dim lIndex As Long
    
    With guildslist
        'Limpio la lista
        .Clear
        
        .Visible = False
        
        ' Recorro los arrays
        For lIndex = 0 To UBound(GuildNames)
            ' Si coincide con los patrones
            If InStr(1, UCase$(GuildNames(lIndex)), UCase$(sCompare)) Then
                ' Lo agrego a la lista
                .AddItem GuildNames(lIndex)
            End If
        Next lIndex
        
        .Visible = True
    End With

  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FiltrarListaClanes de frmGuildLeader.frm")
End Sub

Private Sub txtFiltrarMiembros_Change()
    Call FiltrarListaMiembros(txtFiltrarMiembros.text)
End Sub

Private Sub txtFiltrarMiembros_GotFocus()
On Error GoTo ErrHandler
  
    With txtFiltrarMiembros
        .SelStart = 0
        .SelLength = Len(.text)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub txtFiltrarMiembros_GotFocus de frmGuildLeader.frm")
End Sub

Private Sub FiltrarListaMiembros(ByRef sCompare As String)
On Error GoTo ErrHandler
  

    Dim lIndex As Long
    
    With members
        'Limpio la lista
        .Clear
        
        .Visible = False
        
        ' Recorro los arrays
        For lIndex = 0 To UBound(GuildMembers)
            ' Si coincide con los patrones
            If InStr(1, UCase$(GuildMembers(lIndex)), UCase$(sCompare)) Then
                ' Lo agrego a la lista
                .AddItem GuildMembers(lIndex)
            End If
        Next lIndex
        
        .Visible = True
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub FiltrarListaMiembros de frmGuildLeader.frm")
End Sub


