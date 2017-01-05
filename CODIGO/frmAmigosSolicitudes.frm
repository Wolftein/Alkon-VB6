VERSION 5.00
Begin VB.Form frmAmigosSolicitudes 
   BorderStyle     =   0  'None
   Caption         =   "Amigos"
   ClientHeight    =   5280
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4830
   LinkTopic       =   "Form1"
   ScaleHeight     =   5280
   ScaleWidth      =   4830
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstSolicitudesRecibidas 
      Appearance      =   0  'Flat
      BackColor       =   &H80000001&
      ForeColor       =   &H00FFFFFF&
      Height          =   2955
      Left            =   340
      TabIndex        =   1
      Top             =   1120
      Width           =   1935
   End
   Begin VB.ListBox lstSolicitudesEnviadas 
      Appearance      =   0  'Flat
      BackColor       =   &H80000001&
      ForeColor       =   &H00FFFFFF&
      Height          =   2955
      Left            =   2550
      TabIndex        =   0
      Top             =   1120
      Width           =   1935
   End
   Begin VB.Image imgCerrar 
      Height          =   195
      Left            =   4480
      Top             =   150
      Width           =   195
   End
   Begin VB.Image imgRechazar 
      Height          =   435
      Left            =   2520
      Top             =   4440
      Width           =   2010
   End
   Begin VB.Image imgAceptar 
      Height          =   435
      Left            =   300
      Top             =   4440
      Width           =   2010
   End
End
Attribute VB_Name = "frmAmigosSolicitudes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private clsFormulario As clsFormMovementManager
Private cBotonCerrar As clsGraphicalButton
Private cBotonAceptar As clsGraphicalButton
Private cBotonRechazar As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Dim SelectedList As Byte

Private Sub Form_Load()
    Set clsFormulario = New clsFormMovementManager
On Error GoTo ErrHandler
  
    clsFormulario.Initialize Me
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaAmigosSolicitudes.jpg")
    Call LoadButtons
    
    Call UpdateLists
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Form_Load de frmAmigosSolicitudes.frm")
End Sub

Sub LoadButtons()
On Error GoTo ErrHandler
  
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    
    Set cBotonCerrar = New clsGraphicalButton
    Set cBotonAceptar = New clsGraphicalButton
    Set cBotonRechazar = New clsGraphicalButton
    
    Set LastButtonPressed = New clsGraphicalButton

    Call cBotonAceptar.Initialize(imgAceptar, GrhPath & "BotonAmigosAceptarSolicitud.jpg", _
                                    GrhPath & "BotonAmigosAceptarSolicitudRollover.jpg", _
                                    GrhPath & "BotonAmigosAceptarSolicitudClick.jpg", Me)

    Call cBotonRechazar.Initialize(imgRechazar, GrhPath & "BotonAmigosRechazarSolicitud.jpg", _
                                    GrhPath & "BotonAmigosRechazarSolicitudRollover.jpg", _
                                    GrhPath & "BotonAmigosRechazarSolicitudClick.jpg", Me)
                                    
    Call cBotonCerrar.Initialize(imgCerrar, GrhPath & "BotonCruzSalir.jpg", _
                                    GrhPath & "BotonCruzSalirRollover.jpg", _
                                    GrhPath & "BotonCruzSalirClick.jpg", Me)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub LoadButtons de frmAmigosSolicitudes.frm")
End Sub

Private Sub imgAceptar_Click()
    If SelectedList = 0 Then
On Error GoTo ErrHandler
  
        If lstSolicitudesRecibidas.ListIndex >= 0 Then
            Call WriteFriendMessage(1, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendName, 0, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendIndex)
        End If
    Else
        If lstSolicitudesEnviadas.ListIndex >= 0 Then
            Call WriteFriendMessage(1, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendName, 0, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendIndex)
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgAceptar_Click de frmAmigosSolicitudes.frm")
End Sub

Private Sub imgCerrar_Click()
    Unload Me
On Error GoTo ErrHandler
  
    frmMain.SetFocus
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgCerrar_Click de frmAmigosSolicitudes.frm")
End Sub

Private Sub imgRechazar_Click()
    If SelectedList = 0 Then
On Error GoTo ErrHandler
  
        If lstSolicitudesRecibidas.ListIndex >= 0 Then
            Call WriteFriendMessage(2, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendName, 0, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendIndex)
        End If
    Else
        If lstSolicitudesEnviadas.ListIndex >= 0 Then
            Call WriteFriendMessage(2, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendName, 0, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendIndex)
        End If
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub imgRechazar_Click de frmAmigosSolicitudes.frm")
End Sub

Public Sub UpdateLists()
On Error GoTo ErrHandler
  
    Dim I As Byte
    
    SelectedList = 0
    
    lstSolicitudesRecibidas.Clear
    lstSolicitudesEnviadas.Clear
    
    If UBound(AmigosPendientes) > 0 Then
        For I = 1 To UBound(AmigosPendientes)
            lstSolicitudesRecibidas.AddItem AmigosPendientes(I).FriendName
        Next I
    End If
    
    If UBound(AmigosSolicitados) > 0 Then
        For I = 1 To UBound(AmigosSolicitados)
            lstSolicitudesEnviadas.AddItem AmigosSolicitados(I).FriendName
        Next I
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub UpdateLists de frmAmigosSolicitudes.frm")
End Sub

Private Sub lstSolicitudesEnviadas_Click()
    SelectedList = 1
End Sub

Private Sub lstSolicitudesRecibidas_Click()
    SelectedList = 0
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call LastButtonPressed.ToggleToNormal
End Sub
