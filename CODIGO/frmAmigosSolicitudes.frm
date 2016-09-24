VERSION 5.00
Begin VB.Form frmAmigosSolicitudes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Amigos"
   ClientHeight    =   3810
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   5295
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3810
   ScaleWidth      =   5295
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdRechazar 
      Caption         =   "Rechazar"
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   3240
      Width           =   2295
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Aceptar"
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   3240
      Width           =   2295
   End
   Begin VB.ListBox lstSolicitudesRecibidas 
      Height          =   2595
      Left            =   360
      TabIndex        =   1
      Top             =   480
      Width           =   2175
   End
   Begin VB.ListBox lstSolicitudesEnviadas 
      Height          =   2595
      Left            =   2760
      TabIndex        =   0
      Top             =   480
      Width           =   2175
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "Enviadas"
      Height          =   255
      Left            =   2760
      TabIndex        =   5
      Top             =   240
      Width           =   2175
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Recibidas"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   240
      Width           =   2175
   End
End
Attribute VB_Name = "frmAmigosSolicitudes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim SelectedList As Byte

Private Sub cmdAceptar_Click()
    If SelectedList = 0 Then
        If lstSolicitudesRecibidas.ListIndex >= 0 Then
            Call WriteFriendMessage(1, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendName, 0, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendIndex)
        End If
    Else
        If lstSolicitudesEnviadas.ListIndex >= 0 Then
            Call WriteFriendMessage(1, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendName, 0, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendIndex)
        End If
    End If
End Sub

Private Sub cmdRechazar_Click()
    If SelectedList = 0 Then
        If lstSolicitudesRecibidas.ListIndex >= 0 Then
            Call WriteFriendMessage(2, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendName, 0, AmigosPendientes(lstSolicitudesRecibidas.ListIndex + 1).FriendIndex)
        End If
    Else
        If lstSolicitudesEnviadas.ListIndex >= 0 Then
            Call WriteFriendMessage(2, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendName, 0, AmigosSolicitados(lstSolicitudesEnviadas.ListIndex + 1).FriendIndex)
        End If
    End If
End Sub

Private Sub Form_Load()
    Call UpdateLists
End Sub

Public Sub UpdateLists()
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
End Sub

Private Sub lstSolicitudesEnviadas_Click()
    SelectedList = 1
End Sub

Private Sub lstSolicitudesRecibidas_Click()
    SelectedList = 0
End Sub
