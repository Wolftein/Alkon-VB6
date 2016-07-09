VERSION 5.00
Begin VB.Form frmSessionsManagement 
   Caption         =   "Manejo de Sesiones"
   ClientHeight    =   8205
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   8115
   LinkTopic       =   "Form1"
   ScaleHeight     =   8205
   ScaleWidth      =   8115
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Usuarios"
      Height          =   3735
      Left            =   120
      TabIndex        =   5
      Top             =   4320
      Width           =   7815
      Begin VB.CommandButton cmdReloadUsers 
         Caption         =   "Recargar Usuarios"
         Height          =   375
         Left            =   5760
         TabIndex        =   8
         Top             =   600
         Width           =   1935
      End
      Begin VB.ListBox lstUsers 
         Height          =   2985
         Left            =   120
         TabIndex        =   6
         Top             =   600
         Width           =   5535
      End
      Begin VB.Label lblUsuarios 
         AutoSize        =   -1  'True
         Caption         =   "Usuarios: 0"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   795
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Sesiones"
      Height          =   4095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7815
      Begin VB.CommandButton cmdRemover 
         Caption         =   "Remover Sesion"
         Height          =   375
         Left            =   5760
         TabIndex        =   9
         Top             =   1080
         Width           =   1935
      End
      Begin VB.ListBox lstSessions 
         Height          =   3375
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   5535
      End
      Begin VB.CommandButton cmdAgregar 
         Caption         =   "Agregar Sesiones"
         Height          =   375
         Left            =   5760
         TabIndex        =   2
         Top             =   600
         Width           =   1935
      End
      Begin VB.CommandButton cmdReload 
         Caption         =   "Recargar Sesiones"
         Height          =   375
         Left            =   5760
         TabIndex        =   1
         Top             =   1560
         Width           =   1935
      End
      Begin VB.Label lblSesiones 
         AutoSize        =   -1  'True
         Caption         =   "Sesiones: 0"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   825
      End
   End
End
Attribute VB_Name = "frmSessionsManagement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'La idea de este formulario es manejar las sesiones activas y agregar mas
'para simular grandes cantidades de trafico ficticio.

Option Explicit

Private NumSessions As Integer
Private NumUsuarios As Integer

Private Sub cmdAgregar_Click()
    Dim i As Integer
    Dim Cantidad As Integer
    
    Cantidad = Val(InputBox("Ingrese cantidad de sesiones para generar."))
    If Cantidad < 1 Or Cantidad > 1001 - NumSessions Then
        MsgBox "La cantidad ingresada no puede superar el máximo de 1001 sesiones."
        Exit Sub
    End If
    
    
    For i = 1 To Cantidad
        Call SessionAppend(vbNullString, i, "asd " & i, vbNullString, "127.0.0.1", "PAPA " & i)
    Next i
    
    Call ReloadSessions
End Sub

Private Sub cmdReload_Click()
    Call ReloadSessions
End Sub

Private Sub cmdReloadUsers_Click()
    Call ReloadUsers
End Sub

Private Sub cmdRemover_Click()
    Call SessionRemove(Left$(lstSessions.list(lstSessions.ListIndex), InStr(1, lstSessions.list(lstSessions.ListIndex), "-") - 1), True)
    Call ReloadSessions
End Sub

Private Sub Form_Load()
    Call ReloadSessions
    Call ReloadUsers
End Sub

Private Sub ReloadSessions()
    Dim i As Integer
    
    NumSessions = 0
    lstSessions.Clear
    
    For i = 0 To 1000
        If aActiveSessions(i).sToken <> vbNullString Then
            NumSessions = NumSessions + 1
            lstSessions.AddItem aActiveSessions(i).sToken
        End If
    Next i
    
    lblSesiones.Caption = "Sesiones: " & NumSessions
End Sub

Private Sub ReloadUsers()
    Dim i As Integer
    
    NumUsuarios = 0
    lstUsers.Clear
    
    For i = 1 To MaxUsers
        NumUsuarios = NumUsuarios + 1
        lstUsers.AddItem i & "-" & UserList(i).nSessionId & "-" & UserList(i).Name & "-" & UserList(i).incomingData.length & "-" & UserList(i).outgoingData.length
    Next i
    
    lblUsuarios.Caption = "Usuarios: " & NumUsuarios
End Sub
