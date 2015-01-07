VERSION 5.00
Begin VB.Form frmConfigMsg 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3465
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   3615
   ControlBox      =   0   'False
   FillStyle       =   0  'Solid
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3465
   ScaleWidth      =   3615
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   255
      Left            =   1800
      TabIndex        =   3
      Top             =   3000
      Width           =   1695
   End
   Begin VB.CommandButton cmdGuardar 
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   3000
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Mensajes"
      ForeColor       =   &H00FFFFFF&
      Height          =   1695
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   3375
      Begin VB.CheckBox chkInfo 
         BackColor       =   &H00000000&
         Caption         =   "Información"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1920
         TabIndex        =   8
         Top             =   840
         Width           =   1215
      End
      Begin VB.CheckBox chkTrabajo 
         BackColor       =   &H00000000&
         Caption         =   "Trabajo"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1920
         TabIndex        =   7
         Top             =   480
         Width           =   855
      End
      Begin VB.CheckBox chkCombate 
         BackColor       =   &H00000000&
         Caption         =   "Combate"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   1200
         Width           =   1095
      End
      Begin VB.CheckBox chkParty 
         BackColor       =   &H00000000&
         Caption         =   "Grupo"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   840
         Width           =   735
      End
      Begin VB.CheckBox chkClan 
         BackColor       =   &H00000000&
         Caption         =   "Clan"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   480
         Width           =   735
      End
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Configuración de la consola personalizada"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3135
   End
End
Attribute VB_Name = "frmConfigMsg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdGuardar_Click()

Call WriteVar(App.path & CustomPath, "CONFIG", "Clan", chkClan.value)
Call WriteVar(App.path & CustomPath, "CONFIG", "Party", chkParty.value)
Call WriteVar(App.path & CustomPath, "CONFIG", "Combate", chkCombate.value)
Call WriteVar(App.path & CustomPath, "CONFIG", "Trabajo", chkTrabajo.value)
Call WriteVar(App.path & CustomPath, "CONFIG", "Info", chkInfo.value)

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then CerrarVentana
End Sub

Private Sub cmdSalir_Click()
    Call CerrarVentana
End Sub

Private Sub CerrarVentana()
    LoadCustomConsole
    Unload Me
    If frmMain.Visible Then frmMain.SetFocus
End Sub

Private Sub Form_Load()

If Not FileExist(App.path & CustomPath, vbArchive) Then
    Call WriteVar(App.path & CustomPath, "CONFIG", "Clan", 0)
    Call WriteVar(App.path & CustomPath, "CONFIG", "Party", 0)
    Call WriteVar(App.path & CustomPath, "CONFIG", "Combate", 0)
    Call WriteVar(App.path & CustomPath, "CONFIG", "Trabajo", 0)
    Call WriteVar(App.path & CustomPath, "CONFIG", "Info", 0)
End If

chkClan.value = Val(GetVar(App.path & CustomPath, "CONFIG", "Clan"))
chkParty.value = Val(GetVar(App.path & CustomPath, "CONFIG", "Party"))
chkCombate.value = Val(GetVar(App.path & CustomPath, "CONFIG", "Combate"))
chkTrabajo.value = Val(GetVar(App.path & CustomPath, "CONFIG", "Trabajo"))
chkInfo.value = Val(GetVar(App.path & CustomPath, "CONFIG", "Info"))

End Sub
