VERSION 5.00
Begin VB.Form frmGuildCreateStep2 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4575
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   ScaleHeight     =   4575
   ScaleWidth      =   4845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BtnPrev 
      Caption         =   "Volver"
      Height          =   375
      Left            =   360
      TabIndex        =   5
      Top             =   3840
      Width           =   1935
   End
   Begin VB.CommandButton BtnNext 
      Caption         =   "Crear"
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   3840
      Width           =   1935
   End
   Begin VB.TextBox TxtNombreClan 
      Height          =   495
      Left            =   960
      TabIndex        =   3
      Top             =   3120
      Width           =   2655
   End
   Begin VB.Label Label3 
      Caption         =   "Tu clan se llamará:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   2
      Top             =   2400
      Width           =   2775
   End
   Begin VB.Label Label2 
      Caption         =   "Elije el nombre de tu clan"
      Height          =   255
      Left            =   1200
      TabIndex        =   1
      Top             =   360
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   $"frmGuildCreateStep2.frx":0000
      Height          =   1215
      Left            =   360
      TabIndex        =   0
      Top             =   960
      Width           =   3495
   End
End
Attribute VB_Name = "frmGuildCreateStep2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BtnNext_Click()
    Dim Resu As Integer

    If TxtNombreClan.text = "" Then
        MsgBox ("¡Ingrese un nombre para el clan!")
    Else
        GuildCreation.Name = TxtNombreClan.text
        Resu = MsgBox("Vas a crear el clan " & GuildCreation.Name & " de alineacion " & GetNameOfAlignment(GuildCreation.Alignment) & ".", vbYesNo, "Creacion de Clan")
        
        If Resu = vbYes Then
            Call WriteGuildCreate(TxtNombreClan.text)
        End If
        
        Unload frmGuildCreateStep1
        Unload frmGuildCreateStep2
    End If
End Sub

Private Sub BtnPrev_Click()
    Call frmGuildCreateStep1.Show
    Unload Me
End Sub

Private Sub Form_Load()
    TxtNombreClan.text = GuildCreation.Name
End Sub

