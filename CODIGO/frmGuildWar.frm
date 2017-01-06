VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.ocx"
Begin VB.Form frmGuildWar 
   BorderStyle     =   0  'None
   ClientHeight    =   4635
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   5985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Close 
      Caption         =   "CERRAR"
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   3960
      Width           =   2775
   End
   Begin VB.CommandButton Accept 
      Caption         =   "ACEPTAR"
      Height          =   495
      Left            =   3000
      TabIndex        =   3
      Top             =   3960
      Width           =   2895
   End
   Begin VB.TextBox SendTxt 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      MaxLength       =   160
      MultiLine       =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      ToolTipText     =   "Chat"
      Top             =   3600
      Width           =   5700
   End
   Begin RichTextLib.RichTextBox GuildConsole 
      Height          =   1140
      Left            =   120
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Mensajes del servidor"
      Top             =   2400
      Width           =   5715
      _ExtentX        =   10081
      _ExtentY        =   2011
      _Version        =   393217
      BackColor       =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      DisableNoScroll =   -1  'True
      TextRTF         =   $"frmGuildWar.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame Configuracion 
      Caption         =   "Configuracion"
      Height          =   2175
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   5655
      Begin VB.CommandButton Confirm 
         Caption         =   "ENVIAR"
         Height          =   255
         Left            =   3240
         TabIndex        =   15
         Top             =   1800
         Width           =   2055
      End
      Begin VB.ComboBox Mapa 
         Height          =   315
         Left            =   3600
         TabIndex        =   12
         Text            =   "Mapa"
         Top             =   360
         Width           =   1815
      End
      Begin VB.TextBox Gold 
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Text            =   "Gold"
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Tiempo_espera 
         Height          =   315
         Left            =   1320
         TabIndex        =   10
         Text            =   "Tiempo_espera"
         Top             =   960
         Width           =   1815
      End
      Begin VB.ComboBox Tiempo 
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Text            =   "Tiempo"
         Top             =   960
         Width           =   1095
      End
      Begin VB.ComboBox Muertes 
         Height          =   315
         Left            =   1320
         TabIndex        =   8
         Text            =   "Muertes"
         Top             =   360
         Width           =   1815
      End
      Begin VB.CheckBox Elementales 
         Caption         =   "No permitir elementales"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   1800
         Value           =   1  'Checked
         Width           =   2415
      End
      Begin VB.CheckBox Resucitar 
         Caption         =   "No permitir resucitar"
         Height          =   195
         Left            =   3240
         TabIndex        =   6
         Top             =   1440
         Value           =   1  'Checked
         Width           =   2055
      End
      Begin VB.CheckBox Invisibilidad 
         Caption         =   "No permitir invisibilidad"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   1560
         Value           =   1  'Checked
         Width           =   2175
      End
   End
   Begin VB.Frame Esperando 
      Caption         =   "Esperando"
      Height          =   2175
      Left            =   120
      TabIndex        =   13
      Top             =   120
      Visible         =   0   'False
      Width           =   5655
      Begin VB.Label Info 
         Height          =   1575
         Left            =   120
         TabIndex        =   14
         Top             =   360
         Width           =   5415
      End
   End
End
Attribute VB_Name = "frmGuildWar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Accept_Click()
On Error GoTo ErrHandler
    Call WriteAccept_desafio
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Accept_Click de frmGuildWar.frm")
End Sub
  
Private Sub Close_Click()
On Error GoTo ErrHandler
    Call WriteCancel_desafio
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Close_Click de frmGuildWar.frm")
End Sub

Private Sub Confirm_Click()
    Call WriteEnviardatos_desafio(Val(Gold), Val(Muertes), Tiempo, Tiempo_espera, _
         Mapa, Invisibilidad.value, Val(Resucitar.value), Val(Elementales.value))
End Sub

Private Sub SendTxt_Change()
'**************************************************************
'Author: Unknown
'Last Modify Date: 03/10/2009
'**************************************************************
On Error GoTo ErrHandler
  
    If Len(SendTxt.text) > 160 Then
        Text_War = "Soy un cheater, avisenle a un gm"
    Else
        'Make sure only valid chars are inserted (with Shift + Insert they can paste illegal chars)
        Dim I As Long
        Dim tempstr As String
        Dim CharAscii As Integer
        
        For I = 1 To Len(SendTxt.text)
            CharAscii = Asc(mid$(SendTxt.text, I, 1))
            If CharAscii >= vbKeySpace And CharAscii <= 250 Then
                tempstr = tempstr & Chr$(CharAscii)
            End If
        Next I
        
        If tempstr <> SendTxt.text Then
            'We only set it if it's different, otherwise the event will be raised
            'constantly and the client will crush
            SendTxt.text = tempstr
        End If
        
        Text_War = SendTxt.text
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendTxt_Change de frmGuildWar.frm")
End Sub

Private Sub SendTxt_KeyPress(KeyAscii As Integer)
    If Not (KeyAscii = vbKeyBack) And _
       Not (KeyAscii >= vbKeySpace And KeyAscii <= 250) Then _
        KeyAscii = 0
End Sub

Private Sub SendTxt_KeyUp(KeyCode As Integer, Shift As Integer)
    'Send text
On Error GoTo ErrHandler
  
    If KeyCode = vbKeyReturn Then
        ' Uncomment this
        'If LenB(Text_War) <> 0 Then Call WriteChatesafio(Text_War)
        
        Text_War = ""
        SendTxt.text = ""
        KeyCode = 0
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub SendTxt_KeyUp de frmGuildWar.frm")
End Sub
