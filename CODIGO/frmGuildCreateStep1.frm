VERSION 5.00
Begin VB.Form frmGuildCreateStep1 
   BorderStyle     =   0  'None
   Caption         =   "FrmGuildCreateStep1"
   ClientHeight    =   4245
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5790
   LinkTopic       =   "Form1"
   ScaleHeight     =   4245
   ScaleWidth      =   5790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BtnCancel 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   480
      TabIndex        =   4
      Top             =   3720
      Width           =   1935
   End
   Begin VB.CommandButton BtnNext 
      Caption         =   "Siguiente"
      Height          =   375
      Left            =   3360
      TabIndex        =   3
      Top             =   3720
      Width           =   1935
   End
   Begin VB.Label LblUserAlign 
      Caption         =   "LblUserAlign"
      Height          =   255
      Left            =   2160
      TabIndex        =   5
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label LblAlignDescrip 
      Caption         =   "LblAlignDescrip"
      Height          =   1215
      Left            =   240
      TabIndex        =   2
      Top             =   2160
      Width           =   5175
   End
   Begin VB.Label LblAlign 
      Caption         =   "LblAlign"
      Height          =   855
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   5295
   End
   Begin VB.Label Label1 
      Caption         =   "Creación de clan"
      Height          =   255
      Left            =   1920
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "frmGuildCreateStep1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Align As eGuildAlignment

Private Sub btnCancel_Click()
    Unload frmGuildCreateStep1
    Unload frmGuildCreateStep2
End Sub

Private Sub BtnNext_Click()
    Call frmGuildCreateStep2.Show
    Unload Me
End Sub

Private Sub Form_Load()
    'get align information
    Dim GuildToCreate As tGuildInfo
    Dim RealText As String, NeutralText As String, EvilText, AlignText As String
    
    AlignText = "La alineación del clan sera dada por la alineacion del lider al momento de ser creada, esta no podra se cambiada luego. Tu Alineacion actual es:"
    
    RealText = "En los clanes de alineación Real solo se admiten miembros del Ejercito Real de Banderbill. Lucharan contra todos los criminales de estas tierras siempre junto al rey y bajo las órdenes del Consejo de Banderbill. Los personajes que se alejen del ejército no podrán pertenecer a un clan real."
    NeutralText = "Los clanes neutrales son aquellos que no tienen ninguna alineación manifiesta. Solo se aceptarán personajes criminales o ciudadanos que no pertenezcan a ninguna facción."
    EvilText = "Estos Clanes estarán formados únicamente por miembros de la Legión Oscura y bajo las órdenes del demonio y sus súbditos. Los clanes que le juren lealtad no podrán tener miembros que se alejen de sus ejércitos."
    
    'set default data
    GuildCreation = GuildToCreate
    GuildCreation.Alignment = Align
    
    LblAlign.Caption = AlignText
    LblUserAlign.Caption = GetNameOfAlignment(GuildCreation.Alignment)
    
    Select Case Align
        Case IsReal
            LblAlignDescrip = RealText
        Case IsNeutral
            LblAlignDescrip = NeutralText
        Case IsEvil
            LblAlignDescrip = EvilText
    End Select
        
    Exit Sub
End Sub

Public Sub SetAlignment(ByVal Alignment As eGuildAlignment)
   Align = Alignment
End Sub
