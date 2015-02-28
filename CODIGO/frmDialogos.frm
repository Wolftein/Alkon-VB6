VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDialogos 
   BorderStyle     =   0  'None
   Caption         =   "Dialogos"
   ClientHeight    =   3585
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5895
   LinkTopic       =   "Form1"
   ScaleHeight     =   3585
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.Slider b 
      Height          =   255
      Left            =   2990
      TabIndex        =   2
      Top             =   1620
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      LargeChange     =   25
      Max             =   255
      TickStyle       =   3
   End
   Begin MSComctlLib.Slider g 
      Height          =   255
      Left            =   2990
      TabIndex        =   1
      Top             =   1260
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      LargeChange     =   25
      Max             =   255
      TickStyle       =   3
   End
   Begin MSComctlLib.Slider r 
      Height          =   255
      Left            =   2990
      TabIndex        =   0
      Top             =   900
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      LargeChange     =   25
      Max             =   255
      TickStyle       =   3
   End
   Begin VB.Image imgSalir 
      Height          =   195
      Left            =   5550
      Top             =   150
      Width           =   195
   End
   Begin VB.Image imgOption 
      Height          =   195
      Index           =   6
      Left            =   460
      MousePointer    =   99  'Custom
      Top             =   2380
      Width           =   195
   End
   Begin VB.Image imgOption 
      Height          =   195
      Index           =   5
      Left            =   460
      MousePointer    =   99  'Custom
      Top             =   2160
      Width           =   195
   End
   Begin VB.Image imgOption 
      Height          =   195
      Index           =   4
      Left            =   460
      MousePointer    =   99  'Custom
      Top             =   1930
      Width           =   195
   End
   Begin VB.Image imgOption 
      Height          =   195
      Index           =   3
      Left            =   460
      MousePointer    =   99  'Custom
      Top             =   1710
      Width           =   195
   End
   Begin VB.Image imgOption 
      Height          =   195
      Index           =   2
      Left            =   460
      MousePointer    =   99  'Custom
      Top             =   1480
      Width           =   195
   End
   Begin VB.Image imgOption 
      Height          =   195
      Index           =   1
      Left            =   460
      MousePointer    =   99  'Custom
      Top             =   1250
      Width           =   195
   End
   Begin VB.Image imgTodosPorDefecto 
      Height          =   375
      Left            =   250
      Top             =   2940
      Width           =   1935
   End
   Begin VB.Image imgPorDefecto 
      Height          =   375
      Left            =   3320
      Top             =   1980
      Width           =   1935
   End
   Begin VB.Image imgAceptar 
      Height          =   375
      Left            =   3700
      Top             =   2940
      Width           =   1935
   End
   Begin VB.Label lblPrueba 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   820
      Left            =   2360
      TabIndex        =   3
      Top             =   2520
      Width           =   1190
   End
End
Attribute VB_Name = "frmDialogos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private clsFormulario As clsFormMovementManager

Private picOptionInactive As Picture
Private picOptionActive As Picture

Private cBotonAceptar As clsGraphicalButton
Private cBotonAplicar As clsGraphicalButton
Private cBotonPorDefecto As clsGraphicalButton
Private cBotonTodosPorDefecto As clsGraphicalButton
Private cBotonSalir As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private indice As Byte
Private r_selected As Byte
Private g_selected As Byte
Private b_selected As Byte

'***************************************************
'Author: Juan Dalmasso (CHOTS)
'Last Modify Date: 12/06/2011
'Allow the character to modify the color of each dialog in the game
'***************************************************

Private Sub Form_Load()

    ' Handles Form movement (drag and drop).
    Set clsFormulario = New clsFormMovementManager
    clsFormulario.Initialize Me
    
    Me.Picture = LoadPicture(DirInterfaces & SELECTED_UI & "VentanaDialogos.JPG")
    
    indice = 1
    
    r.value = ColoresDialogos(indice).r
    r_selected = r.value
    g.value = ColoresDialogos(indice).g
    g_selected = g.value
    b.value = ColoresDialogos(indice).b
    b_selected = b.value
    
    Call LoadButtons
    
End Sub

Private Sub LoadButtons()
    Dim GrhPath As String
    
    GrhPath = DirInterfaces & SELECTED_UI

    Set cBotonAceptar = New clsGraphicalButton
    Set cBotonAplicar = New clsGraphicalButton
    Set cBotonPorDefecto = New clsGraphicalButton
    Set cBotonTodosPorDefecto = New clsGraphicalButton
    Set cBotonSalir = New clsGraphicalButton
    
    
    Set LastButtonPressed = New clsGraphicalButton
    
    
    Call cBotonAceptar.Initialize(imgAceptar, GrhPath & "BotonDialogosAplicar.JPG", _
                                    GrhPath & "BotonDialogosAplicarRollover.JPG", _
                                    GrhPath & "BotonDialogosAplicarClick.JPG", Me)

    Call cBotonPorDefecto.Initialize(imgPorDefecto, GrhPath & "BotonDialogosDefecto.JPG", _
                                    GrhPath & "BotonDialogosDefectoRollover.JPG", _
                                    GrhPath & "BotonDialogosDefectoClick.JPG", Me)
                                    
    Call cBotonTodosPorDefecto.Initialize(imgTodosPorDefecto, GrhPath & "BotonDialogosTodoDefecto.JPG", _
                                    GrhPath & "BotonDialogosTodoDefectoRollover.JPG", _
                                    GrhPath & "BotonDialogosTodoDefectoClick.JPG", Me)
                                    
    Call cBotonSalir.Initialize(imgSalir, GrhPath & "BotonDialogosSalir.JPG", _
                                    GrhPath & "BotonDialogosSalirRollover.JPG", _
                                    GrhPath & "BotonDialogosSalirClick.JPG", Me)
                                    
    Set picOptionInactive = Nothing 'LoadPicture(GrhPath & "BotonDialogosSalirDisabled.jpg")
    Set picOptionActive = LoadPicture(GrhPath & "BotonDialogosSalir.jpg")
    
    ' Seleccionado el primero por default
    Set imgOption(indice).Picture = picOptionActive
    imgOption(indice).MouseIcon = picMouseIcon
    
    Dim lOption As Long
    For lOption = 2 To MAXCOLORESDIALOGOS
        Set imgOption(lOption).Picture = picOptionInactive
        imgOption(lOption).MouseIcon = picMouseIcon
    Next lOption
End Sub

Private Sub b_Change()
    lblPrueba.BackColor = RGB(r.value, g.value, b.value)
    b_selected = b.value
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LastButtonPressed.ToggleToNormal
End Sub

Private Sub Image1_Click()

End Sub

Private Sub imgAceptar_Click()
    'hace un "actualizar" antes de cerrarlo
    ColoresDialogos(indice).r = r_selected
    ColoresDialogos(indice).g = g_selected
    ColoresDialogos(indice).b = b_selected
    
    'los graba en el dialogos.dat
    Call GrabarColores
    
    Unload frmDialogos
End Sub

Private Sub imgAplicar_Click()
    'ColoresDialogos(indice).r = r.value
    'ColoresDialogos(indice).g = g.value
    'ColoresDialogos(indice).b = b.value
End Sub

Private Sub imgOption_Click(Index As Integer)
    
    If Index <> indice Then
        Set imgOption(indice).Picture = picOptionInactive
        Set imgOption(Index).Picture = picOptionActive
    End If
    
    r.value = ColoresDialogos(Index).r
    g.value = ColoresDialogos(Index).g
    b.value = ColoresDialogos(Index).b
    indice = Index
End Sub

Private Sub imgPorDefecto_Click()
    Call PorDefecto(indice)
End Sub

Private Sub imgSalir_Click()
    Call CargarColores
    Unload frmDialogos
End Sub

Private Sub imgTodosPorDefecto_Click()
    Call TodosPorDefecto
    
    r.value = ColoresDialogos(indice).r
    g.value = ColoresDialogos(indice).g
    b.value = ColoresDialogos(indice).b
    
    lblPrueba.BackColor = RGB(r.value, g.value, b.value)
End Sub

Private Sub g_Change()
    lblPrueba.BackColor = RGB(r.value, g.value, b.value)
    g_selected = g.value
End Sub

Private Sub r_Change()
    lblPrueba.BackColor = RGB(r.value, g.value, b.value)
    r_selected = r.value
End Sub

Private Sub PorDefecto(ByVal i As Byte)
    Dim archivoC As String
    archivoC = App.path & "\init\DialogosBACKUP.dat"
    
    ColoresDialogos(i).r = CByte(GetVar(archivoC, CStr(i), "R"))
    
    ColoresDialogos(i).g = CByte(GetVar(archivoC, CStr(i), "G"))
   
    ColoresDialogos(i).b = CByte(GetVar(archivoC, CStr(i), "B"))

    
    r.value = ColoresDialogos(i).r
    g.value = ColoresDialogos(i).g
    b.value = ColoresDialogos(i).b
    
    r_selected = ColoresDialogos(i).r
    g_selected = ColoresDialogos(i).g
    b_selected = ColoresDialogos(i).b
    
    lblPrueba.BackColor = RGB(r.value, g.value, b.value)
End Sub

Private Sub TodosPorDefecto()

    Dim i As Byte
    
    For i = 1 To MAXCOLORESDIALOGOS
        Call PorDefecto(i)
    Next i

End Sub

Private Sub GrabarColores()
    Dim archivoC As String
    Dim i As Byte
    archivoC = App.path & "\init\Dialogos.dat"
    
    For i = 1 To MAXCOLORESDIALOGOS
        Call WriteVar(archivoC, i, "R", ColoresDialogos(i).r)
        Call WriteVar(archivoC, i, "G", ColoresDialogos(i).g)
        Call WriteVar(archivoC, i, "B", ColoresDialogos(i).b)
    Next i
    
End Sub
