VERSION 5.00
Begin VB.Form frmMenue 
   BorderStyle     =   0  'None
   ClientHeight    =   2340
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1035
   LinkTopic       =   "Form1"
   ScaleHeight     =   2340
   ScaleWidth      =   1035
   ShowInTaskbar   =   0   'False
   Begin VB.Timer TimerMenue 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   1
      Top             =   1920
   End
   Begin VB.Image imgMenue10 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   1755
      Width           =   1035
   End
   Begin VB.Image imgMenue9 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   1035
   End
   Begin VB.Image imgMenue8 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   1365
      Width           =   1035
   End
   Begin VB.Image imgMenue7 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   1170
      Width           =   1035
   End
   Begin VB.Image imgMenue6 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   975
      Width           =   1035
   End
   Begin VB.Image imgMenue5 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   780
      Width           =   1035
   End
   Begin VB.Image imgMenue4 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   585
      Width           =   1035
   End
   Begin VB.Image imgMenue3 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   390
      Width           =   1035
   End
   Begin VB.Image imgMenue2 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   195
      Width           =   1035
   End
   Begin VB.Image imgMenue1 
      Height          =   195
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1035
   End
End
Attribute VB_Name = "frmMenue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private ActualMenue As Byte

Private cBotonMenue1 As clsGraphicalButton
Private cBotonMenue2 As clsGraphicalButton
Private cBotonMenue3 As clsGraphicalButton
Private cBotonMenue4 As clsGraphicalButton
Private cBotonMenue5 As clsGraphicalButton
Private cBotonMenue6 As clsGraphicalButton
Private cBotonMenue7 As clsGraphicalButton
Private cBotonMenue8 As clsGraphicalButton
Private cBotonMenue9 As clsGraphicalButton
Private cBotonMenue10 As clsGraphicalButton

Public LastButtonPressed As clsGraphicalButton

Private MaxHeight As Long

Public Sub SetMenue(ByVal MyMenue As Byte)
    frmMenue.Height = 0
    MaxHeight = 0
    
    ActualMenue = MyMenue

    Call LoadButtons
    
    Me.Visible = True
    
    TimerMenue.enabled = True
End Sub

Private Sub LoadButtons()
    Dim GrhPath As String
    Dim I As Integer
    
    GrhPath = DirInterfaces & SELECTED_UI
    
    Set LastButtonPressed = New clsGraphicalButton
    
    If UBound(Menue(ActualMenue).Button) >= 1 Then
        imgMenue1.Visible = True
        Set cBotonMenue1 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(1)
            Case eMenueType.Friends
                Call cBotonMenue1.Initialize(imgMenue1, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue1.Initialize(imgMenue1, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue1.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue1.Height
    Else
        imgMenue1.Visible = False
    End If

    If UBound(Menue(ActualMenue).Button) >= 2 Then
        imgMenue2.Visible = True
        Set cBotonMenue2 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(2)
            Case eMenueType.Friends
                Call cBotonMenue2.Initialize(imgMenue2, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue2.Initialize(imgMenue2, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue2.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue2.Height
    Else
        imgMenue2.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 3 Then
        imgMenue3.Visible = True
        Set cBotonMenue3 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(3)
            Case eMenueType.Friends
                Call cBotonMenue3.Initialize(imgMenue3, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue3.Initialize(imgMenue3, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue3.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue3.Height
    Else
        imgMenue3.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 4 Then
        imgMenue4.Visible = True
        Set cBotonMenue4 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(4)
            Case eMenueType.Friends
                Call cBotonMenue4.Initialize(imgMenue4, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue4.Initialize(imgMenue4, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue4.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue4.Height
    Else
        imgMenue4.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 5 Then
        imgMenue5.Visible = True
        Set cBotonMenue5 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(5)
            Case eMenueType.Friends
                Call cBotonMenue5.Initialize(imgMenue5, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue5.Initialize(imgMenue5, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue5.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue5.Height
    Else
        imgMenue5.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 6 Then
        imgMenue6.Visible = True
        Set cBotonMenue6 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(6)
            Case eMenueType.Friends
                Call cBotonMenue6.Initialize(imgMenue6, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue6.Initialize(imgMenue6, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue6.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue6.Height
    Else
        imgMenue6.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 7 Then
        imgMenue7.Visible = True
        Set cBotonMenue7 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(7)
            Case eMenueType.Friends
                Call cBotonMenue7.Initialize(imgMenue7, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue7.Initialize(imgMenue7, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue7.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue7.Height
    Else
        imgMenue7.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 8 Then
        imgMenue8.Visible = True
        Set cBotonMenue8 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(8)
            Case eMenueType.Friends
                Call cBotonMenue8.Initialize(imgMenue8, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue8.Initialize(imgMenue8, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue8.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue8.Height
    Else
        imgMenue8.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 9 Then
        imgMenue9.Visible = True
        Set cBotonMenue9 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(9)
            Case eMenueType.Friends
                Call cBotonMenue9.Initialize(imgMenue9, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue9.Initialize(imgMenue9, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue9.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue9.Height
    Else
        imgMenue9.Visible = False
    End If
    
    If UBound(Menue(ActualMenue).Button) >= 10 Then
        imgMenue10.Visible = True
        Set cBotonMenue10 = New clsGraphicalButton

        Select Case Menue(ActualMenue).Button(10)
            Case eMenueType.Friends
                Call cBotonMenue10.Initialize(imgMenue10, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
            Case eMenueType.Party
                Call cBotonMenue10.Initialize(imgMenue10, GrhPath & "BotonGrupo.jpg", _
                                                    GrhPath & "BotonGrupoRollover.jpg", _
                                                    GrhPath & "BotonGrupoClick.jpg", Me)
        End Select
        
        imgMenue10.MouseIcon = picMouseIcon
        MaxHeight = MaxHeight + imgMenue10.Height
    Else
        imgMenue10.Visible = False
    End If
End Sub

Private Sub Form_LostFocus()
    Unload Me
End Sub

Private Sub imgMenue1_Click()
    Select Case Menue(ActualMenue).Button(1)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue2_Click()
    Select Case Menue(ActualMenue).Button(2)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue3_Click()
    Select Case Menue(ActualMenue).Button(3)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue4_Click()
    Select Case Menue(ActualMenue).Button(4)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue5_Click()
    Select Case Menue(ActualMenue).Button(5)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue6_Click()
    Select Case Menue(ActualMenue).Button(6)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue7_Click()
    Select Case Menue(ActualMenue).Button(7)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue8_Click()
    Select Case Menue(ActualMenue).Button(8)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue9_Click()
    Select Case Menue(ActualMenue).Button(9)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub

Private Sub imgMenue10_Click()
    Select Case Menue(ActualMenue).Button(10)
        Case eMenueType.Friends
            If ProfileName = "NO" Then
                Call AddtoRichTextBox(frmMain.RecTxt(eConsoleType.Friends), "El sistema de amigos ya está siendo utilizado por otro usuario de la cuenta.", 0, 200, 100)
                Exit Sub
            End If
            
            Call frmAmigos.Show(, frmMain)
            If ProfileName = vbNullString Then
                Unload frmAmigos
            End If
        Case eMenueType.Party
            Call WriteRequestPartyForm
    End Select
    
    Unload Me
End Sub
Private Sub TimerMenue_Timer()
    If Me.Visible = False Then
        TimerMenue.enabled = False
        Exit Sub
    End If
    
    If Me.Height < MaxHeight Then
        Me.Height = Me.Height + MaxHeight / 10
        If Me.Height >= MaxHeight Then
            Me.Height = MaxHeight
            TimerMenue.enabled = False
        End If
    End If
End Sub
