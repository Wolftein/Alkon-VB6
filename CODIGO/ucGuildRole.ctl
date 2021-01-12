VERSION 5.00
Begin VB.UserControl ucGuildRole 
   BackColor       =   &H00292929&
   ClientHeight    =   945
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5685
   ScaleHeight     =   945
   ScaleWidth      =   5685
   Begin VB.Label lblRoleName 
      BackStyle       =   0  'Transparent
      Caption         =   "Un rol"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   2520
      TabIndex        =   0
      Top             =   240
      Width           =   4815
   End
End
Attribute VB_Name = "ucGuildRole"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Members() As tGuildUserMember

Private Const ControlNamePattern As String = "memberUserCtrl_"
Private Const FirstElementPosition As Integer = 720

Public Property Get hwnd() As Long
    hwnd = UserControl.hwnd
End Property

Public Sub SetRole(ByVal RoleName As String, ByVal MemberCount As Integer)
    lblRoleName.Caption = RoleName
    If MemberCount <> 0 Then
        ReDim Members(1 To MemberCount)
    End If
End Sub

Public Sub AddMember(ByVal Index As Integer, ByVal UserId As Integer, ByVal UserName As String, ByVal IsOnline As Boolean, ByVal RoleId As Integer)
    With Members(Index)
        .IsOnline = IsOnline
        .UserId = UserId
        .UserName = UserName
        .RoleId = RoleId
    End With
End Sub

Public Sub CreateMembersControls()

    Dim Obj As Control
    Dim myCtl As Control

    Dim I As Integer
    Dim KickMemberPermission As Boolean
    Dim KickBottonVisible As Boolean
    
    Call RemoveControls
    
    Dim ControlHeight As Long
    Dim LastControlPosition As Long
    Dim HasEditPermission As Integer
    LastControlPosition = 0
    KickMemberPermission = HasPermission("MEMBER_KICK")
    
    For I = 1 To UBound(Members)
        Set myCtl = Controls.Add("ARGENTUM.ucGuildUserMember", ControlNamePattern & I)
        
        ControlHeight = myCtl.Height
        
        myCtl.Top = IIf(LastControlPosition = 0, FirstElementPosition, LastControlPosition + ControlHeight - 15)
        myCtl.Left = 0
        myCtl.Visible = True
        
        SetParent myCtl.hwnd, Me.hwnd
        myCtl.Move myCtl.Left, myCtl.Top, myCtl.Width, myCtl.Height

        KickBottonVisible = KickMemberPermission Or (Members(I).UserName = UserName)

        'LoadData(ByVal UserName As String, ByVal RoleId As Integer, ByVal UserId As Integer, ByVal IsOnline As Boolean, ByVal CanEdit As Boolean)
        Call myCtl.LoadData(Members(I).UserName, Members(I).RoleId, Members(I).UserId, Members(I).IsOnline, KickBottonVisible)

        
        LastControlPosition = myCtl.Top
        
        DoEvents
    Next I
    
    UserControl.Height = FirstElementPosition + (ControlHeight * UBound(Members))
    
End Sub

Private Sub RemoveControls()
    Dim I As Integer
    Dim Control As Control
    For Each Control In Controls
        If InStr(Control.Name, ControlNamePattern) > 0 Then
            Call Controls.Remove(Control.Name)
        End If
    Next
End Sub


Private Sub UserControl_Terminate()
    Set myCtl = Nothing
End Sub

Public Sub ChangeMember(ByVal IdUser As Integer, ByVal OnlineStatus As Boolean)
    Dim I As Integer
    
    If ((Not Members) <> -1) Then
        For I = 1 To UBound(Members)
            If Members(I).UserId = IdUser Then
                Members(I).IsOnline = OnlineStatus
                Call RemoveControls
                Call CreateMembersControls
            End If
        Next I
    End If

    Exit Sub
End Sub
