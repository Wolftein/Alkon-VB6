VERSION 5.00
Begin VB.Form frmGuildRolesList 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   5115
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8145
   LinkTopic       =   "Form1"
   ScaleHeight     =   876.869
   ScaleMode       =   0  'User
   ScaleWidth      =   602.963
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox PboRoles 
      BackColor       =   &H00292929&
      BorderStyle     =   0  'None
      Height          =   4935
      Left            =   120
      ScaleHeight     =   4935
      ScaleWidth      =   4995
      TabIndex        =   3
      Top             =   120
      Width           =   5000
   End
   Begin VB.PictureBox PboRolesContainer 
      BorderStyle     =   0  'None
      Height          =   1815
      Left            =   0
      ScaleHeight     =   1815
      ScaleWidth      =   4995
      TabIndex        =   2
      Top             =   0
      Width           =   5000
   End
   Begin VB.VScrollBar VScroll 
      Height          =   5055
      Left            =   5100
      Max             =   100
      TabIndex        =   1
      Top             =   0
      Width           =   300
   End
   Begin VB.CommandButton BtnNewRole 
      Caption         =   "Nuevo"
      Height          =   375
      Left            =   5520
      TabIndex        =   0
      Top             =   720
      Width           =   1575
   End
End
Attribute VB_Name = "frmGuildRolesList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const ControlNamePattern As String = "roleItem_"
Dim CreatedControls() As String

Private Sub BtnNewRole_Click()
    
    Call frmGuildMain.LoadForm(frmGuildRolesPermissions, "Permisos de Roles")
    
    Call frmGuildRolesPermissions.CleanData

End Sub

Private Sub Form_Load()
    Call DrawRoles
End Sub

Private Function ShowRole(ByRef Role As tGuildRole, ByVal Position As Long, ByVal Index As Integer) As Long
    Dim MemberListCtl As Control
    Dim ControlName As String
    
    ControlName = ControlNamePattern & Role.RoleId
    
    Set MemberListCtl = Controls.Add("ARGENTUM.ucGuildRolePermissions", ControlName)
    CreatedControls(Index) = ControlName
    
    With MemberListCtl
    
        ' Fix this. If the UserControl full name is bigger than 39 chars, this won't work
        ' because of a runtime error 1741: https://windows10dll.nirsoft.net/msvbvm60_dll.html
        .Top = IIf(LastControlPosition = 1, 0, LastControlPosition + .Height - 15)
        .Left = 0
        .Visible = True
        
        SetParent .hwnd, PboRoles.hwnd
        .Move 20, Position, .Width, .Height
        
        Call MemberListCtl.ShowRole(Role.RoleId, Role.RoleName, Role.PermissionsQty, Role.IsDeleteable)
        
        For J = 1 To Role.PermissionsQty
            Call MemberListCtl.AddPermission(J, Role.Permissions(J).Key)
        Next
    End With
    
    ShowRole = MemberListCtl.Height
    
    DoEvents
End Function

Private Sub DoScroll()
    Dim Top As Double
    Top = (PboRoles.Height - PboRolesContainer.Height) * VScroll.value / 100
    PboRoles.Top = -Top
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set PboRoles = Nothing
    Set MemberListCtl = Nothing
End Sub

Private Sub VScroll_Change()
    Call DoScroll
End Sub

Private Sub VScroll_Scroll()
    Call DoScroll
End Sub

Public Sub CleanUCs()
    For I = 1 To UBound(CreatedControls)
        Me.Controls.Remove (CreatedControls(I))
    Next
End Sub

Public Sub DrawRoles()
    Dim I As Integer
    Dim LastControlPosition As Long
    LastControlPosition = 20
    
    ReDim CreatedControls(1 To UBound(UserGuild.Roles)) As String
    
    For I = 1 To UBound(UserGuild.Roles)
        LastControlPosition = LastControlPosition + ShowRole(UserGuild.Roles(I), LastControlPosition, I)
    Next
    
    If frmGuildRolesList.PboRolesContainer.Height > LastControlPosition Then
        VScroll.Visible = False
    End If
    
    VScroll.LargeChange = PboRolesContainer.Height / LastControlPosition * 100
    PboRoles.Height = LastControlPosition
    PboRoles.Left = 0
    PboRoles.Top = 0
    
    'to move scroll to last position in case its a re-load
    Call DoScroll
End Sub

