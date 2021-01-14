VERSION 5.00
Begin VB.UserControl ucGuildRolePermissions 
   ClientHeight    =   420
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4650
   ScaleHeight     =   420
   ScaleWidth      =   4650
   Begin VB.CommandButton BtnEdit 
      Caption         =   "Editar"
      Height          =   375
      Left            =   3360
      TabIndex        =   1
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label LblRoleName 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3255
   End
End
Attribute VB_Name = "ucGuildRolePermissions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Permissions() As String
Private PermissionsQty As Integer
Private RoleId As Integer
Private CanEdit As Boolean

Public Property Get hwnd() As Long
    hwnd = UserControl.hwnd
End Property

Public Sub ShowRole(ByVal Id As Integer, ByVal Name As String, ByVal PermissionCount As Integer, ByVal IsDeleteable As Boolean)
    LblRoleName.Caption = Name
    RoleId = Id
    CanEdit = IsDeleteable
    PermissionsQty = PermissionCount
    
    If PermissionCount <= 0 Then Exit Sub
       
    ReDim Permissions(1 To PermissionCount)
End Sub

Public Sub AddPermission(ByVal Index As Integer, ByVal Permission As String)
    Permissions(Index) = Permission
End Sub

Private Sub BtnEdit_Click()
    Call Edit
End Sub

Private Sub LblRoleName_Click()
    Call Edit
End Sub

Private Sub UserControl_Click()
    Call Edit
End Sub

Private Sub Edit()
    Call frmGuildMain.LoadForm(frmGuildRolesPermissions, "Permisos")
    
    Call frmGuildRolesPermissions.CleanData
   
    Call frmGuildRolesPermissions.SetRoleData(LblRoleName.Caption, RoleId, CanEdit, PermissionsQty)
   
    For J = 1 To PermissionsQty
         Call frmGuildRolesPermissions.CheckPermission(Permissions(J), J)
    Next
End Sub
