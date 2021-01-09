VERSION 5.00
Begin VB.Form frmGuildRolesPermissions 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   3405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   ScaleHeight     =   3405
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtRoleName 
      Height          =   375
      Left            =   5880
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton BtnGuardar 
      Caption         =   "Guardar"
      Height          =   495
      Left            =   2880
      TabIndex        =   17
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionMemberKick 
      Caption         =   "Expulsar"
      Height          =   315
      Left            =   4080
      TabIndex        =   16
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionMemberAccept 
      Caption         =   "Aceptar/rechazar solicitudes"
      Height          =   315
      Left            =   4080
      TabIndex        =   15
      Top             =   1920
      Width           =   1695
   End
   Begin VB.CheckBox CboPermissionWithdrawGold 
      Caption         =   "Retirar"
      Height          =   315
      Left            =   2160
      TabIndex        =   13
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionDepositGold 
      Caption         =   "Depositar"
      Height          =   315
      Left            =   2160
      TabIndex        =   12
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionWithdrawItem 
      Caption         =   "Retirar"
      Height          =   315
      Left            =   120
      TabIndex        =   10
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionDepositItem 
      Caption         =   "Depositar"
      Height          =   315
      Left            =   120
      TabIndex        =   9
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionDeleteRole 
      Caption         =   "Eliminar"
      Height          =   315
      Left            =   4080
      TabIndex        =   7
      Top             =   1080
      Width           =   1335
   End
   Begin VB.CheckBox CboPermissionModifyRole 
      Caption         =   "Crear y modificar"
      Height          =   200
      Left            =   4080
      TabIndex        =   6
      Top             =   720
      Width           =   1575
   End
   Begin VB.CheckBox CboPermissionOtherRoles 
      Caption         =   "Otros roles"
      Height          =   315
      Left            =   2160
      TabIndex        =   5
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CheckBox CboPermissionRightHand 
      Caption         =   "Mano derecha"
      Height          =   435
      Left            =   2160
      TabIndex        =   4
      Top             =   600
      Width           =   1335
   End
   Begin VB.CheckBox CboPermissionChangeDesc 
      Caption         =   "Modificar descripción"
      Height          =   435
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "MIEMBROS"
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
      Left            =   4080
      TabIndex        =   14
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label5 
      Caption         =   "BÓVEDA (ORO)"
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
      Left            =   2160
      TabIndex        =   11
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label4 
      Caption         =   "BÓVEDA (ITEMS)"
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
      TabIndex        =   8
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "ROLES"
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
      Left            =   4080
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "ASIGNAR ROL"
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
      Left            =   2160
      TabIndex        =   1
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "CLAN"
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
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "frmGuildRolesPermissions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim QtyPermission As Integer
Dim OldPermissions() As String
Dim OldRoleName As String
Dim RoleId As Integer

Public Sub CleanData()
    QtyPermission = 0
    RoleId = 0
    CboPermissionChangeDesc = vbUnchecked
    CboPermissionRightHand = vbUnchecked
    CboPermissionOtherRoles = vbUnchecked
    CboPermissionModifyRole = vbUnchecked
    CboPermissionDeleteRole = vbUnchecked
    CboPermissionDepositItem = vbUnchecked
    CboPermissionWithdrawItem = vbUnchecked
    CboPermissionDepositGold = vbUnchecked
    CboPermissionWithdrawGold = vbUnchecked
    CboPermissionMemberAccept = vbUnchecked
    CboPermissionMemberKick = vbUnchecked
End Sub


Public Sub CheckPermission(ByVal Permission As String, ByVal Index As Integer)
    OldPermissions(Index) = Permission
    Select Case Permission
        Case GP_EDIT_GUILD_DESC
            CboPermissionChangeDesc = vbChecked
        Case GP_RIGHT_HAND_ASSIGN
            CboPermissionRightHand = vbChecked
        Case GP_ROLE_ASSIGN
            CboPermissionOtherRoles = vbChecked
        Case GP_ROLE_CREATE
            CboPermissionModifyRole = vbChecked
        Case GP_ROLE_DELETE
            CboPermissionDeleteRole = vbChecked
        Case GP_BANK_DEPOSIT_ITEM
            CboPermissionDepositItem = vbChecked
        Case GP_BANK_WITHDRAW_ITEM
            CboPermissionWithdrawItem = vbChecked
        Case GP_BANK_DEPOSIT_GOLD
            CboPermissionDepositGold = vbChecked
        Case GP_BANK_WITHDRAW_GOLD
            CboPermissionWithdrawGold = vbChecked
        Case GP_MEMBER_ACCEPT
            CboPermissionMemberAccept = vbChecked
        Case GP_MEMBER_KICK
            CboPermissionMemberKick = vbChecked
    End Select
End Sub

Public Sub SetRoleData(ByVal RoleName As String, ByVal Id As Integer, ByVal CanEdit As Boolean, ByVal PermissionsCount As Integer)
    txtRoleName.text = RoleName
    OldRoleName = RoleName
    RoleId = Id
    If Id <> 0 And PermissionsCount > 0 Then
        'its an update
        
        ReDim OldPermissions(1 To PermissionsCount)
    End If
       
    BtnGuardar.Enabled = CanEdit
    txtRoleName.Enabled = CanEdit
    CboPermissionChangeDesc.Enabled = CanEdit
    CboPermissionRightHand.Enabled = CanEdit
    CboPermissionOtherRoles.Enabled = CanEdit
    CboPermissionModifyRole.Enabled = CanEdit
    CboPermissionDeleteRole.Enabled = CanEdit
    CboPermissionDepositItem.Enabled = CanEdit
    CboPermissionWithdrawItem.Enabled = CanEdit
    CboPermissionDepositGold.Enabled = CanEdit
    CboPermissionWithdrawGold.Enabled = CanEdit
    CboPermissionMemberAccept.Enabled = CanEdit
    CboPermissionMemberKick.Enabled = CanEdit
End Sub

Private Sub BtnGuardar_Click()
    If QtyPermission = 0 Then
        MsgBox ("Seleccione al menos un permiso para el rol.")
        Exit Sub
    End If
    
    If txtRoleName.text = "" Or txtRoleName.text = " " Then
        MsgBox ("Seleccione un nombre para el rol.")
        Exit Sub
    End If
    
    Dim Permissions() As String
    ReDim Permissions(1 To QtyPermission)
        
    Dim I As Integer
    Dim J As Integer
    Dim PermissionsChanged As Boolean
    Dim PermissionExists As Boolean
    
    I = 1
    
    If CboPermissionChangeDesc = vbChecked Then
        Permissions(I) = GP_EDIT_GUILD_DESC
        I = I + 1
    End If
    
    If CboPermissionRightHand = vbChecked Then
        Permissions(I) = GP_RIGHT_HAND_ASSIGN
        I = I + 1
    End If
    
    If CboPermissionOtherRoles = vbChecked Then
        Permissions(I) = GP_ROLE_ASSIGN
        I = I + 1
    End If
    
        
    If CboPermissionModifyRole = vbChecked Then
        Permissions(I) = GP_ROLE_CREATE
        I = I + 1
    End If
    
    If CboPermissionDeleteRole = vbChecked Then
        Permissions(I) = GP_ROLE_DELETE
        I = I + 1
    End If
    
    If CboPermissionDepositItem = vbChecked Then
        Permissions(I) = GP_BANK_DEPOSIT_ITEM
        I = I + 1
    End If
    
    If CboPermissionWithdrawItem = vbChecked Then
        Permissions(I) = GP_BANK_WITHDRAW_ITEM
        I = I + 1
    End If
    
    If CboPermissionDepositGold = vbChecked Then
        Permissions(I) = GP_BANK_DEPOSIT_GOLD
        I = I + 1
    End If
    
    If CboPermissionWithdrawGold = vbChecked Then
        Permissions(I) = GP_BANK_WITHDRAW_GOLD
        I = I + 1
    End If
    
    If CboPermissionMemberAccept = vbChecked Then
        Permissions(I) = GP_MEMBER_ACCEPT
        I = I + 1
    End If
    
    If CboPermissionMemberKick = vbChecked Then
        Permissions(I) = GP_MEMBER_KICK
        I = I + 1
    End If
    
    
    PermissionsChanged = False
    
    
    'check if data has changed
    If RoleId <> 0 Then
    
        'check if name changed
        If txtRoleName.text <> OldRoleName Then
            PermissionsChanged = True
        End If
        
        'check if permissions changed
        If Not PermissionsChanged Then
            'before everything, check if there is more or less permissions
            If UBound(Permissions) = UBound(OldPermissions) Then
                'check any permission
                For I = 1 To UBound(Permissions)
                    PermissionExists = False
                    For J = 1 To UBound(OldPermissions)
                        If Permissions(I) = OldPermissions(J) Then
                            PermissionExists = True
                        End If
                    Next J
                    If Not PermissionExists Then
                        PermissionsChanged = True
                        Exit For
                    End If
                Next I
            Else
                'if there is more or less permissions, so permission had changed
                PermissionsChanged = True
            End If
        End If
    Else
        'it's a new role, we must save it
        PermissionsChanged = True
    End If
    
    If PermissionsChanged Then
        Call Me.Hide
        Call WriteGuildRole_Create(eRoleAction.Create, RoleId, txtRoleName.text, Permissions)
    End If
    
    
End Sub

Private Sub CheckPermissionsCount(ByVal Cbo As CheckBox)
    If Cbo = vbChecked Then
        QtyPermission = QtyPermission + 1
    ElseIf QtyPermission > 0 Then
        QtyPermission = QtyPermission - 1
    End If
End Sub

Private Sub CboPermissionChangeDesc_Click()
    Call CheckPermissionsCount(CboPermissionChangeDesc)
End Sub

Private Sub CboPermissionDeleteRole_Click()
    Call CheckPermissionsCount(CboPermissionDeleteRole)
End Sub

Private Sub CboPermissionDepositGold_Click()
    Call CheckPermissionsCount(CboPermissionDepositGold)
End Sub

Private Sub CboPermissionDepositItem_Click()
    Call CheckPermissionsCount(CboPermissionDepositItem)
End Sub

Private Sub CboPermissionMemberAccept_Click()
    Call CheckPermissionsCount(CboPermissionMemberAccept)
End Sub

Private Sub CboPermissionMemberKick_Click()
    Call CheckPermissionsCount(CboPermissionMemberKick)
End Sub

Private Sub CboPermissionModifyRole_Click()
    Call CheckPermissionsCount(CboPermissionModifyRole)
End Sub

Private Sub CboPermissionOtherRoles_Click()
    Call CheckPermissionsCount(CboPermissionOtherRoles)
End Sub

Private Sub CboPermissionRightHand_Click()
    Call CheckPermissionsCount(CboPermissionRightHand)
End Sub

Private Sub CboPermissionWithdrawGold_Click()
    Call CheckPermissionsCount(CboPermissionWithdrawGold)
End Sub

Private Sub CboPermissionWithdrawItem_Click()
    Call CheckPermissionsCount(CboPermissionWithdrawItem)
End Sub
