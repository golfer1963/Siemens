VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.OCX"
Begin VB.Form frmCopyUser 
   Caption         =   "Copy User"
   ClientHeight    =   7215
   ClientLeft      =   2640
   ClientTop       =   615
   ClientWidth     =   6585
   Icon            =   "frmCopyUser.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   6585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   5280
      TabIndex        =   6
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   3840
      TabIndex        =   5
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6375
      Begin VB.Frame Frame3 
         Caption         =   "Mapping"
         Height          =   1215
         Left            =   3240
         TabIndex        =   9
         Top             =   3600
         Width           =   2895
         Begin VB.CheckBox chkDepartmentMap 
            Caption         =   "Department Mapping"
            Height          =   255
            Left            =   480
            TabIndex        =   11
            Top             =   720
            Width           =   2055
         End
         Begin VB.CheckBox chkEmployeeMap 
            Caption         =   "Employee Mapping"
            Height          =   255
            Left            =   480
            TabIndex        =   10
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.Frame frProfile 
         Caption         =   "Profile"
         Height          =   975
         Left            =   240
         TabIndex        =   7
         Top             =   4920
         Width           =   2895
         Begin VB.CheckBox chkTimeCardProfile 
            Caption         =   "Time card Profile"
            Height          =   375
            Left            =   480
            TabIndex        =   8
            Top             =   360
            Width           =   1935
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Security Level"
         Height          =   1215
         Left            =   240
         TabIndex        =   2
         Top             =   3600
         Width           =   2895
         Begin VB.CheckBox chkTimeCardPerm 
            Caption         =   "Time card Permissions"
            Height          =   255
            Left            =   480
            TabIndex        =   4
            Top             =   720
            Width           =   1935
         End
         Begin VB.CheckBox chkGeneralPerm 
            Caption         =   "General Permissions"
            Height          =   255
            Left            =   480
            TabIndex        =   3
            Top             =   360
            Width           =   2055
         End
      End
      Begin FPSpread.vaSpread sprCopyUser 
         Height          =   3135
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   5895
         _Version        =   196608
         _ExtentX        =   10398
         _ExtentY        =   5530
         _StockProps     =   64
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxCols         =   3
         MaxRows         =   1
         ScrollBars      =   2
         SpreadDesigner  =   "frmCopyUser.frx":030A
         VisibleCols     =   3
      End
   End
End
Attribute VB_Name = "frmCopyUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_UserRecSet As ADODB.Recordset
Private m_OK As Boolean
Private m_UserID As String
Private m_CopyGeneralPerm As Boolean
Private m_CopyTimeCardPerm As Boolean
Private m_CopyEmployeeMap As Boolean
Private m_CopyDepartmentMap As Boolean
Private m_CopyTimeCardProfile As Boolean


Public Property Get OK() As Variant

    OK = m_OK
    
End Property

Public Property Get UserID() As Variant

    UserID = m_UserID
    
End Property

Public Property Get CopyGeneralPerm() As Variant

    CopyGeneralPerm = m_CopyGeneralPerm
    
End Property

Public Property Get CopyTimeCardPerm() As Variant

    CopyTimeCardPerm = m_CopyTimeCardPerm
    
End Property

Public Property Get CopyEmployeeMap() As Variant

    CopyEmployeeMap = m_CopyEmployeeMap
    
End Property

Public Property Get CopyDepartmentMap() As Variant

    CopyDepartmentMap = m_CopyDepartmentMap
    
End Property

Public Property Get CopyTimeCardProfile() As Variant

    CopyTimeCardProfile = m_CopyTimeCardProfile
    
End Property

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue
    
End Property

Public Sub FillUserSPR()

    With sprCopyUser
        
        m_UserRecSet.MoveFirst
        
        .Row = 0
        .Col = -1
        .FontBold = True
        .OperationMode = OperationModeSingle

        .MaxRows = 0
        
        Do While Not m_UserRecSet.EOF
        

            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            
            .Col = 1
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Lock = True
            .Text = Trim(m_UserRecSet!Lastname)
            
            .Col = 2
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Lock = True
            .Text = Trim(m_UserRecSet!FirstName)
            
            .Col = 3
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Lock = True
            .Text = Trim(m_UserRecSet!id)
            
            m_UserRecSet.MoveNext
                    
        Loop
        
        .BlockMode = True
        .Col = 1
        .col2 = 3
        .Row = 1
        .Row2 = .MaxRows
        .BackColor = &HE0E0E0
        .BlockMode = False

    End With
    

    frProfile.Visible = False


End Sub

Private Sub chkTimeCardPerm_Click()

    If chkTimeCardPerm.Value = 1 Then
        frProfile.Visible = True
    Else
        frProfile.Visible = False
    End If
    
End Sub

Private Sub cmdCancel_Click()

    m_OK = False
    
    Me.Hide
    
End Sub

Private Sub cmdOK_Click()

    m_OK = True
    
    sprCopyUser.Row = sprCopyUser.SelBlockRow
    sprCopyUser.Col = 3
    m_UserID = sprCopyUser.Text
    
    m_CopyGeneralPerm = chkGeneralPerm
    m_CopyTimeCardPerm = chkTimeCardPerm
    m_CopyEmployeeMap = chkEmployeeMap
    m_CopyDepartmentMap = chkDepartmentMap
    m_CopyTimeCardProfile = chkTimeCardProfile
    
    Me.Hide
    
End Sub


Public Sub StartProc()

    m_CopyGeneralPerm = False
    m_CopyTimeCardPerm = False
    m_CopyEmployeeMap = False
    m_CopyDepartmentMap = False
    m_CopyTimeCardProfile = False
    
    chkGeneralPerm = 0
    chkTimeCardPerm = 0
    chkEmployeeMap = 0
    chkDepartmentMap = 0
    chkTimeCardProfile = 0

End Sub
