VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl ucFutureEventWiz 
   ClientHeight    =   6690
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8835
   ScaleHeight     =   6690
   ScaleWidth      =   8835
   Begin VB.Frame frDate 
      Caption         =   "Date Range"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4935
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   6975
      Begin VB.Frame Frame5 
         Height          =   735
         Left            =   1320
         TabIndex        =   43
         Top             =   1200
         Width           =   4812
         Begin MSComCtl2.DTPicker DTStart 
            Height          =   255
            Left            =   960
            TabIndex        =   44
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   63438849
            CurrentDate     =   39149
         End
         Begin MSComCtl2.DTPicker DTEnd 
            Height          =   255
            Left            =   3120
            TabIndex        =   45
            Top             =   240
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   450
            _Version        =   393216
            Format          =   63438849
            CurrentDate     =   39149
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Start Date"
            Height          =   192
            Index           =   0
            Left            =   120
            TabIndex        =   47
            Top             =   240
            Width           =   720
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "End Date:"
            Height          =   192
            Index           =   1
            Left            =   2400
            TabIndex        =   46
            Top             =   240
            Width           =   720
         End
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select the date range"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2475
         TabIndex        =   10
         Top             =   480
         Width           =   2265
      End
   End
   Begin VB.Frame frEmployee 
      Caption         =   "Employee Selecter"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4935
      Left            =   120
      TabIndex        =   13
      Top             =   960
      Visible         =   0   'False
      Width           =   6975
      Begin VB.Frame Frame1 
         Caption         =   "Filter"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   480
         TabIndex        =   20
         Top             =   360
         Width           =   6015
         Begin VB.OptionButton opActive 
            Caption         =   "Active Only"
            Height          =   255
            Left            =   3480
            TabIndex        =   24
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton opAll 
            Caption         =   "All"
            Height          =   255
            Left            =   3480
            TabIndex        =   23
            Top             =   840
            Width           =   975
         End
         Begin VB.ComboBox cboAttribute 
            Height          =   315
            ItemData        =   "ucFutureEventWiz.ctx":0000
            Left            =   360
            List            =   "ucFutureEventWiz.ctx":0010
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   360
            Width           =   2055
         End
         Begin VB.ComboBox cboValue 
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   840
            Width           =   2055
         End
      End
      Begin VB.CommandButton cmdAddEmp 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   3000
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllEmp 
         Caption         =   "All >>"
         Height          =   375
         Left            =   3000
         TabIndex        =   17
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveEmp 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   3000
         TabIndex        =   16
         Top             =   3600
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllEmp 
         Caption         =   "<< All"
         Height          =   375
         Left            =   3000
         TabIndex        =   15
         Top             =   4080
         Width           =   975
      End
      Begin ComctlLib.ListView LVEmpSource 
         Height          =   2775
         Left            =   480
         TabIndex        =   14
         Top             =   2040
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Employee"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Badge"
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView LVEmpTarget 
         Height          =   2775
         Left            =   4320
         TabIndex        =   19
         Top             =   2040
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Employee"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Badge"
            Object.Width           =   2540
         EndProperty
      End
   End
   Begin VB.Frame frSummary 
      Caption         =   "Summary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4935
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Visible         =   0   'False
      Width           =   6975
      Begin VB.TextBox txtSummaryShifts 
         BackColor       =   &H80000000&
         Height          =   315
         Left            =   4200
         TabIndex        =   41
         Top             =   2160
         Width           =   2055
      End
      Begin VB.CheckBox chkOverrideSchedule 
         Alignment       =   1  'Right Justify
         Caption         =   "Override System Events"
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
         Left            =   3240
         TabIndex        =   32
         Top             =   3720
         Width           =   2655
      End
      Begin VB.TextBox txtSummaryTime 
         BackColor       =   &H80000000&
         Height          =   315
         Left            =   4200
         TabIndex        =   28
         Top             =   3240
         Width           =   1455
      End
      Begin VB.TextBox txtSummaryPayCode 
         BackColor       =   &H80000000&
         Height          =   315
         Left            =   4200
         TabIndex        =   27
         Top             =   2880
         Width           =   2055
      End
      Begin VB.TextBox txtSummaryDept 
         BackColor       =   &H80000000&
         Height          =   315
         Left            =   4200
         TabIndex        =   26
         Top             =   2520
         Width           =   2055
      End
      Begin VB.TextBox txtSumStopdate 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   4200
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtSumStartdate 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   4200
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   1320
         Width           =   1215
      End
      Begin ComctlLib.ListView LVSummary 
         Height          =   2775
         Left            =   600
         TabIndex        =   6
         Top             =   1200
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483648
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Employees"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Card No."
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView LVDeptSummary 
         Height          =   2775
         Left            =   600
         TabIndex        =   5
         Top             =   1200
         Visible         =   0   'False
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   12632256
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   1
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Departments"
            Object.Width           =   5292
         EndProperty
      End
      Begin VB.Label lblSummaryShift 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Shift:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3600
         TabIndex        =   42
         Top             =   2160
         Width           =   465
      End
      Begin VB.Label lblSummaryDept 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Department:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3120
         TabIndex        =   31
         Top             =   2520
         Width           =   1050
      End
      Begin VB.Label lblSummaryPayCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Pay Code:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3240
         TabIndex        =   30
         Top             =   2880
         Width           =   885
      End
      Begin VB.Label lblSummaryTime 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Time:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3600
         TabIndex        =   29
         Top             =   3240
         Width           =   480
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   3120
         TabIndex        =   11
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Start Date:"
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
         Left            =   3120
         TabIndex        =   9
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Summary of parameter selections"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1860
         TabIndex        =   12
         Top             =   480
         Width           =   3495
      End
   End
   Begin VB.Frame fraShiftDeptPaycode 
      Caption         =   "Pay Code/Department/Time"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   120
      TabIndex        =   25
      Top             =   360
      Width           =   3735
      Begin VB.ComboBox cmbShifts 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   600
         Width           =   3135
      End
      Begin VB.Frame fraDeptPayCode 
         Height          =   2655
         Left            =   240
         TabIndex        =   33
         Top             =   1080
         Width           =   3135
         Begin VB.ComboBox cmbDepartment 
            Height          =   315
            Left            =   240
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   600
            Width           =   2535
         End
         Begin VB.ComboBox cmbPaycode 
            Height          =   315
            Left            =   240
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   1440
            Width           =   2535
         End
         Begin MSMask.MaskEdBox mskTime 
            Height          =   315
            Left            =   840
            TabIndex        =   36
            Top             =   2160
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   " "
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Department"
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   39
            Top             =   360
            Width           =   825
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Pay Code"
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   38
            Top             =   1200
            Width           =   690
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Hours:"
            Height          =   195
            Index           =   2
            Left            =   240
            TabIndex        =   37
            Top             =   2160
            Width           =   465
         End
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   375
      Left            =   4920
      TabIndex        =   3
      Top             =   5280
      Width           =   975
   End
   Begin VB.CommandButton cmdFinish 
      Caption         =   "Finish"
      Enabled         =   0   'False
      Height          =   375
      Left            =   5880
      TabIndex        =   1
      Top             =   5280
      Width           =   975
   End
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "< Previous"
      Enabled         =   0   'False
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   5280
      Width           =   975
   End
   Begin ComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   4920
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   1
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ucFutureEventWiz.ctx":0049
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ucFutureEventWiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private stepCounter As Integer
Private m_WhereClause As String
Private m_BadgeWhereClause As String
Private m_StartDate As String
Private m_EndDate As String
Private m_WizMode As Integer
Private sState As String
Private sPayCode As String
Private sDeptId As String
Private iTime As Integer
Private msValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private miIndex As Integer

Private m_Utility As cUtility
Private m_colValueId As Collection
Private m_colSourceId As Collection
Private m_RuleSet As cRulesets
Private m_TempEmployeeRecSet  As ADODB.Recordset
Private m_EmployeeRecSet  As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset
Private m_ShiftRecSet As ADODB.Recordset
Private m_WorkPeriodRecSet As ADODB.Recordset
Private m_FutureEventRecSet As ADODB.Recordset
Private m_LockOutDate As String
Private m_DeptMapWhereStr As String
Private m_OveragePTO As Integer


Private m_PTOCodes As Collection
Private m_PerCodes As Collection
Private m_SickCodes As Collection
Private m_UPTOCodes As Collection


Private Const cFutEventMode As Integer = 1
Private Const cSchedOverrideMode As Integer = 2


Public Sub OpenDynasets(UserID As String, userType As Integer) 'uses Join SQL
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OPENDYNASETS_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    Screen.MousePointer = 13
    
    Set m_TempEmployeeRecSet = Nothing
    Set m_TempEmployeeRecSet = New ADODB.Recordset
    
    m_TempEmployeeRecSet.CursorLocation = adUseClient
    m_TempEmployeeRecSet.LockType = adLockOptimistic
    m_TempEmployeeRecSet.CursorType = adOpenKeyset
    
    If gApp.UserObject.Enable_DeptSel Then
    
        SQLStr = "Select * from " & gApp.Database.Identifier & ""
        SQLStr = SQLStr & "EMPLOYEE t "
        SQLStr = SQLStr & m_DeptMapWhereStr
    
    Else
    
        SQLStr = "Select * from " & gApp.Database.Identifier & ""
        SQLStr = SQLStr & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
        SQLStr = SQLStr & "where USER_EMPLOYEE_MAP.Users_ID='" & gApp.UserID & "' "
        SQLStr = SQLStr & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "
         
    End If
        
    AddValueFilter
    
    SQLStr = SQLStr & msValueFilter
    
    m_TempEmployeeRecSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_TempEmployeeRecSet.RecordCount
    
    If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then
        MsgBox "There are no employees in this grouping.         ", vbInformation
    End If

    InitListboxes
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OPENDYNASETS_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|OpenDynasets"
    
End Sub
Public Sub InitListboxes()

Dim tempitem As listitem
    
    stepCounter = 1
    ShowPanel
    
    '
    ' load employees into employee list box
    '
    
    FillEmployeeList
    
End Sub


Public Sub PopCombos()

Dim i As Integer

    If m_WizMode = cFutEventMode Then
    
        ' Fill Department combo
            
        cmbDepartment.Clear
        
        cmbDepartment.AddItem "* System Default *"
        If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
    
            m_DeptRecSet.MoveFirst
            
            For i = 1 To m_DeptRecSet.RecordCount
                cmbDepartment.AddItem Trim(m_DeptRecSet!Description)
                m_DeptRecSet.MoveNext
            Next i
            
        End If

        ' Fill paycode combo

        cmbPaycode.Clear
        
        cmbPaycode.AddItem "* System Default *"
        If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
        
            m_PayCodeRecSet.MoveFirst
            
            For i = 1 To m_PayCodeRecSet.RecordCount
                cmbPaycode.AddItem Trim(m_PayCodeRecSet!Description)
                m_PayCodeRecSet.MoveNext
            Next
            
        End If
    
    Else
    
        ' Fill shifts combo
        
        cmbShifts.Clear
        
        'cmbShifts.AddItem "* Use Department - Paycode Settings *"
        If Not (m_ShiftRecSet.EOF And m_ShiftRecSet.BOF) Then
        
            m_ShiftRecSet.MoveFirst
            
            For i = 1 To m_ShiftRecSet.RecordCount
                cmbShifts.AddItem Trim(m_ShiftRecSet!Description)
                m_ShiftRecSet.MoveNext
            Next
            
        End If
        
    End If
    
    

End Sub
Public Function InsertNonScheduledSlot(Badge As String, Pay_Date As String, _
                                PayCode As String, mins As Integer, _
                                State As String, OverTime_PayCode As String, _
                                DoubleTime_Paycode As String, Dept As String, Cost_Center As String, AttCode As Integer) As Boolean
  
Dim Insertsql As String

    On Error GoTo InsertSlot_ERROR

    Insertsql = "Insert Into " + gApp.Database.Identifier + ""
    Insertsql = Insertsql + "DAY_HOUR_EMPLOYEE (Badge,Pay_Date,Paycode,Clock_Hours,"
    Insertsql = Insertsql + "AO_Hours,AO_Approval,Pay_Hours, Pay_Approval,State,"
    Insertsql = Insertsql + "Payroll_Processed,Dept_ID,System_In,System_Out,"
    Insertsql = Insertsql + "Paycode_Sort_Order,Init_Paycode,Init_OT_Paycode,"
    Insertsql = Insertsql + "Init_DT_Paycode,SystemGen,Working,TransID, Act_In_Diff,"
    Insertsql = Insertsql + "Act_Out_Diff,Pay_In_Diff,Pay_Out_Diff,Cost_Center,Att_Code,Job_Code,"
    Insertsql = Insertsql + "userid,datechange,timechange,actiontype)"
    Insertsql = Insertsql + " Values('" + Trim(Badge) + "',"
    Insertsql = Insertsql + "'" + Pay_Date + "',"
    Insertsql = Insertsql + "'" + PayCode + "',"
    Insertsql = Insertsql + CStr(mins) + "," + CStr(mins) + ",0," + CStr(mins) + ",0,"
    Insertsql = Insertsql + "'" + State + "',"
    Insertsql = Insertsql + "0,"
    Insertsql = Insertsql + "'" + Dept + "',"
    Insertsql = Insertsql + "0,0,0,"
    Insertsql = Insertsql + "'" + PayCode + "',"
    Insertsql = Insertsql + "'" + OverTime_PayCode + "',"
    Insertsql = Insertsql + "'" + DoubleTime_Paycode + "',1,0,0,0,0,0,0,'" + Cost_Center + "'," + CStr(AttCode) + ",'dft',"
    
    '***Audit Trail Info***
    Insertsql = Insertsql & "'" & Trim(gApp.UserID) & "',"
    Insertsql = Insertsql & "'" & Trim(Format(Date, "mm/dd/yyyy")) & "',"
    Insertsql = Insertsql & "'" & Trim(Format(Time, "hh:mm AMPM")) & "',"
    If m_WizMode = cSchedOverrideMode Then
        Insertsql = Insertsql & "'Insert from Override System Events')"
    Else
        Insertsql = Insertsql & "'Insert from Future Event')"
    End If

    gApp.Database.ADOConnection.Execute Insertsql
    InsertNonScheduledSlot = True
    Exit Function

InsertSlot_ERROR:

gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|InsertNonScheduledSlot"
    InsertNonScheduledSlot = False

End Function

Public Function InsertFutureEventOverride(sBadge As String, sDate As String, sDepartment As String, sPayCode As String, ShiftID As Long, Hours As Integer, UseShift As Boolean, OverRide As Integer)

Dim Insertsql As String

    On Error GoTo InsertOR_ERROR
    
    m_FutureEventRecSet.AddNew
    
    m_FutureEventRecSet!Event_Date = sDate
    m_FutureEventRecSet!Badge = sBadge
    m_FutureEventRecSet!Hours = Hours
    m_FutureEventRecSet!OverRide = OverRide
    
    If Not UseShift Then
        m_FutureEventRecSet!Shift_ID = Null
    Else
        m_FutureEventRecSet!Shift_ID = ShiftID
    End If
    
    If sDepartment = "" Then
        m_FutureEventRecSet!Department = Null
    Else
        m_FutureEventRecSet!Department = sDepartment
    End If
    
    If sPayCode = "" Then
        m_FutureEventRecSet!PayCode = Null
    Else
        m_FutureEventRecSet!PayCode = sPayCode
    End If
    
    m_FutureEventRecSet.Update
        

    InsertFutureEventOverride = True
    Exit Function

InsertOR_ERROR:

gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|InsertFutureEventOverride"
    InsertFutureEventOverride = False

End Function

Public Function DeleteDayHourEmployee(sBadge As String, sDate As String)

Dim Insertsql As String
Dim sMsg As String

    On Error GoTo DeleteDHE_ERROR
    
    Insertsql = "delete " + gApp.Database.Identifier + ""
    Insertsql = Insertsql + " DAY_HOUR_EMPLOYEE where"
    Insertsql = Insertsql + " badge = '" + sBadge + "' and"
    Insertsql = Insertsql + " pay_date = '" + sDate + "' and"
    Insertsql = Insertsql + " (systemgen = 2 or"
    Insertsql = Insertsql + " systemgen = 1)"
    
    gApp.Database.ADOConnection.Execute Insertsql
    DeleteDayHourEmployee = True
  
    Exit Function

DeleteDHE_ERROR:

gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|DeleteDayHourEmployee"
    DeleteDayHourEmployee = False

End Function

Public Sub CreateSlot()

Dim stempPayCode As String
Dim stempDeptId As String
Dim stempBadge As String
Dim sState As String
Dim iDateRangeDiff As Integer
Dim iDay As Integer
Dim sSlotdate As String
Dim bUsePayCodeDefault As Boolean
Dim bUseDeptIdDefault As Boolean
'
' general info varibles
'
Dim PayCode As String
Dim MaxShiftMins As Integer
Dim Punchmargin As Integer
Dim Max_Time_Off_Clock As Integer
Dim Punch_Filter As Integer
'
' overtime varibles
'
Dim OverTime_PayCode As String
Dim Weekly_Overtime As Boolean
Dim Weekly_Hour_Overtime_Cutoff As Integer
Dim Daily_Overtime As Boolean
Dim Daily_Hour_Overtime_Cutoff As Integer
Dim DoubleTime_Paycode As String
Dim Weekly_Doubletime As Boolean
Dim Weekly_Hour_Doubletime_Cutoff As Integer
Dim Daily_Doubletime As Boolean
Dim Daily_Hour_Doubletime_Cutoff As Integer
Dim startDay As Integer
Dim Cal_OT As Boolean
Dim sCost_Center As String
Dim iAttCode As Integer

Dim tempitem As listitem

    If cmbPaycode.ListIndex <> 0 Then 'Paycode
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbPaycode.ListIndex - 1
        stempPayCode = Trim(m_PayCodeRecSet!PayCode)
    Else
        bUsePayCodeDefault = True
    End If

    If cmbDepartment.ListIndex <> 0 Then 'Department
        m_DeptRecSet.MoveFirst
        m_DeptRecSet.Move cmbDepartment.ListIndex - 1
        stempDeptId = Trim(m_DeptRecSet!Dept_ID)
    Else
        bUseDeptIdDefault = True
    End If

    iDateRangeDiff = DateDiff("d", m_StartDate, m_EndDate)
    
    iTime = m_Utility.ConvertTimetoMinutes(CStr(mskTime.Text))
    
    For Each tempitem In LVSummary.listItems
    
        stempBadge = tempitem.SubItems(1)
        
        m_RuleSet.SetEmployeeRecSetTobadge stempBadge
        m_RuleSet.GetGeneralInfo PayCode, MaxShiftMins, Punchmargin, Max_Time_Off_Clock, Punch_Filter
        m_RuleSet.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT

        If bUsePayCodeDefault Then
            stempPayCode = PayCode
        End If

        '
        ' check if paycode is pto paycode
        '
        If Not CheckPTOBalance(stempBadge, stempPayCode, iDateRangeDiff + 1, iTime) Then
            Exit Sub
        End If
        
        '
        ' check if paycode is upto paycode
        '
        If Not CheckUPTOBalance(stempBadge, stempPayCode, iDateRangeDiff + 1, iTime) Then
            Exit Sub
        End If


        
        For iDay = 0 To iDateRangeDiff
        

            sSlotdate = Format(DateAdd("d", iDay, m_StartDate), "yyyy/mm/dd")
            
            If bUseDeptIdDefault Then
                stempDeptId = m_EmployeeRecSet!Dept_ID
            End If
            
            
            sState = m_EmployeeRecSet!State
            sCost_Center = m_EmployeeRecSet!CostCenter_ID
            iAttCode = m_RuleSet.GetDefaultAttCode()
            
            
            If chkOverrideSchedule.Value Then
                InsertFutureEventOverride stempBadge, sSlotdate, stempDeptId, stempPayCode, 0, iTime, False, chkOverrideSchedule.Value
            End If
            
            
            If chkOverrideSchedule.Value Then
                DeleteDayHourEmployee stempBadge, sSlotdate
            End If
            
            InsertNonScheduledSlot stempBadge, sSlotdate, stempPayCode, iTime, _
                                    sState, OverTime_PayCode, DoubleTime_Paycode, stempDeptId, sCost_Center, iAttCode
                                    
            
        Next iDay
         
    Next tempitem

End Sub


Public Sub GenWhereClause()
Dim badgeStr As String
Dim whereStr As String
Dim i As Integer

On Error GoTo LocalErr:
    
    '
    ' build where statment
    '
    whereStr = " where ltrim(T.Pay_Date)>='" + Format(m_StartDate, "mm/dd/yy") + "' and ltrim(T.Pay_Date)<='" + Format(m_EndDate, "mm/dd/yy") + "'"
    
    badgeStr = "("
    
    For i = 1 To LVSummary.listItems.Count
        badgeStr = badgeStr + " T.Badge='" + LVSummary.listItems(i).SubItems(1) + "'"
        If i = LVSummary.listItems.Count Then Exit For
        badgeStr = badgeStr + " OR "
    Next i
    
    badgeStr = badgeStr + ")"
    
    m_BadgeWhereClause = badgeStr
    m_WhereClause = whereStr + " AND " + badgeStr
    
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|GenWhereClause"

End Sub


Public Sub AddValueFilter()

Dim temp As String

On Local Error GoTo LocalErr:

    Select Case msValue
    
        Case "ALL"
        
            msValueFilter = ""
            
        Case "EMP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " and employee_class = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"
            
        Case "DEP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " and dept_id = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"
    
        Case "ATT" '@@ Attendance Officer Filter.
        
            temp = m_colValueId.Count
            temp = Trim(m_colValueId.item(cboValue.ListIndex + 1))
            
            Set User_Emp_MapRecSet = Nothing
            Set User_Emp_MapRecSet = New ADODB.Recordset
            
            With User_Emp_MapRecSet
            
                .CursorLocation = adUseClient
                .Open "select * from " & gApp.Database.Identifier & "user_Employee_Map where users_id = '" & temp & "'", gApp.Database.ADOConnection, adOpenDynamic, adLockOptimistic
                
                If .EOF And .BOF Then
                    msValueFilter = ""
                    Exit Sub
                End If
            
                .MoveFirst
                
                msValueFilter = " and badge in ("
                
                Do While Not .EOF
                
                    msValueFilter = msValueFilter & "'" & Trim(.Fields("employee_id")) & "', "
                
                    .MoveNext
                Loop
                
                msValueFilter = Left(msValueFilter, Len(msValueFilter) - 2) & ")"
                
            End With
        
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|AddValueFilter"

End Sub
Private Sub cboAttribute_Click()

Dim sSql As String
Dim userType As Integer

On Error GoTo LocalErr:
    
    Select Case UCase(Trim(cboAttribute.Text))
    
        Case "ALL"
            
            cboValue.Clear
            msValue = "ALL"
            
            If gApp.UserObject.AttOfficer Then
                userType = 0
            ElseIf gApp.UserObject.PayOfficer Then
                userType = 1
            Else
                userType = 2
            End If
            
            cboValue.Enabled = False
            
            OpenDynasets gApp.UserObject.UserID, userType
    
        Case "EMPLOYEE CLASS"
            
            sSql = "select description, employeeclass_id from " & gApp.Database.Identifier & "EMPLOYEECLASSES order by description"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "EMP"
    
            cboValue.ListIndex = 0
            
        Case "DEPARTMENT"
    
            sSql = "select description, dept_id from " & gApp.Database.Identifier & "DEPARTMENT order by description"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "DEP"
        
            cboValue.ListIndex = 0
            
        Case "ATTENDANCE OFFICER"
        
            sSql = "select lastname, firstname, id from " & gApp.Database.Identifier & "users "
            sSql = sSql & " where attofficer = '1'"
            sSql = sSql & "order by lastname"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxTwoFields sSql, cboValue
            
            ValueComboToggle
            
            msValue = "ATT"
        
            cboValue.ListIndex = 0
            
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|cboAttribute|Click"
    
End Sub

Private Sub cboValue_Click()

Dim userType As Integer

On Error GoTo LocalErr:

    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    OpenDynasets gApp.UserObject.UserID, userType
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|cboValue|Click"

End Sub

Public Sub ValueComboToggle()

If mbFoundSome Then
    cboValue.Enabled = True
Else
    cboValue.Enabled = False
End If

End Sub

Private Sub cmbShifts_Click()

    If cmbShifts.ListIndex <> 0 Then
        cmbDepartment.Enabled = False
        cmbPaycode.Enabled = False
        mskTime.Enabled = False
    Else
        cmbDepartment.Enabled = True
        cmbPaycode.Enabled = True
        mskTime.Enabled = True
    End If

End Sub


Private Sub cmdFinish_Click()

Dim sMsg As String

    On Error GoTo cmdFinish_Click_ERROR

    Screen.MousePointer = 13
    
    If Not CheckTimePeriod(m_StartDate) Then
        Screen.MousePointer = 0
        MsgBox "You are entering a date range that is locked.", vbInformation
        Exit Sub
    End If
        
    
    If chkOverrideSchedule Then
    
        sMsg = "This action will overwrite ALL system generated events! "
        sMsg = sMsg & "If you understand the consequences of this action and wish to "
        sMsg = sMsg & "continue hit Ok. If you're unsure of what will happen, contact "
        sMsg = sMsg & "your Time and Attendance administrator and click Cancel."
    
        If MsgBox(sMsg, vbOKCancel, "Future Event/Override System Events") = vbCancel Then
        
            Exit Sub
            
        End If
        
    End If
    
    If cmbShifts.ListIndex = -1 Then
        GenWhereClause
        CreateSlot
    Else
        CreateShiftSlots
    End If

    Screen.MousePointer = 0
    Parent.Hide
    
    Exit Sub
    
cmdFinish_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|cmdFinish_Click"

    
End Sub

Private Sub cmdNext_Click()

    stepCounter = stepCounter + 1
    ShowPanel
                
End Sub

Private Sub cmdPrevious_Click()

    stepCounter = stepCounter - 1
    ShowPanel

End Sub



Public Function CheckTarget(sSourceId As String) As Boolean

Dim sTargetItem As listitem
Dim temp1 As String
Dim temp2 As String

CheckTarget = False

If LVEmpTarget.listItems.Count <> 0 Then

    For Each sTargetItem In LVEmpTarget.listItems

        temp1 = sTargetItem.Tag
        temp2 = sSourceId
        
        If sSourceId = sTargetItem.Tag Then
            
            CheckTarget = True
            
        End If
        
    Next sTargetItem
    
End If

End Function

Private Sub cmdAddEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

For Each tempitem In LVEmpSource.listItems

    If tempitem.Selected Then

        If CheckTarget(tempitem.Tag) = False Then
            Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
        End If
        
    End If
    
Next tempitem

For i = LVEmpSource.listItems.Count To 1 Step -1
    
    If LVEmpSource.listItems(i).Selected Then
        LVEmpSource.listItems.Remove i
    End If
    
Next i

End Sub

Private Sub cmdAddAllEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

 For Each tempitem In LVEmpSource.listItems
 
    If CheckTarget(tempitem.Tag) = False Then
    
        Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    End If
     
 Next tempitem
 
For i = LVEmpSource.listItems.Count To 1 Step -1
 
    LVEmpSource.listItems.Remove i
        
Next i

End Sub

Public Function CheckLVSourceList(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim i As Integer
Dim temp1 As String
Dim temp2 As String

CheckLVSourceList = False

If LVEmpSource.listItems.Count <> 0 Then

    For i = 1 To LVEmpSource.listItems.Count
    
        temp1 = LVEmpSource.listItems(i).Tag
        temp2 = sTargetId
        
        If sTargetId = LVEmpSource.listItems(i).Tag Then
        
            CheckLVSourceList = True
            Exit Function
            
        End If

    Next i
    
End If

End Function
Public Function CheckLVSourceColl(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim temp1 As String
Dim temp2 As String

CheckLVSourceColl = False

    For Each sSourceId In m_colSourceId
    
        temp1 = sSourceId
        temp2 = sTargetId
        
        If sTargetId = sSourceId Then
            
            CheckLVSourceColl = True
            Exit Function
            
        End If
            
    Next sSourceId

End Function

Private Sub cmdRemoveEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

For Each tempitem In LVEmpTarget.listItems

    If tempitem.Selected Then
    
        If CheckLVSourceColl(tempitem.Tag) = True Then
            If CheckLVSourceList(tempitem.Tag) = False Then
                Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
                tempitem2.SubItems(1) = tempitem.SubItems(1)
                tempitem2.Tag = tempitem.Tag
            End If
        End If
        
    End If
    
Next tempitem

For i = LVEmpTarget.listItems.Count To 1 Step -1

    If LVEmpTarget.listItems(i).Selected Then
        LVEmpTarget.listItems.Remove i
    End If
    
Next i


End Sub

Private Sub cmdRemoveAllEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

For Each tempitem In LVEmpTarget.listItems

If CheckLVSourceColl(tempitem.Tag) = True Then

    If CheckLVSourceList(tempitem.Tag) = False Then
    
        Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.Tag = tempitem.Tag
        tempitem2.SubItems(1) = tempitem.SubItems(1)

    End If
    
End If

Next tempitem

For i = LVEmpTarget.listItems.Count To 1 Step -1
        
    LVEmpTarget.listItems.Remove i
    
Next i

End Sub


Private Sub DTEnd_Change()

    m_EndDate = DTEnd.Value
    
End Sub


Private Sub DTStart_Change()

    m_StartDate = DTStart.Value

End Sub

Private Sub LVEmpSource_DblClick()
'
' add item to target
'
cmdAddEmp_Click
    
End Sub

Private Sub LVEmpTarget_DblClick()
'
' add item to target
'
cmdRemoveEmp_Click

End Sub

Private Sub mskTime_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskTime.Text
    
    st = mskTime.Text
    If Mid(mskTime.Text, 4, 1) <> " " Then
        If CInt(Mid(mskTime.Text, 4, 1)) >= 6 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskTime.Text = st
            Beep
        End If
    End If
    
End Sub

Private Sub opActive_Click()
    FillEmployeeList
End Sub

Private Sub opAll_Click()
    FillEmployeeList
End Sub

Public Sub StartProc()

    msValue = "ALL"
    cboAttribute.ListIndex = 0
    cboValue.Enabled = False
    chkOverrideSchedule = 1
    
    If m_WizMode = cSchedOverrideMode Then
        OpenDynasetsMappedShifts gApp.UserID
    End If
    
    OpenFutureEventRecSet
    
    PopCombos
    
    If m_WizMode = cSchedOverrideMode Then
        cmbShifts.Visible = True
        fraDeptPayCode.Visible = False
        fraDeptPayCode.Top = 1080
        fraShiftDeptPaycode.Height = 1335
        fraShiftDeptPaycode.Caption = "Shift"
        cmbShifts.ListIndex = -1
    Else
        cmbShifts.Visible = False
        fraDeptPayCode.Visible = True
        fraDeptPayCode.Top = 360
        fraShiftDeptPaycode.Height = 3255
        fraShiftDeptPaycode.Caption = "Department/PayCode"
        cmbDepartment.ListIndex = 0
        cmbPaycode.ListIndex = 0
    End If

    

End Sub

Private Sub UserControl_Initialize()

Dim tempitem As listitem

    Set m_RuleSet = New cRulesets
    Set m_Utility = New cUtility
    
    mskTime.Text = "08:00"
    
    frEmployee.Top = 10
    frEmployee.Left = 10
    frDate.Top = 10
    frDate.Left = 10
    frSummary.Top = 10
    frSummary.Left = 10
    fraShiftDeptPaycode.Top = 400
    fraShiftDeptPaycode.Left = 1700
    
    DTStart.Value = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    DTEnd.Value = Format(Date$, "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    m_EndDate = Format(Date$, "mm/dd/yyyy")
    stepCounter = 1
    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection
    
End Sub
Public Sub OpenDynasetsMappedShifts(UserID As String)
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer
Dim User_Shift_Map As ADODB.Recordset


On Error GoTo OpenDynasetsMappedShifts_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    
    Set User_Shift_Map = Nothing
    Set User_Shift_Map = New ADODB.Recordset
    
    User_Shift_Map.CursorLocation = adUseClient
    User_Shift_Map.LockType = adLockOptimistic
    User_Shift_Map.CursorType = adOpenKeyset
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "User_Shift_Map "
    SQLStr = SQLStr & "where Users_ID='" & gApp.UserID & "'"
    
    User_Shift_Map.Open SQLStr, gApp.Database.ADOConnection
    whereStr = "where ("
    
    If Not (User_Shift_Map.EOF And User_Shift_Map.BOF) Then
        User_Shift_Map.MoveFirst
        Do While True
            whereStr = whereStr + " T.id= " & User_Shift_Map!shifts_ID & ""
            User_Shift_Map.MoveNext
            If User_Shift_Map.EOF Then Exit Do
            whereStr = whereStr + " OR "
        Loop
    Else
        whereStr = whereStr + " 1=2"
    End If
    
    whereStr = whereStr + ")"
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "SHIFTS T " & whereStr
    Set m_ShiftRecSet = New ADODB.Recordset
    
    m_ShiftRecSet.Open SQLStr, gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
    Exit Sub
    
OpenDynasetsMappedShifts_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|OpenDynasetsMappedShifts"
    
End Sub


Public Property Get WhereClause() As Variant

    WhereClause = m_WhereClause
    
End Property

Public Sub ShowPanel()

Select Case stepCounter

    Case 1 'employee frame
        
        frEmployee.Visible = True
        fraShiftDeptPaycode.Visible = False
        frDate.Visible = False
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = False
        cmdFinish.Enabled = False
        
    Case 2 'date frame
        
        If LVEmpTarget.listItems.Count = 0 Then
            MsgBox "You must select an employee.", vbInformation
            stepCounter = stepCounter - 1
            Exit Sub
        End If
        
        frEmployee.Visible = False
        fraShiftDeptPaycode.Visible = False
        frDate.Visible = True
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = False
        
    Case 3 'Dept/Pay Code frame
        
        frEmployee.Visible = False
        frSummary.Visible = False
        fraShiftDeptPaycode.Visible = True
        frDate.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = False
        
    Case 4 'summary frame
        
        If m_WizMode = 2 And cmbShifts.ListIndex = -1 Then
            MsgBox "A Shift must be selected for Override System Events"
            stepCounter = 3
        Else
            FillSummaryPanel
            frEmployee.Visible = False
            frSummary.Visible = True
            fraShiftDeptPaycode.Visible = False
            frDate.Visible = False
            cmdNext.Enabled = False
            cmdPrevious.Enabled = True
            cmdFinish.Enabled = True
        End If
        
End Select
    
End Sub

Public Sub FillEmployeeList()

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String

On Error GoTo FILLCUSTOMERLIST_ERROR
    
    LVEmpSource.listItems.Clear
    
    Set m_colSourceId = Nothing
    Set m_colSourceId = New Collection
    
    If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then Exit Sub
    
    Screen.MousePointer = vbHourglass
    
    m_TempEmployeeRecSet.MoveFirst
    
    With LVEmpSource
        
        Do While Not m_TempEmployeeRecSet.EOF
            
            '
            ' fill list box
            '
            
            If opActive.Value Then
            
                If Not m_TempEmployeeRecSet!Inactive Then
                
                    Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + ", " + Trim(m_TempEmployeeRecSet!FirstName))
                    tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                    tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                    sTemp = Trim(m_TempEmployeeRecSet!ID)
                    m_colSourceId.Add sTemp
                    
                End If
            
            Else
            
                Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + ", " + Trim(m_TempEmployeeRecSet!FirstName))
                tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                sTemp = Trim(m_TempEmployeeRecSet!ID)
                m_colSourceId.Add sTemp
            
            End If
            
            m_TempEmployeeRecSet.MoveNext
    
        Loop
    
    End With
    
    Screen.MousePointer = vbDefault

Exit Sub

FILLCUSTOMERLIST_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucFutureEventWiz|FillEmployeeList"
    
End Sub
Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue
    m_RuleSet.EmployeeRecSet = m_EmployeeRecSet

End Property

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue
    m_RuleSet.ConfigRecSet = m_ConfigRecSet

End Property

Public Sub FillSummaryPanel()

Dim tempitem As listitem
Dim tempitem2 As listitem

On Error GoTo LocalErr:

    
    LVSummary.listItems.Clear
    
    For Each tempitem In LVEmpTarget.listItems
    
        Set tempitem2 = LVSummary.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.Tag = tempitem.Tag
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        
    Next tempitem
    
    txtSumStartdate.Text = m_StartDate
    txtSumStopdate.Text = m_EndDate

    Dim temp As Long
    
    temp = cmbShifts.ListIndex
    
    If m_WizMode = 1 Then
        txtSummaryDept = cmbDepartment.Text
        txtSummaryPayCode = cmbPaycode.Text
        txtSummaryTime = mskTime
        txtSummaryShifts.Visible = False
        lblSummaryShift.Visible = False
        chkOverrideSchedule.Top = 3800
    Else
        txtSummaryDept.Visible = False
        txtSummaryPayCode.Visible = False
        txtSummaryTime.Visible = False
        lblSummaryDept.Visible = False
        lblSummaryPayCode.Visible = False
        lblSummaryTime.Visible = False
        chkOverrideSchedule.Top = 2640
        txtSummaryShifts.Text = cmbShifts
    End If
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|FillSummaryPanel"

End Sub

Public Sub ClearLists()

    LVDeptSummary.listItems.Clear
    LVSummary.listItems.Clear
    LVEmpTarget.listItems.Clear
    
End Sub

Public Function PopComboBoxTwoFields(strSQL As String, CmbCtrl As ComboBox) As Boolean

Dim intI As Integer
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String
Dim tempStr As String

On Error GoTo LocalErr:
    
    rsParam.CursorLocation = adUseClient
    rsParam.CursorType = adOpenStatic
    rsParam.LockType = adLockReadOnly
    
    rsParam.Open strSQL, gApp.Database.ADOConnection
    
    CmbCtrl.Clear
    
    If rsParam.BOF = True And rsParam.EOF = True Then
        PopComboBoxTwoFields = False
        mbFoundSome = False
        Exit Function
    End If
    
    mbFoundSome = True
    
    Set m_colValueId = Nothing
    Set m_colValueId = New Collection
    
    rsParam.MoveFirst
    'Fill in the Combo Box AddItem and The ItemData with the Id.
    For intI = 1 To rsParam.RecordCount  'For every record do:
            temp = Trim(rsParam.Fields(0)) & Chr(44) & Chr(32) & Trim(rsParam.Fields(1))
            CmbCtrl.AddItem temp & ""
            tempStr = rsParam.Fields(2)
            m_colValueId.Add tempStr
        rsParam.MoveNext
    Next
    
    PopComboBoxTwoFields = True
    rsParam.Close
    
Exit Function

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|PopComboBoxTwoFields"

End Function
Public Function PopComboBoxOneField(strSQL As String, CmbCtrl As ComboBox) As Boolean

Dim intI As Integer
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String
Dim tempStr As String

On Error GoTo LocalErr:
    
    rsParam.CursorLocation = adUseClient
    rsParam.CursorType = adOpenStatic
    rsParam.LockType = adLockReadOnly
    
    rsParam.Open strSQL, gApp.Database.ADOConnection
    
    CmbCtrl.Clear
    
    If rsParam.BOF = True And rsParam.EOF = True Then
        PopComboBoxOneField = False
        mbFoundSome = False
        Exit Function
    End If
    
    mbFoundSome = True
    
    Set m_colValueId = Nothing
    Set m_colValueId = New Collection
    
    rsParam.MoveFirst
    'Fill in the Combo Box AddItem and The ItemData with the Id.
    For intI = 1 To rsParam.RecordCount  'For every record do:
            CmbCtrl.AddItem Trim(rsParam.Fields(0)) & ""
            tempStr = rsParam.Fields(1)
            m_colValueId.Add tempStr
        rsParam.MoveNext
    Next
    
    Debug.Print m_colValueId.item(1)
    
    PopComboBoxOneField = True
    rsParam.Close
    
Exit Function

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|PopComboBoxOneField"

End Function

Public Property Get StartDate() As Variant

    StartDate = m_StartDate
    
End Property


Public Property Get EndDate() As Variant

    EndDate = m_EndDate
    
End Property

Public Property Get BadgeWhereClause() As String

    BadgeWhereClause = m_BadgeWhereClause
    
End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue

End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue
    
    Set m_PTOCodes = Nothing
    Set m_PTOCodes = New Collection
    
    Set m_UPTOCodes = Nothing
    Set m_UPTOCodes = New Collection


    m_PayCodeRecSet.MoveFirst
    
    Do While Not m_PayCodeRecSet.EOF

        If m_PayCodeRecSet!DecfromPTO Then
            m_PTOCodes.Add m_PayCodeRecSet!PayCode, Trim(m_PayCodeRecSet!PayCode)
        End If
        
        If m_PayCodeRecSet!DecfromUPTO Then
            m_UPTOCodes.Add m_PayCodeRecSet!PayCode, Trim(m_PayCodeRecSet!PayCode)
        End If

                                
        m_PayCodeRecSet.MoveNext

    Loop


End Property
Public Function ISSickCode(Code As String) As Boolean

    On Error GoTo ISPTOCode_ERROR
    
    m_SickCodes.item (Code)
    ISSickCode = True
    Exit Function
    
ISPTOCode_ERROR:
    
    ISSickCode = False

End Function
Public Function ISPerCode(Code As String) As Boolean

    On Error GoTo ISPTOCode_ERROR
    
    m_PerCodes.item (Code)
    ISPerCode = True
    Exit Function
    
ISPTOCode_ERROR:
    
    ISPerCode = False

End Function

Public Function ISPTOCode(Code As String) As Boolean

    On Error GoTo ISPTOCode_ERROR
    
    m_PTOCodes.item (Code)
    ISPTOCode = True
    Exit Function
    
ISPTOCode_ERROR:
    
    ISPTOCode = False

End Function


Public Function ISUPTOCode(Code As String) As Boolean

    On Error GoTo ISUPTOCode_ERROR
    
    m_UPTOCodes.item (Code)
    ISUPTOCode = True
    Exit Function
    
ISUPTOCode_ERROR:
    
    ISUPTOCode = False

End Function


Public Property Let WizMode(ByVal vNewValue As Variant)

    m_WizMode = vNewValue

End Property

Public Function CreateShiftSlot(ShiftID As Long, Badge As String)

Dim State As String
Dim Dept As String
Dim Hours As Integer
Dim start_Day As String
Dim end_Day As String
Dim Scheduled_hours As Integer
Dim Working As Integer
Dim result As Boolean
Dim AddResult As Boolean
Dim iDay As Integer
Dim iDateRangeDiff As Integer
Dim Slotdate As String
Dim sCost_Center As String
Dim iAttCode As Integer


'
' general info variables
'

Dim PayCode As String
Dim MaxShiftMins As Integer
Dim Punchmargin As Integer
Dim Max_Time_Off_Clock As Integer
Dim Punch_Filter As Integer

'
' overtime variables
'

Dim OverTime_PayCode As String
Dim Weekly_Overtime As Boolean
Dim Weekly_Hour_Overtime_Cutoff As Integer
Dim Daily_Overtime As Boolean
Dim Daily_Hour_Overtime_Cutoff As Integer
Dim DoubleTime_Paycode As String
Dim Weekly_Doubletime As Boolean
Dim Weekly_Hour_Doubletime_Cutoff As Integer
Dim Daily_Doubletime As Boolean
Dim Daily_Hour_Doubletime_Cutoff As Integer
Dim startDay As Integer
Dim Cal_OT As Boolean


Dim scheduler As CSchedule


    On Error GoTo CreateScheduledSlots_ERROR
    
    '
    ' fill all default values
    '

    m_RuleSet.SetEmployeeRecSetTobadge Badge
    m_RuleSet.GetGeneralInfo PayCode, MaxShiftMins, Punchmargin, Max_Time_Off_Clock, Punch_Filter
    m_RuleSet.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    
        
    '
    '  get employee dept,state
    '
    
    State = m_EmployeeRecSet!State
    Dept = m_EmployeeRecSet!Dept_ID
    sCost_Center = m_EmployeeRecSet!CostCenter_ID
    iAttCode = m_RuleSet.GetDefaultAttCode()

    
    '
    ' get shift rec set
    '

    result = OpenWorkPeriodRecSet(ShiftID)

    If Not (m_WorkPeriodRecSet.BOF And m_WorkPeriodRecSet.EOF) And result Then

        m_WorkPeriodRecSet.MoveFirst
        
        Do While Not m_WorkPeriodRecSet.EOF
        
            If Not IsNull(m_WorkPeriodRecSet!Department) Then
                Dept = m_WorkPeriodRecSet!Department
            End If
            
            If Not IsNull(m_WorkPeriodRecSet!PayCode) Then
                PayCode = m_WorkPeriodRecSet!PayCode
            End If
            
            If Not IsNull(m_WorkPeriodRecSet!OT_Paycode) Then
                OverTime_PayCode = m_WorkPeriodRecSet!OT_Paycode
            End If
            
            If Not IsNull(m_WorkPeriodRecSet!DT_Paycode) Then
                DoubleTime_Paycode = m_WorkPeriodRecSet!DT_Paycode
            End If
        
            '
            ' get correct date relative to the slot date
            '
            
            iDateRangeDiff = DateDiff("d", m_StartDate, m_EndDate)
            
            For iDay = 0 To iDateRangeDiff
            
                Slotdate = Format(DateAdd("d", iDay, m_StartDate), "yyyy/mm/dd")
                
                If chkOverrideSchedule.Value Then
                    InsertFutureEventOverride Badge, Slotdate, "", "", ShiftID, 0, False, chkOverrideSchedule.Value
                End If

                If chkOverrideSchedule.Value Then
                    DeleteDayHourEmployee Badge, Slotdate
                End If

                start_Day = Format(DateAdd("d", m_WorkPeriodRecSet!start_Day - 1, Slotdate), "yyyy/mm/dd")
                end_Day = Format(DateAdd("d", m_WorkPeriodRecSet!end_Day - 1, Slotdate), "yyyy/mm/dd")
                Scheduled_hours = DateDiff("n", start_Day + " " + m_Utility.ConvertMinutestoTime(m_WorkPeriodRecSet!Start_Time), end_Day + " " + m_Utility.ConvertMinutestoTime(m_WorkPeriodRecSet!end_time))
                AddResult = InsertScheduledSlot(Badge, Slotdate, PayCode, 0, State, OverTime_PayCode, DoubleTime_Paycode, Dept, m_WorkPeriodRecSet!Start_Time, start_Day, m_WorkPeriodRecSet!end_time, end_Day, True, ShiftID, m_WorkPeriodRecSet!ID, Scheduled_hours, sCost_Center, iAttCode)
                
            Next iDay
            
            m_WorkPeriodRecSet.MoveNext
            
        Loop
        
    End If
        
    CreateShiftSlot = True
    
    Exit Function
    
CreateScheduledSlots_ERROR:

    CreateShiftSlot = False
    
End Function
Public Function OpenWorkPeriodRecSet(ShiftID As Long) As Boolean

    On Error GoTo OpenWorkPeriodRecSet_ERROR
    
    '
    ' create dynaset from pattern item table
    '
    Set m_WorkPeriodRecSet = Nothing
    Set m_WorkPeriodRecSet = New ADODB.Recordset
    
    m_WorkPeriodRecSet.Open "Select * from  " + gApp.Database.Identifier + "Work_Periods where shift_ID=" + CStr(ShiftID), gApp.Database.ADOConnection, adOpenDynamic, adLockReadOnly
    
    If m_WorkPeriodRecSet.EOF And m_WorkPeriodRecSet.BOF Then
        OpenWorkPeriodRecSet = False
    Else
        OpenWorkPeriodRecSet = True
    End If
        
    Exit Function
    
OpenWorkPeriodRecSet_ERROR:

    OpenWorkPeriodRecSet = False

End Function

Public Function InsertScheduledSlot(Badge As String, Pay_Date As String, PayCode As String, mins As Integer, State As String, OverTime_PayCode As String, DoubleTime_Paycode As String, Dept As String, _
Sch_Time_In As Integer, Sch_Date_In As String, Sch_Time_Out As Integer, Sch_Date_Out As String, Working As Integer, ShiftID As Long, WorkPeriodID As Long, Scheduled_hours As Integer, Cost_Center As String, AttCode As Integer) As Boolean
Dim Insertsql As String

    On Error GoTo InsertSlot_ERROR

    
    Insertsql = "Insert Into " + gApp.Database.Identifier + "Day_Hour_Employee (Badge,"
    Insertsql = Insertsql + "Pay_Date,Paycode,Clock_Hours,AO_Hours,AO_Approval,"
    Insertsql = Insertsql + "Pay_Hours,Pay_Approval,State,Payroll_Processed,"
    Insertsql = Insertsql + "Dept_ID, System_In, System_Out, Paycode_Sort_Order,"
    Insertsql = Insertsql + "Init_Paycode, Init_OT_Paycode,Init_DT_Paycode,SystemGen,"
    Insertsql = Insertsql + "Scheduled_Time_In,Scheduled_Date_In,Scheduled_Time_Out,"
    Insertsql = Insertsql + "Shift_ID,WorkPeriod_ID,Scheduled_hours,Scheduled_Date_Out,"
    Insertsql = Insertsql + "TransID,Working,Act_In_Diff,Act_Out_Diff,Pay_In_Diff,"
    Insertsql = Insertsql + "Pay_Out_Diff,Cost_Center,Att_Code,Job_Code,"
    Insertsql = Insertsql + "userid,datechange,timechange,actiontype)"
    Insertsql = Insertsql + " Values('" + Trim(Badge) + "',"
    Insertsql = Insertsql + "'" + Pay_Date + "',"
    Insertsql = Insertsql + "'" + PayCode + "',"
    Insertsql = Insertsql + CStr(mins) + "," + CStr(mins) + "," + CStr(mins) + "," + CStr(mins) + "," + CStr(mins) + ","
    Insertsql = Insertsql + "'" + State + "',"
    Insertsql = Insertsql + "0,"
    Insertsql = Insertsql + "'" + Dept + "',"
    Insertsql = Insertsql + "0,0,0,"
    Insertsql = Insertsql + "'" + PayCode + "',"
    Insertsql = Insertsql + "'" + OverTime_PayCode + "',"
    Insertsql = Insertsql + "'" + DoubleTime_Paycode + "',2,"
    Insertsql = Insertsql + CStr(Sch_Time_In) + ","
    Insertsql = Insertsql + "'" + Sch_Date_In + "',"
    Insertsql = Insertsql + CStr(Sch_Time_Out) + ","
    Insertsql = Insertsql + CStr(ShiftID) + ","
    Insertsql = Insertsql + CStr(WorkPeriodID) + ","
    Insertsql = Insertsql + CStr(Scheduled_hours) + ","
    Insertsql = Insertsql + "'" + Sch_Date_Out + "',0," + CStr(Working) + ",0,0,0,0,'" + Cost_Center + "'," + CStr(AttCode) + ",'dft',"
    
    '***Audit Trail Info***
    Insertsql = Insertsql & "'" & Trim(gApp.UserID) & "',"
    Insertsql = Insertsql & "'" & Trim(Format(Date, "mm/dd/yyyy")) & "',"
    Insertsql = Insertsql & "'" & Trim(Format(Time, "hh:mm AMPM")) & "',"
    If m_WizMode = cSchedOverrideMode Then
        Insertsql = Insertsql & "'Insert from Override System Events')"
    Else
        Insertsql = Insertsql & "'Insert from Future Event')"
    End If

    gApp.Database.ADOConnection.Execute Insertsql
    InsertScheduledSlot = True
    Exit Function
    
InsertSlot_ERROR:

    InsertScheduledSlot = False
    
    gApp.ErrorHandler.HandleError err, Error, "InsertScheduledSlot"
    
End Function



Public Sub CreateShiftSlots()
Dim tempitem As listitem
Dim stempBadge As String

    On Error GoTo CreateShiftSlots_ERROR
    
    If Not (m_ShiftRecSet.BOF And m_ShiftRecSet.EOF) Then

        For Each tempitem In LVSummary.listItems
        
            stempBadge = tempitem.SubItems(1)
    
            m_ShiftRecSet.MoveFirst
            m_ShiftRecSet.Move cmbShifts.ListIndex
            CreateShiftSlot m_ShiftRecSet!ID, stempBadge
            
        Next tempitem
    
    End If
        
Exit Sub
    
CreateShiftSlots_ERROR:

    gApp.ErrorHandler.HandleError err, Error, "CreateShiftSlots"
    
End Sub

Public Function OpenFutureEventRecSet()

    On Error GoTo OpenFutureEventRecSet_ERROR
    
    '
    ' create dynaset from pattern item table
    '
    Set m_FutureEventRecSet = Nothing
    Set m_FutureEventRecSet = New ADODB.Recordset
    
    m_FutureEventRecSet.Open "Select * from  " + gApp.Database.Identifier + "FutureEventOverride where 1=2", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        
    OpenFutureEventRecSet = True

    Exit Function
    
OpenFutureEventRecSet_ERROR:

    OpenFutureEventRecSet = False
    
End Function
Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

    m_RuleSet.AttCodeRecSet = vNewValue
    
End Property

Public Function CheckPTOBalance(Badge As String, PayCode As String, num_days As Integer, pto_min As Integer) As Boolean
Dim PTOHours As Integer
Dim UPTOHours As Integer
Dim SickHours As Integer
Dim PaidEmergencyHours As Integer
Dim UnPaidEmergencyHours As Integer
Dim Overage As Integer

Dim result As Integer

    CheckPTOBalance = True
    m_OveragePTO = 0

    If ISPTOCode(PayCode) Then
        GetOpenHours Badge, PTOHours, UPTOHours, SickHours
        
        If PTOHours < 0 Then
            UPTOHours = UPTOHours + PTOHours
            PTOHours = 0
        End If
        
        If pto_min * num_days > PTOHours + UPTOHours Then
            CheckPTOBalance = False
            
            Overage = (pto_min * num_days - PTOHours) - UPTOHours
            
            If gApp.UserObject.PayOfficer Then
                result = MsgBox("PTO hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime(Overage)), vbOKCancel, "Time and Attendance Exceptions")
            Else
                result = MsgBox("PTO hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime(Overage)) + " the entries will not be posted", vbOKOnly, "Time and Attendance Exceptions")
            End If
            
            If result = 1 And gApp.UserObject.PayOfficer Then
                CheckPTOBalance = True
            Else
                CheckPTOBalance = False
            End If
        
        End If
        
        If pto_min * num_days > PTOHours And pto_min * num_days < PTOHours + UPTOHours Then
            m_OveragePTO = PTOHours - pto_min * num_days
        End If
        
    End If
    


End Function



Public Function CheckUPTOBalance(Badge As String, PayCode As String, num_days As Integer, pto_min As Integer) As Boolean
Dim PTOHours As Integer
Dim UPTOHours As Integer
Dim SickHours As Integer
Dim PaidEmergencyHours As Integer
Dim UnPaidEmergencyHours As Integer

Dim result As Integer

    CheckUPTOBalance = True

    If ISUPTOCode(PayCode) Then
        GetOpenHours Badge, PTOHours, UPTOHours, SickHours
        
        If UPTOHours < 0 Then
            UPTOHours = 0
        End If
        
        UPTOHours = UPTOHours - m_OveragePTO
        
        If pto_min * num_days > UPTOHours Then
            CheckUPTOBalance = False
            
            If gApp.UserObject.PayOfficer Then
                result = MsgBox("UPTO hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime((pto_min * num_days) - UPTOHours)), vbOKCancel, "Time and Attendance Exceptions")
            Else
                result = MsgBox("UPTO hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime((pto_min * num_days) - UPTOHours)) + " the entries will not be posted", vbOKOnly, "Time and Attendance Exceptions")
            End If
            
            If result = 1 And gApp.UserObject.PayOfficer Then
                CheckUPTOBalance = True
            Else
                CheckUPTOBalance = False
            End If
        
        End If
        
    End If
    


End Function
Public Function GetOpenHours(Badge As String, PTOHours As Integer, UPTOHours As Integer, SickHours As Integer) As Integer
Dim stQuery As ADODB.Command
Dim param As ADODB.Parameter
Dim PTOparam As ADODB.Parameter
Dim UPTOparam As ADODB.Parameter
Dim Sickparam As ADODB.Parameter



        Set stQuery = New ADODB.Command
        stQuery.ActiveConnection = gApp.Database.ADOConnection
        
        
        stQuery.CommandText = "GetOpenHours"
        stQuery.CommandType = adCmdStoredProc
                
        Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 20)
        param.Value = Badge
        stQuery.Parameters.Append param
        
        
        Set param = stQuery.CreateParameter("BeginDate", adChar, adParamInput, 10)
        param.Value = Format(DateAdd("d", -40, Date$), "yyyy/mm/dd")
        stQuery.Parameters.Append param
        
        
        Set PTOparam = stQuery.CreateParameter("PTOHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append PTOparam
        
        Set UPTOparam = stQuery.CreateParameter("UPTOHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append UPTOparam
        
        Set Sickparam = stQuery.CreateParameter("SickHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Sickparam
        
        
        stQuery.Execute
        
        PTOHours = PTOparam
        UPTOHours = UPTOparam

        
                             
End Function




Public Property Let LockOutDate(ByVal vNewValue As Variant)

    m_LockOutDate = vNewValue
    
End Property

Public Function CheckTimePeriod(sPayDate As String) As Boolean
Dim iDays As Integer

    CheckTimePeriod = True
    
    If gApp.UserObject.TimePeriodLock Then
    
        If Not m_LockOutDate = "" Then
        
            iDays = DateDiff("d", "" & m_LockOutDate & "", "" & sPayDate & "")
    
            If iDays > 0 Then
                            
                CheckTimePeriod = True
                
            Else
            
                CheckTimePeriod = False
            
            End If
            
        End If
        
    End If

End Function
Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    m_DeptMapWhereStr = vNewValue
    
End Property

