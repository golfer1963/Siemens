VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl ucReCalcWiz 
   ClientHeight    =   6225
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9135
   ScaleHeight     =   6225
   ScaleWidth      =   9135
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
      Height          =   4455
      Left            =   240
      TabIndex        =   23
      Top             =   0
      Visible         =   0   'False
      Width           =   8055
      Begin VB.Frame Frame4 
         Caption         =   "Time/Pay Period"
         Height          =   1692
         Left            =   240
         TabIndex        =   29
         Top             =   1920
         Width           =   6732
         Begin VB.ComboBox cboPayPeriod 
            Height          =   315
            Left            =   120
            TabIndex        =   33
            Text            =   "Combo1"
            Top             =   360
            Width           =   2055
         End
         Begin VB.TextBox txtRelPayPeriod 
            Height          =   315
            Left            =   240
            Locked          =   -1  'True
            TabIndex        =   32
            Top             =   1080
            Width           =   495
         End
         Begin VB.CommandButton cmdSetDates 
            Caption         =   "&Set Dates"
            Height          =   372
            Left            =   2400
            TabIndex        =   31
            Top             =   360
            Width           =   1335
         End
         Begin VB.VScrollBar VScroll1 
            Height          =   315
            Left            =   720
            Max             =   100
            Min             =   -100
            TabIndex        =   30
            Top             =   1080
            Width           =   255
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Relative Time/Pay Period"
            Height          =   195
            Index           =   3
            Left            =   240
            TabIndex        =   34
            Top             =   840
            Width           =   1815
         End
      End
      Begin VB.Frame Frame5 
         Height          =   735
         Left            =   240
         TabIndex        =   24
         Top             =   1080
         Width           =   6855
         Begin MSComCtl2.DTPicker dtStartDate 
            Height          =   372
            Left            =   1320
            TabIndex        =   25
            Top             =   240
            Width           =   1572
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   62914561
            CurrentDate     =   39091
         End
         Begin MSComCtl2.DTPicker dtEndDate 
            Height          =   372
            Left            =   4440
            TabIndex        =   26
            Top             =   240
            Width           =   1572
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   62914561
            CurrentDate     =   39091
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Start Date"
            Height          =   192
            Index           =   2
            Left            =   360
            TabIndex        =   28
            Top             =   240
            Width           =   720
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "End Date:"
            Height          =   192
            Index           =   1
            Left            =   3600
            TabIndex        =   27
            Top             =   240
            Width           =   720
         End
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select the Date Range or Pay Period"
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
         Left            =   1680
         TabIndex        =   35
         Top             =   840
         Width           =   3855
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
      Height          =   5055
      Left            =   0
      TabIndex        =   3
      Top             =   240
      Visible         =   0   'False
      Width           =   7095
      Begin VB.TextBox txtSumStopdate 
         BackColor       =   &H80000004&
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
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox txtSumStartdate 
         BackColor       =   &H80000004&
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
         Left            =   4800
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   1440
         Width           =   1215
      End
      Begin ComctlLib.ListView LVSummary 
         Height          =   2775
         Left            =   720
         TabIndex        =   5
         Top             =   1320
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
         Left            =   720
         TabIndex        =   4
         Top             =   1320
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
      Begin VB.Label Label2 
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
         Left            =   3840
         TabIndex        =   9
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label1 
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
         Left            =   3840
         TabIndex        =   8
         Top             =   1440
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
         TabIndex        =   10
         Top             =   480
         Width           =   3495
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
      Height          =   5055
      Left            =   0
      TabIndex        =   11
      Top             =   480
      Visible         =   0   'False
      Width           =   6735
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
         Left            =   360
         TabIndex        =   18
         Top             =   360
         Width           =   6015
         Begin VB.OptionButton opActive 
            Caption         =   "Active Only"
            Height          =   255
            Left            =   3480
            TabIndex        =   22
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton opAll 
            Caption         =   "All"
            Height          =   255
            Left            =   3480
            TabIndex        =   21
            Top             =   840
            Width           =   975
         End
         Begin VB.ComboBox cboAttribute 
            Height          =   315
            ItemData        =   "ucRecalcWiz.ctx":0000
            Left            =   360
            List            =   "ucRecalcWiz.ctx":0010
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   360
            Width           =   2055
         End
         Begin VB.ComboBox cboValue 
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   840
            Width           =   2055
         End
      End
      Begin VB.CommandButton cmdAddEmp 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllEmp 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   15
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveEmp 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   14
         Top             =   3600
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllEmp 
         Caption         =   "<< All"
         Height          =   375
         Left            =   2880
         TabIndex        =   13
         Top             =   4080
         Width           =   975
      End
      Begin ComctlLib.ListView LVEmpSource 
         Height          =   2775
         Left            =   360
         TabIndex        =   12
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
         Left            =   4200
         TabIndex        =   17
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
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   375
      Left            =   4920
      TabIndex        =   2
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
      Left            =   480
      Top             =   5280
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
            Picture         =   "ucRecalcWiz.ctx":0049
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ucReCalcWiz"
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
Private msValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private miIndex As Integer
Private m_bSettingCombo As Boolean

Private m_Utility As cUtility
Private m_colValueId As Collection
Private m_colSourceId As Collection
Private m_RuleSet As cRulesets
Private m_EmployeeMapRecSet  As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset
Private m_Rulesets As cRulesets

Dim m_EmployeeRecSet As ADODB.Recordset
Dim m_ConfigRecSet As ADODB.Recordset
Dim m_EmployeeClassRecSet As ADODB.Recordset
Dim m_BadgeMapRecSet As ADODB.Recordset
Dim m_DepartmentRecSet As ADODB.Recordset
Dim m_ScheduleRecSet As ADODB.Recordset
Dim m_PayCodesRecSet As ADODB.Recordset
Dim m_PayPeriodRecSet As ADODB.Recordset
Dim m_AttCodeRecSet As ADODB.Recordset
Dim m_DeptMapWhereStr As String

Private m_LockOutDate As String

Public Sub OpenDynasets(UserID As String, userType As Integer) 'uses Join SQL
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenEmployeeRecSet_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    Screen.MousePointer = 13
    
    Set m_EmployeeMapRecSet = Nothing
    Set m_EmployeeMapRecSet = New ADODB.Recordset
    
    m_EmployeeMapRecSet.CursorLocation = adUseClient
    m_EmployeeMapRecSet.LockType = adLockOptimistic
    m_EmployeeMapRecSet.CursorType = adOpenKeyset
    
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
    
    m_EmployeeMapRecSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_EmployeeMapRecSet.RecordCount
    
    If m_EmployeeMapRecSet.EOF And m_EmployeeMapRecSet.BOF Then
        MsgBox "There are no employees in this grouping.         ", vbInformation
    End If

    InitListboxes
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OpenEmployeeRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucImportWiz|OpenEmployeeRecSet"
    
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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|cboValue|Click"

End Sub

Public Sub ValueComboToggle()

    If mbFoundSome Then
        cboValue.Enabled = True
    Else
        cboValue.Enabled = False
    End If

End Sub


Private Sub cmdFinish_Click()

    If Not CheckTimePeriod(m_StartDate) Then
        Screen.MousePointer = 0
        MsgBox "You are entering a date range that is locked.", vbInformation
        Exit Sub
    End If

    RecalculateItemsV60
    Parent.Hide
    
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

'
' add items to target
'

For Each tempitem In LVEmpSource.listItems

    If tempitem.Selected Then

        If CheckTarget(tempitem.Tag) = False Then
            Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
            'm_colTargetId.Add m_colSourceId.item(iIndex)
        Else
            'deselect item
            'tempitem.Selected = False
        End If
        
    End If
    
Next tempitem

'
' remove items from source
'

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

'
' add items to target
'

 For Each tempitem In LVEmpSource.listItems
 
    If CheckTarget(tempitem.Tag) = False Then
    
        Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    Else
    
        'tempitem.Tag = "#" & tempitem.Tag
        
    End If
     
 Next tempitem
 
'
' remove items from source
'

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
                
            End If
            
        Next i
        
    End If

End Function
Public Function CheckLVSourceColl(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim temp1 As String
Dim temp2 As String

CheckLVSourceColl = False

'If LVEmpSource.listItems.Count <> 0 Then

    For Each sSourceId In m_colSourceId
    
        temp1 = sSourceId
        temp2 = sTargetId
        
        If sTargetId = sSourceId Then
            
            CheckLVSourceColl = True
            
        End If
            
    Next sSourceId
        
'End If

End Function
Private Sub cmdRemoveEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'For Each tempitem In LVEmpTarget.listItems

    'If tempitem.Selected Then
    
        'If CheckLVSourceColl(tempitem.Tag) = True Then
            'If CheckLVSourceList(tempitem.Tag) = False Then
                'Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
                'tempitem2.SubItems(1) = tempitem.SubItems(1)
                'tempitem2.Tag = tempitem.Tag
            'Else
                'tempitem.Selected = True
            'End If
        'Else
            'tempitem.Selected = False
        'End If
        
    'End If
    
'Next tempitem
'
' remove items from source
'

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

'For Each tempitem In LVEmpTarget.listItems

'If CheckLVSourceColl(tempitem.Tag) = True Then

    'If CheckLVSourceList(tempitem.Tag) = False Then
    
        'Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        'tempitem2.Tag = tempitem.Tag
        'tempitem2.SubItems(1) = tempitem.SubItems(1)

    'End If
    
    'tempitem.Tag = "#" & tempitem.Tag
    
'End If

'Next tempitem

'
' remove items from source
'

For i = LVEmpTarget.listItems.Count To 1 Step -1
 
    'If Mid(LVEmpTarget.listItems(i).Tag, 1, 1) = "#" Then
        
        LVEmpTarget.listItems.Remove i
                
    'End If
    
Next i

End Sub

Private Sub cmdSetDates_Click()

    If Not m_bSettingCombo Then
        CalculateDates
    End If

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

Private Sub opActive_Click()
    FillEmployeeList
End Sub

Private Sub opAll_Click()
    FillEmployeeList
End Sub

Public Sub StartProc()
Dim i As Integer

    msValue = "ALL"
    cboAttribute.ListIndex = 0
    
    '
    ' Fill pay period combo
    '
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
    
        m_bSettingCombo = True
        
        m_PayPeriodRecSet.MoveFirst
        
        For i = 1 To m_PayPeriodRecSet.RecordCount
            cboPayPeriod.AddItem Trim(m_PayPeriodRecSet!Description)
            cboPayPeriod.ItemData(i - 1) = m_PayPeriodRecSet!ID
            m_PayPeriodRecSet.MoveNext
        Next
        
    End If
    cboPayPeriod.ListIndex = 0
    m_bSettingCombo = False
    
    VScroll1.Value = 0
    txtRelPayPeriod = VScroll1.Value

    
End Sub

Private Sub UserControl_Initialize()
Dim tempitem As listitem

    Set m_Utility = New cUtility

    frEmployee.Top = 10
    frEmployee.Left = 10
    frDate.Top = 10
    frDate.Visible = True
    frDate.Left = 10
    frSummary.Top = 10
    frSummary.Left = 10

    dtStartDate.Value = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    dtEndDate.Value = Format(Date$, "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    m_EndDate = Format(Date$, "mm/dd/yyyy")
    stepCounter = 1
    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection
    cboValue.Enabled = False
    
End Sub
Public Function CalTotalHoursToDatev60(UpToDate As String, Badge As String, DayCount As Integer, LastDayDate As String) As Single
Dim FirstDayDate As String
Dim EndDayDate As String
Dim currentDay As Integer
Dim DayDiff As Integer
Dim prevDay As Integer
Dim SQL As String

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

    '
    ' calculate hour in correct buckets
    '
    
    ' get overtime info
    '
    m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    
    If Not Cal_OT Then
        Exit Function
    End If
        
    currentDay = Weekday(UpToDate)
   
    prevDay = Weekday(UpToDate)
    DayDiff = startDay - prevDay
    
    If DayDiff > 0 Then
        DayDiff = DayDiff - 7
    End If
    
    FirstDayDate = Format(DateAdd("d", DayDiff, UpToDate), "yyyy/mm/dd")
    LastDayDate = Format(DateAdd("d", 6, FirstDayDate), "yyyy/mm/dd")
        

    If FirstDayDate = UpToDate Then
        CalTotalHoursToDatev60 = 0
        Exit Function
    End If
    
    EndDayDate = Format(DateAdd("d", -1, UpToDate), "yyyy/mm/dd")
    CalTotalHoursToDatev60 = m_Rulesets.CalGetTotalHoursv60(Badge, FirstDayDate, EndDayDate, DayCount)
    
    Exit Function
    
CalTotalHoursToDatev60_ERROR:

    CalTotalHoursToDatev60 = 0
    
End Function


Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property
Public Sub CalculateDates()

Dim lngID As Long
Dim iToday As Integer
Dim iStartDay As Integer
Dim iDayDiff As Single
Dim sFirstDay As String
Dim sLastDay As String

    lngID = cboPayPeriod.ItemData(cboPayPeriod.ListIndex)

    Select Case GetPayPeriodTypeID(lngID)
    
        Case 1 'Weekly
        
            CalculateWeeklyDates
            
        Case 2  'BiWeekly
        
            CalculateBiWeeklyDates
            
        Case 3  'SemiMonthly
        
            CalculateSemiMonthlyDates
            
        Case 4  'Monthly
        
            CalculateMonthlyDates
                           
    End Select
            
    SetDateControls
    
End Sub



Public Sub SetDateControls()

Dim i As Integer

    dtStartDate.Value = m_StartDate
    dtEndDate.Value = m_EndDate
    
End Sub

Public Sub CalculateWeeklyDates()

Dim iToday As Integer
Dim iStartDay As Integer
Dim iDayDiff As Single
Dim lngOffset As Long
    
    iStartDay = Weekday(m_PayPeriodRecSet!StartDate)
    iToday = Weekday(Date)
    
    iDayDiff = iToday - iStartDay
    iDayDiff = 0 - iDayDiff
    
    
    If iDayDiff > 0 Then
        iDayDiff = iDayDiff - 7
    End If
    
    m_StartDate = Format(DateAdd("d", iDayDiff, Date), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("d", 7, m_StartDate), "mm/dd/yyyy")
    
    lngOffset = txtRelPayPeriod * 7
    
    m_StartDate = Format(DateAdd("d", lngOffset, m_StartDate), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("d", lngOffset - 1, m_EndDate), "mm/dd/yyyy")

End Sub

Public Sub CalculateBiWeeklyDates()

Dim iDayDiff As Single
Dim iWeeks As Long
Dim iDays As Long
Dim lngOffset As Long

    iDayDiff = Abs(DateDiff("d", Date, m_PayPeriodRecSet!StartDate))
    iDayDiff = (iDayDiff + 1) / 7
    
    
    iWeeks = Fix(Abs(iDayDiff) / 2)
    iDays = (iWeeks * 14)
    
    lngOffset = txtRelPayPeriod * 14
    
    m_StartDate = Format(DateAdd("d", iDays, m_PayPeriodRecSet!StartDate), "mm/dd/yyyy")
    
    m_EndDate = Format(DateAdd("d", 13, m_StartDate), "mm/dd/yyyy")
    
    m_EndDate = Format(DateAdd("d", lngOffset, m_EndDate), "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", lngOffset, m_StartDate), "mm/dd/yyyy")

End Sub

Public Sub CalculateFirstOfMonthDates()

Dim iMonth As String
Dim lngYear As Long
Dim tempDate As String
Dim lngOffset As Long

    lngOffset = txtRelPayPeriod
    
    tempDate = Format(DateAdd("m", lngOffset, Date), "mm/dd/yyyy")
    
    iMonth = Month(tempDate)
    lngYear = Year(tempDate)
        
    If Len(iMonth) = 1 Then
        iMonth = "0" & iMonth
    End If
    
    m_StartDate = "" & iMonth & "/01/" & lngYear & ""
    
    If iMonth <> 12 Then
        iMonth = Val(iMonth) + 1
    Else
        iMonth = 1
    End If
    
    If Len(iMonth) = 1 Then
        iMonth = "0" & iMonth
    End If

    tempDate = "" & iMonth & "/01/" & lngYear & ""
    
    m_EndDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")

End Sub
Public Sub CalculateMonthlyDates()

Dim lngOffset As Long
Dim tempDate As String
Dim iMonth As String
Dim lngYear As Long

    lngOffset = txtRelPayPeriod
    
    tempDate = Format(DateAdd("m", lngOffset, Date), "mm/dd/yyyy")
       
    iMonth = Month(tempDate)
    lngYear = Year(tempDate)

    m_StartDate = "" & iMonth & "/01/" & lngYear & ""

    m_EndDate = Format(DateAdd("m", 1, m_StartDate), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("d", -1, m_EndDate), "mm/dd/yyyy")

End Sub

Public Sub CalculateSemiMonthlyDates()

Dim iDay As Integer
Dim iMonth As String
Dim lngYear As Long
Dim lngOffset As Long
Dim bEven As Boolean
Dim tempDate As String
Dim startDay As String
Dim endday As Integer


    iDay = Day(Date)
        
    lngOffset = txtRelPayPeriod

    If iDay < 15 Then
    
        If lngOffset < 0 Then
            iMonth = Fix((lngOffset + 1) / 2) - 1
        Else
            iMonth = Int(lngOffset / 2)
        End If
                    
        tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
        iMonth = Month(tempDate)
        lngYear = Year(tempDate)
        
        If lngOffset Mod 2 = 0 Then
            startDay = "01"
            endday = "15"
        Else
            startDay = "16"
            tempDate = "" & iMonth & "/01/" & lngYear & ""
            tempDate = Format(DateAdd("m", 1, tempDate), "mm/dd/yyyy")
            tempDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")
            endday = Day(tempDate)
        End If
        
        m_StartDate = CStr(iMonth) & "/" + startDay + "/" & CStr(lngYear)
        m_EndDate = CStr(iMonth) & "/" & CStr(endday) & "/" & CStr(lngYear)
              
    Else
    
        If lngOffset < 0 Then
            iMonth = Fix(lngOffset / 2)
        Else
            iMonth = Int((lngOffset - 1) / 2) + 1
        End If
                    
        tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
        iMonth = Month(tempDate)
        lngYear = Year(tempDate)
        
        If lngOffset Mod 2 = 0 Then
            startDay = "16"
            tempDate = "" & iMonth & "/01/" & lngYear & ""
            tempDate = Format(DateAdd("m", 1, tempDate), "mm/dd/yyyy")
            tempDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")
            endday = Day(tempDate)
        Else
            startDay = "01"
            endday = "15"
        End If
        
        m_StartDate = CStr(iMonth) & "/" + startDay + "/" & CStr(lngYear)
        m_EndDate = CStr(iMonth) & "/" & CStr(endday) & "/" & CStr(lngYear)
          
    End If
        
End Sub

Public Function GetPayPeriodTypeID(PayPeriodID As Long) As Integer

Dim iTypeID As Integer

On Error GoTo GetPayPeriodTypeID_ERROR
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then

        m_PayPeriodRecSet.MoveFirst
        m_PayPeriodRecSet.Find "Id=" & PayPeriodID & "", 0, adSearchForward, 0

        If Not m_PayPeriodRecSet.EOF Then
            iTypeID = m_PayPeriodRecSet!Type
            GetPayPeriodTypeID = iTypeID
            Exit Function
        End If

    End If

Exit Function

GetPayPeriodTypeID_ERROR:

End Function

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodesRecSet = vNewValue
    
End Property

Public Function ApplyRules(DHEResultSet As ADODB.Recordset, totalHours As Single) As Boolean
Dim Count As Integer
Dim x As Long
Dim Hours As Single
Dim SlotUsed As Boolean
Dim LastTime As String
Dim LastDate As String
Dim FirstDayDate As String
Dim EndDayDate As String
Dim RegSet As Boolean
Dim OverSet As Boolean
Dim DouSet As Boolean
Dim DayDiff As Integer
Dim regularHours As Single
Dim overtimeHours As Single
Dim doubleTimeHours As Single
Dim regOut As String
Dim overIn As String
Dim overOut As String
Dim douIn As String
Dim regOutSet As Integer
Dim overInSet As Integer
Dim overOutSet As Integer
Dim douInSet As Integer
Dim RingTime As String
Dim RingDate As String
Dim State As String
Dim Dept As String
Dim currentDay As Integer
Dim SQL As String


    On Error GoTo CalulateHours_ERROR
    
    '
    ' get all variables
    '
    RingTime = DHEResultSet!Time_Out
    
    If DHEResultSet!Time_Out < DHEResultSet!time_In Then
        RingDate = Format(DateAdd("d", 1, DHEResultSet!Date), "yyyy/mm/dd")
    Else
        RingDate = DHEResultSet!Date
    End If
    
    State = DHEResultSet!State
    Dept = DHEResultSet!Dept_ID
        
    
    regOutSet = 0
    overInSet = 0
    overOutSet = 0
    douInSet = 0
    
    ApplyRules = True
    
    RegSet = False
    OverSet = False
    DouSet = False
    
    
    '
    ' get hours to use
    '
    If gApp.UserObject.AttOfficer Then
        x = DHEResultSet!AO_Hours
    Else
        x = DHEResultSet!Pay_Hours
    End If
        
    Hours = x
    
    '
    ' set regular hour bucket if allocation is left
    '
        
    If (m_ConfigRecSet!OverTimeCO - totalHours) >= Hours Then
        regularHours = Hours
        RegSet = True
    ElseIf (m_ConfigRecSet!OverTimeCO - totalHours) > 0 Then
        regularHours = (m_ConfigRecSet!OverTimeCO - totalHours)
        RegSet = True
    Else
        regularHours = 0
    End If
    
    Hours = Hours - regularHours
    totalHours = totalHours + regularHours
    
    
    '
    ' set overtime hour bucket if allocation is left
    '
    
    If Hours <> 0 Or Not RegSet Then
    
        If m_ConfigRecSet!DoubleTimeCO = 0 Then
        
            overtimeHours = Hours
            OverSet = True
        Else
        
            If (m_ConfigRecSet!DoubleTimeCO - totalHours) >= Hours Then
                overtimeHours = Hours
                OverSet = True
            ElseIf (m_ConfigRecSet!DoubleTimeCO - totalHours) > 0 Then
                overtimeHours = (m_ConfigRecSet!DoubleTimeCO - totalHours)
                OverSet = True
            Else
                overtimeHours = 0
            End If
            
        End If
        
    End If
    
    
    Hours = Hours - overtimeHours
    totalHours = totalHours + overtimeHours
    
    '
    ' set double hour bucket if allocation is left
    '

    If Hours <> 0 Or (Not OverSet And Not RegSet) Then
        doubleTimeHours = Hours
        DouSet = True
    End If
    
    '
    ' Calculate all in and outs based on hours calculated for all combinations
    '
    If RegSet And OverSet And DouSet Then
    
        regOut = ReCalulateOut(DHEResultSet!time_In, regularHours)
        overIn = regOut
        overOut = ReCalulateOut(overIn, overtimeHours)
        douIn = overOut
        
        regOutSet = 1
        overInSet = 1
        overOutSet = 1
        douInSet = 1
    
    ElseIf RegSet And OverSet Then
    
        regOut = ReCalulateOut(DHEResultSet!time_In, regularHours)
        overIn = regOut
        overOut = RingTime
        
        regOutSet = 1
        overInSet = 1
        overOutSet = 0

    ElseIf OverSet And DouSet Then
    
        overIn = DHEResultSet!time_In
        overOut = ReCalulateOut(overIn, overtimeHours)
        douIn = overOut
        
        overInSet = 0
        overOutSet = 1
        douInSet = 1
        
    ElseIf RegSet Then
    
        regOut = RingTime
        
        regOutSet = 0

    ElseIf DouSet Then
    
        douIn = DHEResultSet!time_In
        
        douInSet = 0

    End If

    '
    ' place time data into database for regular time
    '
    
    If RegSet Then
    
        DHEResultSet!AO_Hours = regularHours
        DHEResultSet!Pay_Hours = regularHours
        DHEResultSet!Time_Out = regOut
        DHEResultSet!PayCode = m_ConfigRecSet!PayCode_RegularCode
        DHEResultSet!State = State
        DHEResultSet!System_Out = regOutSet
        DHEResultSet!Dept_ID = Dept
        DHEResultSet.Update
        SlotUsed = True
        
    End If
                
    '
    ' place time data into database for overtime time
    '
    
    If OverSet Then
    
        If SlotUsed Then
        
            
            SQL = "Insert Into " & gApp.Database.Identifier & "Day_Hour_Employee VALUES ('" + DHEResultSet!Badge + "','" + DHEResultSet!Date _
            + "','" + overIn + "','" + overOut + "','" + m_ConfigRecSet!PayCode_OvertimeCode + "'," + _
            CStr(overtimeHours) + "," + CStr(overtimeHours) + ",0," + CStr(overtimeHours) + ",0,'Split Transaction','" + _
            m_Utility.UTGenUniqueID + "','" + State + "',0,'" + Dept + "','" + DHEResultSet!RowID + "'," + _
            CStr(overInSet) + "," + CStr(overOutSet) + ",'" + DHEResultSet!Pay_Date + "')"
            
            gApp.Database.ADOConnection.Execute SQL

        Else
        
            DHEResultSet!Clock_Hours = overtimeHours
            DHEResultSet!AO_Hours = overtimeHours
            DHEResultSet!Pay_Hours = overtimeHours
            DHEResultSet!time_In = overIn
            DHEResultSet!Time_Out = overOut
            DHEResultSet!PayCode = m_ConfigRecSet!PayCode_OvertimeCode
            DHEResultSet!State = State
            DHEResultSet!System_Out = overOutSet
            DHEResultSet!System_In = overInSet
            DHEResultSet!Dept_ID = Dept
            DHEResultSet.Update
            SlotUsed = True
            
        End If
    
    End If
        
    '
    ' place time data into database for regular time
    '
        
    If DouSet Then
        
        If SlotUsed Then
                
            SQL = "Insert Into " & gApp.Database.Identifier & "Day_Hour_Employee VALUES ('" + DHEResultSet!Badge _
            + "','" + DHEResultSet!Date + "','" + douIn + "','" + RingTime + "','" _
            + m_ConfigRecSet!PayCode_DoubleTimeCode + "'," + CStr(doubleTimeHours) _
            + "," + CStr(doubleTimeHours) + ",0," + CStr(doubleTimeHours) + ",0,'Split Transaction','" _
            + m_Utility.UTGenUniqueID + "','" + State + "',0,'" + Dept + "','" + DHEResultSet!RowID _
            + "'," + CStr(douInSet) + ",Null,'" + DHEResultSet!Pay_Date + "')"

            gApp.Database.ADOConnection.Execute SQL

        Else
        
            DHEResultSet!AO_Hours = doubleTimeHours
            DHEResultSet!Pay_Hours = doubleTimeHours
            DHEResultSet!time_In = douIn
            DHEResultSet!Time_Out = RingTime
            DHEResultSet!PayCode = m_ConfigRecSet!PayCode_DoubleTimeCode
            DHEResultSet!State = State
            DHEResultSet!System_In = douInSet
            DHEResultSet!Dept_ID = Dept
            DHEResultSet.Update
            SlotUsed = True
            
        End If
    
    End If
    
    Exit Function
    
CalulateHours_ERROR:

    ApplyRules = False
       
End Function
Public Function ReCalulateOut(time_In As String, regularHours As Single) As String

    If Trim(time_In) = "" Then
        Exit Function
    End If
    
    ReCalulateOut = Format(DateAdd("n", regularHours * 60, time_In), "hh:mm")
    
End Function

Public Function GetTotalHours(Badge As String, StartDate As String, EndDate As String, PayCode As String) As Single
Dim stQuery As ADODB.Command
Dim param As ADODB.Parameter

    Set stQuery = New ADODB.Command
    stQuery.ActiveConnection = gApp.Database.ADOConnection
    stQuery.CommandText = "GetTotalHours"
    stQuery.CommandType = adCmdStoredProc
    
    Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 20)
    param.Value = Badge
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("StartDate", adChar, adParamInput, 12)
    param.Value = StartDate
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("EndDate", adChar, adParamInput, 12)
    param.Value = EndDate
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("PayCode", adChar, adParamInput, 8)
    param.Value = PayCode
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("TotalHours", adSingle, adParamReturnValue)
    stQuery.Parameters.Append param
    
    stQuery.Execute
    
    
    If IsNull(stQuery(4)) Then
        GetTotalHours = 0
    Else
        GetTotalHours = stQuery(4)
    End If
    

End Function


Public Property Get WhereClause() As Variant

    WhereClause = m_WhereClause
    
End Property

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue

End Property

Public Property Let DepartmentRecSet(ByVal vNewValue As Variant)

    Set m_DepartmentRecSet = vNewValue

End Property

Public Property Let EmployeeClassRecSet(ByVal vNewValue As Variant)
    
    Set m_EmployeeClassRecSet = vNewValue
    
End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property

Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

    Set m_ScheduleRecSet = vNewValue

End Property

Public Sub ShowPanel()
    
    

    
Select Case stepCounter

    Case 1 'employee frame
    
        frEmployee.Visible = True
        frDate.Visible = False
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = False
        cmdFinish.Enabled = False

    Case 2 'date frame
    
        If LVEmpTarget.listItems.Count = 0 Then
            MsgBox "You must select a employee.", vbInformation
            stepCounter = stepCounter - 1
            Exit Sub
        End If

        frEmployee.Visible = False
        frDate.Visible = True
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = False

    Case 3 'summary frame
    
        FillSummaryPanel
        frEmployee.Visible = False
        frSummary.Visible = True
        frDate.Visible = False
        cmdNext.Enabled = False
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = True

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
    
    If m_EmployeeMapRecSet.EOF And m_EmployeeMapRecSet.BOF Then Exit Sub
    
    Screen.MousePointer = vbHourglass
    
    m_EmployeeMapRecSet.MoveFirst
    
    With LVEmpSource
        
        Do While Not m_EmployeeMapRecSet.EOF
            
            '
            ' fill list box
            '
            
            If opActive.Value Then
            
                If Not m_EmployeeMapRecSet!Inactive Then
                
                    Set tempitem = .listItems.Add(, , Trim(m_EmployeeMapRecSet!Lastname) + ", " + Trim(m_EmployeeMapRecSet!FirstName))
                    tempitem.SubItems(1) = m_EmployeeMapRecSet!Badge
                    tempitem.Tag = Trim(m_EmployeeMapRecSet!ID)
                    sTemp = Trim(m_EmployeeMapRecSet!ID)
                    m_colSourceId.Add sTemp
                    
                End If
            
            Else
            
                Set tempitem = .listItems.Add(, , Trim(m_EmployeeMapRecSet!Lastname) + ", " + Trim(m_EmployeeMapRecSet!FirstName))
                tempitem.SubItems(1) = m_EmployeeMapRecSet!Badge
                sTemp = Trim(m_EmployeeMapRecSet!ID)
                m_colSourceId.Add sTemp
            
            End If
            
            m_EmployeeMapRecSet.MoveNext
    
        Loop
    
    End With
    
    Screen.MousePointer = vbDefault

Exit Sub

FILLCUSTOMERLIST_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|FillEmployeeList"
    
End Sub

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
    
    txtSumStartdate.Text = dtStartDate.Value
    txtSumStopdate.Text = dtEndDate.Value
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|FillSummaryPanel"

End Sub

Public Sub ClearLists()

    LVDeptSummary.listItems.Clear
    LVSummary.listItems.Clear
    LVEmpTarget.listItems.Clear
    
End Sub

Public Sub RecalculateItems()
Dim badgeStr As String
Dim whereStr As String
Dim WhereClause As String
Dim i As Integer
Dim RecalcRecSet As ADODB.Recordset
Dim Update_RecalcRecSet As ADODB.Recordset
Dim SQL As String
Dim totHours As Single
Dim payDayTotal As Integer
Dim lastpayDate As String
Dim lastPayHours  As Single
Dim emp As Integer
Dim continue As Boolean
Dim result As Integer
Dim PayCodeWhereStr As String

    '
    ' create ruleset object
    '
    
    Set m_Rulesets = New cRulesets
    m_Rulesets.ConfigRecSet = m_ConfigRecSet
    m_Rulesets.EmployeeClassRecSet = m_EmployeeClassRecSet
    m_Rulesets.EmployeeRecSet = m_EmployeeRecSet
    m_Rulesets.DepartmentRecSet = m_DepartmentRecSet
    m_Rulesets.ScheduleRecSet = m_ScheduleRecSet

    

    Set RecalcRecSet = New ADODB.Recordset
    Set Update_RecalcRecSet = New ADODB.Recordset
    
    '
    ' build where statement
    '
    Screen.MousePointer = 13
    
    PayCodeWhereStr = BuildPaycodeWhereClause()
    
    If PayCodeWhereStr = "" Then
        Exit Sub
    End If
    
    
    whereStr = " where T.Pay_Date>='" + Format(m_StartDate, "yyyy/mm/dd") + "' and T.Pay_Date<='" + Format(m_EndDate, "yyyy/mm/dd") _
    + "' and " + PayCodeWhereStr
    
    For emp = 1 To LVSummary.listItems.Count
    
        m_Rulesets.SetEmployeeRecSetTobadge LVSummary.listItems(emp).SubItems(1)
    
        SQL = "select t.* from " & gApp.Database.Identifier & "day_hour_employee  t" + whereStr + " AND " + " T.Badge='" + LVSummary.listItems(emp).SubItems(1) _
        + "' order by Pay_Date,Pay_Date_In,Pay_Time_In"
        
        RecalcRecSet.Open SQL, gApp.Database.ADOConnection, adOpenStatic
        
        '
        ' if att officer is the user and pay officer has approved send warning and skip or cancel
        '
        continue = True
        If CheckForPayrollApproval(RecalcRecSet) Then
            result = MsgBox(LVSummary.listItems(emp).Text + " has payroll officer approved items. You can skip this employee or cancel the operation.", vbInformation + vbOKCancel)
            
            If result = vbCancel Then
                Exit Sub
            End If
            
            RecalcRecSet.Close
            continue = False
            
        End If
        
        If continue Then
        
            If Not (RecalcRecSet.EOF And RecalcRecSet.BOF) Then
        
                Update_RecalcRecSet.CursorLocation = adUseClient
                Update_RecalcRecSet.Open SQL, gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
                RollupRecalcRecSet RecalcRecSet, Update_RecalcRecSet
                
                ResetItemsToRegHours Update_RecalcRecSet
                
                i = 1
                Update_RecalcRecSet.MoveFirst
                
                payDayTotal = 0
                lastpayDate = ""
                lastPayHours = 0
                totHours = 0
                
                Do While Not Update_RecalcRecSet.EOF
                    
                    If lastpayDate = Update_RecalcRecSet!Pay_Date Then
                        payDayTotal = payDayTotal + lastPayHours
                    Else
                        totHours = TotalHoursToDate(Update_RecalcRecSet!Pay_Date, Update_RecalcRecSet!Badge)
                        payDayTotal = 0
                        lastpayDate = Update_RecalcRecSet!Pay_Date
                    End If
                    
                    lastPayHours = Update_RecalcRecSet!Pay_Hours
                    
                    If Update_RecalcRecSet!SystemGen = 2 Then
                        m_Rulesets.CalculateScheduledPayItems Update_RecalcRecSet, totHours + payDayTotal, payDayTotal
                    Else
                        m_Rulesets.CalculatePayItems Update_RecalcRecSet, totHours + payDayTotal, payDayTotal
                    End If
                    
                    Update_RecalcRecSet.MoveNext
                    i = i + 1
                    
                Loop
                
                Update_RecalcRecSet.Close
                
            End If
            
        End If
        
        LVSummary.listItems(emp).Text = "***" + LVSummary.listItems(emp).Text
        LVSummary.Refresh
        RecalcRecSet.Close

    
    Next emp
          
    Screen.MousePointer = 0

End Sub

Public Sub RecalculateItemsV60()
Dim badgeStr As String
Dim whereStr As String
Dim WhereClause As String
Dim i As Integer
Dim RecalcRecSet As ADODB.Recordset
Dim Update_RecalcRecSet As ADODB.Recordset
Dim SQL As String
Dim totHours As Single
Dim payDayTotal As Integer
Dim lastpayDate As String
Dim lastPayHours  As Single
Dim emp As Integer
Dim continue As Boolean
Dim result As Integer
Dim PayCodeWhereStr As String
Dim NonOTSplitDayTotal As Integer
Dim DayCount As Integer
Dim LastEndDate As String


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


    '
    ' create ruleset object
    '
    
    Set m_Rulesets = New cRulesets
    m_Rulesets.ConfigRecSet = m_ConfigRecSet
    m_Rulesets.EmployeeClassRecSet = m_EmployeeClassRecSet
    m_Rulesets.EmployeeRecSet = m_EmployeeRecSet
    m_Rulesets.DepartmentRecSet = m_DepartmentRecSet
    m_Rulesets.ScheduleRecSet = m_ScheduleRecSet
    m_Rulesets.AttCodeRecSet = m_AttCodeRecSet
    

    Set RecalcRecSet = New ADODB.Recordset
    Set Update_RecalcRecSet = New ADODB.Recordset
    
    '
    ' build where statement
    '
    Screen.MousePointer = 13
    
    PayCodeWhereStr = BuildPaycodeWhereClause()
    
    If PayCodeWhereStr = "" Then
        Exit Sub
    End If
    
    
    whereStr = " where T.Pay_Date>='" + Format(m_StartDate, "yyyy/mm/dd") + "' and T.Pay_Date<='" + Format(m_EndDate, "yyyy/mm/dd") _
    + "' and " + PayCodeWhereStr
    
    For emp = 1 To LVSummary.listItems.Count
    
        m_Rulesets.SetEmployeeRecSetTobadge LVSummary.listItems(emp).SubItems(1)
    
        SQL = "select * from " & gApp.Database.Identifier & "day_hour_employee  t" + whereStr + " AND " + " T.Badge='" + LVSummary.listItems(emp).SubItems(1) _
        + "' order by Pay_Date,Pay_Date_In,Pay_Time_In"
                
        RecalcRecSet.Open SQL, gApp.Database.ADOConnection, adOpenStatic
        
        '
        ' if att officer is the user and pay officer has approved send warning and skip or cancel
        '
        continue = True
        If CheckForPayrollApproval(RecalcRecSet) Then
            result = MsgBox(LVSummary.listItems(emp).Text + " has payroll officer approved items. You can skip this employee or cancel the operation.", vbInformation + vbOKCancel)
            
            If result = vbCancel Then
                Exit Sub
            End If
            
            RecalcRecSet.Close
            continue = False
            
        End If
        
        If continue Then
        
            If Not (RecalcRecSet.EOF And RecalcRecSet.BOF) Then
        
                Update_RecalcRecSet.CursorLocation = adUseClient
                Update_RecalcRecSet.Open SQL, gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
                RollupRecalcRecSet RecalcRecSet, Update_RecalcRecSet
                                
                i = 1
                Update_RecalcRecSet.MoveFirst
                
                payDayTotal = 0
                lastpayDate = ""
                lastPayHours = 0
                totHours = 0
                
                '
                ' get overtime info
                '
                m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT

                
                If Cal_OT <> 0 Then
                    totHours = CalTotalHoursToDatev60(Update_RecalcRecSet!Pay_Date, Update_RecalcRecSet!Badge, DayCount, LastEndDate)
                Else
                    totHours = TotalHoursToDatev60(Update_RecalcRecSet!Pay_Date, Update_RecalcRecSet!Badge, LastEndDate)
                End If
                
                totHours = totHours + TotalNonOTSHoursForWeekv60(Update_RecalcRecSet!Pay_Date, Update_RecalcRecSet!Badge)

                Do While Not Update_RecalcRecSet.EOF
                    
                    If lastpayDate = Update_RecalcRecSet!Pay_Date Then
                        payDayTotal = payDayTotal + lastPayHours
                    Else
                    
                        If Cal_OT And (payDayTotal + lastPayHours) > 480 Then
                            totHours = totHours + 480
                        Else
                            totHours = totHours + payDayTotal + lastPayHours
                        End If
                        
                        payDayTotal = 0
                        lastpayDate = Update_RecalcRecSet!Pay_Date
                        
                        If LastEndDate < Update_RecalcRecSet!Pay_Date Then
                        
                            If Cal_OT <> 0 Then
                                totHours = CalTotalHoursToDatev60(Update_RecalcRecSet!Pay_Date, Update_RecalcRecSet!Badge, DayCount, LastEndDate)
                            Else
                                totHours = TotalHoursToDatev60(Update_RecalcRecSet!Pay_Date, Update_RecalcRecSet!Badge, LastEndDate)
                            End If
                            
                        Else
                        
                            If Update_RecalcRecSet!Pay_Hours > 0 Then
                              DayCount = DayCount + 1
                            End If
                            
                        End If
                        
                    End If
                    
                    lastPayHours = Update_RecalcRecSet!Pay_Hours
                    
                    m_Rulesets.CalculatePayItemsv60 Update_RecalcRecSet, totHours + payDayTotal, payDayTotal, DayCount, gApp.UserObject.UserID
                    
                    Update_RecalcRecSet.MoveNext
                    i = i + 1
                    
                Loop
                
                Update_RecalcRecSet.Close
                
            End If
            
        End If
        
        LVSummary.listItems(emp).Text = "***" + LVSummary.listItems(emp).Text
        LVSummary.Refresh
        RecalcRecSet.Close

    
    Next emp
          
    Screen.MousePointer = 0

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

Public Sub RollupRecalcRecSet(RecalcRecSet As ADODB.Recordset, Update_RecalcRecSet As ADODB.Recordset)
Dim deleteColl As Collection
Dim delPtr As Long
Dim i As Integer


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


    Set deleteColl = New Collection
    
    If RecalcRecSet.EOF And RecalcRecSet.BOF Then
        Exit Sub
    End If
    
    delPtr = 1
    RecalcRecSet.MoveFirst
    
    m_Rulesets.SetEmployeeRecSetTobadge RecalcRecSet!Badge
    
    '
    ' get overtime info
    '
    m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT

    Update_RecalcRecSet.MoveFirst

    Do While Not Update_RecalcRecSet.EOF
    
        If Trim(Update_RecalcRecSet!PayCode) = Trim(OverTime_PayCode) Then
            Update_RecalcRecSet!PayCode = Update_RecalcRecSet!init_paycode
        End If
        
        Update_RecalcRecSet.MoveNext
        
    Loop
    
    Update_RecalcRecSet.MoveFirst

    Do While Not RecalcRecSet.EOF
    
        If Not IsNull(RecalcRecSet!Parent_RowID) Then
            
            Update_RecalcRecSet.Find "ID='" + CStr(RecalcRecSet!Parent_RowID) + "'", 0, adSearchForward, 1
            
            If Not Update_RecalcRecSet.EOF Then
            
                Update_RecalcRecSet!Pay_Time_Out = RecalcRecSet!Pay_Time_Out
                
                If Not IsNull(RecalcRecSet!Scheduled_Time_Out) Then
                    Update_RecalcRecSet!Scheduled_Time_Out = RecalcRecSet!Scheduled_Time_Out
                    Update_RecalcRecSet!Scheduled_Date_Out = RecalcRecSet!Scheduled_Date_Out
                End If
                                
                Update_RecalcRecSet!Actual_Time_Out = RecalcRecSet!Actual_Time_Out
                Update_RecalcRecSet!System_Out = 0
                Update_RecalcRecSet!Clock_Hours = Update_RecalcRecSet!Clock_Hours + RecalcRecSet!Clock_Hours
                Update_RecalcRecSet!AO_Hours = Update_RecalcRecSet!AO_Hours + RecalcRecSet!AO_Hours
                Update_RecalcRecSet!Pay_Hours = Update_RecalcRecSet!Pay_Hours + RecalcRecSet!Pay_Hours
                Update_RecalcRecSet.Update
                deleteColl.Add delPtr
                
            End If
                 
        End If
        
        RecalcRecSet.MoveNext
        delPtr = delPtr + 1
            
    Loop
        
    
    For i = deleteColl.Count To 1 Step -1
        Update_RecalcRecSet.MoveFirst
        delPtr = deleteColl.item(i)
        Update_RecalcRecSet.Move delPtr - 1
        Update_RecalcRecSet.Delete
        Update_RecalcRecSet.Update
    Next i
        
        
End Sub


Public Function TotalNonOTSHoursForWeekv60(UpToDate As String, Badge As String) As Single
Dim FirstDayDate As String
Dim EndDayDate As String
Dim currentDay As Integer
Dim DayDiff As Integer
Dim prevDay As Integer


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


    '
    ' calculate hour in correct buckets
    '
    
    ' get overtime info
    '
    m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    currentDay = Weekday(UpToDate)

    'If currentDay = startDay Then
        'TotalNonOTSHoursForWeekv60 = 0
        'Exit Function
    'End If
    
   
    prevDay = Weekday(UpToDate)
    DayDiff = startDay - prevDay
    
    If DayDiff > 0 Then
        DayDiff = DayDiff - 7
    End If
    
    FirstDayDate = Format(DateAdd("d", DayDiff, UpToDate), "yyyy/mm/dd")
    EndDayDate = Format(DateAdd("d", 6, FirstDayDate), "yyyy/mm/dd")
    TotalNonOTSHoursForWeekv60 = m_Rulesets.GetTotalHoursOTSv60(Badge, FirstDayDate, EndDayDate)
    
End Function


Public Function TotalHoursToDate(UpToDate As String, Badge As String) As Single
Dim FirstDayDate As String
Dim EndDayDate As String
Dim currentDay As Integer
Dim DayDiff As Integer
Dim prevDay As Integer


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

    '
    ' calculate hour in correct buckets
    '
    
    ' get overtime info
    '
    m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    currentDay = Weekday(UpToDate)

    If currentDay = startDay Then
        TotalHoursToDate = 0
        Exit Function
    End If
    
    EndDayDate = Format(DateAdd("d", -1, UpToDate), "yyyy/mm/dd")
   
    prevDay = Weekday(EndDayDate)
    DayDiff = startDay - prevDay
    
    If DayDiff > 0 Then
        DayDiff = DayDiff - 7
    End If
    
    FirstDayDate = Format(DateAdd("d", DayDiff, EndDayDate), "yyyy/mm/dd")
    TotalHoursToDate = m_Rulesets.GetTotalHours(Badge, FirstDayDate, EndDayDate)
    
End Function
Public Function TotalHoursToDatev60(UpToDate As String, Badge As String, LastDayDate As String) As Single
Dim FirstDayDate As String
Dim EndDayDate As String
Dim currentDay As Integer
Dim DayDiff As Integer
Dim prevDay As Integer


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

    On Error GoTo TotalHoursToDatev60_ERROR
    '
    ' calculate hour in correct buckets
    '
    
    ' get overtime info
    '
    m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    
    currentDay = Weekday(UpToDate)
   
    prevDay = Weekday(UpToDate)
    DayDiff = startDay - prevDay
    
    If DayDiff > 0 Then
        DayDiff = DayDiff - 7
    End If
    
    FirstDayDate = Format(DateAdd("d", DayDiff, UpToDate), "yyyy/mm/dd")
    LastDayDate = Format(DateAdd("d", 6, FirstDayDate), "yyyy/mm/dd")
    
    If FirstDayDate = UpToDate Then
        TotalHoursToDatev60 = 0
        Exit Function
    End If
    
    EndDayDate = Format(DateAdd("d", -1, UpToDate), "yyyy/mm/dd")
    
    TotalHoursToDatev60 = m_Rulesets.GetTotalHours(Badge, FirstDayDate, EndDayDate)
    
    Exit Function
    
TotalHoursToDatev60_ERROR:

    TotalHoursToDatev60 = 0
    
End Function






Public Sub ResetItemsToRegHours(Update_RecalcRecSet As ADODB.Recordset)

On Error GoTo ResetItemsToRegHours_ERROR

    Update_RecalcRecSet.MoveFirst
    Do While Not Update_RecalcRecSet.EOF
    
        If (gApp.UserObject.AttOfficer And Update_RecalcRecSet!AO_Approval = 0) Or (gApp.UserObject.PayOfficer And Update_RecalcRecSet!Pay_Approval = 0) Then
        
            Update_RecalcRecSet!PayCode = Update_RecalcRecSet!init_paycode
            Update_RecalcRecSet.Update
            
        End If

        Update_RecalcRecSet.MoveNext
                
    Loop
    
    Exit Sub
    
    
ResetItemsToRegHours_ERROR:


End Sub

Public Function CheckForPayrollApproval(RecalcRecSet As ADODB.Recordset) As Boolean

    If (RecalcRecSet.EOF And RecalcRecSet.BOF) Or gApp.UserObject.PayOfficer Then
        CheckForPayrollApproval = False
        Exit Function
    End If
        
    RecalcRecSet.MoveFirst
    
    Do While Not RecalcRecSet.EOF
        If RecalcRecSet!Pay_Approval Then
            CheckForPayrollApproval = True
            Exit Function
        End If
        RecalcRecSet.MoveNext
    Loop
    
    
End Function

Public Function GetTotalAOHours(Badge As String, StartDate As String, EndDate As String, PayCode As String) As Single
Dim stQuery As ADODB.Command
Dim param As ADODB.Parameter

    Set stQuery = New ADODB.Command
    stQuery.ActiveConnection = gApp.Database.ADOConnection
    stQuery.CommandText = "GetAOTotalHours"
    stQuery.CommandType = adCmdStoredProc
    
    Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 20)
    param.Value = Badge
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("StartDate", adChar, adParamInput, 12)
    param.Value = StartDate
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("EndDate", adChar, adParamInput, 12)
    param.Value = EndDate
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("PayCode", adChar, adParamInput, 8)
    param.Value = PayCode
    stQuery.Parameters.Append param
    
    Set param = stQuery.CreateParameter("TotalHours", adSingle, adParamReturnValue)
    stQuery.Parameters.Append param
    
    stQuery.Execute
    
    
    If IsNull(stQuery(4)) Then
        GetTotalAOHours = 0
    Else
        GetTotalAOHours = stQuery(4)
    End If

End Function

Public Function BuildPaycodeWhereClause() As String

    If Not (m_PayCodesRecSet.BOF And m_PayCodesRecSet.EOF) Then
    
        m_PayCodesRecSet.MoveFirst
        
        Do While Not m_PayCodesRecSet.EOF

    
            If m_PayCodesRecSet!Count_Towards_Overtime = 1 And m_PayCodesRecSet!OTSplit = 1 Then
                BuildPaycodeWhereClause = BuildPaycodeWhereClause + " t.paycode='" + m_PayCodesRecSet!PayCode + "'"
                BuildPaycodeWhereClause = BuildPaycodeWhereClause + " or "
            End If
            
            m_PayCodesRecSet.MoveNext
            
        Loop
        
        
    End If
    
    If Len(BuildPaycodeWhereClause) > 0 Then
        BuildPaycodeWhereClause = "(" + Left(BuildPaycodeWhereClause, Len(BuildPaycodeWhereClause) - 4) + ")"
    End If
    
    
End Function

Public Sub CalculateWorkWeekDates()
Dim FirstDayDate As String
Dim EndDayDate As String
Dim currentDay As Integer
Dim DayDiff As Integer
Dim prevDay As Integer
Dim TodayDate As String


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

    '
    ' calculate hour in correct buckets
    '
    
    ' get overtime info
    '
    m_Rulesets.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    
    'TodayDate = Format(DateAdd("d", -1, UpToDate), "yyyy/mm/dd")
   
    prevDay = Weekday(TodayDate)
    DayDiff = startDay - prevDay
    
    If DayDiff > 0 Then
        DayDiff = DayDiff - 7
    End If
    
    If Weekly_Overtime Then
        m_StartDate = Format(DateAdd("d", DayDiff, TodayDate), "mm/dd/yyyy")
        m_EndDate = Format(DateAdd("d", 6, TodayDate), "mm/dd/yyyy")
    End If
    
End Sub

Private Sub VScroll1_Change()

    txtRelPayPeriod = VScroll1.Value * (-1)
    
End Sub

Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

    Set m_AttCodeRecSet = vNewValue
    
End Property


Public Property Let StartDate(ByVal vNewValue As Variant)

    m_StartDate = vNewValue
    
End Property


Public Property Let EndDate(ByVal vNewValue As Variant)

    m_EndDate = vNewValue
    
End Property

Public Sub SetBadge_Name(Badge As String, EmployeeName As String)


Dim tempitem As listitem
Dim tempitem2 As listitem

On Error GoTo LocalErr:

    stepCounter = 3
    ShowPanel

    LVSummary.listItems.Clear
    
    Set tempitem2 = LVSummary.listItems.Add(, , EmployeeName)
    tempitem2.SubItems(1) = Badge
            
    txtSumStartdate.Text = m_StartDate
    txtSumStopdate.Text = m_EndDate
    dtStartDate.Value = m_StartDate
    dtEndDate.Value = m_EndDate

    
LocalErr:
    
    
End Sub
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
