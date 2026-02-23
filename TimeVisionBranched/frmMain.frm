VERSION 5.00
Object = "{15138B51-7EB6-11D0-9BB7-0000C0F04C96}#1.0#0"; "SSLstBar.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmMain 
   Caption         =   "TimeLab Enterprise"
   ClientHeight    =   10650
   ClientLeft      =   5790
   ClientTop       =   -195
   ClientWidth     =   19800
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10650
   ScaleWidth      =   19800
   Visible         =   0   'False
   WindowState     =   2  'Maximized
   Begin TLEnterprise.ucDeptMain ucDeptMain1 
      Height          =   972
      Left            =   8160
      TabIndex        =   20
      Top             =   2760
      Visible         =   0   'False
      Width           =   2052
      _ExtentX        =   3625
      _ExtentY        =   1720
   End
   Begin TLEnterprise.ucJobMain ucJobMain1 
      Height          =   972
      Left            =   6120
      TabIndex        =   19
      Top             =   5160
      Visible         =   0   'False
      Width           =   2052
      _ExtentX        =   3625
      _ExtentY        =   1720
   End
   Begin TLEnterprise.ucAttendLevel ucAttendLevel1 
      Height          =   975
      Left            =   3600
      TabIndex        =   18
      Top             =   5160
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   1720
   End
   Begin TLEnterprise.ucShiftDiff ucShiftDiff1 
      Height          =   975
      Left            =   1320
      TabIndex        =   17
      Top             =   5160
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   1720
   End
   Begin TLEnterprise.ucEmplCodeMain ucEmplCodeMain1 
      Height          =   1215
      Left            =   1440
      TabIndex        =   6
      Top             =   0
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   5741
      _ExtentY        =   3625
   End
   Begin TLEnterprise.ucScheduleMain ucScheduleMain1 
      Height          =   1095
      Left            =   5880
      TabIndex        =   11
      Top             =   120
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   1085
      _ExtentY        =   3836
   End
   Begin TLEnterprise.ucAttendCode ucAttendCode1 
      Height          =   1095
      Left            =   8040
      TabIndex        =   16
      Top             =   3960
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   2143
   End
   Begin TLEnterprise.ucScheduleViewer ucScheduleViewer1 
      Height          =   1095
      Left            =   5880
      TabIndex        =   15
      Top             =   3960
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   4471
      _ExtentY        =   2143
   End
   Begin TLEnterprise.ucShiftMain ucShiftMain1 
      Height          =   1215
      Left            =   3600
      TabIndex        =   9
      Top             =   2640
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   6588
      _ExtentY        =   2355
   End
   Begin TLEnterprise.ucCostCenter ucCostCenter1 
      Height          =   1095
      Left            =   1320
      TabIndex        =   14
      Top             =   3960
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   2566
   End
   Begin TLEnterprise.ucExportPay ucExportPay1 
      Height          =   1215
      Left            =   7920
      TabIndex        =   12
      Top             =   1320
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   9763
      _ExtentY        =   4683
   End
   Begin TLEnterprise.ucPayPeriod ucPayPeriod1 
      Height          =   1215
      Left            =   5880
      TabIndex        =   13
      Top             =   2640
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   3201
   End
   Begin TLEnterprise.ucSysConfigMain ucSysConfigMain1 
      Height          =   1095
      Left            =   3600
      TabIndex        =   8
      Top             =   120
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   5106
      _ExtentY        =   2143
   End
   Begin TLEnterprise.ucPayCodeMain ucPayCodeMain1 
      Height          =   1215
      Left            =   1320
      TabIndex        =   5
      Top             =   1320
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   5953
      _ExtentY        =   2990
   End
   Begin TLEnterprise.ucEmployeeMain ucEmployeeMain1 
      Height          =   1215
      Left            =   3600
      TabIndex        =   7
      Top             =   1320
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   4683
      _ExtentY        =   4260
   End
   Begin TLEnterprise.ucTimeData ucTimeData1 
      Height          =   1215
      Left            =   1320
      TabIndex        =   10
      Top             =   2640
      Width           =   2175
      _ExtentX        =   6588
      _ExtentY        =   3201
   End
   Begin TLEnterprise.ucUserMain ucUserMain1 
      Height          =   1095
      Left            =   7920
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   5318
      _ExtentY        =   4048
   End
   Begin VB.PictureBox picStatus 
      Align           =   2  'Align Bottom
      Height          =   400
      Left            =   0
      ScaleHeight     =   345
      ScaleWidth      =   19740
      TabIndex        =   0
      Top             =   10245
      Width           =   19800
      Begin ComctlLib.ProgressBar pbTask 
         Height          =   315
         Left            =   8040
         TabIndex        =   1
         Top             =   0
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         _Version        =   327682
         Appearance      =   1
         Max             =   4
      End
      Begin VB.Label lbTaskDescrip 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Idle    "
         Height          =   315
         Left            =   480
         TabIndex        =   2
         Top             =   15
         Width           =   6135
      End
   End
   Begin Listbar.SSListBar SSListBar1 
      Align           =   3  'Align Left
      Height          =   10245
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   18071
      _Version        =   65537
      BackColor       =   14803427
      ForeColor       =   0
      PictureBackgroundUseMask=   -1  'True
      OLEDragMode     =   1
      OLEDropMode     =   2
      GroupCount      =   2
      IconsLargeCount =   29
      IconsUseMask    =   -1  'True
      Image(1).Index  =   1
      Image(1).Picture=   "frmMain.frx":0CCA
      Image(2).Index  =   2
      Image(2).Picture=   "frmMain.frx":191C
      Image(3).Index  =   3
      Image(3).Picture=   "frmMain.frx":256E
      Image(4).Index  =   4
      Image(4).Picture=   "frmMain.frx":31C0
      Image(5).Index  =   5
      Image(5).Picture=   "frmMain.frx":3E12
      Image(6).Index  =   6
      Image(6).Picture=   "frmMain.frx":4A64
      Image(7).Index  =   7
      Image(7).Picture=   "frmMain.frx":56B6
      Image(8).Index  =   8
      Image(8).Picture=   "frmMain.frx":6308
      Image(9).Index  =   9
      Image(9).Picture=   "frmMain.frx":6F5A
      Image(10).Index =   10
      Image(10).Picture=   "frmMain.frx":7BAC
      Image(11).Index =   11
      Image(11).Picture=   "frmMain.frx":87FE
      Image(12).Index =   12
      Image(12).Picture=   "frmMain.frx":9450
      Image(13).Index =   13
      Image(13).Picture=   "frmMain.frx":A0A2
      Image(14).Index =   14
      Image(14).Picture=   "frmMain.frx":ACF4
      Image(15).Index =   15
      Image(15).Picture=   "frmMain.frx":B946
      Image(16).Index =   16
      Image(16).Picture=   "frmMain.frx":C598
      Image(17).Index =   17
      Image(17).Picture=   "frmMain.frx":D1EA
      Image(18).Index =   18
      Image(18).Picture=   "frmMain.frx":DE3C
      Image(19).Index =   19
      Image(19).Picture=   "frmMain.frx":EA8E
      Image(20).Index =   20
      Image(20).Picture=   "frmMain.frx":F6E0
      Image(21).Index =   21
      Image(21).Picture=   "frmMain.frx":12732
      Image(22).Index =   22
      Image(22).Picture=   "frmMain.frx":42784
      Image(23).Index =   23
      Image(23).Picture=   "frmMain.frx":727D6
      Image(24).Index =   24
      Image(24).Picture=   "frmMain.frx":A2828
      Image(25).Index =   25
      Image(25).Picture=   "frmMain.frx":A587A
      Image(26).Index =   26
      Image(26).Picture=   "frmMain.frx":A88CC
      Image(27).Index =   27
      Image(27).Picture=   "frmMain.frx":AB91E
      Image(28).Index =   28
      Image(28).Picture=   "frmMain.frx":AE970
      Image(29).Index =   29
      Image(29).Picture=   "frmMain.frx":B19C2
      Groups(1).ItemCount=   5
      Groups(1).BackColor=   14803427
      Groups(1).ForeColor=   0
      Groups(1).PictureBackgroundUseMask=   -1  'True
      Groups(1).CurrentGroup=   -1  'True
      Groups(1).Caption=   "User"
      Groups(1).ListItems(1).ForeColorSource=   1
      Groups(1).ListItems(1).ForeColor=   0
      Groups(1).ListItems(1).Text=   "Time Cards"
      Groups(1).ListItems(1).IconLarge=   22
      Groups(1).ListItems(2).Index=   2
      Groups(1).ListItems(2).ForeColorSource=   1
      Groups(1).ListItems(2).ForeColor=   0
      Groups(1).ListItems(2).Text=   "Reports"
      Groups(1).ListItems(2).IconLarge=   8
      Groups(1).ListItems(3).Index=   3
      Groups(1).ListItems(3).ForeColorSource=   1
      Groups(1).ListItems(3).ForeColor=   0
      Groups(1).ListItems(3).Text=   "Shift Builder"
      Groups(1).ListItems(3).IconLarge=   10
      Groups(1).ListItems(4).Index=   4
      Groups(1).ListItems(4).ForeColorSource=   1
      Groups(1).ListItems(4).ForeColor=   0
      Groups(1).ListItems(4).Text=   "Scheduler Builder"
      Groups(1).ListItems(4).IconLarge=   9
      Groups(1).ListItems(5).Index=   5
      Groups(1).ListItems(5).ForeColorSource=   1
      Groups(1).ListItems(5).ForeColor=   0
      Groups(1).ListItems(5).Text=   "Payroll Export"
      Groups(1).ListItems(5).IconLarge=   29
      Groups(2).Index =   2
      Groups(2).ItemCount=   12
      Groups(2).BackColor=   14803427
      Groups(2).ForeColor=   0
      Groups(2).PictureBackgroundUseMask=   -1  'True
      Groups(2).Caption=   "Maintenance"
      Groups(2).ListItems(1).ForeColorSource=   1
      Groups(2).ListItems(1).ForeColor=   0
      Groups(2).ListItems(1).Text=   "Users"
      Groups(2).ListItems(1).IconLarge=   21
      Groups(2).ListItems(2).Index=   2
      Groups(2).ListItems(2).ForeColorSource=   1
      Groups(2).ListItems(2).ForeColor=   0
      Groups(2).ListItems(2).Text=   "Employees"
      Groups(2).ListItems(2).IconLarge=   24
      Groups(2).ListItems(3).Index=   3
      Groups(2).ListItems(3).ForeColorSource=   1
      Groups(2).ListItems(3).ForeColor=   0
      Groups(2).ListItems(3).Text=   "Pay Codes"
      Groups(2).ListItems(3).IconLarge=   6
      Groups(2).ListItems(4).Index=   4
      Groups(2).ListItems(4).ForeColorSource=   1
      Groups(2).ListItems(4).ForeColor=   0
      Groups(2).ListItems(4).Text=   "Pay Periods"
      Groups(2).ListItems(4).IconLarge=   27
      Groups(2).ListItems(5).Index=   5
      Groups(2).ListItems(5).ForeColorSource=   1
      Groups(2).ListItems(5).ForeColor=   0
      Groups(2).ListItems(5).Text=   "Departments"
      Groups(2).ListItems(5).IconLarge=   3
      Groups(2).ListItems(6).Index=   6
      Groups(2).ListItems(6).ForeColorSource=   1
      Groups(2).ListItems(6).ForeColor=   0
      Groups(2).ListItems(6).Text=   "Cost Center"
      Groups(2).ListItems(6).IconLarge=   15
      Groups(2).ListItems(7).Index=   7
      Groups(2).ListItems(7).ForeColorSource=   1
      Groups(2).ListItems(7).ForeColor=   0
      Groups(2).ListItems(7).Text=   "Employee Classes"
      Groups(2).ListItems(7).IconLarge=   28
      Groups(2).ListItems(8).Index=   8
      Groups(2).ListItems(8).ForeColorSource=   1
      Groups(2).ListItems(8).ForeColor=   0
      Groups(2).ListItems(8).Text=   "Attendance Codes"
      Groups(2).ListItems(8).IconLarge=   26
      Groups(2).ListItems(9).Index=   9
      Groups(2).ListItems(9).ForeColorSource=   1
      Groups(2).ListItems(9).ForeColor=   0
      Groups(2).ListItems(9).Text=   "Shift Differential"
      Groups(2).ListItems(9).IconLarge=   17
      Groups(2).ListItems(10).Index=   10
      Groups(2).ListItems(10).ForeColorSource=   1
      Groups(2).ListItems(10).ForeColor=   0
      Groups(2).ListItems(10).Text=   "Attendance Level"
      Groups(2).ListItems(10).IconLarge=   18
      Groups(2).ListItems(11).Index=   11
      Groups(2).ListItems(11).Text=   "Job Codes"
      Groups(2).ListItems(11).IconLarge=   19
      Groups(2).ListItems(12).Index=   12
      Groups(2).ListItems(12).Text=   "Configuration"
      Groups(2).ListItems(12).IconLarge=   25
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuIntellisync_Setup 
         Caption         =   "&IntelliSync Setup..."
      End
      Begin VB.Menu mnuCompanies 
         Caption         =   "&Switch Companies"
      End
      Begin VB.Menu munExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuTimeCard 
      Caption         =   "&Time Cards"
      Begin VB.Menu mnuRecalc 
         Caption         =   "&Recalculate Overtime"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuSwitchView 
         Caption         =   "S&witch View"
      End
      Begin VB.Menu mnuFillsch 
         Caption         =   "&Fill with Scheduled Time"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuAudit 
         Caption         =   "A&udit Trail"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuShift 
         Caption         =   "Shift &Times Down"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuUndoOT 
         Caption         =   "&UnDo Overtime"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu mnuUserPreferences 
      Caption         =   "&User Preferences"
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuContents 
         Caption         =   "&Contents"
      End
      Begin VB.Menu mnuAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private controlColl As Collection
Private m_EmployeeRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_UserAllRecSet As ADODB.Recordset
Private m_CopyUserRecSet As ADODB.Recordset
Private m_SchedRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_HolidaysRecSet As ADODB.Recordset
Private m_DepartmentRecSet As ADODB.Recordset
Private m_CostCenterRecSet As ADODB.Recordset
Private m_EmplCodeRecSet As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset
Private m_ShiftRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset
Private m_PayPeriodTypeRecSet As ADODB.Recordset
Private m_ScheduleMoverRecSet As ADODB.Recordset
Private m_AttendCodeRecSet As ADODB.Recordset
Private m_DeptUserMapRecSet As ADODB.Recordset
Private m_ShiftDiffGroupRecSet As ADODB.Recordset
Private m_DeptMapWhereStr As String
Private m_EmployeeMapRecSet As ADODB.Recordset
Private m_AttendLevelRecSet As ADODB.Recordset
Private m_JobCodeRecSet As ADODB.Recordset
Private m_CompanyRecSet As ADODB.Recordset

Private m_Alias As ADODB.Recordset
Private m_TAPermissionsRecset As ADODB.Recordset
Private m_ProfileRecset As ADODB.Recordset


Public Sub HideAllControls()
Dim wpControl As Control

        For Each wpControl In controlColl
            wpControl.Visible = False
        Next
            
End Sub

Private Sub Form_Load()

    '
    ' add all controls to the control collection
    '
    
    Set controlColl = New Collection
    controlColl.Add ucTimeData1
    controlColl.Add ucEmployeeMain1
    controlColl.Add ucUserMain1
    controlColl.Add ucScheduleMain1
    controlColl.Add ucExportPay1
    controlColl.Add ucDeptMain1
    controlColl.Add ucCostCenter1
    controlColl.Add ucEmplCodeMain1
    controlColl.Add ucPayCodeMain1
    controlColl.Add ucSysConfigMain1
    controlColl.Add ucPayPeriod1
    controlColl.Add ucShiftMain1
    controlColl.Add ucScheduleViewer1
    controlColl.Add ucAttendCode1
    controlColl.Add ucShiftDiff1
    controlColl.Add ucAttendLevel1
    controlColl.Add ucJobMain1
    
    '
    ' set permissions
    '
    
    SetPermissions
    
    '
    ' set control init properties
    '
    InitControls
    
    '
    ' set intellisync menu item
    '
    mnuIntellisync_Setup.Enabled = gApp.IsIntellisyncPresent
    
    'link to help file
    App.HelpFile = App.path & "\TLE Help\tle_help.hlp"
    
    Me.Caption = "TimeVision Enterprise - Time card editor ***  Location:" + gApp.CompanyName
    
End Sub
Private Sub Form_Resize()
Dim wpControl As Control

    If Me.WindowState = 1 Then
        Exit Sub
    End If
    
    For Each wpControl In controlColl
    
        wpControl.Top = 10
        wpControl.Left = SSListBar1.width + 100
        wpControl.width = Me.width - 1400
        wpControl.Height = Me.Height - 1400
        
    Next
        
End Sub

Public Sub InitControls()
Dim result As Boolean
    
    '
    ' Check to make sure OpenKeysets works.
    '
    
    result = OpenKeysets
    OpenDeptMapRecSet
    
    If Not result Then Exit Sub
        
    ucEmployeeMain1.UserRecSet = m_UserRecSet
    ucEmployeeMain1.EmployeeRecSet = m_EmployeeRecSet
    ucEmployeeMain1.DeptRecSet = m_DepartmentRecSet
    ucEmployeeMain1.CostCenterRecSet = m_CostCenterRecSet
    ucEmployeeMain1.EmplCodeRecSet = m_EmplCodeRecSet
    ucEmployeeMain1.PayCodeRecSet = m_PayCodeRecSet
    ucEmployeeMain1.ConfigRecSet = m_ConfigRecSet
    ucEmployeeMain1.HolidaysRecSet = m_HolidaysRecSet
    ucEmployeeMain1.ScheduleRecSet = m_SchedRecSet
    ucEmployeeMain1.AliasRecSet = m_Alias
    ucEmployeeMain1.AttCodeRecSet = m_AttendCodeRecSet
    ucEmployeeMain1.SDGroupRecSet = m_ShiftDiffGroupRecSet
    ucEmployeeMain1.PayPeriodRecSet = m_PayPeriodRecSet
    ucEmployeeMain1.lbStatus = lbTaskDescrip
    ucEmployeeMain1.pbStatus = pbTask
    
    ucUserMain1.EmployeeRecSet = m_EmployeeRecSet
    ucUserMain1.UserRecSet = m_UserAllRecSet
    ucUserMain1.CopyUserRecSet = m_CopyUserRecSet
    ucUserMain1.DeptRecSet = m_DepartmentRecSet
    
    ucTimeData1.EmployeeRecSet = m_EmployeeRecSet
    ucTimeData1.ConfigRecSet = m_ConfigRecSet
    ucTimeData1.UserRecSet = m_UserRecSet
    ucTimeData1.PayCodeRecSet = m_PayCodeRecSet
    ucTimeData1.PayPeriodRecSet = m_PayPeriodRecSet
    ucTimeData1.DeptRecSet = m_DepartmentRecSet
    ucTimeData1.EmployeeClassRecSet = m_EmplCodeRecSet
    ucTimeData1.lbStatus = lbTaskDescrip
    ucTimeData1.pbStatus = pbTask
    ucTimeData1.TAPermissionsRecset = m_TAPermissionsRecset
    ucTimeData1.CostCenterRecSet = m_CostCenterRecSet
    ucTimeData1.AttCodeRecSet = m_AttendCodeRecSet
    ucTimeData1.ProfileRecSet = m_ProfileRecset
    ucTimeData1.SwitchMode GetSwitchMode, False
    ucTimeData1.HideColumns
    ucTimeData1.SizeColumns
    ucTimeData1.GetLockOutDate
    ucTimeData1.DeptUserMapRecSet = m_DeptUserMapRecSet
    ucTimeData1.DeptMapWhereStr = m_DeptMapWhereStr
    ucTimeData1.JobCodeRecSet = m_JobCodeRecSet
    
    ucExportPay1.EmployeeRecSet = m_EmployeeRecSet
    ucExportPay1.PayCodeRecSet = m_PayCodeRecSet
    ucExportPay1.ScheduleRecSet = m_SchedRecSet
    ucExportPay1.PayPeriodRecSet = m_PayPeriodRecSet
    ucExportPay1.PayPeriodTypeRecSet = m_PayPeriodTypeRecSet
    ucExportPay1.lbStatus = lbTaskDescrip
    ucExportPay1.pbStatus = pbTask

    
    ucScheduleMain1.EmployeeRecSet = m_EmployeeRecSet
    ucScheduleMain1.ScheduleRecSet = m_SchedRecSet
    ucScheduleMain1.UserRecSet = m_UserRecSet
    ucScheduleMain1.ShiftRecset = m_ShiftRecSet
    ucScheduleMain1.DeptMapWhereStr = m_DeptMapWhereStr
        
    ucDeptMain1.EmployeeRecSet = m_EmployeeRecSet
    ucDeptMain1.DeptRecSet = m_DepartmentRecSet
    ucDeptMain1.PayCodeRecSet = m_PayCodeRecSet
    ucDeptMain1.ConfigRecSet = m_ConfigRecSet
    ucDeptMain1.HolidaysRecSet = m_HolidaysRecSet
    ucDeptMain1.lbStatus = lbTaskDescrip
    ucDeptMain1.pbStatus = pbTask
    
    ucEmplCodeMain1.EmployeeRecSet = m_EmployeeRecSet
    ucEmplCodeMain1.EmplCodeRecSet = m_EmplCodeRecSet
    ucEmplCodeMain1.PayCodeRecSet = m_PayCodeRecSet
    ucEmplCodeMain1.ConfigRecSet = m_ConfigRecSet
    ucEmplCodeMain1.HolidaysRecSet = m_HolidaysRecSet
    ucEmplCodeMain1.lbStatus = lbTaskDescrip
    ucEmplCodeMain1.pbStatus = pbTask

    ucPayCodeMain1.PayCodeRecSet = m_PayCodeRecSet
    ucPayCodeMain1.lbStatus = lbTaskDescrip
    ucPayCodeMain1.pbStatus = pbTask
    
    ucSysConfigMain1.SystemRecSet = m_ConfigRecSet
    ucSysConfigMain1.PayCodeRecSet = m_PayCodeRecSet
    ucSysConfigMain1.HolidaysRecSet = m_HolidaysRecSet
    ucSysConfigMain1.lbStatus = lbTaskDescrip
    ucSysConfigMain1.pbStatus = pbTask
    
    ucShiftMain1.DeptRecSet = m_DepartmentRecSet
    ucShiftMain1.PayCodeRecSet = m_PayCodeRecSet
    ucShiftMain1.ShiftRecset = m_ShiftRecSet
    ucShiftMain1.UserRecSet = m_UserRecSet
    ucShiftMain1.lbStatus = lbTaskDescrip
    ucShiftMain1.pbStatus = pbTask
    
    ucPayPeriod1.PayPeriodRecSet = m_PayPeriodRecSet
    ucPayPeriod1.PayPeriodTypeRecSet = m_PayPeriodTypeRecSet
    
    ucCostCenter1.CostCenterRecSet = m_CostCenterRecSet
    ucCostCenter1.EmployeeRecSet = m_EmployeeRecSet
    ucCostCenter1.PayCodeRecSet = m_PayCodeRecSet
    ucCostCenter1.ConfigRecSet = m_ConfigRecSet
    ucCostCenter1.HolidaysRecSet = m_HolidaysRecSet
    ucCostCenter1.lbStatus = lbTaskDescrip
    ucCostCenter1.pbStatus = pbTask
    
    ucScheduleViewer1.PayCodeRecSet = m_PayCodeRecSet
    ucScheduleViewer1.PayPeriodRecSet = m_PayPeriodRecSet
    ucScheduleViewer1.EmplCodeRecSet = m_EmplCodeRecSet
    ucScheduleViewer1.DeptRecSet = m_DepartmentRecSet
    ucScheduleViewer1.EmployeeRecSet = m_EmployeeRecSet
    ucScheduleViewer1.ShiftRecset = m_ShiftRecSet
    ucScheduleViewer1.ConfigRecSet = m_ConfigRecSet
    ucScheduleViewer1.ScheduleRecSet = m_SchedRecSet
    ucScheduleViewer1.lbStatus = lbTaskDescrip
    ucScheduleViewer1.pbStatus = pbTask
    
    ucAttendCode1.AttendCodeRecSet = m_AttendCodeRecSet
    
    ucAttendLevel1.AttendLevelRecSet = m_AttendLevelRecSet
    ucAttendLevel1.ConfigRecSet = m_ConfigRecSet
    ucAttendLevel1.AttendCodeRecSet = m_AttendCodeRecSet
    
    frmAudit.UserRecSet = m_UserRecSet
    
    ucShiftDiff1.ShiftDiffGroupRecSet = m_ShiftDiffGroupRecSet
    ucShiftDiff1.PayCodeRecSet = m_PayCodeRecSet
    
    ucJobMain1.JobCodeRecSet = m_JobCodeRecSet
    
End Sub

Private Function GetSwitchMode() As Integer

    If Not (m_UserRecSet.BOF And m_UserRecSet.EOF) Then
        m_UserRecSet.MoveFirst
        
        Do Until m_UserRecSet.EOF
        
            If Trim(UCase(m_UserRecSet!ID)) = Trim(UCase(gApp.UserID)) Then
        
                GetSwitchMode = m_UserRecSet!timecard_view
                Exit Function
            
            End If
            
            m_UserRecSet.MoveNext
            
        Loop
        
    End If
    
    GetSwitchMode = 0
    
End Function

Private Function OpenKeysets() As Boolean
Dim strSection As String 'Used for Error Handler to determine section of code. tkr

On Error GoTo OpenKeysets_ERROR
    '
    ' create dynaset from employee table
    '
    
    strSection = "EmployeeRecordset"
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.CursorType = adOpenKeyset
    m_EmployeeRecSet.LockType = adLockOptimistic
    
    m_EmployeeRecSet.Open "Select * from " & gApp.Database.Identifier & "employee order by ID", gApp.Database.ADOConnection

    '
    ' Create recordset from user table. tkr
    '
    
    strSection = "UserRecordset"
    Set m_UserRecSet = New ADODB.Recordset
    
    m_UserRecSet.CursorLocation = adUseClient
    m_UserRecSet.CursorType = adOpenKeyset
    m_UserRecSet.LockType = adLockOptimistic
    
    Set m_UserAllRecSet = New ADODB.Recordset
    
    m_UserAllRecSet.CursorLocation = adUseClient
    m_UserAllRecSet.CursorType = adOpenKeyset
    m_UserAllRecSet.LockType = adLockOptimistic
    
    Set m_CopyUserRecSet = New ADODB.Recordset
    
    m_CopyUserRecSet.CursorLocation = adUseClient
    m_CopyUserRecSet.CursorType = adOpenStatic
    m_CopyUserRecSet.LockType = adLockReadOnly

    m_UserRecSet.Open "Select * from " & gApp.Database.Identifier & "users where inactive = 0 order by lastname,firstname", gApp.Database.ADOConnection
    m_CopyUserRecSet.Open "Select * from " & gApp.Database.Identifier & "users where inactive = 0", gApp.Database.ADOConnection
    m_UserAllRecSet.Open "Select * from " & gApp.Database.Identifier & "users order by lastname,firstname", gApp.Database.ADOConnection

    '
    '------------------------------------------------'
    ' m_SchedRecSet now opened with mapping filter.  '
    '------------------------------------------------'
    '
    strSection = "ShiftRecordset"
    OpenSchedMapRecSet gApp.UserID
    
    '
    ' create dynaset from paycode table
    '
    
    strSection = "PaycodeRecordset"
    Set m_PayCodeRecSet = New ADODB.Recordset
    m_PayCodeRecSet.CursorLocation = adUseClient
    m_PayCodeRecSet.CursorType = adOpenKeyset
    m_PayCodeRecSet.LockType = adLockOptimistic
    
    m_PayCodeRecSet.Open "Select * from " & gApp.Database.Identifier & "PayCode", gApp.Database.ADOConnection
    
    '----------------------------------------------------'
    ' m_ShiftRecSet now opened with mapping filter.      '
    '----------------------------------------------------'
    
    strSection = "ShiftRecordset"
    OpenShiftMapRecSet gApp.UserID
            
    '
    ' create dynaset from holiday table
    '
    Set m_HolidaysRecSet = New ADODB.Recordset
    m_HolidaysRecSet.CursorLocation = adUseClient
    m_HolidaysRecSet.CursorType = adOpenKeyset
    m_HolidaysRecSet.LockType = adLockOptimistic

    m_HolidaysRecSet.Open "Select * from " & gApp.Database.Identifier & "Holidays", gApp.Database.ADOConnection
    
    '
    ' Create dynaset from department table
    '
    
    strSection = "DepartmentRecordset"
    Set m_DepartmentRecSet = New ADODB.Recordset
    m_DepartmentRecSet.CursorLocation = adUseClient
    m_DepartmentRecSet.CursorType = adOpenKeyset
    m_DepartmentRecSet.LockType = adLockOptimistic

    m_DepartmentRecSet.Open "Select * from " & gApp.Database.Identifier & "Department order by Description", gApp.Database.ADOConnection
    
    '
    ' Create dynaset from Cost_Center table
    '
    
    strSection = "CostCenterRecordset"
    Set m_CostCenterRecSet = New ADODB.Recordset
    m_CostCenterRecSet.CursorLocation = adUseClient
    m_CostCenterRecSet.CursorType = adOpenKeyset
    m_CostCenterRecSet.LockType = adLockOptimistic

    m_CostCenterRecSet.Open "Select * from " & gApp.Database.Identifier & "Cost_Center order by Description", gApp.Database.ADOConnection
    
    '
    ' create dynaset from employee class table
    '
    strSection = "EmployeeCodeRecset"
    Set m_EmplCodeRecSet = New ADODB.Recordset
    m_EmplCodeRecSet.CursorLocation = adUseClient
    m_EmplCodeRecSet.CursorType = adOpenKeyset
    m_EmplCodeRecSet.LockType = adLockOptimistic

    m_EmplCodeRecSet.Open "Select * from " & gApp.Database.Identifier & "EmployeeClasses", gApp.Database.ADOConnection
    
    '
    ' create dynaset from Pay Period table
    '
    strSection = "PayPeriodRecset"
    Set m_PayPeriodRecSet = New ADODB.Recordset
    m_PayPeriodRecSet.CursorLocation = adUseClient
    m_PayPeriodRecSet.CursorType = adOpenKeyset
    m_PayPeriodRecSet.LockType = adLockOptimistic

    m_PayPeriodRecSet.Open "Select * from " & gApp.Database.Identifier & "Pay_Period", gApp.Database.ADOConnection
    
    '
    ' create dynaset from Schedule Mover table
    '
    strSection = "ScheduleMoverRecset"
    Set m_ScheduleMoverRecSet = New ADODB.Recordset
    m_ScheduleMoverRecSet.CursorLocation = adUseClient
    m_ScheduleMoverRecSet.CursorType = adOpenKeyset
    m_ScheduleMoverRecSet.LockType = adLockOptimistic

    m_ScheduleMoverRecSet.Open "Select * from " & gApp.Database.Identifier & "ScheduleMover", gApp.Database.ADOConnection
 
    '
    ' create Static from Pay Period Type table
    '
    strSection = "PayPeriodTypeRecset"
    Set m_PayPeriodTypeRecSet = New ADODB.Recordset
    m_PayPeriodTypeRecSet.CursorLocation = adUseClient
    m_PayPeriodTypeRecSet.CursorType = adOpenStatic
    m_PayPeriodTypeRecSet.LockType = adLockReadOnly

    m_PayPeriodTypeRecSet.Open "Select * from " & gApp.Database.Identifier & "Pay_Period_Type", gApp.Database.ADOConnection
    
    '
    ' create dynaset from system configuration table
    '
    strSection = "ConfigRecSet"
    Set m_ConfigRecSet = New ADODB.Recordset
    m_ConfigRecSet.CursorLocation = adUseClient
    m_ConfigRecSet.CursorType = adOpenKeyset
    m_ConfigRecSet.LockType = adLockOptimistic
    
    m_ConfigRecSet.Open "Select * from " & gApp.Database.Identifier & "Config", gApp.Database.ADOConnection
    '
    ' create dynaset from badge_map table
    '
    strSection = "Alias|Badge_Map Table"
    Set m_Alias = New ADODB.Recordset
    m_Alias.CursorLocation = adUseClient
    m_Alias.CursorType = adOpenKeyset
    m_Alias.LockType = adLockOptimistic

    m_Alias.Open "Select * from " & gApp.Database.Identifier & "Badge_Map", gApp.Database.ADOConnection

    '
    ' create dynaset from badge_map table
    '
    strSection = "Alias|Badge_Map Table"
    Set m_TAPermissionsRecset = New ADODB.Recordset
    m_TAPermissionsRecset.CursorLocation = adUseClient
    m_TAPermissionsRecset.CursorType = adOpenKeyset
    m_TAPermissionsRecset.LockType = adLockOptimistic

    m_TAPermissionsRecset.Open "Select * from " & gApp.Database.Identifier & "Employee_Permissions where Users_ID='" + gApp.UserID + "'", gApp.Database.ADOConnection


    '
    ' create dynaset from profile  table
    '
    strSection = "Profile Table"
    Set m_ProfileRecset = New ADODB.Recordset
    m_ProfileRecset.CursorLocation = adUseClient
    m_ProfileRecset.CursorType = adOpenKeyset
    m_ProfileRecset.LockType = adLockOptimistic

    m_ProfileRecset.Open "Select * from " & gApp.Database.Identifier & "TimeEditProfiles where Users_ID='" + gApp.UserID + "'", gApp.Database.ADOConnection

    strSection = "Attendance Code Table"
    Set m_AttendCodeRecSet = New ADODB.Recordset
    m_AttendCodeRecSet.CursorLocation = adUseClient
    m_AttendCodeRecSet.CursorType = adOpenKeyset
    m_AttendCodeRecSet.LockType = adLockOptimistic

    m_AttendCodeRecSet.Open "Select * from " & gApp.Database.Identifier & "ATTENDANCECODE", gApp.Database.ADOConnection

    strSection = "Attendance Level Table"
    Set m_AttendLevelRecSet = New ADODB.Recordset
    m_AttendLevelRecSet.CursorLocation = adUseClient
    m_AttendLevelRecSet.CursorType = adOpenKeyset
    m_AttendLevelRecSet.LockType = adLockOptimistic

    m_AttendLevelRecSet.Open "Select * from " & gApp.Database.Identifier & "ATTENDANCELEVEL order by id", gApp.Database.ADOConnection

    strSection = "Shift Diff Group Table"
    Set m_ShiftDiffGroupRecSet = New ADODB.Recordset
    m_ShiftDiffGroupRecSet.CursorLocation = adUseClient
    m_ShiftDiffGroupRecSet.CursorType = adOpenKeyset
    m_ShiftDiffGroupRecSet.LockType = adLockOptimistic

    m_ShiftDiffGroupRecSet.Open "Select * from " & gApp.Database.Identifier & "SHIFTDIFF_GROUP", gApp.Database.ADOConnection
    
    strSection = "Job Table"
    Set m_JobCodeRecSet = New ADODB.Recordset
    m_JobCodeRecSet.CursorLocation = adUseClient
    m_JobCodeRecSet.CursorType = adOpenKeyset
    m_JobCodeRecSet.LockType = adLockOptimistic

    m_JobCodeRecSet.Open "Select * from " & gApp.Database.Identifier & "JobCode order by Description ", gApp.Database.ADOConnection

    OpenKeysets = True
    
Exit Function
    
OpenKeysets_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmMain|OpenKeysets", strSection
    OpenKeysets = False
    
End Function


Private Sub Form_Unload(Cancel As Integer)
    '
    ' check controls for edit/dirty mode
    '
    ucUserMain1.CheckIfDirty
    ucEmployeeMain1.CheckIfDirty
    ucScheduleMain1.CheckIfDirty
    ucDeptMain1.CheckIfDirty
    ucEmplCodeMain1.CheckIfDirty
    ucPayCodeMain1.CheckIfDirty
    ucTimeData1.CheckIfDirty
    ucShiftMain1.CheckIfDirty
    ucSysConfigMain1.CheckIfDirty
    ucPayPeriod1.CheckIfDirty
    ucCostCenter1.CheckIfDirty
    ucAttendCode1.CheckIfDirty
    ucShiftDiff1.CheckIfDirty
    ucAttendCode1.CheckIfDirty
    
    gApp.CloseApp
    
End Sub

Private Sub mnuAbout_Click()
    frmAbout.Show 1
End Sub

Private Sub mnuAudit_Click()

    frmAudit.RowID = ucTimeData1.RowID
    frmAudit.StartProc
    frmAudit.Show 1
    
End Sub

Private Sub mnuCompanies_Click()
Dim result As Integer
Dim continue As Boolean

    Load frmDbLogin
    result = frmDbLogin.OpenDynasets(gApp.UserID)
    
    
    
    Select Case result
    
        Case 1 'Multiple companies. tkr
        
            continue = True
            Do While continue
            
                frmDbLogin.FillCompanyList
                frmDbLogin.Show 1
                gApp.CompanyName = frmDbLogin.SelectedName
                
                If gApp.ValidateUser Then
                    continue = False
                Else
                    continue = True
                End If
            
            Loop

            ucTimeData1.SwitchCompany
            
            Screen.MousePointer = 13
            gApp.PopulateConfigObject
            Me.SetPermissions
            Me.InitControls
            
            MsgBox "You are now connected to company: " & gApp.CompanyName
            HideAllControls
            Me.Caption = "TimeVision Enterprise - Time card editor ***  Location:" + gApp.CompanyName
            ucTimeData1.Visible = True
            
            Screen.MousePointer = 0
            
            Case -1 'Failed. tkr

                MsgBox "Failed to initialize Open Recordsets for Companies."
                Exit Sub
                
            Case Else
            
                '
                ' Continue, because we have 1 company,
                ' and we're already logged into that one. tkr
                '
                
                MsgBox "You can not switch companies because only one company exists."

    End Select
    
    Unload frmDbLogin

    
End Sub

Private Sub mnuContents_Click()
    SendKeys "{F1}"
End Sub

Private Sub mnuIntellisync_Setup_Click()
Dim IntelliSync As Object

    gApp.IntelliSync.ShowSetup gApp.Database.DBName

End Sub


Private Sub mnuRecalc_Click()

    ucTimeData1.SingleRecalc

End Sub

Private Sub mnuShift_Click()

    ucTimeData1.ShiftCardDown
    
End Sub

Private Sub mnuSwitchView_Click()

    ucTimeData1.SwitchMode 0, True
    
End Sub

Private Sub mnuUndoOT_Click()

    ucTimeData1.UnDoSplit_Transactions
    
End Sub

Private Sub mnuUserPreferences_Click()

    Load frmUserPreference
    frmUserPreference.PayPeriodRecSet = m_PayPeriodRecSet
    frmUserPreference.StartProc
    frmUserPreference.Show 1
    
    
End Sub

Private Sub munExit_Click()

    gApp.UnloadForms
    
End Sub

Private Sub picStatus_Resize()

    pbTask.Left = picStatus.width - pbTask.width + 200
    lbTaskDescrip.width = picStatus.width - pbTask.width - SSListBar1.width + 100
    lbTaskDescrip.Left = SSListBar1.width
    
End Sub

Public Sub SetPermissions()

On Error GoTo SetPermissions_ERROR:

    '
    ' set permissons
    '
    
    If Not gApp.UserObject.Reports Then
        SSListBar1.Groups(1).listItems(2).ForeColor = &HFFFFFF
    End If
    
    If Not gApp.UserObject.ExportPay Then
        SSListBar1.Groups(1).listItems(5).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.UserMain = 0 Then
        SSListBar1.Groups(2).listItems(1).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.AssocMain = 0 Then
        SSListBar1.Groups(2).listItems(2).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.DeptMain = 0 Then
        SSListBar1.Groups(2).listItems(5).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.PayCode = 0 Then
        SSListBar1.Groups(2).listItems(3).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.EmplyClass = 0 Then
        SSListBar1.Groups(2).listItems(7).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.SysConfig = 0 Then
        SSListBar1.Groups(2).listItems(9).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.PayPeriod = 0 Then
        SSListBar1.Groups(2).listItems(4).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.CostCenter = 0 Then
        SSListBar1.Groups(2).listItems(6).ForeColor = &HFFFFFF
    End If

    If gApp.UserObject.AttendCode = 0 Then
        SSListBar1.Groups(2).listItems(8).ForeColor = &HFFFFFF
    End If
    
    If gApp.UserObject.ShiftDiff = 0 Then
        SSListBar1.Groups(2).listItems(9).ForeColor = &HFFFFFF
    End If

Exit Sub

SetPermissions_ERROR:
        
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "frmMain|SetPermissions"
                
End Sub

Private Sub SSListBar1_ListItemClick(ByVal ItemClicked As Listbar.SSListItem)
    
    If ItemClicked.ForeColor = &HFFFFFF Then
        Exit Sub
    End If

    Screen.MousePointer = 13

    '
    ' check controls for edit/dirty mode
    '
    ucUserMain1.CheckIfDirty
    ucEmployeeMain1.CheckIfDirty
    ucScheduleMain1.CheckIfDirty
    ucDeptMain1.CheckIfDirty
    ucEmplCodeMain1.CheckIfDirty
    ucPayCodeMain1.CheckIfDirty
    ucTimeData1.CheckIfDirty
    ucShiftMain1.CheckIfDirty
    ucSysConfigMain1.CheckIfDirty
    ucPayPeriod1.CheckIfDirty
    ucCostCenter1.CheckIfDirty
    ucAttendCode1.CheckIfDirty
    ucShiftDiff1.CheckIfDirty
    ucAttendCode1.CheckIfDirty
    
    Select Case ItemClicked.Group.Index
    
        Case 1
        
            Select Case ItemClicked.Index
            
                Case 1  ' Show Time Data control
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Time card editor ***  Location:" + gApp.CompanyName
                    ucTimeData1.Visible = True
                
                Case 2 ' Show Reports control
                    Me.Caption = "TimeVision Enterprise - Reports  ***  Location:" + gApp.CompanyName
                    MsgBox ("Launch Reports")
                    Shell App.path & "\timevisionreporting.exe " & gApp.UserObject.UserID & " " & gApp.Database.DBName, vbNormalFocus
                    
                
                Case 3 ' Show Shift maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Shift Maintenance  ***  Location:" + gApp.CompanyName
                    ucShiftMain1.FillComboBoxes
                    ucShiftMain1.SetToBookMark
                    ucShiftMain1.FillScreenwithCurrentRecord
                    ucShiftMain1.Visible = True
                    
                Case 4  ' Show Schedule maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Schedule Builder Maintenance  ***  Location:" + gApp.CompanyName
                    ucScheduleMain1.SetToBookMark
                    ucScheduleMain1.StartProc
                    ucScheduleMain1.Visible = True
        
                Case 5 'Show Export Payroll control
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Export Payroll  ***  Location:" + gApp.CompanyName
                    ucExportPay1.Visible = True

                    
        
            End Select
        
        Case 2
        
            Select Case ItemClicked.Index
            
                Case 1   ' Show User maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - User Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.UserMain <> 0 Then
                        ucUserMain1.SetToBookMark
                        ucUserMain1.StartProc
                        ucUserMain1.FillScreenwithCurrentRecord
                        ucUserMain1.Visible = True
                    End If
    
                Case 2   ' Show Employee maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Employee Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.AssocMain <> 0 Then
                        ucEmployeeMain1.FillComboBoxes
                        ucEmployeeMain1.SetToBookMark
                        ucEmployeeMain1.FillScreenwithCurrentRecord
                        ucEmployeeMain1.Visible = True
                    End If
                    
                Case 3   ' Show Pay Code maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Pay Code Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.PayCode <> 0 Then
                        ucPayCodeMain1.SetToBookMark
                        ucPayCodeMain1.StartProc
                        ucPayCodeMain1.FillScreenwithCurrentRecord
                        ucPayCodeMain1.Visible = True
                    End If
                    
                Case 4   ' Show System Pay Period maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Time/Pay Period Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.PayPeriod <> 0 Then
                        ucPayPeriod1.SetToBookMark
                        ucPayPeriod1.StartProc
                        ucPayPeriod1.Visible = True
                    End If
                    
                Case 5   ' Show Department maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Department Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.DeptMain <> 0 Then
                        ucDeptMain1.SetToBookMark
                        ucDeptMain1.StartProc
                        ucDeptMain1.FillScreenwithCurrentRecord
                        ucDeptMain1.Visible = True
                    End If
        
                Case 6   ' Show Cost Center  maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Cost Center Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.CostCenter <> 0 Then
                        ucCostCenter1.SetToBookMark
                        ucCostCenter1.StartProc
                        ucCostCenter1.Visible = True
                    End If
        
                Case 7   ' Show Employee Class maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Employee Class Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.EmplyClass <> 0 Then
                        ucEmplCodeMain1.SetToBookMark
                        ucEmplCodeMain1.StartProc
                        ucEmplCodeMain1.FillScreenwithCurrentRecord
                        ucEmplCodeMain1.Visible = True
                    End If
                    
                Case 8   ' Show Attendance Code maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Attendance Code Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.AttendCode <> 0 Then
                        ucAttendCode1.SetToBookMark
                        ucAttendCode1.StartProc
                        ucAttendCode1.Visible = True
                    End If
                    
                Case 9   ' Show Shift Differential maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Shift Differential Maintenance  ***  Location:" + gApp.CompanyName
                        ucShiftDiff1.SetToBookMark
                        ucShiftDiff1.StartProc
                        ucShiftDiff1.FillScreenwithCurrentRecord
                        ucShiftDiff1.Visible = True
                                        
                Case 10   ' Show Attendance Code maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Attendance Level Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.AttendCode <> 0 Then
                        ucAttendLevel1.SetToBookMark
                        ucAttendLevel1.StartProc
                        ucAttendLevel1.Visible = True
                    End If
                    
                Case 11   ' Show Job maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - Job Maintenance  ***  Location:" + gApp.CompanyName
                    'If gApp.UserObject.DeptMain <> 0 Then
                        ucJobMain1.SetToBookMark
                        ucJobMain1.StartProc
                        ucJobMain1.Visible = True
                    'End If
                    
                Case 12   ' Show System Configuration maintenance
                    HideAllControls
                    Me.Caption = "TimeVision Enterprise - System Configuration Maintenance  ***  Location:" + gApp.CompanyName
                    If gApp.UserObject.SysConfig <> 0 Then
                        ucSysConfigMain1.SetToBookMark
                        ucSysConfigMain1.StartProc
                        ucSysConfigMain1.FillScreenwithCurrentRecord
                        ucSysConfigMain1.Visible = True
                    End If
                                                          
            End Select
        
    End Select

Screen.MousePointer = 0

End Sub
Public Sub OpenShiftMapRecSet(UserID As String)

Dim User_Shift_MapRecSet As ADODB.Recordset
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenShiftMapRecSet_ERROR

'
' run query to get all shifts currently assigned to the user
'

If gApp.UserObject.ShiftMain = 2 Then
    SQLStr = "Select * from " & gApp.Database.Identifier & "SHIFTS T "
    Set m_ShiftRecSet = New ADODB.Recordset

    m_ShiftRecSet.CursorLocation = adUseClient
    m_ShiftRecSet.CursorType = adOpenKeyset
    m_ShiftRecSet.LockType = adLockOptimistic

    m_ShiftRecSet.Open SQLStr, gApp.Database.ADOConnection
    
    Exit Sub
    
End If


Set User_Shift_MapRecSet = Nothing
Set User_Shift_MapRecSet = New ADODB.Recordset

User_Shift_MapRecSet.CursorLocation = adUseClient
User_Shift_MapRecSet.LockType = adLockReadOnly
User_Shift_MapRecSet.CursorType = adOpenStatic

SQLStr = "Select * from " & gApp.Database.Identifier & "User_Shift_Map "
SQLStr = SQLStr & "where Users_ID='" & gApp.UserID & "'"

User_Shift_MapRecSet.Open SQLStr, gApp.Database.ADOConnection
'Debug.Print User_Shift_MapRecSet.RecordCount

whereStr = "where ("

If Not (User_Shift_MapRecSet.EOF And User_Shift_MapRecSet.BOF) Then
    User_Shift_MapRecSet.MoveFirst
    Do While True
        whereStr = whereStr + " T.id= " & User_Shift_MapRecSet!shifts_ID & ""
        User_Shift_MapRecSet.MoveNext
        If User_Shift_MapRecSet.EOF Then Exit Do
        whereStr = whereStr + " OR "
    Loop
Else
    whereStr = whereStr + "1=2"
End If

whereStr = whereStr + ")"

SQLStr = "Select * from " & gApp.Database.Identifier & "SHIFTS T " & whereStr
Set m_ShiftRecSet = New ADODB.Recordset

m_ShiftRecSet.CursorLocation = adUseClient
m_ShiftRecSet.CursorType = adOpenKeyset
m_ShiftRecSet.LockType = adLockOptimistic

m_ShiftRecSet.Open SQLStr, gApp.Database.ADOConnection

User_Shift_MapRecSet.Close
Set User_Shift_MapRecSet = Nothing

Exit Sub
OpenShiftMapRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "frmMain|OpenShiftMapRecSet"
    
End Sub

Public Sub OpenSchedMapRecSet(UserID As String)

Dim User_Sched_MapRecSet As ADODB.Recordset
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenSchedMapRecSet_ERROR


If gApp.UserObject.ShiftMain = 2 Then
    SQLStr = "Select * from " & gApp.Database.Identifier & "SCHEDULE T "
    Set m_SchedRecSet = New ADODB.Recordset
    
    m_SchedRecSet.CursorLocation = adUseClient
    m_SchedRecSet.CursorType = adOpenKeyset
    m_SchedRecSet.LockType = adLockOptimistic
    
    m_SchedRecSet.Open SQLStr, gApp.Database.ADOConnection
    
    Exit Sub
    
End If

'
' run query to get all shifts currently assigned to the user
'

Set User_Sched_MapRecSet = Nothing
Set User_Sched_MapRecSet = New ADODB.Recordset

User_Sched_MapRecSet.CursorLocation = adUseClient
User_Sched_MapRecSet.LockType = adLockReadOnly
User_Sched_MapRecSet.CursorType = adOpenStatic

SQLStr = "Select * from " & gApp.Database.Identifier & "User_Sched_Map "
SQLStr = SQLStr & "where Users_ID='" & gApp.UserID & "'"

User_Sched_MapRecSet.Open SQLStr, gApp.Database.ADOConnection
'Debug.Print User_Sched_MapRecSet.RecordCount

whereStr = "where ("

If Not (User_Sched_MapRecSet.EOF And User_Sched_MapRecSet.BOF) Then
    User_Sched_MapRecSet.MoveFirst
    Do While True
        whereStr = whereStr + " T.id= " & User_Sched_MapRecSet!sched_ID & ""
        User_Sched_MapRecSet.MoveNext
        If User_Sched_MapRecSet.EOF Then Exit Do
        whereStr = whereStr + " OR "
    Loop
Else
    whereStr = whereStr + "1=2"
End If

whereStr = whereStr + ")"

SQLStr = "Select * from " & gApp.Database.Identifier & "SCHEDULE T " & whereStr
Set m_SchedRecSet = New ADODB.Recordset

m_SchedRecSet.CursorLocation = adUseClient
m_SchedRecSet.CursorType = adOpenKeyset
m_SchedRecSet.LockType = adLockOptimistic

m_SchedRecSet.Open SQLStr, gApp.Database.ADOConnection

User_Sched_MapRecSet.Close
Set User_Sched_MapRecSet = Nothing

Exit Sub
OpenSchedMapRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "frmMain|OpenSchedMapRecSet"
    
End Sub

Public Function OpenDeptMapRecSet() As ADODB.Recordset

Dim User_Dept_MapRecSet As ADODB.Recordset
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenDeptMapRecSet_ERROR

Set User_Dept_MapRecSet = Nothing
Set User_Dept_MapRecSet = New ADODB.Recordset

User_Dept_MapRecSet.CursorLocation = adUseClient
User_Dept_MapRecSet.LockType = adLockReadOnly
User_Dept_MapRecSet.CursorType = adOpenStatic

SQLStr = "Select * from " & gApp.Database.Identifier & "USER_DEPT_MAP "
SQLStr = SQLStr & "where Users_ID='" & gApp.UserID & "'"

User_Dept_MapRecSet.Open SQLStr, gApp.Database.ADOConnection

whereStr = "where ("

If Not (User_Dept_MapRecSet.EOF And User_Dept_MapRecSet.BOF) Then
    User_Dept_MapRecSet.MoveFirst
    Do While True
        whereStr = whereStr + " T.dept_id= '" & User_Dept_MapRecSet!Dept_ID & "'"
        User_Dept_MapRecSet.MoveNext
        If User_Dept_MapRecSet.EOF Then Exit Do
        whereStr = whereStr + " OR "
    Loop
Else
    whereStr = whereStr + "1=2"
End If


whereStr = whereStr + ")"

m_DeptMapWhereStr = whereStr

User_Dept_MapRecSet.Close
Set User_Dept_MapRecSet = Nothing

SQLStr = "Select * from " & gApp.Database.Identifier & "DEPARTMENT T " & whereStr
Set m_DeptUserMapRecSet = New ADODB.Recordset

m_DeptUserMapRecSet.CursorLocation = adUseClient
m_DeptUserMapRecSet.CursorType = adOpenKeyset
m_DeptUserMapRecSet.LockType = adLockOptimistic

m_DeptUserMapRecSet.Open SQLStr, gApp.Database.ADOConnection

Set OpenDeptMapRecSet = m_DeptUserMapRecSet

Exit Function
OpenDeptMapRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "frmMain|OpenDeptMapRecSet"
    
End Function


Public Sub OpenEmployeeMapRecSet()
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenEmployeeRecSet_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    
    Set m_EmployeeMapRecSet = Nothing
    Set m_EmployeeMapRecSet = New ADODB.Recordset
    
    m_EmployeeMapRecSet.CursorLocation = adUseClient
    m_EmployeeMapRecSet.LockType = adLockOptimistic
    m_EmployeeMapRecSet.CursorType = adOpenKeyset
    
    If gApp.UserObject.Enable_DeptSel Then
    
        SQLStr = "Select * from " & gApp.Database.Identifier & ""
        SQLStr = SQLStr & "EMPLOYEE t"
        SQLStr = SQLStr & m_DeptMapWhereStr
    
    Else
    
        SQLStr = "Select * from " & gApp.Database.Identifier & ""
        SQLStr = SQLStr & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
        SQLStr = SQLStr & "where USER_EMPLOYEE_MAP.Users_ID='" & gApp.UserID & "' "
        SQLStr = SQLStr & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "
         
    End If
                
    m_EmployeeMapRecSet.Open SQLStr, gApp.Database.ADOConnection
    
    Exit Sub
    
OpenEmployeeRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucImportWiz|OpenEmployeeRecSet"
End Sub

