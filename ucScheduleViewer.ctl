VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.UserControl ucScheduleViewer 
   ClientHeight    =   7500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11655
   ScaleHeight     =   7500
   ScaleWidth      =   11655
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   1455
      _LayoutVersion  =   1
      _ExtentX        =   2566
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucScheduleViewer.ctx":0000
   End
   Begin VB.Frame frmMode 
      Caption         =   "View Mode"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      TabIndex        =   1
      Top             =   720
      Width           =   3615
      Begin VB.OptionButton Option1 
         Caption         =   "Calender View"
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
         Left            =   1920
         TabIndex        =   3
         Top             =   240
         Width           =   1575
      End
      Begin VB.OptionButton opEmployeeView 
         Caption         =   "Employee View"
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
         TabIndex        =   2
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
   End
   Begin FPSpread.vaSpread sprSchedule 
      Height          =   5895
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   11295
      _Version        =   196608
      _ExtentX        =   19923
      _ExtentY        =   10398
      _StockProps     =   64
      ColsFrozen      =   1
      DisplayRowHeaders=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   1
      MaxRows         =   0
      SpreadDesigner  =   "ucScheduleViewer.ctx":26C0
      UserResize      =   1
      Appearance      =   2
   End
End
Attribute VB_Name = "ucScheduleViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim m_LoadFrmLoaded As Boolean
Dim userSetCode As Boolean
Dim m_frmLoad As frmLoad
Private m_PayCodesRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_EmployeeRecSet As ADODB.Recordset
Private m_SelectedEmployeeRecSet As ADODB.Recordset
Private m_ShiftRecSet As ADODB.Recordset
Private m_EmployeeClassRecSet As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset
Private m_ScheduleRecSet As ADODB.Recordset
Private m_lbStatus As Control
Private m_pbStatus As Control
Private m_BadgeWhereClause As String
Private m_WhereClause As String
Private m_StartDate As String
Private m_EndDate As String
Private m_TAdataRS As ADODB.Recordset
Private m_Recset_set As Boolean
Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

     Set m_ScheduleRecSet = vNewValue

End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property
Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Sub OpenWithWizard()
Dim SQLStr As String
Dim userType As Integer

    userSetCode = False

    DoEvents
    Screen.MousePointer = 13
    
    gApp.Database.ADOConnection.Execute "delete from temp_day_hour_employee where userId='" + gApp.UserID + "'"
    
    
    Screen.MousePointer = 0
 
    If Not m_LoadFrmLoaded Then
        Set m_frmLoad = New frmLoad
        m_frmLoad.PayCodeRecSet = m_PayCodesRecSet
        m_frmLoad.PayPeriodRecSet = m_PayPeriodRecSet
        m_frmLoad.DeptRecSet = m_DeptRecSet
        m_frmLoad.WizardType = 1
        m_frmLoad.lbStatus = m_lbStatus
        m_frmLoad.pbStatus = m_pbStatus
        m_frmLoad.HideExceptionPanel = True
        m_frmLoad.StartProc
        m_LoadFrmLoaded = True
    Else
        m_frmLoad.ShowFirst
    End If
     
    m_frmLoad.Show 1
    
    m_WhereClause = m_frmLoad.WhereClause
    m_BadgeWhereClause = m_frmLoad.BadgeWhereClause
    
    If m_WhereClause = "" Then
        Exit Sub
    End If
    
    m_StartDate = m_frmLoad.StartDate
    m_EndDate = m_frmLoad.EndDate
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "Temp_Day_Hour_Employee T " + m_WhereClause + " and systemgen=2 order by badge,Scheduled_date_in"
    
    m_pbStatus.Max = 5
    m_lbStatus.Caption = "Querying the database..."
    m_pbStatus.Value = 1
    
    m_lbStatus.Refresh

    
    m_lbStatus.Caption = "Building Schedule..."
    m_pbStatus.Value = 3
    
    OpenEmployeeRecSet
    CreateTempSlots
    OpenScheduleRecSet SQLStr
    
    m_Recset_set = True

    If opEmployeeView.Value Then
        BuildScheduleSpreadEmployeeView
    Else
        BuildScheduleSpreadCalendarView
    End If
    
    m_lbStatus.Caption = "Done"
    m_pbStatus.Value = 5
    
    m_lbStatus.Caption = ""
    m_pbStatus.Value = 0
    
    
    userSetCode = True
       
End Sub
Public Sub OpenScheduleRecSet(SQL As String)
On Error GoTo CREATETIMEDYNASET_ERROR
    
    If Not m_TAdataRS Is Nothing Then
        m_TAdataRS.Close
    End If
    
    Set m_TAdataRS = New ADODB.Recordset
    m_TAdataRS.CursorLocation = adUseClient
    Debug.Print SQL
    m_TAdataRS.Open SQL, gApp.Database.ADOConnection, adOpenKeyset, adLockBatchOptimistic

    Exit Sub
    
CREATETIMEDYNASET_ERROR:
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|CreateTimeDynaset"

End Sub
Public Sub OpenEmployeeRecSet()
Dim EmployeeSQL As String

On Error GoTo CREATETIMEDYNASET_ERROR

    Set m_SelectedEmployeeRecSet = New ADODB.Recordset
    m_SelectedEmployeeRecSet.CursorLocation = adUseClient
    EmployeeSQL = "Select * from employee as t where " + m_BadgeWhereClause
    m_SelectedEmployeeRecSet.Open EmployeeSQL, gApp.Database.ADOConnection, adOpenKeyset, adLockBatchOptimistic

    Exit Sub
    
CREATETIMEDYNASET_ERROR:
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|CreateTimeDynaset"

End Sub



Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)
    
    Select Case Tool.ID
    
        Case 1
        
            OpenWithWizard
            
        Case 2
        
            'sprTimeEdit.PrintType = SS_PRINT_ALL
            'sprTimeEdit.Action = SS_ACTION_SMARTPRINT
            
    End Select
    
    
End Sub

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodesRecSet = vNewValue
    
End Property
Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property
Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue

End Property


Public Sub BuildScheduleSpreadCalendarView()
Dim totalDays As Integer
Dim Col As Integer
Dim i As Integer
Dim DayDate As String
Dim lastbadge As String
Dim utility As cUtility
Dim tempDescrip As String


    Set utility = New cUtility
    totalDays = DateDiff("d", m_StartDate, m_EndDate)
    sprSchedule.MaxCols = 0
    
    'Create Employee Name column
    
    sprSchedule.MaxRows = 1
    
    sprSchedule.Row = 0
    
    For i = 0 To totalDays
    
        'Create date column

        sprSchedule.MaxCols = sprSchedule.MaxCols + 1
        DayDate = DateAdd("d", i, m_StartDate)
        Col = i + 1
        sprSchedule.Col = Col
        sprSchedule.ColWidth(Col) = 13
        sprSchedule.Text = DayDate
        
    Next i
    
    sprSchedule.Row = 1
    
    For i = 0 To totalDays
    
        'Create date column

        Col = i + 1
        sprSchedule.Col = Col
        sprSchedule.ColWidth(Col) = 13
        sprSchedule.CellType = 5
        sprSchedule.TypeTextWordWrap = True
        
    Next i
        
    sprSchedule.RowHeight(1) = 300
        
    lastbadge = ""
    
    m_TAdataRS.MoveFirst
    
    For i = 1 To m_TAdataRS.RecordCount
        
        sprSchedule.Col = DateDiff("d", m_StartDate, m_TAdataRS!Scheduled_Date_In) + 1
        tempDescrip = GetEmployeeName(m_TAdataRS!Badge) + Chr(10) + GetShiftDescrip(m_TAdataRS!Shift_ID)
        tempDescrip = tempDescrip + Chr(10) + utility.ConvertMinutestoTimeAMPM(m_TAdataRS!Scheduled_Time_In) + " - " + utility.ConvertMinutestoTimeAMPM(m_TAdataRS!Scheduled_Time_Out)
        sprSchedule.Text = sprSchedule.Text + tempDescrip + Chr(10) + Chr(10)
        m_TAdataRS.MoveNext
            
    Next i

        


End Sub

Public Sub BuildScheduleSpreadEmployeeView()
Dim totalDays As Integer
Dim Col As Integer
Dim i As Integer
Dim DayDate As String
Dim lastbadge As String
Dim utility As cUtility
Dim tempDescrip As String

    If m_TAdataRS.EOF And m_TAdataRS.BOF Then
        MsgBox "No schedules in the range defined!", vbInformation
        Exit Sub
    End If

    Set utility = New cUtility
    totalDays = DateDiff("d", m_StartDate, m_EndDate)
    sprSchedule.MaxCols = 1
    sprSchedule.MaxRows = 0

    
    'Create Employee Name column
    
    sprSchedule.Row = 0
    
    Col = 1
    sprSchedule.Col = Col
    sprSchedule.ColWidth(Col) = 14
    sprSchedule.Text = "Employee Name"
    
    
    For i = 0 To totalDays - 1
    
        'Create date column

        sprSchedule.MaxCols = sprSchedule.MaxCols + 1
        DayDate = DateAdd("d", i, m_StartDate)
        Col = i + 2
        sprSchedule.Col = Col
        sprSchedule.ColWidth(Col) = 13
        sprSchedule.Text = DayDate
        
    Next i
        
    lastbadge = ""
    
    m_TAdataRS.MoveFirst
    
    For i = 1 To m_TAdataRS.RecordCount
        
        If lastbadge <> m_TAdataRS!Badge Then
            lastbadge = m_TAdataRS!Badge
            sprSchedule.MaxRows = sprSchedule.MaxRows + 1
            sprSchedule.RowHeight(sprSchedule.MaxRows) = 40
            sprSchedule.Row = sprSchedule.MaxRows
            sprSchedule.Col = 1
            sprSchedule.Text = GetEmployeeName(m_TAdataRS!Badge)
        End If
        
        sprSchedule.Col = DateDiff("d", m_StartDate, m_TAdataRS!Scheduled_Date_In) + 2
        sprSchedule.CellType = 5
        sprSchedule.TypeTextWordWrap = True
        tempDescrip = GetShiftDescrip(m_TAdataRS!Shift_ID)
        sprSchedule.Text = tempDescrip + Chr(10) + utility.ConvertMinutestoTimeAMPM(m_TAdataRS!Scheduled_Time_In) + " - " + utility.ConvertMinutestoTimeAMPM(m_TAdataRS!Scheduled_Time_Out)
        m_TAdataRS.MoveNext
            
    Next i

End Sub


Public Function GetEmployeeName(Badge As String) As String
Dim result As Boolean

    result = SetEmployeeToBadge(m_EmployeeRecSet, Badge)
    GetEmployeeName = Trim(m_EmployeeRecSet!Lastname) + "," + Trim(m_EmployeeRecSet!FirstName)
          
End Function
Public Function GetShiftDescrip(ID As Long) As String
Dim result As Boolean

    result = SetShiftToID(ID)
    GetShiftDescrip = Trim(m_ShiftRecSet!Description)
          
End Function

Public Function SetEmployeeToBadge(EmployeeRecSet As ADODB.Recordset, Badge As String) As Boolean

    If Not (EmployeeRecSet.EOF And EmployeeRecSet.BOF) Then
    
        EmployeeRecSet.MoveFirst
        EmployeeRecSet.Find "badge='" + Trim(Badge) + "'", 0, adSearchForward, 0
        
        If Not EmployeeRecSet.EOF Then
            SetEmployeeToBadge = True
            Exit Function
        End If
        
    End If
    
    SetEmployeeToBadge = False

End Function
Public Function SetShiftToID(Sftid As Long) As Boolean

    If Not (m_ShiftRecSet.EOF And m_ShiftRecSet.BOF) Then
    
        m_ShiftRecSet.MoveFirst
        m_ShiftRecSet.Find "id=" + CStr(Sftid), 0, adSearchForward, 0
        
        If Not m_ShiftRecSet.EOF Then
            SetShiftToID = True
            Exit Function
        End If
        
    End If
    
    SetShiftToID = False

End Function

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property
Public Property Let EmplCodeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeClassRecSet = vNewValue

End Property


Public Property Let ShiftRecset(ByVal vNewValue As Variant)

    Set m_ShiftRecSet = vNewValue

End Property



Private Sub opEmployeeView_Click()

    If Not m_Recset_set Then Exit Sub
    
    If opEmployeeView.Value Then
        BuildScheduleSpreadEmployeeView
    Else
        BuildScheduleSpreadCalendarView
    End If

End Sub


Private Sub Option1_Click()

    If Not m_Recset_set Then Exit Sub

    If opEmployeeView.Value Then
        BuildScheduleSpreadEmployeeView
    Else
        BuildScheduleSpreadCalendarView
    End If

End Sub



Public Function CreateTempSlots()
Dim m_Rulesets As cRulesets
Dim i As Integer

    Set m_Rulesets = New cRulesets
    
    Screen.MousePointer = vbHourglass
    
    'Call fillslot function with date range. tkr
    m_Rulesets.ConfigRecSet = m_ConfigRecSet
    m_Rulesets.EmployeeClassRecSet = m_EmployeeClassRecSet
    m_Rulesets.EmployeeRecSet = m_SelectedEmployeeRecSet
    m_Rulesets.DepartmentRecSet = m_DeptRecSet
    m_Rulesets.ScheduleRecSet = m_ScheduleRecSet
    
    
    m_SelectedEmployeeRecSet.MoveFirst
    For i = 1 To m_SelectedEmployeeRecSet.RecordCount
    
        m_Rulesets.CreateSlots m_StartDate, m_EndDate, gApp.UserID, "Insert from Schedule Viewer"
        m_SelectedEmployeeRecSet.MoveNext
        
    Next i

    Screen.MousePointer = vbDefault

End Function

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue

End Property


