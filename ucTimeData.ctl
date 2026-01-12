VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.UserControl ucTimeData 
   ClientHeight    =   9195
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15045
   ScaleHeight     =   9195
   ScaleWidth      =   15045
   Begin FPSpread.vaSpread sprEmployeeSummary 
      Height          =   2775
      Left            =   6840
      TabIndex        =   6
      Top             =   5040
      Width           =   3735
      _Version        =   196608
      _ExtentX        =   6588
      _ExtentY        =   4895
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   2
      MaxRows         =   0
      ScrollBars      =   0
      SpreadDesigner  =   "ucTimeData.ctx":0000
      UnitType        =   2
   End
   Begin FPSpread.vaSpread sprSingleSummary 
      Height          =   2775
      Left            =   0
      TabIndex        =   5
      Top             =   5040
      Width           =   6735
      _Version        =   196608
      _ExtentX        =   11880
      _ExtentY        =   4895
      _StockProps     =   64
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
      MaxRows         =   0
      ScrollBars      =   0
      SpreadDesigner  =   "ucTimeData.ctx":023F
      UnitType        =   2
   End
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBEditTime 
      Height          =   735
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   7815
      _LayoutVersion  =   1
      _ExtentX        =   13785
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucTimeData.ctx":044E
   End
   Begin FPSpread.vaSpread sprSummary 
      Height          =   2175
      Left            =   240
      TabIndex        =   3
      Top             =   720
      Width           =   1815
      _Version        =   196608
      _ExtentX        =   3201
      _ExtentY        =   3836
      _StockProps     =   64
      BackColorStyle  =   1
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
      MaxCols         =   4
      MaxRows         =   0
      RowHeaderDisplay=   2
      ScrollBars      =   2
      SpreadDesigner  =   "ucTimeData.ctx":E624
      Appearance      =   1
   End
   Begin FPSpread.vaSpread sprTimeEdit 
      Height          =   4455
      Left            =   4080
      TabIndex        =   1
      Top             =   0
      Width           =   5655
      _Version        =   196608
      _ExtentX        =   9975
      _ExtentY        =   7858
      _StockProps     =   64
      AllowDragDrop   =   -1  'True
      BackColorStyle  =   1
      ColHeaderDisplay=   0
      EditEnterAction =   4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      GridColor       =   8421504
      MaxCols         =   0
      MaxRows         =   0
      ProcessTab      =   -1  'True
      RowHeaderDisplay=   0
      SpreadDesigner  =   "ucTimeData.ctx":E900
      Appearance      =   1
   End
   Begin TLEnterprise.ctlSplitterEx ctlSplitterEx1 
      Height          =   3135
      Left            =   1920
      TabIndex        =   2
      Top             =   1440
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   5530
   End
   Begin VB.Label Label3 
      Caption         =   "Employee Information:"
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
      Left            =   6840
      TabIndex        =   8
      Top             =   4680
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Paycode summary:"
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
      TabIndex        =   7
      Top             =   4680
      Width           =   1695
   End
   Begin VB.Label Label2 
      Caption         =   "Refreshing...."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   3240
      TabIndex        =   0
      Top             =   1200
      Width           =   3375
   End
End
Attribute VB_Name = "ucTimeData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Private m_ControlInited As Boolean
Private m_Utility As cUtility
Private m_TableName As String
Private m_Sender As String
Private m_Number As String
Private m_ShowROBand As Boolean
Private m_ShowBOBand As Boolean
Private m_DeptMapWhereStr As String

Private m_EmployeeRecSet As ADODB.Recordset
Private m_EmployeeClassRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_PayCodesRecSet As ADODB.Recordset





Private m_PayPeriodRecSet As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_TAPermissionsRecset As ADODB.Recordset
Private m_BadgeMapRecSet As ADODB.Recordset
Private m_ProfileRecset As ADODB.Recordset
Private m_CostCenterRecSet As ADODB.Recordset
Private m_JobCodeRecSet As ADODB.Recordset
Private m_AttCodeRecSet As ADODB.Recordset
Private m_DeptUserMapRecSet As ADODB.Recordset
Private m_EmployeeMapRecSet As ADODB.Recordset


Private m_UserSetParameters As Boolean
Private m_rowCount As Long
Private m_lbStatus As Control
Private m_pbStatus As Control
Private m_PTOObjectColl As Collection
Private m_PTOCodes As Collection
Private m_UPTOCodes As Collection
Private m_SickCodes As Collection
Private m_BadgeWhereClause As String
Private m_FilterWhereclause As String
Private m_ShowWholeCard As Integer
Private m_PageTotHours As Long
Private m_PageTotMin As Long
Private m_ATTPageTotHours As Long
Private m_ATTPageTotMin As Long
Private m_RuleSet As cRulesets
Private XLApp As Object
Private XLobj As Object
Private XLWbkSheet As Object
Private m_VerfiyVacSet As Boolean
Private m_VerfiySickSet As Boolean
Private m_VerfiyPerSet As Boolean
Private m_Asked As Boolean
Private m_LoadFrmLoaded As Boolean
Private m_frmLoad As frmLoad
Private m_EmployeeSummaries As cEmployees
Private m_Audits As cAudits
Private m_StartDate As String
Private m_EndDate As String
Private m_LockOutDate As String
Private m_ViewMode As Integer
Private m_SQLStr As String
Private m_TAdataRS As ADODB.Recordset
Private m_BadgeColl As Collection
Private m_userSetCode As Boolean
Private m_WhereClause As String
Private m_DateWhereClause As String
Private m_RowID As Long
Private m_Insert As Boolean
Private m_LastRow As Integer
Private m_ChangeCompany As Boolean
Private m_frmTCprofile As frmTCProfiles
Private m_Badge As Integer

Private m_Mode As Integer
Private Const KOff = 0
Private Const KEdit = 2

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

Public Property Let ProfileRecSet(ByVal vNewValue As Variant)
Dim i As Integer

    Set m_ProfileRecset = vNewValue
    
    If m_ProfileRecset.BOF And m_ProfileRecset.EOF Then Exit Property
    
    m_ProfileRecset.MoveFirst
    
    For i = 1 To m_ProfileRecset.RecordCount
        If CInt(m_ProfileRecset!Default_Profile) <> 0 Then
            Exit For
        End If
        m_ProfileRecset.MoveNext
    Next i
        
    
End Property

Public Property Let EmployeeClassRecSet(ByVal vNewValue As Variant)
    
    Set m_EmployeeClassRecSet = vNewValue
    
End Property



Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

Private Sub ACBEditTime_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

Dim strSection As String

On Error GoTo LocalErr:

    UserControl.SetFocus
    DoEvents

    Select Case Tool.ID
    
        Case 1
        
            OpenTAWithWizard
            sprTimeEdit.Row = 1
            sprTimeEdit.Col = 1
            sprTimeEdit.Action = ActionActiveCell
            sprTimeEdit.Action = 1

        Case 2
        
            sprTimeEdit.PrintType = SS_PRINT_ALL
            sprTimeEdit.Action = SS_ACTION_SMARTPRINT

        Case 3
        
            InsertRow

        Case 4
        
            DeleteTimeEditRecord
            
        Case 5
        
            ApproveTimes True
            
        Case 6
        
            ApproveTimes False
 
        Case 7
        
            intRow = sprTimeEdit.ActiveRow
            intcol = sprTimeEdit.ActiveCol

            SaveChanges
            
            If m_ViewMode = 0 Then
                BuildSingleViewScreen sprSummary.ActiveRow
            End If

            
            If sprTimeEdit.MaxRows <> 0 Then
                sprTimeEdit.Row = intRow
                sprTimeEdit.Col = intcol
                sprTimeEdit.position = PositionCenterRight
                sprTimeEdit.Action = ActionActiveCell
                sprTimeEdit.Action = 1
            End If
            
            
        Case 8
                    
            If m_frmTCprofile Is Nothing Then
                Set m_frmTCprofile = New frmTCProfiles
                m_frmTCprofile.sprTimeEdit = sprTimeEdit
                m_frmTCprofile.ProfileRecSet = m_ProfileRecset
                m_frmTCprofile.StartProc
            End If
            
            m_frmTCprofile.Show 1
            
            HideColumns
            SizeColumns

        Case 9
        
            OpenFutureEventWizard
            
        Case 10
        
            OpenScheduleOverrideWizard
            
        Case 11
            
            OpenPTOAudit

        Case 0
        
            intRow = sprTimeEdit.ActiveRow
            intcol = sprTimeEdit.ActiveCol
            RecalulateTimes
            
            
    End Select
    
    EnableDisableButtons
    sprTimeEdit.SetFocus

    Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ACBEditTime|Click", strSection
            
End Sub

Public Sub OpenFutureEventWizard()

Dim SQLStr As String
Dim userType As Integer

    CheckIfDirty

    DoEvents
    Screen.MousePointer = 13
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    frmLoad.WizardType = 2    'Future Event
    frmLoad.DeptMapWhereStr = m_DeptMapWhereStr
    frmLoad.EmployeeRecSet = m_EmployeeRecSet
    frmLoad.ConfigRecSet = m_ConfigRecSet
    frmLoad.PayCodeRecSet = m_PayCodesRecSet
    frmLoad.DeptRecSet = m_DeptRecSet
    frmLoad.AttCodeRecSet = m_AttCodeRecSet
    frmLoad.LockOutDate = m_LockOutDate
    frmLoad.StartProc

    
    Screen.MousePointer = 0
    frmLoad.Show 1
    
    m_WhereClause = frmLoad.WhereClause
    m_BadgeWhereClause = frmLoad.BadgeWhereClause
    
    If m_WhereClause = "" Then
        Unload frmLoad
        Exit Sub
    End If
    
    m_StartDate = frmLoad.StartDate
    m_EndDate = frmLoad.EndDate
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "Day_Hour_Employee as T " + m_WhereClause
    
    Unload frmLoad
       
End Sub
Public Sub OpenScheduleOverrideWizard()

Dim SQLStr As String
Dim userType As Integer

    CheckIfDirty

    DoEvents
    Screen.MousePointer = 13
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    frmLoad.WizardType = 3   'Schedule Override
    frmLoad.DeptMapWhereStr = m_DeptMapWhereStr
    frmLoad.EmployeeRecSet = m_EmployeeRecSet
    frmLoad.ConfigRecSet = m_ConfigRecSet
    frmLoad.PayCodeRecSet = m_PayCodesRecSet
    frmLoad.DeptRecSet = m_DeptRecSet
    frmLoad.AttCodeRecSet = m_AttCodeRecSet
    frmLoad.LockOutDate = m_LockOutDate
    frmLoad.StartProc

    Screen.MousePointer = 0
    frmLoad.Show 1
    
    m_WhereClause = frmLoad.WhereClause
    m_BadgeWhereClause = frmLoad.BadgeWhereClause
    
    If m_WhereClause = "" Then
        Unload frmLoad
        Exit Sub
    End If
    
    m_StartDate = frmLoad.StartDate
    m_EndDate = frmLoad.EndDate
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "Day_Hour_Employee as T " + m_WhereClause
    
    Unload frmLoad
       
End Sub



Public Function ExportToXL()

Dim Status As Boolean

On Error GoTo LocalErr:

    Set XLApp = CreateObject("Excel.Application")
    
    xfilename = m_Utility.OSUniqueFilenameInDir(App.path + "\spreadsheets", "xls")
    Debug.Print xfilename
    Status = sprTimeEdit.ExportToExcel(xfilename, "Sheet1", "")
    Set mysheet = XLApp.Workbooks.Open(xfilename).Sheets(1)
    
    XLApp.Visible = True
    
Exit Function

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|ExportToXL"

End Function


Private Sub ctlSplitterEx1_LostFocus()

    SaveSetting "TLEnterprise", "Settings", "Splitter_" + gApp.AppUserID, CStr(ctlSplitterEx1.TilePercence)

End Sub

Private Sub sprSummary_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

    CheckIfDirty
    m_Asked = False
    BuildSingleViewScreen CInt(Row)
    EnableDisableButtons
    
End Sub

Private Sub sprSummary_DblClick(ByVal Col As Long, ByVal Row As Long)
Dim i As Integer

    With sprSummary
    
        .Col = 4
        .Row = Row
        Badge = .Text
        
    End With
        
    With sprTimeEdit
    
        .Col = 2
        
        For i = 1 To .MaxRows
        
            .Row = i
            
            If Trim(.Text) = Trim(Badge) Then
                .position = SS_POSITION_CENTER_CENTER
                .Action = ActionActiveCell
                .Action = 1
                .Row2 = Row
                .Col = 1
                .Col2 = 1
                .Action = 2
                Exit Sub
            End If
            
        Next i

    End With
        
            
End Sub


Private Sub sprTimeEdit_Change(ByVal Col As Long, ByVal Row As Long)

Dim dynaPtr As String
Dim temp As String
Dim paySet As Boolean
Dim Hours As Single
Dim errLoop As ADODB.Error
Dim ClockMin As Integer
Dim col1 As String
Dim Col2 As String
Dim time_In As Boolean
Dim Transid As Long
Dim PayDate As String
Dim Badge As String
Dim timeDiff As Integer
Dim oldPayCode As String
Dim OldValue As String
Dim newValue As String
Dim RowID As Long
Dim ColName As String

On Error GoTo sprTimeEdit_Change_ERROR

    If m_userSetCode = False Then
        m_userSetCode = True
        Exit Sub
    End If

    sprTimeEdit.Row = Row
    sprTimeEdit.Col = 30
    dynaPtr = sprTimeEdit.Text
    
    FindRecord CLng(dynaPtr)
    sprTimeEdit.Col = Col
    nCol = Col
        
    sprTimeEdit.Col = nCol

    Select Case nCol
        
        Case 3 'Pay Date
            
            OldValue = Format(m_TAdataRS.Fields.item(nCol - 1).Value, "mm/dd/yyyy")
            newValue = Format(sprTimeEdit.Text, "yyyy/mm/dd")
            ColName = "Pay Date"
            
            If CheckTimePeriodChangeBack(newValue) Then
                m_TAdataRS.Fields.item(nCol - 1).Value = OldValue
                sprTimeEdit.Text = OldValue
            Else
                m_TAdataRS.Fields.item(nCol - 1).Value = newValue
            End If
            
        Case 4, 10 'Scheduled Date In, Scheduled date out
        
            If Not IsDate(sprTimeEdit.Text) Then
                MsgBox "Entry is not a valid date", vbInformation
                Exit Sub
            End If
            
            If Not IsNull(m_TAdataRS.Fields.item(nCol + 1).Value) Then
                OldValue = Format(m_TAdataRS.Fields.item(nCol + 1).Value, "mm/dd/yyyy")
            Else
                OldValue = ""
            End If
            newValue = Format(sprTimeEdit.Text, "mm/dd/yyyy")
            If nCol = 4 Then
                ColName = "Sch. Date In"
            Else
                ColName = "Sch. Date Out"
            End If
            
            m_TAdataRS.Fields.item(nCol + 1).Value = Format(sprTimeEdit.Text, "yyyy/mm/dd")
            
        Case 5, 6, 11, 12 'Actual Date In, Pay Date In, Actual Date Out, Pay Date Out.
        
            If Not IsDate(sprTimeEdit.Text) Then
                MsgBox "Entry is not a valid date", vbInformation
                Exit Sub
            End If
        
            If Not IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Then
                OldValue = Format(m_TAdataRS.Fields.item(nCol - 2).Value, "mm/dd/yyyy")
            Else
                OldValue = ""
            End If
            newValue = Format(sprTimeEdit.Text, "mm/dd/yyyy")
            If nCol = 5 Then
                ColName = "Act. Date In"
            ElseIf nCol = 6 Then
                ColName = "Pay Date In"
            ElseIf nCol = 11 Then
                ColName = "Act. Date Out"
            Else
                ColName = "Pay Date Out"
            End If
            
            m_TAdataRS.Fields.item(nCol - 2).Value = Format(sprTimeEdit.Text, "yyyy/mm/dd")
            sprTimeEdit.TypeHAlign = TypeHAlignCenter
              
        Case 7, 13 'Sch. Time In, Sch. Time Out.
            
            If Not IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Then
                OldValue = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
            Else
                OldValue = ""
            End If
            newValue = sprTimeEdit.Text
            If nCol = 7 Then
                ColName = "Sch. Time In"
            Else
                ColName = "Sch. Time Out"
            End If

            m_TAdataRS.Fields.item(nCol + 1).Value = m_Utility.ConvertTimetoMinutesAMPM(sprTimeEdit.Text)
            
        Case 8, 14   'Act. Time In, Act. Time Out
            
            If Not IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Then
                OldValue = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
            Else
                OldValue = ""
            End If
            newValue = sprTimeEdit.Text
            If nCol = 8 Then
                ColName = "Act. Time In"
            Else
                ColName = "Act. Time Out"
            End If

            m_TAdataRS.Fields.item(nCol - 2).Value = m_Utility.ConvertTimetoMinutesAMPM(sprTimeEdit.Text)
            
        Case 9, 15   ' Pay Time In, Pay Time Out.
            
            If Not IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Then
                OldValue = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
            Else
                OldValue = ""
            End If
            newValue = sprTimeEdit.Text
            If nCol = 9 Then
                ColName = "Pay Time In"
            Else
                ColName = "Pay Time Out"
            End If

            If sprTimeEdit.Text = "" Then
                m_TAdataRS.Fields.item(nCol - 2).Value = Null
            Else
                m_TAdataRS.Fields.item(nCol - 2).Value = m_Utility.ConvertTimetoMinutesAMPM(sprTimeEdit.Text)
            End If
            
            If nCol = 9 Then
                time_In = True
                
                If IsNull(m_TAdataRS!Pay_Date_In) Then
                    m_TAdataRS!Pay_Date_In = m_TAdataRS!Pay_Date
                End If

                sprTimeEdit.Col = 6
                sprTimeEdit.Text = Format(m_TAdataRS!Pay_Date_In, "mm/dd/yyyy")
                
            Else
            
                time_In = False
                
                If IsNull(m_TAdataRS!Pay_Date_Out) Then
                    m_TAdataRS!Pay_Date_Out = m_TAdataRS!Pay_Date
                End If

                sprTimeEdit.Col = 12
                sprTimeEdit.Text = Format(m_TAdataRS!Pay_Date_Out, "mm/dd/yyyy")
            
            End If

            If Not IsNull(m_TAdataRS.Fields.item(7).Value) And Not IsNull(m_TAdataRS.Fields.item(13).Value) Then
    
                    If MsgBox("Recalculate the hours?", 33) = 1 Then
                    
                        sprTimeEdit.Col = 2
                        Badge = sprTimeEdit.Text
                        m_RuleSet.SetEmployeeRecSetTobadge Badge
                    
                        ClockMin = CalculateMins(time_In)
                                                
                        m_TAdataRS!Auto_Lunch_Deduct = 0
                        
                        If m_TAdataRS!SystemGen = 2 Then
                            m_RuleSet.DeductTimeFromScheduledPayItem ClockMin, m_TAdataRS
                        Else
                            m_RuleSet.DeductTimeFromNonScheduledPayItem ClockMin, m_TAdataRS
                        End If
                        
                        SetRecalcHours ClockMin
                        CalcTotals
                        ReCalcPageTotalLine
                        
                    End If
                    
            End If

        Case 21 'Pay Code. tkr
            
            oldPayCode = m_TAdataRS.Fields!PayCode
            
            OldValue = GetPaycodeDescription(Trim(m_TAdataRS.Fields!PayCode))
            newValue = sprTimeEdit.Text
            ColName = "Pay Code"

            If gApp.UserObject.AttOfficer Then
            
                sprTimeEdit.Col = 20
                paySet = CBool(sprTimeEdit.Text)
                sprTimeEdit.Col = 21
                
                If CheckCodePermission(sprTimeEdit.TypeComboBoxCurSel + 1) And Not paySet Then
                
                    m_PayCodesRecSet.MoveFirst
                    m_PayCodesRecSet.Move sprTimeEdit.TypeComboBoxCurSel

                    If CheckIncrementExceptions(m_PayCodesRecSet!PayCode, m_TAdataRS.Fields!Pay_Hours) Then
                    
                        m_TAdataRS.Fields.item(15).Value = m_PayCodesRecSet!PayCode
                        AdjustSummary m_TAdataRS!Badge, m_TAdataRS!Pay_Hours, m_PayCodesRecSet!PayCode, 4
                        AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!Pay_Hours, oldPayCode, 4
                        
                    Else
                    
                        SetPaycode m_TAdataRS.Fields.item(15).Value
                    
                    End If
                    
                Else
                
                    If paySet Then
                        MsgBox "Pay item is locked by Payroll Officer", vbInformation
                    Else
                        MsgBox "Unauthorized selection", vbInformation
                    End If
                    
                    userSetCode = False
                    SetPaycode m_TAdataRS.Fields.item(15).Value
                    
                End If
                
            Else
            
                m_PayCodesRecSet.MoveFirst
                m_PayCodesRecSet.Move sprTimeEdit.TypeComboBoxCurSel

                If CheckIncrementExceptions(m_PayCodesRecSet!PayCode, m_TAdataRS.Fields!Pay_Hours) Then
                
                    m_TAdataRS.Fields.item(15).Value = m_PayCodesRecSet!PayCode
                    AdjustSummary m_TAdataRS!Badge, m_TAdataRS!Pay_Hours, m_PayCodesRecSet!PayCode, 1
                    AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!Pay_Hours, oldPayCode, 1
                    AdjustSummary m_TAdataRS!Badge, m_TAdataRS!AO_Hours, m_PayCodesRecSet!PayCode, 2
                    AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!AO_Hours, oldPayCode, 2
                    AdjustSummary m_TAdataRS!Badge, m_TAdataRS!Clock_Hours, m_PayCodesRecSet!PayCode, 3
                    AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!Clock_Hours, oldPayCode, 3

                Else
                
                    SetPaycode m_TAdataRS.Fields.item(15).Value
                
                End If
                
            End If
            
            CalcTotals
            ReCalcPageTotalLine
            
        Case 24, 25 'Memo, State
        
            If Not IsNull(m_TAdataRS.Fields.item(nCol - 3).Value) Then
                OldValue = m_TAdataRS.Fields.item(nCol - 3).Value
            Else
                OldValue = ""
            End If
            If nCol = 24 Then
                ColName = "Memo"
            Else
                ColName = "State"
            End If

            m_TAdataRS.Fields.item(nCol - 3).Value = sprTimeEdit.Text
            
        Case 23 'Department
        
            OldValue = GetDeptDescription(Trim(m_TAdataRS.Fields!Dept_ID))
            newValue = sprTimeEdit.Text
            ColName = "Department"
            
            m_DeptRecSet.MoveFirst
            m_DeptRecSet.Move sprTimeEdit.TypeComboBoxCurSel
            
            m_TAdataRS.Fields.item(24).Value = m_DeptRecSet!Dept_ID
                        
            CheckDeptMessage (Trim(m_TAdataRS!Dept_ID))
            
        Case 27 'Cost Center
            
            OldValue = GetCostCenterDescription(Trim(m_TAdataRS.Fields!Cost_Center))
            newValue = sprTimeEdit.Text
            ColName = "Cost Center"
            
            m_CostCenterRecSet.MoveFirst
            m_CostCenterRecSet.Move sprTimeEdit.TypeComboBoxCurSel

            m_TAdataRS.Fields.item(43).Value = m_CostCenterRecSet!ID
            
        Case 28 'Job Code
            
            OldValue = GetJobCodeDescription(Trim(m_TAdataRS.Fields!job_code))
            newValue = sprTimeEdit.Text
            ColName = "Job Code"
            
            m_JobCodeRecSet.MoveFirst
            m_JobCodeRecSet.Move sprTimeEdit.TypeComboBoxCurSel

            m_TAdataRS!job_code = m_JobCodeRecSet!job_code
            
        Case 22 'Attendance Code.
            
            OldValue = GetAttCodeDescription(Trim(m_TAdataRS.Fields!Att_Code))
            newValue = sprTimeEdit.Text
            ColName = "Attendance Code"
            
            m_AttCodeRecSet.MoveFirst
            m_AttCodeRecSet.Move sprTimeEdit.TypeComboBoxCurSel
            
            m_TAdataRS.Fields.item(44).Value = m_AttCodeRecSet!ID
            CalcTotals
            ReCalcPageTotalLine
            
        Case 18, 20 'Att. Off. Approval, Payroll Off. Approval.

            OldValue = m_TAdataRS.Fields.item(nCol).Value
            newValue = sprTimeEdit.Text
            If nCol = 18 Then
                ColName = "Att. Off. Approval"
            Else
                ColName = "Payroll Off. Approval"
            End If

            m_TAdataRS.Fields.item(nCol).Value = sprTimeEdit.Text
            
        Case 16 'Clock Hours
        
            Hours = m_Utility.ConvertTimetoMinutes(sprTimeEdit.Text)
            timeDiff = Hours - m_TAdataRS.Fields.item(16).Value
            
            OldValue = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(16).Value)
            newValue = sprTimeEdit.Text
            ColName = "Clock Hours"
             
            m_TAdataRS.Fields.item(16).Value = m_Utility.ConvertTimetoMinutes(sprTimeEdit.Text)
            AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 3
            
        Case 17 'Att. Off. Hours
        
            temp = sprTimeEdit.Text
            Hours = m_Utility.ConvertTimetoMinutes(sprTimeEdit.Text)
            timeDiff = Hours - m_TAdataRS.Fields.item(19).Value

            OldValue = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(19).Value)
            newValue = sprTimeEdit.Text
            ColName = "Att. Off. Hours"
            
            If CheckIncrementExceptions(m_TAdataRS!PayCode, Hours) Then
            
                AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 2
                m_TAdataRS.Fields.item(nCol).Value = Hours

                
                sprTimeEdit.Col = 20
                
                '
                ' set payroll officer hours
                '
                If sprTimeEdit.Text = "0" Then
                    AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 1
                    m_TAdataRS.Fields.item(19).Value = Hours
                    sprTimeEdit.Col = 19
                    sprTimeEdit.Text = temp
                End If
                
            Else
            
                sprTimeEdit.Text = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(17).Value)
            
            End If
            
            CalcTotals
            ReCalcPageTotalLine
                    
        Case 19 'Payroll Officer Hours.

            Hours = m_Utility.ConvertTimetoMinutes(sprTimeEdit.Text)
            timeDiff = Hours - m_TAdataRS.Fields.item(19).Value
            
            OldValue = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(19).Value)
            newValue = sprTimeEdit.Text
            ColName = "Payroll Off. Hours"
            
            If CheckIncrementExceptions(m_TAdataRS!PayCode, Hours) Then
            
                m_TAdataRS.Fields.item(19).Value = Hours
                                
            Else
            
                sprTimeEdit.Text = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(19).Value)
            
            End If

            CalcTotals
            AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 1
                               
    End Select

    sprTimeEdit.Col = 30
    sprTimeEdit.Row = Row
    RowID = m_TAdataRS!ID
    
    m_Audits.AddItemToAudits CStr(Col), ColName, OldValue, newValue, RowID
    
    m_TAdataRS.Update
    m_Mode = KEdit
    ACBEditTime.Tools(6).Enabled = True
    
                
    If m_ViewMode = 0 Then
        CalculatePostPTO
    End If

    
    Exit Sub
    
sprTimeEdit_Change_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|sprTimeEdit|Change"
    
End Sub

Public Sub SetRecalcHours(ClockMin As Integer)
Dim timeStr As String
Dim timeDiff As Integer
    
    timeStr = m_Utility.ConvertMinutestoTime(ClockMin)
    
    sprTimeEdit.Col = 16
    sprTimeEdit.Text = timeStr
    timeDiff = ClockMin - m_TAdataRS.Fields.item(16).Value
    AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 3
    m_TAdataRS.Fields.item(16).Value = ClockMin
    
    
    '
    ' set att. officer hours
    '
    sprTimeEdit.Col = 18

    If sprTimeEdit.Text = "0" Then
        sprTimeEdit.Col = 17
        timeDiff = ClockMin - m_TAdataRS.Fields.item(17).Value
        AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 2
        m_TAdataRS.Fields.item(17).Value = ClockMin
        sprTimeEdit.Text = timeStr
    End If
    
    
    '
    ' set payroll officer hours
    '
    
    sprTimeEdit.Col = 20

    If sprTimeEdit.Text = "0" Then
        sprTimeEdit.Col = 19
        timeDiff = ClockMin - m_TAdataRS.Fields.item(19).Value
        AdjustSummary m_TAdataRS!Badge, timeDiff, m_TAdataRS!PayCode, 1
        m_TAdataRS.Fields.item(19).Value = ClockMin
        sprTimeEdit.Text = timeStr
    End If

End Sub

Public Function CalculateMins(In_Time As Boolean) As Long
Dim timeInStr As String
Dim timeOutStr As String
Dim Transid As Long
Dim PayDate As String


'
' general info varibles
'
Dim PayCode As String
Dim MaxShiftMins As Integer
Dim Punchmargin As Integer
Dim Max_Time_Off_Clock As Integer
Dim PunchFilter As Integer


    If IsNull(m_TAdataRS!Pay_Date_In) Then
        m_TAdataRS!Pay_Date_In = m_TAdataRS!Pay_Date
    End If
    
    If IsNull(m_TAdataRS!Pay_Date_Out) Then
        m_TAdataRS!Pay_Date_Out = m_TAdataRS!Pay_Date
    End If
    
    timeInStr = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(7).Value)
    timeOutStr = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(13).Value)

    CalculateMins = DateDiff("n", Trim(m_TAdataRS.Fields.item(4).Value) + " " + timeInStr, Trim(m_TAdataRS.Fields.item(10).Value) + " " + timeOutStr)
    
    If CalculateMins > 1439 Then
        
        If In_Time Then
            m_TAdataRS.Fields.item(4).Value = m_TAdataRS.Fields.item(10).Value
            CalculateMins = DateDiff("n", Trim(m_TAdataRS.Fields.item(4).Value) + " " + timeInStr, Trim(m_TAdataRS.Fields.item(10).Value) + " " + timeOutStr)
            
            If CalculateMins < 0 Then
                m_TAdataRS.Fields.item(4).Value = Format(DateAdd("d", -1, m_TAdataRS.Fields.item(10).Value), "yyyy/mm/dd")
            End If
            
        Else
            m_TAdataRS.Fields.item(10).Value = m_TAdataRS.Fields.item(4).Value
            CalculateMins = DateDiff("n", Trim(m_TAdataRS.Fields.item(4).Value) + " " + timeInStr, Trim(m_TAdataRS.Fields.item(10).Value) + " " + timeOutStr)
            
            If CalculateMins < 0 Then
                m_TAdataRS.Fields.item(10).Value = Format(DateAdd("d", 1, m_TAdataRS.Fields.item(4).Value), "yyyy/mm/dd")
            End If
            
        End If
        
    ElseIf CalculateMins < 0 Then
        
        If In_Time Then
            m_TAdataRS.Fields.item(4).Value = Format(DateAdd("d", -1, m_TAdataRS.Fields.item(10).Value), "yyyy/mm/dd")
            CalculateMins = DateDiff("n", Trim(m_TAdataRS.Fields.item(4).Value) + " " + timeInStr, Trim(m_TAdataRS.Fields.item(10).Value) + " " + timeOutStr)
            
            If CalculateMins > 1439 Then
                m_TAdataRS.Fields.item(4).Value = m_TAdataRS.Fields.item(10).Value
            End If
            
        Else
            m_TAdataRS.Fields.item(10).Value = Format(DateAdd("d", 1, m_TAdataRS.Fields.item(4).Value), "yyyy/mm/dd")
            CalculateMins = DateDiff("n", Trim(m_TAdataRS.Fields.item(4).Value) + " " + timeInStr, Trim(m_TAdataRS.Fields.item(10).Value) + " " + timeOutStr)
            
            If CalculateMins > 1439 Then
                m_TAdataRS.Fields.item(10).Value = m_TAdataRS.Fields.item(4).Value
            End If
            
        End If
        
    End If

    sprTimeEdit.Col = 6
    sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(4).Value, "mm/dd/yyyy")
    
    sprTimeEdit.Col = 12
    sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(10).Value, "mm/dd/yyyy")
    
    
    CalculateMins = DateDiff("n", Trim(m_TAdataRS.Fields.item(4).Value) + " " + timeInStr, Trim(m_TAdataRS.Fields.item(10).Value) + " " + timeOutStr)

    m_RuleSet.GetGeneralInfo PayCode, MaxShiftMins, Punchmargin, Max_Time_Off_Clock, Punch_Filter
    result = m_RuleSet.GetTransActionInfo(m_TAdataRS!Pay_Date_In, m_TAdataRS!Pay_Time_In, m_TAdataRS!Badge, Max_Time_Off_Clock, Transid, PayDate, m_TAdataRS!ID)

    If result Then
        m_TAdataRS!Transid = Transid
        m_TAdataRS!Pay_Date = PayDate
        sprTimeEdit.Col = 3
        sprTimeEdit.Text = Format(m_TAdataRS!Pay_Date, "mm/dd/yyyy")
    End If
    
    
End Function

Private Sub sprTimeEdit_DragDropBlock(ByVal Col As Long, ByVal Row As Long, ByVal Col2 As Long, ByVal Row2 As Long, ByVal NewCol As Long, ByVal NewRow As Long, ByVal NewCol2 As Long, ByVal NewRow2 As Long, ByVal Overwrite As Boolean, Action As Integer, DataOnly As Boolean, Cancel As Boolean)
Dim sourceRow As Integer
Dim sourceCol As Integer
Dim result As Integer

    If Col <> Col2 Or Row <> Row2 Then
        Cancel = True
    End If
    
    If Col <> 9 And Col <> 8 And Col <> 14 And Col <> 15 Then
        Cancel = True
    End If
    
    If NewCol <> 8 And NewCol <> 9 And NewCol <> 14 And NewCol <> 15 Then
        Cancel = True
    End If
    
    DataOnly = True
    
     
     
End Sub

Private Sub sprTimeEdit_KeyDown(KeyCode As Integer, Shift As Integer)
Dim Col As Integer

    Col = sprTimeEdit.ActiveCol
    
    If Col <> 8 And Col <> 9 And Col <> 14 And Col <> 15 And Col <> 23 Then
        Exit Sub
    End If

    If KeyCode = 46 Then
   
        sprTimeEdit.Col = sprTimeEdit.ActiveCol
        sprTimeEdit.Row = sprTimeEdit.ActiveRow
        
        If sprTimeEdit.Lock = False Then
            sprTimeEdit.Text = ""
        End If
        
    End If
    
End Sub


Private Sub sprTimeEdit_RightClick(ByVal ClickType As Integer, ByVal Col As Long, ByVal Row As Long, ByVal MouseX As Long, ByVal MouseY As Long)
Dim dynaPtr As String
Dim ClockMin As Integer
Dim time_In As Boolean
Dim Badge As String


    If Row = 0 Then Exit Sub
    
    sprTimeEdit.Row = Row
    sprTimeEdit.Col = 30
    dynaPtr = sprTimeEdit.Text
    
    If dynaPtr <> "" Then
        FindRecord CLng(dynaPtr)
        sprTimeEdit.Col = Col
        nCol = Col
        frmMain.mnuAudit.Visible = True
    Else
        PopupMenu frmMain.mnuTimeCard
        Exit Sub
    End If
    

    If Not IsNull(m_TAdataRS!Scheduled_Time_In) And (Col = 9 Or Col = 15) Then

        frmMain.mnuFillsch.Visible = True
        
    End If
    
    m_RowID = m_TAdataRS!ID
    
    PopupMenu frmMain.mnuTimeCard

    frmMain.mnuAudit.Visible = False
    frmMain.mnuFillsch.Visible = False
    
End Sub

Private Sub UserControl_Hide()

    If Not m_frmLoad Is Nothing Then
        Unload m_frmLoad
        m_LoadFrmLoaded = False
    End If
    

End Sub

Private Sub UserControl_Initialize()

Dim Col As Integer
Dim intDateWidth As Integer
Dim intTimeWidth As Integer
Dim SplitSet As Integer
    
    Set m_Utility = New cUtility
    Set m_RuleSet = New cRulesets
    Set m_Audits = New cAudits

    ACBEditTime.Bands(0).Visible = True
    intDateWidth = 14
    intTimeWidth = 13
    sprTimeEdit.MaxCols = 31
    
    sprTimeEdit.GridSolid = False
    
    Col = 0
    sprTimeEdit.Row = 0
    
    'Create Employee Name column
    Col = 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 14
    sprTimeEdit.Text = "Employee Name"
    
    'Create Badge # column 2
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 7
    sprTimeEdit.Text = "Badge #"
    
    'Create Pay date Date In column 3
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 11
    sprTimeEdit.Text = "Pay Date"
        
    
    'Create Sched. Date In column 4
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intDateWidth
    sprTimeEdit.Text = "Sch. Date In"
    
    
    'Create Actual Date In column 5
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intDateWidth
    sprTimeEdit.Text = "Act.Date In"
        
    'Create Pay Date In column 6
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intDateWidth
    sprTimeEdit.Text = "Pay Date In"
    
    'Create Sch. Time In column 7
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intTimeWidth
    sprTimeEdit.Text = "Sch.Time In"
    
    'Create Actual Time In column 8
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intTimeWidth
    sprTimeEdit.Text = "Act.Time In"

    'Create Pay Time In column 9
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intTimeWidth
    sprTimeEdit.Text = "Pay Time In"
    
    'Create Scheduled Date Out column 10
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intDateWidth
    sprTimeEdit.Text = "Sch.Date Out"
    
    'Create Actual Date Out column 11
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intDateWidth
    sprTimeEdit.Text = "Act.Date Out"
    
    'Create Pay Date Out column 12
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intDateWidth
    sprTimeEdit.Text = "Pay Date Out"
    
    'Create Scheduled Time Out column 13
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intTimeWidth
    sprTimeEdit.Text = "Sch.Time Out"
    
    'Create Actual Time Out column 14
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intTimeWidth
    sprTimeEdit.Text = "Act.Time Out"

    'Create Pay Time Out column 15
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = intTimeWidth
    sprTimeEdit.Text = "Pay Time Out"
    
    'Create Clock Hours column 16
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 12
    sprTimeEdit.Text = "Clock Hours"
    
    'Create Attendance Off. Hours column 17
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 12
    sprTimeEdit.Text = "Att. Off. Hours"
    
    'Create Attendance Off. Approval column 18
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 2
    sprTimeEdit.Text = " "
    
    'Create Payroll Off. Hours column 19
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 12
    sprTimeEdit.Text = "Payroll Off. Hours"
    
    'Create Payroll Off. Approval column 20
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 2
    sprTimeEdit.Text = " "
    
    'Create Paycode column 21
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 15
    sprTimeEdit.Text = "Paycode"
    
    'Create Attendance Code column 22
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 13
    sprTimeEdit.Text = "Att. Code"
    
    'Create Department column 23
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 13
    sprTimeEdit.Text = "Dept."
    
    'Create Memo column 24
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 20
    sprTimeEdit.Text = "Memo"
    
    'Create State column 25
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 6
    sprTimeEdit.Text = "State"
    
    'Pay Type Column 26
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 1
    sprTimeEdit.ColHidden = True
    
    'Create Cost Center column 27
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 13
    sprTimeEdit.Text = "Cost Center"
    
    'Create job code column 28
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 13
    sprTimeEdit.Text = "Job Code"
        
    'Sort Column 29
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColWidth(Col) = 50
    sprTimeEdit.ColHidden = True
    
    'Row ID Column 30
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColHidden = True
    
    'Child Column 31
    Col = Col + 1
    sprTimeEdit.Col = Col
    sprTimeEdit.ColHidden = True

    
    
    '
    ' set font for headers
    '
    sprTimeEdit.Row = 0
    sprTimeEdit.Col = -1
    
    sprTimeEdit.Font.Size = 8
    sprTimeEdit.Font.Name = "MS Sans Serif"
    sprTimeEdit.Font.Bold = True

    sprTimeEdit.ColsFrozen = 3
    
    '
    ' set font for summary headers
    '
    sprSummary.Row = 0
    sprSummary.Col = -1
    
    sprSummary.Font.Size = 8
    sprSummary.Font.Name = "MS Sans Serif"
    sprSummary.Font.Bold = True

    sprSummary.ColsFrozen = 3
    
    '
    ' attach spreads to splitter
    '
    
    ctlSplitterEx1.AttachObjects sprSummary, sprTimeEdit, True
    ctlSplitterEx1.TileMode = TILE_VERTICALLY
    
    
    '
    ' build paycode summary spread
    '

    sprSingleSummary.MaxCols = 4
    
    sprSingleSummary.GridSolid = False
    
    Col = 0
    sprSingleSummary.Row = 0
    
    'Create Paycode column
    Col = 1
    sprSingleSummary.Col = Col
    sprSingleSummary.ColWidth(Col) = 5
    sprSingleSummary.Text = "Paycode"
    
    'Create Clock Hours column
    Col = Col + 1
    sprSingleSummary.Col = Col
    sprSingleSummary.ColWidth(Col) = 5
    sprSingleSummary.Text = "Clock Hours"
    
    'Create Att. Hours In column
    Col = Col + 1
    sprSingleSummary.Col = Col
    sprSingleSummary.ColWidth(Col) = 5
    sprSingleSummary.Text = "Att. Hours"
    
    'Create Pay Hours In column
    Col = Col + 1
    sprSingleSummary.Col = Col
    sprSingleSummary.ColWidth(Col) = 5
    sprSingleSummary.Text = "Pay Hours"

    '
    ' set single summary spread
    '
    sprSingleSummary.Row = 0
    sprSingleSummary.Col = -1
    
    sprSingleSummary.Font.Size = 8
    sprSingleSummary.Font.Name = "MS Sans Serif"
    sprSingleSummary.Font.Bold = True

    sprSingleSummary.ColsFrozen = 3
    
    
    '
    ' set single summary spread
    '
    Col = 0
    sprEmployeeSummary.Row = 0

    'Create Item column
    Col = Col + 1
    sprEmployeeSummary.Col = Col
    sprEmployeeSummary.ColWidth(Col) = sprEmployeeSummary.width * 0.5
    sprEmployeeSummary.Text = "Item"
    
    'Create Value column
    Col = Col + 1
    sprEmployeeSummary.Col = Col
    sprEmployeeSummary.ColWidth(Col) = sprEmployeeSummary.width * 0.5
    sprEmployeeSummary.Text = "Value"

    sprEmployeeSummary.Row = 0
    sprEmployeeSummary.Col = -1
    
    sprEmployeeSummary.Font.Size = 8
    sprEmployeeSummary.Font.Name = "MS Sans Serif"
    sprEmployeeSummary.Font.Bold = True

    sprEmployeeSummary.ColsFrozen = 3

    ACBEditTime.Tools(6).Enabled = False
    
    
End Sub

Public Sub GetLockOutDate()

    m_RuleSet.PayPeriodRecSet = m_PayPeriodRecSet
    m_LockOutDate = m_RuleSet.GetLockOutDate
    
End Sub


Public Sub LockRows()

Dim paySet As Boolean
Dim iDays As Single
    
   With sprTimeEdit
   
        For i = 1 To .MaxRows
        
            .Row = i
            .Row2 = i
            .Col = 20
            paySet = CBool(.Text)
                    
            .Col = 3
            CheckTimePeriodLock (Trim(.Text))
            
            .Col = 30
            m_TAdataRS.MoveFirst
            m_TAdataRS.Move CLng(.Text) - 1

            CheckDeptLock (Trim(m_TAdataRS!Dept_ID))
                   
        '
        ' lock first three columns of the spr
        '
        
            If paySet And Not gApp.UserObject.PayOfficer Then
                .BlockMode = True
                .Col = 1
                .Col2 = .MaxCols
                .Lock = True
                .Protect = True
                .BackColor = &HE0E0E0
                .BlockMode = False
            End If
            
        Next i
            
    End With


End Sub


Public Sub RecalulateTimes()
Dim SQLStr As String
Dim userType As Integer

    CheckIfDirty
    userSetCode = False
    SQLStr = "Select * from " & gApp.Database.Identifier & "Day_Hour_Employee as T"

    DoEvents
    Screen.MousePointer = 13
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    frmRecalc.DeptMapWhereStr = m_DeptMapWhereStr
    frmRecalc.ConfigRecSet = m_ConfigRecSet
    frmRecalc.DepartmentRecSet = m_DeptRecSet
    frmRecalc.EmployeeClassRecSet = m_EmployeeClassRecSet
    frmRecalc.EmployeeRecSet = m_EmployeeRecSet
    frmRecalc.PayCodeRecSet = m_PayCodesRecSet
    frmRecalc.PayPeriodRecSet = m_PayPeriodRecSet
    frmRecalc.AttCodeRecSet = m_AttCodeRecSet
    frmRecalc.LockOutDate = m_LockOutDate
        
    frmRecalc.OpenDynasets gApp.UserObject.UserID, userType
    frmRecalc.StartProc
    Screen.MousePointer = 0
    frmRecalc.Show 1
    Unload frmRecalc
    
    If Not m_TAdataRS Is Nothing Then

        If MsgBox("Do you want to refresh the current time screen?", vbYesNo) = vbYes Then
            m_TAdataRS.Requery
            BuildTimeEditScreen True
        End If
        
    End If

End Sub

Public Sub AddPageTotalLine()

    With sprTimeEdit
    
        .MaxRows = sprTimeEdit.MaxRows + 1
        i = sprTimeEdit.MaxRows
        .BlockMode = True
        .Col = 1
        .Col2 = 26
        .Row = i
        .Row2 = i
        .CellBorderType = SS_BORDER_TYPE_TOP
        .CellBorderStyle = SS_BORDER_STYLE_SOLID
        .Action = SS_ACTION_SET_CELL_BORDER
        .TypeHAlign = SS_CELL_H_ALIGN_RIGHT
        .Lock = True
        .Protect = True
        .CellType = SS_CELL_TYPE_EDIT
        .FontBold = True
        .BlockMode = False
        .RowHeight(i) = 25
        
        .Col = 1
        .Text = "Page Total:"
        
        m_ATTPageTotHours = m_ATTPageTotHours + Int(m_ATTPageTotMin / 60)
        sprTimeEdit.Col = 17
        sprTimeEdit.Text = CStr(m_ATTPageTotHours) + ":" + String(2 - Len(CStr(m_ATTPageTotMin Mod 60)), "0") + CStr(m_ATTPageTotMin Mod 60)
        sprTimeEdit.TypeHAlign = 1
        
        m_PageTotHours = m_PageTotHours + Int(m_PageTotMin / 60)
        sprTimeEdit.Col = 19
        sprTimeEdit.Text = CStr(m_PageTotHours) + ":" + String(2 - Len(CStr(m_PageTotMin Mod 60)), "0") + CStr(m_PageTotMin Mod 60)
        sprTimeEdit.TypeHAlign = 1
            
    End With

End Sub

Public Sub ReCalcPageTotalLine()

    With sprTimeEdit
    
        .Row = sprTimeEdit.MaxRows
        
        m_ATTPageTotHours = m_ATTPageTotHours + Int(m_ATTPageTotMin / 60)
        sprTimeEdit.Col = 17
        sprTimeEdit.Text = CStr(m_ATTPageTotHours) + ":" + String(2 - Len(CStr(m_ATTPageTotMin Mod 60)), "0") + CStr(m_ATTPageTotMin Mod 60)
        sprTimeEdit.TypeHAlign = 1
        
        m_PageTotHours = m_PageTotHours + Int(m_PageTotMin / 60)
        sprTimeEdit.Col = 19
        sprTimeEdit.Text = CStr(m_PageTotHours) + ":" + String(2 - Len(CStr(m_PageTotMin Mod 60)), "0") + CStr(m_PageTotMin Mod 60)
        sprTimeEdit.TypeHAlign = 1
            
    End With

End Sub


Public Sub HideColumns()
Dim ColRead As Boolean
Dim ColWrite As Boolean
Dim ColHide As Boolean

On Error GoTo HideColumns_ERROR

'
' Hide the columns in the spread that they specified in Settings. tkr
'

    If Not (m_ProfileRecset.EOF And m_ProfileRecset.BOF) Then
        useProfile = True
    End If
    
    For i = 2 To 28
    
        If i = 19 Then
            FldPtr = i - 1
        ElseIf i > 25 Then
            FldPtr = i - 3
        ElseIf i > 19 Then
            FldPtr = i - 2
        Else
            FldPtr = i
        End If
        
        colptr = ((FldPtr - 2) * 3) + 2
        ColRead = CBool(m_TAPermissionsRecset.Fields(colptr))
        ColWrite = CBool(m_TAPermissionsRecset.Fields(colptr + 1))
        
        If useProfile Then
            ColHide = Not CBool(m_ProfileRecset.Fields(FldPtr + 3))
        Else
            ColHide = CBool(m_TAPermissionsRecset.Fields(colptr + 2))
        End If

        sprTimeEdit.Col = i
    
        Select Case i
        
            Case 18, 20, 26
            
            Case 17, 19
            
                If (ColRead Or ColWrite) And Not ColHide Then
                    sprTimeEdit.ColHidden = False
                    sprTimeEdit.Col = i + 1
                    sprTimeEdit.ColHidden = False
                Else
                    sprTimeEdit.ColHidden = True
                    sprTimeEdit.Col = i + 1
                    sprTimeEdit.ColHidden = True
                End If
            
            Case Else
            
                If (ColRead Or ColWrite) And Not ColHide Then
                    sprTimeEdit.ColHidden = False
                Else
                    sprTimeEdit.ColHidden = True
                End If

        End Select
                
    Next i
    
    Exit Sub
    
HideColumns_ERROR:
    
    
End Sub

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode = KEdit And m_Asked = False Then
        result = MsgBox("Do want to save your changes to times?", 36)
        
        If result = 6 Then
            SaveChanges
            DoEvents
        Else
            m_Asked = True
        End If
        
    End If

End Sub

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue
    
End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodesRecSet = vNewValue
    
    Set m_PTOCodes = Nothing
    Set m_PTOCodes = New Collection
    Set m_UPTOCodes = Nothing
    Set m_UPTOCodes = New Collection
    Set m_SickCodes = Nothing
    Set m_SickCodes = New Collection

    
   Do While Not m_PayCodesRecSet.EOF

        If m_PayCodesRecSet!DecfromPTO Then
            m_PTOCodes.Add m_PayCodesRecSet!PayCode, m_PayCodesRecSet!PayCode
        End If
        
        If m_PayCodesRecSet!DecfromUPTO Then
            m_UPTOCodes.Add m_PayCodesRecSet!PayCode, m_PayCodesRecSet!PayCode
        End If
           
        m_PayCodesRecSet.MoveNext

    Loop

    
End Property

Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

    Set m_AttCodeRecSet = vNewValue
    m_RuleSet.AttCodeRecSet = m_AttCodeRecSet
    
End Property

Public Property Let CostCenterRecSet(ByVal vNewValue As Variant)

    Set m_CostCenterRecSet = vNewValue
    
End Property
Public Property Let JobCodeRecSet(ByVal vNewValue As Variant)

    Set m_JobCodeRecSet = vNewValue
    
End Property

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    GetLockOutDate
    
End Property
Public Property Let DeptUserMapRecSet(ByVal vNewValue As Variant)

    Set m_DeptUserMapRecSet = vNewValue
    
End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue
    m_RuleSet.EmployeeRecSet = m_EmployeeRecSet

End Property

Public Sub EnableDisableButtons()
Dim FileType As Integer

On Error GoTo EnableDisableButtons_ERROR

    If sprTimeEdit.MaxRows = 0 Then
            
        ACBEditTime.Tools(0).Enabled = True
        ACBEditTime.Tools(1).Enabled = False
        ACBEditTime.Tools(2).Enabled = False
        ACBEditTime.Tools(3).Enabled = False
        ACBEditTime.Tools(4).Enabled = False
        ACBEditTime.Tools(5).Enabled = False
        ACBEditTime.Tools(7).Enabled = True
        ACBEditTime.Tools(8).Enabled = True
        ACBEditTime.Tools(9).Enabled = True
        ACBEditTime.Tools(10).Enabled = True
        ACBEditTime.Tools("11").Enabled = False
        frmMain.mnuAudit.Enabled = False
        frmMain.mnuRecalc.Enabled = False
        frmMain.mnuUndoOT.Enabled = False
        frmMain.mnuShift.Enabled = False

    Else
    
        ACBEditTime.Tools(0).Enabled = True
        ACBEditTime.Tools(1).Enabled = True
        ACBEditTime.Tools(2).Enabled = gApp.UserObject.InsertRows
        ACBEditTime.Tools(3).Enabled = gApp.UserObject.DeleteRows
        ACBEditTime.Tools(4).Enabled = True
        ACBEditTime.Tools(5).Enabled = True
        ACBEditTime.Tools(7).Enabled = True
        ACBEditTime.Tools(8).Enabled = gApp.UserObject.FutureEvent
        ACBEditTime.Tools(9).Enabled = gApp.UserObject.SchedOverride
        ACBEditTime.Tools(10).Enabled = True
        
        If m_ViewMode = 0 Then
            ACBEditTime.Tools("11").Enabled = True
        Else
            ACBEditTime.Tools("11").Enabled = False
        End If
        
        frmMain.mnuAudit.Enabled = True
        frmMain.mnuRecalc.Enabled = True
        frmMain.mnuUndoOT.Enabled = True
        frmMain.mnuShift.Enabled = True
        
    End If
              
Exit Sub
    
EnableDisableButtons_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|EnableDisableButtons"

End Sub

Private Sub UserControl_Resize()

    On Error GoTo RESIZE_ERROR
        
        
    sprSingleSummary.width = (UserControl.width * 0.3)
    sprEmployeeSummary.width = (UserControl.width * 0.6)
    
    sprSingleSummary.Left = 10
    sprEmployeeSummary.Left = sprSingleSummary.width + 60
    Label3.Left = sprEmployeeSummary.Left
    
    sprEmployeeSummary.ColWidth(1) = (sprEmployeeSummary.width * 0.3)
    sprEmployeeSummary.ColWidth(2) = (sprEmployeeSummary.width * 0.7)
    
    sprSingleSummary.ColWidth(1) = (sprSingleSummary.width / 4)
    sprSingleSummary.ColWidth(2) = (sprSingleSummary.width / 4)
    sprSingleSummary.ColWidth(3) = (sprSingleSummary.width / 4)
    sprSingleSummary.ColWidth(4) = (sprSingleSummary.width / 4)
        
    If m_ViewMode = 1 Then
    
        ctlSplitterEx1.Left = 10
        ctlSplitterEx1.width = UserControl.width - 200
        ctlSplitterEx1.Top = 700
        ctlSplitterEx1.Height = UserControl.Height - 1000
        
    Else
    
        ctlSplitterEx1.Left = 10
        ctlSplitterEx1.width = UserControl.width - 200
        ctlSplitterEx1.Top = 700
        ctlSplitterEx1.Height = UserControl.Height * 0.45
        Label3.Top = ctlSplitterEx1.Height + 800
        Label1.Top = ctlSplitterEx1.Height + 800
        sprSingleSummary.Top = ctlSplitterEx1.Height + 1050
        sprEmployeeSummary.Top = ctlSplitterEx1.Height + 1050
        
    End If
    
    
RESIZE_ERROR:
    
End Sub

Private Sub BuildTimeEditScreen(Refresh As Boolean)
Dim buffer As String
Dim x As Long
Dim i As Integer
Dim j As Integer
Dim foundAdd As Boolean
Dim tokenCols() As String
    
    On Error GoTo ERROR_INITTIMEEDITF
    Screen.MousePointer = 13
    m_ControlInited = False
    
    '
    ' clear spread
    '
    
    sprTimeEdit.MaxRows = 0
    
    '
    ' load spread sheet all data
    '
    m_userSetCode = False
    FillSprWithTimes Refresh
    m_userSetCode = True
    
    sprTimeEdit.Visible = True
    m_ControlInited = True
    Screen.MousePointer = 0
    Exit Sub
    
ERROR_INITTIMEEDITF:

    Screen.MousePointer = 0
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|BuildTimeEditScreen"
    
End Sub

Public Sub FillSprWithTimes(Refresh As Boolean)
Dim i As Integer
Dim lastText As String
Dim recCount As Integer
Dim temp As String
Dim prevDept As String
Dim nCol As Integer
Dim PayCodeHolder As String
Dim DeptHolder As String
Dim ClockMin As Single
Dim st_time As String
Dim end_time As String
    
    On Error GoTo FILLSPRWITHTIMES_ERROR
    
    m_PageTotHours = 0
    m_PageTotMin = 0
    m_ATTPageTotHours = 0
    m_ATTPageTotMin = 0
    m_rowCount = 0
    
    
    If m_ViewMode = 1 Then
        badgeStart = 1
        badgeEnd = m_BadgeColl.Count
    Else
        badgeStart = m_LastRow
        badgeEnd = m_LastRow
    End If

    Set m_EmployeeSummaries = New cEmployees
    For i = badgeStart To badgeEnd
        m_EmployeeSummaries.GetPaySummary m_BadgeColl.item(i)
    Next i
            
    sprTimeEdit.Visible = False
    sprTimeEdit.MaxRows = 0

    FormatSpr

    If m_TAdataRS.EOF And m_TAdataRS.BOF Then
        m_lbStatus.Caption = "Idle"
        m_pbStatus.Value = 0
        m_lbStatus.Refresh
        sprSingleSummary.MaxRows = 0
        
        MsgBox "No rows found", vbInformation
        Exit Sub
    End If

    m_lbStatus.Caption = "Filling the spreadsheet..."
    m_pbStatus.Max = m_TAdataRS.RecordCount
    m_pbStatus.Value = 0
    m_lbStatus.Refresh

    m_TAdataRS.MoveFirst
   
    i = 1
    
    PayCodeHolder = GetSprPaycodes()
    DeptHolder = GetSprDepts()
    AttCodesHolder = GetSprAttCodes()
    CostCenterHolder = GetSprCostCenters()
    JobHolder = GetSprJobCodes()
    
    Set m_Utility = New cUtility
    
    Do While Not m_TAdataRS.EOF
        m_rowCount = m_rowCount + 1
        
        '
        ' fill cols
        '
        
        m_pbStatus.Value = m_rowCount
        sprTimeEdit.Row = m_rowCount
        sprTimeEdit.RowHeight(m_rowCount) = 11
        
        
        For nCol = 2 To 31
            
            sprTimeEdit.Col = nCol

            Select Case nCol
            
                Case 2
                
                    sprTimeEdit.Col = 2
                    sprTimeEdit.Text = m_TAdataRS.Fields.item(nCol - 1).Value

            
                Case 3 'Pay Date  . tkr
                
                    sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(nCol - 1).Value, "mm/dd/yyyy")
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                
                Case 4, 10 'Scheduled Date In,Scheduled Date Out,  tkr
                
                    
                    If IsNull(m_TAdataRS.Fields.item(nCol + 1).Value) Or Trim(m_TAdataRS.Fields.item(nCol + 1).Value) = "" Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(nCol + 1).Value, "mm/dd/yyyy")
                    End If
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                    
                Case 5, 6, 11, 12 'Actual Date In, Pay Date In, Actual Date Out, Pay Date Out. tkr
                
                    If IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Or Trim(m_TAdataRS.Fields.item(nCol - 2).Value) = "" Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(nCol - 2).Value, "mm/dd/yyyy")
                    End If
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter
                    
                    
                Case 7, 13 'Scheduled Time In, Scheduled Time Out. tkr
                    
                    If IsNull(m_TAdataRS.Fields.item(nCol + 1).Value) Or m_TAdataRS.Fields.item(nCol + 1).Value = "     " Then
                       sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol + 1).Value)
                    End If
                    
                    sprTimeEdit.BlockMode = True
                    sprTimeEdit.Col2 = sprTimeEdit.Col
                    sprTimeEdit.Row2 = sprTimeEdit.Row
                    sprTimeEdit.ForeColor = &HC000&
                    sprTimeEdit.BlockMode = False

                    
                Case 8, 9  'Actual Time In, Pay Time In. tkr

                    If IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Or m_TAdataRS.Fields.item(nCol - 2).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
                    End If
                    
                    
                    If Not IsNull(m_TAdataRS!Parent_RowID) Then
                        
                        sprTimeEdit.BlockMode = True
                        sprTimeEdit.Col2 = sprTimeEdit.Col
                        sprTimeEdit.Row2 = sprTimeEdit.Row
                        sprTimeEdit.ForeColor = &HFF0000
                        sprTimeEdit.BlockMode = False
                       
                        
                    End If
                    
                Case 14, 15  ' Actual Time Out, Pay Time Out. tkr
                    
                    If IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Or m_TAdataRS.Fields.item(nCol - 2).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
                    End If
                    
                    
                    If Not IsNull(m_TAdataRS!Parent_RowID) Then
                        
                        sprTimeEdit.BlockMode = True
                        sprTimeEdit.Col2 = sprTimeEdit.Col
                        sprTimeEdit.Row2 = sprTimeEdit.Row
                        sprTimeEdit.ForeColor = &HFF0000
                        sprTimeEdit.BlockMode = False
                       
                    End If
                    
                Case 21 'Pay Code. tkr
                    
                    SetPaycode Trim(m_TAdataRS.Fields.item(nCol - 6).Value)
                    
                Case 24, 25 'Memo, State. tkr
                
                    If IsNull(m_TAdataRS.Fields.item(nCol - 3).Value) Or m_TAdataRS.Fields.item(nCol - 3).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_TAdataRS.Fields.item(nCol - 3).Value
                    End If
                    
                Case 23 'Department. tkr
                    
                    SetDept Trim(m_TAdataRS.Fields.item(24).Value)
                    
                    
                Case 18, 20 'AO Approval, Payroll Approval. tkr

                    If IsNull(m_TAdataRS.Fields.item(nCol).Value) Or m_TAdataRS.Fields.item(nCol).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Trim(m_TAdataRS.Fields.item(nCol).Value)
                    End If
                    
                    
                Case 16, 17, 19 'Clock Hours, Attendance Officer Hours, Payroll Hours. tkr
                    
                    If IsNull(m_TAdataRS.Fields.item(nCol).Value) Or m_TAdataRS.Fields.item(nCol).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(nCol).Value)
                    End If
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                    
                Case 26 'Pay Type
                
                    If IsNull(m_TAdataRS.Fields.item(nCol + 2).Value) Or m_TAdataRS.Fields.item(nCol + 1).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Trim(m_TAdataRS.Fields.item(nCol + 1).Value)
                    End If
                    
                Case 27 'Cost Center. RSO
                    
                    SetCostCenter Trim(m_TAdataRS.Fields.item(43).Value)
                    
                Case 22 'Att. Code. RSO
                    
                    SetAttCode Trim(m_TAdataRS.Fields.item(44).Value)
                  
                Case 28 'Job Code Column. tkr
                
                    SetJobColumn m_TAdataRS!job_code
                    
                Case 29 'Sort Column. tkr
                
                    SetSortColumn m_TAdataRS
                    
                Case 30 'Record pointer. RSO
                
                    sprTimeEdit.Text = m_rowCount
                    
                Case 31 'Parent pointer. RSO
                
                    If Not IsNull(m_TAdataRS!Parent_RowID) Then
                        sprTimeEdit.Text = CStr(m_TAdataRS!Parent_RowID)
                    End If
                    
                End Select
                
                
        Next nCol
        
        If Not Refresh Then
            Badge = Trim(m_TAdataRS.Fields.item(1).Value)
            If ISPTOCode(m_TAdataRS.Fields.item(15).Value) Then
                m_PTOObjectColl.item(Badge).PTOInSpr = m_PTOObjectColl.item(Badge).PTOInSpr + m_TAdataRS.Fields.item(19).Value
            End If
            
            If ISUPTOCode(m_TAdataRS.Fields.item(15).Value) Then
                m_PTOObjectColl.item(Badge).UPTOInSpr = m_PTOObjectColl.item(Badge).UPTOInSpr + m_TAdataRS.Fields.item(19).Value
            End If
            
            If ISSickCode(m_TAdataRS.Fields.item(15).Value) Then
                m_PTOObjectColl.item(Badge).SickInSpr = m_PTOObjectColl.item(Badge).SickInSpr + m_TAdataRS.Fields.item(19).Value
            End If

            
        End If

        AddToSummary

        m_TAdataRS.MoveNext
        i = i + 1
        
        
        
    Loop
    
    '
    ' run routines to format T&A spread
    '
    
    m_lbStatus.Caption = "Building the time spreadsheet..."
    m_pbStatus.Max = 5
    m_pbStatus.Value = 3
    m_lbStatus.Refresh
    
    
    SetPermissions -1

    
    m_lbStatus.Caption = "Sorting the time spreadsheet..."
    m_pbStatus.Value = 4
    m_lbStatus.Refresh
    
    SortSpr
    AddNames
    
        
    m_lbStatus.Caption = "Totalling the time spreadsheet..."
    m_pbStatus.Value = 5
    m_lbStatus.Refresh
    
    LockRows
    
    m_lbStatus.Caption = "Filling the summary spreadsheet..."
    m_pbStatus.Value = 5
    m_lbStatus.Refresh

    If m_ViewMode = 0 Then
        FillPayCodeSummarySpr
    Else
        FillSummarySpr
    End If
    
    SpaceByTransaction
    SpaceTimeByEmployee
    CalcTotals
    
    AddPageTotalLine
    
    m_lbStatus.Caption = "Idle"
    m_pbStatus.Value = 0
    m_lbStatus.Refresh
        
    sprTimeEdit.Visible = True
    
    Exit Sub
    
FILLSPRWITHTIMES_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|FillSprWithTimes"
    
End Sub

Public Sub FormatSpr()

    If m_TAdataRS.RecordCount = 0 Then
        Exit Sub
    End If

    PayCodeHolder = GetSprPaycodes()
    DeptHolder = GetSprDepts()
    AttCodesHolder = GetSprAttCodes()
    CostCenterHolder = GetSprCostCenters()
    jobCodesHolder = GetSprJobCodes()
    
    With sprTimeEdit
    
       .MaxRows = m_TAdataRS.RecordCount
       
        .Row = 1
        .Row2 = .MaxRows
    
        .BlockMode = True
       
        .Col = 3
        .Col2 = 3
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
        
        
        .Col = 4
        .Col2 = 4
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
       
        .Col = 5
        .Col2 = 5
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
        
        .Col = 6
        .Col2 = 6
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
        
        .Col = 7
        .Col2 = 7
        .CellType = CellTypeTime
        .TypeTime24Hour = SS_CELL_TIME_12_HOUR_CLOCK
        .TypeHAlign = TypeHAlignCenter
                    
        .Col = 8
        .Col2 = 8
        .CellType = CellTypeTime
        .TypeTime24Hour = SS_CELL_TIME_12_HOUR_CLOCK
        .TypeHAlign = TypeHAlignCenter
    
        .Col = 9
        .Col2 = 9
        .CellType = CellTypeTime
        .TypeTime24Hour = SS_CELL_TIME_12_HOUR_CLOCK
        .TypeHAlign = TypeHAlignCenter
    
        .Col = 10
        .Col2 = 10
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
               
        .Col = 11
        .Col2 = 11
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
            
        .Col = 12
        .Col2 = 12
        .CellType = CellTypeDate
        .TypeDateFormat = TypeDateFormatMMDDYY
        .TypeDateCentury = True
    
        .Col = 13
        .Col2 = 13
        .CellType = CellTypeTime
        .TypeTime24Hour = SS_CELL_TIME_12_HOUR_CLOCK
        .TypeHAlign = TypeHAlignCenter
    
        .Col = 14
        .Col2 = 14
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour12HourClock
        .TypeHAlign = TypeHAlignCenter
    
        .Col = 15
        .Col2 = 15
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour12HourClock
        .TypeHAlign = TypeHAlignCenter
       
        .Col = 16
        .Col2 = 16
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour24HourClock
    
        .Col = 17
        .Col2 = 17
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour24HourClock
    
        .Col = 18
        .Col2 = 18
        .CellType = CellTypeCheckBox
    
        .Col = 19
        .Col2 = 19
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour24HourClock
              
        .Col = 20
        .Col2 = 20
        .CellType = CellTypeCheckBox
       
        .Col = 21
        .Col2 = 21
        .CellType = CellTypeComboBox
        .TypeComboBoxList = PayCodeHolder
        
        .Col = 23
        .Col2 = 23
        .CellType = CellTypeComboBox
        .TypeComboBoxList = DeptHolder
        
        .Col = 24
        .Col2 = 24
        .CellType = CellTypeEdit
        
        
        .Col = 27
        .Col2 = 27
        .CellType = CellTypeComboBox
        .TypeComboBoxList = CostCenterHolder
        
        .Col = 22
        .Col2 = 22
        .CellType = CellTypeComboBox
        .TypeComboBoxList = AttCodesHolder
        
        .Col = 28
        .Col2 = 28
        .CellType = CellTypeComboBox
        .TypeComboBoxList = jobCodesHolder
    
        .BlockMode = False
    
    End With
    
End Sub

Public Sub SortSpr()

    'se tsort by rows
    sprTimeEdit.SortBy = 0
    ' Set sort definition for key 1
    sprTimeEdit.SortKey(1) = 29 'Compilation of Last name, First Name, Badge, Pay Date, Pay Type, Time In. tkr
    sprTimeEdit.SortKeyOrder(1) = SS_SORT_ORDER_ASCENDING
    
    sprTimeEdit.Row = 1
    sprTimeEdit.Col = 1
    sprTimeEdit.Row2 = sprTimeEdit.MaxRows
    sprTimeEdit.Col2 = sprTimeEdit.MaxCols

    sprTimeEdit.Action = SS_ACTION_SORT

End Sub

Public Sub SpaceTimeByEmployee()
Dim i As Integer
Dim currentBadge As String

    i = 1
    While i <= sprTimeEdit.MaxRows
    
        sprTimeEdit.Col = 2
        sprTimeEdit.Row = i
        
        If sprTimeEdit.Text <> "" Then
            currentBadge = sprTimeEdit.Text
        End If
            
        sprTimeEdit.Row = i + 1
        nextcard = sprTimeEdit.Text
        sprTimeEdit.Row = i
        
        If nextcard <> currentBadge And nextcard <> "" Then
        
            InsertTotalRow i + 1
            i = i + 1
            
        End If
        
        i = i + 1
        
    Wend
    
    InsertTotalRow i + 1

End Sub

Public Sub ApplyWarningRulesToSpr()
Dim prevCard As String
Dim prevSetting As String
Dim nextcard As String
Dim nextSetting As String
Dim thisCard As String
Dim thisSetting As String
Dim i As Long
    
    For i = 1 To sprTimeEdit.MaxRows
        
        sprTimeEdit.Col = 6
        sprTimeEdit.Row = i
        thisSetting = sprTimeEdit.Text
        sprTimeEdit.Col = 3
        thisCard = sprTimeEdit.Text
        
        If i <> sprTimeEdit.MaxRows Then
            sprTimeEdit.Col = 6
            sprTimeEdit.Row = i + 1
            nextSetting = sprTimeEdit.Text
            sprTimeEdit.Col = 3
            nextcard = sprTimeEdit.Text
        End If
        
        If i <> 1 Then
            sprTimeEdit.Col = 6
            sprTimeEdit.Row = i - 1
            prevSetting = sprTimeEdit.Text
            sprTimeEdit.Col = 3
            prevCard = sprTimeEdit.Text
        End If
        
        Select Case thisSetting
            
            Case "   In"
            
                If i = sprTimeEdit.MaxRows Then
                    MarkWarning i
                ElseIf nextSetting <> "   Out" Then
                    MarkWarning i
                Else
                    MarkCorrect i
                End If
            
            Case "   Out"
            
                If i = 1 Then
                    MarkWarning i
                ElseIf prevSetting <> "   In" Then
                    MarkWarning i
                Else
                    MarkCorrect i
                End If
            
        End Select
                    
    Next i

End Sub

Public Sub MarkWarning(Row As Long)

    sprTimeEdit.Col = 6
    sprTimeEdit.Row = Row
    sprTimeEdit.ForeColor = &HFF&

End Sub



Public Sub MarkCorrect(Row As Long)

    sprTimeEdit.Col = 6
    sprTimeEdit.Row = Row
    sprTimeEdit.ForeColor = &H400000

End Sub

Public Sub CleanSpaces()
Dim i As Integer

    sprTimeEdit.Col = 3
    
    '
    ' remove first row if blank
    '
    
    If sprTimeEdit.MaxRows >= 1 Then
        sprTimeEdit.Row = 1
        
        If sprTimeEdit.Text = "" Then
            sprTimeEdit.Action = SS_ACTION_DELETE_ROW
            sprTimeEdit.MaxRows = sprTimeEdit.MaxRows - 1
        End If
        
    End If

    i = 2
    
    While i <= sprTimeEdit.MaxRows
    
        sprTimeEdit.Col = 3
        sprTimeEdit.Row = i - 1
        prevCard = sprTimeEdit.Text
        sprTimeEdit.Row = i
        
        If prevCard = "" And sprTimeEdit.Text = "" Then
        
            sprTimeEdit.Action = SS_ACTION_DELETE_ROW
            sprTimeEdit.MaxRows = sprTimeEdit.MaxRows - 1
            i = i + 1
            
        End If
        
        i = i + 1
        
    Wend
    
End Sub

Public Sub CalcTotals()
Dim i As Integer
Dim TotTips As Single
Dim ClockTotMin As Single
Dim ClockTotHours As Long
Dim ManTotMin As Single
Dim ManTotHours As Long
Dim PayTotMin As Single
Dim PayTotHours As Long
Dim Totmin As Long
Dim TempHours As Long

    m_PageTotHours = 0
    m_PageTotMin = 0
            
    m_ATTPageTotHours = 0
    m_ATTPageTotMin = 0

    For i = 1 To sprTimeEdit.MaxRows
        sprTimeEdit.Row = i
        sprTimeEdit.Col = 2
        
        If "" <> sprTimeEdit.Text And sprTimeEdit.RowHeight(i) <> 1 Then
        
            If AttCodeIsIncluded() And PayCodeIsIncluded() Then
        
                sprTimeEdit.Col = 16
                If sprTimeEdit.Text <> "" Then
                    ClockTotHours = ClockTotHours + CLng(Left(sprTimeEdit.Text, 2))
                    ClockTotMin = ClockTotMin + CLng(Right(sprTimeEdit.Text, 2))
                End If
                
                sprTimeEdit.Col = 17
                If sprTimeEdit.Text <> "" Then
                    ManTotHours = ManTotHours + CLng(Left(sprTimeEdit.Text, 2))
                    ManTotMin = ManTotMin + CLng(Right(sprTimeEdit.Text, 2))
                End If
                
                sprTimeEdit.Col = 19
                If sprTimeEdit.Text <> "" Then
                    PayTotHours = PayTotHours + CLng(Left(sprTimeEdit.Text, 2))
                    PayTotMin = PayTotMin + CLng(Right(sprTimeEdit.Text, 2))
                End If
                
            End If
            
        ElseIf sprTimeEdit.RowHeight(i) <> 0.7 Then
        
            sprTimeEdit.Col = 16
            TempHours = ClockTotHours + Int(ClockTotMin / 60)
            sprTimeEdit.Text = CStr(TempHours) + ":" + String(2 - Len(CStr(ClockTotMin Mod 60)), "0") + CStr(ClockTotMin Mod 60)
            sprTimeEdit.TypeHAlign = SS_CELL_H_ALIGN_CENTER
            
            sprTimeEdit.Col = 17
            TempHours = ManTotHours + Int(ManTotMin / 60)
            sprTimeEdit.Text = CStr(TempHours) + ":" + String(2 - Len(CStr(ManTotMin Mod 60)), "0") + CStr(ManTotMin Mod 60)
            sprTimeEdit.TypeHAlign = SS_CELL_H_ALIGN_CENTER
            
            sprTimeEdit.Col = 19
            TempHours = PayTotHours + Int(PayTotMin / 60)
            sprTimeEdit.Text = CStr(TempHours) + ":" + String(2 - Len(CStr(PayTotMin Mod 60)), "0") + CStr(PayTotMin Mod 60)
            sprTimeEdit.TypeHAlign = SS_CELL_H_ALIGN_CENTER
            
            m_PageTotHours = m_PageTotHours + PayTotHours
            m_PageTotMin = m_PageTotMin + PayTotMin
            
            m_ATTPageTotHours = m_ATTPageTotHours + ManTotHours
            m_ATTPageTotMin = m_ATTPageTotMin + ManTotMin
            
            ClockTotMin = 0
            ClockTotHours = 0
            ManTotMin = 0
            ManTotHours = 0
            PayTotMin = 0
            PayTotHours = 0
 
        End If
        
    Next i

End Sub

Public Sub InsertTotalRow(i As Integer)

    With sprTimeEdit
    
            .MaxRows = sprTimeEdit.MaxRows + 1
            .BlockMode = True
            .Col = 1
            .Col2 = .MaxCols
            .Row = i
            .Row2 = i
            .Action = SS_ACTION_INSERT_ROW
            .CellBorderType = SS_BORDER_TYPE_TOP
            .CellBorderStyle = SS_BORDER_STYLE_SOLID
            .CellBorderColor = &H80000008
            .Action = SS_ACTION_SET_CELL_BORDER
            .TypeHAlign = SS_CELL_H_ALIGN_CENTER
            .Lock = True
            .Protect = True
            .CellType = SS_CELL_TYPE_EDIT
            .FontBold = True
            .BlockMode = False
            .RowHeight(i) = 15
            .Col = 1
            .Text = "Totals"
            
            
    End With
            
End Sub

Public Sub DeleteTimeEditRecord()

Dim dynaPtr As String
Dim result As Integer
Dim tempName As String
Dim Row As Integer
Dim process As Boolean

    If sprTimeEdit.SelBlockRow = sprTimeEdit.MaxRows Or sprTimeEdit.SelBlockRow = 0 Then
        Exit Sub
    End If
    

    '
    ' confirm delete
    '

    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub


    With sprTimeEdit
        
        For Row = .SelBlockRow2 To .SelBlockRow Step -1
        
            process = True
        
            .Row = Row
            
            sprTimeEdit.Col = 3
            If sprTimeEdit.Text = "" Then
                process = False
            End If
    
            '
            ' check for payroll officer lock
            '
                
            If .Lock And gApp.UserObject.TimePeriodLock Then
               MsgBox "Time entry has been locked", vbInformation
               process = False
            End If

    
            .Col = 1
            tempName = .Text
            
            sprTimeEdit.Col = 3
            
            If Not .Text = "" And .Row <> 0 And process Then
            
                .Col = 30
                dynaPtr = sprTimeEdit.Text
                FindRecord CLng(dynaPtr)
                AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!Pay_Hours, m_TAdataRS!PayCode, 1
                AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!AO_Hours, m_TAdataRS!PayCode, 2
                AdjustSummary m_TAdataRS!Badge, -m_TAdataRS!Clock_Hours, m_TAdataRS!PayCode, 3
                m_TAdataRS.Delete
                .Action = SS_ACTION_DELETE_ROW
                m_rowCount = m_rowCount - 1
                .MaxRows = sprTimeEdit.MaxRows - 1
                
                If .Row <> .MaxRows - 1 Then
                    .Col = 1
                    If Trim(.Text) <> "Totals" Then
                        .Text = Trim(tempName)
                    End If
                End If
                
                .Col = 30
                
                For i = 1 To sprTimeEdit.MaxRows
                    sprTimeEdit.Row = i
                    
                    If Not sprTimeEdit.Text = "" Then
                        If CInt(sprTimeEdit.Text) > dynaPtr Then
                            sprTimeEdit.Text = CStr(CInt(sprTimeEdit.Text) - 1)
                        End If
                    End If
                    
                Next i
    
            End If
                
        Next Row
            
    End With
    
    m_Mode = KEdit
    ACBEditTime.Bands(0).Tools(6).Enabled = True
    CalcTotals

End Sub


Public Property Let Archive(ByVal vNewValue As Variant)

    Set m_Archive = vNewValue
    
End Property

Private Sub UserControl_Show()

    On Error GoTo UserControl_Show
    
    EnableDisableButtons

    SplitSet = CInt(GetSetting("TLEnterprise", "Settings", "Splitter_" + gApp.AppUserID, "29"))
    ctlSplitterEx1.TilePercence = SplitSet
    ctlSplitterEx1.Refresh

    m_Asked = False
    
UserControl_Show:

End Sub

Private Sub UserControl_Terminate()
    Set m_Utility = Nothing
    Set m_Transport = Nothing
    
    
End Sub

Public Sub UnloadfrmLoad()

    Set m_Utility = Nothing
    Set m_Transport = Nothing
    
    If Not m_frmLoad Is Nothing Then
        Unload m_frmLoad
    End If

End Sub

Public Property Let Sender(ByVal vNewValue As Variant)

    m_Sender = vNewValue
    
End Property

Public Property Let Transport(ByVal vNewValue As Variant)
    Set m_Transport = vNewValue
End Property

Public Property Let Number(ByVal vNewValue As Variant)
    m_Number = vNewValue
End Property

Public Sub InsertRow()
Dim insetRowPtr As Long
Dim UseRowPtr As Long
Dim defaultValues(15) As String
Dim topTotorStart As Boolean
Dim bottomTotorStart As Boolean
Dim EmployeeName As String
Dim Badge As String
Dim PayDate As String
Dim errLoop As ADODB.Error

'
' general info varibles
'
Dim PayCode As String
Dim MaxShiftMins As Integer
Dim Punchmargin As Integer
Dim Max_Time_Off_Clock As Integer
Dim PunchFilter As Integer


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

    On Error GoTo InsertRow_ERROR

    '
    ' add new row to the spread
    '

    If sprTimeEdit.SelBlockRow = sprTimeEdit.MaxRows Or sprTimeEdit.SelBlockRow = 0 Then
        Exit Sub
    End If
    
    m_Insert = True
    
    sprTimeEdit.Col = 3
    sprTimeEdit.Row = sprTimeEdit.SelBlockRow
    If sprTimeEdit.Text = "" Then
        Exit Sub
    End If
    
    sprTimeEdit.ReDraw = False
    
    With sprTimeEdit
    
        .Col = 2
        .Row = .SelBlockRow
        insetRowPtr = .SelBlockRow
        Badge = .Text
        .Col = 3
        PayDate = GetPayDate(.Text)
            
    End With

    
    m_RuleSet.SetEmployeeRecSetTobadge Badge
    m_RuleSet.GetGeneralInfo PayCode, MaxShiftMins, Punchmargin, Max_Time_Off_Clock, Punch_Filter
    m_RuleSet.GetOverTimeInfo OverTime_PayCode, Weekly_Overtime, Weekly_Hour_Overtime_Cutoff, Daily_Overtime, Daily_Hour_Overtime_Cutoff, DoubleTime_Paycode, Weekly_Doubletime, Weekly_Hour_Doubletime_Cutoff, Daily_Doubletime, Daily_Hour_Doubletime_Cutoff, startDay, Cal_OT
    
    
    m_TAdataRS.MoveLast
    With m_TAdataRS
    
        .AddNew
        
        !Badge = Badge
        !Pay_Date = Format(PayDate, "yyyy/mm/dd")
        !PayCode = PayCode
        !Clock_Hours = 0
        !AO_Hours = 0
        !AO_Approval = 0
        !Pay_Hours = 0
        !Pay_Approval = 0
        !State = m_EmployeeRecSet!State
        !Payroll_Processed = 0
        !Dept_ID = m_EmployeeRecSet!Dept_ID
        !System_In = 0
        !System_Out = 0
        !Paycode_Sort_Order = 0
        !init_paycode = PayCode
        !Init_OT_Paycode = OverTime_PayCode
        !Init_DT_Paycode = DoubleTime_Paycode
        !SystemGen = 0
        !Act_In_Diff = 0
        !Act_Out_Diff = 0
        !Pay_In_Diff = 0
        !Pay_Out_Diff = 0
        !Working = 0
        !Transid = 0
        !Auto_Lunch_Deduct = 0
        !Cost_Center = m_EmployeeRecSet!CostCenter_ID
        !Att_Code = m_RuleSet.GetDefaultAttCode()
        !job_code = "dft"
        
        '*** Audit trail info***
        !UserID = Trim(gApp.UserID)
        !DateChange = Format(Date, "mm/dd/yyyy")
        !TimeChange = Format(Time, "hh:mm AMPM")
        !ActionType = "Insert from Time Card"
        
        .Update

        AdjustSummary m_TAdataRS!Badge, m_TAdataRS!Pay_Hours, m_TAdataRS!PayCode, 1
        AdjustSummary m_TAdataRS!Badge, m_TAdataRS!AO_Hours, m_TAdataRS!PayCode, 2
        AdjustSummary m_TAdataRS!Badge, m_TAdataRS!Clock_Hours, m_TAdataRS!PayCode, 3
                
         m_rowCount = m_rowCount + 1
         
    End With
    
            
'
' set values in the spread
'

    PayCodeHolder = GetSprPaycodes()
    DeptHolder = GetSprDepts()
    AttCodesHolder = GetSprAttCodes()
    CostCenterHolder = GetSprCostCenters()
    jobCodesHolder = GetSprJobCodes()
    
    sprTimeEdit.MaxRows = sprTimeEdit.MaxRows + 1
    sprTimeEdit.Row = insetRowPtr
    sprTimeEdit.Action = SS_ACTION_INSERT_ROW

    sprTimeEdit.Row = insetRowPtr
    sprTimeEdit.RowHeight(insetRowPtr) = 11

    
    Set m_Utility = New cUtility
            
        
        For nCol = 2 To 30
            
            sprTimeEdit.Col = nCol
     
            Select Case nCol
                                        
                Case 2
                
                    sprTimeEdit.Col = 2
                    sprTimeEdit.Text = m_TAdataRS.Fields.item(nCol - 1).Value
                    
                Case 3 'Pay Date  . tkr
                
                    sprTimeEdit.CellType = CellTypeDate
                    sprTimeEdit.TypeDateFormat = TypeDateFormatMMDDYY
                    sprTimeEdit.TypeDateCentury = True
                
                    sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(nCol - 1).Value, "mm/dd/yyyy")
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter
                
                Case 4, 10 'Scheduled Date In,Scheduled Date Out,  tkr
                
                    sprTimeEdit.CellType = CellTypeDate
                    sprTimeEdit.TypeDateFormat = TypeDateFormatMMDDYY
                    sprTimeEdit.TypeDateCentury = True
                    
                    If IsNull(m_TAdataRS.Fields.item(nCol + 1).Value) Or Trim(m_TAdataRS.Fields.item(nCol + 1).Value) = "" Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(nCol + 1).Value, "mm/dd/yyyy")
                    End If
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                    
                Case 5, 6, 11, 12 'Actual Date In, Pay Date In, Actual Date Out, Pay Date Out. tkr
                
                    sprTimeEdit.CellType = CellTypeDate
                    sprTimeEdit.TypeDateFormat = TypeDateFormatMMDDYY
                    sprTimeEdit.TypeDateCentury = True
                
                    If IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Or Trim(m_TAdataRS.Fields.item(nCol - 2).Value) = "" Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Format(m_TAdataRS.Fields.item(nCol - 2).Value, "mm/dd/yyyy")
                    End If
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter
                    
                    
                Case 7, 13 'Scheduled Time In, Scheduled Time Out. tkr
                    
                    sprTimeEdit.CellType = CellTypeTime
                    sprTimeEdit.TypeTime24Hour = SS_CELL_TIME_12_HOUR_CLOCK
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter


                    If IsNull(m_TAdataRS.Fields.item(nCol + 1).Value) Or m_TAdataRS.Fields.item(nCol + 1).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol + 1).Value)
                    End If
                    
                    sprTimeEdit.BlockMode = True
                    sprTimeEdit.Col2 = sprTimeEdit.Col
                    sprTimeEdit.Row2 = sprTimeEdit.Row
                    sprTimeEdit.ForeColor = &HC000&
                    sprTimeEdit.BlockMode = False

                    
                Case 8, 9  'Actual Time In, Pay Time In. tkr
                    
                    sprTimeEdit.CellType = CellTypeTime
                    sprTimeEdit.TypeTime24Hour = SS_CELL_TIME_12_HOUR_CLOCK
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                    If IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Or m_TAdataRS.Fields.item(nCol - 2).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
                    End If
                    
                    
                    If m_TAdataRS.Fields.item(26).Value = -1 Then
                        
                        sprTimeEdit.BlockMode = True
                        sprTimeEdit.Col2 = sprTimeEdit.Col
                        sprTimeEdit.Row2 = sprTimeEdit.Row
                        sprTimeEdit.ForeColor = &HFF0000
                        sprTimeEdit.BlockMode = False
                       
                        
                    End If
                    
                Case 14, 15  ' Actual Time Out, Pay Time Out. tkr
                    
                    sprTimeEdit.CellType = CellTypeTime
                    sprTimeEdit.TypeTime24Hour = TypeTime24Hour12HourClock
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                    If IsNull(m_TAdataRS.Fields.item(nCol - 2).Value) Or m_TAdataRS.Fields.item(nCol - 2).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS.Fields.item(nCol - 2).Value)
                    End If
                    
                    
                    If m_TAdataRS.Fields.item(27).Value = -1 Then
                        
                        sprTimeEdit.BlockMode = True
                        sprTimeEdit.Col2 = sprTimeEdit.Col
                        sprTimeEdit.Row2 = sprTimeEdit.Row
                        sprTimeEdit.ForeColor = &HFF0000
                        sprTimeEdit.BlockMode = False
                         
                    End If
                    
                Case 21 'Pay Code. tkr
                    
                    sprTimeEdit.CellType = CellTypeComboBox
                    sprTimeEdit.TypeComboBoxList = PayCodeHolder
                    SetPaycode Trim(m_TAdataRS.Fields.item(nCol - 6).Value)
                    
                Case 24, 25 'Memo, State. tkr
                
                    If IsNull(m_TAdataRS.Fields.item(nCol - 3).Value) Or m_TAdataRS.Fields.item(nCol - 2).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_TAdataRS.Fields.item(nCol - 3).Value
                    End If
                    
                Case 23 'Department. tkr
                    
                    sprTimeEdit.CellType = CellTypeComboBox
                    sprTimeEdit.TypeComboBoxList = DeptHolder
                    SetDept Trim(m_TAdataRS.Fields.item(24).Value)
                    
                Case 18, 20 'AO Approval, Payroll Approval. tkr

                    sprTimeEdit.CellType = CellTypeCheckBox
                    
                    If IsNull(m_TAdataRS.Fields.item(nCol).Value) Or m_TAdataRS.Fields.item(nCol).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Trim(m_TAdataRS.Fields.item(nCol).Value)
                    End If
                                            
                Case 16, 17, 19 'Clock Hours, Attendance Officer Hours, Payroll Hours. tkr
                    
                    sprTimeEdit.CellType = CellTypeTime
                    sprTimeEdit.TypeTime24Hour = TypeTime24Hour24HourClock

                    If IsNull(m_TAdataRS.Fields.item(nCol).Value) Or m_TAdataRS.Fields.item(nCol).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = m_Utility.ConvertMinutestoTime(m_TAdataRS.Fields.item(nCol).Value)
                    End If
                    sprTimeEdit.TypeHAlign = TypeHAlignCenter

                    
                Case 26 'Pay Type
                
                    If IsNull(m_TAdataRS.Fields.item(nCol + 2).Value) Or m_TAdataRS.Fields.item(nCol + 2).Value = "     " Then
                        sprTimeEdit.Text = ""
                    Else
                        sprTimeEdit.Text = Trim(m_TAdataRS.Fields.item(nCol + 1).Value)
                    End If
                    
                Case 27 'Cost Center. RSO
                    
                    sprTimeEdit.CellType = CellTypeComboBox
                    sprTimeEdit.TypeComboBoxList = CostCenterHolder
                    SetCostCenter Trim(m_TAdataRS.Fields.item(43).Value)
                    
                Case 22 'Att. Code. RSO
                    
                    sprTimeEdit.CellType = CellTypeComboBox
                    sprTimeEdit.TypeComboBoxList = AttCodesHolder
                    SetAttCode Trim(m_TAdataRS.Fields.item(44).Value)
                    
                  
                Case 28 'Job Code Column. tkr
                
                    sprTimeEdit.CellType = CellTypeComboBox
                    sprTimeEdit.TypeComboBoxList = jobCodesHolder

                    SetJobColumn m_TAdataRS!job_code
                    
                Case 29 'Sort Column. tkr
                
                    SetSortColumn m_TAdataRS
                    
                Case 30 'Record pointer. RSO
                
                    sprTimeEdit.Text = m_rowCount
                    
                End Select
                
        Next nCol
        
    sprTimeEdit.ReDraw = True

    m_Mode = KEdit
    ACBEditTime.Tools(6).Enabled = True
    SetPermissions sprTimeEdit.Row
    
    sprTimeEdit.Col = 3

    Exit Sub
    
InsertRow_ERROR:
    
    sprTimeEdit.ReDraw = True
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|InsertRow"
                        
End Sub


Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue
    m_RuleSet.ConfigRecSet = m_ConfigRecSet

End Property

Public Property Let ShowBOBand(ByVal vNewValue As Variant)

    m_ShowBOBand = vNewValue
    ACBEditTime.Bands(1).Visible = m_ShowBOBand
    
End Property

Public Sub AddNames()
Dim i As Long
Dim rowPtr As Long
Dim prevBadge As String
Dim currentBadge  As String
Dim Badge  As String
Dim EmployeeName As String
    
    For i = 1 To sprTimeEdit.MaxRows
    
        sprTimeEdit.Col = 2
        
        If i > 1 Then
            sprTimeEdit.Row = i - 1
            prevBadge = sprTimeEdit.Text
        End If
                
        sprTimeEdit.Row = i
        currentBadge = sprTimeEdit.Text
        Badge = sprTimeEdit.Text
        
        sprTimeEdit.Col = 3
        If prevBadge = currentBadge Then
            sprTimeEdit.Col = 1
            sprTimeEdit.Text = ""
        Else
            sprTimeEdit.Col = 2
            Badge = sprTimeEdit.Text
            EmployeeName = GetEmployeeName(Badge)
            sprTimeEdit.Col = 1
            sprTimeEdit.Text = EmployeeName
        End If
        
    Next i
    
End Sub

Public Function GetEmployeeName(Badge As String) As String

    result = SetEmployeeToBadge(m_EmployeeRecSet, Badge)
    GetEmployeeName = Trim(m_EmployeeRecSet!Lastname) + "," + Trim(m_EmployeeRecSet!FirstName)
          
End Function

Public Sub CreateTimeDynaset(SQL As String)
On Error GoTo CREATETIMEDYNASET_ERROR
    '
    ' create dynaset from outgoing packet table
    ' replace with SQL statement
    
    If Not m_TAdataRS Is Nothing Then
        m_TAdataRS.Close
    End If
    
    gApp.Database.ADOConnection.CommandTimeout = 180
    Set m_TAdataRS = New ADODB.Recordset
    m_TAdataRS.CursorLocation = adUseClient
    Debug.Print SQL
    m_TAdataRS.Open SQL, gApp.Database.ADOConnection, adOpenKeyset, adLockBatchOptimistic

    Exit Sub
    
CREATETIMEDYNASET_ERROR:
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|CreateTimeDynaset"

End Sub

Public Sub ApproveTimes(setting As Boolean)
Dim i As Integer
Dim colptr As Integer
Dim dynaPtr As String


    '
    ' check for officer setting
    '
    If gApp.UserObject.AttOfficer Then
        colptr = 18
    ElseIf gApp.UserObject.PayOfficer Then
        colptr = 20
    Else
        Exit Sub
    End If
    
    With sprTimeEdit

        
        For i = .SelBlockRow To .SelBlockRow2
                       
                .Col = 2
                .Row = i
            
            If .Text <> "" Then
            
                .Col = colptr
                .Text = setting
                sprTimeEdit.Col = 30
                dynaPtr = sprTimeEdit.Text
                FindRecord CLng(dynaPtr)
                m_TAdataRS.Fields.item(colptr).Value = setting
                m_TAdataRS.Update

            End If
                
        Next i
        
        m_Mode = KEdit
        ACBEditTime.Tools(6).Enabled = True

    End With

End Sub

Public Sub OpenTAWithWizard()
Dim SQLStr As String
Dim userType As Integer

    CheckIfDirty
    userSetCode = False

    DoEvents
    Screen.MousePointer = 13
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    Screen.MousePointer = 0
 
    If Not m_LoadFrmLoaded Then
        Set m_frmLoad = New frmLoad
        m_frmLoad.PayCodeRecSet = m_PayCodesRecSet
        m_frmLoad.PayPeriodRecSet = m_PayPeriodRecSet
        m_frmLoad.DeptRecSet = m_DeptRecSet
        m_frmLoad.WizardType = 1
        m_frmLoad.lbStatus = m_lbStatus
        m_frmLoad.pbStatus = m_pbStatus
        m_frmLoad.StartProc
        m_LoadFrmLoaded = True
    Else
        m_frmLoad.ShowFirst
    End If
    
    m_frmLoad.Show 1
    
    If Not m_frmLoad.UserSet Then
        Exit Sub
    End If

    m_frmLoad.UserSet = False
    m_frmLoad.Refresh
    DoEvents
    
    m_DateWhereClause = m_frmLoad.DateWhereClause
    m_BadgeWhereClause = m_frmLoad.BadgeWhereClause
    m_FilterWhereclause = m_frmLoad.filterWhereclause
    m_ShowWholeCard = m_frmLoad.ShowWholeCard
    Set m_BadgeColl = m_frmLoad.BadgeColl
    m_StartDate = m_frmLoad.StartDate
    m_EndDate = m_frmLoad.EndDate
    
    
    If gApp.UserObject.TimePeriodLockAccess Then
    
        If Not m_LockOutDate = "" Then
        
            iDays = DateDiff("d", "" & m_LockOutDate & "", "" & m_StartDate & "")
    
            If iDays <= 0 Then
                Screen.MousePointer = 0
                MsgBox "This date range is currently locked by the system.", vbInformation
                m_lbStatus.Caption = "Idle"
                m_pbStatus.Value = 0
                Exit Sub
            End If
            
        End If
        
    End If

    
    If m_BadgeColl.Count = 0 Then
        Screen.MousePointer = 0
        MsgBox "No time data was found for the selected parameters.", vbInformation
        m_lbStatus.Caption = "Idle"
        m_pbStatus.Value = 0
        Exit Sub
    End If
    
    If m_ShowWholeCard <> 0 Or m_FilterWhereclause = "" Then
        m_SQLStr = "Select * from " & gApp.Database.Identifier & "Day_Hour_Employee T " + m_DateWhereClause + " And " + m_BadgeWhereClause + " order by badge"
    Else
        m_SQLStr = "Select * from " & gApp.Database.Identifier & "Day_Hour_Employee T " + m_DateWhereClause + " And " + m_BadgeWhereClause + " And " + m_FilterWhereclause + " order by badge"
    End If

    If m_ViewMode = 1 Then
        SQLStr = m_SQLStr
    Else
        m_LastRow = 1
        SQLStr = CreateSingleTimeDynasetSQL(1)
        FillSingleSummarySpr
    End If

    m_pbStatus.Max = 5
    m_lbStatus.Caption = "Querying the database..."
    m_pbStatus.Value = 1
    
    m_lbStatus.Refresh

    CreateTimeDynaset SQLStr
    
    '
    ' build pto object for checking pto
    '
    If m_ViewMode = 1 Then
        CreatePTOObjects m_BadgeColl, 0
    Else
        CreatePTOObjects m_BadgeColl, 1
        FillEmployeeSummarySpr 1
    End If

    BuildTimeEditScreen False
    
    m_UserSetParameters = True
       
End Sub

Public Function GetAttOficer(Badge As String) As String
Dim i As Integer
Dim AttOfficeID As String

    GetAttOficer = "* Unassigned *"
    
    m_EmployeeRecSet.MoveFirst
    
    Do While Not m_EmployeeRecSet.EOF
    
        If Trim(m_EmployeeRecSet!Badge) = Trim(Badge) Then
        
                      
            '
            ' get att. officer id from user rec set
            '
            m_UserRecSet.MoveFirst
            
            Do While Not m_UserRecSet.EOF
    
                If Trim(m_UserRecSet!ID) = Trim(AttOfficeID) Then
                    GetAttOficer = Trim(m_UserRecSet!Lastname) + "," + Trim(m_UserRecSet!FirstName)
                    Exit Function
                End If

                m_UserRecSet.MoveNext
        
            Loop
                            
        End If
        
        m_EmployeeRecSet.MoveNext
        
    Loop

End Function

Public Sub SetPermissions(Row As Integer)

On Error GoTo SetPermissions_ERROR

    With sprTimeEdit
        .ReDraw = False
    
        If Row = -1 Then
            .Row = 1
            .Row2 = .MaxRows
        Else
            .Row = Row
            .Row2 = Row
        End If

    '
    ' lock first three columns of the spr
    '
        .BlockMode = True
        .Col = 1
        .Col2 = 2
        .Lock = True
        .Protect = True
        .BackColor = &HE0E0E0
        .BlockMode = False
        
        '
        ' Lock the columns in the spread that they specified in Settings. tkr
        '
        
        For i = 2 To 27
        
            If i = 19 Then
                FldPtr = i - 1
            ElseIf i > 25 Then
                FldPtr = i - 3
            ElseIf i > 19 Then
                FldPtr = i - 2
            Else
                FldPtr = i
            End If
            
            colptr = ((FldPtr - 2) * 3) + 2
            ColWrite = CBool(m_TAPermissionsRecset.Fields(colptr + 1))
    
            sprTimeEdit.Col = i
        
            Select Case i
            
                Case 18, 20
                
                Case 17, 19
                
                    If ColWrite Then
                    
                        .BlockMode = True
                        .Col = i
                        .Col2 = i + 1
                        .Lock = False
                        .BackColor = &HFFFFFF
                        .Protect = True
                        .BlockMode = True
    
                    Else
                    
                        .BlockMode = True
                        .Col = i
                        .Col2 = i + 1
                        .Lock = True
                        .BackColor = &HE0E0E0
                        .Protect = True
                        .BlockMode = True
                        
                    End If
                
                Case Else
                
                    If ColWrite Then
                    
                        .BlockMode = True
                        .Col = i
                        .Col2 = i
                        .Lock = False
                        .BackColor = &HFFFFFF
                        .Protect = True
                        .BlockMode = True
    
                    Else
                    
                        .BlockMode = True
                        .Col = i
                        .Col2 = i
                        .Lock = True
                        .BackColor = &HE0E0E0
                        .Protect = True
                        .BlockMode = True
                        
                    End If
    
            End Select
                    
        Next i
        
        .BlockMode = False
        .ReDraw = True
     
    End With
    

Exit Sub
SetPermissions_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucTimeData|SetPermissions"

End Sub

Public Function GetSprPaycodes() As String
Dim i As Integer
Dim holder As String
    '
    ' fill employee class combo
    '
    If m_PayCodesRecSet.EOF And m_PayCodesRecSet.BOF Then
        Exit Function
    End If
    
    m_PayCodesRecSet.MoveFirst
    
    Do While Not m_PayCodesRecSet.EOF
        holder = holder + Trim(m_PayCodesRecSet!Description) + Chr(9)
        m_PayCodesRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetSprPaycodes = holder
    
End Function

Public Function CheckCodePermission(item As Integer) As Boolean

    m_PayCodesRecSet.MoveFirst
    m_PayCodesRecSet.Move item - 1
    
    CheckCodePermission = m_PayCodesRecSet!AllowAttOff

End Function

Public Sub FindRecord(dynaPtr As Long)

    m_TAdataRS.MoveFirst
    m_TAdataRS.Move dynaPtr - 1
    
    Exit Sub

End Sub

Public Function SaveChanges() As Boolean
Dim ADOErr As ADODB.Error

On Error GoTo SaveChanges_ERROR
    
    SaveChanges = False
    CalculatePTOTotals
    
    If Not ShowPTOExceptions Then
        Exit Function
    End If
    
    m_TAdataRS.UpdateBatch
    ACBEditTime.Tools(6).Enabled = False
    m_Mode = KOff
    SaveChanges = True
    
    m_Audits.WriteAuditItems
    m_Audits.SetAuditsCollection
    
    
    If Not m_ChangeCompany Then
    
        If m_Insert Then
            m_TAdataRS.Requery

        
            '
            ' refresh summary
            '
            If m_ViewMode = 0 Then
            
                CreatePTOObjects m_BadgeColl, m_LastRow
                FillEmployeeSummarySpr m_LastRow
                
            Else
            
                CreatePTOObjects m_BadgeColl, 0
       
            End If
            
            
            BuildTimeEditScreen False

            
            If sprTimeEdit.MaxRows <> 0 Then
                sprTimeEdit.Row = intRow
                sprTimeEdit.Col = intcol
                sprTimeEdit.position = PositionCenterRight
                sprTimeEdit.Action = ActionActiveCell
                sprTimeEdit.Action = 1
            End If
    

        End If
        
    End If
    
    m_Insert = False


Exit Function
    
SaveChanges_ERROR:
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|SaveChanges"
    
End Function

Public Sub SetPaycode(PayCode As String)
    '
    ' set regular hours combo
    '
    
    sprTimeEdit.TypeComboBoxCurSel = 0
    
    If Not (m_PayCodesRecSet.EOF And m_PayCodesRecSet.BOF) Then
    
       m_PayCodesRecSet.MoveFirst
       i = 1
       
        Do While Not m_PayCodesRecSet.EOF
    
            If Trim(m_PayCodesRecSet!PayCode) = Trim(PayCode) Then
                sprTimeEdit.TypeComboBoxCurSel = i - 1
                Exit Do
            End If
        
           m_PayCodesRecSet.MoveNext
           i = i + 1
    
       Loop
        
   End If
   
End Sub

Public Function CheckAvailPTO(Badge As String, Hours As Single, Attoff As Boolean) As Boolean
    
End Function

Public Sub CreatePTOObjects(BadgesColl As Collection, item As Integer)
Dim tempPTOObject As cPTO
Dim PTOHours As Integer
Dim UPTOHours As Integer
Dim SickHours As Integer
Dim PaidEmergencyHours As Integer
Dim UnPaidEmergencyHours As Integer
Dim YTDPTOHours As Integer
Dim YTDUPTOHours As Integer
Dim tempStr As String

 On Error GoTo CREATETIMEDYNASET_ERROR
 
 
    '
    ' build where clause for paycodes and collection of pay codes used toward PTO
    '
    
    Set m_PTOObjectColl = Nothing
    Set m_PTOObjectColl = New Collection

    '
    ' get avialable balances for each  badge
    '
    If item = 0 Then
        badgeStart = 1
        badgeEnd = BadgesColl.Count
    Else
        badgeStart = item
        badgeEnd = item
        m_Badge = item
    End If
        
    For i = badgeStart To badgeEnd
    
    Debug.Print BadgesColl.item(i)
    
        Set tempPTOObject = New cPTO
        tempPTOObject.Badge = BadgesColl.item(i)

        GetOpenHours CStr(BadgesColl.item(i)), PTOHours, UPTOHours, SickHours
        
        If PTOHours < 0 Then
            UPTOHours = UPTOHours + PTOHours
            PTOHours = 0
        End If
        
        
        tempPTOObject.AvailPTO = PTOHours
        tempPTOObject.AvailUPTO = UPTOHours
        tempPTOObject.AvailPaidEmergency = PaidEmergencyHours
        tempPTOObject.AvailUnPaidEmergency = UnPaidEmergencyHours
    
        
        tempStr = CStr(BadgesColl.item(i))
        m_PTOObjectColl.Add tempPTOObject, Trim(tempStr)

    Next i
  
    
  
Exit Sub
    
CREATETIMEDYNASET_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|CreatePTOObjects"
    
End Sub


Public Function GetNonProcessedPTO(Badge As String, recSet As ADODB.Recordset, rowcount As Long)
Dim result As Boolean
Dim Location As Long

    '
    ' get proper record
    '
    result = m_Utility.UTRecSetBinarySearch(recSet, Badge, rowcount, 0, Location)
   
    If result Then
        GetNonProcessedPTO = recSet.Fields(1).Value
    Else
        GetNonProcessedPTO = 0
    End If
    
End Function


Public Function ISPTOCode(Code As String) As Boolean

    On Error GoTo ISPTOCode_ERROR
    
    m_PTOCodes.item (Code)
    ISPTOCode = True
    Exit Function
    
ISPTOCode_ERROR:
    
    ISPTOCode = False

End Function

Public Function ISSickCode(Code As String) As Boolean

    On Error GoTo ISSickCode_ERROR
    
    m_SickCodes.item (Code)
    ISSickCode = True
    Exit Function
    
ISSickCode_ERROR:
    
    ISSickCode = False

End Function


Public Function ISUPTOCode(Code As String) As Boolean

    On Error GoTo ISPTOCode_ERROR
    
    m_UPTOCodes.item (Code)
    ISUPTOCode = True
    Exit Function
    
ISPTOCode_ERROR:
    
    ISUPTOCode = False

End Function

Public Sub CalculatePTOTotals()
Dim Badge As String

    
    m_TAdataRS.MoveFirst
    
    For i = 1 To m_PTOObjectColl.Count
        m_PTOObjectColl.item(i).PostPTOInSpr = 0
        m_PTOObjectColl.item(i).PostUPTOInSpr = 0
        m_PTOObjectColl.item(i).PostSickInSpr = 0
    Next i
    

    Do While Not m_TAdataRS.EOF
    
        Badge = Trim(m_TAdataRS.Fields.item(1).Value)
    
        If ISPTOCode(m_TAdataRS.Fields.item(15).Value) Then
            m_PTOObjectColl.item(Badge).PostPTOInSpr = m_PTOObjectColl.item(Badge).PostPTOInSpr + m_TAdataRS.Fields.item(19).Value
        End If
        
        If ISUPTOCode(m_TAdataRS.Fields.item(15).Value) Then
            m_PTOObjectColl.item(Badge).PostUPTOInSpr = m_PTOObjectColl.item(Badge).PostUPTOInSpr + m_TAdataRS.Fields.item(19).Value
        End If
        
        If ISSickCode(m_TAdataRS.Fields.item(15).Value) Then
            m_PTOObjectColl.item(Badge).PostSickInSpr = m_PTOObjectColl.item(Badge).PostSickInSpr + m_TAdataRS.Fields.item(19).Value
        End If

                
        m_TAdataRS.MoveNext
        
    Loop
    

    
End Sub

Public Function ShowPTOExceptions() As Boolean
Dim tempPTOItem As cPTO
Dim Warningtext As String

    ShowPTOExceptions = True
    
    
    For i = 1 To m_PTOObjectColl.Count
    
        Set tempPTOItem = m_PTOObjectColl.item(i)
        
        If (tempPTOItem.AvailPTO + tempPTOItem.AvailUPTO) < (tempPTOItem.PostPTOInSpr - tempPTOItem.PTOInSpr) And (tempPTOItem.PostPTOInSpr - tempPTOItem.PTOInSpr) > 0 Then
            Warningtext = Warningtext + GetEmployeeName(tempPTOItem.Badge) + "  PTO hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime((tempPTOItem.PostPTOInSpr - tempPTOItem.PTOInSpr) - (tempPTOItem.AvailPTO + tempPTOItem.AvailUPTO))) + Chr(13) + Chr(10)
        End If
        
        If tempPTOItem.AvailPTO < (tempPTOItem.PostPTOInSpr - tempPTOItem.PTOInSpr) Then
          tempPTOItem.AvailUPTO = tempPTOItem.AvailUPTO + (tempPTOItem.AvailPTO - (tempPTOItem.PostPTOInSpr - tempPTOItem.PTOInSpr))
        End If
        
        If tempPTOItem.AvailUPTO < (tempPTOItem.PostUPTOInSpr - tempPTOItem.UPTOInSpr) And (tempPTOItem.PostUPTOInSpr - tempPTOItem.UPTOInSpr) > 0 Then
            Warningtext = Warningtext + GetEmployeeName(tempPTOItem.Badge) + "  UPTO hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime((tempPTOItem.PostUPTOInSpr - tempPTOItem.UPTOInSpr) - tempPTOItem.AvailUPTO)) + Chr(13) + Chr(10)
        End If
                
        If tempPTOItem.AvailSick < (tempPTOItem.PostSickInSpr - tempPTOItem.SickInSpr) And (tempPTOItem.PostSickInSpr - tempPTOItem.SickInSpr) > 0 Then
            Warningtext = Warningtext + GetEmployeeName(tempPTOItem.Badge) + "  Sick hours have been exceeded by: " + CStr(m_Utility.ConvertMinutestoTime((tempPTOItem.PostSickInSpr - tempPTOItem.SickInSpr) - tempPTOItem.AvailSick)) + Chr(13) + Chr(10)
        End If
                
        
    Next i
    
    
    If gApp.UserObject.AttOfficer Then
    
        If Len(Warningtext) > 0 Then
            Warningtext = Warningtext + Chr(13) + Chr(10) + Chr(13) + Chr(10) + "*** TimeVision Enterprise will not save the changes until these exceptions are corrected ***"
            MsgBox Warningtext, 48, "Time and Attendance Exceptions"
            ShowPTOExceptions = False
        End If
        
    Else
    
        If Len(Warningtext) > 0 Then
            Warningtext = Warningtext + Chr(13) + Chr(10) + Chr(13) + Chr(10) + "*** Select OK to override exceptions and save the changes***"
            result = MsgBox(Warningtext, 49, "Time and Attendance Exceptions")
            
            If result = 1 Then
                ShowPTOExceptions = True
            Else
                ShowPTOExceptions = False
            End If

        End If
        
    End If
    
       
End Function

Public Function CheckIncrementExceptions(PayCode As String, Hours As Single) As Boolean
Dim increment As Single
Dim Warningtext As String

    CheckIncrementExceptions = True
            
    increment = GetCodeIncrement(PayCode)
        
    If increment <> 0 Then
        
        If (Hours Mod increment) <> 0 Then
            Warningtext = "Paycode:" + Trim(m_PayCodesRecSet!Description) + "    Hour values must a increment of: " + CStr(increment) + Chr(13) + Chr(10)
        End If
        
    End If
                
    If gApp.UserObject.AttOfficer Then
    
        If Len(Warningtext) > 0 Then
            Warningtext = Warningtext + Chr(13) + Chr(10) + Chr(13) + Chr(10) + "*** TimeVision Enterprise will not save the changes until these exceptions are corrected ***"
            MsgBox Warningtext, 48, "Time and Attendance Exceptions"
            CheckIncrementExceptions = False
        End If
        
    Else
    
        If Len(Warningtext) > 0 Then
            Warningtext = Warningtext + Chr(13) + Chr(10) + Chr(13) + Chr(10) + "*** Select OK to override exceptions and save the changes***"
            result = MsgBox(Warningtext, 49, "Time and Attendance Exceptions")
            
            If result = 1 Then
                CheckIncrementExceptions = True
            Else
                CheckIncrementExceptions = False
            End If

        End If
        
    End If
    
End Function

Public Function GetCodeIncrement(Code As String) As Long
   '
    ' set regular hours combo
    '
    
    GetCodeIncrement = 0
    If Not (m_PayCodesRecSet.EOF And m_PayCodesRecSet.BOF) Then
    
       m_PayCodesRecSet.MoveFirst
       i = 1
       
        Do While Not m_PayCodesRecSet.EOF
    
            If Trim(m_PayCodesRecSet!PayCode) = Trim(Code) Then
                GetCodeIncrement = m_PayCodesRecSet!paycode_increment
                Exit Do
            End If
        
           m_PayCodesRecSet.MoveNext
           i = i + 1
    
       Loop
        
   End If
   
End Function

Public Function GetSprDepts() As String
Dim i As Integer
Dim holder As String
    '
    ' fill employee class combo
    '
    If m_DeptRecSet.EOF And m_DeptRecSet.BOF Then
        Exit Function
    End If
    
    m_DeptRecSet.MoveFirst
    
    Do While Not m_DeptRecSet.EOF
        If m_DeptRecSet!Inactive Then
            holder = holder & "***INACTIVE***" & Trim(m_DeptRecSet!Description) + Chr(9)
        Else
            holder = holder & Trim(m_DeptRecSet!Description) & Chr(9)
        End If
        m_DeptRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetSprDepts = holder

End Function

Public Function GetSprAttCodes() As String
Dim i As Integer
Dim holder As String
    '
    ' fill employee class combo
    '
    If m_AttCodeRecSet.EOF And m_AttCodeRecSet.BOF Then
        Exit Function
    End If
    
    m_AttCodeRecSet.MoveFirst
    
    Do While Not m_AttCodeRecSet.EOF
        holder = holder + Trim(m_AttCodeRecSet!Description) + Chr(9)
        m_AttCodeRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetSprAttCodes = holder

End Function

Public Function GetSprCostCenters() As String
Dim i As Integer
Dim holder As String
    '
    ' fill employee class combo
    '
    If m_CostCenterRecSet.EOF And m_CostCenterRecSet.BOF Then
        Exit Function
    End If
    
    m_CostCenterRecSet.MoveFirst
    
    Do While Not m_CostCenterRecSet.EOF
        holder = holder + Trim(m_CostCenterRecSet!Description) + Chr(9)
        m_CostCenterRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetSprCostCenters = holder

End Function

Public Function GetSprJobCodes() As String
Dim i As Integer
Dim holder As String
    '
    ' fill employee class combo
    '
    If m_JobCodeRecSet.EOF And m_JobCodeRecSet.BOF Then
        Exit Function
    End If
    
    m_JobCodeRecSet.MoveFirst
    
    Do While Not m_JobCodeRecSet.EOF
        holder = holder + Trim(m_JobCodeRecSet!Description) + Chr(9)
        m_JobCodeRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetSprJobCodes = holder

End Function


Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue

End Property

Public Sub SetDept(Dept_ID As String)
    '
    ' set regular hours combo
    '
    
    sprTimeEdit.TypeComboBoxCurSel = 0
    
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
    
       m_DeptRecSet.MoveFirst
       i = 1
       
        Do While Not m_DeptRecSet.EOF
    
            If Trim(m_DeptRecSet!Dept_ID) = Trim(Dept_ID) Then
                sprTimeEdit.TypeComboBoxCurSel = i - 1
                Exit Do
            End If
            
            m_DeptRecSet.MoveNext
            i = i + 1
    
       Loop
        
   End If
   
End Sub


Public Sub SetCostCenter(CostCenter_ID As String)
    '
    ' set regular hours combo
    '
    
    
    sprTimeEdit.TypeComboBoxCurSel = 0
    
    If Not (m_CostCenterRecSet.EOF And m_CostCenterRecSet.BOF) Then
    
       m_CostCenterRecSet.MoveFirst
       i = 1
       
        Do While Not m_CostCenterRecSet.EOF
    
            If Trim(m_CostCenterRecSet!ID) = Trim(CostCenter_ID) Then
                sprTimeEdit.TypeComboBoxCurSel = i - 1
                Exit Do
            End If
            
            m_CostCenterRecSet.MoveNext
            i = i + 1
    
       Loop
        
   End If
   
End Sub

Public Sub SetAttCode(AttCode_ID As Integer)
    '
    ' set regular hours combo
    '
    
    sprTimeEdit.TypeComboBoxCurSel = 0
    
    If Not (m_AttCodeRecSet.EOF And m_AttCodeRecSet.BOF) Then
    
       m_AttCodeRecSet.MoveFirst
       i = 1
       
        Do While Not m_AttCodeRecSet.EOF
    
            If Trim(m_AttCodeRecSet!ID) = Trim(AttCode_ID) Then
                sprTimeEdit.TypeComboBoxCurSel = i - 1
                Exit Do
            End If
            
            m_AttCodeRecSet.MoveNext
            i = i + 1
    
       Loop
        
   End If
   
End Sub

'***********************************
'
' Set the sort column by concatenating
' Last name, first name, Badge, Pay Date,
' Pay Type and Time In. tkr
'
'***********************************

Public Sub SetSortColumn(TAdataRS As ADODB.Recordset)
Dim i As Integer
Dim strTemp As String
Dim strBadge As String
Dim strSortColumn As String
Dim result As Boolean

On Error GoTo LocalErr:
    
    With sprTimeEdit

        result = SetEmployeeToBadge(m_EmployeeRecSet, TAdataRS!Badge)

        strTemp = ""
        
        
        'Last name
        
        strTemp = ""
        strTemp = m_EmployeeRecSet!Lastname
        strSortColumn = strTemp & Space(25 - Len(strTemp))
        

        'First Name

        strTemp = m_EmployeeRecSet!FirstName
        strTemp = strTemp & Space(25 - Len(strTemp))

        
        strSortColumn = strSortColumn & strTemp

        'Badge
        
        strSortColumn = strSortColumn & TAdataRS!Badge

        'Pay Date
        
        .Col = 4
        strTemp = TAdataRS!Pay_Date
        
        strSortColumn = strSortColumn & strTemp
        
        '
        ' Set time
        '
        If Not IsNull(TAdataRS!Pay_Time_In) Then
            strSortColumn = strSortColumn & TAdataRS!Pay_Date_In & m_Utility.ConvertMinutestoTime(TAdataRS!Pay_Time_In)
        ElseIf Not IsNull(TAdataRS!Pay_Time_Out) Then
            strSortColumn = strSortColumn & TAdataRS!Pay_Date_Out & m_Utility.ConvertMinutestoTime(TAdataRS!Pay_Time_Out)
        Else
            strSortColumn = strSortColumn & "99/99/999999:99"
        End If

        
        ' Pay Type - Sortorderspread column. tkr
        
        strTemp = TAdataRS!Paycode_Sort_Order
        
        strSortColumn = strSortColumn & strTemp
        .Col = 29
        .TypeMaxEditLen = 90
        .Text = strSortColumn
        
                
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucTimeData|SetSortColumn"

End Sub

Public Function GetEmployeeLastName(Badge As String) As String
Dim i As Integer

    GetEmployeeLastName = ""
    
    m_EmployeeRecSet.MoveFirst
    
    Do While Not m_EmployeeRecSet.EOF
    
        If Trim(m_EmployeeRecSet!Badge) = Trim(Badge) Then
            GetEmployeeLastName = m_EmployeeRecSet!Lastname
            Exit Function
        End If
        
        m_EmployeeRecSet.MoveNext
        
    Loop
        
End Function

Public Function GetEmployeeFirstName(Badge As String) As String
Dim i As Integer

    GetEmployeeFirstName = ""
    
    m_EmployeeRecSet.MoveFirst
    
    Do While Not m_EmployeeRecSet.EOF
    
        If Trim(m_EmployeeRecSet!Badge) = Trim(Badge) Then
            GetEmployeeFirstName = m_EmployeeRecSet!FirstName
        End If
        
        m_EmployeeRecSet.MoveNext
        
    Loop
        
End Function

Public Function GetPaycodeDescription(PayCode As String) As String
Dim i As Integer
    
    m_PayCodesRecSet.MoveFirst
    m_PayCodesRecSet.Find "paycode='" + Trim(PayCode) + "'", 0, adSearchForward, 0
    
    If Not m_PayCodesRecSet.EOF Then
        GetPaycodeDescription = m_PayCodesRecSet!Description
    Else
        GetPaycodeDescription = ""
    End If


End Function


Public Property Let TAPermissionsRecset(ByVal vNewValue As Variant)

    Set m_TAPermissionsRecset = vNewValue
    
End Property

Public Sub SpaceByPayDate()
Dim i As Integer
Dim BottomRow As Integer
Dim TopRow As Integer
Dim nextDate As String
Dim nextBadge As String
Dim thisDate As String
Dim thisBadge As String

    i = 1
    While i <= sprTimeEdit.MaxRows
    
        sprTimeEdit.Row = i + 1
        sprTimeEdit.Col = 3
        nextDate = sprTimeEdit.Text
        sprTimeEdit.Col = 2
        nextBadge = sprTimeEdit.Text
        sprTimeEdit.Row = i
        thisBadge = sprTimeEdit.Text
        sprTimeEdit.Col = 3
        thisDate = sprTimeEdit.Text
        
        If nextDate = thisDate And thisBadge = nextBadge And Not foundTop Then
        
            TopRow = i
            foundTop = True
            
        End If
        
        If nextDate <> thisDate And foundTop And thisBadge = nextBadge Then
        
            BottomRow = i
            Me.InsertDateSpacer BottomRow, TopRow
            foundTop = False
            
        End If
        
        If thisBadge <> nextBadge And foundTop Then
        
            BottomRow = i
            Me.InsertDateSpacer BottomRow, TopRow
            foundTop = False
            
        End If
                    
        
        i = i + 1
        
    Wend
    
End Sub

Public Sub SpaceByTransaction()
Dim i As Integer
Dim BottomRow As Integer
Dim TopRow As Integer
Dim nextDate As String
Dim nextBadge As String
Dim thisDate As String
Dim thisBadge As String

    i = 1
    While i <= sprTimeEdit.MaxRows
    
        sprTimeEdit.Row = i
        sprTimeEdit.Col = 31
        ParentPtr = sprTimeEdit.Text
        sprTimeEdit.Row = i + 1
        sprTimeEdit.Col = 31
        NextParentPtr = sprTimeEdit.Text
        
        If ParentPtr = "" Then
        
            TopRow = i
            foundTop = True
            
        End If
        
        If ParentPtr <> "" And foundTop And NextParentPtr = "" Then
        
            BottomRow = i
            Me.InsertDateSpacer BottomRow, TopRow
            foundTop = False
            
        End If
        
        If thisBadge <> nextBadge And foundTop Then
        
            BottomRow = i
            Me.InsertDateSpacer BottomRow, TopRow
            foundTop = False
            
        End If
                    
        
        i = i + 1
        
    Wend
    
End Sub


Public Sub InsertDateSpacer(BottomRow As Integer, TopRow As Integer)

    With sprTimeEdit
    
        .BlockMode = True
        .Col = 2
        .Col2 = 15
        .Row = TopRow
        .Row2 = BottomRow
        .CellBorderType = SS_BORDER_TYPE_OUTLINE
        .CellBorderStyle = SS_BORDER_STYLE_SOLID
        .CellBorderColor = &HC0&
        .Action = SS_ACTION_SET_CELL_BORDER
        .BlockMode = False
            
    End With
    
End Sub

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



Public Sub AddToSummary()
Dim tempPaycodeSummary As cPaycodeSummary
    
    Set tempPaycodeSummary = m_EmployeeSummaries.GetPaySummary(m_TAdataRS!Badge, m_TAdataRS!PayCode)
    tempPaycodeSummary.Hours = tempPaycodeSummary.Hours + m_TAdataRS!Pay_Hours
    tempPaycodeSummary.Atthours = tempPaycodeSummary.Atthours + m_TAdataRS!AO_Hours
    tempPaycodeSummary.Clockhours = tempPaycodeSummary.Clockhours + m_TAdataRS!Clock_Hours
    
End Sub

Public Sub FillSummarySpr()
Dim i As Integer
Dim j As Integer
Dim tempEmployee As cEmployee
Dim paySummary As cPaycodeSummary

    On Error GoTo FillSummarySpr_ERROR
    
    sprSummary.MaxRows = 0
    
    With sprSummary
    
        For i = 1 To m_EmployeeSummaries.Count
        
        
            sprSummary.MaxRows = sprSummary.MaxRows + 1
            sprSummary.Row = sprSummary.MaxRows
            
            Set tempEmployee = m_EmployeeSummaries.GetEmployee(i)
            
            sprSummary.Col = 1
            sprSummary.Text = Me.GetEmployeeName(tempEmployee.Badge)
            sprSummary.Font.Size = 8
            sprSummary.Font.Bold = True
            
            sprSummary.Col = 4
            sprSummary.Text = tempEmployee.Badge
            
            For j = 1 To tempEmployee.SummaryCount
            
                Set paySummary = tempEmployee.GetSummary(j)
                
                sprSummary.MaxRows = sprSummary.MaxRows + 1
                sprSummary.Row = sprSummary.MaxRows
                
                sprSummary.Col = 2
                sprSummary.Text = GetPaycodeDescription(paySummary.Pay_Code)
                sprSummary.Font.Size = 8
                sprSummary.Font.Bold = True
                
                sprSummary.Col = 3
                sprSummary.Text = CStr(Int(paySummary.Hours / 60)) + ":" + String(2 - Len(CStr(paySummary.Hours Mod 60)), "0") + CStr(paySummary.Hours Mod 60)
                sprSummary.Font.Size = 8
                sprSummary.Font.Bold = True
                
                sprSummary.Col = 4
                sprSummary.Text = tempEmployee.Badge

            Next j
            
            sprSummary.MaxRows = sprSummary.MaxRows + 1
            sprSummary.RowHeight(sprSummary.MaxRows) = 30
            
        Next i
        
        
    '
    ' lock first three columns of the spr
    '
        .BlockMode = True
        .Col = 1
        .Col2 = 3
        .Row = 1
        .Row2 = .MaxRows
        .Lock = True
        .Protect = True
        .BackColor = &HE0E0E0
        .BlockMode = False

        
    End With
    
    Exit Sub
    
FillSummarySpr_ERROR:

MsgBox Error
                    
End Sub
Public Sub AdjustSummarySpr()
Dim i As Integer
Dim j As Integer
Dim tempEmployee As cEmployee
Dim paySummary As cPaycodeSummary


    
    With sprSummary
    
        sprSummary.Row = 0
        For i = 1 To m_EmployeeSummaries.Count
        
            
            Set tempEmployee = m_EmployeeSummaries.GetEmployee(i)
            .Row = .Row + 1
                        
            For j = 1 To tempEmployee.SummaryCount
            
                Set paySummary = tempEmployee.GetSummary(j)
                
                .Row = .Row + 1

                If paySummary.Adjusted Then
                    sprSummary.Col = 3
                    sprSummary.Text = CStr(Int(paySummary.Hours / 60)) + ":" + String(2 - Len(CStr(paySummary.Hours Mod 60)), "0") + CStr(paySummary.Hours Mod 60)
                End If
                
            Next j
            
            .Row = .Row + 1
            
        Next i
        
        
    End With
                    
End Sub


Public Sub RecalcInvTotals(Row As Long)


    ' find top of individual time card
    
    TopRow = 0
    sprTimeEdit.Col = 2
    sprTimeEdit.Row = Row
    
    If sprTimeEdit.Row = 1 Then
    
        TopRow = 1
        
    Else
    
        Do
        
            sprTimeEdit.Row = sprTimeEdit.Row - 1
            
            If sprTimeEdit.Row = 1 Then
                TopRow = sprTimeEdit.Row
                Exit Do
            End If
            
            If sprTimeEdit.Text = "" Then
                TopRow = sprTimeEdit.Row + 1
                Exit Do
            End If
        
        Loop
        
    End If
    
    ' find bottom of individual time card
    
    BottomRow = 0
    
    sprTimeEdit.Row = Row

    Do
    
        sprTimeEdit.Row = sprTimeEdit.Row + 1
        
        If Trim(sprTimeEdit.Text) = "" Then
            BottomRow = sprTimeEdit.Row - 1
            Exit Do
        End If
    
    Loop
                
MsgBox ""
End Sub

Public Sub AdjustSummary(Badge As String, Hours As Integer, PayCode As String, HourType As Integer)

    If m_EmployeeSummaries.AdjustSummary(Badge, PayCode, Hours, HourType) Then
    
        If m_ViewMode = 0 Then
            FillPayCodeSummarySpr
        Else
            FillSummarySpr
        End If
        
    Else
    
        If m_ViewMode = 0 Then
            AdjustSingleSummarySpr
        Else
            AdjustSummarySpr
        End If
                       
    End If
    
End Sub
Public Function SingleRecalc()
Dim SQLStr As String
Dim userType As Integer
Dim Badge As String

    On Error GoTo SingleRecalc_ERROR
    
    intRow = sprTimeEdit.ActiveRow
    intcol = sprTimeEdit.ActiveCol
    
    CheckIfDirty
    userSetCode = False
    SQLStr = "Select * from " & gApp.Database.Identifier & "Day_Hour_Employee as T"

    DoEvents
    Screen.MousePointer = 13
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    frmRecalc.ConfigRecSet = m_ConfigRecSet
    frmRecalc.DepartmentRecSet = m_DeptRecSet
    frmRecalc.EmployeeClassRecSet = m_EmployeeClassRecSet
    frmRecalc.EmployeeRecSet = m_EmployeeRecSet
    frmRecalc.PayCodeRecSet = m_PayCodesRecSet
    frmRecalc.PayPeriodRecSet = m_PayPeriodRecSet
    frmRecalc.AttCodeRecSet = m_AttCodeRecSet
    frmRecalc.LockOutDate = m_LockOutDate
    
    frmRecalc.OpenDynasets gApp.UserObject.UserID, userType

    frmRecalc.StartProc
    frmRecalc.StartDate = m_StartDate
    frmRecalc.EndDate = m_EndDate
    sprTimeEdit.Col = 2
    Badge = sprTimeEdit.Text
    
    Do While Badge = ""
        sprTimeEdit.Row = sprTimeEdit.Row - 1
        
        If sprTimeEdit.Row = 0 Then
            Exit Function
        End If
        
        Badge = sprTimeEdit.Text
    Loop
        
    frmRecalc.SetBadge_Name Badge, GetEmployeeName(Badge)

    Screen.MousePointer = 0
    frmRecalc.Show 1
    Unload frmRecalc
    
    If Not m_TAdataRS Is Nothing Then

        If MsgBox("Do you want to refresh the current time screen?", vbYesNo) = vbYes Then
            m_TAdataRS.Requery
            BuildTimeEditScreen True
            
            If sprTimeEdit.MaxRows <> 0 Then
                sprTimeEdit.Row = intRow
                sprTimeEdit.Col = intcol
                sprTimeEdit.position = SS_POSITION_CENTER_CENTER
                sprTimeEdit.Action = ActionActiveCell
                sprTimeEdit.Action = 1
            End If

        End If
        
    End If
    

SingleRecalc_ERROR:



End Function


Public Sub SwitchMode(Mode As Integer, toogle As Boolean)
Dim SQLStr As String


    CheckIfDirty
    m_Asked = False
        
    If toogle And m_ViewMode = 0 Then
        m_ViewMode = 1
    ElseIf toogle Then
        m_ViewMode = 0
    Else
        m_ViewMode = Mode
    End If
    
    EnableDisableButtons

    If m_ViewMode = 0 Then
    
        sprSummary.MaxCols = 2
        sprSummary.Col = 2
        sprSummary.Row = 0
        sprSummary.Text = "Badge"
        
        sprSingleSummary.Visible = True
        sprEmployeeSummary.Visible = True


        ctlSplitterEx1.Left = 10
        ctlSplitterEx1.width = UserControl.width - 200
        ctlSplitterEx1.Top = 700
        ctlSplitterEx1.Height = UserControl.Height * 0.45
        
        Label3.Top = ctlSplitterEx1.Height + 800
        Label1.Top = ctlSplitterEx1.Height + 800
        sprSingleSummary.Top = ctlSplitterEx1.Height + 1050
        sprEmployeeSummary.Top = ctlSplitterEx1.Height + 1050

        
        If m_UserSetParameters Then
            BuildSingleViewScreen 1
            FillEmployeeSummarySpr 1
            FillSingleSummarySpr
            m_LastRow = 1
        End If
        

    
    Else
    
        sprSummary.MaxCols = 4
    
        sprSummary.Row = 0
        sprSummary.Col = 2
        sprSummary.Text = "Pay Code"
        sprSummary.Col = 3
        sprSummary.Text = "Hours"
        sprSummary.Col = 4
        sprSummary.ColHidden = True
        
        sprSingleSummary.Visible = False
        sprEmployeeSummary.Visible = False

        ctlSplitterEx1.Left = 10
        ctlSplitterEx1.width = UserControl.width - 200
        ctlSplitterEx1.Top = 700
        ctlSplitterEx1.Height = UserControl.Height - 1000
        
        If m_UserSetParameters Then
        
            SQLStr = m_SQLStr

            m_pbStatus.Max = 5
            m_lbStatus.Caption = "Querying the database..."
            m_pbStatus.Value = 1
        
            m_lbStatus.Refresh
    
            CreateTimeDynaset SQLStr
            CreatePTOObjects m_BadgeColl, 0

            BuildTimeEditScreen False
            
        End If
  
    End If

    
End Sub


Public Function CreateSingleTimeDynasetSQL(badgeItem As Integer)

    CreateSingleTimeDynasetSQL = "Select * from " & gApp.Database.Identifier + "Day_Hour_employee t"
    CreateSingleTimeDynasetSQL = CreateSingleTimeDynasetSQL + " " + m_DateWhereClause
    
    If m_ShowWholeCard = 0 And m_FilterWhereclause <> "" Then
        CreateSingleTimeDynasetSQL = CreateSingleTimeDynasetSQL + " and " + m_FilterWhereclause
    End If
    
    CreateSingleTimeDynasetSQL = CreateSingleTimeDynasetSQL & " and rtrim(T.Badge)='" + Trim(m_BadgeColl.item(badgeItem)) + "'"

End Function

Public Sub FillSingleSummarySpr()
Dim i As Integer
Dim j As Integer
Dim tempEmployee As cEmployee
Dim paySummary As cPaycodeSummary


    sprSummary.MaxRows = 0
    sprSummary.MaxCols = 2
    
    
    With sprSummary
    
        For i = 1 To m_BadgeColl.Count
        
            sprSummary.MaxRows = sprSummary.MaxRows + 1
            sprSummary.Row = sprSummary.MaxRows
                        
            sprSummary.Col = 1
            sprSummary.CellType = CellTypeButton
            sprSummary.TypeButtonText = Me.GetEmployeeName(m_BadgeColl.item(i))
            sprSummary.Font.Size = 8
            sprSummary.Font.Bold = True
            
            sprSummary.Col = 2
            sprSummary.Text = m_BadgeColl.item(i)
            sprSummary.Font.Size = 8
            sprSummary.Font.Bold = True

            sprSummary.RowHeight(sprSummary.MaxRows) = 15
            
        Next i
        
        
    '
    ' lock first three columns of the spr
    '
        .BlockMode = True
        .Col = 2
        .Col2 = 2
        .Row = 1
        .Row2 = .MaxRows
        .Lock = True
        .Protect = True
        .BackColor = &HE0E0E0
        .BlockMode = False

        
    End With
                    
End Sub

Public Sub BuildSingleViewScreen(Row As Integer)
Dim SQLStr As String

    SQLStr = CreateSingleTimeDynasetSQL(Row)

    m_pbStatus.Max = 5
    m_lbStatus.Caption = "Querying the database..."
    m_pbStatus.Value = 1
    
    m_lbStatus.Refresh

    CreateTimeDynaset SQLStr
    
    '
    ' build pto object for checking pto
    '
    CreatePTOObjects m_BadgeColl, Row
    m_LastRow = Row
    BuildTimeEditScreen False
    FillEmployeeSummarySpr Row
    
    
End Sub

Public Sub FillPayCodeSummarySpr()
Dim i As Integer
Dim j As Integer
Dim tempEmployee As cEmployee
Dim paySummary As cPaycodeSummary

    sprSingleSummary.MaxRows = 0
    
    With sprSingleSummary
    
        Set tempEmployee = m_EmployeeSummaries.GetEmployee(1)
        
        For j = 1 To tempEmployee.SummaryCount
        
            Set paySummary = tempEmployee.GetSummary(j)
            
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            
            .Col = 1
            .Text = GetPaycodeDescription(paySummary.Pay_Code)
            .Font.Size = 8
            .Font.Bold = True
            
            .Col = 2
            .Text = CStr(Int(paySummary.Clockhours / 60)) + ":" + String(2 - Len(CStr(paySummary.Clockhours Mod 60)), "0") + CStr(paySummary.Clockhours Mod 60)
            .Font.Size = 8
            .Font.Bold = True
            .TypeHAlign = TypeHAlignCenter
            
            .Col = 3
            .Text = CStr(Int(paySummary.Atthours / 60)) + ":" + String(2 - Len(CStr(paySummary.Atthours Mod 60)), "0") + CStr(paySummary.Atthours Mod 60)
            .Font.Size = 8
            .Font.Bold = True
            .TypeHAlign = TypeHAlignCenter
            
            .Col = 4
            .Text = CStr(Int(paySummary.Hours / 60)) + ":" + String(2 - Len(CStr(paySummary.Hours Mod 60)), "0") + CStr(paySummary.Hours Mod 60)
            .Font.Size = 8
            .Font.Bold = True
            .TypeHAlign = TypeHAlignCenter
            
        Next j
            
        
    '
    ' lock first three columns of the spr
    '
        .BlockMode = True
        .Col = 1
        .Col2 = 4
        .Row = 1
        .Row2 = .MaxRows
        .Lock = True
        .Protect = True
        .BackColor = &HE0E0E0
        .BlockMode = False

        
    End With
                    

End Sub

Public Sub AdjustSingleSummarySpr()
Dim i As Integer
Dim j As Integer
Dim tempEmployee As cEmployee
Dim paySummary As cPaycodeSummary


    
    With sprSingleSummary
    
        .Row = 0
            
            Set tempEmployee = m_EmployeeSummaries.GetEmployee(1)
                        
            For j = 1 To tempEmployee.SummaryCount
            
                Set paySummary = tempEmployee.GetSummary(j)
                
                .Row = .Row + 1

                If paySummary.Adjusted Then
                    .Col = 4
                    .Text = CStr(Int(paySummary.Hours / 60)) + ":" + String(2 - Len(CStr(paySummary.Hours Mod 60)), "0") + CStr(paySummary.Hours Mod 60)
                    .Col = 3
                    .Text = CStr(Int(paySummary.Atthours / 60)) + ":" + String(2 - Len(CStr(paySummary.Atthours Mod 60)), "0") + CStr(paySummary.Atthours Mod 60)
                    .Col = 2
                    .Text = CStr(Int(paySummary.Clockhours / 60)) + ":" + String(2 - Len(CStr(paySummary.Clockhours Mod 60)), "0") + CStr(paySummary.Clockhours Mod 60)
                End If
                
            Next j
                        
        
        
    End With
                    

End Sub

Public Sub FillEmployeeSummarySpr(badgeItem As Integer)
Dim tempPTOObject As cPTO

    SetEmployeeToBadge m_EmployeeRecSet, Trim(m_BadgeColl.item(badgeItem))
    
    With sprEmployeeSummary
    
        .MaxRows = 0
        
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1
        .Text = "Name"
        .Col = 2
        .Text = Trim(m_EmployeeRecSet!Lastname) + "," + Trim(m_EmployeeRecSet!FirstName)
            
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1
        .Text = "Default Department"
        .Col = 2
        .Text = GetDeptDescription(m_EmployeeRecSet!Dept_ID)
                
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1
        .Text = "Default Cost Center"
        .Col = 2
        .Text = GetCostCenterDescription(m_EmployeeRecSet!CostCenter_ID)
        
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1
        .Text = "Employee Class"
        .Col = 2
        .Text = GetEmployeeClassDescription(m_EmployeeRecSet!Employee_Class)
        
        Set tempPTOObject = m_PTOObjectColl.item(Trim(m_BadgeColl.item(badgeItem)))

        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1
        .Text = "PTO"
        .Col = 2
        .Text = "Available -   " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.AvailPTO) & "    " & "PTO Added  -  " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.PostPTOInSpr - tempPTOObject.PTOInSpr)
        
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1
        .Text = "UPTO"
        .Col = 2
        
        If tempPTOObject.AvailUPTO < 0 Then
            .ForeColor = &HFF&
            .Text = "Available -  (" & m_Utility.ConvertMinutestoTime3HourPlaces(-tempPTOObject.AvailUPTO) & ")   " & "UPTO Added - " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.PostUPTOInSpr - tempPTOObject.UPTOInSpr)
        Else
            .ForeColor = &O0
            .Text = "Available -   " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.AvailUPTO) & "    " & "UPTO Added - " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.PostUPTOInSpr - tempPTOObject.UPTOInSpr)
        End If
                
        
        
        '
        ' lock first three columns of the spr
        '
        .BlockMode = True
        .Col = 1
        .Col2 = 2
        .Row = 1
        .Row2 = .MaxRows
        .Lock = True
        .Protect = True
        .BackColor = &HE0E0E0
        .BlockMode = False


    End With

    
End Sub

Public Function GetAttCodeDescription(Att_Code As String) As String

        If Not (m_AttCodeRecSet.EOF And m_DeptRecSet.BOF) Then
        
            m_AttCodeRecSet.MoveFirst
            m_AttCodeRecSet.Find "id='" + Trim(Att_Code) + "'", 0, adSearchForward, 0
            
            If Not m_AttCodeRecSet.EOF Then
                GetAttCodeDescription = m_AttCodeRecSet!Description
                Exit Function
            End If
            
        End If
        
        GetAttCodeDescription = ""

    
End Function


Public Function GetDeptDescription(Dept_ID As String) As String

        If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
        
            m_DeptRecSet.MoveFirst
            m_DeptRecSet.Find "dept_id='" + Trim(Dept_ID) + "'", 0, adSearchForward, 0
            
            If Not m_DeptRecSet.EOF Then
                GetDeptDescription = m_DeptRecSet!Description
                Exit Function
            End If
            
        End If
        
        GetDeptDescription = ""

    
End Function

Public Function GetCostCenterDescription(CostCenter_ID As String)

        If Not (m_CostCenterRecSet.EOF And m_CostCenterRecSet.BOF) Then
        
            m_CostCenterRecSet.MoveFirst
            m_CostCenterRecSet.Find "ID='" + Trim(CostCenter_ID) + "'", 0, adSearchForward, 0
            
            If Not m_CostCenterRecSet.EOF Then
                GetCostCenterDescription = m_CostCenterRecSet!Description
                Exit Function
            End If
            
        End If
        
        GetCostCenterDescription = ""
        
End Function
Public Function GetJobCodeDescription(job_code As String)

    If Not (m_JobCodeRecSet.EOF And m_JobCodeRecSet.BOF) Then
    
        m_JobCodeRecSet.MoveFirst
        m_JobCodeRecSet.Find "Job_Code='" + Trim(job_code) + "'", 0, adSearchForward, 0
        
        If Not m_JobCodeRecSet.EOF Then
            GetJobCodeDescription = m_JobCodeRecSet!Description
            Exit Function
        End If
        
    End If
    
    GetJobCodeDescription = ""
        
End Function

Public Function GetEmployeeClassDescription(EmployeeClass_ID As String)

        If Not (m_EmployeeClassRecSet.EOF And m_EmployeeClassRecSet.BOF) Then
        
            m_EmployeeClassRecSet.MoveFirst
            m_EmployeeClassRecSet.Find "EmployeeClass_ID='" + Trim(EmployeeClass_ID) + "'", 0, adSearchForward, 0
            
            If Not m_EmployeeClassRecSet.EOF Then
                GetEmployeeClassDescription = m_EmployeeClassRecSet!Description
                Exit Function
            End If
            
        End If
        
        GetEmployeeClassDescription = ""
        
End Function


Public Property Get RowID() As Variant

    RowID = m_RowID
    
End Property


Public Sub FillScheduledTime()
Dim Col As Integer
Dim dynaPtr As String
Dim ClockMin As Integer
Dim time_In As Boolean
Dim Badge As String

    Col = sprTimeEdit.Col
    Select Case Col

        Case 9, 15   ' Pay Time In, Pay Time Out. tkr
            
            x = MsgBox("Fill the pay time with the scheduled time?", vbQuestion + vbOKCancel)
                
            If x = 1 Then
                
                If Col = 9 Then
                    time_In = True
                    
                    m_TAdataRS!Pay_Time_In = m_TAdataRS!Scheduled_Time_In
                    
                    If IsNull(m_TAdataRS!Pay_Date_In) Then
                        m_TAdataRS!Pay_Date_In = m_TAdataRS!Pay_Date
                    End If
    
                    sprTimeEdit.Col = 6
                    sprTimeEdit.Text = Format(m_TAdataRS!Pay_Date_In, "mm/dd/yyyy")
                    
                    sprTimeEdit.Col = 9
                    sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS!Scheduled_Time_In)
    
                Else
                    time_In = False
                    
                    m_TAdataRS!Pay_Time_Out = m_TAdataRS!Scheduled_Time_Out
                    
                    If IsNull(m_TAdataRS!Pay_Date_Out) Then
                        m_TAdataRS!Pay_Date_Out = m_TAdataRS!Pay_Date
                    End If
    
                    sprTimeEdit.Col = 12
                    sprTimeEdit.Text = Format(m_TAdataRS!Pay_Date_Out, "mm/dd/yyyy")
                    
                    sprTimeEdit.Col = 15
                    sprTimeEdit.Text = m_Utility.ConvertMinutestoTimeAMPM(m_TAdataRS!Scheduled_Time_Out)

    
                End If
    
                If Not IsNull(m_TAdataRS.Fields.item(7).Value) And Not IsNull(m_TAdataRS.Fields.item(13).Value) Then
        
                    If MsgBox("Recalculate the hours?", 33) = 1 Then
                    
                        sprTimeEdit.Col = 2
                        Badge = sprTimeEdit.Text
                        m_RuleSet.SetEmployeeRecSetTobadge Badge
                    
                        ClockMin = CalculateMins(time_In)
                                                
                        m_TAdataRS!Auto_Lunch_Deduct = 0
                        
                        If m_TAdataRS!SystemGen = 2 Then
                            m_RuleSet.DeductTimeFromScheduledPayItem ClockMin, m_TAdataRS
                        Else
                            m_RuleSet.DeductTimeFromNonScheduledPayItem ClockMin, m_TAdataRS
                        End If
                        
                        SetRecalcHours ClockMin
                        CalcTotals
                        ReCalcPageTotalLine
                        
                    End If
                    
                End If
                
            End If
    
        End Select

End Sub

Public Function GetOpenPTOHours(Badge As String, HourType As Integer) As Integer

        Set stQuery = New ADODB.Command
        stQuery.ActiveConnection = gApp.Database.ADOConnection
        
        Select Case HourType
        
            Case 1
                    stQuery.CommandText = "GetOpenVacHours"

            Case 2
                    stQuery.CommandText = "GetOpenSickHours"

            Case 3
                    stQuery.CommandText = "GetOpenpersonalHours"

        End Select
        
        stQuery.CommandType = adCmdStoredProc
                
        Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 20)
        param.Value = Badge
        stQuery.Parameters.Append param
        
        
        Set param = stQuery.CreateParameter("BeginDate", adChar, adParamInput, 10)
        param.Value = Format(DateAdd("d", -40, Date$), "yyyy/mm/dd")
        stQuery.Parameters.Append param
        
        
        Set param = stQuery.CreateParameter("HourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append param
                        
        
        stQuery.Execute
        
        GetOpenPTOHours = param
                             
End Function
Public Function GetOpenHours(Badge As String, PTOHours As Integer, UPTOHours As Integer, SickHours As Integer) As Integer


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
        
        'MsgBox "PTOHours:" & PTOparam / 60
        'MsgBox "UPTOHours:" & UPTOparam / 60
        
        PTOHours = PTOparam
        UPTOHours = UPTOparam

                             
End Function

Public Function GetYTDHours(Badge As String, PTOHours As Integer, UPTOHours As Integer, SickHours As Integer) As Integer

        Set stQuery = New ADODB.Command
        stQuery.ActiveConnection = gApp.Database.ADOConnection
        
        
        
        
        
        
        
        stQuery.CommandText = "GetYTDHours"

        
        stQuery.CommandType = adCmdStoredProc
                
        Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 20)
        param.Value = Badge
        stQuery.Parameters.Append param
        
        Set param = stQuery.CreateParameter("BeginDate", adChar, adParamInput, 10)
        param.Value = CStr(DatePart("yyyy", Date) - 1) & "/12/31"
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
        SickHours = Sickparam
                             
End Function


Public Sub SwitchCompany()

    m_ChangeCompany = True
    CheckIfDirty
    sprTimeEdit.MaxRows = 0
    sprEmployeeSummary.MaxRows = 0
    sprSummary.MaxRows = 0
    sprSingleSummary.MaxRows = 0
    m_UserSetParameters = False
    
    If Not m_frmLoad Is Nothing Then
        Unload m_frmLoad
        m_LoadFrmLoaded = False
    End If
    
    m_ChangeCompany = False
    
End Sub

Public Sub SizeColumns()
Dim i As Integer
Dim FldPtr As Integer

On Error GoTo SizeColumns_ERROR

'
' Hide the columns in the spread that they specified in Settings. tkr
'

    If m_ProfileRecset.EOF And m_ProfileRecset.BOF Then
        Exit Sub
    End If
    
    For i = 1 To 27
    
        If i = 19 Then
            FldPtr = i - 1
        ElseIf i > 25 Then
            FldPtr = i - 3
        ElseIf i > 19 Then
            FldPtr = i - 2
        Else
            FldPtr = i
        End If
        
        sprTimeEdit.Col = i
    
        Select Case i
        
            Case 18, 20, 25
            
            
            Case Else
            
                If m_ProfileRecset.Fields(FldPtr + 28) <> 0 Then
                    sprTimeEdit.ColWidth(i) = m_ProfileRecset.Fields(FldPtr + 28)
                End If

        End Select
                
    Next i
    
    Exit Sub
    
SizeColumns_ERROR:
    
    
End Sub

Public Function CheckTimePeriodLock(sDate As String)

    If gApp.UserObject.TimePeriodLock Then
    
        If Not m_LockOutDate = "" Then
        
            iDays = DateDiff("d", "" & m_LockOutDate & "", "" & sDate & "")
    
            If iDays <= 0 Then
            
                sprTimeEdit.Col = 0
                sprTimeEdit.Col2 = sprTimeEdit.MaxCols
                sprTimeEdit.Row = sprTimeEdit.Row
                sprTimeEdit.Row2 = sprTimeEdit.Row
                sprTimeEdit.BlockMode = True
                sprTimeEdit.Lock = True
                sprTimeEdit.Protect = True
                sprTimeEdit.BackColor = &HE0E0E0
                sprTimeEdit.BlockMode = False
                
            End If
            
        End If
        
    End If

End Function

Public Function CheckTimePeriodChangeBack(sPayDate As String) As Boolean

    CheckTimePeriodChangeBack = False
    
    If gApp.UserObject.TimePeriodLock Then
    
        If Not m_LockOutDate = "" Then
        
            iDays = DateDiff("d", "" & m_LockOutDate & "", "" & sPayDate & "")
    
            If iDays <= 0 Then
                            
                CheckTimePeriodChangeBack = True
                MsgBox "You are entering a pay date that has been locked.", vbInformation
            
            End If
            
        End If
        
    End If

End Function

Public Function CheckDeptLock(Dept_ID As String)

    If gApp.UserObject.Enable_DeptSel Then
            
        If Not CheckDeptPerm(Trim(Dept_ID)) Then
        
            sprTimeEdit.Col = 18
            
            If sprTimeEdit.Text = 1 Then

                sprTimeEdit.Col = 0
                sprTimeEdit.Col2 = sprTimeEdit.MaxCols
                sprTimeEdit.Row = sprTimeEdit.Row
                sprTimeEdit.Row2 = sprTimeEdit.Row
                sprTimeEdit.BlockMode = True
                sprTimeEdit.Lock = True
                sprTimeEdit.Protect = True
                sprTimeEdit.BackColor = &HE0E0E0
                sprTimeEdit.BlockMode = False
                
            Else
            
                sprTimeEdit.Col = 18
                sprTimeEdit.Col2 = 18
                sprTimeEdit.Row = sprTimeEdit.Row
                sprTimeEdit.Row2 = sprTimeEdit.Row
                sprTimeEdit.BlockMode = True
                sprTimeEdit.Lock = True
                sprTimeEdit.Protect = True
                sprTimeEdit.BackColor = &HE0E0E0
                sprTimeEdit.BlockMode = False
                
            End If
        
        End If
    
    End If

End Function
Public Function CheckDeptMessage(Dept_ID As String)

    If gApp.UserObject.Enable_DeptSel Then
            
        If Not CheckDeptPerm(Trim(Dept_ID)) Then
        
            MsgBox "   You are not mapped to the selected department.   ", vbInformation
            
            sprTimeEdit.Col = 18
            sprTimeEdit.Col2 = 18
            sprTimeEdit.Row = sprTimeEdit.Row
            sprTimeEdit.Row2 = sprTimeEdit.Row
            sprTimeEdit.Text = 0
            sprTimeEdit.BlockMode = True
            sprTimeEdit.Lock = True
            sprTimeEdit.Protect = True
            sprTimeEdit.BackColor = &HE0E0E0
            m_TAdataRS.Fields.item(18).Value = 0
            sprTimeEdit.BlockMode = False
        Else
        
            sprTimeEdit.Col = 18
            sprTimeEdit.Col2 = 18
            sprTimeEdit.Row = sprTimeEdit.Row
            sprTimeEdit.Row2 = sprTimeEdit.Row
            sprTimeEdit.BlockMode = True
            sprTimeEdit.Lock = False
            sprTimeEdit.Protect = False
            sprTimeEdit.BackColor = &HE0E0E0
            sprTimeEdit.BlockMode = False
    
        End If
                
    End If

End Function

Public Function CheckDeptPerm(Dept_ID As String) As Boolean

Dim i As Integer
    
    m_DeptUserMapRecSet.MoveFirst
    m_DeptUserMapRecSet.Find "Dept_ID='" + Trim(Dept_ID) + "'", 0, adSearchForward, 0
    
    If Not m_DeptUserMapRecSet.EOF Then
        CheckDeptPerm = True
    Else
        CheckDeptPerm = False
    End If
    
End Function


Public Function GetPayDate(sPayDate As String) As String

    GetPayDate = sPayDate
    
    If gApp.UserObject.TimePeriodLock Then
    
        If Not m_LockOutDate = "" Then
        
            iDays = DateDiff("d", "" & m_LockOutDate & "", "" & sPayDate & "")
    
            If iDays <= 0 Then
            
                GetPayDate = Format(DateAdd("d", 1, m_LockOutDate), "yyyy/mm/dd")
                MsgBox "You are entering a pay date that has been locked.", vbInformation
                
            End If
            
        End If
        
    End If

End Function
Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    m_DeptMapWhereStr = vNewValue
    
End Property


Public Sub UnDoSplit_Transactions()
Dim badgeStr As String
Dim whereStr As String
Dim WhereClause As String
Dim i As Integer
Dim Update_RecalcRecSet As ADODB.Recordset
Dim RecalcRecSet As ADODB.Recordset
Dim SQL As String
Dim continue As Boolean
Dim result As Integer
Dim PayCodeWhereStr As String
Dim LastEndDate As String
Dim Badge As String


    If Not CheckTimePeriod(m_StartDate) Then
        Screen.MousePointer = 0
        MsgBox "You are entering a date range that is locked.", vbInformation
        Exit Sub
    End If

    intRow = sprTimeEdit.ActiveRow
    intcol = sprTimeEdit.ActiveCol

    sprTimeEdit.Col = 2
    Badge = sprTimeEdit.Text
    
    Do While Badge = ""
        sprTimeEdit.Row = sprTimeEdit.Row - 1
        
        If sprTimeEdit.Row = 0 Then
            Exit Sub
        End If
        
        Badge = sprTimeEdit.Text
    Loop
    
    If MsgBox("Are you sure you want to undo overtime for " + GetEmployeeName(Badge), vbInformation + vbOKCancel) = 2 Then
        Exit Sub
    End If


    Set RecalcRecSet = New ADODB.Recordset
    Set Update_RecalcRecSet = New ADODB.Recordset
    
    '
    ' build where statement
    '
    Screen.MousePointer = 13
        
    PayCodeWhereStr = BuildPaycodeWhereClause()
    
    whereStr = " where T.Pay_Date>='" + Format(m_StartDate, "yyyy/mm/dd") + "' and T.Pay_Date<='" + Format(m_EndDate, "yyyy/mm/dd") _
    + "' and " + PayCodeWhereStr
    

    SQL = "select t.* from " & gApp.Database.Identifier & "day_hour_employee  t " + whereStr + " AND " + " T.Badge='" + Badge _
    + "' order by Pay_Date,Pay_Date_In,Pay_Time_In"
            
    RecalcRecSet.Open SQL, gApp.Database.ADOConnection, adOpenStatic
    
    '
    ' if att officer is the user and pay officer has approved send warning and skip or cancel
    '
    If CheckForPayrollApproval(RecalcRecSet) Then
        result = MsgBox(GetEmployeeName(Badge) + " has payroll officer approved items.", vbInformation + vbOK)
                    
        RecalcRecSet.Close
        Exit Sub
        
    End If
        
    If Not (RecalcRecSet.EOF And RecalcRecSet.BOF) Then
        
        Update_RecalcRecSet.CursorLocation = adUseClient
        Update_RecalcRecSet.Open SQL, gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        RollupRecalcRecSet RecalcRecSet, Update_RecalcRecSet
                                
    End If
          
          
    If Not m_TAdataRS Is Nothing Then

        If MsgBox("Do you want to refresh the current time screen?", vbYesNo) = vbYes Then
            m_TAdataRS.Requery
            BuildTimeEditScreen True
            
            If sprTimeEdit.MaxRows <> 0 Then
                sprTimeEdit.Row = intRow
                sprTimeEdit.Col = intcol
                sprTimeEdit.position = SS_POSITION_CENTER_CENTER
                sprTimeEdit.Action = ActionActiveCell
                sprTimeEdit.Action = 1
            End If

        End If
        
    End If
   
    Screen.MousePointer = 0

End Sub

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

    '
    ' create ruleset object
    '
    
    Set m_Rulesets = New cRulesets
    m_Rulesets.ConfigRecSet = m_ConfigRecSet
    m_Rulesets.EmployeeClassRecSet = m_EmployeeClassRecSet

    
    

    Set deleteColl = New Collection
    
    If RecalcRecSet.EOF And RecalcRecSet.BOF Then
        Exit Sub
    End If
    
    delPtr = 1
    RecalcRecSet.MoveFirst
    
    
    m_Rulesets.SetEmployeeRecSetTobadge RecalcRecSet!Badge
    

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





Public Sub ShiftCardDown()

Dim dynaPtr As String
Dim result As Integer
Dim tempName As String
Dim Row As Integer
Dim process As Boolean
Dim sourceValue As String

    If sprTimeEdit.SelBlockRow = sprTimeEdit.MaxRows Or sprTimeEdit.SelBlockRow = 0 Then
        Exit Sub
    End If
    

    '
    ' confirm delete
    '

    result = MsgBox("Are you sure you want to shift the selected entries?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub

    With sprTimeEdit
        
        For Row = .SelBlockRow2 To .SelBlockRow Step -1
        
            process = True
        
            .Row = Row
            .Col = 20
            paySet = CBool(.Text)
            
            sprTimeEdit.Col = 3
            If sprTimeEdit.Text = "" Then
                process = False
            End If
    
            '
            ' check for payroll officer lock
            '
                
            If .Lock And gApp.UserObject.TimePeriodLock Then
               MsgBox "Time entry has been locked", vbInformation
               process = False
            End If

    
            .Col = 1
            tempName = .Text
            
            sprTimeEdit.Col = 3
            
            If Not .Text = "" And .Row <> 0 And process Then
            
                ' move from pay in to pay out
                
                sprTimeEdit.Col = 9
                sourceValue = .Text
                
                If Row = .SelBlockRow Then
                    .Text = ""
                End If
                
                .Col = 15
                .Text = sourceValue
                sprTimeEdit_Change .Col, .Row
                
                
                If Row <> .SelBlockRow Then
                
                    .Row = .Row - 1
                    .Col = 15
                    sourceValue = .Text
                    
                    .Row = .Row + 1
                    .Col = 9
                    .Text = sourceValue
                    sprTimeEdit_Change .Col, .Row

                End If
                
            End If
                
        Next Row
            
    End With
    
    m_Mode = KEdit
    ACBEditTime.Bands(0).Tools(6).Enabled = True
    'CalcTotals

        
       
End Sub

Public Function AttCodeIsIncluded() As Boolean

    '
    ' set regular hours combo
    '
    
    sprTimeEdit.Col = 22
    
    m_AttCodeRecSet.Move sprTimeEdit.TypeComboBoxCurSel, 1
    
    If m_AttCodeRecSet!HideInTotal = 1 Then
        AttCodeIsIncluded = False
    Else
        AttCodeIsIncluded = True
    End If
        
    
End Function
Public Function PayCodeIsIncluded() As Boolean

    '
    ' set regular hours combo
    '
    
    sprTimeEdit.Col = 21
    
    m_PayCodesRecSet.Move sprTimeEdit.TypeComboBoxCurSel, 1
    
    If m_PayCodesRecSet!HideInTotal = 1 Then
        PayCodeIsIncluded = False
    Else
        PayCodeIsIncluded = True
    End If
        
    
End Function


Public Sub SetJobColumn(jobcode As String)
    '
    ' set regular hours combo
    '
    
    sprTimeEdit.TypeComboBoxCurSel = 0
    
    If Not (m_JobCodeRecSet.EOF And m_JobCodeRecSet.BOF) Then
    
       m_JobCodeRecSet.MoveFirst
       i = 1
       
        Do While Not m_JobCodeRecSet.EOF
    
            If Trim(m_JobCodeRecSet!job_code) = Trim(jobcode) Then
                sprTimeEdit.TypeComboBoxCurSel = i - 1
                Exit Do
            End If
        
           m_JobCodeRecSet.MoveNext
           i = i + 1
    
       Loop
        
   End If

End Sub

Public Sub CalculatePostPTO()
Dim tempPTOObject As cPTO
Dim PTOAdded As Integer
Dim UPTOAdded As Integer


    Set tempPTOObject = m_PTOObjectColl.item(1)
    
    tempPTOObject.PostPTOInSpr = 0
    tempPTOObject.PostUPTOInSpr = 0

    For i = 1 To m_TAdataRS.RecordCount
    
        m_TAdataRS.Move i - 1, 1
    
    
        If ISPTOCode(m_TAdataRS.Fields.item(15).Value) Then
            tempPTOObject.PostPTOInSpr = tempPTOObject.PostPTOInSpr + m_TAdataRS.Fields.item(19).Value
        End If
        
        If ISUPTOCode(m_TAdataRS.Fields.item(15).Value) Then
            tempPTOObject.PostUPTOInSpr = tempPTOObject.PostUPTOInSpr + m_TAdataRS.Fields.item(19).Value
        End If
        
                
        m_TAdataRS.MoveNext
        
    Next i
    
    PTOAdded = tempPTOObject.PostPTOInSpr - tempPTOObject.PTOInSpr
    UPTOAdded = tempPTOObject.PostUPTOInSpr - tempPTOObject.UPTOInSpr
    
    With sprEmployeeSummary
        
        .Row = 5
        .Col = 2
        .Text = "Available -   " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.AvailPTO) & "    " & "PTO Added  -  " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.PostPTOInSpr - tempPTOObject.PTOInSpr)
        
        
        .Row = 6
        .Col = 2
        If (tempPTOObject.AvailUPTO + tempPTOObject.AvailPTO) < (PTOAdded + UPTOAdded) Or tempPTOObject.AvailUPTO < 0 Then
            .ForeColor = &HFF&
            .Text = "Available - (" & m_Utility.ConvertMinutestoTime3HourPlaces(-tempPTOObject.AvailUPTO) & ")   " & "UPTO Added - " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.PostUPTOInSpr - tempPTOObject.UPTOInSpr)
        Else
            .ForeColor = &O0
            .Text = "Available -   " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.AvailUPTO) & "    " & "UPTO Added - " & m_Utility.ConvertMinutestoTime3HourPlaces(tempPTOObject.PostUPTOInSpr - tempPTOObject.UPTOInSpr)
        End If
    
    End With

End Sub

Public Sub OpenPTOAudit()

    Screen.MousePointer = 0
    frmPTOAudit.Badge = m_BadgeColl(m_Badge)
    
    m_EmployeeRecSet.Find "Badge=" & m_BadgeColl(m_Badge), , , 1
    
    If Not m_EmployeeRecSet.EOF And Not m_EmployeeRecSet.BOF Then
    
        frmPTOAudit.StartingPTO = m_EmployeeRecSet!BeginningPTO
        frmPTOAudit.StartingCOPTO = m_EmployeeRecSet!COPTO
        frmPTOAudit.StartingUPTO = m_EmployeeRecSet!AllocatedUPTO
        frmPTOAudit.EmployeeName = Trim(m_EmployeeRecSet!FirstName) & " " & Trim(m_EmployeeRecSet!Lastname)
        
        frmPTOAudit.StartProc
        
    End If
        
        
    frmPTOAudit.Show 1
    
End Sub
