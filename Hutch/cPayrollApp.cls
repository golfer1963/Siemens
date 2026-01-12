VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cPayrollApp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim m_DBName As String

Dim m_ADOConnection As ADODB.Connection
Dim m_DyAdoCn As ADODB.Connection

Dim m_PayCodesRecSet As ADODB.Recordset
Dim m_DyPayCodeRecSet As ADODB.Recordset

Dim m_DyDeptRecSet As ADODB.Recordset
Dim m_DeptRecSet As ADODB.Recordset



Dim m_DyEmplCodeRecSet As ADODB.Recordset
Dim m_EmplCodeRecSet As ADODB.Recordset
Dim m_EmployeeRecSet As ADODB.Recordset
Dim m_RulesetsRecSet As ADODB.Recordset
Dim m_PayPeriodRecSet As ADODB.Recordset
Dim m_HolidayRecSet As ADODB.Recordset
Dim m_ConfigRecSet As ADODB.Recordset

Dim m_StartDate As String
Dim m_EndDate As String
Dim m_Batch As String
Dim m_BadgeWhereClause As String
Dim m_EmployeePayItems As Collection
Private m_Deductions As Collection
Private m_SiemensExport As cSiemensExport

Private m_lbStatus As Control
Private m_pbStatus As Control

Private m_Reg As String     'Straight time hours
Private m_Vac As String     'Vacation
Private m_Sick As String    'Sick/personal hours
Private m_Hol As String     'Holiday Hours
Private m_Jury As String    'Jury Duty
Private m_Mil As String     'Military
Private m_Brv As String     'Death in Family
Private m_OT As String      'OVERTIME-1/2 x
Private m_Dou As String     'DOUBLE TIME 1x
Private m_Dou2x1 As String   'Double Time 2x
Private m_Dou2x2 As String   'Double Time 2x
Private m_OT15 As String    'Overtime 1.5X


Private Const Ptest As Boolean = False



Public Function RoundTime(Time As Integer)
Dim PrevIncrement As Integer
Dim NextIncrement As Integer
Dim PrevDiff As Integer
Dim NextDiff As Integer

    PrevIncrement = Int(Time / 15) * 15
    NextIncrement = PrevIncrement + 15
    
    PrevDiff = Time - PrevIncrement
    NextDiff = NextIncrement - Time
    
   
    If (PrevDiff < 8) Then
        
        Time = PrevIncrement
        
    Else
    
        Time = NextIncrement
        
    End If
    
    RoundTime = Time
              
End Function
Public Sub ProcessPayroll(m_StartDate As String, m_EndDate As String)
Dim IntelliSync As Object
Dim SQL As String
Dim m_EmployeeVacRecSet As ADODB.Recordset
Dim remaining_vac As Integer

On Error GoTo ProcessPayroll_ERROR

   
    m_ADOConnection.BeginTrans
    
    If Not DeductPTO(m_StartDate, m_EndDate) Then
        m_ADOConnection.RollbackTrans
        Exit Sub
    End If

    
    If Not DeductPPL(m_StartDate, m_EndDate) Then
        m_ADOConnection.RollbackTrans
        Exit Sub
    End If
    
    MsgBox "Completed"
    
    m_ADOConnection.CommitTrans
        
    Exit Sub
    
ProcessPayroll_ERROR:

    MsgBox Error
    Exit Sub

End Sub
Public Function DeductPTO(m_StartDate As String, m_EndDate As String) As Boolean
Dim IntelliSync As Object
Dim SQL As String
Dim remaining_vac As Integer
Dim PTOSumRecSet As ADODB.Recordset
Dim UPTOSumRecSet As ADODB.Recordset
Dim FirstDateFullVac As String
Dim FirstDateOfYear As String
Dim LastDayOfYear As String
Dim i As Integer
Dim PTOHours As Integer
Dim UPTOHours As Integer
Dim EmployeePTO As Integer
Dim EmployeeUPTO As Integer
Dim YearsofService As Integer
Dim HireMonth As Integer
Dim HireDay As Integer
Dim TweleveHourMonths As Integer
Dim MonthsofService As Integer
Dim FivePlusHourMonths As Integer
Dim TenPlusHourMonths As Integer
Dim BeginningPTO As Integer
Dim AllocatedPTO As Integer
Dim AllocatedUPTO As Integer
Dim UsedUPTO As Integer
Dim UsedPTO As Integer
Dim ActiveDate As String
Dim PTOHolder As Single
Dim OveragePTO As Integer



On Error GoTo ProcessPayroll_ERROR


    FirstDateFullVac = CStr(Year(Now)) & "/01/31"
    FirstDateOfYear = CStr(Year(Now)) & "/01/01"
    LastDayOfYear = CStr(Year(Now)) & "/12/31"
    'FirstDateFullVac = "2018/01/31"
    'FirstDateOfYear = "2018/01/01"
    'LastDayOfYear = "2018/12/31"
    

    SQL = "Update Day_Hour_Employee  Set Payroll_Processed=1 where Pay_Date<='" + Format(m_EndDate, "yyyy/mm/dd") & "'and Pay_Date>='" + Format(FirstDateOfYear, "yyyy/mm/dd") + "'"
    m_ADOConnection.Execute SQL

    SQL = "Select * from employee where inactive=0 order by ID "
    'SQL = "Select * from employee where inactive=0 and badge='5575' order by ID "
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    SQL = "Select sum(pay_hours) UsedPTO,badge from day_hour_employee E,paycode P where P.PTO=1 and P.paycode=E.Paycode and E.Pay_Date<='" & Format(LastDayOfYear, "yyyy/mm/dd") & "' and e.Pay_Date>='" & Format(FirstDateOfYear, "yyyy/mm/dd") & " '  group by badge order by badge"
    Set PTOSumRecSet = New ADODB.Recordset
    PTOSumRecSet.CursorLocation = adUseClient
    PTOSumRecSet.Open SQL, m_ADOConnection, adOpenStatic, adLockReadOnly
    
    SQL = "Select sum(pay_hours) UsedUPTO,badge from day_hour_employee E,paycode P where P.UPTO=1 and P.paycode=E.Paycode and E.Pay_Date<='" & Format(LastDayOfYear, "yyyy/mm/dd") & "' and e.Pay_Date>='" & Format(FirstDateOfYear, "yyyy/mm/dd") & " ' group by badge order by badge"
    Set UPTOSumRecSet = New ADODB.Recordset
    UPTOSumRecSet.CursorLocation = adUseClient
    UPTOSumRecSet.Open SQL, m_ADOConnection, adOpenStatic, adLockReadOnly
    

    
    
    
    For i = 1 To m_EmployeeRecSet.RecordCount
    
        m_EmployeeRecSet.Move i - 1, 1
                                        
        ActiveDate = m_EmployeeRecSet!ActiveDate
                    
        MonthsofService = DateDiff("m", ActiveDate, LastDayOfYear)
        
        HireDay = Day(m_EmployeeRecSet!ActiveDate)
        
        MonthsofService = MonthsofService + 1
        
        
        '
        ' Set UPTO to default
        '
        UPTOHours = 24 * 60
        
        Select Case MonthsofService
        
            Case Is < 12 ' less than 1 year of service
            
                HireMonth = Month(m_EmployeeRecSet!ActiveDate)
                
                HireDay = Day(m_EmployeeRecSet!ActiveDate)
                

                Select Case HireMonth
                
                    Case 1 To 2
                        UPTOHours = 24 * 60
                
                    Case 3 To 4
                        UPTOHours = 20 * 60
                        
                    Case 5 To 6
                        UPTOHours = 16 * 60
                        
                    Case 7 To 8
                        UPTOHours = 12 * 60
                                            
                    Case 9
                        UPTOHours = 12 * 60
                        
                   Case 10 To 12
                        UPTOHours = 0
                   
                End Select
                
                
                If HireDay < 16 Then
                    HireMonth = HireMonth - 1
                End If
                

                 PTOHours = (12 - HireMonth) * 12 * 60
                
        
            Case 13 To 60  ' less than 5 years of service
            
                PTOHours = 144 * 60
                
                
            Case 61 To 120 ' 5 to 10 years of service
            
                FivePlusHourMonths = MonthsofService - 60
                            
                TweleveHourMonths = 12 - FivePlusHourMonths
                
                If TweleveHourMonths < 0 Then
                    TweleveHourMonths = 0
                End If
                
                FivePlusHourMonths = 12 - TweleveHourMonths
                
                PTOHolder = TweleveHourMonths * 12 * 60
                
                PTOHolder = PTOHolder + (FivePlusHourMonths * 13.33 * 60)
                
                PTOHours = PTOHolder + 0.05
                
                
             Case Is > 120 ' 10 years of service
            
                TenPlusHourMonths = MonthsofService - 120
                            
                FivePlusHourMonths = 12 - TenPlusHourMonths
                
                If FivePlusHourMonths < 0 Then
                    FivePlusHourMonths = 0
                End If
                
                TenPlusHourMonths = 12 - FivePlusHourMonths
                
                PTOHolder = FivePlusHourMonths * 13.33 * 60
                
                PTOHolder = PTOHolder + (TenPlusHourMonths * 16.67 * 60)
                
                PTOHours = PTOHolder + 0.05
                
          End Select
                
        
        
        '
        ' Round PTO
        '
        PTOHours = RoundTime(PTOHours)
        
        '
        ' Deduct Nonaccural
        '
        PTOHours = PTOHours - m_EmployeeRecSet!nonAccural
        
        
        
               
        '
        ' Add carry over hours / minus UPTO
        '
        BeginningPTO = PTOHours
        PTOHours = PTOHours + m_EmployeeRecSet!COPTO
        If PTOHours < (UPTOHours) Then
            UPTOHours = PTOHours
            AllocatedPTO = 0
            AllocatedUPTO = UPTOHours
        Else
            AllocatedPTO = PTOHours - UPTOHours
            AllocatedUPTO = UPTOHours
        End If
    
        '
        ' calculate the PTO hours
        '
                    
        PTOSumRecSet.Find "Badge='" & m_EmployeeRecSet!Badge & "'", 0, adSearchForward, 1
        
        
        '
        If Not PTOSumRecSet.EOF Then
            UsedPTO = PTOSumRecSet!UsedPTO
            EmployeePTO = AllocatedPTO - PTOSumRecSet!UsedPTO
        Else
            UsedPTO = 0
            EmployeePTO = AllocatedPTO
        End If
        
        '
        ' if PTO is negative subtract from UPTO
        '
        OveragePTO = 0
        If EmployeePTO < 0 Then
           OveragePTO = -EmployeePTO
           EmployeePTO = 0
        End If
        
        '
        ' calculate the UPTO hours
        '
        
        UPTOSumRecSet.Find "Badge='" & m_EmployeeRecSet!Badge & "'", 0, adSearchForward, 1

        If Not UPTOSumRecSet.EOF Then
            UsedUPTO = UPTOSumRecSet!UsedUPTO
            EmployeeUPTO = AllocatedUPTO - (UPTOSumRecSet!UsedUPTO + OveragePTO)
        Else
            UsedUPTO = 0
            EmployeeUPTO = AllocatedUPTO - OveragePTO
        End If
        
        
        If EmployeeUPTO < 0 Then
           EmployeeUPTO = 0
        End If
        
        EmployeeUPTO = EmployeeUPTO
        EmployeePTO = EmployeePTO
        
           
        m_ADOConnection.Execute "update employee set PTO=" & EmployeePTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        m_ADOConnection.Execute "update employee set BeginningPTO=" & BeginningPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        m_ADOConnection.Execute "update employee set UsedPTO=" & UsedPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        m_ADOConnection.Execute "update employee set AllocatedPTO=" & AllocatedPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        
        
        m_ADOConnection.Execute "insert into Vacation_Audit values('" + m_EmployeeRecSet!Badge + "'," + CStr(0) + "," + CStr(EmployeePTO) + ",'" + Format(Date, "yyyy/mm/dd") + "')"
        
        m_ADOConnection.Execute "update employee set UPTO=" & EmployeeUPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        m_ADOConnection.Execute "update employee set UsedUPTO=" & UsedUPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        m_ADOConnection.Execute "update employee set AllocatedUPTO=" & AllocatedUPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        
        m_ADOConnection.Execute "insert into Vacation_Audit values('" + m_EmployeeRecSet!Badge + "'," + CStr(0) + "," + CStr(EmployeePTO) + ",'" + Format(Date, "yyyy/mm/dd") + "')"
            
    Next i
    
    UPTOSumRecSet.Close
    PTOSumRecSet.Close
    m_EmployeeRecSet.Close

    DeductPTO = True
        
    Exit Function
    
ProcessPayroll_ERROR:

    MsgBox Error & "  Badge " & m_EmployeeRecSet!Badge
    DeductPTO = False
    Exit Function

End Function
Public Function CalculateCOPTO(PrevYear As Integer) As Boolean
Dim IntelliSync As Object
Dim SQL As String
Dim remaining_vac As Integer
Dim PTOSumRecSet As ADODB.Recordset
Dim UPTOSumRecSet As ADODB.Recordset
Dim VacSumRecSet As ADODB.Recordset
Dim FirstDateFullVac As String
Dim FirstDateOfYear As String
Dim LastYear As String
Dim LastDateOfYear As String
Dim i As Integer
Dim PTOHours As Integer
Dim UPTOHours As Integer
Dim EmployeePTO As Integer
Dim EmployeeUPTO As Integer
Dim YearsofService As Integer
Dim HireMonth As Integer
Dim HireDay As Integer
Dim TweleveHourMonths As Integer
Dim MonthsofService As Integer
Dim FivePlusHourMonths As Integer
Dim TenPlusHourMonths As Integer
Dim UsedUPTO As Integer
Dim UsedPTO As Integer
Dim ActiveDate As String

On Error GoTo ProcessPayroll_ERROR


    FirstDateFullVac = CStr(Year(Now)) & "/01/31"
    LastYear = DateAdd("yyyy", PrevYear, Now)
    FirstDateOfYear = CStr(Year(LastYear)) & "/01/01"
    LastDateOfYear = CStr(Year(LastYear)) & "/12/31"
        

    SQL = "Select * from employee where inactive=0 and id='331232' order by ID "
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
        
    SQL = "Select sum(pay_hours) UsedPTO,badge from day_hour_employee E,paycode P where P.PTO=1 and P.paycode=E.Paycode and E.Pay_Date<='" & Format(LastDateOfYear, "yyyy/mm/dd") & "' and e.Pay_Date>='" & Format(FirstDateOfYear, "yyyy/mm/dd") & " '  group by badge order by badge"
    Set PTOSumRecSet = New ADODB.Recordset
    PTOSumRecSet.CursorLocation = adUseClient
    PTOSumRecSet.Open SQL, m_ADOConnection, adOpenStatic, adLockReadOnly
    
    SQL = "Select sum(pay_hours) UsedUPTO,badge from day_hour_employee E,paycode P where P.UPTO=1 and P.paycode=E.Paycode and E.Pay_Date<='" & Format(LastDateOfYear, "yyyy/mm/dd") & "' and e.Pay_Date>='" & Format(FirstDateOfYear, "yyyy/mm/dd") & " ' group by badge order by badge"
    Set UPTOSumRecSet = New ADODB.Recordset
    UPTOSumRecSet.CursorLocation = adUseClient
    UPTOSumRecSet.Open SQL, m_ADOConnection, adOpenStatic, adLockReadOnly

    
    For i = 1 To m_EmployeeRecSet.RecordCount
    
        m_EmployeeRecSet.Move i - 1, 1
        
        ActiveDate = DateAdd("d", m_EmployeeRecSet!ActiveDateAdjustment, m_EmployeeRecSet!ActiveDate)
                    
        MonthsofService = DateDiff("m", ActiveDate, LastDateOfYear)
        
        If MonthsofService < 0 Then
            MonthsofService = 0
        End If

        Select Case MonthsofService
        
            Case 0
            
                PTOHours = 0
            
            Case 1 To 12 ' less than 1 year of service
            
                HireMonth = Month(m_EmployeeRecSet!ActiveDate)
                
                HireDay = Day(m_EmployeeRecSet!ActiveDate)
                
                If HireDay < 16 Then
                    HireMonth = HireMonth - 1
                End If
                
                PTOHours = (12 - HireMonth) * 12 * 60

        
            Case 13 To 60  ' less than 5 years of service
            
                PTOHours = 144 * 60
                
                
            Case 61 To 120 ' 5 to 10 years of service
            
                FivePlusHourMonths = MonthsofService - 60
                            
                TweleveHourMonths = 12 - FivePlusHourMonths
                
                If TweleveHourMonths < 0 Then
                    TweleveHourMonths = 0
                End If
                
                FivePlusHourMonths = 12 - TweleveHourMonths
                
                PTOHours = TweleveHourMonths * 12 * 60
                
                PTOHours = PTOHours + (FivePlusHourMonths * 13.33333 * 60)
                
                
             Case Is > 120 ' 10 years of service
            
                TenPlusHourMonths = MonthsofService - 120
                            
                FivePlusHourMonths = 12 - TenPlusHourMonths
                
                If FivePlusHourMonths < 0 Then
                    FivePlusHourMonths = 0
                End If
                
                TenPlusHourMonths = 12 - FivePlusHourMonths
                
                PTOHours = FivePlusHourMonths * 13.33 * 60
                
                PTOHours = PTOHours + (TenPlusHourMonths * 16.67 * 60)
               
                
          End Select
                
        '
        ' Deduct Nonaccural
        '
        Select Case PrevYear
        
            Case -1
            
                PTOHours = PTOHours - m_EmployeeRecSet!NonAccural1 ' 2016 non accural for 2017 COPTO
            
            Case -2
            
                PTOHours = PTOHours - m_EmployeeRecSet!NonAccural2 ' 2015 non accural for 2016 COPTO
            
            Case -3
            
                ' 2014 non accural for 2015 COPTO
            
        End Select
        
        
        ' Add COPTO
        
        Select Case PrevYear
        
            Case -1
            
                PTOHours = PTOHours + m_EmployeeRecSet!COPTO1 ' 2016 COPTO
                
                
            Case -2
            
                PTOHours = PTOHours + m_EmployeeRecSet!COPTO2 ' 2015 COPTO
                
        End Select
                
                        
    
        '
        ' calculate the PTO hours
        '
                    
        PTOSumRecSet.Find "Badge='" & m_EmployeeRecSet!Badge & "'", 0, adSearchForward, 1
        
        If Not PTOSumRecSet.EOF Then
            UsedPTO = PTOSumRecSet!UsedPTO
        Else
            UsedPTO = 0
            EmployeePTO = PTOHours
        End If
        
        If EmployeePTO < 0 Then
           EmployeePTO = 0
        End If
        
        '
        ' calculate the UPTO hours
        '
        
        UPTOSumRecSet.Find "Badge='" & m_EmployeeRecSet!Badge & "'", 0, adSearchForward, 1

        If Not UPTOSumRecSet.EOF Then
            UsedPTO = UsedPTO + UPTOSumRecSet!UsedUPTO
        End If
        
        EmployeePTO = PTOHours - UsedPTO
        
        If EmployeePTO < 0 Then
           EmployeePTO = 0
        End If
        
        If EmployeePTO > 2400 Then
            EmployeePTO = 2400
        End If
             
             
        Select Case PrevYear
        
        Case -1
        
            m_ADOConnection.Execute "update employee set COPTO=" & EmployeePTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
            m_ADOConnection.Execute "update employee set BeginningCOPTO=" & PTOHours & " where badge='" & m_EmployeeRecSet!Badge & "'"
            m_ADOConnection.Execute "update employee set UsedCOPTO=" & UsedPTO & " where badge='" & m_EmployeeRecSet!Badge & "'"

        
        Case -2
        
            m_ADOConnection.Execute "update employee set COPTO1=" & EmployeePTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        
        Case -3
        
            m_ADOConnection.Execute "update employee set COPTO2=" & EmployeePTO & " where badge='" & m_EmployeeRecSet!Badge & "'"
        
        End Select
                
           
    Next i ' next employee
    
    UPTOSumRecSet.Close
    PTOSumRecSet.Close
    m_EmployeeRecSet.Close
    
    
    CalculateCOPTO = True
        
    Exit Function
    
ProcessPayroll_ERROR:

    MsgBox Error & "  Badge " & m_EmployeeRecSet!Badge
    CalculateCOPTO = False
    Exit Function

End Function

Public Function DeductSick(m_StartDate As String, m_EndDate As String) As Boolean
Dim IntelliSync As Object
Dim SQL As String
Dim m_EmployeeVacRecSet As ADODB.Recordset
Dim SickSumRecSet As ADODB.Recordset
Dim remaining_vac As Integer

On Error GoTo ProcessPayroll_ERROR
    
    SQL = "Select sum(pay_hours),e.badge from day_hour_employee E where Paycode='SCK' "
    SQL = SQL & " and E.Pay_Date>='" + Format(m_StartDate, "yyyy/mm/dd") + "' and E.Pay_Date<='" + Format(m_EndDate, "yyyy/mm/dd") & "' "
    SQL = SQL & " and payroll_processed=0 group by e.badge order by e.badge"
    Set SickSumRecSet = New ADODB.Recordset
    SickSumRecSet.Open SQL, m_ADOConnection, adOpenStatic, adLockReadOnly
    
    If Not (SickSumRecSet.EOF And SickSumRecSet.BOF) Then
        
        SickSumRecSet.MoveFirst
        
        Do While Not SickSumRecSet.EOF
            
            m_ADOConnection.Execute "update employee set sick=sick-" & SickSumRecSet.Fields(0) & " where badge='" & SickSumRecSet!Badge & "'"
            SickSumRecSet.MoveNext
            
        Loop
                
    End If
        
    DeductSick = True
    Exit Function
    
ProcessPayroll_ERROR:

    MsgBox Error
    DeductSick = False
    
End Function
Public Function GenVacWhereClause(SumRecSet As ADODB.Recordset) As String
Dim badgeStr As String
Dim whereStr As String
Dim i As Integer

On Error GoTo LocalErr:
    
    '
    ' build where statment
    '
    
    badgeStr = "("
    
    Do While Not SumRecSet.EOF
        badgeStr = badgeStr + " Badge='" + SumRecSet!Badge + "'"
        badgeStr = badgeStr + " OR "
        SumRecSet.MoveNext
    Loop
    
    badgeStr = Left(badgeStr, Len(badgeStr) - 4) + ")"
    GenVacWhereClause = badgeStr
    
    
Exit Function

LocalErr:

    MsgBox Error

End Function


Public Function GenPayrollExport() As String
Dim SQLStr As String
Dim userType As Integer
Dim detailLines As String
Dim totalLine As String
Dim result As Boolean

    On Error GoTo GenPayrollExport_ERROR
    
    '
    'Open PAYPERIOD Rec Set
    '
    OpenPayPeriodRecSet
    
    frmPayrollExport.PayPeriodRecSet = m_PayPeriodRecSet

    frmPayrollExport.ADOConnection = m_ADOConnection
    frmPayrollExport.ucExportWiz1.StartProc
    frmPayrollExport.Show 1
    Screen.MousePointer = 13
    DoEvents
    
    m_StartDate = frmPayrollExport.StartDate
    m_EndDate = frmPayrollExport.EndDate
    m_BadgeWhereClause = frmPayrollExport.BadgeWhereClause
    
    If Not frmPayrollExport.UserSet Then
        Screen.MousePointer = 0
        Unload frmPayrollExport
        Exit Function
    End If
    
    Select Case frmPayrollExport.Hourly
    
    Case 0
        result = BuildExportLines(detailLines)
    Case 1
        result = BuildExportLinesContractors_3(detailLines)
    Case 2
        result = BuildExportLinesExcel(detailLines)
    
    End Select
    
    GenPayrollExport = detailLines
 
    Screen.MousePointer = 0
    
    Unload frmPayrollExport
    
    Exit Function
    
GenPayrollExport_ERROR:


    MsgBox "Intellisync Error:" & Error
    GenPayrollExport = Error
    
    
End Function
Public Function BuildExportLinesExcel(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim CompanyRecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim Cutoff15 As Integer
Dim Cutoff20 As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim OTHours As Single
Dim DTime As Single
Dim PayDate As String
Dim DayOfWeek As Integer
Dim SiemensExport As cSiemensExport
Dim WeekSum As Integer
Dim AvailableHours As Integer
Dim UsedDT As Integer
Dim TempOTTime As Integer
Dim TempDTime As Integer
Dim Week As Integer
Dim InsertStr As String
Dim ShiftType As Integer
Dim ShiftNo As Integer
Dim HolidayDTime As Integer
Dim HolidayOTTime As Integer
Dim TempHolidayDT As Integer
Dim TempHolidayOT As Integer
Dim Reg_Hours As Single
Dim Grouped_Hours As Single
Dim Brv_Hours As Single
Dim Jur_Hours As Single
Dim Hol_Hours As Single
Dim PTO_Hours As Single


    BuildExportLinesExcel = True
    On Error GoTo BuildExportLinesExcel_ERROR
    
    detailLine = "Work Day ID" & "," & "Period End Date" & "," & "Reg" & "," & "OVT" & "," & "DBL" & "," & "SF2" & "," & "NTO" & "," & "NTD" & "," & "PTO" & "," & "BRV" & "," & "JUR" & "," & "HOL" & Chr(13) & Chr(10)
       
    weekNumber = Trim(GetSetting("SWTA", "Settings", "5", ""))
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set SiemensExport = New cSiemensExport
    OpenConfigDynaset
    OpenDynasetHolidays

    
    SQL$ = "Select * from Company"
    Set CompanyRecSet = New ADODB.Recordset
    CompanyRecSet.CursorLocation = adUseClient
    CompanyRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    Select Case Trim(CompanyRecSet!Name)
    
        Case "Siemens - Hutch"
            SQL$ = "Select * from employee where Dept_ID='Hour' and inactive=0 order by ID"
            
        Case Else
            SQL$ = "Select * from employee where Dept_ID='1' and inactive=0 order by ID"
            'SQL$ = "Select * from employee where Dept_ID='1' and inactive=0 and Badge=795 order by ID"
            
    End Select
    

    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    If m_EmployeeRecSet.RecordCount = 0 Then
        MsgBox "No data found"
        Exit Function
    End If
    
    Set m_EmployeePayItems = New Collection
    frmMain.pbTask.Value = 0
    frmMain.pbTask.Max = m_EmployeeRecSet.RecordCount
        
    With m_EmployeeRecSet
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
        
                frmMain.pbTask.Value = frmMain.pbTask.Value + 1
                    
                Set tempEmployeePay = New cEmployeePay
                tempEmployeePay.Badge = !Badge
                tempEmployeePay.FirstName = Trim(!FirstName)
                tempEmployeePay.Lastname = Trim(!Lastname)
                tempEmployeePay.SS = !ID
                m_EmployeePayItems.Add tempEmployeePay
                SS$ = Trim(!ID)
                Precode$ = Right(Trim(!Employee_Class), 1)
                
                If Left(Trim(!Employee_Class), 2) = "12" Then
                    ShiftType = 2
                Else
                    ShiftType = 1
                End If
                                                
                If Right(Trim(!Employee_Class), 1) <> "1" Then
                    ShiftNo = 2
                Else
                    ShiftNo = 1
                End If
                
                               
                SQL$ = Me.GenSQL(tempEmployeePay.Badge)
                Set tempTARecSet = New ADODB.Recordset
                tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
                
                Debug.Print "Record Count: " & tempTARecSet.RecordCount
                
                HolidayDTime = 0
                HolidayOTTime = 0
                Reg_Hours = 0
                Grouped_Hours = 0
                Brv_Hours = 0
                Jur_Hours = 0
                Hol_Hours = 0
                PTO_Hours = 0
                
                Debug.Print "Badge: " & m_EmployeeRecSet!Badge
                
                If Not (tempTARecSet.BOF And tempTARecSet.EOF) Then
                
                    tempTARecSet.MoveFirst
                    
                    Do While Not tempTARecSet.EOF
                        Debug.Print "Pay code: " & tempTARecSet!PayCode + "  " + CStr(tempTARecSet!Pay_Hours / 60)
                        PayDate = tempTARecSet!Pay_Date
                        PayCode = tempTARecSet!PayCode
                        If Trim(PayCode) = "PPL" Or Trim(PayCode) = "ELP" Or Trim(PayCode) = "FCL" Or Trim(PayCode) = "VTO" Then
                            PayCode = m_Reg
                        End If
                        tempEmployeePay.AddTime tempTARecSet!Pay_Hours, Trim(PayCode), PayDate, tempTARecSet!Count_Towards_Overtime
                        tempTARecSet.MoveNext
                    Loop
                    
                    tempHourHolder = 0
                    
                    For Each tempBucket In tempEmployeePay.TotalBuckets
                    
                        Select Case Trim(tempBucket.Code)
                        
                        Case "REG"
                        
                            Reg_Hours = Reg_Hours + tempBucket.Value
                                                                                  
                        Case "PTN"
                        
                            PTO_Hours = PTO_Hours + tempBucket.Value
                            
                        Case "HOL"
                        
                            Hol_Hours = Hol_Hours + tempBucket.Value
                            
                        Case "JUR"
                        
                            Jur_Hours = Jur_Hours + tempBucket.Value
                            
                        Case "BRV"
                        
                            Brv_Hours = Brv_Hours + tempBucket.Value
                            
                                                  
                        End Select
                        
                        Grouped_Hours = Grouped_Hours + tempBucket.Value
                        
                        
                            Debug.Print "DailyPayBuckets Pay code: " & tempBucket.Code + "  " + CStr(tempBucket.Value / 60)
                                           
                    Next tempBucket
                    
                    Debug.Print "Reg_Hours" & Reg_Hours
                    Debug.Print "PTO_Hours" & PTO_Hours
                    
                    
                    '
                    ' calculate dt/ot
                    '
                    DTime = 0
                    OTHours = 0
                    WeekSum = 0
                    UsedDT = 0
                    TempHolidayDT = 0
                    HolidayDTime = 0
                    HolidayOTTime = 0
                    TempHolidayOT = 0
                    '
                    ' check each pay bucket that contains hours for daliy ot
                    '
                    For Each tempBucket In tempEmployeePay.DailyPayBuckets
                    
                    Debug.Print "DailyPayBuckets Pay code: " & tempBucket.Code + "  " + CStr(tempBucket.Value / 60)
                    
                        If IsHoliday(tempBucket.PayDate) = False Then
                                WeekSum = WeekSum + tempBucket.Value
                        End If
                    
                        
                        DayOfWeek = Weekday(tempBucket.PayDate)
                    
                        Select Case ShiftType
                                                       
                            Case 1
                            
                            Select Case DayOfWeek
                                                   
                                Case 2, 3, 4, 5, 6, 7  ' Monday-Sunday
                                
                                    If tempBucket.Value > (12 * 60) Then
                                        DTime = DTime + tempBucket.Value - (12 * 60)
                                    End If
                                    
                                Case 1
                                
                                    DTime = DTime + tempBucket.Value
                                    
                            End Select
                            
                            
                            Case 2
                            
                                If tempBucket.Value > (12 * 60) Then
                                    DTime = DTime + tempBucket.Value - (12 * 60)
                                End If
                    
                        End Select
                        
                        
                        If IsHoliday(tempBucket.PayDate) Then
                        
                                TempHolidayDT = tempBucket.Value - (12 * 60)
                                
                                If TempHolidayDT < 0 Then
                                    TempHolidayDT = 0
                                End If
                                
                                TempHolidayOT = tempBucket.Value - TempHolidayDT
                        
                                If tempBucket.Value > (12 * 60) Then
                                    HolidayDTime = HolidayDTime + TempHolidayDT
                                End If
                        
                                HolidayOTTime = HolidayOTTime + TempHolidayOT
                        
                        End If
                                                
                    Next tempBucket
                                            
                    AvailableHours = WeekSum - (40 * 60)
                    
                    If AvailableHours > 0 Then
                    
                        
                        If DTime > AvailableHours Then
                            OTHours = 0
                            DTime = AvailableHours
                        Else
                            OTHours = AvailableHours - DTime
                        End If
                        
                        OTHours = OTHours - HolidayOTTime
                        DTime = DTime - HolidayDTime
                                                    
                        If OTHours < 0 Then
                            OTHours = 0
                        End If
                        
                        If DTime < 0 Then
                            DTime = 0
                        End If
                        
                    Else
                        DTime = 0
                        OTHours = 0
                    End If
                        
                    DTime = DTime + HolidayDTime
                    OTHours = OTHours + HolidayOTTime
                    
                    Reg_Hours = Reg_Hours - (DTime + OTHours)
                        
                    If Grouped_Hours > (40 * 60) Then
                        Grouped_Hours = (40 * 60)
                    End If
                    
                   
                    Debug.Print "PTO_Hours" & PTO_Hours
                                      
                     ' @@ change back to ID
                    detailLine = detailLine & SiemensExport.FormatExcelLine(tempEmployeePay.SS, Reg_Hours, Grouped_Hours, Brv_Hours, Jur_Hours, Hol_Hours, PTO_Hours, DTime, OTHours, ShiftNo, m_EndDate)
                                                                                                            
                End If
                        
            .MoveNext

        Loop
        
        detailLine = detailLine
        
    End With
               
    BuildExportLinesExcel = True

    Exit Function
    
BuildExportLinesExcel_ERROR:

    MsgBox Error
    BuildExportLinesExcel = False

End Function



Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property
Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property
Public Function BuildExportLinesxx(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim CompanyRecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim Cutoff15 As Integer
Dim Cutoff20 As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim OTHours As Integer
Dim DTime As Integer
Dim PayDate As String
Dim DayOfWeek As Integer
Dim SiemensExport As cSiemensExport
Dim WeekSum As Integer
Dim AvailableHours As Integer
Dim UsedDT As Integer
Dim TempOTTime As Integer
Dim TempDTime As Integer
Dim Week As Integer
Dim InsertStr As String
Dim ShiftType As Integer
Dim HolidayDTime As Integer
Dim HolidayOTTime As Integer
Dim TempHolidayDT As Integer
Dim TempHolidayOT As Integer


    'BuildExportLines = True
    On Error GoTo BuildExportLines_ERROR
    
    detailLine = ""
    
    weekNumber = Trim(GetSetting("SWTA", "Settings", "5", ""))
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set SiemensExport = New cSiemensExport
    OpenConfigDynaset
    OpenDynasetHolidays

    
    detailLine = SiemensExport.BuildHeader & Chr(13) & Chr(10)
    
    SQL$ = "Select * from Company"
    Set CompanyRecSet = New ADODB.Recordset
    CompanyRecSet.CursorLocation = adUseClient
    CompanyRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    Select Case Trim(CompanyRecSet!Name)
    
        Case "Siemens - Hutch"
            SQL$ = "Select * from employee where Dept_ID='Hour' and inactive=0 order by ID"

            
        Case Else
            SQL$ = "Select * from employee where Dept_ID='1' and inactive=0 order by ID"
            
    End Select
            
    
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    If m_EmployeeRecSet.RecordCount = 0 Then
        MsgBox "No data found"
        Exit Function
    End If
    
    Set m_EmployeePayItems = New Collection
    frmMain.pbTask.Value = 0
    frmMain.pbTask.Max = m_EmployeeRecSet.RecordCount
        
    With m_EmployeeRecSet
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
        
                frmMain.pbTask.Value = frmMain.pbTask.Value + 1
                    
                Set tempEmployeePay = New cEmployeePay
                tempEmployeePay.Badge = !Badge
                tempEmployeePay.FirstName = Trim(!FirstName)
                tempEmployeePay.Lastname = Trim(!Lastname)
                tempEmployeePay.SS = !ID
                m_EmployeePayItems.Add tempEmployeePay
                SS$ = Trim(!ID)
                
                
                Precode$ = Right(Trim(!Employee_Class), 1)
                
                Select Case Precode$
                Case "1"
                    Precode$ = "SEITV001"
                Case "2"
                    Precode$ = "SEITV002"
                Case "3"
                    Precode$ = "SEITV003"
                Case "4"
                    Precode$ = "SEITV004"

                End Select
                
                  
                
                If Left(Trim(!Employee_Class), 2) = "12" Then
                    ShiftType = 12
                Else
                    ShiftType = 8
                End If
                
                
                SQL$ = Me.GenSQL(!Badge)
                Set tempTARecSet = New ADODB.Recordset
                tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
                
                HolidayDTime = 0
                HolidayOTTime = 0
                
                If Not (tempTARecSet.BOF And tempTARecSet.EOF) Then
                
                    tempTARecSet.MoveFirst
                                    
                    Do While Not tempTARecSet.EOF
                    
                        Debug.Print tempTARecSet!ID, tempTARecSet!Pay_Date, tempTARecSet!PayCode, m_EmployeeRecSet!Badge
                    
                        PayDate = tempTARecSet!Pay_Date
                        PayCode = tempTARecSet!PayCode
                        If Trim(PayCode) = "PPL" Or Trim(PayCode) Or Trim(PayCode) = "4" Then
                            PayCode = m_Reg
                        End If
                        
                        If Trim(PayCode) = "7" Then
                            PayCode = m_Vac
                        End If
                        
                        tempEmployeePay.AddTime tempTARecSet!Pay_Hours, Trim(PayCode), PayDate, tempTARecSet!Count_Towards_Overtime
                        tempTARecSet.MoveNext
                    Loop
                    
                    tempHourHolder = 0
                    
                    For Each tempBucket In tempEmployeePay.TotalBuckets
                    
                        If tempBucket.Value <> 0 Then
                            tempHourHolder = tempHourHolder + tempBucket.Value
                            tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, Trim(tempBucket.Code), Precode$, tempBucket.Value / 60, 0)
                            detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                       End If
                    
                    Next                                     '
                    ' calculate dt/ot
                    '
                    DTime = 0
                    OTHours = 0
                    WeekSum = 0
                    UsedDT = 0
                    TempHolidayDT = 0
                    HolidayDTime = 0
                    HolidayOTTime = 0
                    TempHolidayOT = 0
                    '
                    ' check each pay bucket that contains hours for daliy ot
                    '
                    For Each tempBucket In tempEmployeePay.DailyPayBuckets
                    
                        If IsHoliday(tempBucket.PayDate) = False Then
                                WeekSum = WeekSum + tempBucket.Value
                        End If
                    
                        
                        DayOfWeek = Weekday(tempBucket.PayDate)
                    
                        Select Case ShiftType
                                                       
                            Case 8
                            
                            Select Case DayOfWeek
                                                   
                                Case 2, 3, 4, 5, 6, 7  ' Monday-Sunday
                                
                                    If tempBucket.Value > (12 * 60) Then
                                        DTime = DTime + tempBucket.Value - (12 * 60)
                                    End If
                                    
                                Case 1
                                
                                    DTime = DTime + tempBucket.Value
                                    
                            End Select
                            
                            
                            Case 12
                            
                                If tempBucket.Value > (12 * 60) Then
                                    DTime = DTime + tempBucket.Value - (12 * 60)
                                End If
                    
                        End Select
                        
                        
                        If IsHoliday(tempBucket.PayDate) Then
                        
                                TempHolidayDT = tempBucket.Value - (12 * 60)
                                
                                If TempHolidayDT < 0 Then
                                    TempHolidayDT = 0
                                End If
                                
                                TempHolidayOT = tempBucket.Value - TempHolidayDT
                        
                                If tempBucket.Value > (12 * 60) Then
                                    HolidayDTime = HolidayDTime + TempHolidayDT
                                End If
                        
                                HolidayOTTime = HolidayOTTime + TempHolidayOT
                        
                        End If
                                                
                    Next tempBucket
                                            
                    'AvailableHours = WeekSum - ((40 * 60) + HolidayOTTime + HolidayDTime)
                    AvailableHours = WeekSum - (40 * 60)
                    
                    If AvailableHours > 0 Then
                    
                        
                        If DTime > AvailableHours Then
                            OTHours = 0
                            DTime = AvailableHours
                        Else
                            OTHours = AvailableHours - DTime
                        End If
                        
                        OTHours = OTHours - HolidayOTTime
                        DTime = DTime - HolidayDTime
                                                    
                        If OTHours < 0 Then
                            OTHours = 0
                        End If
                        
                        If DTime < 0 Then
                            DTime = 0
                        End If
                        
                    Else
                        DTime = 0
                        OTHours = 0
                    End If
                        
                    DTime = DTime + HolidayDTime
                    OTHours = OTHours + HolidayOTTime
                    
                                   
                    If DTime <> 0 Then
                        tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, m_Dou, Precode$, DTime / 60, 0)
                        detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                        InsertStr = "Insert into post_process_payroll Values('" + Trim(Format(m_EndDate, "yyyy/mm/dd")) + "','" + Trim(SS$) + "','" + m_Dou + "'," + Format(DTime / 60, "000.00") + ",'" & m_EmployeeRecSet!Dept_ID & "','dft',2)"
                        m_ADOConnection.Execute InsertStr
                    End If
                    

                    If OTHours <> 0 Then
                        tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, m_OT, Precode$, OTHours / 60, 0)
                        detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                        InsertStr = "Insert into post_process_payroll Values('" + Trim(Format(m_EndDate, "yyyy/mm/dd")) + "','" + Trim(SS$) + "','" + m_OT + "'," + Format(OTHours / 60, "000.00") + ",'" & m_EmployeeRecSet!Dept_ID & "','dft',2)"
                        m_ADOConnection.Execute InsertStr
                    End If
                        
                    
                                                                  
                End If
                        
            .MoveNext

        Loop
        
        detailLine = detailLine + SiemensExport.FormatTrailerLine(m_EndDate) + Chr(13) + Chr(10)
        
    End With
                
    'BuildExportLines = True

    Exit Function
    
BuildExportLines_ERROR:

    MsgBox Error
    'BuildExportLines = False

End Function

Public Function BuildExportLines(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim Cutoff15 As Integer
Dim Cutoff20 As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim SiemensExport As cSiemensExport

    BuildExportLines = True
    On Error GoTo BuildExportLines_ERROR

    detailLine = ""
    
    weekNumber = Trim(GetSetting("SWTA", "Settings", "5", ""))
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set SiemensExport = New cSiemensExport
    
    detailLine = SiemensExport.BuildHeader & Chr(13) & Chr(10)
    
    SQL$ = "Select * from employee where dept_ID='1' order by ID"
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    SQL$ = "Select * from paycode"
    Set m_PayCodesRecSet = New ADODB.Recordset
    m_PayCodesRecSet.CursorLocation = adUseClient
    m_PayCodesRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic

    SQL$ = "Select * from rulesets"
    Set m_RulesetsRecSet = New ADODB.Recordset
    m_RulesetsRecSet.CursorLocation = adUseClient
    m_RulesetsRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic

    With m_EmployeeRecSet
        .MoveFirst
        

        Do While Not m_EmployeeRecSet.EOF
                
            
                sect = "1"
            
                Set tempEmployeePay = New cEmployeePay
                Set Buckets = New Collection
                CreateBuckets Buckets
                tempEmployeePay.PayBuckets = Buckets
                tempEmployeePay.Badge = !Badge
                tempEmployeePay.FirstName = Trim(!FirstName)
                tempEmployeePay.Lastname = Trim(!Lastname)
                
                sect = "2"
                
                                
                tempEmployeePay.SS = !ID
                m_EmployeePayItems.Add tempEmployeePay
                
                SS$ = Trim(!ID)
                
                sect = "4.0"
                
                Precode$ = Right(Trim(!Employee_Class), 1)
                
                Select Case Precode$
                
                Case "1"
                    Precode$ = "SEITV001"
                Case "2"
                    Precode$ = "SEITV002"
                Case "3"
                    Precode$ = "SEITV003"
                Case "4"
                    Precode$ = "SEITV004"

                End Select
                
                sect = "4.1"
                
                GetOverTimeInfo !Employee_Class, Cutoff15, Cutoff20
                
                sect = "5"
        
                SQL$ = Me.GenSQL(!Badge)
                Set tempTARecSet = New ADODB.Recordset
                tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
                
                
                sect = "6"
                
                If Not (tempTARecSet.BOF And tempTARecSet.EOF) Then
                
                    tempTARecSet.MoveFirst
                    
                    Do While Not tempTARecSet.EOF
                    
                        
                        If Trim(tempTARecSet!PayCode) <> m_Reg _
                             And Trim(tempTARecSet!PayCode) <> m_Jury _
                             And Trim(tempTARecSet!PayCode) <> m_Mil _
                             And Trim(tempTARecSet!PayCode) <> m_Brv _
                             And Trim(tempTARecSet!PayCode) <> m_Sick _
                             And Trim(tempTARecSet!PayCode) <> m_Hol _
                             And Trim(tempTARecSet!PayCode) <> m_Vac _
                        Then
                            PayCode = m_Reg
                        Else
                            PayCode = Trim(tempTARecSet!PayCode)
                        End If
                        
                        Set tempBucket = Buckets.item(PayCode)
                        tempBucket.AddTime tempTARecSet!Pay_Hours
                        tempTARecSet.MoveNext
                        
                    Loop
                    
                sect = "7"
                
                    '
                    ' Get total overtime hours
                    '
                    For Each tempBucket In Buckets
                        Select Case Trim(tempBucket.Code)
                                
                            Case m_Reg, m_Jury, m_Mil, m_Brv, m_Sick, m_Hol, m_Vac
                                tempHourHolder = tempHourHolder + tempBucket.Value
                                
                        End Select
                        
                    Next
                    
                    '
                    ' set ot and dt
                    '
                    
                    temp20 = 0
                    temp15 = 0
                    
                    If tempHourHolder > Cutoff20 Then
                        temp20 = tempHourHolder - Cutoff20
                        tempHourHolder = tempHourHolder - temp20
                    End If
                    
                    If tempHourHolder > Cutoff15 Then
                        temp15 = tempHourHolder - Cutoff15
                    End If
                                        
                
                    For Each tempBucket In Buckets
                        If tempBucket.Value <> 0 Then
                            
                            Select Case Trim(tempBucket.Code)
                            
                                Case m_Reg, m_Jury, m_Mil, m_Brv, m_Sick, m_Hol, m_Vac
                                                                
                                    If Trim(tempBucket.Code) <> m_Reg Then
                                    
                                        tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, Trim(tempBucket.Code), Precode$, tempBucket.Value / 60, 0)
                                        'tempLine = SS$ + SentDate + "081" + Trim(tempBucket.Code) + weekNumber + Space(1) + Precode$ + Space(30 - Len(Format(tempBucket.Value / 60, "##0.00"))) + CStr(Format(tempBucket.Value / 60, "##0.00"))
                                        detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                                    Else
                                        tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, Trim(tempBucket.Code), Precode$, (tempBucket.Value - (temp20 + temp15)) / 60, 0)
                                        'tempLine = SS$ + SentDate + "081" + Trim(tempBucket.Code) + weekNumber + Space(1) + Precode$ + Space(30 - Len(Format((tempBucket.Value - (temp20 + temp15)) / 60, "##0.00"))) + CStr(Format((tempBucket.Value - (temp20 + temp15)) / 60, "##0.00"))
                                        detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                                    End If
                                                                                     
                            End Select
                            
                       End If
                    
                    Next
                    
                    sect = "8"

                    If temp20 > 0 Then
                        tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, "1767", Precode$, temp20 / 60, 0)
                        'tempLine = SS$ + SentDate + "081" + "PM2" + weekNumber + Space(1) + Precode$ + Space(30 - Len(Format(temp20 / 60, "##0.00"))) + CStr(Format(temp20 / 60, "##0.00"))
                        detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                    End If
                    
                    sect = "9"

                    If temp15 > 0 Then
                        tempLine = SiemensExport.FormatDetailLine(SS$, m_StartDate, m_EndDate, "1750", Precode$, temp15 / 60, 0)
                        'tempLine = SS$ + SentDate + "081" + "PRM" + weekNumber + Space(1) + Precode$ + Space(30 - Len(Format(temp15 / 60, "##0.00"))) + CStr(Format(temp15 / 60, "##0.00"))
                        detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                    End If

                    tempHourHolder = 0

                    sect = "10"
                    
                End If
                        
            .MoveNext

        
        Loop
        
        detailLine = detailLine + SiemensExport.FormatTrailerLine(m_EndDate) + Chr(13) + Chr(10)
        
        SiemensExport.GenFileName (m_EndDate)
        
    End With
            
    BuildExportLines = True

    Exit Function
    
BuildExportLines_ERROR:

    MsgBox "Section=" + sect$ + "   SS#=" + SS$
    BuildExportLines = False

End Function

Public Function BuildExportLinesContractors(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim CompanyRecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim Cutoff15 As Integer
Dim Cutoff20 As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim DTime As Integer
Dim PayDate As String
Dim DayOfWeek As Integer
Dim SiemensExport As cSiemensExport
Dim RemainingOTHours As Integer
Dim STLine As String
Dim OTLine As String
Dim DTLine As String
Dim LineHeader As String
Dim STHours As Integer
Dim OTHours As Integer
Dim DayIndex As Integer
Dim R As Integer
Dim STDay(7) As Integer
Dim OTDay(7) As Integer
Dim DTDay(7) As Integer
Dim ShowSTLine As Boolean
Dim ShowOTLine As Boolean
Dim ShowDTLine As Boolean
Dim WeekSum As Integer



    BuildExportLinesContractors = True
    On Error GoTo BuildExportLinesContractors_ERROR

    detailLine = ""
    
    weekNumber = Trim(GetSetting("SWTA", "Settings", "5", ""))
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set SiemensExport = New cSiemensExport
    
    detailLine = detailLine + "Type=Timesheet" + Chr(13) + Chr(10)
    detailLine = detailLine + "Transaction=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Approval Required=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Messaging Required=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Language=English-United States" + Chr(13) + Chr(10)
    detailLine = detailLine + "Date Format=MM/DD/YYYY" + Chr(13) + Chr(10)
    detailLine = detailLine + "Submit=True" + Chr(13) + Chr(10)
    detailLine = detailLine + "Buyer=SIMN" + Chr(13) + Chr(10)
    detailLine = detailLine + "Comments=" + Chr(13) + Chr(10)
    detailLine = detailLine + "  " + Chr(13) + Chr(10)
    detailLine = detailLine + "JOB_SEEKER_ID,LAST_NAME,FIRST_NAME,DATE,COST_CENTER_CODE,TASK_CODE,RATE_CATEGORY_CODE,UOM,MON_hrs,TUE_hrs,WED_hrs,THU_hrs,FRI_hrs,SAT_hrs,SUN_hrs" + Chr(13) + Chr(10)

    
    
    ' SQL$ = "Select * from employee where inactive=0 and badge='5149'order by ID"
    SQL$ = "Select E.*,CC.Description from employee E inner join Cost_Center CC on E.CostCenter_ID=CC.ID where inactive=0 order by ID"
            
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    If m_EmployeeRecSet.RecordCount = 0 Then
        MsgBox "No data found"
        Exit Function
    End If

    With m_EmployeeRecSet
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
        
            
                Set tempEmployeePay = New cEmployeePay
                tempEmployeePay.Badge = !Badge
                tempEmployeePay.FirstName = Trim(!FirstName)
                tempEmployeePay.Lastname = Trim(!Lastname)
                tempEmployeePay.SS = !ID
                m_EmployeePayItems.Add tempEmployeePay
                SS$ = Trim(!ID)
                Precode$ = Right(Trim(!Employee_Class), 1)
                LineHeader = m_EmployeeRecSet!ID & "," & Trim(m_EmployeeRecSet!Lastname) & "," & Trim(m_EmployeeRecSet!FirstName) & ","
                LineHeader = LineHeader & Format(m_StartDate, "mm/dd/yyyy") & "," & m_EmployeeRecSet!Description & ",* Hours Worked"
        
                SQL$ = Me.GenContractorSQL(!Badge)
                Set tempTARecSet = New ADODB.Recordset
                tempTARecSet.CursorLocation = adUseClient
                tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
                
                For i = 1 To 7
                
                    STDay(i) = 0
                    OTDay(i) = 0
                    DTDay(i) = 0
                    
                Next i
                
                tempHourHolder = 0
                RemainingOTHours = (40 * 60)
                WeekSum = 0
                
                ShowSTLine = False
                ShowOTLine = False
                ShowDTLine = False
                
                
                
                For R = 1 To tempTARecSet.RecordCount
                
                    tempTARecSet.Move R - 1, 1
                    
                    WeekSum = WeekSum + tempTARecSet!Pay_Hours
                    
                '
                ' Next Pay record
                '
                Next R
                
                OTHours = WeekSum - (40 * 60)

                
                For R = 1 To tempTARecSet.RecordCount
                
                    tempTARecSet.Move R - 1, 1
                    
                    WeekSum = WeekSum + tempTARecSet!Pay_Hours
                    
                    DayOfWeek = Weekday(tempTARecSet!Pay_Date)
                    STHours = 0
                    OTHours = 0

                    If tempTARecSet!Pay_Hours <> 0 Then
                                        
                        If RemainingOTHours > tempTARecSet!Pay_Hours Then
                            STHours = tempTARecSet!Pay_Hours
                            ShowSTLine = True
                        Else
                            STHours = RemainingOTHours
                            OTHours = tempTARecSet!Pay_Hours - STHours
                            ShowOTLine = True
                        End If
                        
                        tempHourHolder = tempHourHolder + tempTARecSet!Pay_Hours
                        RemainingOTHours = (40 * 60) - tempHourHolder
                        
                        If RemainingOTHours < 0 Then '
                            RemainingOTHours = 0
                        End If
                                                
                   End If
                            
                                               
                    Select Case DayOfWeek
                                                   
                        Case 2, 3, 4, 5, 6, 7 ' Monday-Saturday
                        
                            DayIndex = DayOfWeek - 1
                        
                            STDay(DayIndex) = STDay(DayIndex) + STHours
                            OTDay(DayIndex) = OTDay(DayIndex) + OTHours
                            
                            If STDay(DayIndex) + OTDay(DayIndex) > (12 * 60) Then
                                DTDay(DayIndex) = (STDay(DayIndex) + OTDay(DayIndex)) - (12 * 60)
                                ShowDTLine = True
                                
                                If OTDay(DayIndex) > DTDay(DayIndex) Then
                                    OTDay(DayIndex) = OTDay(DayIndex) - DTDay(DayIndex)
                                Else
                                    OTDay(DayIndex) = 0
                                    STDay(DayIndex) = STDay(DayIndex) - (DTDay(DayIndex) - OTDay(DayIndex))
                                End If
                                
                            End If
                            
                        
                                                        
                        Case 1 ' Sunday
                        
                            DTDay(7) = STHours + OTHours
                            If DTDay(7) > 0 Then
                                ShowDTLine = True
                            End If
                                                                     
                    End Select
                    
                '
                ' Next Pay record
                '
                Next R
                    
                
                '
                ' Build ST Line
                '
                If ShowSTLine Then
                    tempLine = LineHeader & "," & "ST" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & STDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If
                
                '                    '
                ' Build OT Line
                '
                If ShowOTLine And WeekSum > (40 * 60) Then
                    tempLine = LineHeader & "," & "OT" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & OTDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If

                
                ' Build DT Line
                '
                If ShowDTLine And WeekSum > (40 * 60) Then
                    tempLine = LineHeader & "," & "DT" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & DTDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If
                        

            '
            ' Next employee
            '
                                                                    
            .MoveNext

        Loop
                
    End With
            
    BuildExportLinesContractors = True

    Exit Function
    
BuildExportLinesContractors_ERROR:

    MsgBox Error
    BuildExportLinesContractors = False

End Function

Public Function BuildExportLinesContractors_2(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim CompanyRecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim Cutoff15 As Integer
Dim Cutoff20 As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim DTime As Integer
Dim PayDate As String
Dim DayOfWeek As Integer
Dim SiemensExport As cSiemensExport
Dim AvailableOTHours As Integer
Dim AvailableDTHours As Integer
Dim AvailableRegHours As Integer
Dim STLine As String
Dim OTLine As String
Dim DTLine As String
Dim LineHeader As String
Dim STHours As Integer
Dim OTHours As Integer
Dim DayIndex As Integer
Dim R As Integer
Dim STDay(7) As Integer
Dim OTDay(7) As Integer
Dim DTDay(7) As Integer
Dim ShowSTLine As Boolean
Dim ShowOTLine As Boolean
Dim ShowDTLine As Boolean
Dim WeekSum As Integer
Dim AvailableHours As Integer



    BuildExportLinesContractors_2 = True
    On Error GoTo BuildExportLinesContractors_ERROR

    detailLine = ""
    
    sect = "1"
    
    weekNumber = Trim(GetSetting("SWTA", "Settings", "5", ""))
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set SiemensExport = New cSiemensExport
    
    detailLine = detailLine + "Type=Timesheet" + Chr(13) + Chr(10)
    detailLine = detailLine + "Transaction=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Approval Required=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Messaging Required=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Language=English-United States" + Chr(13) + Chr(10)
    detailLine = detailLine + "Date Format=MM/DD/YYYY" + Chr(13) + Chr(10)
    detailLine = detailLine + "Submit=True" + Chr(13) + Chr(10)
    detailLine = detailLine + "Buyer=SIMN" + Chr(13) + Chr(10)
    detailLine = detailLine + "Comments=" + Chr(13) + Chr(10)
    detailLine = detailLine + "  " + Chr(13) + Chr(10)
    detailLine = detailLine + "JOB_SEEKER_ID,LAST_NAME,FIRST_NAME,DATE,COST_CENTER_CODE,TASK_CODE,RATE_CATEGORY_CODE,UOM,MON_hrs,TUE_hrs,WED_hrs,THU_hrs,FRI_hrs,SAT_hrs,SUN_hrs" + Chr(13) + Chr(10)

    
    
    ' SQL$ = "Select * from employee where inactive=0 and badge='5080'order by ID"
    SQL$ = "Select E.*,CC.Description from employee E inner join Cost_Center CC on E.CostCenter_ID=CC.ID where inactive=0 order by ID"
            
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    sect = "2"
    
    
    If m_EmployeeRecSet.RecordCount = 0 Then
        MsgBox "No data found"
        Exit Function
    End If

    With m_EmployeeRecSet
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
        
                sect = "3"
                Set tempEmployeePay = New cEmployeePay
                tempEmployeePay.Badge = !Badge
                sect = "4"
                tempEmployeePay.FirstName = Trim(!FirstName)
                sect = "5"
                tempEmployeePay.Lastname = Trim(!Lastname)
                sect = "6"
                tempEmployeePay.SS = !ID
                sect = "7"
                m_EmployeePayItems.Add tempEmployeePay
                sect = "8"
                SS$ = Trim(!ID)
                sect = "9"
                Precode$ = Right(Trim(!Employee_Class), 1)
                sect = "10"
                LineHeader = m_EmployeeRecSet!ID & "," & Trim(m_EmployeeRecSet!Lastname) & "," & Trim(m_EmployeeRecSet!FirstName) & ","
                LineHeader = LineHeader & Format(m_StartDate, "mm/dd/yyyy") & "," & m_EmployeeRecSet!Description & ",* Hours Worked"
                sect = "11"
        
                SQL$ = Me.GenContractorSQL(!Badge)
                Set tempTARecSet = New ADODB.Recordset
                tempTARecSet.CursorLocation = adUseClient
                tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
                
                sect = "12"
                
                
                Do While Not tempTARecSet.EOF
                
                    sect = "13"
                    
                    PayDate = tempTARecSet!Pay_Date
                    
                    tempEmployeePay.AddTime tempTARecSet!Pay_Hours, "Reg", PayDate, 1
                    tempTARecSet.MoveNext
                    
                Loop
                
                DTime = 0
                
                '
                ' check each pay bucket that contains hours for daliy ot
                '
                sect = "14"
                For Each tempBucket In tempEmployeePay.PayBuckets
                
                    WeekSum = WeekSum + tempBucket.Value
                    DayOfWeek = Weekday(tempBucket.PayDate)
                                                   
                    Select Case DayOfWeek
                    
                        Case 1 ' Sunday
                        
                            DTime = DTime + tempBucket.Value
                        
                        Case 2, 3, 4, 5, 6, 7 ' Monday-Saturday
                        
                            If tempBucket.Value > (12 * 60) Then
                                DTime = DTime + tempBucket.Value - (12 * 60)
                            End If
                            
                    End Select
                                       
                                                                                     
                Next tempBucket
                
                sect = "15"
                    
                AvailableHours = WeekSum - (40 * 60)
                AvailableDTHours = 0
                AvailableOTHours = 0
                
                If AvailableHours < 0 Then
                    AvailableHours = 0
                End If
                
                If AvailableHours > 0 Then
                
                    If DTime > AvailableHours Then
                        OTHours = 0
                        AvailableDTHours = AvailableHours
                        AvailableOTHours = 0
                    Else
                        AvailableOTHours = AvailableHours - DTime
                        AvailableDTHours = DTime
                    End If
                    
                End If
                
                
                ' clear out holders
                For i = 1 To 7
                
                    STDay(i) = 0
                    OTDay(i) = 0
                    DTDay(i) = 0
                    
                Next i
                
                tempHourHolder = 0
                AvailableRegHours = (40 * 60)
                WeekSum = 0
                
                ShowSTLine = True
                ShowOTLine = False
                ShowDTLine = False
                
                sect = "16"
                '
                ' check each pay bucket that contains hours for daliy ot
                '
                For Each tempBucket In tempEmployeePay.PayBuckets
                
                    DayOfWeek = Weekday(tempBucket.PayDate)
                
                    Select Case DayOfWeek
                                                   
                        Case 2, 3, 4, 5, 6, 7 ' Monday-Saturday
                        
                            DayIndex = DayOfWeek - 1
                            
                            DTDay(DayIndex) = 0
                            
                            ' Calcualte DT hours
                                                    
                            If tempBucket.Value > (12 * 60) Then
                            
                                If AvailableDTHours > (tempBucket.Value - (12 * 60)) Then
                                    DTDay(DayIndex) = tempBucket.Value - (12 * 60)
                                Else
                                    DTDay(DayIndex) = AvailableDTHours
                                End If
                                
                                ShowDTLine = True
                                
                            End If
                            
                            ' Calcualte Reg hours
                                
                            AvailableDTHours = AvailableDTHours - DTDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - DTDay(DayIndex)
                            
                            If AvailableRegHours > tempBucket.Value Then
                                STDay(DayIndex) = tempBucket.Value
                            Else
                                STDay(DayIndex) = AvailableRegHours
                            End If
                            
                            AvailableRegHours = AvailableRegHours - STDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - STDay(DayIndex)
                            
                            OTDay(DayIndex) = tempBucket.Value
                            
                            If OTDay(DayIndex) > 0 Then
                                ShowOTLine = True
                            End If
                            
                                                                                       
                        Case 1 ' Sunday
                        
                            DayIndex = 7
                            
                            DTDay(DayIndex) = 0
                            
                            ' Calcualte DT hours
                                                    
                            If tempBucket.Value > 0 Then
                            
                                If AvailableDTHours > tempBucket.Value Then
                                    DTDay(DayIndex) = tempBucket.Value
                                Else
                                    DTDay(DayIndex) = AvailableDTHours
                                End If
                                
                                ShowDTLine = True
                                
                            End If
                            
                            ' Calcualte Reg hours
                                
                            AvailableDTHours = AvailableDTHours - DTDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - DTDay(DayIndex)
                            
                            If AvailableRegHours > tempBucket.Value Then
                                STDay(DayIndex) = tempBucket.Value
                            Else
                                STDay(DayIndex) = AvailableRegHours
                            End If
                            
                            AvailableRegHours = AvailableRegHours - STDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - STDay(DayIndex)
                            
                            OTDay(DayIndex) = tempBucket.Value
                            
                            If OTDay(DayIndex) > 0 Then
                                ShowOTLine = True
                            End If
                                                            
                            
                    End Select
                                                                                     
                Next tempBucket
                    
                
                '
                ' Build ST Line
                '
                If ShowSTLine Then
                    tempLine = LineHeader & "," & "ST" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & STDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If
                
                '                    '
                ' Build OT Line
                '
                If ShowOTLine Then
                    tempLine = LineHeader & "," & "OT" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & OTDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If

                
                ' Build DT Line
                '
                If ShowDTLine Then
                    tempLine = LineHeader & "," & "DT" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & DTDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If
                        

            '
            ' Next employee
            '
                                                                    
            .MoveNext

        Loop
                
    End With
            
    BuildExportLinesContractors_2 = True

    Exit Function
    
BuildExportLinesContractors_ERROR:

    MsgBox Error & " Section:" & sect
    BuildExportLinesContractors_2 = False

End Function

Public Function BuildExportLinesContractors_3(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim CompanyRecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim Cutoff15 As Integer
Dim Cutoff20 As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim DTime As Integer
Dim PayDate As String
Dim DayOfWeek As Integer
Dim SiemensExport As cSiemensExport
Dim AvailableOTHours As Integer
Dim AvailableDTHours As Integer
Dim AvailableRegHours As Integer
Dim STLine As String
Dim OTLine As String
Dim DTLine As String
Dim LineHeader As String
Dim STHours As Integer
Dim OTHours As Integer
Dim DayIndex As Integer
Dim R As Integer
Dim STDay(7) As Integer
Dim OTDay(7) As Integer
Dim DTDay(7) As Integer
Dim ShowSTLine As Boolean
Dim ShowOTLine As Boolean
Dim ShowDTLine As Boolean
Dim WeekSum As Integer
Dim AvailableHours As Integer
Dim ShiftType As Integer



    BuildExportLinesContractors_3 = True
    On Error GoTo BuildExportLinesContractors_ERROR

    detailLine = ""
    
    sect = "1"
    
    weekNumber = Trim(GetSetting("SWTA", "Settings", "5", ""))
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set SiemensExport = New cSiemensExport
    
    detailLine = detailLine + "Type=Timesheet" + Chr(13) + Chr(10)
    detailLine = detailLine + "Transaction=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Approval Required=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Messaging Required=False" + Chr(13) + Chr(10)
    detailLine = detailLine + "Language=English-United States" + Chr(13) + Chr(10)
    detailLine = detailLine + "Date Format=MM/DD/YYYY" + Chr(13) + Chr(10)
    detailLine = detailLine + "Submit=True" + Chr(13) + Chr(10)
    detailLine = detailLine + "Buyer=SIMN" + Chr(13) + Chr(10)
    detailLine = detailLine + "Comments=" + Chr(13) + Chr(10)
    detailLine = detailLine + "  " + Chr(13) + Chr(10)
    detailLine = detailLine + "JOB_SEEKER_ID,LAST_NAME,FIRST_NAME,DATE,COST_CENTER_CODE,TASK_CODE,RATE_CATEGORY_CODE,UOM,MON_hrs,TUE_hrs,WED_hrs,THU_hrs,FRI_hrs,SAT_hrs,SUN_hrs" + Chr(13) + Chr(10)

    
    
    ' SQL$ = "Select * from employee where inactive=0 and badge='5080'order by ID"
    SQL$ = "Select E.*,CC.Description from employee E inner join Cost_Center CC on E.CostCenter_ID=CC.ID where inactive=0 order by ID"
            
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    sect = "2"
    
    
    If m_EmployeeRecSet.RecordCount = 0 Then
        MsgBox "No data found"
        Exit Function
    End If

    With m_EmployeeRecSet
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
        
                sect = "3"
                Set tempEmployeePay = New cEmployeePay
                tempEmployeePay.Badge = !Badge
                sect = "4"
                tempEmployeePay.FirstName = Trim(!FirstName)
                sect = "5"
                tempEmployeePay.Lastname = Trim(!Lastname)
                sect = "6"
                tempEmployeePay.SS = !ID
                sect = "7"
                m_EmployeePayItems.Add tempEmployeePay
                sect = "8"
                SS$ = Trim(!ID)
                sect = "9"
                Precode$ = Right(Trim(!Employee_Class), 1)
                sect = "10"
                LineHeader = m_EmployeeRecSet!ID & "," & Trim(m_EmployeeRecSet!Lastname) & "," & Trim(m_EmployeeRecSet!FirstName) & ","
                LineHeader = LineHeader & Format(m_StartDate, "mm/dd/yyyy") & "," & m_EmployeeRecSet!Description & ",* Hours Worked"
                sect = "11"
        
                SQL$ = Me.GenContractorSQL(!Badge)
                Set tempTARecSet = New ADODB.Recordset
                tempTARecSet.CursorLocation = adUseClient
                tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
                
                sect = "12"
                
                
                Do While Not tempTARecSet.EOF
                
                    sect = "13"
                    
                    PayDate = tempTARecSet!Pay_Date
                    
                    tempEmployeePay.AddTime tempTARecSet!Pay_Hours, "Reg", PayDate, 1
                    tempTARecSet.MoveNext
                    
                Loop
                
                DTime = 0
                
                If Left(Trim(!Employee_Class), 2) = "12" Then
                    ShiftType = 12
                Else
                    ShiftType = 8
                End If
                
                '
                ' check each pay bucket that contains hours for daliy ot
                '
                sect = "14"
                For Each tempBucket In tempEmployeePay.DailyPayBuckets
                
                    If tempBucket.Count_Towards_Overtime Then
                        WeekSum = WeekSum + tempBucket.Value
                    End If
                    
                    DayOfWeek = Weekday(tempBucket.PayDate)
                                                   
                    Select Case ShiftType
                                                   
                        Case 8
                        
                        Select Case DayOfWeek
                                               
                            Case 2, 3, 4, 5, 6, 7  ' Monday-Sunday
                            
                                If tempBucket.Value > (12 * 60) Then
                                    DTime = DTime + tempBucket.Value - (12 * 60)
                                End If
                                
                            Case 1
                            
                                DTime = DTime + tempBucket.Value
                                
                        End Select
                        
                        
                        Case 12
                        
                            If tempBucket.Value > (12 * 60) Then
                                DTime = DTime + tempBucket.Value - (12 * 60)
                            End If
                
                    End Select
                                                                            
                                                                                     
                Next tempBucket
                
                sect = "15"
                    
                AvailableHours = WeekSum - (40 * 60)
                AvailableDTHours = 0
                AvailableOTHours = 0
                
                If AvailableHours < 0 Then
                    AvailableHours = 0
                End If
                
                If AvailableHours > 0 Then
                
                    If DTime > AvailableHours Then
                        OTHours = 0
                        AvailableDTHours = AvailableHours
                        AvailableOTHours = 0
                    Else
                        AvailableOTHours = AvailableHours - DTime
                        AvailableDTHours = DTime
                    End If
                    
                End If
                
                
                ' clear out holders
                For i = 1 To 7
                
                    STDay(i) = 0
                    OTDay(i) = 0
                    DTDay(i) = 0
                    
                Next i
                
                tempHourHolder = 0
                AvailableRegHours = (40 * 60)
                WeekSum = 0
                
                ShowSTLine = True
                ShowOTLine = False
                ShowDTLine = False
                
                sect = "16"
                '
                ' check each pay bucket that contains hours for daliy ot
                '
                For Each tempBucket In tempEmployeePay.DailyPayBuckets
                
                    DayOfWeek = Weekday(tempBucket.PayDate)
                
                    Select Case DayOfWeek
                                                   
                        Case 2, 3, 4, 5, 6, 7 ' Monday-Saturday
                        
                            DayIndex = DayOfWeek - 1
                            
                            DTDay(DayIndex) = 0
                            
                            ' Calcualte DT hours
                                                    
                            If tempBucket.Value > (12 * 60) Then
                            
                                If AvailableDTHours > (tempBucket.Value - (12 * 60)) Then
                                    DTDay(DayIndex) = tempBucket.Value - (12 * 60)
                                Else
                                    DTDay(DayIndex) = AvailableDTHours
                                End If
                                
                                ShowDTLine = True
                                
                            End If
                            
                            ' Calcualte Reg hours
                                
                            AvailableDTHours = AvailableDTHours - DTDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - DTDay(DayIndex)
                            
                            If AvailableRegHours > tempBucket.Value Then
                                STDay(DayIndex) = tempBucket.Value
                            Else
                                STDay(DayIndex) = AvailableRegHours
                            End If
                            
                            AvailableRegHours = AvailableRegHours - STDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - STDay(DayIndex)
                            
                            OTDay(DayIndex) = tempBucket.Value
                            
                            If OTDay(DayIndex) > 0 Then
                                ShowOTLine = True
                            End If
                            
                                                                                       
                        Case 1 ' Sunday
                        
                            DayIndex = 7
                            
                            DTDay(DayIndex) = 0
                            
                            ' Calcualte DT hours
                                                    
                            If tempBucket.Value > 0 Then
                            
                                If AvailableDTHours > tempBucket.Value Then
                                    DTDay(DayIndex) = tempBucket.Value
                                Else
                                    DTDay(DayIndex) = AvailableDTHours
                                End If
                                
                                ShowDTLine = True
                                
                            End If
                            
                            ' Calcualte Reg hours
                                
                            AvailableDTHours = AvailableDTHours - DTDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - DTDay(DayIndex)
                            
                            If AvailableRegHours > tempBucket.Value Then
                                STDay(DayIndex) = tempBucket.Value
                            Else
                                STDay(DayIndex) = AvailableRegHours
                            End If
                            
                            AvailableRegHours = AvailableRegHours - STDay(DayIndex)
                            
                            tempBucket.Value = tempBucket.Value - STDay(DayIndex)
                            
                            OTDay(DayIndex) = tempBucket.Value
                            
                            If OTDay(DayIndex) > 0 Then
                                ShowOTLine = True
                            End If
                                                            
                            
                    End Select
                                                                                     
                Next tempBucket
                    
                
                '
                ' Build ST Line
                '
                If ShowSTLine Then
                    tempLine = LineHeader & "," & "ST" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & STDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If
                
                '                    '
                ' Build OT Line
                '
                If ShowOTLine Then
                    tempLine = LineHeader & "," & "OT" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & OTDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If

                
                ' Build DT Line
                '
                If ShowDTLine Then
                    tempLine = LineHeader & "," & "DT" & "," & "HR"
                    For i = 1 To 7
                        tempLine = tempLine & "," & DTDay(i) / 60
                    Next i
                    
                    detailLine = detailLine + tempLine + Chr(13) + Chr(10)
                End If
                        

            '
            ' Next employee
            '
                                                                    
            .MoveNext

        Loop
                
    End With
            
    BuildExportLinesContractors_3 = True

    Exit Function
    
BuildExportLinesContractors_ERROR:

    MsgBox Error & " Section:" & sect
    BuildExportLinesContractors_3 = False

End Function


Public Sub GetOverTimeInfo(Employee_Class As String, overtimeHours As Integer, doubleTimeHours As Integer)
Dim EmployeeClass As String
Dim LevelID As String

    
    LevelID = "EMC" + m_EmployeeRecSet!Employee_Class
    
    m_RulesetsRecSet.MoveFirst
    m_RulesetsRecSet.Find "id='" + Trim(LevelID) + "'", 0, adSearchForward, 0
    
    If Not m_RulesetsRecSet.EOF Then
        overtimeHours = m_RulesetsRecSet!OT_Cut_Week
        doubleTimeHours = m_RulesetsRecSet!DT_Cut_Week
    Else
        overtimeHours = 480 * 5
        doubleTimeHours = 600 * 5
    End If


End Sub

Public Sub CreateBuckets(Buckets As Collection)
Dim newBucket As cPayBucket
Dim i As Integer

    With m_PayCodesRecSet
        .MoveFirst
    
        Do While Not .EOF
        
            Set newBucket = New cPayBucket
            newBucket.Code = !PayCode
            Buckets.Add newBucket, CStr(Trim(!PayCode))
            m_PayCodesRecSet.MoveNext
            
        Loop
        
    End With
    
    Set newBucket = New cPayBucket
    newBucket.Code = 905
    Buckets.Add newBucket, "905"
    
    Set newBucket = New cPayBucket
    newBucket.Code = 910
    Buckets.Add newBucket, "910"
    


End Sub



Public Function GenSQL(Badge As String) As String
Dim selectStr As String
Dim whereStr As String
Dim StartPartDay As String
Dim LastWholeDay As String
Dim i As Integer

    '
    ' set paydates
    '
    
    selectStr = "Select T.ID,T.Paycode,T.Pay_hours,T.Pay_Date,P.Count_Towards_Overtime,Pay_Time_In from Day_Hour_Employee as T,Paycode as P "
    '
    ' build where statment
    '
    whereStr = " where T.Paycode=P.PayCode and "
    whereStr = whereStr & " (T.Pay_Date>='" & Format(m_StartDate, "yyyy/mm/dd") & "' and T.Pay_Date<='" & Format(m_EndDate, "yyyy/mm/dd") & "') and "
    whereStr = whereStr + " T.Badge='" + Trim(Badge) + "'"
        
    GenSQL = selectStr + whereStr

End Function

Public Function GenContractorSQL(Badge As String) As String
Dim selectStr As String
Dim whereStr As String
Dim StartPartDay As String
Dim LastWholeDay As String
Dim i As Integer

    '
    ' set paydates
    '
    
    selectStr = "Select Sum(T.Pay_hours) Pay_Hours,T.Pay_Date from Day_Hour_Employee as T "
    '
    ' build where statment
    '
    whereStr = " where  "
    whereStr = whereStr & " (T.Pay_Date>='" & Format(m_StartDate, "yyyy/mm/dd") & "' and T.Pay_Date<='" & Format(m_EndDate, "yyyy/mm/dd") & "') and "
    whereStr = whereStr + " T.Badge='" + Trim(Badge) + "'"
    whereStr = whereStr + " Group By Pay_Date"
        
    GenContractorSQL = selectStr + whereStr

End Function


Public Sub Sync_Paycodes_Data()
Dim result As Boolean
Dim msgresult As Integer
    '
    ' confirm delete
    '
    msgresult = MsgBox("Not implemented.", vbInformation)
    Exit Sub
       
End Sub
Public Function OpenDynamicsPayCodesRecSet() As Boolean
'Dim SyncItem As cSyncItem

    On Error GoTo OpenDynamicsEmplyRecSet_ERROR
    '
    ' open dynaset
    '
    'Set m_DyPayCodeRecSet = New ADODB.Recordset
    'm_DyPayCodeRecSet.Open "Select * from Upr40600", m_DyAdoCn, adOpenDynamic, adLockPessimistic
    'OpenDynamicsPayCodesRecSet = True
    
    Exit Function
    
OpenDynamicsEmplyRecSet_ERROR:

    MsgBox Error

End Function

Public Function Sync_Employee_Data()

On Error GoTo Sync_Employee_Data_ERROR

    MsgBox "Not implemented.", vbInformation
    Exit Function

    
Sync_Employee_Data_ERROR:

    MsgBox "Employee Sync Error:" + Error
    
End Function
Public Function OpenDynamicsDB() As Boolean
Dim ConnectStr As String
Dim UserID As String
Dim Password As String
Dim server As String
Dim Database As String

On Error GoTo OpenDynamicsDB_ERROR

'
' open dynamics database
'
        
    Set m_DyAdoCn = New ADODB.Connection
    
    UserID = GetSetting("TLEnterprise", "Settings", "IS_LastLogin_" + m_DBName, "")
    Password = GetSetting("TLEnterprise", "Settings", "IS_LastPW_" + m_DBName, "")
    server = GetSetting("TLEnterprise", "Settings", "IS_LastDBServer_" + m_DBName, "")
    Database = GetSetting("TLEnterprise", "Settings", "IS_LastDBName_" + m_DBName, "")

    ConnectStr = "UID=" + UserID + ";"
    ConnectStr = ConnectStr + "PWD=" + Password + ";"
    ConnectStr = ConnectStr + "Server=" + server + ";"
    ConnectStr = ConnectStr + "Database=" + Database + ";"
    ConnectStr = ConnectStr + "Provider=SQLOLEDB"
    
    With m_DyAdoCn
        .ConnectionTimeout = 120
        .CursorLocation = adUseClient
        .ConnectionString = ConnectStr
        .Open
    End With
    
    OpenDynamicsDB = True
    Exit Function
    
OpenDynamicsDB_ERROR:

    OpenDynamicsDB = False
    MsgBox "Failed to connect to Dynamics ERROR:" + Error

End Function
Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodesRecSet = vNewValue

End Property

Public Property Let DBName(ByVal vNewValue As String)

    m_DBName = vNewValue
    
End Property


Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

     'frmSyncEmployee.ScheduleRecSet = vNewValue

End Property

Public Property Let ADOConnection(ByVal vNewValue As Variant)

    Set m_ADOConnection = vNewValue
    'frmSyncEmployee.ADOConnection = vNewValue
    
End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue
    'frmSyncEmployee.DeptRecSet = vNewValue

End Property

Public Property Let EmplCodeRecSet(ByVal vNewValue As Variant)

    Set m_EmplCodeRecSet = vNewValue
    'frmSyncEmployee.EmplCodeRecSet = vNewValue

End Property

Public Property Let MainEplyRecSet(ByVal vNewValue As Variant)

    'frmSyncEmployee.MainEplyRecSet = vNewValue
    
End Property

Public Property Let SystemRecSet(ByVal vNewValue As Variant)

    'frmSyncEmployee.SystemRecSet = vNewValue

End Property


Public Property Let UserRecSet(ByVal vNewValue As Variant)

    'frmSyncEmployee.UserRecSet = vNewValue
    
End Property


Public Sub ShowSetup(DBName As String)

    'frmLogin.GetLastInfo DBName
    'frmLogin.Show 1
    
End Sub

Public Sub Sync_Department_Data()
Dim result As Boolean
Dim msgresult As Integer
    '
    ' confirm delete
    '
    msgresult = MsgBox("Not implemented.", vbInformation)
    Exit Sub
    
    
End Sub
Public Sub Sync_EmployeeClass_Data()
Dim result As Boolean
Dim msgresult As Integer
    '
    ' confirm delete
    '
    msgresult = MsgBox("Not implemented.", vbInformation)
    Exit Sub
    
    
End Sub
Public Function OpenDynamicsEmplCodeRecSet() As Boolean
'Dim SyncItem As cSyncItem

    On Error GoTo OpenDynamicsEmplyRecSet_ERROR
    '
    ' open dynaset
    '
    Set m_DyEmplCodeRecSet = New ADODB.Recordset
    m_DyEmplCodeRecSet.Open "Select * from Upr41200", m_DyAdoCn, adOpenDynamic, adLockPessimistic
    OpenDynamicsEmplCodeRecSet = True
    
    Exit Function
    
OpenDynamicsEmplyRecSet_ERROR:

End Function
Public Function OpenDynamicsDeptRecSet() As Boolean
'Dim SyncItem As cSyncItem
'Dim currentDB As String

    On Error GoTo OpenDynamicsEmplyRecSet_ERROR
    '
    ' open dynaset
    '
    Set m_DyDeptRecSet = New ADODB.Recordset
    m_DyDeptRecSet.Open "Select * from Upr40300", m_DyAdoCn, adOpenDynamic, adLockPessimistic
    OpenDynamicsDeptRecSet = True
    
    Exit Function
    
OpenDynamicsEmplyRecSet_ERROR:

End Function

Public Property Get Description() As Variant

    Description = "With Intellisync for Siemens Westinghouse"
    
End Property

Private Sub Class_Initialize()

    m_Reg = "REG"       'Straight time hours
    m_Vac = "VAC"       'Vacation
    m_Sick = "SCK"      'Sick/personal hours
    m_Hol = "HOL"       'Holiday Hours
    m_Jury = "JUR"      'Jury Duty
    m_Mil = "MIL"       'Military
    m_Brv = "BRV"       'Death in Family
    m_OT = "PRM"        'OVERTIME-1/2 TIME
    m_Dou = "PM2"       'DOUBLE TIME
    m_Dou2x1 = "DTS"    'Double Time 2x
    m_Dou2x2 = "DTP"    'Double Time 2x
    m_OT15 = "OVT"      'Overtime 1.5X


End Sub
Public Sub OpenPayPeriodRecSet()

    Set m_PayPeriodRecSet = New ADODB.Recordset
    
    m_PayPeriodRecSet.CursorLocation = adUseClient
    m_PayPeriodRecSet.CursorType = adOpenKeyset
    m_PayPeriodRecSet.LockType = adLockOptimistic

    m_PayPeriodRecSet.Open "Select * from Pay_Period", m_ADOConnection

End Sub
Public Function BuildExportLinesExempt(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim OTCutoff As Integer
Dim DTCutoff As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim OTHours As Integer
Dim DTHours As Integer
Dim HolidayOT As Integer
Dim WeekendOT As Integer
Dim DTime As Integer
Dim PayDate As String
Dim DayOfWeek As Integer
Dim JobCodeRecSet As ADODB.Recordset
Dim ConfigRecSet As ADODB.Recordset
Dim WeekEndHours As Integer
Dim PayRate As Single
Dim AdjustedPaySet As Boolean
Dim TotalPay As Single
Dim totalHours As Integer
Dim AvgPay As Single
Dim InsertStr As String
Dim WeekStartDate As String
Dim WeekEndDate As String
Dim currentWeek As Integer
Dim itemWeek As Integer
Dim OTHoursPreDate As Integer
Dim FirstWeekStartDate As String


    BuildExportLinesExempt = True
    On Error GoTo BuildExportLinesExempt_ERROR
    
    
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
        
    SQL$ = "Select * from employee where employee_class='SE' and inactive=0 order by ID"
        
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
        
    
    SQL$ = "Select * from Rulesets"
    Set m_RulesetsRecSet = New ADODB.Recordset
    m_RulesetsRecSet.CursorLocation = adUseClient
    m_RulesetsRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    SQL$ = "Select * from  Config"
    Set m_ConfigRecSet = New ADODB.Recordset
    m_ConfigRecSet.CursorLocation = adUseClient
    m_ConfigRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic

        
    With m_EmployeeRecSet
    
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
            
            Set tempEmployeePay = New cEmployeePay
            tempEmployeePay.Badge = !Badge
            tempEmployeePay.FirstName = Trim(!FirstName)
            tempEmployeePay.Lastname = Trim(!Lastname)
            tempEmployeePay.SS = !ID
            SS$ = Trim(!ID)
            Precode$ = "01"
            OTHours = 0
            HolidayOT = 0
            WeekendOT = 0
            
            OpenDynasetHolidays
                    
            SQL$ = Me.GenSQL(!Badge)
            Set tempTARecSet = New ADODB.Recordset
            tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
            currentWeek = 1
            
                
            If tempTARecSet.RecordCount <> 0 Then
                For i = 1 To tempTARecSet.RecordCount + 1
                
                    If i <= tempTARecSet.RecordCount Then
                        tempTARecSet.Move i - 1, 1
                    End If
                    
                    If i = 1 Then
                        currentWeek = 1
                        
                        '
                        ' Get first week ovetime hours
                        '
                        FirstWeekStartDate = CalculateStartofWeek(m_StartDate, vbMonday)
                
                        
                        ' if first week get overtime for missing days before start date for first week only
                        OTHoursPreDate = GetTotalHours(tempEmployeePay.Badge, FirstWeekStartDate, DateAdd("d", -1, m_StartDate))
                        
                    End If
                                    
                    itemWeek = Int((DateDiff("d", FirstWeekStartDate, tempTARecSet!Pay_Date)) / 7) + 1
                    
                    If itemWeek <> 1 Then
                        OTHoursPreDate = 0
                    End If
                    
                    '
                    ' if different week process the times
                    '
                    If currentWeek <> itemWeek Or i > tempTARecSet.RecordCount Then
                                         
                        ' get all hours for the week
                        OTHours = OTHours + OTHoursPreDate
                                                
                        OTHours = OTHours - 2400
                            
                        If OTHours < 0 Then
                            OTHours = 0
                        End If
                        
                        WeekStartDate = DateAdd("d", (currentWeek - 1) * 7, FirstWeekStartDate)
                        WeekEndDate = DateAdd("d", 7, WeekStartDate)
                                                                
                                                    
            
                        If OTHours > 0 Then
                        
                            tempLine = m_SiemensExport.FormatDetailLine(SS$, WeekStartDate, WeekEndDate, m_Reg, Precode$, OTHours / 60, 0)
                            detailLine = detailLine & tempLine & Chr(13) & Chr(10)
                            
                            InsertStr = "Insert into post_process_payroll Values('" + Trim(Format(m_EndDate, "yyyy/mm/dd")) + "','" + Trim(SS$) + "','" + m_OT15 + "'," + Format(OTHours / 60, "000.00") + ",'" & m_EmployeeRecSet!Dept_ID & "','dft',2)"
                            m_ADOConnection.Execute InsertStr
        
                        End If
                        
                        If WeekendOT > 0 Or HolidayOT > 0 Then
                        
                            tempLine = m_SiemensExport.FormatDetailLine(SS$, WeekStartDate, WeekEndDate, m_OT15, Precode$, (WeekendOT + HolidayOT) / 60, 0)
                            detailLine = detailLine & tempLine & Chr(13) & Chr(10)
                            
                            InsertStr = "Insert into post_process_payroll Values('" + Trim(Format(m_EndDate, "yyyy/mm/dd")) + "','" + Trim(SS$) + "','" + m_OT15 + "'," + Format(OTHours / 60, "000.00") + ",'" & m_EmployeeRecSet!Dept_ID & "','dft',2)"
                            m_ADOConnection.Execute InsertStr
        
                        End If
                        
                        
                        '
                        ' reset varibles for next week
                        '
                        Set tempEmployeePay = New cEmployeePay
                        tempEmployeePay.Badge = !Badge
                        tempEmployeePay.FirstName = Trim(!FirstName)
                        tempEmployeePay.Lastname = Trim(!Lastname)
                        tempEmployeePay.SS = !ID
                        SS$ = Trim(!ID)
                        OTHours = 0
                        DTHours = 0
                        HolidayOT = 0
                        WeekendOT = 0
                        DTime = 0
                        currentWeek = itemWeek
                        
                    End If
                                
                                                            
                    '
                    ' Get ot hours
                    '
                    If tempTARecSet!Count_Towards_Overtime And Weekday(tempTARecSet!Pay_Date) <> 1 Or Weekday(tempTARecSet!Pay_Date) <> 7 Then
                        OTHours = OTHours + tempTARecSet!Pay_Hours
                    End If
                    
                    
                    '
                    ' get weekend hours
                    '
                    
                    If IsHoliday(tempTARecSet!Pay_Date) And Trim(tempTARecSet!PayCode) = m_Reg Then
                        HolidayOT = HolidayOT + tempTARecSet!Pay_Hours
                    End If
                    
                    
                    '
                    ' get weekend hours
                    '
                    If Weekday(tempTARecSet!Pay_Date) = 1 Or Weekday(tempTARecSet!Pay_Date) = 7 And Trim(tempTARecSet!PayCode) = m_Reg Then
                        WeekendOT = WeekendOT + tempTARecSet!Pay_Hours
                    End If
                    
                                                                                             
                Next i
                
            End If
            
            m_EmployeeRecSet.MoveNext
                
        Loop
        
    End With
    
    detailLine = detailLine + m_SiemensExport.FormatTrailerLine(m_EndDate) + Chr(13) + Chr(10)
            
    BuildExportLinesExempt = True

    Exit Function
    
BuildExportLinesExempt_ERROR:

    MsgBox Error
    BuildExportLinesExempt = False

End Function

Public Function BuildExportLinesNonExempt(detailLine As String) As Boolean
Dim i As Integer
Dim j As Integer
Dim weekNumber As String
Dim SentDate As String
Dim tempTARecSet As ADODB.Recordset
Dim Buckets As Collection
Dim tempBucket As cPayBucket
Dim tempDeduction As cPayBucket
Dim SS As String
Dim Precode As String
Dim SQL As String
Dim temp15 As Integer
Dim temp20 As Integer
Dim OTCutoff As Integer
Dim DTCutoff As Integer
Dim tempHourHolder As Integer
Dim tempLine As String
Dim tempEmployeePay As cEmployeePay
Dim sect As String
Dim PayCode As String
Dim OTHours As Integer
Dim DTHours As Integer
Dim HolidayOT As Integer
Dim DTime As Integer
Dim PayDate As String
Dim DayOfWeek As Integer
Dim JobCodeRecSet As ADODB.Recordset
Dim ConfigRecSet As ADODB.Recordset
Dim WeekEndHours As Integer
Dim PayRate As Single
Dim AdjustedPaySet As Boolean
Dim TotalPay As Single
Dim totalHours As Integer
Dim AvgPay As Single
Dim InsertStr As String
Dim WeekStartDate As String
Dim WeekEndDate As String
Dim currentWeek As Integer
Dim itemWeek As Integer
Dim OTHoursPreDate As Integer
Dim FirstWeekStartDate As String


    BuildExportLinesNonExempt = True
    On Error GoTo BuildExportLinesNonExempt_ERROR
    
    m_ADOConnection.Execute "delete from post_process_payroll where Date='" + Format(m_EndDate, "yyyy/mm/dd") + "' and type=2"

    detailLine = ""
    
    SentDate = Format(Date, "mmddyy")
    
    Set m_EmployeePayItems = New Collection
    Set m_Deductions = Nothing
    Set m_Deductions = New Collection
    Set m_SiemensExport = New cSiemensExport
    
    detailLine = m_SiemensExport.BuildHeader & Chr(13) & Chr(10)
    
    SQL$ = "Select * from employee where employee_class='SNE' and inactive=0 order by ID"
        
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
        
    
    SQL$ = "Select * from Rulesets"
    Set m_RulesetsRecSet = New ADODB.Recordset
    m_RulesetsRecSet.CursorLocation = adUseClient
    m_RulesetsRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    SQL$ = "Select * from  Config"
    Set m_ConfigRecSet = New ADODB.Recordset
    m_ConfigRecSet.CursorLocation = adUseClient
    m_ConfigRecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic

        
    With m_EmployeeRecSet
    
        .MoveFirst

        Do While Not m_EmployeeRecSet.EOF
            
            Set tempEmployeePay = New cEmployeePay
            tempEmployeePay.Badge = !Badge
            tempEmployeePay.FirstName = Trim(!FirstName)
            tempEmployeePay.Lastname = Trim(!Lastname)
            tempEmployeePay.SS = !ID
            SS$ = Trim(!ID)
            Precode$ = "01"
            OTHours = 0
            HolidayOT = 0

            
            OpenDynasetHolidays
                    
            SQL$ = Me.GenSQL(!Badge)
            Set tempTARecSet = New ADODB.Recordset
            tempTARecSet.Open SQL$, m_ADOConnection, adOpenKeyset, adLockOptimistic
            currentWeek = 1
            
                
            If tempTARecSet.RecordCount <> 0 Then
                For i = 1 To tempTARecSet.RecordCount + 1
                
                    If i <= tempTARecSet.RecordCount Then
                        tempTARecSet.Move i - 1, 1
                    End If
                    
                    If i = 1 Then
                        'currentWeek = Int((DateDiff("d", FirstWeekStartDate, tempTARecSet!Pay_Date)) / 7) + 1
                        currentWeek = 1
                        
                        '
                        ' Get first week ovetime hours
                        '
                        FirstWeekStartDate = CalculateStartofWeek(m_StartDate, vbMonday)
                
                        
                        ' if first week get overtime for missing days before start date for first week only
                        OTHoursPreDate = GetTotalHours(tempEmployeePay.Badge, FirstWeekStartDate, DateAdd("d", -1, m_StartDate))
                        
                    End If
                                    
                    itemWeek = Int((DateDiff("d", FirstWeekStartDate, tempTARecSet!Pay_Date)) / 7) + 1
                    
                    If itemWeek <> 1 Then
                        OTHoursPreDate = 0
                    End If
                    
                    '
                    ' if different week process the times
                    '
                    If currentWeek <> itemWeek Or i > tempTARecSet.RecordCount Then
                                         
                        ' get all hours for the week
                        OTHours = OTHours + OTHoursPreDate
                        
                        ' if hours are greater than 40 pay Double time
                        If OTHours < 2400 Then
                            DTHours = 0
                        End If
                        
                        OTHours = OTHours - 2400
                            
                        If OTHours < 0 Then
                            OTHours = 0
                        End If
                        
                        WeekStartDate = DateAdd("d", (currentWeek - 1) * 7, FirstWeekStartDate)
                        WeekEndDate = DateAdd("d", 7, WeekStartDate)
                                                                
                        
                        If DTHours > 0 Then
                        
                            tempLine = m_SiemensExport.FormatDetailLine(SS$, WeekStartDate, WeekEndDate, m_Dou2x1, Precode$, DTHours / 60, PayRate)
                            detailLine = detailLine & tempLine & Chr(13) & Chr(10)
                            
                            tempLine = m_SiemensExport.FormatDetailLine(SS$, WeekStartDate, WeekEndDate, m_Dou2x2, Precode$, DTHours / 60, PayRate)
                            detailLine = detailLine & tempLine & Chr(13) & Chr(10)
                            
                            InsertStr = "Insert into post_process_payroll Values('" + Trim(Format(m_EndDate, "yyyy/mm/dd")) + "','" + Trim(SS$) + "','" + m_Dou + "'," + Format(DTime / 60, "000.00") + ",'" & m_EmployeeRecSet!Dept_ID & "','dft',2)"
                            m_ADOConnection.Execute InsertStr
        
                        End If
                            
            
                        If OTHours > 0 Or HolidayOT > 0 Then
                        
                            tempLine = m_SiemensExport.FormatDetailLine(SS$, WeekStartDate, WeekEndDate, m_OT15, Precode$, (OTHours + HolidayOT) / 60, 0)
                            detailLine = detailLine & tempLine & Chr(13) & Chr(10)
                            
                            InsertStr = "Insert into post_process_payroll Values('" + Trim(Format(m_EndDate, "yyyy/mm/dd")) + "','" + Trim(SS$) + "','" + m_OT15 + "'," + Format(OTHours / 60, "000.00") + ",'" & m_EmployeeRecSet!Dept_ID & "','dft',2)"
                            m_ADOConnection.Execute InsertStr
        
                        End If
                        
                        
                        '
                        ' reset varibles for next week
                        '
                        Set tempEmployeePay = New cEmployeePay
                        tempEmployeePay.Badge = !Badge
                        tempEmployeePay.FirstName = Trim(!FirstName)
                        tempEmployeePay.Lastname = Trim(!Lastname)
                        tempEmployeePay.SS = !ID
                        SS$ = Trim(!ID)
                        OTHours = 0
                        DTHours = 0
                        HolidayOT = 0
                        DTime = 0
                        currentWeek = itemWeek
                        
                    End If
                                
                                                            
                    '
                    ' Get ot hours
                    '
                    If tempTARecSet!Count_Towards_Overtime Then
                        OTHours = OTHours + tempTARecSet!Pay_Hours
                    End If
                    
                    ' Check for daily DT hours
                    If tempTARecSet!Pay_Hours > 720 Then
                        DTHours = DTHours + (tempTARecSet!Pay_Hours - 720)
                    End If
                    
                    If IsHoliday(tempTARecSet!Pay_Date) And Trim(tempTARecSet!PayCode) = m_Reg Then
                        HolidayOT = HolidayOT + tempTARecSet!Pay_Hours
                    End If
                    
                                                                 
                Next i
                
            End If
            
            m_EmployeeRecSet.MoveNext
                
        Loop
        
    End With
            
    BuildExportLinesNonExempt = True

    Exit Function
    
BuildExportLinesNonExempt_ERROR:

    MsgBox Error
    BuildExportLinesNonExempt = False

End Function


Public Function GetTotalHours(Badge As String, StartDate As String, EndDate As String) As Integer
Dim PaycodeRS As ADODB.Recordset
Dim SQL As String

    On Error GoTo GetTotalHours_ERROR

    SQL = "select sum(t.Pay_Hours) from Day_Hour_Employee t, Paycode p where t.Badge='" + Badge + "' and t.Pay_Date>='" & Format(StartDate, "yyyy/mm/dd") & "' and t.Pay_Date<='" & Format(EndDate, "yyyy/mm/dd") & "' " _
    & " and t.PayCode=p.paycode and p.Count_Towards_Overtime=1"
    
    '
    ' create dynaset from Pay code table
    '
    Set PaycodeRS = New ADODB.Recordset
    PaycodeRS.CursorLocation = adUseClient
    PaycodeRS.Open SQL$, m_ADOConnection, adOpenStatic, adLockOptimistic
    
    If IsNull(PaycodeRS.Fields(0)) Then
        GetTotalHours = 0
    Else
        GetTotalHours = PaycodeRS.Fields(0)
    End If
    
    Exit Function
    
GetTotalHours_ERROR:

    MsgBox Error


End Function

Public Function CalculateStartofWeek(StartDate As String, startDay) As String

Dim iToday As Integer
Dim iStartDay As Integer
Dim iDayDiff As Single
Dim lngOffset As Long
    
    iToday = Weekday(StartDate)
    
    iDayDiff = iToday - startDay
    iDayDiff = 0 - iDayDiff
    
    If iDayDiff > 0 Then
        iDayDiff = iDayDiff - 7
    End If
    
    CalculateStartofWeek = Format(DateAdd("d", iDayDiff, StartDate), "mm/dd/yyyy")

End Function

Public Function OpenDynasetHolidays() As Boolean
Dim LevelID As String
Dim GeneralLevel As Integer
Dim SQL As String
    '
    ' get level that the general information is stored
    '
    Set m_HolidayRecSet = Nothing
    Set m_HolidayRecSet = New ADODB.Recordset
    
    GeneralLevel = m_ConfigRecSet!holiday
    
    GeneralLevel = 0
    '
    '
    '
    Select Case GeneralLevel
    
        Case 0
        
            LevelID = "CMP"
            
        Case 1
        
            LevelID = "DPT" + Trim(m_EmployeeRecSet!Dept_ID)
        
        Case 2
        
            LevelID = "EMC" + Trim(m_EmployeeRecSet!Employee_Class)
        
        Case 3
        
            LevelID = "EMP" + Trim(m_EmployeeRecSet!ID)

        
    End Select
    
    SQL = "select * from Holidays where RuleSets_ID='" + LevelID + "'"

    m_HolidayRecSet.Open SQL, m_ADOConnection, adOpenDynamic, adLockReadOnly
    OpenDynasetHolidays = True
        
    
    Exit Function
    
OPENDYNASETS_ERROR:

    OpenDynasetHolidays = False
    
End Function


Private Function OpenConfigDynaset() As Boolean

    On Error GoTo OpenConfigDynaset_ERROR
    '
    ' Create recordset based on the configuration. tkr
    '
    Set m_ConfigRecSet = New ADODB.Recordset
    m_ConfigRecSet.Open "Select * from " & gApp.Database.Identifier & "config", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic

    OpenConfigDynaset = True
    
    Exit Function
    
OpenConfigDynaset_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|OpenConfigDynaset"
    OpenConfigDynaset = False
    
End Function
Public Function IsHoliday(Slotdate As String) As Boolean
Dim tempDate As String

    
    tempDate = Format(Slotdate, "mm/dd/yyyy")
    With m_HolidayRecSet
    
        If .EOF And .BOF Then
            IsHoliday = False
            Exit Function
        End If
        
    
        .MoveFirst
    
        Do While Not .EOF
            If !Holidays_Date = tempDate Then
                IsHoliday = True
                Exit Function
            End If
            
            .MoveNext
            
        Loop
        
    End With
    
    IsHoliday = False
                
End Function

Public Function DeductPPL(m_StartDate As String, m_EndDate As String) As Boolean
Dim IntelliSync As Object
Dim SQL As String
Dim remaining_vac As Integer
Dim PTOSumRecSet As ADODB.Recordset
Dim UPTOSumRecSet As ADODB.Recordset
Dim FirstDateFullVac As String
Dim FirstDateOfYear As String
Dim i As Integer
Dim DDHours As Integer
Dim UPTOHours As Integer
Dim EmployeeDD As Integer
Dim EmployeeUPTO As Integer
Dim YearsofService As Integer
Dim HireMonth As Integer
Dim HireDay As Integer
Dim TweleveHourMonths As Integer
Dim MonthsofService As Integer
Dim FivePlusHourMonths As Integer

On Error GoTo ProcessPayroll_ERROR


    FirstDateFullVac = CStr(Year(Now)) & "/01/31"
    FirstDateOfYear = CStr(Year(Now)) & "/01/01"
    

    SQL = "Select * from employee where inactive=0 order by ID "
    Set m_EmployeeRecSet = New ADODB.Recordset
    m_EmployeeRecSet.CursorLocation = adUseClient
    m_EmployeeRecSet.Open SQL, m_ADOConnection, adOpenKeyset, adLockOptimistic
    
    
    SQL = "Select sum(pay_hours) UsedDD,badge from day_hour_employee E,paycode P where P.Paycode='PPL' and P.paycode=E.Paycode and E.Pay_Date<='" & Format(m_EndDate, "yyyy/mm/dd") & "' and e.Pay_Date>='" & Format(FirstDateOfYear, "yyyy/mm/dd") & " ' and  payroll_processed=1 group by badge order by badge"
    Set PTOSumRecSet = New ADODB.Recordset
    PTOSumRecSet.CursorLocation = adUseClient
    PTOSumRecSet.Open SQL, m_ADOConnection, adOpenStatic, adLockReadOnly
    
    
    For i = 1 To m_EmployeeRecSet.RecordCount
    
        m_EmployeeRecSet.Move i - 1, 1
                                    
        DDHours = 80 * 60
                        
        '
        ' calculate the PPL hours
        '
                    
        PTOSumRecSet.Find "Badge='" & m_EmployeeRecSet!Badge & "'", 0, adSearchForward, 1
        
        If Not PTOSumRecSet.EOF Then
            EmployeeDD = DDHours - PTOSumRecSet!UsedDD
        Else
            EmployeeDD = DDHours
        End If
        
        If EmployeeDD < 0 Then
           EmployeeDD = 0
        End If
        
           
        m_ADOConnection.Execute "update employee set PPL=" & EmployeeDD & " where badge='" & m_EmployeeRecSet!Badge & "'"
        m_ADOConnection.Execute "insert into Vacation_Audit values('" + m_EmployeeRecSet!Badge + "'," + CStr(0) + "," + CStr(EmployeeDD) + ",'" + Format(Date, "yyyy/mm/dd") + "')"
            
    Next i
    
    DeductPPL = True
        
    Exit Function
    
ProcessPayroll_ERROR:

    MsgBox Error & "  Badge " & m_EmployeeRecSet!Badge
    DeductPPL = False
    Exit Function

End Function





