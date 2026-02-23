VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CWorkPeriods"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Utility As cUtility
Private m_colWorkPeriods As Collection
Private m_colDeletedWorkPeriods As Collection
Private m_WorkPeriodRecSet As ADODB.Recordset
Private m_CurrentItem As Integer
Private m_sNextTimeIn As String
Private m_sLastTimeOut As String
Private m_iLastMinutesIn As Integer
Private m_iLastMinutesOut As Integer
Private m_iLastRelEndDay As Integer
Private m_iLastRelStartDay As Integer
Private m_iNextRelStartDay As Integer
Private m_bLastWorkPerRecord As Boolean
Private m_bFirstWorkPerRecord As Boolean

Public Sub CreateWorkPeriodRecSetAndObject(iShiftID As Integer)

Dim intI As Integer
Dim tempRecCnt As String

On Error GoTo CreateWorkPeriodRecSetAndObject_ERROR:

    Set m_WorkPeriodRecSet = New ADODB.Recordset
    
    With m_WorkPeriodRecSet
    
        .CursorLocation = adUseClient
        .ActiveConnection = gApp.Database.ADOConnection
        .LockType = adLockReadOnly
        .CursorType = adOpenStatic
        
        .Open "select * from " & gApp.Database.Identifier & "work_periods where shift_id = " & Trim(iShiftID) & " order by start_day, start_time"
        
        If Not (.EOF And .BOF) Then
            .MoveFirst
            AddItemToWorkPeriodFromRecSet m_WorkPeriodRecSet
        Else
            CreateFirstWorkPeriod iShiftID
        End If
        
    End With
    
Exit Sub
    
CreateWorkPeriodRecSetAndObject_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|CreateWorkPeriodRecSetAndObject"

End Sub
Public Sub WriteWorkPeriodItems(iShiftID As Integer)

Dim sSql As String
Dim i As Integer
Dim tempDept As Variant
Dim tempPaycode As Variant
Dim tempOTPaycode As Variant
Dim tempDTPaycode As Variant
Dim WorkPeriodItem As CWorkPeriodItem
Dim WorkDeletedPeriodItem As CWorkPeriodItem

On Error GoTo WriteWorkPeriodItems_ERROR:
   
For i = 1 To m_colDeletedWorkPeriods.Count

    Set WorkDeletedPeriodItem = m_colDeletedWorkPeriods.item(i)
    
    sSql = "delete from " & gApp.Database.Identifier & "WORK_PERIODS "
    sSql = sSql & "where id = '" & WorkDeletedPeriodItem.WorkPeriodID & "'"
    
    gApp.Database.ADOConnection.Execute sSql
    
Next i

For i = 1 To m_colWorkPeriods.Count

    Set WorkPeriodItem = m_colWorkPeriods.item(i)
    
    Select Case WorkPeriodItem.ItemStatus
     
        Case 0   'deleted item-- DELETE
                    
        Case 1   'existing item-- UPDATE
        
            If WorkPeriodItem.Department = "" Then
                tempDept = "null"
            Else
                tempDept = "'" & WorkPeriodItem.Department & "'"
            End If
            If WorkPeriodItem.paycode = "" Then
                tempPaycode = "null"
            Else
                tempPaycode = "'" & WorkPeriodItem.paycode & "'"
            End If
            If WorkPeriodItem.OTPaycode = "" Then
                tempOTPaycode = "null"
            Else
                tempOTPaycode = "'" & WorkPeriodItem.OTPaycode & "'"
            End If
            If WorkPeriodItem.DTPaycode = "" Then
                tempDTPaycode = "null"
            Else
                tempDTPaycode = "'" & WorkPeriodItem.DTPaycode & "'"
            End If
            
            sSql = "UPDATE " + gApp.Database.Identifier + "WORK_PERIODS set"
            sSql = sSql & " Shift_ID = " & WorkPeriodItem.ShiftID & ","
            sSql = sSql & " Department = " & tempDept & ","
            sSql = sSql & " Paycode = " & tempPaycode & ","
            sSql = sSql & " OT_Paycode = " & tempOTPaycode & ","
            sSql = sSql & " DT_Paycode = " & tempDTPaycode & ","
            sSql = sSql & " Multiplier = '" & WorkPeriodItem.Multiplier & "',"
            sSql = sSql & " Break_Adj = " & WorkPeriodItem.BreakAdj & ","
            sSql = sSql & " Min_Hours_for_Break = " & WorkPeriodItem.MinHrsBreak & ","
            sSql = sSql & " Start_Time = " & WorkPeriodItem.StartTime & ","
            sSql = sSql & " Start_Day = " & WorkPeriodItem.startDay & ","
            sSql = sSql & " Late_Clock_In_Grace = " & WorkPeriodItem.LateClkInGrace & ","
            sSql = sSql & " Clock_In_Grace = " & WorkPeriodItem.ClkInGrace & ","
            sSql = sSql & " Clock_In_Penalty = " & WorkPeriodItem.ClkInPenalty & ","
            sSql = sSql & " Rounding_In = " & WorkPeriodItem.RoundingIn & ","
            sSql = sSql & " Rounding_In_Period = " & WorkPeriodItem.RoundingInPeriod & ","
            sSql = sSql & " Rounding_In_Increment = " & WorkPeriodItem.RoundingInIncrement & ","
            sSql = sSql & " Rounding_In_Direction = " & WorkPeriodItem.RoundingInDirection & ","
            sSql = sSql & " Early_Hours_Paid = " & WorkPeriodItem.EarlyHrsPaid & ","
            sSql = sSql & " Early_Paid_Time = " & WorkPeriodItem.EarlyPaidTime & ","
            sSql = sSql & " Flex_Start = " & WorkPeriodItem.FlexStart & ","
            sSql = sSql & " Work_Hours = " & WorkPeriodItem.WorkHrs & ","
            sSql = sSql & " End_Time = " & WorkPeriodItem.EndTime & ","
            sSql = sSql & " End_Day = " & WorkPeriodItem.endday & ","
            sSql = sSql & " Early_Clock_Out_Grace = " & WorkPeriodItem.EarlyClkOutGrace & ","
            sSql = sSql & " Clock_Out_Grace = " & WorkPeriodItem.ClkOutGrace & ","
            sSql = sSql & " Clock_Out_Penalty = " & WorkPeriodItem.ClkOutPenalty & ","
            sSql = sSql & " Rounding_Out = " & WorkPeriodItem.RoundingOut & ","
            sSql = sSql & " Rounding_Out_Period = " & WorkPeriodItem.RoundingOutPeriod & ","
            sSql = sSql & " Rounding_Out_Increment = " & WorkPeriodItem.RoundingOutIncrement & ","
            sSql = sSql & " Rounding_Out_Direction = " & WorkPeriodItem.RoundingOutDirection & ","
            sSql = sSql & " Late_Hours_Paid = " & WorkPeriodItem.LateHrsPaid & ","
            sSql = sSql & " Late_Paid_Time = " & WorkPeriodItem.LatePaidTime & ","
            sSql = sSql & " Flex_End = " & WorkPeriodItem.FlexEnd & ","
            sSql = sSql & " TimeOffClock = " & WorkPeriodItem.TimeOffClock & ","
            sSql = sSql & " Break_Hours = " & WorkPeriodItem.BreakHrs & ""
            sSql = sSql & " where id = '" & WorkPeriodItem.WorkPeriodID & "'"
            
        Case 2   'added new item-- INSERT
        
            If WorkPeriodItem.Department = "" Then
                tempDept = "null"
            Else
                tempDept = "'" & WorkPeriodItem.Department & "'"
            End If
            If WorkPeriodItem.paycode = "" Then
                tempPaycode = "null"
            Else
                tempPaycode = "'" & WorkPeriodItem.paycode & "'"
            End If
            If WorkPeriodItem.OTPaycode = "" Then
                tempOTPaycode = "null"
            Else
                tempOTPaycode = "'" & WorkPeriodItem.OTPaycode & "'"
            End If
            If WorkPeriodItem.DTPaycode = "" Then
                tempDTPaycode = "null"
            Else
                tempDTPaycode = "'" & WorkPeriodItem.DTPaycode & "'"
            End If
            
            sSql = "INSERT INTO " + gApp.Database.Identifier + "WORK_PERIODS "
            sSql = sSql & "(Shift_ID,Department,Paycode,OT_Paycode,DT_Paycode,Multiplier,"
            sSql = sSql & "Break_Adj,Min_Hours_for_Break,Start_Time,Start_Day,Late_Clock_In_Grace,Clock_In_Grace,"
            sSql = sSql & "Clock_In_Penalty,Rounding_In,Rounding_In_Period,Rounding_In_Increment,Rounding_In_Direction,"
            sSql = sSql & "Early_Hours_Paid ,Early_Paid_Time,Flex_Start,Work_Hours,End_Time,End_Day,Early_Clock_Out_Grace,"
            sSql = sSql & "Clock_Out_Grace,Clock_Out_Penalty,Rounding_Out,Rounding_Out_Period,Rounding_Out_Increment,"
            sSql = sSql & "Rounding_Out_Direction ,Late_Hours_Paid ,Late_Paid_Time,Flex_End,Break_Hours,TimeOffClock)"
            sSql = sSql & " values (" & WorkPeriodItem.ShiftID & ","
            sSql = sSql & "" & tempDept & ","
            sSql = sSql & "" & tempPaycode & ","
            sSql = sSql & "" & tempOTPaycode & ","
            sSql = sSql & "" & tempDTPaycode & ","
            sSql = sSql & "'" & WorkPeriodItem.Multiplier & "',"
            sSql = sSql & "" & WorkPeriodItem.BreakAdj & ","
            sSql = sSql & "" & WorkPeriodItem.MinHrsBreak & ","
            sSql = sSql & "" & WorkPeriodItem.StartTime & ","
            sSql = sSql & "" & WorkPeriodItem.startDay & ","
            sSql = sSql & "" & WorkPeriodItem.LateClkInGrace & ","
            sSql = sSql & "" & WorkPeriodItem.ClkInGrace & ","
            sSql = sSql & "" & WorkPeriodItem.ClkInPenalty & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingIn & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingInPeriod & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingInIncrement & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingInDirection & ","
            sSql = sSql & "" & WorkPeriodItem.EarlyHrsPaid & ","
            sSql = sSql & "" & WorkPeriodItem.EarlyPaidTime & ","
            sSql = sSql & "" & WorkPeriodItem.FlexStart & ","
            sSql = sSql & "" & WorkPeriodItem.WorkHrs & ","
            sSql = sSql & "" & WorkPeriodItem.EndTime & ","
            sSql = sSql & "" & WorkPeriodItem.endday & ","
            sSql = sSql & "" & WorkPeriodItem.EarlyClkOutGrace & ","
            sSql = sSql & "" & WorkPeriodItem.ClkOutGrace & ","
            sSql = sSql & "" & WorkPeriodItem.ClkOutPenalty & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingOut & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingOutPeriod & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingOutIncrement & ","
            sSql = sSql & "" & WorkPeriodItem.RoundingOutDirection & ","
            sSql = sSql & "" & WorkPeriodItem.LateHrsPaid & ","
            sSql = sSql & "" & WorkPeriodItem.LatePaidTime & ","
            sSql = sSql & "" & WorkPeriodItem.FlexEnd & ","
            sSql = sSql & "" & WorkPeriodItem.BreakHrs & ","
            sSql = sSql & "" & WorkPeriodItem.TimeOffClock & ")"
             
    End Select
    
    gApp.Database.ADOConnection.Execute sSql
     
Next i

Exit Sub
WriteWorkPeriodItems_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|WriteWorkPeriodItems"

End Sub
Public Sub AddItemToWorkPeriod(iShiftID As Integer)
    
Dim iLastMinutesOut As Integer
Dim iDiffMinutesOut As Integer
Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo AddItemToWorkPeriod_ERROR:

Set WorkPeriodItem = New CWorkPeriodItem

    m_CurrentItem = m_colWorkPeriods.Count
    
    GetLastTimeOut
    
    iLastMinutesOut = m_iLastMinutesOut
    
    With WorkPeriodItem
    
        .StartTime = iLastMinutesOut + 1
        
        If (iLastMinutesOut + 1) < m_iLastMinutesIn Then
            .startDay = m_iLastRelStartDay + 1
        End If
            
            'between 8:00 and 11:59 of next day
        If iLastMinutesOut >= 1200 And m_iLastRelEndDay = 2 Then
            iDiffMinutesOut = 1439 - iLastMinutesOut
            .endday = m_iLastRelEndDay
            .startDay = m_iLastRelEndDay
        Else
            iDiffMinutesOut = 240
            If iLastMinutesOut + iDiffMinutesOut > 1400 Then
                iLastMinutesOut = iLastMinutesOut - 1440
                If m_iLastRelStartDay < 2 Then
                    .startDay = m_iLastRelStartDay
                    .endday = m_iLastRelEndDay + 1
                Else
                    .startDay = 2
                    .endday = 2
                End If
            Else
                .endday = m_iLastRelEndDay
                .startDay = m_iLastRelEndDay
            End If
        End If
    
        .EndTime = iLastMinutesOut + iDiffMinutesOut
        
        .WorkPeriodID = gApp.GetMaxID("work_periods")
        .ShiftID = iShiftID
        .ItemStatus = 2 'adding new item
        .Department = ""
        .paycode = ""
        .OTPaycode = ""
        .DTPaycode = ""
        .Multiplier = "01.00"
        .BreakAdj = 60
        .MinHrsBreak = 240
        .LateClkInGrace = 0
        .ClkInGrace = 10
        .ClkInPenalty = 0
        .RoundingIn = 0
        .RoundingInPeriod = 0
        .RoundingInIncrement = 0
        .RoundingInDirection = 0
        .EarlyHrsPaid = 0
        .EarlyPaidTime = 60
        .FlexStart = 0
        .WorkHrs = 0
        .EarlyClkOutGrace = 0
        .ClkOutGrace = 10
        .ClkOutPenalty = 0
        .RoundingOut = 0
        .RoundingOutPeriod = 0
        .RoundingOutIncrement = 0
        .RoundingOutDirection = 0
        .LateHrsPaid = 0
        .LatePaidTime = 60
        .FlexEnd = 0
        .BreakHrs = 0
        .TimeOffClock = 0
    
    End With
    
    m_colWorkPeriods.Add WorkPeriodItem
    m_CurrentItem = m_colWorkPeriods.Count

Exit Sub
    
AddItemToWorkPeriod_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|AddItemToWorkPeriod"

End Sub

Public Sub AddItemToWorkPeriodFromRecSet(WorkPeriodRecSet As ADODB.Recordset)

Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo AddItemToWorkPeriodFromRecSet_ERROR:

    Set m_colWorkPeriods = Nothing
    Set m_colWorkPeriods = New Collection
    
    Set m_colDeletedWorkPeriods = Nothing
    Set m_colDeletedWorkPeriods = New Collection
    
    WorkPeriodRecSet.MoveFirst
    
    Do While WorkPeriodRecSet.EOF = False
        
        Set WorkPeriodItem = New CWorkPeriodItem
    
        With WorkPeriodItem
        
            .WorkPeriodID = WorkPeriodRecSet!id
            .ShiftID = WorkPeriodRecSet!Shift_ID
            .ItemStatus = 1 'existing item
            
            If IsNull(WorkPeriodRecSet!Department) Then
                .Department = ""
            Else
                .Department = WorkPeriodRecSet!Department
            End If
            If IsNull(WorkPeriodRecSet!paycode) Then
                .paycode = ""
            Else
                .paycode = WorkPeriodRecSet!paycode
            End If
            If IsNull(WorkPeriodRecSet!OT_Paycode) Then
                .OTPaycode = ""
            Else
                .OTPaycode = WorkPeriodRecSet!OT_Paycode
            End If
            If IsNull(WorkPeriodRecSet!DT_Paycode) Then
                .DTPaycode = ""
            Else
                .DTPaycode = WorkPeriodRecSet!DT_Paycode
            End If

            .Multiplier = WorkPeriodRecSet!Multiplier
            .BreakAdj = WorkPeriodRecSet!Break_Adj
            .MinHrsBreak = WorkPeriodRecSet!Min_Hours_for_Break
            .TimeOffClock = WorkPeriodRecSet!TimeOffClock
            
            .StartTime = WorkPeriodRecSet!Start_Time
            .startDay = WorkPeriodRecSet!start_Day
            .LateClkInGrace = WorkPeriodRecSet!Late_Clock_In_Grace
            .ClkInGrace = WorkPeriodRecSet!Clock_In_Grace
            .ClkInPenalty = WorkPeriodRecSet!Clock_In_Penalty
            .RoundingIn = WorkPeriodRecSet!Rounding_In
            .RoundingInPeriod = WorkPeriodRecSet!Rounding_In_Period
            .RoundingInIncrement = WorkPeriodRecSet!Rounding_In_Increment
            .RoundingInDirection = WorkPeriodRecSet!Rounding_In_Direction
            .EarlyHrsPaid = WorkPeriodRecSet!Early_Hours_Paid
            .EarlyPaidTime = WorkPeriodRecSet!Early_Paid_Time
            .FlexStart = WorkPeriodRecSet!Flex_Start
            .WorkHrs = WorkPeriodRecSet!Work_Hours
            
            .EndTime = WorkPeriodRecSet!end_time
            .endday = WorkPeriodRecSet!end_Day
            .EarlyClkOutGrace = WorkPeriodRecSet!Early_Clock_Out_Grace
            .ClkOutGrace = WorkPeriodRecSet!Clock_Out_Grace
            .ClkOutPenalty = WorkPeriodRecSet!Clock_Out_Penalty
            .RoundingOut = WorkPeriodRecSet!Rounding_Out
            .RoundingOutPeriod = WorkPeriodRecSet!Rounding_Out_Period
            .RoundingOutIncrement = WorkPeriodRecSet!Rounding_Out_Increment
            .RoundingOutDirection = WorkPeriodRecSet!Rounding_Out_Direction
            .LateHrsPaid = WorkPeriodRecSet!Late_Hours_Paid
            .LatePaidTime = WorkPeriodRecSet!Late_Paid_Time
            .FlexEnd = WorkPeriodRecSet!Flex_End
            .BreakHrs = WorkPeriodRecSet!Break_Hours
        
        End With
        
        m_colWorkPeriods.Add WorkPeriodItem

        WorkPeriodRecSet.MoveNext
        
    Loop

    m_CurrentItem = m_colWorkPeriods.Count

Exit Sub
    
AddItemToWorkPeriodFromRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|AddItemToWorkPeriodFromRecSet"

End Sub

Public Sub CreateFirstWorkPeriod(iShiftID)

Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo CreateFirstWorkPeriod_ERROR:

    Set m_colWorkPeriods = Nothing
    Set m_colWorkPeriods = New Collection
        
    Set m_colDeletedWorkPeriods = Nothing
    Set m_colDeletedWorkPeriods = New Collection
        
    Set WorkPeriodItem = New CWorkPeriodItem

    With WorkPeriodItem
    
        .WorkPeriodID = gApp.GetMaxID("work_periods")
        .ShiftID = iShiftID
        .ItemStatus = 2 'add new item
        .Department = ""
        .paycode = ""
        .OTPaycode = ""
        .DTPaycode = ""
        .Multiplier = "01.00"
        .BreakAdj = 60
        .MinHrsBreak = 240
        
        .StartTime = 480
        .startDay = 1
        .LateClkInGrace = 0
        .ClkInGrace = 10
        .ClkInPenalty = 0
        .RoundingIn = 0
        .RoundingInPeriod = 0
        .RoundingInIncrement = 0
        .RoundingInDirection = 0
        .EarlyHrsPaid = 0
        .EarlyPaidTime = 60
        .FlexStart = 0
        .WorkHrs = 0
        
        .EndTime = 720
        .endday = 1
        .EarlyClkOutGrace = 0
        .ClkOutGrace = 10
        .ClkOutPenalty = 0
        .RoundingOut = 0
        .RoundingOutPeriod = 0
        .RoundingOutIncrement = 0
        .RoundingOutDirection = 0
        .LateHrsPaid = 0
        .LatePaidTime = 60
        .FlexEnd = 0
        .BreakHrs = 0
        .TimeOffClock = 0
    
    End With
    
    m_colWorkPeriods.Add WorkPeriodItem
    m_CurrentItem = m_colWorkPeriods.Count

Exit Sub
    
CreateFirstWorkPeriod_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|CreateFirstWorkPeriod"

End Sub

Public Function GetCurrentWorkPeriodItem() As CWorkPeriodItem

    Set GetCurrentWorkPeriodItem = m_colWorkPeriods.item(m_CurrentItem)
    
End Function
Public Function GetCurrentWorkPeriodItemIndex() As Integer

    GetCurrentWorkPeriodItemIndex = m_CurrentItem
    
End Function

Public Function GetWorkPeriodItemCount() As Integer

    GetWorkPeriodItemCount = m_colWorkPeriods.Count
    
End Function

Public Function MoveToWorkPeriodItem(Nbr As Integer)

    m_colWorkPeriods.item (Nbr)
    m_CurrentItem = Nbr
    
End Function

Public Sub GetNextTimeIn() 'for an edit only

Dim iRecord As Integer
Dim iRecCount As Integer
Dim iNextMinutesIn As Integer
Dim WorkPeriodItem As CWorkPeriodItem
        
On Error GoTo GetNextTimeIn_ERROR:

    Set WorkPeriodItem = GetCurrentWorkPeriodItem

    iRecord = m_CurrentItem
    iRecCount = m_colWorkPeriods.Count
    
    If iRecord = iRecCount Then   'if last record - exit sub
        m_bLastWorkPerRecord = True
        Exit Sub
    Else
        m_bLastWorkPerRecord = False
    End If
        
    Set WorkPeriodItem = m_colWorkPeriods.item(m_CurrentItem + 1)
    
    iNextMinutesIn = WorkPeriodItem.EndTime
    m_sNextTimeIn = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.StartTime), "hh:mm AMPM")
    m_iNextRelStartDay = WorkPeriodItem.startDay

    Set WorkPeriodItem = m_colWorkPeriods.item(m_CurrentItem)

Exit Sub
    
GetNextTimeIn_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|GetNextTimeIn"

End Sub

Public Sub GetPreviousTimeOut()

Dim iRecord As Integer
Dim iRecCount As Integer
Dim sLastTimeIn As String
Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo GetPreviousTimeOut_ERROR:

    Set WorkPeriodItem = GetCurrentWorkPeriodItem

    iRecord = m_CurrentItem
    iRecCount = m_colWorkPeriods.Count
    
    'if first record, no need to check previous- exit sub
    If iRecord < 2 Then
        m_bFirstWorkPerRecord = True
        Exit Sub
    Else
        m_bFirstWorkPerRecord = False
    End If

    Set WorkPeriodItem = m_colWorkPeriods.item(m_CurrentItem - 1)

    m_iLastMinutesOut = WorkPeriodItem.EndTime
    m_sLastTimeOut = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.EndTime), "hh:mm AMPM")
    m_iLastMinutesIn = WorkPeriodItem.StartTime
    sLastTimeIn = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.StartTime), "hh:mm AMPM")
    m_iLastRelEndDay = WorkPeriodItem.endday
    m_iLastRelStartDay = WorkPeriodItem.startDay
        
Exit Sub
    
GetPreviousTimeOut_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|GetPreviousTimeOut"

End Sub
Public Sub GetLastTimeOut()

Dim iRecord As Integer
Dim iRecCount As Integer
Dim sLastTimeIn As String
Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo GetLastTimeOut_ERROR:

    Set WorkPeriodItem = m_colWorkPeriods.item(m_colWorkPeriods.Count)

    m_iLastMinutesOut = WorkPeriodItem.EndTime
    m_sLastTimeOut = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.EndTime), "hh:mm AMPM")
    m_iLastMinutesIn = WorkPeriodItem.StartTime
    sLastTimeIn = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.StartTime), "hh:mm AMPM")
    m_iLastRelEndDay = WorkPeriodItem.endday
    m_iLastRelStartDay = WorkPeriodItem.startDay
       
Exit Sub
    
GetLastTimeOut_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|GetLastTimeOut"

End Sub

Public Property Get LastWorkPerRecord() As Variant

    LastWorkPerRecord = m_bLastWorkPerRecord
    
End Property
Public Property Get FirstWorkPerRecord() As Variant

    FirstWorkPerRecord = m_bFirstWorkPerRecord
    
End Property
Public Property Get NextTimeIn() As Variant

    NextTimeIn = m_sNextTimeIn
    
End Property
Public Property Get LastTimeOut() As Variant

    LastTimeOut = m_sLastTimeOut
    
End Property
Public Property Get LastMinutesOut() As Variant

    LastMinutesOut = m_iLastMinutesOut

End Property
Public Property Get LastMinutesIn() As Variant

    LastMinutesIn = m_iLastMinutesIn

End Property

Public Property Get LastRelEndDay() As Variant

    LastRelEndDay = m_iLastRelEndDay
    
End Property
Public Property Get NextRelStartDay() As Variant

    NextRelStartDay = m_iNextRelStartDay
    
End Property

Private Sub Class_Initialize()

    Set m_Utility = New cUtility
    
    m_bLastWorkPerRecord = False
    m_bFirstWorkPerRecord = False
    
End Sub
Public Function CheckForFinalWorkPeriod() As Boolean

Dim iLastMinutesOut As Integer
Dim sLastTimeOut As String
Dim iLastMinutesIn As Integer
Dim sLastTimeIn As String
Dim iLastRelEndDay As Integer
Dim iLastRelStartDay As Integer
Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo CheckForFinalWorkPeriod_ERROR:

    Set WorkPeriodItem = m_colWorkPeriods.item(m_colWorkPeriods.Count)
    
    iLastMinutesOut = WorkPeriodItem.EndTime
    sLastTimeOut = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.EndTime), "hh:mm AMPM")
    iLastMinutesIn = WorkPeriodItem.StartTime
    sLastTimeIn = Format(m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.StartTime), "hh:mm AMPM")

    iLastRelEndDay = WorkPeriodItem.endday
    iLastRelStartDay = WorkPeriodItem.startDay

    If iLastMinutesOut = 1439 And iLastRelEndDay = 2 Then
        CheckForFinalWorkPeriod = False
    Else
        CheckForFinalWorkPeriod = True
    End If

Exit Function
    
CheckForFinalWorkPeriod_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|CheckForFinalWorkPeriod"

End Function

Public Sub DeleteWorkPeriod()

Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo DeleteWorkPeriod_ERROR:

    Set WorkPeriodItem = GetCurrentWorkPeriodItem

    WorkPeriodItem.ItemStatus = 0  'delete item

    m_colDeletedWorkPeriods.Add WorkPeriodItem

    m_colWorkPeriods.Remove (m_CurrentItem)
    
    If m_CurrentItem <> 1 Then
        m_CurrentItem = m_CurrentItem - 1
    End If

Exit Sub
    
DeleteWorkPeriod_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CWorkPeriods|DeleteWorkPeriod"

End Sub
