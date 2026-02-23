VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CWorkPeriodItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' general record field variables
Private m_ID As Integer
Private m_ShiftID As Integer
Private m_Department As String
Private m_PayCode As String
Private m_OTPaycode As String
Private m_DTPaycode As String
Private m_Multiplier As String
Private m_BreakAdj As Integer
Private m_MinHrsBreak As Integer
Private m_ItemStatus As Integer
Private m_TimeOffClock As Integer
' START variables
Private m_StartTime As Integer
Private m_StartDay As Integer
Private m_LateClkInGrace As Integer
Private m_ClkInGrace As Integer
Private m_ClkInPenalty As Integer
Private m_RoundingIn As Integer
Private m_RoundingInPeriod As Integer
Private m_RoundingInIncrement As Integer
Private m_RoundingInDirection As Integer
Private m_EarlyHrsPaid As Integer
Private m_EarlyPaidTime As Integer
Private m_FlexStart As Integer
Private m_WorkHrs As Integer
' END variables
Private m_EndTime As Integer
Private m_EndDay As Integer
Private m_EarlyClkOutGrace As Integer
Private m_ClkOutGrace As Integer
Private m_ClkOutPenalty As Integer
Private m_RoundingOut As Integer
Private m_RoundingOutPeriod As Integer
Private m_RoundingOutIncrement As Integer
Private m_RoundingOutDirection As Integer
Private m_LateHrsPaid As Integer
Private m_LatePaidTime As Integer
Private m_FlexEnd As Integer
Private m_BreakHrs As Integer

Public Property Get WorkPeriodID() As Variant

    WorkPeriodID = m_ID
    
End Property

Public Property Let WorkPeriodID(ByVal vNewValue As Variant)

    m_ID = Trim(vNewValue)
    
End Property

Public Property Get ItemStatus() As Variant

    ItemStatus = m_ItemStatus
    
End Property

Public Property Let ItemStatus(ByVal vNewValue As Variant)

    m_ItemStatus = Trim(vNewValue)
    
End Property

Public Property Get ShiftID() As Variant

    ShiftID = m_ShiftID
    
End Property

Public Property Let ShiftID(ByVal vNewValue As Variant)

    m_ShiftID = Trim(vNewValue)
    
End Property

Public Property Get Department() As Variant

    Department = m_Department
    
End Property

Public Property Let Department(ByVal vNewValue As Variant)

    m_Department = Trim(vNewValue)
    
End Property

Public Property Get paycode() As Variant

    paycode = m_PayCode
    
End Property

Public Property Let paycode(ByVal vNewValue As Variant)

    m_PayCode = Trim(vNewValue)
    
End Property

Public Property Get OTPaycode() As Variant

    OTPaycode = m_OTPaycode
    
End Property

Public Property Let OTPaycode(ByVal vNewValue As Variant)

    m_OTPaycode = Trim(vNewValue)
    
End Property

Public Property Get DTPaycode() As Variant

    DTPaycode = m_DTPaycode
    
End Property

Public Property Let DTPaycode(ByVal vNewValue As Variant)

    m_DTPaycode = Trim(vNewValue)
    
End Property

Public Property Get Multiplier() As Variant

    Multiplier = m_Multiplier
    
End Property

Public Property Let Multiplier(ByVal vNewValue As Variant)

    m_Multiplier = Trim(vNewValue)
    
End Property

Public Property Get BreakAdj() As Variant

    BreakAdj = m_BreakAdj
    
End Property

Public Property Let BreakAdj(ByVal vNewValue As Variant)

    m_BreakAdj = Trim(vNewValue)
    
End Property
Public Property Get MinHrsBreak() As Variant

    MinHrsBreak = m_MinHrsBreak
    
End Property

Public Property Let MinHrsBreak(ByVal vNewValue As Variant)

    m_MinHrsBreak = Trim(vNewValue)
    
End Property

'*********************************************
'START record field properties               *
'*********************************************

Public Property Get StartTime() As Variant

    StartTime = m_StartTime
    
End Property

Public Property Let StartTime(ByVal vNewValue As Variant)

    m_StartTime = Trim(vNewValue)
    
End Property
Public Property Get startDay() As Variant

    startDay = m_StartDay
    
End Property

Public Property Let startDay(ByVal vNewValue As Variant)

    m_StartDay = Trim(vNewValue)
    
End Property

Public Property Get LateClkInGrace() As Variant

    LateClkInGrace = m_LateClkInGrace
    
End Property

Public Property Let LateClkInGrace(ByVal vNewValue As Variant)

    m_LateClkInGrace = Trim(vNewValue)
    
End Property
Public Property Get ClkInGrace() As Variant

    ClkInGrace = m_ClkInGrace
    
End Property

Public Property Let ClkInGrace(ByVal vNewValue As Variant)

    m_ClkInGrace = Trim(vNewValue)
    
End Property

Public Property Get ClkInPenalty() As Variant

    ClkInPenalty = m_ClkInPenalty
    
End Property

Public Property Let ClkInPenalty(ByVal vNewValue As Variant)

    m_ClkInPenalty = Trim(vNewValue)
    
End Property
Public Property Get RoundingIn() As Variant

    RoundingIn = m_RoundingIn
    
End Property

Public Property Let RoundingIn(ByVal vNewValue As Variant)

    m_RoundingIn = Trim(vNewValue)
    
End Property
Public Property Get RoundingInPeriod() As Variant

    RoundingInPeriod = m_RoundingInPeriod
    
End Property

Public Property Let RoundingInPeriod(ByVal vNewValue As Variant)

    m_RoundingInPeriod = Trim(vNewValue)
    
End Property

Public Property Get RoundingInIncrement() As Variant

    RoundingInIncrement = m_RoundingInIncrement
    
End Property

Public Property Let RoundingInIncrement(ByVal vNewValue As Variant)

    m_RoundingInIncrement = Trim(vNewValue)
    
End Property

Public Property Get RoundingInDirection() As Variant

    RoundingInDirection = m_RoundingInDirection
    
End Property

Public Property Let RoundingInDirection(ByVal vNewValue As Variant)

    m_RoundingInDirection = Trim(vNewValue)
    
End Property
Public Property Get EarlyHrsPaid() As Variant

    EarlyHrsPaid = m_EarlyHrsPaid
    
End Property

Public Property Let EarlyHrsPaid(ByVal vNewValue As Variant)

    m_EarlyHrsPaid = Trim(vNewValue)
    
End Property

Public Property Get EarlyPaidTime() As Variant

    EarlyPaidTime = m_EarlyPaidTime
    
End Property

Public Property Let EarlyPaidTime(ByVal vNewValue As Variant)

    m_EarlyPaidTime = Trim(vNewValue)
    
End Property
Public Property Get FlexStart() As Variant

    FlexStart = m_FlexStart
    
End Property

Public Property Let FlexStart(ByVal vNewValue As Variant)

    m_FlexStart = Trim(vNewValue)
    
End Property
Public Property Get WorkHrs() As Variant

    WorkHrs = m_WorkHrs
    
End Property

Public Property Let WorkHrs(ByVal vNewValue As Variant)

    m_WorkHrs = Trim(vNewValue)
    
End Property

'*********************************************
'END record field properties                 *
'*********************************************

Public Property Get EndTime() As Variant

    EndTime = m_EndTime
    
End Property

Public Property Let EndTime(ByVal vNewValue As Variant)

    m_EndTime = Trim(vNewValue)
    
End Property
Public Property Get endday() As Variant

    endday = m_EndDay
    
End Property

Public Property Let endday(ByVal vNewValue As Variant)

    m_EndDay = Trim(vNewValue)
    
End Property

Public Property Get EarlyClkOutGrace() As Variant

    EarlyClkOutGrace = m_EarlyClkOutGrace
    
End Property

Public Property Let EarlyClkOutGrace(ByVal vNewValue As Variant)

    m_EarlyClkOutGrace = Trim(vNewValue)
    
End Property
Public Property Get ClkOutGrace() As Variant

    ClkOutGrace = m_ClkOutGrace
    
End Property

Public Property Let ClkOutGrace(ByVal vNewValue As Variant)

    m_ClkOutGrace = Trim(vNewValue)
    
End Property

Public Property Get ClkOutPenalty() As Variant

    ClkOutPenalty = m_ClkOutPenalty
    
End Property

Public Property Let ClkOutPenalty(ByVal vNewValue As Variant)

    m_ClkOutPenalty = Trim(vNewValue)
    
End Property
Public Property Get RoundingOut() As Variant

    RoundingOut = m_RoundingOut
    
End Property

Public Property Let RoundingOut(ByVal vNewValue As Variant)

    m_RoundingOut = Trim(vNewValue)
    
End Property
Public Property Get RoundingOutPeriod() As Variant

    RoundingOutPeriod = m_RoundingOutPeriod
    
End Property

Public Property Let RoundingOutPeriod(ByVal vNewValue As Variant)

    m_RoundingOutPeriod = Trim(vNewValue)
    
End Property

Public Property Get RoundingOutIncrement() As Variant

    RoundingOutIncrement = m_RoundingOutIncrement
    
End Property

Public Property Let RoundingOutIncrement(ByVal vNewValue As Variant)

    m_RoundingOutIncrement = Trim(vNewValue)
    
End Property

Public Property Get RoundingOutDirection() As Variant

    RoundingOutDirection = m_RoundingOutDirection
    
End Property

Public Property Let RoundingOutDirection(ByVal vNewValue As Variant)

    m_RoundingOutDirection = Trim(vNewValue)
    
End Property
Public Property Get LateHrsPaid() As Variant

    LateHrsPaid = m_LateHrsPaid
    
End Property

Public Property Let LateHrsPaid(ByVal vNewValue As Variant)

    m_LateHrsPaid = Trim(vNewValue)
    
End Property

Public Property Get LatePaidTime() As Variant

    LatePaidTime = m_LatePaidTime
    
End Property

Public Property Let LatePaidTime(ByVal vNewValue As Variant)

    m_LatePaidTime = Trim(vNewValue)
    
End Property
Public Property Get FlexEnd() As Variant

    FlexEnd = m_FlexEnd
    
End Property

Public Property Let FlexEnd(ByVal vNewValue As Variant)

    m_FlexEnd = Trim(vNewValue)
    
End Property
Public Property Get BreakHrs() As Variant

    BreakHrs = m_BreakHrs
    
End Property

Public Property Let BreakHrs(ByVal vNewValue As Variant)

    m_BreakHrs = Trim(vNewValue)
    
End Property




Public Property Get TimeOffClock() As Variant

    TimeOffClock = m_TimeOffClock
    
End Property

Public Property Let TimeOffClock(ByVal vNewValue As Variant)

    m_TimeOffClock = vNewValue

End Property
