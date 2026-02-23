VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CCurrentUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Lastname As String
Private m_FirstName As String
Private m_UserID As String

Private m_AttOfficer As Boolean
Private m_DeleteRows As Boolean
Private m_ExportPay As Boolean
Private m_InsertRows As Boolean
Private m_PayOfficer As Boolean
Private m_Reports As Boolean
Private m_Editdate As Boolean
Private m_EditMemo As Boolean
Private m_EditDept As Boolean
Private m_EditClockTime As Boolean
Private m_EditInOut As Boolean
Private m_FutureEvent As Boolean
Private m_SchedOverride As Boolean
Private m_AutoSel_AllDepts As Boolean
Private m_AutoSel_AllEmps As Boolean
Private m_AutoSel_DateRange As Boolean
Private m_AutoSel_PayPeriod As Integer
Private m_AutoSel_RelPayPeriod As Single
Private m_Enable_EmpSel As Boolean
Private m_Enable_DeptSel As Boolean
Private m_TimePeriodLock As Boolean
Private m_TimePeriodLockAccess As Boolean
Private m_PTO_Access As Boolean

Private m_AssocMain As Integer
Private m_UserMain As Integer
Private m_SchMain As Integer
Private m_ShiftMain As Integer
Private m_PayCode As Integer
Private m_DeptMain As Integer
Private m_EmplyClass As Integer
Private m_SysConfig As Integer
Private m_PayPeriod As Integer
Private m_CostCenter As Integer
Private m_AttendCode As Integer
Private m_ShiftDiff As Integer



Public Property Get ShiftMain() As Variant
    
    ShiftMain = m_ShiftMain

End Property

Public Property Let ShiftMain(ByVal vNewValue As Variant)

    m_ShiftMain = vNewValue

End Property

Public Property Get DeleteRows() As Variant

    DeleteRows = m_DeleteRows
    
End Property

Public Property Let DeleteRows(ByVal vNewValue As Variant)

    m_DeleteRows = vNewValue
    
End Property

Public Property Get InsertRows() As Variant

    InsertRows = m_InsertRows
    
End Property

Public Property Let InsertRows(ByVal vNewValue As Variant)

    m_InsertRows = vNewValue
    
End Property

Public Property Get AttOfficer() As Variant

    AttOfficer = m_AttOfficer
    
End Property

Public Property Let AttOfficer(ByVal vNewValue As Variant)

    m_AttOfficer = vNewValue
    
End Property

Public Property Get PayOfficer() As Variant

    PayOfficer = m_PayOfficer
    
End Property

Public Property Let PayOfficer(ByVal vNewValue As Variant)

    m_PayOfficer = vNewValue
    
End Property

Public Property Get EditDept() As Variant

    EditDept = m_EditDept
    
End Property

Public Property Let EditDept(ByVal vNewValue As Variant)

    m_EditDept = vNewValue
    
End Property

Public Property Get UserMain() As Variant

    UserMain = m_UserMain
    
End Property

Public Property Let UserMain(ByVal vNewValue As Variant)

    m_UserMain = vNewValue
    
End Property

Public Property Get AssocMain() As Variant

    AssocMain = m_AssocMain
    
End Property

Public Property Let AssocMain(ByVal vNewValue As Variant)

    m_AssocMain = vNewValue
    
End Property

Public Property Get ExportPay() As Variant

    ExportPay = m_ExportPay
    
End Property

Public Property Let ExportPay(ByVal vNewValue As Variant)

    m_ExportPay = vNewValue
    
End Property

Public Property Get EditClockTime() As Variant

    EditClockTime = m_EditClockTime
    
End Property

Public Property Let EditClockTime(ByVal vNewValue As Variant)

    m_EditClockTime = vNewValue
    
End Property


Public Property Get EditInOut() As Variant

    EditInOut = m_EditInOut
    
End Property

Public Property Let EditInOut(ByVal vNewValue As Variant)

    m_EditInOut = vNewValue
    
End Property
Public Property Get EditMemo() As Variant

    EditMemo = m_EditMemo
    
End Property

Public Property Let EditMemo(ByVal vNewValue As Variant)

    m_EditMemo = vNewValue
    
End Property

Public Property Get UserID() As Variant
    
    UserID = m_UserID

End Property

Public Property Let UserID(ByVal vNewValue As Variant)

    m_UserID = vNewValue
    
End Property

Public Property Get SchMain() As Variant
    
    SchMain = m_SchMain

End Property

Public Property Let SchMain(ByVal vNewValue As Variant)

    m_SchMain = vNewValue

End Property

Public Property Get Lastname() As Variant

    Lastname = m_Lastname
    
End Property

Public Property Let Lastname(ByVal vNewValue As Variant)

    m_Lastname = vNewValue
    
End Property

Public Property Get FirstName() As Variant

    FirstName = m_FirstName

End Property

Public Property Let FirstName(ByVal vNewValue As Variant)

    m_FirstName = vNewValue
    
End Property

Public Property Get Reports() As Variant

    Reports = m_Reports
    
End Property

Public Property Let Reports(ByVal vNewValue As Variant)

    m_Reports = vNewValue

End Property

Public Property Get paycode() As Variant

    paycode = m_PayCode
    
End Property

Public Property Let paycode(ByVal vNewValue As Variant)

    m_PayCode = vNewValue
    
End Property

Public Property Get DeptMain() As Variant

    DeptMain = m_DeptMain
    
End Property

Public Property Let DeptMain(ByVal vNewValue As Variant)

    m_DeptMain = vNewValue
    
End Property

Public Property Get EmplyClass() As Variant

    EmplyClass = m_EmplyClass
    
End Property

Public Property Let EmplyClass(ByVal vNewValue As Variant)

    m_EmplyClass = vNewValue
    
End Property

Public Property Get Editdate() As Variant

    Editdate = m_Editdate
    
End Property

Public Property Let Editdate(ByVal vNewValue As Variant)

    m_Editdate = vNewValue
    
End Property

Public Property Get SysConfig() As Variant

    SysConfig = m_SysConfig
    
End Property

Public Property Let SysConfig(ByVal vNewValue As Variant)

    m_SysConfig = vNewValue
    
End Property
Public Property Get PayPeriod() As Variant

    PayPeriod = m_PayPeriod
    
End Property

Public Property Let PayPeriod(ByVal vNewValue As Variant)

    m_PayPeriod = vNewValue
    
End Property
Public Property Get CostCenter() As Variant

    CostCenter = m_CostCenter
    
End Property

Public Property Let CostCenter(ByVal vNewValue As Variant)

    m_CostCenter = vNewValue
    
End Property
Public Property Get AttendCode() As Variant

    AttendCode = m_AttendCode
    
End Property

Public Property Let AttendCode(ByVal vNewValue As Variant)

    m_AttendCode = vNewValue
    
End Property
Public Property Get ShiftDiff() As Variant

    ShiftDiff = m_ShiftDiff
    
End Property

Public Property Let ShiftDiff(ByVal vNewValue As Variant)

    m_ShiftDiff = vNewValue
    
End Property

Public Property Get FutureEvent() As Variant

    FutureEvent = m_FutureEvent
    
End Property

Public Property Let FutureEvent(ByVal vNewValue As Variant)

    m_FutureEvent = vNewValue
    
End Property

Public Property Get SchedOverride() As Variant

    SchedOverride = m_SchedOverride
    
End Property

Public Property Let SchedOverride(ByVal vNewValue As Variant)

    m_SchedOverride = vNewValue
    
End Property

Public Property Get AutoSel_AllDepts() As Variant

    AutoSel_AllDepts = m_AutoSel_AllDepts
    
End Property

Public Property Let AutoSel_AllDepts(ByVal vNewValue As Variant)

    m_AutoSel_AllDepts = vNewValue
    
End Property

Public Property Get AutoSel_AllEmps() As Variant

    AutoSel_AllEmps = m_AutoSel_AllEmps
    
End Property

Public Property Let AutoSel_AllEmps(ByVal vNewValue As Variant)

    m_AutoSel_AllEmps = vNewValue
    
End Property

Public Property Get AutoSel_DateRange() As Variant

    AutoSel_DateRange = m_AutoSel_DateRange
    
End Property

Public Property Let AutoSel_DateRange(ByVal vNewValue As Variant)

    m_AutoSel_DateRange = vNewValue
    
End Property
Public Property Get AutoSel_PayPeriod() As Variant

    AutoSel_PayPeriod = m_AutoSel_PayPeriod
    
End Property

Public Property Let AutoSel_PayPeriod(ByVal vNewValue As Variant)

    m_AutoSel_PayPeriod = vNewValue
    
End Property

Public Property Get AutoSel_RelPayPeriod() As Variant

    AutoSel_RelPayPeriod = m_AutoSel_RelPayPeriod
    
End Property

Public Property Let AutoSel_RelPayPeriod(ByVal vNewValue As Variant)

    m_AutoSel_RelPayPeriod = vNewValue
    
End Property

Public Property Get Enable_EmpSel() As Variant

    Enable_EmpSel = m_Enable_EmpSel
    
End Property

Public Property Let Enable_EmpSel(ByVal vNewValue As Variant)

    m_Enable_EmpSel = vNewValue
    
End Property

Public Property Get Enable_DeptSel() As Variant

    Enable_DeptSel = m_Enable_DeptSel
    
End Property

Public Property Let Enable_DeptSel(ByVal vNewValue As Variant)

    m_Enable_DeptSel = vNewValue
    
End Property

Public Property Get TimePeriodLock() As Variant

    TimePeriodLock = m_TimePeriodLock
    
End Property

Public Property Let TimePeriodLock(ByVal vNewValue As Variant)

    m_TimePeriodLock = vNewValue
    
End Property

Public Property Get PTO_Access() As Variant

    PTO_Access = m_PTO_Access
    
End Property

Public Property Let PTO_Access(ByVal vNewValue As Variant)

    m_PTO_Access = vNewValue
    
End Property




Public Property Get TimePeriodLockAccess() As Variant

    TimePeriodLockAccess = m_TimePeriodLockAccess
    
End Property

Public Property Let TimePeriodLockAccess(ByVal vNewValue As Variant)

    m_TimePeriodLockAccess = vNewValue
    
End Property
