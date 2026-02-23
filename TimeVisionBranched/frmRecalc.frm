VERSION 5.00
Begin VB.Form frmRecalc 
   Caption         =   "Recalculate Times"
   ClientHeight    =   5970
   ClientLeft      =   3255
   ClientTop       =   2775
   ClientWidth     =   7335
   Icon            =   "frmRecalc.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5970
   ScaleWidth      =   7335
   StartUpPosition =   2  'CenterScreen
   Begin TLEnterprise.ucReCalcWiz ucReCalcWiz1 
      Height          =   5775
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   10186
   End
End
Attribute VB_Name = "frmRecalc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim m_EmployeeRecSet As ADODB.Recordset
Dim m_ConfigRecSet As ADODB.Recordset
Dim m_EmployeeClassRecSet As ADODB.Recordset
Dim m_BadgeMapRecSet As ADODB.Recordset
Dim m_DepartmentRecSet As ADODB.Recordset
Dim m_ScheduleRecSet As ADODB.Recordset
Dim m_PayCodesRecSet As ADODB.Recordset

Public Sub OpenDynasets(UserID As String, userType As Integer)

'
' user type true user= payroll officer  else attendance officer
'
    
    ucReCalcWiz1.OpenDynasets UserID, userType
    Exit Sub
    
OPENDYNASETS_ERROR:

    MsgBox Error
    
End Sub

Public Sub StartProc()

    ucReCalcWiz1.StartProc
    
End Sub



Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue
    ucReCalcWiz1.ConfigRecSet = m_ConfigRecSet
    
End Property

Public Property Let DepartmentRecSet(ByVal vNewValue As Variant)

    Set m_DepartmentRecSet = vNewValue
    ucReCalcWiz1.DepartmentRecSet = m_DepartmentRecSet

End Property

Public Property Let EmployeeClassRecSet(ByVal vNewValue As Variant)
    
    Set m_EmployeeClassRecSet = vNewValue
    ucReCalcWiz1.EmployeeClassRecSet = m_EmployeeClassRecSet
    
End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue
    ucReCalcWiz1.EmployeeRecSet = m_EmployeeRecSet
    
End Property

Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

    Set m_ScheduleRecSet = vNewValue
    ucReCalcWiz1.ScheduleRecSet = m_ScheduleRecSet

End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodesRecSet = vNewValue
    ucReCalcWiz1.PayCodeRecSet = m_PayCodesRecSet
    
End Property


Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    ucReCalcWiz1.PayPeriodRecSet = vNewValue

End Property


Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

    ucReCalcWiz1.AttCodeRecSet = vNewValue
    
End Property

Public Property Let StartDate(ByVal vNewValue As Variant)

   ucReCalcWiz1.StartDate = vNewValue
    
End Property


Public Property Let EndDate(ByVal vNewValue As Variant)

    ucReCalcWiz1.EndDate = vNewValue
    
End Property

Public Sub SetBadge_Name(badge As String, EmployeeName As String)

    ucReCalcWiz1.SetBadge_Name badge, EmployeeName
    
End Sub

Public Property Let LockOutDate(ByVal vNewValue As Variant)

    ucReCalcWiz1.LockOutDate = vNewValue
    
End Property

Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    ucReCalcWiz1.DeptMapWhereStr = vNewValue
    
End Property

