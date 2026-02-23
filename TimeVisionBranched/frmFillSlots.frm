VERSION 5.00
Begin VB.Form frmFillSlots 
   Caption         =   "Fill Slots"
   ClientHeight    =   5250
   ClientLeft      =   2400
   ClientTop       =   1545
   ClientWidth     =   7260
   Icon            =   "frmFillSlots.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5250
   ScaleWidth      =   7260
   StartUpPosition =   2  'CenterScreen
   Begin TLEnterprise.ucDatePicker ucDatePicker1 
      Height          =   3975
      Left            =   0
      TabIndex        =   3
      Top             =   480
      Width           =   7215
      _ExtentX        =   11456
      _ExtentY        =   7011
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6120
      TabIndex        =   2
      Top             =   4560
      Width           =   975
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   375
      Left            =   5160
      TabIndex        =   1
      Top             =   4560
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Please select the date range from which you would like to fill the slots for the employees."
      Height          =   495
      Left            =   480
      TabIndex        =   0
      Top             =   120
      Width           =   6495
   End
End
Attribute VB_Name = "frmFillSlots"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim m_StartDate As String
Dim m_EndDate As String
Dim strBadge As String
Dim m_EmployeeRecSet As ADODB.Recordset
Dim m_ConfigRecSet As ADODB.Recordset
Dim m_EmployeeClassRecSet As ADODB.Recordset
Dim m_BadgeMapRecSet As ADODB.Recordset
Dim m_DepartmentRecSet As ADODB.Recordset
Dim m_ScheduleRecSet As ADODB.Recordset
Dim m_AttCodeRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset


Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    ucDatePicker1.PayPeriodRecSet = m_PayPeriodRecSet
    ucDatePicker1.StartProc
    
End Property

Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

    Set m_AttCodeRecSet = vNewValue

End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property

Public Property Let EmployeeClassRecSet(ByVal vNewValue As Variant)
    
    Set m_EmployeeClassRecSet = vNewValue
    
End Property

Public Property Let BadgeMapRecSet(ByVal vNewValue As Variant)

    Set m_BadgeMapRecSet = vNewValue

End Property

Public Property Let DepartmentRecSet(ByVal vNewValue As Variant)

    Set m_DepartmentRecSet = vNewValue

End Property

Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

    Set m_ScheduleRecSet = vNewValue

End Property

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue

End Property


Private Sub cmdCancel_Click()

    Me.Hide
    
End Sub

Private Sub cmdok_Click()
Dim m_Rulesets As cRulesets
    
    Set m_Rulesets = New cRulesets
    
    
    If MsgBox("You are about to insert slots for this employee: " & strBadge & ". If you understand the consequences of this action and wish to continue hit Ok. If you're unsure of what will happen, contact your network administrator and click Cancel.", vbOKCancel) = vbOK Then
        
        Screen.MousePointer = vbHourglass
        m_StartDate = ucDatePicker1.StartDate
        m_EndDate = ucDatePicker1.EndDate
        
        'Call fillslot function with date range. tkr
        m_Rulesets.BadgeMapRecSet = m_BadgeMapRecSet
        m_Rulesets.ConfigRecSet = m_ConfigRecSet
        m_Rulesets.EmployeeClassRecSet = m_EmployeeClassRecSet
        m_Rulesets.EmployeeRecSet = m_EmployeeRecSet
        m_Rulesets.DepartmentRecSet = m_DepartmentRecSet
        m_Rulesets.ScheduleRecSet = m_ScheduleRecSet
        m_Rulesets.AttCodeRecSet = m_AttCodeRecSet
        m_Rulesets.CreateSlots m_StartDate, m_EndDate, gApp.UserID, "Insert Pay Items from Employee"
        Screen.MousePointer = vbDefault
        MsgBox "Slots have been created for this employee."
        
        Me.Hide
        
    End If
        
End Sub

Public Property Let StartDate(ByVal vNewValue As Variant)
    
    m_StartDate = vNewValue

End Property

Public Property Let badge(ByVal vNewValue As Variant)
    
    strBadge = vNewValue

End Property

Public Property Let EndDate(ByVal vNewValue As Variant)
    
    m_EndDate = vNewValue

End Property

Private Sub Form_Load()

    ucDatePicker1.StartDate = Date
    ucDatePicker1.EndDate = Date
    
    
End Sub


