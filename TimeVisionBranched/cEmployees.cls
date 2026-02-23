VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cEmployees"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_EmployeePayItems As Collection

Private Sub Class_Initialize()

    Set m_EmployeePayItems = New Collection
 
End Sub




Public Function Count()

    Count = m_EmployeePayItems.Count

End Function

Public Function GetPaySummary(badge As String, Optional paycode As String) As cPaycodeSummary
Dim tempEmployee As cEmployee
Dim tempPaySummary As cPaycodeSummary
Dim newItem As Boolean
Dim sect As Integer

    On Error GoTo GetPaySummary_ERROR
    '
    ' get employee pay object if it exists
    '
    sect = 1
    Set tempEmployee = m_EmployeePayItems.item(badge)
    
    If paycode = "" Then
        Exit Function
    End If
    
    sect = 2
    Set tempPaySummary = tempEmployee.GetPaySummary(paycode, newItem)
    
    Set GetPaySummary = tempPaySummary
    Exit Function
     
GetPaySummary_ERROR:

    If Err = 5 And sect = 1 Then
    
        Set tempEmployee = New cEmployee
        m_EmployeePayItems.Add tempEmployee, badge
        tempEmployee.badge = badge
        
        Resume Next
        
    End If

 
End Function

Public Function GetEmployee(item As Integer) As cEmployee

    Set GetEmployee = m_EmployeePayItems.item(item)
    
End Function

' returns true if the item is new
Public Function AdjustSummary(badge As String, paycode As String, adjustment As Integer, HourType As Integer) As Boolean
Dim tempEmployee As cEmployee
Dim tempPaySummary As cPaycodeSummary
Dim newItem As Boolean

    '
    ' get employee pay object if it exists
    '
    Set tempEmployee = m_EmployeePayItems.item(badge)
    
    Set tempPaySummary = tempEmployee.GetPaySummary(paycode, newItem)
    
    If newItem Then
        tempPaySummary.hours = adjustment
        AdjustSummary = True
        Exit Function
    End If
    
    Select Case HourType
    
        Case 1
            tempPaySummary.hours = tempPaySummary.hours + adjustment
        
        Case 2
            tempPaySummary.Atthours = tempPaySummary.Atthours + adjustment
        
        Case 3
            tempPaySummary.Clockhours = tempPaySummary.Clockhours + adjustment
            
        Case 4
            tempPaySummary.hours = tempPaySummary.hours + adjustment
            tempPaySummary.Atthours = tempPaySummary.Atthours + adjustment
            tempPaySummary.Clockhours = tempPaySummary.Clockhours + adjustment

    End Select
    
    tempPaySummary.Adjusted = True
    AdjustSummary = False
    
    Exit Function
     
GetPaySummary_ERROR:

    If Err = 5 Then
    
        Set tempEmployee = New cEmployee
        m_EmployeePayItems.Add tempEmployee, badge
        tempEmployee.badge = badge
        
        Resume Next
        
    End If

    
    
End Function
