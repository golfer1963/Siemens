VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cEmployee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Badge As String
Private m_Last As String
Private m_First As String
Private m_PaySummaries As Collection

Public Function GetPaySummary(paycode As String, newItem As Boolean) As cPaycodeSummary
Dim tempPaycodeSummary As cPaycodeSummary
Dim PayBuckets As Collection
Dim sect As Integer

On Error GoTo GetPayBucket_ERROR

    sect = 1
    Set tempPaycodeSummary = m_PaySummaries.item(paycode)
    Set GetPaySummary = tempPaycodeSummary

    Exit Function
    
GetPayBucket_ERROR:
    
    If sect = 1 Then
        Set tempPaycodeSummary = New cPaycodeSummary
        m_PaySummaries.Add tempPaycodeSummary, paycode
        tempPaycodeSummary.Pay_Code = paycode
        newItem = True
        Resume Next
    End If
    

End Function



Public Property Get badge() As Variant

    badge = m_Badge
    
End Property

Public Property Let badge(ByVal vNewValue As Variant)

    m_Badge = vNewValue
    
End Property











Private Sub Class_Initialize()

    Set m_PaySummaries = New Collection
    
    
End Sub


Public Function SummaryCount() As Integer

    SummaryCount = m_PaySummaries.Count
    
End Function
Public Function GetSummary(item As Integer) As cPaycodeSummary

    Set GetSummary = m_PaySummaries.item(item)
    
End Function

