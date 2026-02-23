VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cPayBucket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_Code As String
Private m_Value As Integer
Private m_Badge As String
Private m_Utility As cUtility
Private m_PayDate As String
Private m_Count_Towards_Overtime As Boolean



Public Property Get Code() As Variant

    Code = m_Code
    
End Property

Public Property Let Code(ByVal vNewValue As Variant)
    
    m_Code = vNewValue

End Property


Public Property Get Value() As Variant

    Value = m_Value
    
End Property

Public Property Let Value(ByVal vNewValue As Variant)

    m_Value = vNewValue
    
End Property

Public Property Get Badge() As Variant

    Badge = m_Badge

End Property

Public Property Let Badge(ByVal vNewValue As Variant)

    m_Badge = vNewValue
    
End Property

Private Sub Class_Initialize()

    Set m_Utility = New cUtility
    
End Sub



Public Property Get PayDate() As Variant

    PayDate = m_PayDate
    
End Property

Public Property Let PayDate(ByVal vNewValue As Variant)

    m_PayDate = vNewValue
    
End Property

Public Property Get Count_Towards_Overtime() As Boolean
    
    Count_Towards_Overtime = m_Count_Towards_Overtime
    
End Property

Public Property Let Count_Towards_Overtime(ByVal vNewValue As Boolean)

    m_Count_Towards_Overtime = vNewValue
    
End Property

Public Sub AddTime(Hours As Integer)

    m_Value = m_Value + Hours
    
End Sub

