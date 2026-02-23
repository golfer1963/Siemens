VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cPaycodeSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private m_Hours As Long
Private m_AttHours As Long
Private m_ClockHours As Long
Private m_Pay_Code As String
Private m_Adjusted As Boolean

Public Property Get hours() As Variant

    hours = m_Hours
    
End Property

Public Property Let Atthours(ByVal vNewValue As Variant)

    m_AttHours = vNewValue
    
End Property
Public Property Get Atthours() As Variant

    Atthours = m_AttHours
    
End Property

Public Property Let hours(ByVal vNewValue As Variant)

    m_Hours = vNewValue
    
End Property
Public Property Get Clockhours() As Variant

    Clockhours = m_ClockHours
    
End Property

Public Property Let Clockhours(ByVal vNewValue As Variant)

    m_ClockHours = vNewValue
    
End Property

Public Property Get Pay_Code() As Variant

    Pay_Code = m_Pay_Code
    
End Property

Public Property Let Pay_Code(ByVal vNewValue As Variant)

    m_Pay_Code = vNewValue
    
End Property

Public Property Get Adjusted() As Variant

    Adjusted = m_Adjusted
    
End Property

Public Property Let Adjusted(ByVal vNewValue As Variant)

    m_Adjusted = vNewValue
    
End Property
