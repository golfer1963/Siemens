VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private m_General As Integer
Private m_Overtime As Integer
Private m_Holidays As Integer
Private m_Rounding As Integer
Private m_AutoFillHours As Integer
Private m_AutoFillLunch As Integer

Public Property Get AutoFillHours() As Variant

    AutoFillHours = m_AutoFillHours
    
End Property

Public Property Let AutoFillHours(ByVal vNewValue As Variant)

    m_AutoFillHours = vNewValue
    
End Property

Public Property Get AutoFillLunch() As Variant

    AutoFillLunch = m_AutoFillLunch
    
End Property

Public Property Let AutoFillLunch(ByVal vNewValue As Variant)

    m_AutoFillLunch = vNewValue
    
End Property

Public Property Get Rounding() As Variant

    Rounding = m_Rounding
    
End Property

Public Property Let Rounding(ByVal vNewValue As Variant)

    m_Rounding = vNewValue
    
End Property
Public Property Get General() As Variant

    General = m_General
    
End Property

Public Property Let General(ByVal vNewValue As Variant)

    m_General = vNewValue
    
End Property

Public Property Get Overtime() As Variant

    Overtime = m_Overtime
    
End Property

Public Property Let Overtime(ByVal vNewValue As Variant)

    m_Overtime = vNewValue
    
End Property

Public Property Get Holidays() As Variant

    Holidays = m_Holidays
    
End Property

Public Property Let Holidays(ByVal vNewValue As Variant)

    m_Holidays = vNewValue
    
End Property
