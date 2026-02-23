VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cPatternItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Differential As Integer
Private m_ShiftID As Integer
Private m_ScheduleId As Integer
Private m_Working As Boolean
Private m_ShiftDescription As String

Public Property Get Differential() As Variant

    Differential = m_Differential
    
End Property

Public Property Let Differential(ByVal vNewValue As Variant)

    m_Differential = vNewValue
    
End Property

Public Property Get ShiftID() As Variant

    ShiftID = m_ShiftID
    
End Property

Public Property Let ScheduleID(ByVal vNewValue As Variant)

    m_ScheduleId = vNewValue
    
End Property
Public Property Get ScheduleID() As Variant

    ScheduleID = m_ScheduleId
    
End Property

Public Property Let ShiftID(ByVal vNewValue As Variant)

    m_ShiftID = vNewValue
    
End Property

Public Property Get Working() As Variant

    Working = m_Working
    
End Property

Public Property Let Working(ByVal vNewValue As Variant)

    m_Working = vNewValue
    
End Property

Public Property Get ShiftDescription() As Variant

    ShiftDescription = m_ShiftDescription
    
End Property

Public Property Let ShiftDescription(ByVal vNewValue As Variant)

    If IsNull(vNewValue) Then
        m_ShiftDescription = " "
    Else
        m_ShiftDescription = Trim(vNewValue)
    End If
    
End Property
