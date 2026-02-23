VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cShiftException"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim m_ShiftID As Long
Dim m_ShiftDescription As String
Dim m_ShiftDate As String
Dim m_Working As Boolean

Public Property Get ShiftDate() As Variant

    ShiftDate = m_ShiftDate
    
End Property

Public Property Let ShiftDate(ByVal vNewValue As Variant)

    m_ShiftDate = vNewValue
    
End Property

Public Property Get ShiftID() As Variant

    ShiftID = m_ShiftID

End Property

Public Property Let ShiftID(ByVal vNewValue As Variant)

    m_ShiftID = vNewValue
    
End Property

Public Property Get ShiftDescription() As Variant

    ShiftDescription = m_ShiftDescription
    
End Property

Public Property Let ShiftDescription(ByVal vNewValue As Variant)

    m_ShiftDescription = vNewValue
    
End Property

Public Property Get Working() As Variant

    Working = m_Working
    
End Property

Public Property Let Working(ByVal vNewValue As Variant)

    m_Working = vNewValue
    
End Property
