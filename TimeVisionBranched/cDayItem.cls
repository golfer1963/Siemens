VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDayItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Monday As Long
Private m_Tuesday As Long
Private m_Wednesday As Long
Private m_Thursday As Long
Private m_Friday As Long
Private m_Saturday As Long
Private m_Sunday As Long

Public Property Get Sunday() As Variant

    Sunday = m_Sunday

End Property

Public Property Let Sunday(ByVal vNewValue As Variant)

    m_Sunday = vNewValue
        
End Property

Public Property Get Monday() As Variant

    Monday = m_Monday

End Property

Public Property Let Monday(ByVal vNewValue As Variant)

    m_Monday = vNewValue
        
End Property

Public Property Get Tuesday() As Variant

    Tuesday = m_Tuesday
    
End Property

Public Property Let Tuesday(ByVal vNewValue As Variant)

    m_Tuesday = vNewValue
    

End Property

Public Property Get Wednesday() As Variant

    Wednesday = m_Wednesday
    
End Property

Public Property Let Wednesday(ByVal vNewValue As Variant)

    m_Wednesday = vNewValue
    

End Property

Public Property Get Thursday() As Variant

    Thursday = m_Thursday

End Property

Public Property Let Thursday(ByVal vNewValue As Variant)

    m_Thursday = vNewValue
    
End Property

Public Property Get Friday() As Variant

    Friday = m_Friday
    
End Property

Public Property Let Friday(ByVal vNewValue As Variant)

    m_Friday = vNewValue
    
End Property

Public Property Get Saturday() As Variant

    Saturday = m_Saturday
    
End Property

Public Property Let Saturday(ByVal vNewValue As Variant)

    m_Saturday = vNewValue
    
End Property

