VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSyncItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Processed As Boolean
Private m_Status As Integer
Private m_ID As Variant
Private m_MatchRecPtr As Long

Public Property Get Processed() As Variant

    Processed = m_Processed
    
End Property

Public Property Let Processed(ByVal vNewValue As Variant)

    m_Processed = vNewValue
    
End Property

Public Property Get Status() As Variant

    Status = m_Status
    
End Property

Public Property Let Status(ByVal vNewValue As Variant)

    m_Status = vNewValue
    
End Property

Public Property Get ID() As Variant

    ID = m_ID

End Property

Public Property Let ID(ByVal vNewValue As Variant)

    m_ID = vNewValue
    
End Property

Public Property Get MatchRecPtr() As Variant

    MatchRecPtr = m_MatchRecPtr
    
End Property

Public Property Let MatchRecPtr(ByVal vNewValue As Variant)
    
    m_MatchRecPtr = vNewValue

End Property
