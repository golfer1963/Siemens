VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cAuditItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_UserID As String
Private m_DateChange As String
Private m_TimeChange As String
Private m_ColumnID As Integer
Private m_ColumnName As String
Private m_OldValue As String
Private m_NewValue As String
Private m_RowID As String

Public Property Get UserID() As Variant

    UserID = m_UserID
    
End Property

Public Property Let UserID(ByVal vNewValue As Variant)

    m_UserID = vNewValue
    
End Property

Public Property Get DateChange() As Variant

    DateChange = m_DateChange
    
End Property

Public Property Let DateChange(ByVal vNewValue As Variant)

    m_DateChange = vNewValue
    
End Property

Public Property Get TimeChange() As Variant

    TimeChange = m_TimeChange
    
End Property

Public Property Let TimeChange(ByVal vNewValue As Variant)

    m_TimeChange = vNewValue
    
End Property

Public Property Get ColumnID() As Variant

    ColumnID = m_ColumnID
    
End Property

Public Property Let ColumnID(ByVal vNewValue As Variant)

    m_ColumnID = vNewValue
    
End Property

Public Property Get ColumnName() As Variant

    ColumnName = m_ColumnName
    
End Property

Public Property Let ColumnName(ByVal vNewValue As Variant)

    m_ColumnName = vNewValue
    
End Property

Public Property Get OldValue() As Variant

    OldValue = m_OldValue
    
End Property

Public Property Let OldValue(ByVal vNewValue As Variant)

    m_OldValue = vNewValue
    
End Property

Public Property Get newValue() As Variant

    newValue = m_NewValue
    
End Property

Public Property Let newValue(ByVal vNewValue As Variant)

    m_NewValue = vNewValue
    
End Property

Public Property Get RowID() As Variant

    RowID = m_RowID
    
End Property

Public Property Let RowID(ByVal vNewValue As Variant)

    m_RowID = vNewValue
    
End Property

