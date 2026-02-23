VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cEmployeePay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_Badge As String
Private m_FirstName As String
Private m_Lastname As String
Private m_SS As String
Private m_PayBuckets As Collection
Private m_TotalBuckets As Collection
Private m_HolidayHours As Single
Private m_PersonalHours As Single
Private m_VacationHours As Single
Private m_Utility As cUtility



Public Property Get Badge() As Variant

    Badge = m_Badge
    
End Property

Public Property Let Badge(ByVal vNewValue As Variant)

   m_Badge = vNewValue
    
End Property

Public Property Get FirstName() As Variant

    FirstName = m_FirstName
    
End Property

Public Property Let FirstName(ByVal vNewValue As Variant)

    m_FirstName = vNewValue

End Property

Public Property Get Lastname() As Variant

    Lastname = m_Lastname
    
End Property

Public Property Let Lastname(ByVal vNewValue As Variant)

    m_Lastname = vNewValue

End Property

Public Property Get SS() As Variant

    SS = m_SS
    
End Property

Public Property Let SS(ByVal vNewValue As Variant)

    m_SS = vNewValue
    
End Property

Public Property Get PayBuckets() As Collection

    Set PayBuckets = m_PayBuckets
    
End Property

Public Property Let PayBuckets(ByVal vNewValue As Collection)

    Set m_PayBuckets = vNewValue

End Property

Public Property Get VacationHours() As Variant

    VacationHours = m_VacationHours
    
End Property

Public Property Let VacationHours(ByVal vNewValue As Variant)
Dim sngMin As Single
Dim sngHours As Single
Dim holder As String
Dim minHolder As String
Dim hourHolder As String

    holder = CStr(vNewValue)
    
    holder = m_Utility.UTReplaceStrings(holder, "#", "0")
    holder = m_Utility.UTReplaceStrings(holder, " ", "0")
    
    sngMin = CSng(Right(holder, 2))
    sngMin = sngMin / 60
    sngMin = CSng(Format(sngMin, "Standard"))
    
    sngHours = CSng(Left(holder, 3))
    
    m_VacationHours = sngHours + sngMin
    
End Property

Public Property Get HolidayHours() As Variant

    HolidayHours = m_HolidayHours
    
End Property

Public Property Let HolidayHours(ByVal vNewValue As Variant)
Dim sngMin As Single
Dim sngHours As Single
Dim holder As String

    holder = CStr(vNewValue)
    holder = m_Utility.UTReplaceStrings(holder, "#", "0")
    
    sngMin = CSng(Right(holder, 2))
    sngMin = sngMin / 60
    sngMin = CSng(Format(sngMin, "Standard"))
    
    sngHours = CSng(Left(holder, 3))
    
    m_HolidayHours = sngHours + sngMin
    
End Property

Public Property Get PersonalHours() As Variant

    PersonalHours = m_PersonalHours
    
End Property

Public Property Let PersonalHours(ByVal vNewValue As Variant)
Dim sngMin As Single
Dim sngHours As Single
Dim holder As String

    holder = CStr(vNewValue)
    holder = m_Utility.UTReplaceStrings(holder, "#", "0")
    
    sngMin = CSng(Right(holder, 2))
    sngMin = sngMin / 60
    sngMin = CSng(Format(sngMin, "Standard"))
    
    sngHours = CSng(Left(holder, 3))
    
    m_PersonalHours = sngHours + sngMin
    
End Property

Private Sub Class_Initialize()

    Set m_Utility = New cUtility
    Set m_PayBuckets = New Collection
    Set m_TotalBuckets = New Collection
    
End Sub



Public Function GetOTPayBucket(Pay_Date As String, Count_Towards_Overtime As Boolean) As cPayBucket
Dim paybucket As cPayBucket

    On Error GoTo GetPayBucket_ERROR
    
    Set GetOTPayBucket = m_PayBuckets.item(Pay_Date)
    Exit Function
    
GetPayBucket_ERROR:

    Set paybucket = New cPayBucket
    paybucket.PayDate = Pay_Date
    m_PayBuckets.Add paybucket, Pay_Date
    Set GetOTPayBucket = paybucket

    
End Function
Public Function GetTotalPayBucket(Pay_Code As String) As cPayBucket
Dim paybucket As cPayBucket

    On Error GoTo GetPayBucket_ERROR
    
    Set GetTotalPayBucket = m_TotalBuckets.item(Pay_Code)
    Exit Function
    
GetPayBucket_ERROR:

    Set paybucket = New cPayBucket
    paybucket.Code = Pay_Code
    m_TotalBuckets.Add paybucket, Pay_Code
    Set GetTotalPayBucket = paybucket
    
End Function

Public Sub AddTime(Hours As Integer, PayCode As String, Pay_Date As String, Count_Towards_Overtime As Boolean)
Dim tempBucket As cPayBucket

    If Count_Towards_Overtime Then
        Set tempBucket = GetOTPayBucket(Pay_Date, Count_Towards_Overtime)
        tempBucket.Value = tempBucket.Value + Hours
    End If
    
    Set tempBucket = GetTotalPayBucket(PayCode)
    tempBucket.Value = tempBucket.Value + Hours
    
End Sub


Public Property Get TotalBuckets() As Collection

    Set TotalBuckets = m_TotalBuckets
    
End Property

