VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSchedule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim m_StartDate As String
Dim m_Duration As Integer
Dim m_Pattern As Collection
Dim m_Exceptions As Collection
Dim m_PatternItemRecSet As ADODB.Recordset
Dim m_FixedCycle As Boolean
Dim m_Perpetual As Boolean
Dim m_ScheduleId As Integer
Dim m_Cycles As Integer
Dim m_Description As String
Dim m_SSMonth As SSMonth
Dim m_LBStartDate As Label
Dim m_LBDuration As Label

Public Sub WritePatternItems(ScheduleID As Integer) 'tb

Dim sSql As String
Dim i As Integer
Dim Working As Integer
Dim PatternItem As cPatternItem

sSql = "delete from PATTERN_ITEM "
sSql = sSql & "where schedule_id = '" & ScheduleID & "'"

gApp.Database.ADOConnection.Execute sSql

For i = 1 To m_Pattern.Count

    Set PatternItem = m_Pattern.item(i)
    
    If PatternItem.Working = True Then
        Working = 1
    Else
        Working = 0
    End If
    
    sSql = "insert PATTERN_ITEM values ('" & ScheduleID & "',"
    sSql = sSql & "'" & PatternItem.ShiftID & "',"
    sSql = sSql & "'" & PatternItem.ShiftDescription & "',"
    sSql = sSql & "'" & PatternItem.Differential & "',"
    sSql = sSql & "'" & Working & "')"
     
    gApp.Database.ADOConnection.Execute sSql
     
Next i

End Sub

Public Sub AddItemToPatternFromRecSet(PatternItemRecSet As ADODB.Recordset) 'tb
Dim PatternItem As cPatternItem

    Set m_Pattern = Nothing
    Set m_Pattern = New Collection
    
    PatternItemRecSet.MoveFirst
    
    Do While PatternItemRecSet.EOF = False
        
        Set PatternItem = New cPatternItem
    
        PatternItem.Working = PatternItemRecSet!Working
        PatternItem.ShiftDescription = PatternItemRecSet!shift_descr
        PatternItem.ShiftID = PatternItemRecSet!shift_id
        PatternItem.ScheduleID = PatternItemRecSet!schedule_id
        PatternItem.Differential = PatternItemRecSet!Differential
        
        m_Pattern.Add PatternItem
    
        PatternItemRecSet.MoveNext
        
    Loop

End Sub

Public Sub AddItemToPattern(itemDate As String, _
                            ShiftID As Integer, _
                            ShiftDescription As String, _
                            Working As Boolean)

Dim StartDateDifferential As Long
Dim i As Integer
Dim PatternItem As cPatternItem
Dim itemDifferential As Integer
Dim startChanged As Boolean
Dim m_TempStartDate As String

'
' check to see if this is a new start date
'

    If Trim(m_StartDate) = "" Then
       m_StartDate = Format(itemDate, "yyyy/mm/dd")
       m_Duration = 1
    End If

    If Format(itemDate, "yyyy/mm/dd") < m_StartDate Then
        m_TempStartDate = Format(itemDate, "yyyy/mm/dd")
        StartDateDifferential = DateDiff("d", itemDate, m_StartDate)
        m_Duration = m_Duration + StartDateDifferential
        m_LBStartDate.Caption = Format(m_TempStartDate, "mm/dd/yyyy")
        itemDifferential = 0
        m_StartDate = m_TempStartDate
        startChanged = True
    Else
        itemDifferential = DateDiff("d", m_StartDate, itemDate)
        
        If m_Duration < itemDifferential + 1 Then
            m_Duration = itemDifferential + 1
        End If

    End If
    
    m_LBDuration.Caption = CStr(m_Duration)
       
'
' adjust old items with new start date
'
    
    If startChanged Then
        For i = 1 To m_Pattern.Count
            Set PatternItem = m_Pattern.item(i)
            PatternItem.Differential = PatternItem.Differential + StartDateDifferential
        Next i
    End If
    
'
' if item does not exist then create new item
' else update existing item
'
    Set PatternItem = GetItemWithDiff(itemDifferential)
            
    PatternItem.Working = Working
    
    If ShiftID <> 0 Then
        PatternItem.ShiftDescription = ShiftDescription
    End If
    '
    ' @@ replace with shift id in real system
    '
    PatternItem.ShiftID = ShiftID
    PatternItem.ScheduleID = ScheduleID
    PatternItem.Differential = itemDifferential
        
End Sub

Private Sub Class_Initialize()
Dim i As Integer

    Set m_Pattern = New Collection
    Set m_Exceptions = New Collection
    m_StartDate = ""
    m_Duration = 0

End Sub

Public Function GetItemWithDiff(Differential) As cPatternItem
Dim i As Integer
Dim PatternItem As cPatternItem

    For i = 1 To m_Pattern.Count
        Set PatternItem = m_Pattern.item(i)
        
        If PatternItem.Differential = Differential Then
            Set GetItemWithDiff = PatternItem
            Exit Function
        End If
        
    Next i
        
    Set PatternItem = New cPatternItem
    m_Pattern.Add PatternItem
    Set GetItemWithDiff = PatternItem
        
End Function

Public Sub ClearItemFromPattern(dayptr As Day)
Dim StartDateDifferential As Integer
Dim i As Integer
Dim PatternItem As cPatternItem
Dim itemDifferential As Integer
Dim itemDate As String

'
' check to see if this is a new start date
'

    itemDate = dayptr.Date
    StartDateDifferential = DateDiff("d", m_StartDate, itemDate)
    
    If StartDateDifferential < 0 Then
        Exit Sub
    End If
    
    
    If StartDateDifferential > m_Duration - 1 Then
        Exit Sub
    End If
    
    If StartDateDifferential = 0 Then
        m_StartDate = Format(DateAdd("d", 1, m_StartDate), "yyyy/mm/dd")
        m_Duration = m_Duration - 1
        RemoveItem 0
        
        For i = 1 To m_Pattern.Count
            Set PatternItem = m_Pattern.item(i)
            PatternItem.Differential = PatternItem.Differential - 1
        Next i
        
        dayptr.Caption = ""
        dayptr.StyleSet = "clear"
        
        If m_Duration = 0 Then
            m_StartDate = ""
        End If
        
        m_LBDuration.Caption = CStr(m_Duration)
        m_LBStartDate.Caption = Format(m_StartDate, "mm/dd/yyyy")

        Exit Sub
        
    End If
    
    
    If StartDateDifferential = m_Duration - 1 Then
    
        m_Duration = m_Duration - 1
        RemoveItem StartDateDifferential
        dayptr.Caption = ""
        dayptr.StyleSet = "clear"
        
        If m_Duration = 0 Then
            m_StartDate = ""
        End If

        m_LBDuration.Caption = CStr(m_Duration)
        m_LBStartDate.Caption = Format(m_StartDate, "mm/dd/yyyy")

        Exit Sub
        
    End If
    
    ClearItem StartDateDifferential
    
    Exit Sub
    
End Sub

Public Sub RemoveItem(Differential As Integer)
Dim i As Integer
Dim PatternItem As cPatternItem

    For i = 1 To m_Pattern.Count
        Set PatternItem = m_Pattern.item(i)
        
        If PatternItem.Differential = Differential Then
            m_Pattern.Remove i
            Exit Sub
        End If
        
    Next i
         
End Sub

Public Sub ClearItem(Differential As Integer)
Dim i As Integer
Dim PatternItem As cPatternItem

    For i = 1 To m_Pattern.Count
        Set PatternItem = m_Pattern.item(i)
        
        If PatternItem.Differential = Differential Then
            PatternItem.Working = False
            PatternItem.ShiftDescription = ""
            PatternItem.ShiftID = 0
            Exit Sub
        End If
        
    Next i

End Sub

Public Sub ClearitemSeries()
Dim selBegin As Integer
Dim i As Integer

selBegin = 0
'
' clear front items until item is not starting item then clear from back to front
'

    If m_SSMonth.SelectedDays.Count = 0 Then
        Exit Sub
    End If
    

    Do
    
        If DateDiff("d", m_StartDate, m_SSMonth.SelectedDays.item(selBegin).Date) = 0 Then
    
            ClearItemFromPattern m_SSMonth.SelectedDays.item(selBegin)
            selBegin = selBegin + 1
            
            If selBegin = m_SSMonth.SelectedDays.Count Then
                Exit Do
            End If
        
        Else
            Exit Do
        End If
              
    Loop
    
    
    For i = m_SSMonth.SelectedDays.Count - 1 To selBegin Step -1
    
        ClearItemFromPattern m_SSMonth.SelectedDays.item(i)
        
    Next i

    WritePatternView

End Sub

Public Property Let PatternItemRecSet(ByVal vNewValue As Variant)

    Set m_PatternItemRecSet = vNewValue

End Property

Public Property Get FixedCycle() As Variant

    FixedCycle = m_FixedCycle
    
End Property

Public Property Let FixedCycle(ByVal vNewValue As Variant)

    m_FixedCycle = vNewValue
    
End Property

Public Property Get Perpetual() As Variant

    Perpetual = m_Perpetual
    
End Property

Public Property Let Perpetual(ByVal vNewValue As Variant)

    m_Perpetual = vNewValue
    
End Property
Public Property Get ScheduleID() As Variant

    ScheduleID = m_ScheduleId
    
End Property

Public Property Let ScheduleID(ByVal vNewValue As Variant)

    m_ScheduleId = vNewValue
    
End Property

Public Property Get Cycles() As Variant

    Cycles = m_Cycles
    
End Property

Public Property Let Cycles(ByVal vNewValue As Variant)

    m_Cycles = vNewValue
    
End Property

Public Property Get StartDate() As Variant

    StartDate = m_StartDate
    
End Property

Public Property Let StartDate(ByVal vNewValue As Variant)

    m_StartDate = vNewValue
    
End Property

Public Property Get Duration() As Variant

    Duration = m_Duration
    
End Property

Public Property Let Duration(ByVal vNewValue As Variant)

    m_Duration = vNewValue
    
End Property

Public Property Get Description() As Variant

    Description = m_Description
    
End Property

Public Property Let Description(ByVal vNewValue As Variant)

    m_Description = vNewValue
    
End Property

Public Sub WriteFullView(Perpetual As Boolean)
Dim genDate As String
Dim Cyc As Integer
Dim i As Integer
Dim PatternItem As cPatternItem
Dim itemDate As String
Dim itemMonth  As Integer
Dim itemDay As Integer
Dim itemYear  As Integer
Dim SchMonth As Month
Dim Mon As Integer
Dim startDay  As Integer
Dim Differential As Integer
Dim DayDiff As Integer
Dim totaldays  As Integer
Dim daysInMonth  As Integer
Dim ExceptionItem As cShiftException

    ClearAllVisibleItems
    
    If m_Duration = 0 Then
        Exit Sub
    End If

    Select Case Perpetual

        Case True
        
            For Mon = 0 To m_SSMonth.NumberOfMonths - 1
            
                Set SchMonth = m_SSMonth.VisibleMonth(Mon)
                
                itemMonth = CInt(Mid(m_StartDate, 6, 2))
                itemDay = CInt(Right(m_StartDate, 2))
                itemYear = CInt(Left(m_StartDate, 4))
    
                genDate = CStr(SchMonth.Month) + "/01/" + CStr(SchMonth.Year)
    
                If SchMonth.Year = itemYear And SchMonth.Month = itemMonth Then
                    startDay = itemDay
                    Differential = 0
                Else
                    startDay = 1
                    DayDiff = DateDiff("d", m_StartDate, genDate)
                    Differential = DayDiff Mod m_Duration
                End If
            
                
                For i = startDay To SchMonth.DayCount
                
                    itemDate = Format(DateAdd("d", i - 1, genDate), "yyyy/mm/dd")
                    
                    If itemDate >= m_StartDate Then
                    
                        itemYear = CInt(Left(itemDate, 4))
                        itemMonth = CInt(Mid(itemDate, 6, 2))
                        itemDay = CInt(Right(itemDate, 2))
                        
                        Set ExceptionItem = GetExceptionItemWithDate(itemDate)
                        
                        If ExceptionItem Is Nothing Then
                        
                            Set PatternItem = GetItemWithDiff(Differential)
                            SchMonth.Day(itemDay).Caption = PatternItem.ShiftDescription
                            
                            If PatternItem.Working Then
                                SchMonth.Day(itemDay).StyleSet = "working"
                            Else
                                SchMonth.Day(itemDay).StyleSet = "notworking"
                            End If
                            
                        Else
                        
                            SchMonth.Day(itemDay).Caption = ExceptionItem.ShiftDescription
                            
                            If ExceptionItem.Working Then
                                SchMonth.Day(itemDay).StyleSet = "exceptionworking"
                            Else
                                SchMonth.Day(itemDay).StyleSet = "exceptionnotworking"
                            End If
                            
                        End If
                            
                        
                    End If
                    
                    If Differential = m_Duration - 1 Then
                        Differential = 0
                    Else
                        Differential = Differential + 1
                    End If
                    
    
               Next i
                          
                
            Next Mon
    
        
        Case False
        
            totaldays = m_Cycles * m_Duration
            
            For Mon = 0 To m_SSMonth.NumberOfMonths - 1
            
                Set SchMonth = m_SSMonth.VisibleMonth(Mon)
                
                itemMonth = CInt(Mid(m_StartDate, 6, 2))
                itemDay = CInt(Right(m_StartDate, 2))
                itemYear = CInt(Left(m_StartDate, 4))
                
    
                If SchMonth.Year = itemYear And SchMonth.Month = itemMonth Then
                    genDate = m_StartDate
                    startDay = itemDay
                    DayDiff = 0
                    Differential = 0
                Else
                    genDate = CStr(SchMonth.Month) + "/01/" + CStr(SchMonth.Year)
                    startDay = 1
                    DayDiff = DateDiff("d", m_StartDate, genDate)
                    Differential = DayDiff Mod m_Duration
                End If
                
                
                    
                If DayDiff > totaldays - 1 Then
                
                    Exit Sub
                    
                Else
                
                    daysInMonth = (totaldays - DayDiff) + (startDay - 1)
                    
                    If daysInMonth > SchMonth.DayCount Then
                        daysInMonth = SchMonth.DayCount
                    End If
                    
                End If
                Cyc = 0
                For i = startDay To daysInMonth
                
                    itemDate = Format(DateAdd("d", Cyc, genDate), "yyyy/mm/dd")
                    
                    If itemDate >= m_StartDate Then
                    
                        itemYear = CInt(Left(itemDate, 4))
                        itemMonth = CInt(Mid(itemDate, 6, 2))
                        itemDay = CInt(Right(itemDate, 2))
                        
                        Set ExceptionItem = GetExceptionItemWithDate(itemDate)
                        
                        If ExceptionItem Is Nothing Then
                        
                            Set PatternItem = GetItemWithDiff(Differential)
                            SchMonth.Day(itemDay).Caption = PatternItem.ShiftDescription
                            
                            If PatternItem.Working Then
                                SchMonth.Day(itemDay).StyleSet = "working"
                            Else
                                SchMonth.Day(itemDay).StyleSet = "notworking"
                            End If
                            
                        Else
                        
                            SchMonth.Day(itemDay).Caption = ExceptionItem.ShiftDescription
                            
                            If ExceptionItem.Working Then
                                SchMonth.Day(itemDay).StyleSet = "exceptionworking"
                            Else
                                SchMonth.Day(itemDay).StyleSet = "exceptionnotworking"
                            End If
                            
                        End If
                        
                    End If
                    
                    If Differential = m_Duration - 1 Then
                        Differential = 0
                    Else
                        Differential = Differential + 1
                    End If
                    Cyc = Cyc + 1
                    
    
               Next i
                          
                
            Next Mon
        
    End Select
    
    m_SSMonth.SelectedDays.RemoveAll

    Exit Sub
        
    
End Sub

Public Sub ClearAllVisibleItems()
Dim SchMonth As Month
Dim Mon As Integer
Dim i As Integer

    For Mon = 0 To m_SSMonth.NumberOfMonths - 1
        Set SchMonth = m_SSMonth.VisibleMonth(Mon)
        
        For i = 1 To SchMonth.DayCount
            SchMonth.Day(i).StyleSet = "clear"
            SchMonth.Day(i).Caption = ""
        Next i
        
    Next Mon


End Sub


Public Property Let SSMonth(ByVal vNewValue As Variant)

   Set m_SSMonth = vNewValue
    
End Property

Public Sub AddItemToExceptions(ShiftDate As String, ShiftID As Integer, ShiftDescription As String, Working As Boolean)
Dim ShiftException As cShiftException
    
    Set ShiftException = Me.GetExceptionItemWithDate(ShiftDate)
    
    If ShiftException Is Nothing Then
        Set ShiftException = New cShiftException
        m_Exceptions.Add ShiftException, ShiftDate
    End If
    
    ShiftException.ShiftDate = ShiftDate
    ShiftException.ShiftID = ShiftID
    ShiftException.ShiftDescription = ShiftDescription
    ShiftException.Working = Working
    
End Sub

Public Function GetExceptionItemWithDate(ExceptDate As String) As cShiftException
Dim i As Integer
Dim ShiftException As cShiftException

    On Error GoTo GetItemWithDate_ERROR

    Set GetExceptionItemWithDate = m_Exceptions.item(ExceptDate)
    
    Exit Function
        
GetItemWithDate_ERROR:

    Set GetExceptionItemWithDate = Nothing

End Function


Public Property Let lbStartDate(ByVal vNewValue As Variant)

    Set m_LBStartDate = vNewValue
    
End Property


Public Property Let lbDuration(ByVal vNewValue As Variant)

    Set m_LBDuration = vNewValue
    
End Property



Public Sub ClearPatternCollection()

End Sub

Public Sub WritePatternView()
Dim genDate As String
Dim Cyc As Integer
Dim i As Integer
Dim PatternItem As cPatternItem
Dim itemDate As String
Dim itemMonth  As Integer
Dim itemDay As Integer
Dim itemYear  As Integer
Dim SchMonth As Month
Dim Mon As Integer
Dim startDay  As Integer
Dim Differential As Integer
Dim DayDiff As Integer
Dim totaldays  As Integer
Dim daysInMonth  As Integer

    ClearAllVisibleItems

    If m_Duration = 0 Then
        Exit Sub
    End If

    totaldays = m_Duration
    m_SSMonth.Date = Format(m_StartDate, "mm/dd/yyyy")
    
    For Mon = 0 To m_SSMonth.NumberOfMonths - 1
    
        Set SchMonth = m_SSMonth.VisibleMonth(Mon)
        
        itemMonth = CInt(Mid(m_StartDate, 6, 2))
        itemDay = CInt(Right(m_StartDate, 2))
        itemYear = CInt(Left(m_StartDate, 4))
        

        If SchMonth.Year = itemYear And SchMonth.Month = itemMonth Then
            genDate = m_StartDate
            startDay = itemDay
            DayDiff = 0
            Differential = 0
        Else
            genDate = CStr(SchMonth.Month) + "/01/" + CStr(SchMonth.Year)
            startDay = 1
            DayDiff = DateDiff("d", m_StartDate, genDate)
            Differential = DayDiff Mod m_Duration
        End If
        
        
            
        If DayDiff > totaldays - 1 Then
        
            Exit Sub
            
        Else
        
            daysInMonth = (totaldays - DayDiff)
            
            If daysInMonth > SchMonth.DayCount Then
                daysInMonth = SchMonth.DayCount
            End If
            
        End If
        
        Cyc = 0
        For i = 1 To daysInMonth
        
            itemDate = Format(DateAdd("d", i - 1, genDate), "yyyy/mm/dd")
            
            If itemDate >= m_StartDate Then
            
                Set PatternItem = GetItemWithDiff(Differential)
                itemYear = CInt(Left(itemDate, 4))
                itemMonth = CInt(Mid(itemDate, 6, 2))
                itemDay = CInt(Right(itemDate, 2))
                m_SSMonth.Month(itemMonth, itemYear).Day(itemDay).Caption = PatternItem.ShiftDescription
                
                If PatternItem.Working Then
                    m_SSMonth.Month(itemMonth, itemYear).Day(itemDay).StyleSet = "working"
                Else
                    m_SSMonth.Month(itemMonth, itemYear).Day(itemDay).StyleSet = "notworking"
                End If
                
            End If
            
            If Differential = m_Duration - 1 Then
                Differential = 0
                Cyc = Cyc + 1
            Else
                Differential = Differential + 1
            End If
            

       Next i
                  
        
    Next Mon
    
    m_SSMonth.SelectedDays.RemoveAll


End Sub

Public Sub WriteExceptionItems(ScheduleID As Integer)
Dim sSql As String
Dim i As Integer
Dim Working As Integer
Dim Exception_Item As cShiftException

    sSql = "delete from EXCEPTION_ITEM "
    sSql = sSql & "where schedule_id = '" & ScheduleID & "'"
    
    gApp.Database.ADOConnection.Execute sSql
    
    For i = 1 To m_Exceptions.Count
    
        Set Exception_Item = m_Exceptions.item(i)
        
        If Exception_Item.Working = True Then
            Working = 1
        Else
            Working = 0
        End If
        
        sSql = "insert EXCEPTION_ITEM values ('" & ScheduleID & "',"
        sSql = sSql & "'" & Exception_Item.ShiftID & "',"
        sSql = sSql & "'" & Exception_Item.ShiftDescription & "',"
        sSql = sSql & "'" & Exception_Item.ShiftDate & "',"
        sSql = sSql & "'" & CStr(Working) & "')"
         
        gApp.Database.ADOConnection.Execute sSql
         
    Next i

End Sub

Public Sub AddItemToExceptionFromRecSet(ExceptionRecSet As ADODB.Recordset)
Dim ExceptionItem As cShiftException

    Set m_Exceptions = Nothing
    Set m_Exceptions = New Collection
    
    ExceptionRecSet.MoveFirst
    
    Do While ExceptionRecSet.EOF = False
        
        Set ExceptionItem = New cShiftException
    
        ExceptionItem.ShiftDescription = Trim(ExceptionRecSet!shift_descr)
        ExceptionItem.ShiftID = ExceptionRecSet!shift_id
        ExceptionItem.ShiftDate = ExceptionRecSet!exception_date
        ExceptionItem.Working = CBool(ExceptionRecSet!Working)
        
        m_Exceptions.Add ExceptionItem, ExceptionItem.ShiftDate
    
        ExceptionRecSet.MoveNext
        
    Loop

End Sub

Public Sub AddException(Clear As Boolean, itemDate As String, Working As Boolean, Optional ShiftID As Variant, Optional ShiftDescription As Variant)
Dim DayDiff As Integer
Dim Differential As Integer
Dim PatternItem As cPatternItem
Dim Exception  As Boolean
Dim ShiftDescriptionStr As String
Dim ExceptionItem As cShiftException

    On Error GoTo AddException_ERROR
    
    
    '
    ' get pattern item from date
    '

    DayDiff = DateDiff("d", m_StartDate, itemDate)
    Differential = DayDiff Mod m_Duration
    Set PatternItem = GetItemWithDiff(Differential)
    
    '
    ' get exception item if it exists
    '
    Set ExceptionItem = Me.GetExceptionItemWithDate(itemDate)
    
    If Clear Then

        If Not ExceptionItem Is Nothing Then
            ExceptionItem.ShiftID = 0
            ExceptionItem.ShiftDescription = ""
        ElseIf PatternItem.ShiftID <> 0 Then
            ShiftID = 0
            Working = PatternItem.Working
            Exception = True
        End If
    
    ElseIf IsMissing(ShiftID) Then
    
        If Not ExceptionItem Is Nothing Then
            ExceptionItem.Working = Working
        ElseIf PatternItem.Working <> Working Then
            ShiftID = PatternItem.ShiftID
            ShiftDescription = PatternItem.ShiftDescription
            Exception = True
        End If
    
    Else
    
        If Not ExceptionItem Is Nothing Then
            ExceptionItem.Working = Working
            ExceptionItem.ShiftID = ShiftID
            ExceptionItem.ShiftDescription = ShiftDescription
        End If

    
    End If
    
    
    If ExceptionItem Is Nothing Then
    
        If PatternItem.Working <> Working Then
            Exception = True
        End If
        
        If Not IsMissing(ShiftID) Then
            If PatternItem.ShiftID <> ShiftID Then
                Exception = True
            End If
        End If
        
    Else
    
        If ExceptionItem.ShiftID = PatternItem.ShiftID And ExceptionItem.Working = PatternItem.Working Then
            m_Exceptions.Remove itemDate
        End If

     
    End If
    
    '
    ' set description
    '
    If Not IsMissing(ShiftDescription) Then
        ShiftDescriptionStr = CStr(ShiftDescription)
    Else
        ShiftDescriptionStr = ""
    End If

   
    If Exception Then
        AddItemToExceptions itemDate, CInt(ShiftID), ShiftDescriptionStr, Working
    End If
            
    Exit Sub
    
AddException_ERROR:
        

End Sub
