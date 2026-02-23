VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl ucDatePicker 
   ClientHeight    =   3975
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7365
   ScaleHeight     =   3975
   ScaleWidth      =   7365
   Begin VB.Frame frDate 
      Caption         =   "Date Range"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3612
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   7095
      Begin VB.Frame Frame5 
         Height          =   735
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   6855
         Begin MSComCtl2.DTPicker dtStartDate 
            Height          =   372
            Left            =   1320
            TabIndex        =   11
            Top             =   240
            Width           =   1572
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   124583937
            CurrentDate     =   39091
         End
         Begin MSComCtl2.DTPicker dtEndDate 
            Height          =   372
            Left            =   4440
            TabIndex        =   12
            Top             =   240
            Width           =   1572
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   124583937
            CurrentDate     =   39091
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "End Date:"
            Height          =   192
            Index           =   1
            Left            =   3600
            TabIndex        =   9
            Top             =   240
            Width           =   720
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Start Date"
            Height          =   192
            Index           =   2
            Left            =   360
            TabIndex        =   8
            Top             =   240
            Width           =   720
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Time/Pay Period"
         Height          =   1692
         Left            =   120
         TabIndex        =   1
         Top             =   1440
         Width           =   6732
         Begin VB.VScrollBar VScroll1 
            Height          =   315
            Left            =   720
            Max             =   100
            Min             =   -100
            TabIndex        =   5
            Top             =   1080
            Width           =   255
         End
         Begin VB.CommandButton cmdSetDates 
            Caption         =   "&Set Dates"
            Height          =   372
            Left            =   2400
            TabIndex        =   4
            Top             =   360
            Width           =   1335
         End
         Begin VB.TextBox txtRelPayPeriod 
            Height          =   315
            Left            =   240
            Locked          =   -1  'True
            TabIndex        =   3
            Top             =   1080
            Width           =   495
         End
         Begin VB.ComboBox cboPayPeriod 
            Height          =   315
            Left            =   120
            TabIndex        =   2
            Text            =   "Combo1"
            Top             =   360
            Width           =   2055
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Relative Time/Pay Period"
            Height          =   195
            Index           =   3
            Left            =   240
            TabIndex        =   6
            Top             =   840
            Width           =   1815
         End
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select the Date Range or Pay Period"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1560
         TabIndex        =   10
         Top             =   360
         Width           =   3855
      End
   End
End
Attribute VB_Name = "ucDatePicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_StartDate As String
Private m_EndDate As String
Private m_bSettingCombo As Boolean

Private m_PayPeriodRecSet As ADODB.Recordset
Private m_PayPeriodTypeRecSet As ADODB.Recordset

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property

Public Property Let PayPeriodTypeRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodTypeRecSet = vNewValue
    
End Property

Public Property Get RelPayPeriod() As Variant

    RelPayPeriod = txtRelPayPeriod
    
End Property

Public Property Let RelPayPeriod(ByVal vNewValue As Variant)

    txtRelPayPeriod = vNewValue
    
End Property

Public Property Get PayPeriodID() As Variant

    'PayPeriodID = cboPayPeriod.ItemData(cboPayPeriod.ListIndex)
    
End Property

Public Property Let PayPeriodID(ByVal vNewValue As Variant)

Dim i As Integer

    For i = 0 To cboPayPeriod.ListCount - 1
    
        If vNewValue = cboPayPeriod.ItemData(cboPayPeriod.ListIndex) Then
        
            cboPayPeriod.ListIndex = i
            Exit For
            
        End If
        
    Next i
    
End Property

Public Property Get EndDate() As Variant

    EndDate = m_EndDate
    
End Property

Public Property Let EndDate(ByVal vNewValue As Variant)

    m_EndDate = vNewValue
    
End Property

Public Property Get StartDate() As Variant

    StartDate = m_StartDate
    
End Property

Public Property Let StartDate(ByVal vNewValue As Variant)

    m_StartDate = vNewValue
    
End Property

Public Sub ShowEndDate()

    Label3.Caption = "Select Date Range"
    frDate.Caption = "Select Date Range"
    
End Sub

Public Sub HideEndDate()

    Label5(1).Visible = False
    Label3.Caption = "Select Date"
    frDate.Caption = "Select Date"
    Frame4.Visible = False
    
    Label5(2).Left = 1920
    
End Sub

Public Sub FillPayPeriodCombo()

Dim i As Integer
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
    
        m_bSettingCombo = True
        
        m_PayPeriodRecSet.MoveFirst
        
        For i = 1 To m_PayPeriodRecSet.RecordCount
            cboPayPeriod.AddItem Trim(m_PayPeriodRecSet!Description)
            cboPayPeriod.ItemData(i - 1) = m_PayPeriodRecSet!ID
            m_PayPeriodRecSet.MoveNext
        Next
        
    End If
    cboPayPeriod.ListIndex = 0
    m_bSettingCombo = False

End Sub

Private Sub cmdSetDates_Click()

    If Not m_bSettingCombo Then
        CalculateDates
    End If

End Sub

Private Sub dtEndDate_Change()

    m_EndDate = dtEndDate.Value

End Sub

Private Sub dtStartDate_Change()

    m_StartDate = dtStartDate.Value
    
End Sub


Private Sub VScroll1_Change()

    txtRelPayPeriod = VScroll1.Value * (-1)
    
End Sub


Public Sub StartProc()

    FillPayPeriodCombo
    m_StartDate = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    m_EndDate = Format(Date$, "mm/dd/yyyy")
    SetDateControls
    
    m_bSettingCombo = False
    txtRelPayPeriod = 0
    CalculateDates

End Sub

Public Sub CalculateDates()

Dim lngID As Long
Dim iToday As Integer
Dim iStartDay As Integer
Dim iDayDiff As Single
Dim sFirstDay As String
Dim sLastDay As String

    cboPayPeriod.ListIndex = 0

    lngID = cboPayPeriod.ItemData(cboPayPeriod.ListIndex)

    Select Case GetPayPeriodTypeID(lngID)
    
        Case 1 'Weekly
        
            CalculateWeeklyDates
            
        Case 2  'BiWeekly
        
            CalculateBiWeeklyDates
            
        Case 3  'SemiMonthly
        
            CalculateSemiMonthlyDates
            
        Case 4  'Monthly
        
            CalculateMonthlyDates
                           
    End Select
            
    SetDateControls
    
End Sub

Public Sub SetDateControls()

Dim i As Integer

    dtStartDate.Value = m_StartDate
    dtEndDate.Value = m_EndDate
    
End Sub


Public Sub CalculateWeeklyDates()

Dim iToday As Integer
Dim iStartDay As Integer
Dim iDayDiff As Single
Dim lngOffset As Long
    
    iStartDay = Weekday(m_PayPeriodRecSet!StartDate)
    iToday = Weekday(Date)
    
    iDayDiff = iToday - iStartDay
    iDayDiff = 0 - iDayDiff
    
    
    If iDayDiff > 0 Then
        iDayDiff = iDayDiff - 7
    End If
    
    m_StartDate = Format(DateAdd("d", iDayDiff, Date), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("d", 7, m_StartDate), "mm/dd/yyyy")
    
    lngOffset = txtRelPayPeriod * 7
    
    m_StartDate = Format(DateAdd("d", lngOffset, m_StartDate), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("d", lngOffset - 1, m_EndDate), "mm/dd/yyyy")

End Sub

Public Sub CalculateBiWeeklyDates()

Dim iDayDiff As Single
Dim iWeeks As Long
Dim iDays As Long
Dim lngOffset As Long

    iDayDiff = Abs(DateDiff("d", Date, m_PayPeriodRecSet!StartDate))
    iDayDiff = (iDayDiff + 1) / 7
    
    
    iWeeks = Fix(Abs(iDayDiff) / 2)
    iDays = (iWeeks * 14)
    
    lngOffset = txtRelPayPeriod * 14
    
    m_StartDate = Format(DateAdd("d", iDays, m_PayPeriodRecSet!StartDate), "mm/dd/yyyy")
    
    m_EndDate = Format(DateAdd("d", 13, m_StartDate), "mm/dd/yyyy")
    
    m_EndDate = Format(DateAdd("d", lngOffset, m_EndDate), "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", lngOffset, m_StartDate), "mm/dd/yyyy")

End Sub

Public Sub CalculateFirstOfMonthDates()

Dim iMonth As String
Dim lngYear As Long
Dim tempDate As String
Dim lngOffset As Long

    lngOffset = txtRelPayPeriod
    
    tempDate = Format(DateAdd("m", lngOffset, Date), "mm/dd/yyyy")
    
    iMonth = Month(tempDate)
    lngYear = Year(tempDate)
        
    If Len(iMonth) = 1 Then
        iMonth = "0" & iMonth
    End If
    
    m_StartDate = "" & iMonth & "/01/" & lngYear & ""
    
    If iMonth <> 12 Then
        iMonth = Val(iMonth) + 1
    Else
        iMonth = 1
    End If
    
    If Len(iMonth) = 1 Then
        iMonth = "0" & iMonth
    End If

    tempDate = "" & iMonth & "/01/" & lngYear & ""
    
    m_EndDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")

End Sub
Public Sub CalculateMonthlyDates()

Dim lngOffset As Long
Dim iDayDiff As Long

    m_StartDate = m_PayPeriodRecSet!StartDate
    
    iDayDiff = DateDiff("m", m_PayPeriodRecSet!StartDate, Date)
    
    If Day(m_PayPeriodRecSet!StartDate) > Day(Date) Or (Month(m_PayPeriodRecSet!StartDate) = Month(Date) And Year(m_PayPeriodRecSet!StartDate) = Year(Date)) Then
        iDayDiff = iDayDiff - 1
    End If
    
    m_StartDate = Format(DateAdd("m", iDayDiff, m_StartDate), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("m", 1, m_StartDate), "mm/dd/yyyy")
    
    lngOffset = txtRelPayPeriod
    
    m_StartDate = Format(DateAdd("m", lngOffset, m_StartDate), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("m", 1, m_StartDate), "mm/dd/yyyy")
    m_EndDate = Format(DateAdd("d", -1, m_EndDate), "mm/dd/yyyy")

End Sub

Public Sub CalculateSemiMonthlyDates()

Dim iDay As Integer
Dim iMonth As String
Dim lngYear As Long
Dim lngOffset As Long
Dim bEven As Boolean
Dim tempDate As String

    iDay = Day(Date)
    
    '@I#^ DO NOT ERASE testing...................
    'iDay = Day(Date + 10)
        
    lngOffset = txtRelPayPeriod

    If lngOffset Mod 2 = 0 Then
        bEven = True
    Else
        bEven = False
    End If

    If iDay < 15 Then
        If bEven Then
            iMonth = lngOffset / 2
            tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
            iMonth = Month(tempDate)
            lngYear = Year(tempDate)
            m_StartDate = "" & iMonth & "/01/" & lngYear & ""
            m_EndDate = "" & iMonth & "/15/" & lngYear & ""
        Else
            lngOffset = lngOffset - 1 ' added this 6/13/03 tb
            
            iMonth = (lngOffset) / 2
            tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
            iMonth = Month(tempDate)
            lngYear = Year(tempDate)
            m_StartDate = "" & iMonth & "/15/" & lngYear & ""
            tempDate = "" & iMonth & "/01/" & lngYear & ""
            tempDate = Format(DateAdd("m", 1, tempDate), "mm/dd/yyyy")
            tempDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")
            iDay = Day(tempDate)
            m_EndDate = "" & iMonth & "/" & iDay & "/" & lngYear & ""
        End If
    Else
        If bEven Then
            iMonth = lngOffset / 2
            tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
            iMonth = Month(tempDate)
            lngYear = Year(tempDate)
            m_StartDate = "" & iMonth & "/15/" & lngYear & ""
            tempDate = "" & iMonth & "/01/" & lngYear & ""
            tempDate = Format(DateAdd("m", 1, tempDate), "mm/dd/yyyy")
            tempDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")
            iDay = Day(tempDate)
            m_EndDate = "" & iMonth & "/" & iDay & "/" & lngYear & ""
        Else
            iMonth = (lngOffset + 1) / 2
            tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
            iMonth = Month(tempDate)
            lngYear = Year(tempDate)
            m_StartDate = "" & iMonth & "/01/" & lngYear & ""
            m_EndDate = "" & iMonth & "/15/" & lngYear & ""
            
        End If
    End If
        
End Sub

Public Function GetPayPeriodTypeID(PayPeriodID As Long) As Integer

Dim iTypeID As Integer

On Error GoTo SetPayPeriodRecSetToCombo_ERROR
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then

        m_PayPeriodRecSet.MoveFirst
        m_PayPeriodRecSet.Find "Id=" & PayPeriodID & "", 0, adSearchForward, 0

        If Not m_PayPeriodRecSet.EOF Then
            iTypeID = m_PayPeriodRecSet!Type
            GetPayPeriodTypeID = iTypeID
            Exit Function
        End If

    End If

Exit Function

SetPayPeriodRecSetToCombo_ERROR:

End Function


