VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Begin VB.UserControl ucSysConfigMain 
   ClientHeight    =   7635
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10785
   ScaleHeight     =   7635
   ScaleWidth      =   10785
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   120
      TabIndex        =   54
      Top             =   0
      Width           =   2655
      _LayoutVersion  =   1
      _ExtentX        =   4683
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucSysConfigMain.ctx":0000
   End
   Begin VB.Frame frConfig 
      Height          =   6495
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   10455
      Begin VB.Frame Frame2 
         Caption         =   "Attend. Point Eval."
         Height          =   1935
         Index           =   10
         Left            =   5280
         TabIndex        =   55
         Top             =   4320
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   46
            Left            =   240
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   45
            Left            =   240
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   44
            Left            =   240
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   495
            Index           =   43
            Left            =   240
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   1320
            Width           =   2055
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Pay Code/Rate Mapping"
         Height          =   1935
         Index           =   9
         Left            =   7800
         TabIndex        =   49
         Top             =   240
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Employee  Level"
            Height          =   495
            Index           =   42
            Left            =   240
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   41
            Left            =   240
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   40
            Left            =   240
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   39
            Left            =   240
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Personal Accrual"
         Height          =   1935
         Index           =   8
         Left            =   7800
         TabIndex        =   41
         Top             =   2280
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Disable"
            Height          =   195
            Index           =   38
            Left            =   240
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   1560
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   255
            Index           =   35
            Left            =   240
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   255
            Index           =   34
            Left            =   240
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   375
            Index           =   33
            Left            =   240
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   840
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   375
            Index           =   32
            Left            =   240
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Sick Accrual"
         Height          =   1935
         Index           =   7
         Left            =   5280
         TabIndex        =   36
         Top             =   2280
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Disable"
            Height          =   210
            Index           =   37
            Left            =   240
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   1560
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   255
            Index           =   31
            Left            =   240
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   255
            Index           =   30
            Left            =   240
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   375
            Index           =   29
            Left            =   240
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   840
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   375
            Index           =   28
            Left            =   240
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Vacation Accrual"
         Height          =   1935
         Index           =   6
         Left            =   5280
         TabIndex        =   31
         Top             =   240
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Disable"
            Height          =   210
            Index           =   36
            Left            =   240
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   1560
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   225
            Index           =   27
            Left            =   240
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   360
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   195
            Index           =   26
            Left            =   240
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   300
            Index           =   25
            Left            =   240
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   330
            Index           =   24
            Left            =   240
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1695
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Auto Lunch"
         Height          =   1935
         Index           =   5
         Left            =   2760
         TabIndex        =   6
         Top             =   4320
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   495
            Index           =   7
            Left            =   240
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1320
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   6
            Left            =   240
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   5
            Left            =   240
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   4
            Left            =   240
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Auto Fill Hours"
         Height          =   1935
         Index           =   4
         Left            =   240
         TabIndex        =   5
         Top             =   4320
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   23
            Left            =   240
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   22
            Left            =   240
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   21
            Left            =   240
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   495
            Index           =   20
            Left            =   240
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1815
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "General"
         Height          =   1935
         Index           =   3
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   19
            Left            =   240
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   18
            Left            =   240
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   17
            Left            =   240
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   600
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   495
            Index           =   16
            Left            =   240
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1695
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Rounding Rules"
         Height          =   1935
         Index           =   2
         Left            =   240
         TabIndex        =   4
         Top             =   2280
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   15
            Left            =   240
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   14
            Left            =   240
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   960
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   13
            Left            =   240
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   495
            Index           =   12
            Left            =   240
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1575
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Overtime"
         Height          =   1935
         Index           =   1
         Left            =   2760
         TabIndex        =   2
         Top             =   240
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   11
            Left            =   240
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   10
            Left            =   240
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   9
            Left            =   240
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee  Level"
            Height          =   495
            Index           =   8
            Left            =   240
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1695
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Holiday"
         Height          =   1935
         Index           =   0
         Left            =   2760
         TabIndex        =   3
         Top             =   2280
         Width           =   2415
         Begin VB.OptionButton option1 
            Caption         =   "Employee Level"
            Height          =   495
            Index           =   3
            Left            =   240
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1695
         End
         Begin VB.OptionButton option1 
            Caption         =   "Department Level"
            Height          =   495
            Index           =   2
            Left            =   240
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   600
            Width           =   1935
         End
         Begin VB.OptionButton option1 
            Caption         =   "Employee Class Level"
            Height          =   495
            Index           =   1
            Left            =   240
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   960
            Width           =   2055
         End
         Begin VB.OptionButton option1 
            Caption         =   "Company Level"
            Height          =   495
            Index           =   0
            Left            =   240
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
      End
   End
End
Attribute VB_Name = "ucSysConfigMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_recSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_HolidaysRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private m_ScreenUpdateInProcess As Boolean
Private m_lbStatus As Control
Private m_pbStatus As Control

Private Const KOff = 0
Private Const KEdit = 2

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
    Select Case Tool.ID
            
        Case 1
        
            EditRecord
            
        Case 2
        
            CommitUpdate
            
        Case 3
        
            CancelUpdate
            
        Case 0
        
            Load frmTimeRule
            frmTimeRule.PayCodeRecSet = m_PayCodeRecSet
            frmTimeRule.ConfigRecSet = m_recSet
            frmTimeRule.HolidayRecSet = m_HolidaysRecSet
            frmTimeRule.FillComboBoxes
            frmTimeRule.OpenDynaset ("CMP")
            frmTimeRule.FillPayCodeRateSpread
            frmTimeRule.FillHolidayList
            frmTimeRule.FillAccrualSpreads
            frmTimeRule.SetTabs
            frmTimeRule.Show 1
            Unload frmTimeRule

    End Select
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ACBCustMain|ucSysConfigMain|Click"

End Sub





Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    m_recSet.MoveFirst
    
Exit Sub
        
SetToBookMark_ERROR:

    
End Sub


Public Sub FillScreenwithCurrentRecord()

On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    With m_recSet
    
        If Not (.EOF And .BOF) Then
        
        m_recSet.MoveFirst
            
            Select Case !General
                Case 0
                    Option1.item(19).Value = True
                Case 1
                    Option1.item(17).Value = True
                Case 2
                    Option1.item(18).Value = True
                Case 3
                    Option1.item(16).Value = True
            End Select
                        
            Select Case !Overtime
                Case 0
                    Option1.item(11).Value = True
                Case 1
                    Option1.item(9).Value = True
                Case 2
                    Option1.item(10).Value = True
                Case 3
                    Option1.item(8).Value = True
            End Select
            
            Select Case !holiday
                Case 0
                    Option1.item(0).Value = True
                Case 1
                    Option1.item(2).Value = True
                Case 2
                    Option1.item(1).Value = True
                Case 3
                    Option1.item(3).Value = True
            End Select

            Select Case !Rounding
                Case 0
                    Option1.item(15).Value = True
                Case 1
                    Option1.item(13).Value = True
                Case 2
                    Option1.item(14).Value = True
                Case 3
                    Option1.item(12).Value = True
            End Select
                       
            Select Case !AutoFill
                Case 0
                    Option1.item(23).Value = True
                Case 1
                    Option1.item(21).Value = True
                Case 2
                    Option1.item(22).Value = True
                Case 3
                    Option1.item(20).Value = True
            End Select
            
            Select Case !AutoLunch
                Case 0
                    Option1.item(4).Value = True
                Case 1
                    Option1.item(6).Value = True
                Case 2
                    Option1.item(5).Value = True
                Case 3
                    Option1.item(7).Value = True
            End Select
            
            Select Case !vacationaccrual
                Case 0
                    Option1.item(27).Value = True
                Case 1
                    Option1.item(25).Value = True
                Case 2
                    Option1.item(26).Value = True
                Case 3
                    Option1.item(24).Value = True
                 Case 4
                    Option1.item(36).Value = True
                End Select
                
            Select Case !sickaccrual
                Case 0
                    Option1.item(28).Value = True
                Case 1
                    Option1.item(30).Value = True
                Case 2
                    Option1.item(29).Value = True
                Case 3
                    Option1.item(31).Value = True
                 Case 4
                    Option1.item(37).Value = True
                End Select
                
            Select Case !personalaccrual
                Case 0
                    Option1.item(32).Value = True
                Case 1
                    Option1.item(34).Value = True
                Case 2
                    Option1.item(33).Value = True
                Case 3
                    Option1.item(35).Value = True
                 Case 4
                    Option1.item(38).Value = True
            End Select
            
            Select Case !paycoderatemap
                Case 0
                    Option1.item(39).Value = True
                Case 1
                    Option1.item(41).Value = True
                Case 2
                    Option1.item(40).Value = True
                Case 3
                    Option1.item(42).Value = True
            End Select

            Select Case !AttendPointEval
                Case 0
                    Option1.item(46).Value = True
                Case 1
                    Option1.item(44).Value = True
                Case 2
                    Option1.item(45).Value = True
                Case 3
                    Option1.item(43).Value = True
            End Select

       End If
        
    End With
    
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucSysConfigMain|FillScreenwithCurrentRecord"
      
End Sub

Public Sub StartProc()

    SetEditMode KOff
    
End Sub

Public Sub SetEditMode(Mode As Integer)
Dim editMode As Boolean

    '
    ' Set screen for editing
    '
    m_Mode = Mode
    
    If m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
            
    EnableDisableButtons
    
End Sub


Public Sub CommitUpdate()

On Error GoTo LocalErr:

    With m_recSet
    
        '
        ' Check Radio buttons for General Frame. tkr
        '
        
        If Option1.item(19).Value = True Then
            !General = 0
        ElseIf Option1.item(17).Value = True Then
            !General = 1
        ElseIf Option1.item(18).Value = True Then
            !General = 2
        ElseIf Option1.item(16).Value = True Then
            !General = 3
        End If
        
        '
        ' Check Radio buttons for Overtime Frame. tkr
        '
        
        If Option1.item(11).Value = True Then
            !Overtime = 0
        ElseIf Option1.item(9).Value = True Then
            !Overtime = 1
        ElseIf Option1.item(10).Value = True Then
            !Overtime = 2
        ElseIf Option1.item(8).Value = True Then
            !Overtime = 3
        End If
    
        '
        ' Check Radio buttons for Holiday Frame. tkr
        '
        
        If Option1.item(0).Value = True Then
            !holiday = 0
        ElseIf Option1.item(2).Value = True Then
            !holiday = 1
        ElseIf Option1.item(1).Value = True Then
            !holiday = 2
        ElseIf Option1.item(3).Value = True Then
            !holiday = 3
        End If
        
        '
        ' Check Radio buttons for Rounding Frame. tkr
        '
        
        If Option1.item(15).Value = True Then
            !Rounding = 0
        ElseIf Option1.item(13).Value = True Then
            !Rounding = 1
        ElseIf Option1.item(14).Value = True Then
            !Rounding = 2
        ElseIf Option1.item(12).Value = True Then
            !Rounding = 3
        End If
    
        '
        ' Check Radio buttons for Auto Fill Frame. tkr
        '
        
        If Option1.item(23).Value = True Then
            !AutoFill = 0
        ElseIf Option1.item(21).Value = True Then
            !AutoFill = 1
        ElseIf Option1.item(22).Value = True Then
            !AutoFill = 2
        ElseIf Option1.item(20).Value = True Then
            !AutoFill = 3
        End If
        
        '
        ' Check Radio buttons for Auto Lunch Frame. tkr
        '
        
        If Option1.item(4).Value = True Then
            !AutoLunch = 0
        ElseIf Option1.item(6).Value = True Then
            !AutoLunch = 1
        ElseIf Option1.item(5).Value = True Then
            !AutoLunch = 2
        ElseIf Option1.item(7).Value = True Then
            !AutoLunch = 3
        End If
        

        ' Vacation Accrual
        
        If Option1.item(27).Value = True Then
            !vacationaccrual = 0
        ElseIf Option1.item(25).Value = True Then
            !vacationaccrual = 1
        ElseIf Option1.item(26).Value = True Then
            !vacationaccrual = 2
        ElseIf Option1.item(24).Value = True Then
            !vacationaccrual = 3
        ElseIf Option1.item(36).Value = True Then
            !vacationaccrual = 4
        End If
        
        ' Sick Accrual
        
        If Option1.item(28).Value = True Then
            !sickaccrual = 0
        ElseIf Option1.item(30).Value = True Then
            !sickaccrual = 1
        ElseIf Option1.item(29).Value = True Then
            !sickaccrual = 2
        ElseIf Option1.item(31).Value = True Then
            !sickaccrual = 3
        ElseIf Option1.item(37).Value = True Then
            !sickaccrual = 4
        End If
        
        ' Personal Accrual
        
        If Option1.item(32).Value = True Then
            !personalaccrual = 0
        ElseIf Option1.item(34).Value = True Then
            !personalaccrual = 1
        ElseIf Option1.item(33).Value = True Then
            !personalaccrual = 2
        ElseIf Option1.item(35).Value = True Then
            !personalaccrual = 3
        ElseIf Option1.item(38).Value = True Then
            !personalaccrual = 4
        End If
        
        'PayCode Rate Mapping
        
        If Option1.item(39).Value = True Then
            !paycoderatemap = 0
        ElseIf Option1.item(41).Value = True Then
            !paycoderatemap = 1
        ElseIf Option1.item(40).Value = True Then
            !paycoderatemap = 2
        ElseIf Option1.item(42).Value = True Then
            !paycoderatemap = 3
        End If
        
        If Option1.item(46).Value = True Then
            !AttendPointEval = 0
        ElseIf Option1.item(44).Value = True Then
            !AttendPointEval = 1
        ElseIf Option1.item(45).Value = True Then
            !AttendPointEval = 2
        ElseIf Option1.item(43).Value = True Then
            !AttendPointEval = 3
        End If

        .Update
    
    End With
    
    '
    ' To repopulate the config object. tkr
    '
    
    gApp.PopulateConfigObject
    
    SetEditMode False
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucSysConfigMain|CommitUpdate"
    
End Sub


Public Sub CancelUpdate()

On Error GoTo CANCELUPDATE_ERROR

    
    m_recSet.CancelUpdate
    SetEditMode False
    m_recSet.Bookmark = m_CurrentBookmark
    FillScreenwithCurrentRecord
    
Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucSysConfigMain|CancelUpdate"
    End If

End Sub

Public Sub EditRecord()

On Error GoTo EDITRECORD_ERROR

    If m_recSet.EOF And m_recSet.BOF Then
        m_recSet.AddNew
    End If

'
' Set buttons to edit mode
'
    SetEditMode KEdit
    
Exit Sub
    
EDITRECORD_ERROR:

    SetEditMode False
    If err = 3021 Then
        MsgBox "No current record. You must add a record before editing."
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucSysConfigMain|InitScreen"
    End If

End Sub


Public Sub InitScreen()

On Error GoTo InitScreen_ERROR

    m_recSet.MoveFirst
    FillScreenwithCurrentRecord
    
Exit Sub

InitScreen_ERROR:

    If err = 3021 Then
    
    Else
       gApp.ErrorHandler.HandleError err.Number, err.Description, "ucSysConfigMain|InitScreen"
    End If

End Sub
'--------------------------------------------------------------------------------------
'
' The purpose of this function is to set the toolbar to allow for 'Add', 'Edit',
' 'Delete', etc.
'
'--------------------------------------------------------------------------------------
Public Sub EnableDisableButtons()

Dim i As Integer
Dim editMode As Boolean

    If m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
  
    If gApp.UserObject.SysConfig = 1 Then 'Read Only
    
        For i = 1 To 4
            ACBCustMain.Tools(i).Enabled = False
        Next i
        ACBCustMain.Tools(0).Enabled = False
                
    Else   ' Full Access!!!!!!
    
        If Not (m_recSet.EOF And m_recSet.BOF) Then 'Records are present
            
            If editMode = True Then
                'Edit Mode
                ACBCustMain.Tools(1).Enabled = False
                For i = 2 To 3
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                ACBCustMain.Tools(0).Enabled = False
            Else
                'Non-Edit mode
                ACBCustMain.Tools(1).Enabled = True
                For i = 2 To 3
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = True
            End If
        
        Else  'No Records present- Empty Rec Set!!!
        
            For i = 1 To 3
                ACBCustMain.Tools(i).Enabled = False
            Next i
            ACBCustMain.Tools(0).Enabled = False
            
        End If
        
    End If

End Sub

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to the system configuration?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub

Public Property Let SystemRecSet(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue

End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property

Public Property Let HolidaysRecSet(ByVal vNewValue As Variant)

    Set m_HolidaysRecSet = vNewValue

End Property

Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

