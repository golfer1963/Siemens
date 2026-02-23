VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmUserPreference 
   Caption         =   "User Preferences"
   ClientHeight    =   5970
   ClientLeft      =   3345
   ClientTop       =   2640
   ClientWidth     =   8790
   Icon            =   "frmUserPreference.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5970
   ScaleWidth      =   8790
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   240
      TabIndex        =   26
      Top             =   120
      Width           =   5415
      Begin VB.ComboBox cmbTimeCardView 
         Height          =   315
         ItemData        =   "frmUserPreference.frx":014A
         Left            =   2040
         List            =   "frmUserPreference.frx":0154
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Time Card View:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   360
         TabIndex        =   28
         Top             =   360
         Width           =   1470
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4095
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   7223
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   "Auto Notification"
      TabPicture(0)   =   "frmUserPreference.frx":017E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame13"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Time Card Auto Selection"
      TabPicture(1)   =   "frmUserPreference.frx":019A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame3"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame3 
         Caption         =   "Auto Settings"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Left            =   -74760
         TabIndex        =   29
         Top             =   600
         Width           =   7935
         Begin VB.Frame Frame5 
            Height          =   1935
            Left            =   4200
            TabIndex        =   34
            Top             =   360
            Width           =   3375
            Begin VB.ComboBox cboPayPeriod 
               Height          =   315
               Left            =   360
               Style           =   2  'Dropdown List
               TabIndex        =   37
               Top             =   600
               Width           =   2655
            End
            Begin VB.TextBox txtRelPayPeriod 
               Height          =   315
               Left            =   360
               Locked          =   -1  'True
               TabIndex        =   36
               Top             =   1320
               Width           =   615
            End
            Begin VB.VScrollBar VScroll1 
               Height          =   315
               Left            =   960
               Max             =   100
               Min             =   -100
               TabIndex        =   35
               Top             =   1320
               Width           =   255
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Pay Period"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   0
               Left            =   360
               TabIndex        =   39
               Top             =   360
               Width           =   1005
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Relative Pay Period"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   3
               Left            =   360
               TabIndex        =   38
               Top             =   1080
               Width           =   1800
            End
         End
         Begin VB.Frame Frame4 
            Height          =   1935
            Left            =   360
            TabIndex        =   30
            Top             =   360
            Width           =   3615
            Begin VB.CheckBox chkAutoSelDateRange 
               Caption         =   "Auto Select Date Range"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   360
               TabIndex        =   33
               Top             =   1320
               Width           =   2655
            End
            Begin VB.CheckBox chkAutoSelAllEmps 
               Caption         =   "Auto Select All Employees"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   360
               TabIndex        =   32
               Top             =   840
               Width           =   2775
            End
            Begin VB.CheckBox chkAutoSelAllDepts 
               Caption         =   "Auto Select All Departments"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   360
               TabIndex        =   31
               Top             =   360
               Width           =   2895
            End
         End
      End
      Begin VB.Frame Frame13 
         Height          =   3375
         Left            =   240
         TabIndex        =   3
         Top             =   480
         Width           =   8055
         Begin VB.Frame Frame16 
            Height          =   1815
            Left            =   240
            TabIndex        =   20
            Top             =   1200
            Width           =   3375
            Begin VB.CheckBox ckAttLevelChange 
               Caption         =   "Attendance level change"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   40
               Top             =   1440
               Width           =   2775
            End
            Begin VB.CheckBox chkMissPunch 
               Caption         =   "Missing Punch"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   23
               Top             =   360
               Width           =   1695
            End
            Begin VB.CheckBox chkOTEvents 
               Caption         =   "Overtime Events"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   240
               TabIndex        =   22
               Top             =   720
               Width           =   2175
            End
            Begin VB.CheckBox chkApproachOT 
               Caption         =   "Approaching Overtime"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   21
               Top             =   1080
               Width           =   2415
            End
         End
         Begin VB.Frame Frame15 
            Height          =   735
            Left            =   240
            TabIndex        =   17
            Top             =   480
            Width           =   3375
            Begin VB.CheckBox chkAbsentShift 
               Caption         =   "Absent Shift"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   18
               Top             =   240
               Width           =   1455
            End
            Begin MSMask.MaskEdBox mskAbsShiftTimeDelay 
               Height          =   315
               Left            =   2280
               TabIndex        =   19
               Top             =   240
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   556
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
         End
         Begin VB.Frame Frame1 
            Height          =   2175
            Left            =   3960
            TabIndex        =   4
            Top             =   480
            Width           =   3855
            Begin VB.CheckBox chkLateActClockIn 
               Caption         =   "Late Actual Clock In"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   12
               Top             =   240
               Width           =   2415
            End
            Begin VB.CheckBox chkLatePaidClockIn 
               Caption         =   "Late Paid Clock In"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   11
               Top             =   720
               Width           =   2415
            End
            Begin VB.CheckBox chkEarlyActClockOut 
               Caption         =   "Early Actual Clock Out"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   10
               Top             =   1200
               Width           =   2535
            End
            Begin VB.CheckBox chkEarlyPaidClockOut 
               Caption         =   "Early Paid Clock Out"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   240
               TabIndex        =   9
               Top             =   1680
               Width           =   2295
            End
            Begin VB.TextBox txtLateActClockInMin 
               Height          =   285
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   8
               Text            =   "1"
               Top             =   240
               Width           =   495
            End
            Begin VB.TextBox txtLatePaidClockInMin 
               Height          =   285
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   7
               Text            =   "1"
               Top             =   720
               Width           =   495
            End
            Begin VB.TextBox txtEarlyActClockOutMin 
               Height          =   285
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   6
               Text            =   "1"
               Top             =   1200
               Width           =   495
            End
            Begin VB.TextBox txtEarlyPaidClockOutMin 
               Height          =   285
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   5
               Text            =   "1"
               Top             =   1680
               Width           =   495
            End
            Begin ComCtl2.UpDown UpDown1 
               Height          =   285
               Left            =   3360
               TabIndex        =   13
               Top             =   240
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   503
               _Version        =   327681
               Max             =   120
               Enabled         =   -1  'True
            End
            Begin ComCtl2.UpDown UpDown2 
               Height          =   285
               Left            =   3360
               TabIndex        =   14
               Top             =   720
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   503
               _Version        =   327681
               Max             =   120
               Enabled         =   -1  'True
            End
            Begin ComCtl2.UpDown UpDown3 
               Height          =   285
               Left            =   3360
               TabIndex        =   15
               Top             =   1200
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   503
               _Version        =   327681
               Max             =   120
               Enabled         =   -1  'True
            End
            Begin ComCtl2.UpDown UpDown4 
               Height          =   285
               Left            =   3360
               TabIndex        =   16
               Top             =   1680
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   503
               _Version        =   327681
               Max             =   120
               Enabled         =   -1  'True
            End
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Time Delay:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   17
            Left            =   2280
            TabIndex        =   25
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Minute Counter:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   0
            Left            =   6360
            TabIndex        =   24
            Top             =   240
            Width           =   1365
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   7200
      TabIndex        =   1
      Top             =   5400
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   5880
      TabIndex        =   0
      Top             =   5400
      Width           =   1215
   End
End
Attribute VB_Name = "frmUserPreference"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim m_Utility As cUtility
Private m_UserRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset


Public Sub OpenUserRecset()

Dim sSql As String

On Error GoTo OpenUserRecSet_ERROR:
    
    Set m_UserRecSet = New ADODB.Recordset
    
    With m_UserRecSet
    
        .CursorLocation = adUseClient
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        
        sSql = "select * from " & gApp.Database.Identifier & "USERS "
        sSql = sSql & "where id = '" & gApp.UserID & "'"
        
        .Open sSql, gApp.Database.ADOConnection
        
        If Not (.EOF And .BOF) Then
            
            FillScreenwithCurrentRecord
            
        Else
        
            MsgBox "The User ID is not currently in the System.      ", vbExclamation, "User Preferences"
            
        End If
    
    End With

Exit Sub

OpenUserRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmUserPreference|OpenUserRecset"

End Sub

Public Sub FillScreenwithCurrentRecord()

Dim i As Integer

On Error GoTo FillScreenwithCurrentRecord_ERROR:
    
    With m_UserRecSet
    
        If !timecard_view = 0 Then
            cmbTimeCardView.ListIndex = 0
        Else
            cmbTimeCardView.ListIndex = 1
        End If
        
        chkAbsentShift = !abs_shift
        mskAbsShiftTimeDelay = Trim(m_Utility.ConvertMinutestoTime(!abs_shift_timedelay))
        
        chkLateActClockIn = !late_act_clockin
        txtLateActClockInMin = !late_act_clockin_min
       
        chkLatePaidClockIn = !late_paid_clockin
        txtLatePaidClockInMin = !late_paid_clockin_min
        
        chkEarlyActClockOut = !early_act_clockout
        txtEarlyActClockOutMin = !early_act_clockout_min
        
        chkEarlyPaidClockOut = !early_paid_clockout
        txtEarlyPaidClockOutMin = !early_paid_clockout_min
        
        chkMissPunch = !miss_punch
        chkOTEvents = !ot_events
        chkApproachOT = !approach_ot
        ckAttLevelChange = !AttLevelChange
        
        chkAutoSelAllDepts = !AutoSel_AllDepts
        chkAutoSelAllEmps = !AutoSel_AllEmps
        chkAutoSelDateRange = !AutoSel_DateRange
        txtRelPayPeriod = !AutoSel_RelPayPeriod
        
        cboPayPeriod.ListIndex = 0
        If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
        
            m_PayPeriodRecSet.MoveFirst
            i = 0
            
            Do While Not m_PayPeriodRecSet.EOF
        
                If Trim(m_PayPeriodRecSet!id) = Trim(!AutoSel_PayPeriod) Then
                    cboPayPeriod.ListIndex = i
                    Exit Do
                End If
            
                m_PayPeriodRecSet.MoveNext
                i = i + 1
        
            Loop
                        
        End If

    
    End With
    
Exit Sub

FillScreenwithCurrentRecord_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmUserPreference|FillScreenwithCurrentRecord"

End Sub

Public Function CommitUpdate() As Boolean

Dim sMsg As String

On Error GoTo CommitUpdate_ERROR:

    CommitUpdate = True
    
    With m_UserRecSet

        If cmbTimeCardView.ListIndex = 0 Then
            !timecard_view = 0
        Else
            !timecard_view = 1
        End If
        
        !abs_shift = chkAbsentShift
        If InStr(mskAbsShiftTimeDelay, "#") = 0 Then
            If Left(mskAbsShiftTimeDelay, 2) = "99" And Right(mskAbsShiftTimeDelay, 2) > 0 Then
                MsgBox "cannot enter more than 99 minutes", vbCritical, "User Preferences"
                CommitUpdate = False
                mskAbsShiftTimeDelay.SetFocus
                Exit Function
            Else
                !abs_shift_timedelay = m_Utility.ConvertTimetoMinutes(CStr(mskAbsShiftTimeDelay.Text))
            End If
        Else
            sMsg = "A valid time must be entered in the Absent Time Delay text box"
            MsgBox sMsg, vbCritical, "User Preference"
            CommitUpdate = False
            mskAbsShiftTimeDelay.SetFocus
            Exit Function
        End If
             
        !late_act_clockin = chkLateActClockIn
        !late_act_clockin_min = txtLateActClockInMin

        !late_paid_clockin = chkLatePaidClockIn
        !late_paid_clockin_min = txtLatePaidClockInMin
        
        !early_act_clockout = chkEarlyActClockOut
        !early_act_clockout_min = txtEarlyActClockOutMin
        
        !early_paid_clockout = chkEarlyPaidClockOut
        !early_paid_clockout_min = txtEarlyPaidClockOutMin
        
        !miss_punch = chkMissPunch
        !ot_events = chkOTEvents
        !approach_ot = chkApproachOT
        !AttLevelChange = ckAttLevelChange
        
        !AutoSel_AllDepts = chkAutoSelAllDepts
        !AutoSel_AllEmps = chkAutoSelAllEmps
        !AutoSel_DateRange = chkAutoSelDateRange
        !AutoSel_RelPayPeriod = txtRelPayPeriod

        If cboPayPeriod.ListIndex <> -1 Then
            m_PayPeriodRecSet.MoveFirst
            m_PayPeriodRecSet.Move cboPayPeriod.ListIndex
            !AutoSel_PayPeriod = m_PayPeriodRecSet!id
        Else
            !AutoSel_PayPeriod = Null
        End If

        .Update
        
    End With

Exit Function

CommitUpdate_ERROR:

    CommitUpdate = False
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmUserPreference|CommitUpdate"

End Function

Public Sub FillPayPeriodCombo()

Dim i As Integer
    
    cboPayPeriod.Clear
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
        
        m_PayPeriodRecSet.MoveFirst
        
        For i = 1 To m_PayPeriodRecSet.RecordCount
            cboPayPeriod.AddItem Trim(m_PayPeriodRecSet!Description)
            cboPayPeriod.ItemData(i - 1) = m_PayPeriodRecSet!id
            m_PayPeriodRecSet.MoveNext
        Next
        
    End If
    
    cboPayPeriod.ListIndex = 0

End Sub

Public Sub StartProc()

    FillPayPeriodCombo
    OpenUserRecset
    
End Sub

Private Sub cmdCancel_Click()

    Me.Hide
    
End Sub

Private Sub cmdOK_Click()

    If CommitUpdate Then
        Me.Hide
    End If
    
End Sub

Private Sub Form_Load()

    Set m_Utility = New cUtility
    
End Sub

Private Sub mskAbsShiftTimeDelay_Change()

Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskAbsShiftTimeDelay.Text
    
    st = mskAbsShiftTimeDelay.Text
    If Mid(mskAbsShiftTimeDelay.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskAbsShiftTimeDelay.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskAbsShiftTimeDelay.Text = st
            Beep
        End If
    End If

End Sub

Private Sub UpDown1_Change()

    txtLateActClockInMin.Text = UpDown1.Value

End Sub

Private Sub UpDown2_Change()

    txtLatePaidClockInMin.Text = UpDown2.Value

End Sub

Private Sub UpDown3_Change()

    txtEarlyActClockOutMin.Text = UpDown3.Value

End Sub

Private Sub UpDown4_Change()

    txtEarlyPaidClockOutMin.Text = UpDown4.Value

End Sub

Private Sub VScroll1_Change()

    txtRelPayPeriod = VScroll1.Value * (-1)
    
End Sub

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property
