VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.UserControl ucSchViewerWiz 
   ClientHeight    =   6990
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8850
   ScaleHeight     =   6990
   ScaleWidth      =   8850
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
      Height          =   5175
      Left            =   360
      TabIndex        =   46
      Top             =   960
      Visible         =   0   'False
      Width           =   6972
      Begin VB.Frame Frame4 
         Caption         =   "Pay Period"
         Height          =   2295
         Left            =   120
         TabIndex        =   52
         Top             =   1560
         Width           =   4692
         Begin VB.ComboBox cboPayPeriod 
            Height          =   315
            Left            =   120
            TabIndex        =   56
            Text            =   "Combo1"
            Top             =   480
            Width           =   1815
         End
         Begin VB.TextBox txtRelPayPeriod 
            Height          =   315
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   55
            Top             =   480
            Width           =   375
         End
         Begin VB.CommandButton cmdSetDates 
            Caption         =   "&Set Dates"
            Height          =   375
            Left            =   120
            TabIndex        =   54
            Top             =   960
            Width           =   1335
         End
         Begin VB.VScrollBar VScroll1 
            Height          =   315
            Left            =   2640
            Max             =   100
            Min             =   -100
            TabIndex        =   53
            Top             =   480
            Width           =   255
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Relative Time/Pay Period"
            Height          =   192
            Index           =   2
            Left            =   2280
            TabIndex        =   57
            Top             =   240
            Width           =   2052
         End
      End
      Begin VB.Frame Frame5 
         Height          =   735
         Left            =   120
         TabIndex        =   47
         Top             =   720
         Width           =   4812
         Begin MSComCtl2.DTPicker DTStart 
            Height          =   255
            Left            =   960
            TabIndex        =   48
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   133890049
            CurrentDate     =   39149
         End
         Begin MSComCtl2.DTPicker DTEnd 
            Height          =   255
            Left            =   3120
            TabIndex        =   49
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   133890049
            CurrentDate     =   39149
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Start Date"
            Height          =   192
            Index           =   0
            Left            =   120
            TabIndex        =   51
            Top             =   240
            Width           =   720
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "End Date:"
            Height          =   192
            Index           =   1
            Left            =   2400
            TabIndex        =   50
            Top             =   240
            Width           =   720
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
         TabIndex        =   58
         Top             =   360
         Width           =   3855
      End
   End
   Begin VB.Frame frSummary 
      Caption         =   "Summary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5055
      Left            =   120
      TabIndex        =   10
      Top             =   720
      Visible         =   0   'False
      Width           =   7335
      Begin VB.Frame frmFilter 
         Caption         =   "Filter"
         Height          =   3015
         Left            =   2520
         TabIndex        =   31
         Top             =   1920
         Width           =   4695
         Begin VB.ComboBox cmbPaycode 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   44
            Top             =   2520
            Width           =   2895
         End
         Begin VB.OptionButton attApp 
            Caption         =   "Approved"
            Height          =   195
            Index           =   0
            Left            =   2160
            TabIndex        =   43
            Top             =   1920
            Width           =   1095
         End
         Begin VB.OptionButton attApp 
            Caption         =   "Un-Approved"
            Height          =   195
            Index           =   1
            Left            =   3240
            TabIndex        =   42
            Top             =   1920
            Value           =   -1  'True
            Width           =   1335
         End
         Begin VB.Frame Frame2 
            BorderStyle     =   0  'None
            Caption         =   "Frame2"
            Height          =   495
            Left            =   2040
            TabIndex        =   39
            Top             =   1320
            Width           =   2535
            Begin VB.OptionButton payApp 
               Caption         =   "Un-Approved"
               Height          =   195
               Index           =   1
               Left            =   1200
               TabIndex        =   41
               Top             =   120
               Value           =   -1  'True
               Width           =   1335
            End
            Begin VB.OptionButton payApp 
               Caption         =   "Approved"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   40
               Top             =   120
               Width           =   1095
            End
         End
         Begin VB.CheckBox chAttapproval 
            Caption         =   "Attendance officer approval"
            Height          =   375
            Left            =   120
            TabIndex        =   38
            Top             =   1800
            Width           =   1935
         End
         Begin VB.CheckBox chPayapproval 
            Caption         =   "Payroll officer approval"
            Height          =   375
            Left            =   120
            TabIndex        =   37
            Top             =   1320
            Width           =   1935
         End
         Begin VB.CheckBox chMissingPunch 
            Caption         =   "Missing Punches"
            Height          =   375
            Left            =   120
            TabIndex        =   36
            Top             =   240
            Width           =   2175
         End
         Begin VB.CheckBox chAbsent 
            Caption         =   "Absent Shifts"
            Height          =   375
            Left            =   120
            TabIndex        =   35
            Top             =   600
            Width           =   2175
         End
         Begin VB.CheckBox chSchexception 
            Caption         =   "Schedule Exceptions -   Minutes"
            Height          =   375
            Left            =   120
            TabIndex        =   34
            Top             =   960
            Width           =   2655
         End
         Begin VB.TextBox txtExceptions 
            Height          =   285
            Left            =   2880
            Locked          =   -1  'True
            TabIndex        =   33
            Text            =   "1"
            Top             =   960
            Width           =   375
         End
         Begin ComCtl2.UpDown UpDown1 
            Height          =   285
            Left            =   3240
            TabIndex        =   32
            Top             =   960
            Width           =   240
            _ExtentX        =   450
            _ExtentY        =   503
            _Version        =   327681
            Max             =   120
            Enabled         =   -1  'True
         End
         Begin VB.Label Label4 
            Caption         =   "Paycode"
            Height          =   255
            Left            =   120
            TabIndex        =   45
            Top             =   2280
            Width           =   1335
         End
      End
      Begin VB.TextBox txtSumStopdate 
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   1440
         Width           =   1215
      End
      Begin VB.TextBox txtSumStartdate 
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3600
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   840
         Width           =   1215
      End
      Begin ComctlLib.ListView LVCardSummary 
         Height          =   3975
         Left            =   240
         TabIndex        =   12
         Top             =   840
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   7011
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483648
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Employees"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Card No."
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView LVDeptSummary 
         Height          =   2775
         Left            =   240
         TabIndex        =   11
         Top             =   840
         Visible         =   0   'False
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   12632256
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   1
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Departments"
            Object.Width           =   5292
         EndProperty
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2520
         TabIndex        =   17
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Start Date:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2520
         TabIndex        =   15
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   "Summary of your selection."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   18
         Top             =   480
         Width           =   6735
      End
   End
   Begin VB.Frame frAttOfficer 
      Caption         =   "Department Selecter"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4335
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   6975
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add >>"
         Height          =   375
         Index           =   0
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1320
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAll 
         Caption         =   "All >>"
         Height          =   375
         Index           =   1
         Left            =   2880
         TabIndex        =   4
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdRemove 
         Caption         =   "<< Remove"
         Height          =   375
         Index           =   2
         Left            =   2880
         TabIndex        =   3
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAll 
         Caption         =   "<< All"
         Height          =   375
         Index           =   3
         Left            =   2880
         TabIndex        =   2
         Top             =   3240
         Width           =   975
      End
      Begin ComctlLib.ListView LVDeptSource 
         Height          =   2895
         Left            =   360
         TabIndex        =   6
         Top             =   1080
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   5106
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   1
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Departments"
            Object.Width           =   5292
         EndProperty
      End
      Begin ComctlLib.ListView LVDeptTarget 
         Height          =   2895
         Left            =   4200
         TabIndex        =   7
         Top             =   1080
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   5106
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   1
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Departments"
            Object.Width           =   5292
         EndProperty
      End
      Begin VB.Label lbLoc 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select Departments"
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
         Left            =   2565
         TabIndex        =   16
         Top             =   240
         Width           =   2085
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   375
      Left            =   4920
      TabIndex        =   9
      Top             =   5280
      Width           =   975
   End
   Begin VB.CommandButton cmdFinish 
      Caption         =   "Finish"
      Enabled         =   0   'False
      Height          =   375
      Left            =   5880
      TabIndex        =   8
      Top             =   5280
      Width           =   975
   End
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "< Previous"
      Enabled         =   0   'False
      Height          =   375
      Left            =   3960
      TabIndex        =   0
      Top             =   5280
      Width           =   975
   End
   Begin VB.Frame frEmployee 
      Caption         =   "Employee Selecter"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5055
      Left            =   120
      TabIndex        =   19
      Top             =   120
      Visible         =   0   'False
      Width           =   6735
      Begin VB.Frame Frame1 
         Caption         =   "Filter"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   360
         TabIndex        =   26
         Top             =   360
         Width           =   6015
         Begin VB.OptionButton opActive 
            Caption         =   "Active Only"
            Height          =   255
            Left            =   3480
            TabIndex        =   30
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton opAll 
            Caption         =   "All"
            Height          =   255
            Left            =   3480
            TabIndex        =   29
            Top             =   840
            Width           =   975
         End
         Begin VB.ComboBox cboAttribute 
            Height          =   315
            ItemData        =   "ucSchViewerWiz.ctx":0000
            Left            =   360
            List            =   "ucSchViewerWiz.ctx":0010
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   360
            Width           =   2055
         End
         Begin VB.ComboBox cboValue 
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   840
            Width           =   2055
         End
      End
      Begin VB.CommandButton cmdAddFile 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllFile 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   23
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveFile 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   22
         Top             =   3600
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllFile 
         Caption         =   "<< All"
         Height          =   375
         Left            =   2880
         TabIndex        =   21
         Top             =   4080
         Width           =   975
      End
      Begin ComctlLib.ListView LVCardSource 
         Height          =   2775
         Left            =   360
         TabIndex        =   20
         Top             =   2040
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Employee"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Badge"
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView LVCardTarget 
         Height          =   2775
         Left            =   4200
         TabIndex        =   25
         Top             =   2040
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4895
         View            =   3
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         _Version        =   327682
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Employee"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Badge"
            Object.Width           =   2540
         EndProperty
      End
   End
   Begin ComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   4920
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   1
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ucSchViewerWiz.ctx":0049
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ucSchViewerWiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private stepCounter As Integer
Private m_WhereClause As String
Private m_BadgeWhereClause As String
Private m_StartDate As String
Private m_EndDate As String
Private msValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private miIndex As Integer
Private m_Utility As cUtility
Private m_colValueId As Collection
Private m_colSourceId As Collection
Private m_PayCodeRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset
Private m_lbStatus As Control
Private m_pbStatus As Control
Private m_bSettingCombo As Boolean


Private m_TempEmployeeRecSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset

Public Sub OpenDynasets(UserID As String, userType As Integer) 'uses Join SQL
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenEmployeeRecSet_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    Screen.MousePointer = 13
    m_pbStatus.Max = 2
    m_pbStatus.Value = 1
    m_lbStatus.Caption = "Querying the database..."
    m_lbStatus.Refresh
    
    Set m_TempEmployeeRecSet = Nothing
    Set m_TempEmployeeRecSet = New ADODB.Recordset
    
    m_TempEmployeeRecSet.CursorLocation = adUseClient
    m_TempEmployeeRecSet.LockType = adLockOptimistic
    m_TempEmployeeRecSet.CursorType = adOpenKeyset
    
    SQLStr = "Select * from " & gApp.Database.Identifier & ""
    SQLStr = SQLStr & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
    SQLStr = SQLStr & "where USER_EMPLOYEE_MAP.Users_ID='" & gApp.UserID & "' "
    SQLStr = SQLStr & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "
        
    AddValueFilter
    
    SQLStr = SQLStr & msValueFilter
    
    m_TempEmployeeRecSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_TempEmployeeRecSet.RecordCount
    
    If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then
        MsgBox "There are no employees in this grouping.         ", vbInformation
    End If
    
    m_pbStatus.Value = 2

    InitListboxes
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OpenEmployeeRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucImportWiz|OpenEmployeeRecSet"
    
End Sub

Public Sub InitListboxes()
Dim tempitem As listitem
    
    stepCounter = 1
    ShowPanel
    
    '
    ' load employees into employee list box
    '
    
    FillEmployeeList
    
End Sub


Public Sub AddValueFilter()

Dim temp As String

On Local Error GoTo LocalErr:

    Select Case msValue
    
        Case "ALL"
        
            msValueFilter = ""
            
        Case "EMP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " and employee_class = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"
            
        Case "DEP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " and dept_id = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"
    
        Case "ATT" '@@ Attendance Officer Filter.
        
            temp = m_colValueId.Count
            temp = Trim(m_colValueId.item(cboValue.ListIndex + 1))
            
            Set User_Emp_MapRecSet = Nothing
            Set User_Emp_MapRecSet = New ADODB.Recordset
            
            With User_Emp_MapRecSet
            
                .CursorLocation = adUseClient
                .Open "select * from " & gApp.Database.Identifier & "user_Employee_Map where users_id = '" & temp & "'", gApp.Database.ADOConnection, adOpenDynamic, adLockOptimistic
                
                If .EOF And .BOF Then
                    msValueFilter = ""
                    Exit Sub
                End If
            
                .MoveFirst
                
                msValueFilter = " and badge in ("
                
                Do While Not .EOF
                
                    msValueFilter = msValueFilter & "'" & Trim(.Fields("employee_id")) & "', "
                
                    .MoveNext
                Loop
                
                msValueFilter = Left(msValueFilter, Len(msValueFilter) - 2) & ")"
                
            End With
        
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|AddValueFilter"

End Sub
Private Sub cboAttribute_Click()

Dim sSql As String
Dim userType As Integer

On Error GoTo LocalErr:
    
    Select Case UCase(Trim(cboAttribute.Text))
    
        Case "ALL"
            
            cboValue.Clear
            msValue = "ALL"
            
            If gApp.UserObject.AttOfficer Then
                userType = 0
            ElseIf gApp.UserObject.PayOfficer Then
                userType = 1
            Else
                userType = 2
            End If
            
            cboValue.Enabled = False
            
            OpenDynasets gApp.UserObject.UserID, userType
    
        Case "EMPLOYEE CLASS"
            
            sSql = "select description, employeeclass_id from " & gApp.Database.Identifier & "EMPLOYEECLASSES order by description"
    
            cboValue.Clear
            LVCardSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "EMP"
    
            cboValue.ListIndex = 0
        
        Case "DEPARTMENT"
    
            sSql = "select description, dept_id from " & gApp.Database.Identifier & "DEPARTMENT order by description"
    
            cboValue.Clear
            LVCardSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "DEP"
        
            cboValue.ListIndex = 0
            
        Case "ATTENDANCE OFFICER"
        
            sSql = "select lastname, firstname, id from " & gApp.Database.Identifier & "users "
            sSql = sSql & " where attofficer = '1'"
            sSql = sSql & "order by lastname"
    
            cboValue.Clear
            LVCardSource.listItems.Clear
            PopComboBoxTwoFields sSql, cboValue
            
            ValueComboToggle
            
            msValue = "ATT"
        
            cboValue.ListIndex = 0
            
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|cboAttribute|Click"
    
End Sub


Private Sub cmdSetDates_Click()

    If Not m_bSettingCombo Then
        CalculateDates
    End If

End Sub

Public Sub CalculateDates()

Dim lngID As Long
Dim iToday As Integer
Dim iStartDay As Integer
Dim iDayDiff As Single
Dim sFirstDay As String
Dim sLastDay As String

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
Dim tempDate As String
Dim iMonth As String
Dim lngYear As Long

    lngOffset = txtRelPayPeriod
    
    tempDate = Format(DateAdd("m", lngOffset, Date), "mm/dd/yyyy")
       
    iMonth = Month(tempDate)
    lngYear = Year(tempDate)

    m_StartDate = "" & iMonth & "/01/" & lngYear & ""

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
Dim startDay As String
Dim endday As Integer


    iDay = Day(Date)
        
    lngOffset = txtRelPayPeriod

    If iDay < 15 Then
    
        If lngOffset < 0 Then
            iMonth = Fix((lngOffset + 1) / 2) - 1
        Else
            iMonth = Int(lngOffset / 2)
        End If
                    
        tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
        iMonth = Month(tempDate)
        lngYear = Year(tempDate)
        
        If lngOffset Mod 2 = 0 Then
            startDay = "01"
            endday = "15"
        Else
            startDay = "16"
            tempDate = "" & iMonth & "/01/" & lngYear & ""
            tempDate = Format(DateAdd("m", 1, tempDate), "mm/dd/yyyy")
            tempDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")
            endday = Day(tempDate)
        End If
        
        m_StartDate = CStr(iMonth) & "/" + startDay + "/" & CStr(lngYear)
        m_EndDate = CStr(iMonth) & "/" & CStr(endday) & "/" & CStr(lngYear)
              
    Else
    
        If lngOffset < 0 Then
            iMonth = Fix(lngOffset / 2)
        Else
            iMonth = Int((lngOffset - 1) / 2) + 1
        End If
                    
        tempDate = Format(DateAdd("m", iMonth, Date), "mm/dd/yyyy")
        iMonth = Month(tempDate)
        lngYear = Year(tempDate)
        
        If lngOffset Mod 2 = 0 Then
            startDay = "16"
            tempDate = "" & iMonth & "/01/" & lngYear & ""
            tempDate = Format(DateAdd("m", 1, tempDate), "mm/dd/yyyy")
            tempDate = Format(DateAdd("d", -1, tempDate), "mm/dd/yyyy")
            endday = Day(tempDate)
        Else
            startDay = "01"
            endday = "15"
        End If
        
        m_StartDate = CStr(iMonth) & "/" + startDay + "/" & CStr(lngYear)
        m_EndDate = CStr(iMonth) & "/" & CStr(endday) & "/" & CStr(lngYear)
          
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

Private Sub cboValue_Click()

Dim userType As Integer

On Error GoTo LocalErr:

    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    OpenDynasets gApp.UserObject.UserID, userType
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|cboValue|Click"

End Sub

Public Sub ValueComboToggle()

If mbFoundSome Then
    cboValue.Enabled = True
Else
    cboValue.Enabled = False
End If

End Sub

Private Sub cmdFinish_Click()

    GenWhereClause
    Parent.Hide
    
End Sub

Private Sub cmdNext_Click()

    stepCounter = stepCounter + 1
    ShowPanel
                
End Sub

Private Sub cmdPrevious_Click()

    stepCounter = stepCounter - 1
    ShowPanel

End Sub



Public Function CheckTarget(sSourceId As String) As Boolean

Dim sTargetItem As listitem
Dim temp1 As String
Dim temp2 As String

CheckTarget = False

If LVCardTarget.listItems.Count <> 0 Then

    For Each sTargetItem In LVCardTarget.listItems

        temp1 = sTargetItem.Tag
        temp2 = sSourceId
        
        If sSourceId = sTargetItem.Tag Then
            
            CheckTarget = True
            
        End If
        
    Next sTargetItem
    
End If

End Function

Private Sub cmdAddFile_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

For Each tempitem In LVCardSource.listItems

    If tempitem.Selected Then

        If CheckTarget(tempitem.Tag) = False Then
            Set tempitem2 = LVCardTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
            'm_colTargetId.Add m_colSourceId.item(iIndex)
        Else
            'deselect item
            'tempitem.Selected = False
        End If
        
    End If
    
Next tempitem

'
' remove items from source
'

For i = LVCardSource.listItems.Count To 1 Step -1
    
    If LVCardSource.listItems(i).Selected Then
        LVCardSource.listItems.Remove i
    End If
    
Next i

End Sub

Private Sub cmdAddAllFile_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

 For Each tempitem In LVCardSource.listItems
 
    If CheckTarget(tempitem.Tag) = False Then
    
        Set tempitem2 = LVCardTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    Else
    
        'tempitem.Tag = "#" & tempitem.Tag
        
    End If
     
 Next tempitem
 
'
' remove items from source
'

'i = LVCardSource.listItems.Count
'For Each tempitem In LVCardSource.listItems
For i = LVCardSource.listItems.Count To 1 Step -1
 
    'If Mid(tempitem.Tag, 1, 1) <> "0" Then
    'If Mid(LVCardSource.listItems(i).Tag, 1, 1) <> "#" Then
    'If Mid(LVCardSource.listItems(i).Tag, 1, 1) = "#" Then
        
        'LVCardTarget.listItems(i).Tag = Mid(LVCardTarget.listItems(i).Tag, 2)
        LVCardSource.listItems.Remove i
        
    'End If
    
    'i = i - 1
     
'Next tempitem
Next i

 'For i = LVCardSource.listItems.Count To 1 Step -1
     
    'If Mid(tempitem.SubItems(0), 1, 1) <> "0" Then
        'LVCardSource.listItems.Remove i
    'End If
     
 'Next i

End Sub

Public Function CheckLVSourceList(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim i As Integer
Dim temp1 As String
Dim temp2 As String

CheckLVSourceList = False

If LVCardSource.listItems.Count <> 0 Then

    'For Each sSourceId In m_colSourceId
    'For Each sSourceId In LVCardSource.listItems
    For i = 1 To LVCardSource.listItems.Count
    
        'temp1 = sSourceId
        temp1 = LVCardSource.listItems(i).Tag
        temp2 = sTargetId
        
        'If sTargetId = sSourceId Then
        If sTargetId = LVCardSource.listItems(i).Tag Then
        
            CheckLVSourceList = True
            
        End If
        
    'Next sSourceId
    Next i
    
End If

End Function

Public Function CheckLVSourceColl(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim temp1 As String
Dim temp2 As String

CheckLVSourceColl = False

'If LVCardSource.listItems.Count <> 0 Then

    For Each sSourceId In m_colSourceId
    
        temp1 = sSourceId
        temp2 = sTargetId
        
        If sTargetId = sSourceId Then
            
            CheckLVSourceColl = True
            
        End If
            
    Next sSourceId
        
'End If

End Function

Private Sub cmdRemoveFile_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'For Each tempitem In LVCardTarget.listItems

    'If tempitem.Selected Then
    
        'If CheckLVSourceColl(tempitem.Tag) = True Then
            'If CheckLVSourceList(tempitem.Tag) = False Then
                'Set tempitem2 = LVCardSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
                'tempitem2.SubItems(1) = tempitem.SubItems(1)
                'tempitem2.Tag = tempitem.Tag
            'Else
                'tempitem.Selected = True
            'End If
        'Else
            'tempitem.Selected = False
        'End If
        
    'End If
    
'Next tempitem
'
' remove items from source
'

For i = LVCardTarget.listItems.Count To 1 Step -1

    If LVCardTarget.listItems(i).Selected Then
        LVCardTarget.listItems.Remove i
    End If
    
Next i

End Sub


Private Sub cmdRemoveAllFile_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'For Each tempitem In LVCardTarget.listItems

'If CheckLVSourceColl(tempitem.Tag) = True Then

    'If CheckLVSourceList(tempitem.Tag) = False Then
    
        'Set tempitem2 = LVCardSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        'tempitem2.Tag = tempitem.Tag
        'tempitem2.SubItems(1) = tempitem.SubItems(1)

    'End If
    
    'tempitem.Tag = "#" & tempitem.Tag
    
'End If

'Next tempitem

'
' remove items from source
'

For i = LVCardTarget.listItems.Count To 1 Step -1
 
    'If Mid(LVCardTarget.listItems(i).Tag, 1, 1) = "#" Then
        
        LVCardTarget.listItems.Remove i
                
    'End If
    
Next i

End Sub



Private Sub DTEnd_Change()

    m_EndDate = DTEnd.Value

End Sub

Private Sub DTStart_Change()

    m_StartDate = DTStart.Value
    
End Sub

Private Sub LVCardSource_DblClick()
'
' add item to target
'
cmdAddFile_Click

End Sub

Private Sub LVCardTarget_DblClick()
'
' add item to target
'
cmdRemoveFile_Click
    
End Sub

Private Sub opActive_Click()
    FillEmployeeList
End Sub

Private Sub opAll_Click()
    FillEmployeeList
End Sub

Public Sub SetDateControls()

Dim i As Integer

    DTStart.Value = m_StartDate
    DTEnd.Value = m_EndDate
    
End Sub

Public Sub StartProc()
Dim i As Integer

Dim tempitem As listitem

    Set m_Utility = New cUtility

    frEmployee.Top = 10
    frEmployee.Left = 10
    frAttOfficer.Top = 10
    frAttOfficer.Left = 10
    frDate.Top = 10
    frDate.Left = 10
    frSummary.Top = 10
    frSummary.Left = 10

    DTStart.Value = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    DTEnd.Value = Format(Date$, "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    m_EndDate = Format(Date$, "mm/dd/yyyy")
    stepCounter = 1
    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection
    msValue = "ALL"
    cboAttribute.ListIndex = 0
    cboValue.Enabled = False
    m_bSettingCombo = False
    VScroll1.Value = 0
    txtRelPayPeriod = VScroll1.Value
    
    '
    ' Fill paycode combo
    '
    
    cmbPaycode.AddItem " All "
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        
        For i = 1 To m_PayCodeRecSet.RecordCount
            cmbPaycode.AddItem Trim(m_PayCodeRecSet!Description)
            m_PayCodeRecSet.MoveNext
        Next
        
    End If
    cmbPaycode.ListIndex = 0

    '
    ' Fill pay period combo
    '
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
    
        m_bSettingCombo = True
        
        m_PayPeriodRecSet.MoveFirst
        
        For i = 1 To m_PayPeriodRecSet.RecordCount
            cboPayPeriod.AddItem Trim(m_PayPeriodRecSet!Description)
            cboPayPeriod.ItemData(i - 1) = m_PayPeriodRecSet!id
            m_PayPeriodRecSet.MoveNext
        Next
        
    End If
    cboPayPeriod.ListIndex = 0
    m_bSettingCombo = False
    
End Sub

Public Property Get WhereClause() As String

    WhereClause = m_WhereClause
    
End Property
Public Property Let WhereClause(newValue As String)

    m_WhereClause = newValue
    
End Property

Public Sub ShowPanel()

Select Case stepCounter

    Case 1 'employee frame
        
        frEmployee.Visible = True
        frAttOfficer.Visible = False
        frDate.Visible = False
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = False
        cmdFinish.Enabled = False
        
    Case 2 'date frame
        
        If LVCardTarget.listItems.Count = 0 Then
            MsgBox "You must select an employee.", vbInformation
            stepCounter = stepCounter - 1
            Exit Sub
        End If
        
        frEmployee.Visible = False
        frAttOfficer.Visible = False
        frDate.Visible = True
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = False
        
    Case 3 'summary frame
        
        FillSummaryPanel
        frEmployee.Visible = False
        frSummary.Visible = True
        frAttOfficer.Visible = False
        frDate.Visible = False
        cmdNext.Enabled = False
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = True
        
End Select
    
End Sub


Public Sub FillEmployeeList()
Dim cRow As Integer
Dim recCount As Long
Dim rowcount As Long
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String

On Error GoTo FILLCUSTOMERLIST_ERROR
    
    LVCardSource.listItems.Clear
    
    Set m_colSourceId = Nothing
    Set m_colSourceId = New Collection
    
    If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then Exit Sub
    
    m_lbStatus.Caption = "Filling employee list..."
    m_pbStatus.Max = m_TempEmployeeRecSet.RecordCount
    m_pbStatus.Value = 0
    m_lbStatus.Refresh

    
    Screen.MousePointer = vbHourglass
    
    m_TempEmployeeRecSet.MoveFirst
    
    rowcount = 0
    
    With LVCardSource
        
        Do While Not m_TempEmployeeRecSet.EOF
            
            rowcount = rowcount + 1
            '
            ' fill list box
            '
            
            If opActive.Value Then
            
                If Not m_TempEmployeeRecSet!Inactive Then
                
                    Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + ", " + Trim(m_TempEmployeeRecSet!FirstName))
                    tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                    tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                    sTemp = Trim(m_TempEmployeeRecSet!id)
                    m_colSourceId.Add sTemp
                    
                End If
            
            Else
            
                Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + ", " + Trim(m_TempEmployeeRecSet!FirstName))
                tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                sTemp = Trim(m_TempEmployeeRecSet!id)
                m_colSourceId.Add sTemp
            
            End If
            
            m_TempEmployeeRecSet.MoveNext
    
            m_pbStatus.Value = rowcount

        Loop
    
    End With
    
    Screen.MousePointer = vbDefault
    
    m_lbStatus.Caption = "Idle"
    m_pbStatus.Value = 0
    m_lbStatus.Refresh

Exit Sub

FILLCUSTOMERLIST_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|FillEmployeeList"
    m_lbStatus.Caption = "Idle"
    m_pbStatus.Value = 0
    m_lbStatus.Refresh

    
End Sub
Public Sub FillEmployeeList2() 'uses m_colSourceId collection

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String

On Error GoTo FILLCUSTOMERLIST_ERROR

LVCardSource.listItems.Clear

Set m_colSourceId = Nothing
Set m_colSourceId = New Collection

If Not (m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF) Then

    m_TempEmployeeRecSet.MoveFirst
    
    With LVCardSource
    
        Do While Not m_TempEmployeeRecSet.EOF
            '
            ' fill list box
            '
            If opActive.Value Then
            
                If Not m_TempEmployeeRecSet!Inactive Then
                    Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + "," + Trim(m_TempEmployeeRecSet!FirstName))
                    tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                    'tempitem.Tag = Trim(m_TempEmployeeRecSet!Employee_ID)
                    tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                    'sTemp = Trim(m_TempEmployeeRecSet!Employee_ID)
                    sTemp = Trim(m_TempEmployeeRecSet!id)
                    m_colSourceId.Add sTemp
                End If
                
            Else
                Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + "," + Trim(m_TempEmployeeRecSet!FirstName))
                tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                'sTemp = Trim(m_TempEmployeeRecSet!Employee_ID)
                sTemp = Trim(m_TempEmployeeRecSet!id)
                m_colSourceId.Add sTemp
            End If
     
            m_TempEmployeeRecSet.MoveNext
    
        Loop
    
    End With

End If

Exit Sub
    
FILLCUSTOMERLIST_ERROR:

    If Err = 3021 Then
    
    Else
        MsgBox Error
    End If
    
End Sub

Public Sub FillSummaryPanel()
Dim tempitem As listitem
Dim tempitem2 As listitem

On Error GoTo LocalErr:

    LVDeptSummary.listItems.Clear

    For Each tempitem In LVDeptTarget.listItems
                
        Set tempitem2 = LVDeptSummary.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
    
    LVCardSummary.listItems.Clear
    
    For Each tempitem In LVCardTarget.listItems
    
        Set tempitem2 = LVCardSummary.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.Tag = tempitem.Tag
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        
    Next tempitem
    
    txtSumStartdate.Text = m_StartDate
    txtSumStopdate.Text = m_EndDate
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|FillSummaryPanel"

End Sub

Public Sub ClearLists()

    LVDeptSummary.listItems.Clear
    LVCardSummary.listItems.Clear
    LVDeptTarget.listItems.Clear
    LVCardTarget.listItems.Clear
    
End Sub

Public Sub GenWhereClause()
Dim badgeStr As String
Dim whereStr As String
Dim i As Integer
Dim AbsentWhereClause As String
Dim MissingPunchWhereClause As String
Dim ScheduleExceptionWhereClause As String
Dim UnapprovedWhereClause As String
Dim filterSet As Boolean
Dim filterWhereclause As String
Dim PaycodeWhereClause As String

On Error GoTo LocalErr:
    
    '
    ' build where statment
    '
    whereStr = " where rtrim(T.Pay_Date)>='" + Format(m_StartDate, "yyyy/mm/dd") + "' and ltrim(T.Pay_Date)<='" + Format(m_EndDate, "yyyy/mm/dd") + "'"
    
    badgeStr = "("
    
    For i = 1 To LVCardSummary.listItems.Count
        badgeStr = badgeStr + " rtrim(T.Badge)='" + Trim(LVCardSummary.listItems(i).SubItems(1)) + "'"
        If i = LVCardSummary.listItems.Count Then Exit For
        badgeStr = badgeStr + " OR "
    Next i
    
    badgeStr = badgeStr + ")"
    
    m_BadgeWhereClause = badgeStr
    m_WhereClause = whereStr + " AND " + badgeStr
    
    If chMissingPunch.Value = 1 Then
    
        MissingPunchWhereClause = "((t.Pay_Time_In IS NULL AND" _
        + " t.Pay_Time_Out IS NOT NULL) OR" _
        + " (t.pay_Time_In IS NOT NULL AND" _
        + " t.pay_Time_Out IS NULL))"
        
        filterWhereclause = MissingPunchWhereClause
        filterSet = True
        
    End If
    
    If chAbsent.Value = 1 Then
    
        AbsentWhereClause = "(t.Pay_Time_In IS NULL AND" _
        + " t.Pay_Time_Out IS NULL AND" _
        + " t.Working = -1)"
        
        If filterSet Then
            filterWhereclause = filterWhereclause + " and " + AbsentWhereClause
        Else
            filterWhereclause = AbsentWhereClause
        End If
        
        filterSet = True
        
    End If
    
    If chSchexception.Value = 1 Then
    
        ScheduleExceptionWhereClause = "(Pay_In_Diff not between -" + txtExceptions.Text + " and " + txtExceptions.Text + " or " _
        + "Pay_Out_Diff not between -" + txtExceptions.Text + " and " + txtExceptions.Text + ")"
        
        If filterSet Then
            filterWhereclause = filterWhereclause + " and " + ScheduleExceptionWhereClause
        Else
            filterWhereclause = ScheduleExceptionWhereClause
        End If
        
        filterSet = True
        
    End If
    
    If chPayapproval.Value = 1 Then
    
        If payApp(0) Then
            UnapprovedWhereClause = " t.Pay_approval=1 "
        Else
            UnapprovedWhereClause = " t.Pay_approval=0 "
        End If
        
        If filterSet Then
            filterWhereclause = filterWhereclause + " and " + UnapprovedWhereClause
        Else
            filterWhereclause = UnapprovedWhereClause
        End If
        
        filterSet = True
        
    End If
    
    If chAttapproval.Value = 1 Then
    
        If attApp(0) Then
            UnapprovedWhereClause = " t.AO_approval=1 "
        Else
            UnapprovedWhereClause = " t.AO_approval=0 "
        End If
        
        If filterSet Then
            filterWhereclause = filterWhereclause + " and " + UnapprovedWhereClause
        Else
            filterWhereclause = UnapprovedWhereClause
        End If
        
        filterSet = True
        
    End If
    
    If cmbPaycode.ListIndex <> 0 Then
    
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbPaycode.ListIndex - 1
        
        PaycodeWhereClause = " t.Paycode='" + m_PayCodeRecSet!paycode + "'"
        
        If filterSet Then
            filterWhereclause = filterWhereclause + " and " + PaycodeWhereClause
        Else
            filterWhereclause = PaycodeWhereClause
        End If
        
        filterSet = True
        
    End If

    filterWhereclause = "(" + filterWhereclause + ")"
    
    If filterSet Then
        m_WhereClause = m_WhereClause + "and" + filterWhereclause
    End If
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|GenWhereClause"

End Sub

Public Function PopComboBoxTwoFields(strSQL As String, CmbCtrl As ComboBox) As Boolean

Dim intI As Integer
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String
Dim tempStr As String

On Error GoTo LocalErr:
    
    rsParam.CursorLocation = adUseClient
    rsParam.CursorType = adOpenStatic
    rsParam.LockType = adLockReadOnly
    
    rsParam.Open strSQL, gApp.Database.ADOConnection
    
    CmbCtrl.Clear
    
    If rsParam.BOF = True And rsParam.EOF = True Then
        PopComboBoxTwoFields = False
        mbFoundSome = False
        Exit Function
    End If
    
    mbFoundSome = True
    
    Set m_colValueId = Nothing
    Set m_colValueId = New Collection
    
    rsParam.MoveFirst
    'Fill in the Combo Box AddItem and The ItemData with the Id.
    For intI = 1 To rsParam.RecordCount  'For every record do:
            temp = Trim(rsParam.Fields(0)) & Chr(44) & Chr(32) & Trim(rsParam.Fields(1))
            CmbCtrl.AddItem temp & ""
            tempStr = rsParam.Fields(2)
            m_colValueId.Add tempStr
        rsParam.MoveNext
    Next
    
    PopComboBoxTwoFields = True
    rsParam.Close
    
Exit Function

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|PopComboBoxTwoFields"

End Function
Public Function PopComboBoxOneField(strSQL As String, CmbCtrl As ComboBox) As Boolean

Dim intI As Integer
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String
Dim tempStr As String

On Error GoTo LocalErr:
    
    rsParam.CursorLocation = adUseClient
    rsParam.CursorType = adOpenStatic
    rsParam.LockType = adLockReadOnly
    
    rsParam.Open strSQL, gApp.Database.ADOConnection
    
    CmbCtrl.Clear
    
    If rsParam.BOF = True And rsParam.EOF = True Then
        PopComboBoxOneField = False
        mbFoundSome = False
        Exit Function
    End If
    
    mbFoundSome = True
    
    Set m_colValueId = Nothing
    Set m_colValueId = New Collection
    
    rsParam.MoveFirst
    'Fill in the Combo Box AddItem and The ItemData with the Id.
    For intI = 1 To rsParam.RecordCount  'For every record do:
            CmbCtrl.AddItem Trim(rsParam.Fields(0)) & ""
            tempStr = rsParam.Fields(1)
            m_colValueId.Add tempStr
        rsParam.MoveNext
    Next
    
    Debug.Print m_colValueId.item(1)
    
    PopComboBoxOneField = True
    rsParam.Close
    
Exit Function

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucImportWiz|PopComboBoxOneField"

End Function

Public Property Get StartDate() As Variant

    StartDate = m_StartDate
    
End Property


Public Property Get EndDate() As Variant

    EndDate = m_EndDate
    
End Property

Public Property Get BadgeWhereClause() As String

    BadgeWhereClause = m_BadgeWhereClause
    
End Property

Private Sub cmdRemove_Click(Index As Integer)
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVDeptTarget.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = LVDeptSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
'
' remove items from source
'
   
    For i = LVDeptTarget.listItems.Count To 1 Step -1
    
        If LVDeptTarget.listItems(i).Selected Then
            LVDeptTarget.listItems.Remove i
        End If
        
    Next i


End Sub

Private Sub cmdRemoveAll_Click(Index As Integer)
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVDeptTarget.listItems
    
        Set tempitem2 = LVDeptSource.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
   
    For i = LVDeptTarget.listItems.Count To 1 Step -1
        
        LVDeptTarget.listItems.Remove i
        
    Next i

End Sub
Private Sub LVDeptSource_DblClick()
Dim tempitem As listitem
Dim tempitem2 As listitem

'
' add item to target
'
    
    Set tempitem2 = LVDeptTarget.listItems.Add(, , LVDeptSource.SelectedItem.Text)
    tempitem2.Tag = LVDeptSource.SelectedItem.Tag
    
'
' remove item from source
'
    
    LVDeptSource.listItems.Remove LVDeptSource.SelectedItem.Index

End Sub

Private Sub LVDeptTarget_DblClick()
Dim tempitem As listitem
Dim tempitem2 As listitem

'
' add item to target
'
    
    Set tempitem2 = LVDeptSource.listItems.Add(, , LVDeptTarget.SelectedItem.Text)
    tempitem2.Tag = LVDeptTarget.SelectedItem.Tag
        
'
' remove item from source
'
   
    LVDeptTarget.listItems.Remove LVDeptTarget.SelectedItem.Index
        
End Sub

Private Sub cmdAdd_Click(Index As Integer)
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

    For Each tempitem In LVDeptSource.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = LVDeptTarget.listItems.Add(, , tempitem.Text)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = LVDeptSource.listItems.Count To 1 Step -1
        
        If LVDeptSource.listItems(i).Selected Then
            LVDeptSource.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdAddAll_Click(Index As Integer)
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVDeptSource.listItems
    
        Set tempitem2 = LVDeptTarget.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = LVDeptSource.listItems.Count To 1 Step -1
        
        LVDeptSource.listItems.Remove i
        
    Next i

End Sub

Private Sub UpDown1_Change()

    txtExceptions.Text = UpDown1.Value

End Sub


Private Sub UserControl_Initialize()
    
    UpDown1.Value = 1

End Sub

Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property
Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property


Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue
    
End Property


Public Sub ShowFirst()


    stepCounter = 1
    ShowPanel

    

End Sub

Private Sub VScroll1_Change()

    txtRelPayPeriod = VScroll1.Value * (-1)
    
End Sub
