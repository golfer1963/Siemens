VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl ucImportWiz 
   ClientHeight    =   6450
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9570
   ScaleHeight     =   6450
   ScaleWidth      =   9570
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   375
      Left            =   7320
      TabIndex        =   10
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton cmdFinish 
      Caption         =   "Finish"
      Enabled         =   0   'False
      Height          =   375
      Left            =   8280
      TabIndex        =   8
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "< Previous"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6360
      TabIndex        =   0
      Top             =   5880
      Width           =   975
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
      Height          =   5775
      Left            =   0
      TabIndex        =   11
      Top             =   -120
      Visible         =   0   'False
      Width           =   9255
      Begin VB.CheckBox chWholeCard 
         Caption         =   "Show Whole Card"
         Height          =   255
         Left            =   2760
         TabIndex        =   65
         Top             =   1920
         Width           =   2055
      End
      Begin VB.Frame frmFilter 
         Caption         =   "Filter"
         Height          =   2895
         Left            =   2640
         TabIndex        =   33
         Top             =   2280
         Width           =   6375
         Begin VB.Frame Frame6 
            BorderStyle     =   0  'None
            Height          =   975
            Left            =   3360
            TabIndex        =   68
            Top             =   2880
            Width           =   1455
            Begin VB.OptionButton optActual 
               Caption         =   "Actual"
               Height          =   255
               Left            =   720
               TabIndex        =   70
               Top             =   480
               Width           =   855
            End
            Begin VB.OptionButton optPaid 
               Caption         =   "Paid"
               Height          =   255
               Left            =   0
               TabIndex        =   69
               Top             =   480
               Width           =   615
            End
         End
         Begin VB.ComboBox cmbPaycode 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   46
            Top             =   2520
            Width           =   2895
         End
         Begin VB.OptionButton attApp 
            Caption         =   "Approved"
            Height          =   195
            Index           =   0
            Left            =   2280
            TabIndex        =   45
            Top             =   1920
            Width           =   1335
         End
         Begin VB.OptionButton attApp 
            Caption         =   "Un-Approved"
            Height          =   195
            Index           =   1
            Left            =   3720
            TabIndex        =   44
            Top             =   1920
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.Frame Frame2 
            BorderStyle     =   0  'None
            Caption         =   "Frame2"
            Height          =   495
            Left            =   2160
            TabIndex        =   41
            Top             =   1320
            Width           =   3615
            Begin VB.OptionButton payApp 
               Caption         =   "Un-Approved"
               Height          =   195
               Index           =   1
               Left            =   1560
               TabIndex        =   43
               Top             =   120
               Value           =   -1  'True
               Width           =   1815
            End
            Begin VB.OptionButton payApp 
               Caption         =   "Approved"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   42
               Top             =   120
               Width           =   1455
            End
         End
         Begin VB.CheckBox chAttapproval 
            Caption         =   "Attendance officer approval"
            Height          =   375
            Left            =   120
            TabIndex        =   40
            Top             =   1800
            Width           =   1935
         End
         Begin VB.CheckBox chPayapproval 
            Caption         =   "Payroll officer approval"
            Height          =   375
            Left            =   120
            TabIndex        =   39
            Top             =   1320
            Width           =   1935
         End
         Begin VB.CheckBox chMissingPunch 
            Caption         =   "Missing Punches"
            Height          =   375
            Left            =   120
            TabIndex        =   38
            Top             =   240
            Width           =   2175
         End
         Begin VB.CheckBox chAbsent 
            Caption         =   "Absent Shifts"
            Height          =   375
            Left            =   120
            TabIndex        =   37
            Top             =   600
            Width           =   2175
         End
         Begin VB.CheckBox chSchexception 
            Caption         =   "Schedule Exceptions - Min"
            Height          =   375
            Left            =   120
            TabIndex        =   36
            Top             =   960
            Width           =   2895
         End
         Begin VB.TextBox txtExceptions 
            Height          =   285
            Left            =   3240
            Locked          =   -1  'True
            TabIndex        =   35
            Text            =   "1"
            Top             =   960
            Width           =   375
         End
         Begin ComCtl2.UpDown UpDown1 
            Height          =   285
            Left            =   3600
            TabIndex        =   34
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
            TabIndex        =   47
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
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   1320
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
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   720
         Width           =   1215
      End
      Begin ComctlLib.ListView LVCardSummary 
         Height          =   4335
         Left            =   240
         TabIndex        =   13
         Top             =   840
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   7646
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
         Height          =   3975
         Left            =   240
         TabIndex        =   12
         Top             =   840
         Visible         =   0   'False
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   7011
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
         Left            =   2640
         TabIndex        =   19
         Top             =   1320
         Width           =   1575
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
         Left            =   2760
         TabIndex        =   16
         Top             =   720
         Width           =   1455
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
         TabIndex        =   20
         Top             =   360
         Width           =   6735
      End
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
      Left            =   0
      TabIndex        =   21
      Top             =   120
      Visible         =   0   'False
      Width           =   9255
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
         TabIndex        =   28
         Top             =   360
         Width           =   6015
         Begin VB.OptionButton opActive 
            Caption         =   "Active Only"
            Height          =   255
            Left            =   3480
            TabIndex        =   32
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton opAll 
            Caption         =   "All"
            Height          =   255
            Left            =   3480
            TabIndex        =   31
            Top             =   840
            Width           =   975
         End
         Begin VB.ComboBox cboAttribute 
            Height          =   315
            ItemData        =   "ucImportWiz.ctx":0000
            Left            =   360
            List            =   "ucImportWiz.ctx":0013
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   360
            Width           =   2055
         End
         Begin VB.ComboBox cboValue 
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   29
            Top             =   840
            Width           =   2055
         End
      End
      Begin VB.CommandButton cmdAddFile 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllFile 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   25
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveFile 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   24
         Top             =   3600
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllFile 
         Caption         =   "<< All"
         Height          =   375
         Left            =   2880
         TabIndex        =   23
         Top             =   4080
         Width           =   975
      End
      Begin ComctlLib.ListView LVCardSource 
         Height          =   2775
         Left            =   360
         TabIndex        =   22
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
         TabIndex        =   27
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
      Left            =   0
      TabIndex        =   9
      Top             =   120
      Visible         =   0   'False
      Width           =   9135
      Begin VB.Frame Frame5 
         Height          =   735
         Left            =   120
         TabIndex        =   49
         Top             =   720
         Width           =   6135
         Begin MSComCtl2.DTPicker DTStart 
            Height          =   255
            Left            =   1560
            TabIndex        =   66
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   57475073
            CurrentDate     =   39149
         End
         Begin MSComCtl2.DTPicker DTEnd 
            Height          =   255
            Left            =   4320
            TabIndex        =   67
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   57475073
            CurrentDate     =   39149
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "End Date:"
            Height          =   195
            Index           =   1
            Left            =   2880
            TabIndex        =   51
            Top             =   240
            Width           =   1320
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Start Date"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   50
            Top             =   240
            Width           =   1320
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Pay Period"
         Height          =   1695
         Left            =   120
         TabIndex        =   48
         Top             =   1560
         Width           =   6135
         Begin VB.VScrollBar VScroll1 
            Height          =   315
            Left            =   2640
            Max             =   100
            Min             =   -100
            TabIndex        =   56
            Top             =   480
            Width           =   255
         End
         Begin VB.CommandButton cmdSetDates 
            Caption         =   "&Set Dates"
            Height          =   375
            Left            =   120
            TabIndex        =   55
            Top             =   960
            Width           =   1335
         End
         Begin VB.TextBox txtRelPayPeriod 
            Height          =   315
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   53
            Top             =   480
            Width           =   375
         End
         Begin VB.ComboBox cboPayPeriod 
            Height          =   288
            Left            =   120
            TabIndex        =   52
            Text            =   "Combo1"
            Top             =   480
            Width           =   1815
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Relative Time/Pay Period"
            Height          =   192
            Index           =   2
            Left            =   2280
            TabIndex        =   54
            Top             =   240
            Width           =   2052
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
         TabIndex        =   17
         Top             =   360
         Width           =   3855
      End
   End
   Begin VB.Frame fraCostCenter 
      Caption         =   "Cost Center Selecter"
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
      TabIndex        =   57
      Top             =   480
      Visible         =   0   'False
      Width           =   8895
      Begin ComctlLib.ListView lvCostCenterSource 
         Height          =   2895
         Left            =   360
         TabIndex        =   62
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
      Begin VB.CommandButton cmdRemoveAllCostCenter 
         Caption         =   "<< All"
         Height          =   375
         Left            =   2880
         TabIndex        =   61
         Top             =   3240
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveCostCenter 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   60
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllCostCenter 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   59
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdAddCostCenter 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   58
         Top             =   1320
         Width           =   975
      End
      Begin ComctlLib.ListView lvCostCenterTarget 
         Height          =   2895
         Left            =   4200
         TabIndex        =   63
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
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select Cost Centers"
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
         TabIndex        =   64
         Top             =   240
         Width           =   2085
      End
   End
   Begin VB.Frame frDept 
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
      Height          =   4695
      Left            =   0
      TabIndex        =   1
      Top             =   600
      Visible         =   0   'False
      Width           =   9255
      Begin VB.CommandButton cmdAddDept 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1320
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllDept 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   4
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveDept 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   3
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllDept 
         Caption         =   "<< All"
         Height          =   375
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
         TabIndex        =   18
         Top             =   240
         Width           =   2085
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
            Picture         =   "ucImportWiz.ctx":0059
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ucImportWiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private stepCounter As Integer
Private m_WhereClause As String
Private m_BadgeWhereClause As String
Private m_DeptWhereClause As String
Private m_DateWhereClause As String
Private m_FilterWhereclause As String
Private m_StartDate As String
Private m_EndDate As String
Private msValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private miIndex As Integer
Private m_bSettingCombo As Boolean
Private m_bPreviousClick As Boolean
Private m_HideExceptionPanel As Boolean
Private m_Enable_DeptSel As Boolean
Private m_Enable_EmpSel As Boolean
Private m_AutoSel_AllDepts As Boolean
Private m_AutoSel_AllEmps As Boolean
Private m_AutoSel_DateRange As Boolean
Private m_AutoSel_PayPeriod As Integer
Private m_AutoSel_RelPayPeriod As Single
Private m_UserSet As Boolean

Private m_Utility As cUtility
Private m_colValueId As Collection
Private m_colSourceId As Collection
Private m_BadgeColl As Collection

Private Const kforward As Integer = 1
Private Const kback As Integer = 2
Private dir As Integer

Private m_PayCodeRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset
Private m_DeptUserMapRecSet As ADODB.Recordset
Private m_recSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset

Private m_lbStatus As Control
Private m_pbStatus As Control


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
    
    Set m_recSet = Nothing
    Set m_recSet = New ADODB.Recordset
    
    m_recSet.CursorLocation = adUseClient
    m_recSet.LockType = adLockOptimistic
    m_recSet.CursorType = adOpenKeyset

    SQLStr = "Select * from " & gApp.Database.Identifier & ""
    SQLStr = SQLStr & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
    SQLStr = SQLStr & "where USER_EMPLOYEE_MAP.Users_ID='" & gApp.UserID & "' "
    SQLStr = SQLStr & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "
    
        
    AddValueFilter
    
    SQLStr = SQLStr & msValueFilter
    
    m_recSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_recSet.RecordCount
        
    m_pbStatus.Value = 2

    FillEmployeeList
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OpenEmployeeRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucImportWiz|OpenEmployeeRecSet"
    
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
        
        Case "COS"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " and costcenter_id = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"
    
        Case "ATT" '@@ Attendance Officer Filter.
        
            temp = m_colValueId.Count
            temp = Trim(m_colValueId.item(cboValue.ListIndex + 1))
            
            Set User_Emp_MapRecSet = Nothing
            Set User_Emp_MapRecSet = New ADODB.Recordset
            
            With User_Emp_MapRecSet
            
                .CursorLocation = adUseClient
                .CursorType = adOpenStatic
                .LockType = adLockReadOnly
                
                .Open "select * from " & gApp.Database.Identifier & "user_Employee_Map where users_id = '" & temp & "'", gApp.Database.ADOConnection
                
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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|AddValueFilter"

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
            
        Case "COST CENTER"
    
            sSql = "select description, id from " & gApp.Database.Identifier & "COST_CENTER order by description"
    
            cboValue.Clear
            LVCardSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "COS"
        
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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|cboAttribute|Click"
    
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

    'tempDate = "" & lngYear & "/" & iMonth & "/01"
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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|cboValue|Click"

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
    FillBadgeCollection_WhereClause
    m_UserSet = True
    Parent.Hide
    
End Sub

Private Sub cmdNext_Click()

    stepCounter = stepCounter + 1
    dir = kforward
    
    ShowPanel
        
End Sub

Private Sub cmdPrevious_Click()

    stepCounter = stepCounter - 1
    dir = kback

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
            tempitem.Selected = False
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

'If LVCardSource.listItems.Count <> 0 Then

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
    
'End If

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
            Exit Function
            
        End If
            
    Next sSourceId
        
'End If

End Function

Private Sub cmdRemoveFile_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

For Each tempitem In LVCardTarget.listItems

    If tempitem.Selected Then
    
        If CheckLVSourceColl(tempitem.Tag) = True Then
            If CheckLVSourceList(tempitem.Tag) = False Then
                Set tempitem2 = LVCardSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
                tempitem2.SubItems(1) = tempitem.SubItems(1)
                tempitem2.Tag = tempitem.Tag
            Else
                tempitem.Selected = True
            End If
        Else
            tempitem.Selected = False
        End If
        
    End If
    
Next tempitem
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

For Each tempitem In LVCardTarget.listItems

If CheckLVSourceColl(tempitem.Tag) = True Then

    If CheckLVSourceList(tempitem.Tag) = False Then
    
        Set tempitem2 = LVCardSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.Tag = tempitem.Tag
        tempitem2.SubItems(1) = tempitem.SubItems(1)

    End If
    
    'tempitem.Tag = "#" & tempitem.Tag
    
End If

Next tempitem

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
    frDept.Top = 10
    frDept.Left = 10
    frDate.Top = 10
    frDate.Left = 10
    frSummary.Top = 10
    frSummary.Left = 10

    DTStart.Value = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    DTEnd.Value = Format(Date$, "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    m_EndDate = Format(Date$, "mm/dd/yyyy")
    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection
    msValue = "ALL"
    cboAttribute.ListIndex = 0
    cboValue.Enabled = False
    m_bSettingCombo = False
    VScroll1.Value = 0
    UpDown1.Value = 1
    txtRelPayPeriod = VScroll1.Value
    optPaid = True
    
    m_Enable_DeptSel = gApp.UserObject.Enable_DeptSel
    m_Enable_EmpSel = gApp.UserObject.Enable_EmpSel
    
    m_AutoSel_AllDepts = gApp.UserObject.AutoSel_AllDepts
    m_AutoSel_AllEmps = gApp.UserObject.AutoSel_AllEmps
    m_AutoSel_DateRange = gApp.UserObject.AutoSel_DateRange
    m_AutoSel_PayPeriod = gApp.UserObject.AutoSel_PayPeriod
    m_AutoSel_RelPayPeriod = gApp.UserObject.AutoSel_RelPayPeriod
    
    OpenDeptMapRecSet
    FillDepartmentList
    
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

    ' Fill pay period combo
    '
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
    
    If m_HideExceptionPanel Then
        frmFilter.Visible = False
    End If
    
    stepCounter = 1
    dir = kforward

    SetAutoSelects
    SetStepCounter
    ShowPanel
    
End Sub



Public Sub SetAutoSelects()
    
Dim i As Integer

    If m_AutoSel_AllEmps And m_Enable_EmpSel Then
    
        cmdAddAllFile_Click
        
    End If
    
     If m_AutoSel_AllDepts And m_Enable_DeptSel Then
    
        cmdAddAllDept_Click
        
    End If
   
    If m_AutoSel_DateRange Then
    
        cboPayPeriod.ListIndex = 0
        If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
            m_PayPeriodRecSet.MoveFirst
            i = 0
            Do While Not m_PayPeriodRecSet.EOF
                If Trim(m_PayPeriodRecSet!ID) = Trim(m_AutoSel_PayPeriod) Then
                    cboPayPeriod.ListIndex = i
                    Exit Do
                End If
                m_PayPeriodRecSet.MoveNext
                i = i + 1
            Loop
        End If

        txtRelPayPeriod = m_AutoSel_RelPayPeriod

        CalculateDates
        
    End If
   
End Sub

Public Sub SetStepCounter()

    If Not m_AutoSel_AllEmps And m_Enable_EmpSel Then
    
        stepCounter = 1
        Exit Sub
        
    End If
    
    If Not m_AutoSel_AllDepts And m_Enable_DeptSel Then
    
        stepCounter = 2
        Exit Sub
        
    End If
    
    If Not m_AutoSel_DateRange Then
    
        stepCounter = 3
        Exit Sub
        
    End If
    
    stepCounter = 4
    
End Sub

Public Sub ShowPanel()

    If stepCounter = 2 And Not m_Enable_DeptSel Then
    
        If dir = kforward Then
        
            stepCounter = 3
            dir = kforward
            ShowPanel
            
        Else
        
            stepCounter = 1
            dir = kback
            ShowPanel
            
        End If
        
    End If
 
    Select Case stepCounter
    
         Case 1 'employee frame
                    
            frEmployee.Visible = True
            frDept.Visible = False
            frDate.Visible = False
            frSummary.Visible = False
            cmdNext.Enabled = True
            cmdPrevious.Enabled = False
            cmdFinish.Enabled = False
                                        
        Case 2 'Dept frame
            
            If m_Enable_EmpSel Then
                If LVCardTarget.listItems.Count = 0 Then
                    MsgBox "You must select an employee.", vbInformation
                    stepCounter = stepCounter - 1
                    Exit Sub
                End If
            End If
            
            frEmployee.Visible = False
            frDept.Visible = True
            frDate.Visible = False
            frSummary.Visible = False
            cmdNext.Enabled = True
            If Not m_Enable_EmpSel Then
                cmdPrevious.Enabled = False
            Else
                cmdPrevious.Enabled = True
            End If
            cmdFinish.Enabled = False
            
        Case 3 'Date frame
                        
            If m_Enable_DeptSel Then
                If LVDeptTarget.listItems.Count = 0 Then
                    MsgBox "You must select a department.", vbInformation
                    stepCounter = stepCounter - 1
                    Exit Sub
                End If
            End If

            If m_Enable_EmpSel Then
                If LVCardTarget.listItems.Count = 0 Then
                    MsgBox "You must select an employee.", vbInformation
                    stepCounter = stepCounter - 2
                    Exit Sub
                End If
            End If

            frEmployee.Visible = False
            frDept.Visible = False
            frDate.Visible = True
            frSummary.Visible = False
            cmdNext.Enabled = True
            cmdPrevious.Enabled = True
            cmdFinish.Enabled = False
    
        Case 4 'summary frame
            
            FillSummaryPanel
            frEmployee.Visible = False
            frSummary.Visible = True
            frDept.Visible = False
            frDate.Visible = False
            cmdNext.Enabled = False
            cmdPrevious.Enabled = True
            cmdFinish.Enabled = True
            
    End Select
    
End Sub

Public Sub FillEmployeeList() 'uses m_colSourceId collection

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
    
    If m_recSet.EOF And m_recSet.BOF Then Exit Sub
    
    m_lbStatus.Caption = "Filling employee list..."
    m_pbStatus.Max = m_recSet.RecordCount
    m_pbStatus.Value = 0
    m_lbStatus.Refresh

    
    Screen.MousePointer = vbHourglass
    
    m_recSet.MoveFirst
    
    rowcount = 0
    
    With LVCardSource
        
        Do While Not m_recSet.EOF
        
        Debug.Print m_recSet!Badge & "  :" & rowcount
        
            
            rowcount = rowcount + 1
            '
            ' fill list box
            '
            
            If opActive.Value Then
            
                If Not m_recSet!Inactive Then
                
                    
                    Set tempitem = .listItems.Add(, , Trim(m_recSet!Lastname) + ", " + Trim(m_recSet!FirstName))
                    tempitem.SubItems(1) = m_recSet!Badge
                    tempitem.Tag = Trim(m_recSet!ID)
                    sTemp = Trim(m_recSet!ID)
                    m_colSourceId.Add sTemp
                    
                End If
            
            Else
            
                Set tempitem = .listItems.Add(, , Trim(m_recSet!Lastname) + ", " + Trim(m_recSet!FirstName))
                tempitem.SubItems(1) = m_recSet!Badge
                tempitem.Tag = Trim(m_recSet!ID)
                sTemp = Trim(m_recSet!ID)
                m_colSourceId.Add sTemp
            
            End If
            
            m_recSet.MoveNext
    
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
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|FillEmployeeList"
    m_lbStatus.Caption = "Idle"
    m_pbStatus.Value = 0
    m_lbStatus.Refresh

    
End Sub
Public Sub FillDepartmentList()

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String

On Error GoTo FILLDepartmentLIST_ERROR

    LVDeptSource.listItems.Clear
    LVDeptTarget.listItems.Clear
    
    If m_DeptUserMapRecSet.EOF And m_DeptUserMapRecSet.BOF Then
        Exit Sub
    End If
   
    m_DeptUserMapRecSet.MoveFirst
    
    With LVDeptSource
    
        Do While Not m_DeptUserMapRecSet.EOF
            '
            ' fill list box
            '
            Set tempitem = .listItems.Add(, , Trim(m_DeptUserMapRecSet!Description))
            'tempitem.SubItems(1) = Trim(m_DeptUserMapRecSet!Dept_ID)
            tempitem.Tag = Trim(m_DeptUserMapRecSet!Dept_ID)
            m_DeptUserMapRecSet.MoveNext
    
        Loop
    
    End With
    
Exit Sub
    
FILLDepartmentLIST_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmReportWizard|FillDepartmentList"
    
End Sub

Public Sub FillSummaryPanel()
Dim tempitem As listitem
Dim tempitem2 As listitem

On Error GoTo LocalErr:

    If m_Enable_DeptSel Then

        LVDeptSummary.listItems.Clear
    
        For Each tempitem In LVDeptTarget.listItems
                    
            Set tempitem2 = LVDeptSummary.listItems.Add(, , tempitem.Text)
            tempitem2.Tag = tempitem.Tag
            
        Next tempitem
        
        LVDeptSummary.Visible = True
        LVCardSummary.Visible = False
        
    Else
    
        LVCardSummary.listItems.Clear
    
        For Each tempitem In LVCardTarget.listItems
        
            Set tempitem2 = LVCardSummary.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.Tag = tempitem.Tag
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            
        Next tempitem
    
        LVDeptSummary.Visible = False
        LVCardSummary.Visible = True
        
    End If
    
    txtSumStartdate.Text = DTStart.Value
    txtSumStopdate.Text = DTEnd.Value
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|FillSummaryPanel"

End Sub

Public Sub ClearLists()

    LVDeptSummary.listItems.Clear
    LVCardSummary.listItems.Clear
    LVDeptTarget.listItems.Clear
    LVCardTarget.listItems.Clear
    
End Sub

Public Sub GenWhereClause()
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
    
    m_WhereClause = whereStr
    m_DateWhereClause = whereStr

    If LVCardTarget.listItems.Count <> 0 Then

        m_BadgeWhereClause = "("
    
        For i = 1 To LVCardTarget.listItems.Count
            m_BadgeWhereClause = m_BadgeWhereClause + " rtrim(T.Badge)='" + Trim(LVCardTarget.listItems(i).SubItems(1)) + "'"
            If i = LVCardTarget.listItems.Count Then Exit For
            m_BadgeWhereClause = m_BadgeWhereClause + " OR "
        Next i
    
        m_BadgeWhereClause = m_BadgeWhereClause + ")"
    
    Else
    
        m_BadgeWhereClause = ""
    
    End If
    
    
    If LVDeptTarget.listItems.Count <> 0 Then
    
        m_DeptWhereClause = "("
        
        For i = 1 To LVDeptTarget.listItems.Count
            m_DeptWhereClause = m_DeptWhereClause + " t.dept_id = '" + Trim(LVDeptTarget.listItems(i).Tag) + "'"
            If i = LVDeptTarget.listItems.Count Then Exit For
            m_DeptWhereClause = m_DeptWhereClause + " OR "
        Next i
        
        m_DeptWhereClause = m_DeptWhereClause + ")"
        
    Else
    
        m_DeptWhereClause = ""
        
    End If
    
    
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
    
        If optPaid Then
            ScheduleExceptionWhereClause = "(Pay_In_Diff not between -" + txtExceptions.Text + " and " + txtExceptions.Text + " or " _
            + "Pay_Out_Diff not between -" + txtExceptions.Text + " and " + txtExceptions.Text + ")"
        Else
            ScheduleExceptionWhereClause = "(act_In_Diff not between -" + txtExceptions.Text + " and " + txtExceptions.Text + " or " _
            + "act_Out_Diff not between -" + txtExceptions.Text + " and " + txtExceptions.Text + ")"
        End If
        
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
        
        PaycodeWhereClause = " t.Paycode='" + m_PayCodeRecSet!PayCode + "'"
        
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
        m_FilterWhereclause = filterWhereclause
    End If
    
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|GenWhereClause"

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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|PopComboBoxTwoFields"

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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucImportWiz|PopComboBoxOneField"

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

Public Property Get DeptWhereClause() As String

    DeptWhereClause = m_DeptWhereClause
    
End Property

Private Sub cmdRemoveDept_Click()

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

Private Sub cmdRemoveAllDept_Click()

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

Private Sub cmdAddDept_Click()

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

Private Sub cmdAddAllDept_Click()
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
Private Sub cmdAddCostCenter_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

    For Each tempitem In lvCostCenterSource.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvCostCenterTarget.listItems.Add(, , tempitem.Text)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = lvCostCenterSource.listItems.Count To 1 Step -1
        
        If lvCostCenterSource.listItems(i).Selected Then
            lvCostCenterSource.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdAddAllCostCenter_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvCostCenterSource.listItems
    
        Set tempitem2 = lvCostCenterTarget.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = lvCostCenterSource.listItems.Count To 1 Step -1
        
        lvCostCenterSource.listItems.Remove i
        
    Next i

End Sub
Private Sub cmdRemoveCostCenter_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvCostCenterTarget.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvCostCenterSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
'
' remove items from source
'
   
    For i = lvCostCenterTarget.listItems.Count To 1 Step -1
    
        If lvCostCenterTarget.listItems(i).Selected Then
            lvCostCenterTarget.listItems.Remove i
        End If
        
    Next i


End Sub

Private Sub cmdRemoveAllCostCenter_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvCostCenterTarget.listItems
    
        Set tempitem2 = lvCostCenterSource.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
   
    For i = lvCostCenterTarget.listItems.Count To 1 Step -1
        
        lvCostCenterTarget.listItems.Remove i
        
    Next i

End Sub

Private Sub UpDown1_Change()

    txtExceptions.Text = UpDown1.Value

End Sub

Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

'Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    'Set m_DepartmentRecSet = vNewValue
    
'End Property

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue
    
End Property

Public Sub ShowFirst()

    stepCounter = 1
    dir = kforward

    SetStepCounter
    ShowPanel

End Sub

Private Sub VScroll1_Change()

    txtRelPayPeriod = VScroll1.Value * (-1)
    
End Sub


Public Property Let HideExceptionPanel(ByVal vNewValue As Variant)

    m_HideExceptionPanel = vNewValue
    
End Property

Public Property Get BadgeColl() As Variant

    Set BadgeColl = m_BadgeColl
    
End Property


Public Sub FillBadgeCollection_WhereClause()
Dim i As Integer
Dim TempRS As ADODB.Recordset
Dim SQLStr As String

    Set m_BadgeColl = New Collection
    
    If m_BadgeWhereClause = "" And m_DeptWhereClause = "" Then
        Exit Sub
    End If
    
    If m_BadgeWhereClause <> "" Then
        SQLStr = "Select t.badge,e.lastname,e.firstname from " & gApp.Database.Identifier & "Day_Hour_Employee T,Employee E " + m_WhereClause + " And " + m_BadgeWhereClause + " and e.badge=t.badge group by t.badge,e.lastname,e.firstname order by e.lastname,e.firstname"
    Else
        SQLStr = "Select t.badge,e.lastname,e.firstname from " & gApp.Database.Identifier & "Day_Hour_Employee T,Employee E " + m_WhereClause + " And " + m_DeptWhereClause + " and e.badge=t.badge group by t.badge,e.lastname,e.firstname order by e.lastname,e.firstname"
    End If
    
    Set TempRS = New ADODB.Recordset
    TempRS.CursorLocation = adUseClient
    TempRS.Open SQLStr, gApp.Database.ADOConnection, adOpenKeyset, adLockBatchOptimistic
    
    If Not (TempRS.EOF And TempRS.BOF) Then
        TempRS.MoveFirst
        
        Do While Not TempRS.EOF
            m_BadgeColl.Add (TempRS!Badge)
            Debug.Print TempRS!Badge
            TempRS.MoveNext
        Loop
        
    End If
    
    m_BadgeWhereClause = "("
    
    For i = 1 To m_BadgeColl.Count
        m_BadgeWhereClause = m_BadgeWhereClause + " rtrim(T.Badge)='" + Trim(m_BadgeColl.item(i)) + "'"
        If i = m_BadgeColl.Count Then Exit For
        m_BadgeWhereClause = m_BadgeWhereClause + " OR "
    Next i
    
    m_BadgeWhereClause = m_BadgeWhereClause + ")"
    
End Sub
Public Property Get UserSet() As Variant

     UserSet = m_UserSet
     
End Property

Public Property Let UserSet(ByVal vNewValue As Variant)

    m_UserSet = vNewValue
    
End Property

Public Sub OpenDeptMapRecSet()

Dim User_Dept_MapRecSet As ADODB.Recordset
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenDeptMapRecSet_ERROR

Set User_Dept_MapRecSet = Nothing
Set User_Dept_MapRecSet = New ADODB.Recordset

User_Dept_MapRecSet.CursorLocation = adUseClient
User_Dept_MapRecSet.LockType = adLockReadOnly
User_Dept_MapRecSet.CursorType = adOpenStatic

SQLStr = "Select * from " & gApp.Database.Identifier & "USER_DEPT_MAP "
SQLStr = SQLStr & "where Users_ID='" & gApp.UserID & "'"

User_Dept_MapRecSet.Open SQLStr, gApp.Database.ADOConnection
Debug.Print User_Dept_MapRecSet.RecordCount

whereStr = "where ("

If Not (User_Dept_MapRecSet.EOF And User_Dept_MapRecSet.BOF) Then
    User_Dept_MapRecSet.MoveFirst
    Do While True
        whereStr = whereStr + " T.dept_id= '" & User_Dept_MapRecSet!Dept_ID & "'"
        User_Dept_MapRecSet.MoveNext
        If User_Dept_MapRecSet.EOF Then Exit Do
        whereStr = whereStr + " OR "
    Loop
Else
    whereStr = whereStr + "1=2"
End If

whereStr = whereStr + ")"

SQLStr = "Select * from " & gApp.Database.Identifier & "DEPARTMENT T " & whereStr
Set m_DeptUserMapRecSet = New ADODB.Recordset

m_DeptUserMapRecSet.CursorLocation = adUseClient
m_DeptUserMapRecSet.CursorType = adOpenKeyset
m_DeptUserMapRecSet.LockType = adLockOptimistic

m_DeptUserMapRecSet.Open SQLStr, gApp.Database.ADOConnection

User_Dept_MapRecSet.Close
Set User_Dept_MapRecSet = Nothing

Exit Sub
OpenDeptMapRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "frmMain|OpenDeptMapRecSet"
    
End Sub

Public Property Get DateWhereClause() As Variant

    DateWhereClause = m_DateWhereClause

End Property

Public Property Let DateWhereClause(ByVal vNewValue As Variant)

    m_DateWhereClause = vNewValue
    
End Property

Public Property Get filterWhereclause() As Variant

    filterWhereclause = m_FilterWhereclause
    
End Property


Public Property Get ShowWholeCard() As Variant

    ShowWholeCard = chWholeCard.Value
    
End Property

Public Property Let ShowWholeCard(ByVal vNewValue As Variant)

End Property
