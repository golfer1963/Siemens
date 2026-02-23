VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmReportWizard 
   Caption         =   "Report Wizard"
   ClientHeight    =   6165
   ClientLeft      =   5790
   ClientTop       =   3540
   ClientWidth     =   9930
   Icon            =   "frmReportWizard.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6165
   ScaleWidth      =   9930
   Begin TLEnterprise.ucDatePicker ucDatePicker1 
      Height          =   5295
      Left            =   2880
      TabIndex        =   74
      Top             =   240
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   9340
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
      Height          =   4935
      Left            =   960
      TabIndex        =   46
      Top             =   480
      Visible         =   0   'False
      Width           =   7095
      Begin VB.Frame Frame7 
         Height          =   2295
         Left            =   3120
         TabIndex        =   70
         Top             =   2400
         Width           =   3735
         Begin VB.Frame fraDateMode 
            Caption         =   "Date Mode"
            Height          =   855
            Left            =   240
            TabIndex        =   75
            Top             =   600
            Width           =   3255
            Begin VB.OptionButton optRelPayPeriod 
               Caption         =   "Relative Pay Period"
               Height          =   495
               Left            =   1920
               TabIndex        =   77
               Top             =   240
               Width           =   1095
            End
            Begin VB.OptionButton optRelDateRange 
               Caption         =   "Relative Date Range"
               Height          =   495
               Left            =   360
               TabIndex        =   76
               Top             =   240
               Width           =   1215
            End
         End
         Begin VB.TextBox txtReportName 
            Height          =   315
            Left            =   240
            TabIndex        =   72
            Top             =   1800
            Width           =   3255
         End
         Begin VB.CheckBox chkSaveNamedReport 
            Caption         =   "Save as Named Report"
            Height          =   255
            Left            =   240
            TabIndex        =   71
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Report Name"
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   73
            Top             =   1560
            Width           =   975
         End
      End
      Begin VB.Frame Frame6 
         Height          =   1455
         Left            =   3120
         TabIndex        =   65
         Top             =   840
         Width           =   3735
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
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   67
            Top             =   840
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
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   66
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label4 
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
            Left            =   720
            TabIndex        =   69
            Top             =   840
            Width           =   975
         End
         Begin VB.Label Label6 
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
            Left            =   720
            TabIndex        =   68
            Top             =   360
            Width           =   975
         End
      End
      Begin ComctlLib.ListView LVCardSummary 
         Height          =   3735
         Left            =   480
         TabIndex        =   47
         Top             =   840
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   6588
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
         Left            =   480
         TabIndex        =   48
         Top             =   1320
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
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "Summary of the employees and dates you selected."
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
         Index           =   0
         Left            =   240
         TabIndex        =   49
         Top             =   360
         Width           =   6735
      End
   End
   Begin VB.Frame fraPointRange 
      Caption         =   "Point Range Selector"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   1680
      TabIndex        =   79
      Top             =   960
      Width           =   7215
      Begin VB.Frame Frame4 
         Height          =   1575
         Left            =   1440
         TabIndex        =   80
         Top             =   840
         Width           =   4455
         Begin MSMask.MaskEdBox mskLowerPointBound 
            Height          =   325
            Left            =   960
            TabIndex        =   83
            Top             =   720
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "##.#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskUpperPointBound 
            Height          =   325
            Left            =   2880
            TabIndex        =   84
            Top             =   720
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "##.#"
            PromptChar      =   "_"
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Upper Point Bound"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   2280
            TabIndex        =   82
            Top             =   480
            Width           =   1620
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Lower Point Bound"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   2
            Left            =   360
            TabIndex        =   81
            Top             =   480
            Width           =   1620
         End
      End
   End
   Begin VB.Frame fraEmployee 
      Caption         =   "Employee Selector"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Left            =   3000
      TabIndex        =   14
      Top             =   1200
      Visible         =   0   'False
      Width           =   7095
      Begin VB.OptionButton opActive1 
         Caption         =   "Active Only"
         Height          =   255
         Left            =   360
         TabIndex        =   20
         Top             =   720
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton opAll1 
         Caption         =   "All"
         Height          =   255
         Left            =   1680
         TabIndex        =   19
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllEmps 
         Caption         =   "<< All"
         Height          =   375
         Left            =   2880
         TabIndex        =   18
         Top             =   3240
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveEmp 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   17
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllEmps 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   16
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdAddEmp 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   1320
         Width           =   975
      End
      Begin ComctlLib.ListView LVEmpSource 
         Height          =   2895
         Left            =   360
         TabIndex        =   21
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
      Begin ComctlLib.ListView LVEmpTarget 
         Height          =   2895
         Left            =   4200
         TabIndex        =   22
         Top             =   1080
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   5106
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
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select Employee"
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
         Index           =   0
         Left            =   2520
         TabIndex        =   23
         Top             =   360
         Width           =   1815
      End
   End
   Begin VB.Frame fraLateMin 
      Caption         =   "Minutes Late Selector"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   3000
      TabIndex        =   50
      Top             =   720
      Width           =   7095
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   1680
         TabIndex        =   51
         Top             =   960
         Width           =   3615
         Begin MSMask.MaskEdBox mskLateMin 
            Height          =   315
            Left            =   2160
            TabIndex        =   52
            Top             =   600
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   3
            Mask            =   "###"
            PromptChar      =   "_"
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Enter Minutes Late"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   360
            TabIndex        =   53
            Top             =   600
            Width           =   1620
         End
      End
   End
   Begin VB.Frame frEmployee 
      Caption         =   "Employee Selector"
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
      Left            =   3000
      TabIndex        =   34
      Top             =   480
      Visible         =   0   'False
      Width           =   7095
      Begin VB.CommandButton cmdRemoveAllFile 
         Caption         =   "<< All"
         Height          =   375
         Left            =   3000
         TabIndex        =   43
         Top             =   4080
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveFile 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   3000
         TabIndex        =   42
         Top             =   3600
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllFile 
         Caption         =   "All >>"
         Height          =   375
         Left            =   3000
         TabIndex        =   41
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdAddFile 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   3000
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   2280
         Width           =   975
      End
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
         Left            =   480
         TabIndex        =   35
         Top             =   360
         Width           =   6015
         Begin VB.ComboBox cboValue 
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   840
            Width           =   2055
         End
         Begin VB.ComboBox cboAttribute 
            Height          =   315
            ItemData        =   "frmReportWizard.frx":0442
            Left            =   360
            List            =   "frmReportWizard.frx":0455
            Style           =   2  'Dropdown List
            TabIndex        =   38
            Top             =   360
            Width           =   2055
         End
         Begin VB.OptionButton opAll 
            Caption         =   "All"
            Height          =   255
            Left            =   3480
            TabIndex        =   37
            Top             =   840
            Width           =   975
         End
         Begin VB.OptionButton opActive 
            Caption         =   "Active Only"
            Height          =   255
            Left            =   3480
            TabIndex        =   36
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
      End
      Begin ComctlLib.ListView LVCardSource 
         Height          =   2775
         Left            =   480
         TabIndex        =   44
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
         Left            =   4320
         TabIndex        =   45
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
   Begin VB.Frame fraReport 
      Caption         =   "Select a Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   120
      TabIndex        =   24
      Top             =   1320
      Width           =   7095
      Begin VB.ListBox lstReports 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3180
         Left            =   240
         TabIndex        =   25
         Top             =   360
         Width           =   6615
      End
   End
   Begin VB.Frame fraNamedReports 
      Caption         =   "Select a Named Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   120
      TabIndex        =   63
      Top             =   1080
      Width           =   7095
      Begin VB.ListBox lstNamedReports 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3180
         Left            =   240
         TabIndex        =   64
         Top             =   360
         Width           =   6615
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   2160
      TabIndex        =   78
      Top             =   5640
      Width           =   1335
   End
   Begin VB.CommandButton cmdNamedRports 
      Caption         =   "&Named Reports"
      Height          =   375
      Left            =   480
      TabIndex        =   62
      Top             =   5640
      Width           =   1575
   End
   Begin VB.Frame FraPayCode 
      Caption         =   "Pay Code Selector"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   120
      TabIndex        =   54
      Top             =   840
      Visible         =   0   'False
      Width           =   7095
      Begin VB.CommandButton cmdRemoveAllPayCode 
         Caption         =   "<< All"
         Height          =   375
         Index           =   0
         Left            =   2880
         TabIndex        =   58
         Top             =   3240
         Width           =   975
      End
      Begin VB.CommandButton cmdRemovePayCode 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   57
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllPayCode 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   56
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdAddPayCode 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   1320
         Width           =   975
      End
      Begin ComctlLib.ListView lvPayCodeTarget 
         Height          =   2895
         Left            =   4200
         TabIndex        =   59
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Departments"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView lvPayCodeSource 
         Height          =   2895
         Left            =   360
         TabIndex        =   60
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Description"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Dept_ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select Pay Code"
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
         Left            =   2610
         TabIndex        =   61
         Top             =   480
         Width           =   1785
      End
   End
   Begin VB.Frame fraUser 
      Caption         =   "User Selector"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   120
      TabIndex        =   26
      Top             =   600
      Visible         =   0   'False
      Width           =   7095
      Begin VB.CommandButton cmdRemoveAllUsers 
         Caption         =   "<< All"
         Height          =   375
         Left            =   2880
         TabIndex        =   33
         Top             =   3240
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveUser 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   32
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllUsers 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   31
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdAddUser 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   30
         Top             =   1320
         Width           =   975
      End
      Begin ComctlLib.ListView lvUserTarget 
         Height          =   2895
         Left            =   4200
         TabIndex        =   27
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Departments"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView lvUserSource 
         Height          =   2895
         Left            =   360
         TabIndex        =   28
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Description"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Dept_ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select User"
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
         Left            =   2865
         TabIndex        =   29
         Top             =   480
         Width           =   1245
      End
   End
   Begin VB.Frame fraDepartment 
      Caption         =   "Department Selector"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Left            =   120
      TabIndex        =   6
      Top             =   360
      Visible         =   0   'False
      Width           =   7095
      Begin VB.CommandButton cmdAddDept 
         Caption         =   "Add >>"
         Height          =   375
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1320
         Width           =   975
      End
      Begin VB.CommandButton cmdAddAllDepts 
         Caption         =   "All >>"
         Height          =   375
         Left            =   2880
         TabIndex        =   9
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveDept 
         Caption         =   "<< Remove"
         Height          =   375
         Left            =   2880
         TabIndex        =   8
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton cmdRemoveAllDepts 
         Caption         =   "<< All"
         Height          =   375
         Index           =   3
         Left            =   2880
         TabIndex        =   7
         Top             =   3240
         Width           =   975
      End
      Begin ComctlLib.ListView LVDeptTarget 
         Height          =   2895
         Left            =   4200
         TabIndex        =   11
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Selected Departments"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin ComctlLib.ListView lvDeptSource 
         Height          =   2895
         Left            =   360
         TabIndex        =   12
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Description"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "Dept_ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.Label lbLoc 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Select Department"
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
         Left            =   2505
         TabIndex        =   13
         Top             =   480
         Width           =   1965
      End
   End
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "< Back"
      Height          =   375
      Left            =   3960
      TabIndex        =   5
      Top             =   5640
      Width           =   975
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   375
      Left            =   4920
      TabIndex        =   4
      Top             =   5640
      Width           =   975
   End
   Begin VB.CommandButton cmdFinish 
      Caption         =   "Finish"
      Height          =   375
      Left            =   6120
      TabIndex        =   3
      Top             =   5640
      Width           =   975
   End
   Begin VB.Frame fraFinished 
      Caption         =   "Criteria Complete"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Visible         =   0   'False
      Width           =   7095
      Begin VB.PictureBox Picture1 
         Height          =   495
         Left            =   360
         Picture         =   "frmReportWizard.frx":049B
         ScaleHeight     =   435
         ScaleWidth      =   435
         TabIndex        =   1
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   $"frmReportWizard.frx":08DD
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   855
         Left            =   1080
         TabIndex        =   2
         Top             =   480
         Width           =   5775
      End
   End
End
Attribute VB_Name = "frmReportWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_EmployeeRecSet As ADODB.Recordset
Private m_DepartmentRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset
Private m_PayPeriodTypeRecSet As ADODB.Recordset
Private m_NamedReportsRecSet As ADODB.Recordset

Private m_StartDate As String
Private m_EndDate As String
Private m_Date As String
Private m_LateMin As Integer
Private m_UpperPointBound As Integer
Private m_LowerPointBound As Integer

Private m_EmployeeID() As String
Private m_DepartmentID() As String
Private m_UserID() As String
Private m_PayCodeID() As String
Private m_PointsBadgeNo() As String

Private m_recSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset

Private stepCounter As Integer
Private m_NamedReportID As Integer
Private m_WhereClause As String
Private m_BadgeWhereClause As String
Private msg As String
Private m_sValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private miIndex As Integer
Private m_bSettingCombo As Boolean
Private m_bNamedReport As Boolean
Private m_DeptMapWhereStr As String

Private m_Utility As cUtility
Private m_colValueId As Collection
Private m_colSourceId As Collection

Dim grptMatrix()
Dim strStep As String
Dim strPath As String

Private Sub chkSaveNamedReport_Click()

    If chkSaveNamedReport = 1 Then
        txtReportName.Enabled = True
        Label7(1).Enabled = True
        fraDateMode.Enabled = True
        optRelDateRange.Enabled = True
        optRelPayPeriod.Enabled = True
    Else
        txtReportName.Enabled = False
        Label7(1).Enabled = False
        fraDateMode.Enabled = False
        optRelDateRange.Enabled = False
        optRelPayPeriod.Enabled = False
    End If
    
End Sub

Private Sub cmdAddDept_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer
'
' add items to target
'
    For Each tempitem In lvDeptSource.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = LVDeptTarget.listItems.Add(, , tempitem.Text)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
'
' remove items from source
'
    For i = lvDeptSource.listItems.Count To 1 Step -1
        
        If lvDeptSource.listItems(i).Selected Then
            lvDeptSource.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdAddAllDepts_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvDeptSource.listItems
    
        Set tempitem2 = LVDeptTarget.listItems.Add(, , tempitem.Text)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
    For i = lvDeptSource.listItems.Count To 1 Step -1
        
        lvDeptSource.listItems.Remove i
        
    Next i

End Sub
Private Sub cmdAddPayCode_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer
'
' add items to target
'
    For Each tempitem In lvPayCodeSource.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvPayCodeTarget.listItems.Add(, , tempitem.Text)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
'
' remove items from source
'
    For i = lvPayCodeSource.listItems.Count To 1 Step -1
        
        If lvPayCodeSource.listItems(i).Selected Then
            lvPayCodeSource.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdAddAllPayCode_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvPayCodeSource.listItems
    
        Set tempitem2 = lvPayCodeTarget.listItems.Add(, , tempitem.Text)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
    For i = lvPayCodeSource.listItems.Count To 1 Step -1
        
        lvPayCodeSource.listItems.Remove i
        
    Next i

End Sub

Private Sub cmdAddAllEmps_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

    For Each tempitem In LVEmpSource.listItems
    
        Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = LVEmpSource.listItems.Count To 1 Step -1
        
        LVEmpSource.listItems.Remove i
        
    Next i

End Sub

Private Sub cmdAddAllUsers_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvUserSource.listItems
    
        Set tempitem2 = lvUserTarget.listItems.Add(, , tempitem.Text)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
   
    For i = lvUserSource.listItems.Count To 1 Step -1
        
        lvUserSource.listItems.Remove i
        
    Next i
    
End Sub

Private Sub cmdAddEmp_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

    For Each tempitem In LVEmpSource.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = LVEmpSource.listItems.Count To 1 Step -1
        
        If LVEmpSource.listItems(i).Selected Then
            LVEmpSource.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdAddUser_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

    For Each tempitem In lvUserSource.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvUserTarget.listItems.Add(, , tempitem.Text)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
    
'
' remove items from source
'
   
    For i = lvUserSource.listItems.Count To 1 Step -1
        
        If lvUserSource.listItems(i).Selected Then
            lvUserSource.listItems.Remove i
        End If
        
    Next i
    
End Sub
Function FillListViewsFromNamedReportsRecSet()

Dim i As Long
Dim temp As String
Dim iItemCnt As Long
Dim strArray() As String
Dim strDeptArray() As String
Dim strDeptIDArray() As String
Dim strEmpArray() As String
Dim strEmpIDArray() As String
Dim strPayCodeArray() As String
Dim strPayCodeIDArray() As String
Dim strUsersArray() As String
Dim strUsersIDArray() As String
Dim strDateRangeArray() As String
Dim strDateArray() As String
Dim strLateMinArray() As String
Dim strPointArray() As String


    iItemCnt = m_Utility.UTTokenize(Trim(m_NamedReportsRecSet!parameterstring), "^", strArray())

    For i = 0 To iItemCnt - 1
        temp = strArray(i)
    
        Select Case Left(strArray(i), 1)
        
            Case "T" 'Date
                
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strDateArray())
                FillDateTextFromArray strDateArray
                
            'Case "F" 'Employee ID
            
                'iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strEmpIDArray())
                'FillEmployeeListIDsFromArray strEmpIDArray

            Case "E" 'Employee
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strEmpArray())
                FillEmployeeListFromArray strEmpArray, strEmpIDArray, iItemCnt
       
            Case "F" 'Employee ID
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strEmpIDArray())
                FillEmployeeListIDsFromArray strEmpIDArray, iItemCnt
       
            Case "R" 'Date Range
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strDateRangeArray())
                If m_NamedReportsRecSet!datemode = 1 Then
                    CalcStartDateFromStartDateDiff strDateRangeArray
                    CalcEndDateFromRangeDuration strDateRangeArray
                    ucDatePicker1.SetDateControls
                Else
                    FillDateRangeFromPayPeriodArray strDateRangeArray
                End If
                
            Case "D" 'Dept
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strDeptArray())
                FillDeptListFromArray strDeptArray, iItemCnt
                
            Case "C" 'Dept ID
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strDeptIDArray())
                FillDeptListIDsFromArray strDeptIDArray
                
            Case "U"
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strUsersArray())
                FillUserListFromArray strUsersArray, iItemCnt

            Case "V"
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strUsersIDArray())
                FillUserListIDsFromArray strUsersIDArray
                                
            Case "L"
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strLateMinArray())
                FillLateMinTextFromArray strLateMinArray
                
            Case "A"
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strPointArray())
                FillPointTextFromArray strPointArray
                
            Case "P"
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strPayCodeArray())
                FillPayCodeListFromArray strPayCodeArray, iItemCnt

            Case "Q"
            
                iItemCnt = m_Utility.UTTokenize(Trim(strArray(i)), "|", strPayCodeIDArray())
                FillPayCodeListIDsFromArray strPayCodeIDArray

        End Select
    
    Next i
        
End Function

Private Sub cmdDelete_Click()

Dim iReportID As Integer
Dim sMsg As String
Dim sSql As String
Dim bResult As Integer

On Error GoTo cmdDelete_Click_ERROR:
        
    If Not lstNamedReports.ListIndex = -1 Then
    
        sMsg = "Delete Named Report:  " & lstNamedReports.List(lstNamedReports.ListIndex) & " ?"
        bResult = MsgBox(sMsg, vbYesNo, "TimeVision Reports")
        
        If bResult = vbYes Then
        
            iReportID = lstNamedReports.ItemData(lstNamedReports.ListIndex)
            sSql = "Delete NAMED_REPORT where id = " & iReportID & ""
            
            gApp.Database.ADOConnection.Execute sSql
            
            lstNamedReports.RemoveItem lstNamedReports.ListIndex
            
        End If
        
    End If
    
Exit Sub

cmdDelete_Click_ERROR:
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmReportWizard|cmdDelete_Click"

End Sub

Private Sub cmdNamedRports_Click()

Dim sMsg As String

On Error GoTo cmdNamedRports_Click_ERROR

sMsg = "There are currently no named reports for user '" & gApp.UserID & "'"

    'If OpenNamedReportsRecSet Then
        'FillNamedReportList
        m_bNamedReport = True
        strStep = "NamedReport"
    'Else
        'MsgBox sMsg, vbInformation, "Report Wizard"
    'End If
    
    HideFrames
    fraNamedReports.Visible = True
    cmdDelete.Visible = True
    
Exit Sub
cmdNamedRports_Click_ERROR:
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmReportWizard|cmdNamedRports_Click"

End Sub
Public Sub FillNamedReportList()

Dim i As Integer
Dim strFileName As String

On Error GoTo LocalErr:

    lstNamedReports.Clear
    i = 0
    
    m_NamedReportsRecSet.MoveFirst
    
    ' Fill Report types
    Do While Not m_NamedReportsRecSet.EOF
        
        lstNamedReports.AddItem Trim(m_NamedReportsRecSet!ReportName)
        lstNamedReports.ItemData(i) = m_NamedReportsRecSet!id
        i = i + 1
        
        m_NamedReportsRecSet.MoveNext
        
    Loop
    
Exit Sub
LocalErr:
    
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmReportWizard|FillReportList"


End Sub

Function CheckForReportNameDup(sReportName As String) As Boolean

Dim temp As String

On Error GoTo CheckForReportNameDup_ERROR

    If Not (m_NamedReportsRecSet.BOF And m_NamedReportsRecSet.EOF) Then
        m_NamedReportsRecSet.MoveFirst
        m_NamedReportsRecSet.Find "reportname='" & Trim(sReportName) & "'", 0, adSearchForward, 0
              
        If Not m_NamedReportsRecSet.EOF Then
            temp = m_NamedReportsRecSet!ReportName
            CheckForReportNameDup = True
        Else
            CheckForReportNameDup = False
        End If
        
    End If

Exit Function

CheckForReportNameDup_ERROR:

    CheckForReportNameDup = False
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmReportWizard|FillReportList"

End Function


Function GoToNamedReportRecord() As Boolean

Dim temp As String
Dim temp2 As String

    GoToNamedReportRecord = False
    
    If lstNamedReports.ListIndex <> -1 Then
        m_NamedReportsRecSet.MoveFirst
        m_NamedReportsRecSet.Move lstNamedReports.ListIndex
              
        If Not m_NamedReportsRecSet.EOF Then
            temp = m_NamedReportsRecSet!ReportName
            m_NamedReportID = m_NamedReportsRecSet!id
            GoToNamedReportRecord = True
        Else
            GoToNamedReportRecord = False
        End If
        
    End If

End Function

Function SetReportListToNamedReportList() As Boolean
        
Dim i As Integer

    For i = 1 To lstReports.ListCount
        If grptMatrix(1, i) = Trim(m_NamedReportsRecSet!reportfilename) Then
            lstReports.ListIndex = i - 1
            SetReportListToNamedReportList = True
            Exit Function
        End If
        
    Next i
    
    SetReportListToNamedReportList = False
        
End Function

Private Sub cmdRemoveDept_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVDeptTarget.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvDeptSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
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

Private Sub cmdRemoveAllDepts_Click(Index As Integer)
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVDeptTarget.listItems
    
        Set tempitem2 = lvDeptSource.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
   
    For i = LVDeptTarget.listItems.Count To 1 Step -1
        
        LVDeptTarget.listItems.Remove i
        
    Next i

End Sub
Private Sub cmdRemovePayCode_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvPayCodeTarget.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvPayCodeSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
'
' remove items from source
'
   
    For i = lvPayCodeTarget.listItems.Count To 1 Step -1
    
        If lvPayCodeTarget.listItems(i).Selected Then
            lvPayCodeTarget.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdRemoveAllPayCode_Click(Index As Integer)
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvPayCodeTarget.listItems
    
        Set tempitem2 = lvPayCodeSource.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
'
' remove items from source
'
   
    For i = lvPayCodeTarget.listItems.Count To 1 Step -1
        
        lvPayCodeTarget.listItems.Remove i
        
    Next i

End Sub

Private Sub cmdRemoveAllEmps_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVEmpTarget.listItems
    
        Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.Tag = tempitem.Tag
        tempitem2.SubItems(1) = tempitem.SubItems(1)
            
    Next tempitem
    
'
' remove items from source
'
   
    For i = LVEmpTarget.listItems.Count To 1 Step -1
    
        LVEmpTarget.listItems.Remove i
        
    Next i

End Sub

Private Sub cmdRemoveAllUsers_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvUserTarget.listItems
    
        Set tempitem2 = lvUserSource.listItems.Add(, , tempitem.Text)
        tempitem2.Tag = tempitem.Tag
        
    Next tempitem
    
'
' remove items from source
'
    
    For i = lvUserTarget.listItems.Count To 1 Step -1
        
        lvUserTarget.listItems.Remove i
        
    Next i

End Sub

Private Sub cmdRemoveEmp_Click()
'**
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVEmpTarget.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.Tag = tempitem.Tag
            tempitem2.SubItems(1) = tempitem.SubItems(1)
        End If
        
    Next tempitem
'
' remove items from source
'
   
    For i = LVEmpTarget.listItems.Count To 1 Step -1
    
        If LVEmpTarget.listItems(i).Selected Then
            LVEmpTarget.listItems.Remove i
        End If
        
    Next i

End Sub

Private Sub cmdRemoveUser_Click()

Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In lvUserTarget.listItems
    
        If tempitem.Selected Then
            Set tempitem2 = lvUserSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.Tag = tempitem.Tag
        End If
        
    Next tempitem
'
' remove items from source
'
   
    For i = lvUserTarget.listItems.Count To 1 Step -1
    
        If lvUserTarget.listItems(i).Selected Then
            lvUserTarget.listItems.Remove i
        End If
        
    Next i
    
End Sub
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

 Private Sub cmdFinish_Click()
    
Dim sMsg As String

On Error GoTo cmdFinish_Click_ERROR

    Me.Hide
    
    If chkSaveNamedReport = 1 Then
    
        If txtReportName = "" Then
            sMsg = "A Report Name must be entered if the Named Report box is checked   "
            MsgBox sMsg, vbCritical, "Time Vision Reports"
            txtReportName.SetFocus
            Exit Sub
        End If

        If Not CheckForReportNameDup(Trim(txtReportName)) Then

            SaveNamedReport
            
        Else
        
            sMsg = "the report name: " & Trim(txtReportName) & " is currently in the database. Please save under a different name!  "
            MsgBox sMsg, vbCritical, "Time Vision Reports"
            Exit Sub
    
        End If
        
    End If
    
    PreProcessCalls
    CheckForListBoxesNeeded
    Screen.MousePointer = 13
    frmMain.ucReportWizard1.RunReport
    Screen.MousePointer = 0
    
    Unload Me
    
Exit Sub
cmdFinish_Click_ERROR:
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmReportWizard|cmdFinish_Click"

End Sub

Function SaveNamedReport()

Dim sSql As String
Dim strParam As String
Dim strIDParam As String

On Error GoTo SaveNamedReport_ERROR

    gApp.Database.ADOConnection.BeginTrans

    If m_bNamedReport Then
    
        If Not (m_NamedReportsRecSet.BOF And m_NamedReportsRecSet.EOF) Then
        
            sSql = "delete from " & gApp.Database.Identifier & "NAMED_REPORT where "
            'sSql = sSql & "Id = '" & Trim(m_NamedReportsRecSet!id) & "'"
            sSql = sSql & "Id = '" & Trim(m_NamedReportID) & "'"
        
            gApp.Database.ADOConnection.Execute sSql
            
        End If
            
    End If
    
    If grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Date
        strParam = strParam & "^" & BuildDateString
    End If
    
    If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employee
        strParam = strParam & "^" & BuildEmployeeString
    End If
    
    If grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'DateRange
        'strParam = strParam & "^" & BuildDateRangeString
        If optRelDateRange = True Then
            strParam = strParam & "^" & BuildDynDateRangeString
        Else
            strParam = strParam & "^" & BuildDynPayPeriodString
        End If
    End If
    
    If grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Department
        strParam = strParam & "^" & BuildDeptString
    End If
    
    If grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users
        strParam = strParam & "^" & BuildUsersString
    End If
        
    If grptMatrix(15, lstReports.ItemData(lstReports.ListIndex)) Then 'Late Min
        strParam = strParam & "^" & BuildLateMinString
    End If
    
    If grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code
        strParam = strParam & "^" & BuildPayCodeString
    End If

    If grptMatrix(17, lstReports.ItemData(lstReports.ListIndex)) Then 'Point Bound
        strParam = strParam & "^" & BuildPointString
    End If

    sSql = "insert into " & gApp.Database.Identifier & "NAMED_REPORT "
    sSql = sSql & "values ('" & m_Utility.UTReplaceChars(Trim(txtReportName), "'", "`") & "',"
    sSql = sSql & "'" & Trim(strParam) & "',"
    sSql = sSql & "'" & Trim(gApp.UserID) & "',"
    sSql = sSql & "'" & Trim(grptMatrix(1, lstReports.ItemData(lstReports.ListIndex))) & "',"
    If optRelDateRange Then
        sSql = sSql & "1)"
    Else
        sSql = sSql & "2)"
    End If

    gApp.Database.ADOConnection.Execute sSql
    gApp.Database.ADOConnection.CommitTrans
    
    
Exit Function
SaveNamedReport_ERROR:
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmReportWizard|SaveNamedReport"

End Function

Function BuildDateString() As String

    BuildDateString = "T"

    BuildDateString = BuildDateString & Trim(m_Date)
    
End Function

Function CalcStartDateDiff() As String

    CalcStartDateDiff = DateDiff("d", Date, m_StartDate)
    
End Function

Function CalcRangeDuration() As String

    CalcRangeDuration = DateDiff("d", m_StartDate, m_EndDate)
    
End Function

Function BuildDynDateRangeString() As String

    BuildDynDateRangeString = "R"

    BuildDynDateRangeString = BuildDynDateRangeString & Trim(CalcStartDateDiff)
    BuildDynDateRangeString = BuildDynDateRangeString & "|"
    BuildDynDateRangeString = BuildDynDateRangeString & Trim(CalcRangeDuration)

End Function

Function BuildDynPayPeriodString() As String

    'PayPeriod record id and relative pay period
    
    BuildDynPayPeriodString = "R"

    BuildDynPayPeriodString = BuildDynPayPeriodString & Trim(ucDatePicker1.PayPeriodID)
    BuildDynPayPeriodString = BuildDynPayPeriodString & "|"
    BuildDynPayPeriodString = BuildDynPayPeriodString & Trim(ucDatePicker1.RelPayPeriod)

End Function

Function BuildDateRangeString() As String 'not used- static dates

    BuildDateRangeString = "R"

    BuildDateRangeString = BuildDateRangeString & Trim(m_StartDate)
    BuildDateRangeString = BuildDateRangeString & "|"
    BuildDateRangeString = BuildDateRangeString & Trim(m_EndDate)
    
End Function


Function BuildLateMinString() As String

    BuildLateMinString = "L"
    
    BuildLateMinString = BuildLateMinString & Trim(mskLateMin)
    
End Function
Function BuildPointString() As String

Dim LowerPointBound As Single
Dim UpperPointBound As Single

    If Right(mskLowerPointBound, 3) = "_._" Then
        LowerPointBound = Val(Mid(Trim(mskLowerPointBound.Text), 1, 1))
    ElseIf Right(mskLowerPointBound, 2) = "._" Then
        LowerPointBound = Val(Mid(Trim(mskLowerPointBound.Text), 1, 2))
    Else
        LowerPointBound = Val(mskLowerPointBound.Text)
    End If
    
    If Right(mskUpperPointBound, 3) = "_._" Then
        UpperPointBound = Val(Mid(Trim(mskUpperPointBound.Text), 1, 1))
    ElseIf Right(mskUpperPointBound, 2) = "._" Then
        UpperPointBound = Val(Mid(Trim(mskUpperPointBound.Text), 1, 2))
    Else
        UpperPointBound = Val(mskUpperPointBound.Text)
    End If

    BuildPointString = "A"
    
    BuildPointString = BuildPointString & Trim(LowerPointBound)
    BuildPointString = BuildPointString & "|"
    BuildPointString = BuildPointString & Trim(UpperPointBound)
    
End Function
Function BuildUpperPointString() As String

Dim UpperPointBound As Single

    If Right(mskUpperPointBound, 3) = "_._" Then
        UpperPointBound = Val(Mid(Trim(mskUpperPointBound.Text), 1, 1))
    ElseIf Right(mskUpperPointBound, 2) = "._" Then
        UpperPointBound = Val(Mid(Trim(mskUpperPointBound.Text), 1, 2))
    Else
        UpperPointBound = Val(mskUpperPointBound.Text)
    End If

    BuildUpperPointString = "B"
    
    BuildUpperPointString = BuildUpperPointString & Trim(UpperPointBound)
    
End Function


Function BuildDeptString() As String
    
Dim i As Integer
Dim tempitem As listitem
Dim strID As String

    i = 1
    BuildDeptString = "D"
    strID = "C"
    
    For Each tempitem In LVDeptTarget.listItems
    
        Set tempitem = LVDeptTarget.listItems(i)

        BuildDeptString = BuildDeptString & Trim(tempitem)
        
        strID = strID & Trim(tempitem.SubItems(1))
        
        If i < LVDeptTarget.listItems.Count Then
            BuildDeptString = BuildDeptString & "|"
            strID = strID & "|"
        End If
            
        i = i + 1
        
    Next tempitem
        
    BuildDeptString = BuildDeptString & "^" & strID
        

End Function

Function BuildEmployeeString() As String
    
Dim i As Integer
Dim tempitem As listitem
Dim strID As String

    i = 1
    BuildEmployeeString = "E"
    strID = "F"
    
    For Each tempitem In LVCardTarget.listItems
    
        Set tempitem = LVCardTarget.listItems(i)
        
        BuildEmployeeString = BuildEmployeeString & Trim(tempitem)
        
        strID = strID & Trim(tempitem.SubItems(1))
        
        If i < LVCardTarget.listItems.Count Then
            BuildEmployeeString = BuildEmployeeString & "|"
            strID = strID & "|"
        End If
            
        i = i + 1
        
    Next tempitem
        
    BuildEmployeeString = strID & "^" & BuildEmployeeString

End Function
Function BuildUsersString() As String
    
Dim i As Integer
Dim tempitem As listitem
Dim strID As String

    i = 1
    BuildUsersString = "U"
    strID = "V"
    
    For Each tempitem In lvUserTarget.listItems
    
        Set tempitem = lvUserTarget.listItems(i)
        
        BuildUsersString = BuildUsersString & Trim(tempitem)
        
        strID = strID & Trim(tempitem.SubItems(1))
        
        If i < lvUserTarget.listItems.Count Then
            BuildUsersString = BuildUsersString & "|"
            strID = strID & "|"
        End If
            
        i = i + 1
        
    Next tempitem
        
    BuildUsersString = BuildUsersString & "^" & strID

End Function
Function BuildPayCodeString() As String
    
Dim i As Integer
Dim tempitem As listitem
Dim strID As String

    i = 1
    BuildPayCodeString = "P"
    strID = "Q"
    
    For Each tempitem In lvPayCodeTarget.listItems
    
        Set tempitem = lvPayCodeTarget.listItems(i)

        BuildPayCodeString = BuildPayCodeString & Trim(tempitem)
        
        strID = strID & Trim(tempitem.SubItems(1))
        
        If i < lvPayCodeTarget.listItems.Count Then
            BuildPayCodeString = BuildPayCodeString & "|"
            strID = strID & "|"
        End If
            
        i = i + 1
        
    Next tempitem
        
    BuildPayCodeString = BuildPayCodeString & "^" & strID

End Function


Private Sub cmdNext_Click()

Dim sMsg As String
Dim temp As String

On Error GoTo cmdNext_Click_ERROR
'
' If no report is selected, exit sub.
'
If Not m_bNamedReport Then
    If lstReports.ListIndex = -1 Then
        Exit Sub
    End If
End If

HideFrames

Select Case strStep

    Case "NamedReport"
    
        If lstNamedReports.ListIndex <> -1 Then
            
            GoToNamedReportRecord
            SetReportListToNamedReportList
            FillListViewsFromNamedReportsRecSet
        
            strStep = "Begin"
            
        Else
        
            sMsg = "       Please select a Named report             "
            MsgBox sMsg, vbExclamation, "Report Wizard"
            
            fraNamedReports.Visible = True
            
        End If
        
    Case "Begin"
    
        If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range.
            strStep = "Employee"
        ElseIf grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Single Date.
            strStep = "Date"
        ElseIf grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees.
            strStep = "DateRange"
        ElseIf grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code
            strStep = "PayCode"
        ElseIf grptMatrix(15, lstReports.ItemData(lstReports.ListIndex)) Then 'LateMin
            strStep = "LateMin"
        ElseIf grptMatrix(17, lstReports.ItemData(lstReports.ListIndex)) Then 'points
            strStep = "Point"
        ElseIf grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Departments.
            strStep = "Department"
        ElseIf grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users.
            strStep = "Users"
        ElseIf grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
        End If

    Case "Date"
    
        If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees.
            strStep = "Employee"
        ElseIf grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Departments.
            strStep = "Department"
        ElseIf grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users.
            strStep = "Users"
        ElseIf grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
        End If
        
    Case "DateRange"
    
        If grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Departments.
            strStep = "Department"
        ElseIf grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users.
            strStep = "Users"
        ElseIf grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code
            strStep = "PayCode"
        ElseIf grptMatrix(15, lstReports.ItemData(lstReports.ListIndex)) Then 'LateMin
            strStep = "LateMin"
        ElseIf grptMatrix(17, lstReports.ItemData(lstReports.ListIndex)) Then 'LateMin
            strStep = "Point"
        ElseIf grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
            'strStep = "Summary"
        End If
    
    Case "Employee"
    
        If LVCardTarget.listItems.Count = 0 Then
            MsgBox "You must select an employee.", vbInformation
            ShowFrame
            Exit Sub
        End If
 
        If grptMatrix(1, lstReports.ItemData(lstReports.ListIndex)) = "tv_attend_perfect.rpt" Then
            mskLowerPointBound = "00.0"
            mskUpperPointBound = "00.0"
        End If
        
        If grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range.
            strStep = "DateRange"
        ElseIf grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Departments.
            strStep = "Department"
        ElseIf grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users.
            strStep = "Users"
        ElseIf grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code
            strStep = "PayCode"
        ElseIf grptMatrix(17, lstReports.ItemData(lstReports.ListIndex)) Then 'Point
            strStep = "Point"
        ElseIf grptMatrix(15, lstReports.ItemData(lstReports.ListIndex)) Then 'LateMin
            strStep = "LateMin"
        ElseIf grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
        End If
    
    Case "PayCode"
    
        If grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
        End If
    
    Case "Department"
    
        If grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then '@@ Users - future.
            strStep = "Users"
        ElseIf grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
        End If
  
    Case "Point"
    
        If grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            If Val(mskUpperPointBound.Text) < Val(mskLowerPointBound.Text) Then
                msg = "Lower Point Bound cannot be greater than Upper Point Bound   "
                MsgBox msg, vbCritical, "Points Parameter"
                ShowFrame
                Exit Sub
            ElseIf Right(mskLowerPointBound, 4) = "__._" Then
                msg = "Must enter a value for Lower Point Bound   "
                MsgBox msg, vbCritical, "Points Parameter"
                ShowFrame
                Exit Sub
            ElseIf Right(mskUpperPointBound, 4) = "__._" Then
                msg = "Must enter a value for Upper Point Bound   "
                MsgBox msg, vbCritical, "Points Parameter"
                ShowFrame
                Exit Sub
            Else
                strStep = "Summary"
            End If
        Else
            strStep = "Finish"
        End If
  
    Case "LateMin"
    
        If grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            If mskLateMin = "" Then
                msg = "a value must be entered for Minutes Late     "
                MsgBox msg, vbCritical, "Late Minutes Parameter"
                ShowFrame
                Exit Sub
            Else
                m_LateMin = mskLateMin
                strStep = "Summary"
            End If
        Else
            strStep = "Finish"
        End If
  
    Case "Summary"
    
        strStep = "Finish"
        
    Case "Users"
    
        If grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Summary
            strStep = "Summary"
        Else
            strStep = "Finish"
        End If
    
End Select

ShowFrame
EnableDisableButtons

Exit Sub
cmdNext_Click_ERROR:
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmReportWizard|cmdNext_Click"

End Sub

Private Sub cmdPrevious_Click()
    
HideFrames

Select Case strStep

    Case "Finish"
    
        If grptMatrix(14, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "Summary"
        ElseIf grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users. tkr
            strStep = "Users"
        ElseIf grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Department. tkr
            strStep = "Department"
        ElseIf grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code
            strStep = "PayCode"
        ElseIf grptMatrix(15, lstReports.ItemData(lstReports.ListIndex)) Then 'LateMin
            strStep = "LateMin"
        ElseIf grptMatrix(17, lstReports.ItemData(lstReports.ListIndex)) Then 'point
            strStep = "Point"
        ElseIf grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "DateRange"
        ElseIf grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees. tkr
            strStep = "Employee"
        ElseIf grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Date. tkr
            strStep = "Date"
        Else
            strStep = "Begin"
        End If
        
    Case "Summary"
    
        If grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users. tkr
            strStep = "Users"
        ElseIf grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Department. tkr
            strStep = "Department"
        ElseIf grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code
            strStep = "PayCode"
        ElseIf grptMatrix(15, lstReports.ItemData(lstReports.ListIndex)) Then 'LateMin
            strStep = "LateMin"
        ElseIf grptMatrix(17, lstReports.ItemData(lstReports.ListIndex)) Then 'Point
            strStep = "Point"
        ElseIf grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "DateRange"
        ElseIf grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees. tkr
            strStep = "Employee"
        ElseIf grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Date. tkr
            strStep = "Date"
        Else
            strStep = "Begin"
        End If

    Case "Users"
    
        If grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Department. tkr
            strStep = "Department"
        ElseIf grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees. tkr
            strStep = "Employee"
        ElseIf grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Date. tkr
            strStep = "Date"
        ElseIf grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "DateRange"
        Else
            strStep = "Begin"
        End If
        
    Case "Department"
    
        If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees. tkr
            strStep = "Employee"
        ElseIf grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Date. tkr
            strStep = "Date"
        ElseIf grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "DateRange"
        Else
            strStep = "Begin"
        End If
        
    Case "PayCode"
    
        If grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "DateRange"
        ElseIf grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees
            strStep = "Employee"
        Else
            strStep = "Begin"
        End If
 
    Case "LateMin"
    
        If grptMatrix(10, lstReports.ItemData(lstReports.ListIndex)) Then 'Date Range. tkr
            strStep = "DateRange"
        ElseIf grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees
            strStep = "Employee"
        Else
            strStep = "Begin"
        End If
    
    Case "Point"
    
        If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees
            strStep = "Employee"
        Else
            strStep = "Begin"
        End If
    
    Case "DateRange"
    
        If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees
            strStep = "Employee"
        Else
            strStep = "Begin"
        End If
        
    Case "Date"
    
        strStep = "Begin"
        
    Case "Employee"
    
        strStep = "Begin"
    
End Select

ShowFrame
EnableDisableButtons

End Sub

Public Sub ShowFrame()

    Select Case strStep
    
        Case "Begin"
        
            fraReport.Visible = True
            
        Case "Date"
            
            ucDatePicker1.Visible = True
            ucDatePicker1.HideEndDate
            
        Case "DateRange"
        
            ucDatePicker1.Visible = True
            ucDatePicker1.ShowEndDate
        
        Case "Employee"
        
            frEmployee.Visible = True
            
            If Not m_bNamedReport Then
                cboAttribute.ListIndex = 0
            End If
            
        Case "Department"
        
            fraDepartment.Visible = True
        
        Case "Users"
            
            fraUser.Visible = True
    
        Case "PayCode"
            
            FraPayCode.Visible = True
    
        Case "LateMin"
            
            fraLateMin.Visible = True
            
        Case "Point"
            
            fraPointRange.Visible = True
            
        Case "Summary"
        
            FillSummaryPanel
            frSummary.Visible = True
            
        Case "Finish"
        
            fraFinished.Visible = True
        
    End Select

End Sub
Public Sub EnableDisableButtons()

    Select Case strStep
    
        Case "Begin"
        
            cmdPrevious.Enabled = False
            cmdFinish.Enabled = False
            cmdNext.Enabled = True
            
        Case "Date", "DateRange", "Employee", "Department", "Users", "LateMin", "PayCode", "Summary"
        
            cmdPrevious.Enabled = True
            cmdFinish.Enabled = False
            cmdNext.Enabled = True
            
        Case "Finish"
        
            cmdNext.Enabled = False
            cmdFinish.Enabled = True
            cmdPrevious.Enabled = True
        
    End Select
    
End Sub


Private Sub Form_Load()

    fraReport.Top = 240
    fraReport.Left = 240
    fraDepartment.Top = 240
    fraDepartment.Left = 240
    ucDatePicker1.Top = 240
    ucDatePicker1.Left = 240
    frSummary.Top = 240
    frSummary.Left = 240
    fraLateMin.Top = 240
    fraLateMin.Left = 240
    FraPayCode.Top = 240
    FraPayCode.Left = 240
    fraEmployee.Top = 240
    fraEmployee.Left = 240
    frEmployee.Top = 240
    frEmployee.Left = 240
    fraFinished.Top = 240
    fraFinished.Left = 240
    fraUser.Top = 240
    fraUser.Left = 240
    fraNamedReports.Top = 240
    fraNamedReports.Left = 240
    fraPointRange.Top = 240
    fraPointRange.Left = 240

    Set m_Utility = New cUtility
    
End Sub
Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    m_DeptMapWhereStr = vNewValue
    
End Property

Private Sub LVEmpSource_DblClick()

    cmdAddEmp_Click

End Sub

Private Sub LVEmpTarget_DblClick()

    cmdRemoveEmp_Click
    
End Sub

Private Sub LVDeptSource_DblClick()

    cmdAddDept_Click

End Sub

Private Sub LVDeptTarget_DblClick()

    cmdRemoveDept_Click
    
End Sub

Private Sub lvPayCodeSource_DblClick()

    cmdAddPayCode_Click

End Sub

Private Sub lvPayCodeTarget_DblClick()

    cmdRemovePayCode_Click

End Sub

Private Sub lvUserSource_DblClick()

    cmdAddUser_Click
    
End Sub

Private Sub lvUserTarget_DblClick()

    cmdRemoveUser_Click
    
End Sub

Private Sub opActive_Click()
    FillEmployeeList
End Sub

Private Sub opAll_Click()
    FillEmployeeList
End Sub

Public Sub StartProc()

Dim i As Integer

    ' load  customers  into customer list box
    '
    FillReportList
    FillDepartmentList
    FillUserList
    FillPayCodeList
    
    ' Fill pay period combo
    
    ucDatePicker1.PayPeriodRecSet = m_PayPeriodRecSet
    ucDatePicker1.PayPeriodTypeRecSet = m_PayPeriodTypeRecSet
    ucDatePicker1.FillPayPeriodCombo
    
    
    If OpenNamedReportsRecSet Then
        FillNamedReportList
    End If
    
    ucDatePicker1.StartProc
    m_StartDate = ucDatePicker1.StartDate
    m_EndDate = ucDatePicker1.EndDate
    
    m_bNamedReport = False
    
    HideFrames
    strStep = "Begin"
    ShowFrame
    EnableDisableButtons

    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection
    Set m_Utility = New cUtility
    
    m_sValue = "ALL"
    'cboAttribute.ListIndex = 0
    cboValue.Enabled = False
    txtReportName.Enabled = False
    Label7(1).Enabled = False
    fraDateMode.Enabled = False
    optRelDateRange.Enabled = False
    optRelPayPeriod.Enabled = False
    optRelDateRange = 1
    
    
End Sub
Public Function SetPayPeriodRecSetToID(id As Long) As Boolean

Dim temp As String

On Error GoTo SetPayPeriodRecSetToCombo_ERROR
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then

        m_PayPeriodRecSet.MoveFirst
        m_PayPeriodRecSet.Find "Id=" & id & "", 0, adSearchForward, 0

        If Not m_recSet.EOF Then
            SetPayPeriodRecSetToID = True
        Else
            SetPayPeriodRecSetToID = False
        End If
        

    End If

Exit Function

SetPayPeriodRecSetToCombo_ERROR:

    SetPayPeriodRecSetToID = False
    
End Function


Public Function SetPayPeriodRecSetToCombo(iIndex As Long) As Boolean

Dim temp As String

On Error GoTo SetPayPeriodRecSetToCombo_ERROR
    
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then

        m_PayPeriodRecSet.MoveFirst
        m_PayPeriodRecSet.Move iIndex

        If Not m_PayPeriodRecSet.EOF Then
            temp = m_PayPeriodRecSet!Description
            SetPayPeriodRecSetToCombo = True
            Exit Function
        End If

    End If

Exit Function

SetPayPeriodRecSetToCombo_ERROR:

End Function



Public Sub AddValueFilter()

Dim SQLStr As String
Dim temp As String

Select Case m_sValue

    Case "ALL"
    
        msValueFilter = ""
        
    Case "EMP"

        temp = m_colValueId.Count
        temp = m_colValueId.item(cboValue.ListIndex + 1)
        msValueFilter = " and employee_class = '" & m_colValueId.item(cboValue.ListIndex + 1) & "'"
        
    Case "DEP"

        temp = m_colValueId.Count
        temp = m_colValueId.item(cboValue.ListIndex + 1)
        msValueFilter = " and dept_id = '" & m_colValueId.item(cboValue.ListIndex + 1) & "'"

    Case "COS"

        temp = m_colValueId.Count
        temp = m_colValueId.item(cboValue.ListIndex + 1)
        msValueFilter = " and costcenter_id = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"
        
    Case "ATT"
        temp = m_colValueId.Count
        temp = m_colValueId.item(cboValue.ListIndex + 1)
        
        Set User_Emp_MapRecSet = Nothing
        Set User_Emp_MapRecSet = New ADODB.Recordset
        
        With User_Emp_MapRecSet
        
            .CursorLocation = adUseClient
            .CursorType = adOpenStatic
            .LockType = adLockReadOnly
            SQLStr = "select * from " & gApp.Database.Identifier & "user_Employee_Map where users_id = '" & temp & "'"
            .Open SQLStr, gApp.Database.ADOConnection
            
            If .EOF And .BOF Then
                msValueFilter = ""
                Exit Sub
            End If
        
            .MoveFirst
            
            msValueFilter = " and badge in ("
            
            Do While Not .EOF
            
                msValueFilter = msValueFilter & "'" & .Fields("employee_id") & "', "
            
                .MoveNext
            Loop
            
            msValueFilter = Left(msValueFilter, Len(msValueFilter) - 2) & ")"
            
        End With

    '******************************************************************
        'temp = m_colValueId.Count
        'temp = m_colValueId.item(cboValue.ListIndex + 1)
        'msValueFilter = " and ao_id = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"

        'Set User_Emp_MapRecSet = Nothing
        'Set User_Emp_MapRecSet = New ADODB.Recordset
        
        'User_Emp_MapRecSet.CursorLocation = adUseClient
        'User_Emp_MapRecSet.LockType = adLockOptimistic
        'User_Emp_MapRecSet.CursorType = adOpenKeyset
        
        'SQLStr = "Select user_id, employee_id from " & gApp.Database.Identifier & "User_Employee_Map "
        'SQLStr = SQLStr & "where User_ID='" + m_colValueId.item(cboValue.ListIndex + 1) + "'"
        
        'User_Emp_MapRecSet.Open SQLStr, gApp.Database.ADOConnection
    
        'If Not (User_Emp_MapRecSet.EOF And User_Emp_MapRecSet.BOF) Then
            'msValueFilter = "and ("
            'User_Emp_MapRecSet.MoveFirst
            'Do While True
                'msValueFilter = msValueFilter + " T.Badge='" + User_Emp_MapRecSet!Employee_ID + "'"
                'User_Emp_MapRecSet.MoveNext
                'If User_Emp_MapRecSet.EOF Then Exit Do
                'msValueFilter = msValueFilter + " OR "
            'Loop
            'msValueFilter = msValueFilter + ")"
        'End If

End Select

End Sub
Private Sub cboAttribute_Click()
Dim sSql As String
Dim userType As Integer

Select Case UCase(Trim(cboAttribute.Text))

    Case "ALL"
        
        cboValue.Clear
        m_sValue = "ALL"
        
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
        
        m_sValue = "EMP"

        cboValue.ListIndex = 0
        
    Case "DEPARTMENT"

        sSql = "select description, dept_id from " & gApp.Database.Identifier & "DEPARTMENT order by description"

        cboValue.Clear
        LVCardSource.listItems.Clear
        PopComboBoxOneField sSql, cboValue
        
        ValueComboToggle
        
        m_sValue = "DEP"
    
        cboValue.ListIndex = 0
        
    Case "ATTENDANCE OFFICER"
    
        sSql = "select lastname, firstname, id from " & gApp.Database.Identifier & "users "
        sSql = sSql & " where attofficer = '1'"
        sSql = sSql & " order by lastname"

        cboValue.Clear
        LVCardSource.listItems.Clear
        PopComboBoxTwoFields sSql, cboValue
        
        ValueComboToggle
        
        m_sValue = "ATT"
    
        cboValue.ListIndex = 0
        
    Case "COST CENTER"
    
        sSql = "select description, id from " & gApp.Database.Identifier & "COST_CENTER order by description"

        cboValue.Clear
        LVEmpSource.listItems.Clear
        PopComboBoxOneField sSql, cboValue
        
        ValueComboToggle
        
        m_sValue = "COS"
    
        cboValue.ListIndex = 0

End Select
    
End Sub

Private Sub cboValue_Click()

Dim userType As Integer

If gApp.UserObject.AttOfficer Then
    userType = 0
ElseIf gApp.UserObject.PayOfficer Then
    userType = 1
Else
    userType = 2
End If

OpenDynasets gApp.UserObject.UserID, userType

End Sub

Public Sub ValueComboToggle()

If mbFoundSome Then
    cboValue.Enabled = True
Else
    cboValue.Enabled = False
End If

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

    'For Each sId In m_colTargetId
    
        'temp1 = sId
        'temp2 = m_colSourceId.item(iIndex)
        
        'If m_colSourceId.item(iIndex) = sId Then
            
            'CheckTarget = True
            
        'End If
            
    'Next sId
    
End If

End Function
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

Public Sub OpenDynasets(UserID As String, userType As Integer) 'uses Join SQL
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenEmployeeRecSet_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    Screen.MousePointer = 13
    
    Set m_recSet = Nothing
    Set m_recSet = New ADODB.Recordset
    
    m_recSet.CursorLocation = adUseClient
    m_recSet.LockType = adLockOptimistic
    m_recSet.CursorType = adOpenKeyset
    
    If gApp.UserObject.Enable_DeptSel Then
    
        SQLStr = "Select * from " & gApp.Database.Identifier & ""
        SQLStr = SQLStr & "EMPLOYEE t "
        SQLStr = SQLStr & m_DeptMapWhereStr
    
    Else
    
        SQLStr = "Select * from " & gApp.Database.Identifier & ""
        SQLStr = SQLStr & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
        SQLStr = SQLStr & "where USER_EMPLOYEE_MAP.Users_ID='" & gApp.UserID & "' "
        SQLStr = SQLStr & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "
         
    End If
        
    AddValueFilter
    
    SQLStr = SQLStr & msValueFilter
    
    m_recSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_recSet.RecordCount
    
    If m_recSet.EOF And m_recSet.BOF Then
        MsgBox "There are no employees in this grouping.         ", vbInformation
    End If

    FillEmployeeList
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OpenEmployeeRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucImportWiz|OpenEmployeeRecSet"
    
End Sub

Function OpenNamedReportsRecSet() As Boolean

Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

    On Error GoTo OpenNamedReportsRecSet_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    Set m_NamedReportsRecSet = Nothing
    Set m_NamedReportsRecSet = New ADODB.Recordset
    
    m_NamedReportsRecSet.CursorLocation = adUseClient
    m_NamedReportsRecSet.LockType = adLockReadOnly
    m_NamedReportsRecSet.CursorType = adOpenStatic
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "NAMED_REPORT "
    SQLStr = SQLStr & "where Users_ID='" + gApp.UserID + "'"
    
    m_NamedReportsRecSet.Open SQLStr, gApp.Database.ADOConnection
    
    If Not (m_NamedReportsRecSet.BOF And m_NamedReportsRecSet.EOF) Then
        OpenNamedReportsRecSet = True
    Else
        OpenNamedReportsRecSet = False
    End If
        
Exit Function
OpenNamedReportsRecSet_ERROR:

    MsgBox Error
    
End Function

Public Sub FillEmployeeList() 'uses m_colSourceId collection

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String

On Error GoTo FILLCUSTOMERLIST_ERROR

LVCardSource.listItems.Clear
'LVCardTarget.listItems.Clear

Set m_colSourceId = Nothing
Set m_colSourceId = New Collection

If Not (m_recSet.EOF And m_recSet.BOF) Then

    m_recSet.MoveFirst
    
    With LVCardSource
    
        Do While Not m_recSet.EOF
            '
            ' fill list box
            '
            If opActive.Value Then
            
                If Not m_recSet!inactive Then
                    Set tempitem = .listItems.Add(, , Trim(m_recSet!Lastname) + "," + Trim(m_recSet!FirstName))
                    tempitem.SubItems(1) = m_recSet!badge
                    tempitem.Tag = Trim(m_recSet!id)
                    sTemp = Trim(m_recSet!id)
                    m_colSourceId.Add sTemp
                End If
                
            Else
                Set tempitem = .listItems.Add(, , Trim(m_recSet!Lastname) + "," + Trim(m_recSet!FirstName))
                tempitem.SubItems(1) = m_recSet!badge
                tempitem.Tag = Trim(m_recSet!id)
                sTemp = Trim(m_recSet!id)
                m_colSourceId.Add sTemp
            End If
     
            m_recSet.MoveNext
    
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

Function CheckForInActiveEmployee(EmpID As String) As Boolean  'returns true is inactive

Dim temp As String

On Error GoTo CheckForInActiveEmployee_ERROR
    
    If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then

        m_EmployeeRecSet.MoveFirst
        m_EmployeeRecSet.Find "Id='" & Trim(EmpID) & "'", 0, adSearchForward, 0

        If Not m_EmployeeRecSet.EOF Then
        
            temp = Trim(m_EmployeeRecSet!Lastname) & ", " & Trim(m_EmployeeRecSet!FirstName)
            
            If m_EmployeeRecSet!inactive = 1 Then
                CheckForInActiveEmployee = True
            Else
                CheckForInActiveEmployee = False
            End If
            
        Else
        
            CheckForInActiveEmployee = False
            
        End If

    End If

Exit Function

CheckForInActiveEmployee_ERROR:

    
End Function

'Public Sub FillEmployeeListFromArray(strEmpArray() As String, lngItemCnt As Long) 'uses m_colSourceId collection
Public Sub FillEmployeeListFromArray(strEmpArray() As String, _
                                     strEmpIDArray() As String, _
                                     lngItemCnt As Long) 'uses m_colSourceId collection

'Dim cRow As Integer
'Dim recCount As Integer
Dim tempitem As listitem
'Dim itemStr As String
'Dim sTemp As String
Dim i As Long

On Error GoTo FILLCUSTOMERLIST_ERROR

'LVCardSource.listItems.Clear
LVCardTarget.listItems.Clear

Set m_colSourceId = Nothing
Set m_colSourceId = New Collection

'If Not (m_recSet.EOF And m_recSet.BOF) Then

    'm_recSet.MoveFirst
    
    'With LVCardSource
    With LVCardTarget
    
        'Do While Not m_recSet.EOF
        For i = 0 To lngItemCnt - 1
            '
            ' fill list box
            '
            If opActive.Value Then
            
                If Not CheckForInActiveEmployee(Trim(strEmpIDArray(i))) Then
                'If Not m_recSet!inactive Then
                    If i = 0 Then
                        strEmpArray(i) = Right(strEmpArray(i), Len(Trim(strEmpArray(i))) - 1)
                        strEmpIDArray(i) = Right(strEmpIDArray(i), Len(Trim(strEmpIDArray(i))) - 1)
                    End If
                    Set tempitem = .listItems.Add(, , Trim(strEmpArray(i)))
                    'tempitem.SubItems(1) = m_recSet!badge
                    'tempitem.Tag = Trim(m_recSet!ID)
                    tempitem.Tag = Trim(strEmpIDArray(i))
                    tempitem.SubItems(1) = Trim(strEmpIDArray(i))
                    'sTemp = Trim(m_recSet!ID)
                    'sTemp = Trim(strEmpArray(i))
                    'm_colSourceId.Add sTemp
                    m_colSourceId.Add Trim(strEmpIDArray(i))
                End If
            Else
                If i = 0 Then
                    strEmpArray(i) = Right(strEmpArray(i), Len(Trim(strEmpArray(i))) - 1)
                    strEmpIDArray(i) = Right(strEmpIDArray(i), Len(Trim(strEmpIDArray(i))) - 1)
                End If
                Set tempitem = .listItems.Add(, , Trim(strEmpArray(i)))
                'Set tempitem = .listItems.Add(, , Trim(m_recSet!Lastname) + "," + Trim(m_recSet!FirstName))
                'tempitem.SubItems(1) = m_recSet!badge
                'tempitem.Tag = Trim(m_recSet!ID)
                tempitem.Tag = Trim(strEmpIDArray(i))
                'sTemp = Trim(m_recSet!ID)
                'm_colSourceId.Add sTemp
                m_colSourceId.Add Trim(strEmpIDArray(i))
            End If
     
            'm_recSet.MoveNext
    
        'Loop
        Next
    
    End With

'End If

Exit Sub
    
FILLCUSTOMERLIST_ERROR:

    If Err = 3021 Then
    
    Else
        MsgBox Error
    End If
    
End Sub

Public Sub FillEmployeeListIDsFromArray(strEmpIDArray() As String, ItemCnt As Long)

Dim i As Integer
Dim tempitem As listitem

    i = 1
    
    For Each tempitem In LVCardTarget.listItems
    
        Set tempitem = LVCardTarget.listItems(i)
        
        'If opActive.Value Then
        
            'If CheckForInActiveEmployee(Trim(strEmpIDArray(i - 1))) Then
            If i = 1 Then
                strEmpIDArray(i - 1) = Right(strEmpIDArray(i - 1), Len(Trim(strEmpIDArray(i - 1))) - 1)
            End If

            tempitem.SubItems(1) = Trim(strEmpIDArray(i - 1))
            tempitem.Tag = Trim(strEmpIDArray(i - 1))
        
            'End If
            
        'Else
        
            'tempitem.SubItems(1) = Trim(strEmpIDArray(i - 1))
            'tempitem.Tag = Trim(strEmpIDArray(i - 1))
        
        'End If
        
        i = i + 1
        
    Next tempitem
    
End Sub

Public Sub FillUserList()
Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String

On Error GoTo FILLUserLIST_ERROR

    lvUserSource.listItems.Clear
    lvUserTarget.listItems.Clear
    
    If m_UserRecSet.EOF And m_UserRecSet.BOF Then
        Exit Sub
    End If
   
    m_UserRecSet.MoveFirst
    
    With lvUserSource
    
        Do While Not m_UserRecSet.EOF
            '
            ' fill list box
            '
            Set tempitem = .listItems.Add(, , Trim(m_UserRecSet!Lastname) + "," + Trim(m_UserRecSet!FirstName))
            tempitem.SubItems(1) = Trim(m_UserRecSet!id)
            m_UserRecSet.MoveNext
    
        Loop
    
    End With
    
Exit Sub
    
FILLUserLIST_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmReportWizard|FillUserList"
    
End Sub
Public Sub FillUserListFromArray(strUserArray() As String, lngItemCnt As Long)

'Dim cRow As Integer
'Dim recCount As Integer
Dim tempitem As listitem
'Dim itemStr As String
Dim i As Long

On Error GoTo FillUserListFromArray_ERROR

    'lvUserSource.listItems.Clear
    lvUserTarget.listItems.Clear
    
    'If m_UserRecSet.EOF And m_UserRecSet.BOF Then
        'Exit Sub
    'End If
   
    'm_UserRecSet.MoveFirst
    
    'With lvUserSource
    With lvUserTarget
    
        'Do While Not m_UserRecSet.EOF
        For i = 0 To lngItemCnt - 1
            If i = 0 Then
                strUserArray(i) = Right(strUserArray(i), Len(Trim(strUserArray(i))) - 1)
            End If
            Set tempitem = .listItems.Add(, , Trim(strUserArray(i)))
            'tempitem.SubItems(1) = Trim(m_UserRecSet!ID)
            'm_UserRecSet.MoveNext
    
        'Loop
        Next i
    
    End With
    
Exit Sub
    
FillUserListFromArray_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "frmReportWizard|FillUserListFromArray"
    
End Sub

Public Sub FillUserListIDsFromArray(strUsersIDArray() As String)

Dim i As Integer
Dim tempitem As listitem

    i = 1
    
    For Each tempitem In lvUserTarget.listItems
    
        Set tempitem = lvUserTarget.listItems(i)

        If i = 1 Then
            strUsersIDArray(i - 1) = Right(strUsersIDArray(i - 1), Len(Trim(strUsersIDArray(i - 1))) - 1)
        End If

        tempitem.SubItems(1) = Trim(strUsersIDArray(i - 1))
        tempitem.Tag = Trim(strUsersIDArray(i - 1))
        
        i = i + 1
        
    Next tempitem
    
End Sub

Public Sub FillDepartmentList()
Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String

On Error GoTo FILLDepartmentLIST_ERROR

    lvDeptSource.listItems.Clear
    LVDeptTarget.listItems.Clear
    
    If m_DepartmentRecSet.EOF And m_DepartmentRecSet.BOF Then
        Exit Sub
    End If
   
    m_DepartmentRecSet.MoveFirst
    
    With lvDeptSource
    
        Do While Not m_DepartmentRecSet.EOF
            '
            ' fill list box
            '
            Set tempitem = .listItems.Add(, , Trim(m_DepartmentRecSet!Description))
            tempitem.SubItems(1) = Trim(m_DepartmentRecSet!Dept_ID)
            m_DepartmentRecSet.MoveNext
    
        Loop
    
    End With
    
Exit Sub
    
FILLDepartmentLIST_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmReportWizard|FillDepartmentList"
    
End Sub
Public Sub FillDeptListFromArray(strDeptArray() As String, lngItemCnt As Long)


Dim tempitem As listitem
Dim i As Long

On Error GoTo FillDepartmentListFromArray_ERROR

    LVDeptTarget.listItems.Clear
        
    With LVDeptTarget
    
        For i = 0 To lngItemCnt - 1
            
            If i = 0 Then
                strDeptArray(i) = Right(strDeptArray(i), Len(Trim(strDeptArray(i))) - 1)
            End If

            Set tempitem = .listItems.Add(, , Trim(strDeptArray(i)))
            
        Next i
    
    End With
    
Exit Sub
    
FillDepartmentListFromArray_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "frmReportWizard|FillDepartmentListFromArray"
    
End Sub
Public Sub FillDeptListIDsFromArray(strDeptIDArray() As String)

Dim i As Integer
Dim tempitem As listitem

    i = 1
    
    For Each tempitem In LVDeptTarget.listItems
    
        Set tempitem = LVDeptTarget.listItems(i)

        If i = 1 Then
            strDeptIDArray(i - 1) = Right(strDeptIDArray(i - 1), Len(Trim(strDeptIDArray(i - 1))) - 1)
        End If

        tempitem.SubItems(1) = Trim(strDeptIDArray(i - 1))
        tempitem.Tag = Trim(strDeptIDArray(i - 1))
        
        i = i + 1
        
    Next tempitem
    
End Sub

Public Sub FillPayCodeList()

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String

On Error GoTo FILLDepartmentLIST_ERROR

    lvPayCodeSource.listItems.Clear
    lvPayCodeTarget.listItems.Clear
    
    If m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF Then
        Exit Sub
    End If
   
    m_PayCodeRecSet.MoveFirst
    
    With lvPayCodeSource
    
        Do While Not m_PayCodeRecSet.EOF
            '
            ' fill list box
            '
            Set tempitem = .listItems.Add(, , Trim(m_PayCodeRecSet!Description))
            tempitem.SubItems(1) = Trim(m_PayCodeRecSet!paycode)
            m_PayCodeRecSet.MoveNext
    
        Loop
    
    End With
    
Exit Sub
    
FILLDepartmentLIST_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "frmReportWizard|FillPaycodeList"
    
End Sub
Public Sub FillPayCodeListFromArray(strPayCodeArray() As String, lngItemCnt As Long)

'Dim cRow As Integer
'Dim recCount As Integer
Dim tempitem As listitem
'Dim itemStr As String
Dim i As Long

On Error GoTo FillPayCodeListFromArray_ERROR

    'lvPayCodeSource.listItems.Clear
    lvPayCodeTarget.listItems.Clear
    
    'If m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF Then
        'Exit Sub
    'End If
   
    'm_PayCodeRecSet.MoveFirst
    
    'With lvPayCodeSource
    With lvPayCodeTarget
    
        'Do While Not m_PayCodeRecSet.EOF
        For i = 0 To lngItemCnt - 1
            If i = 0 Then
                strPayCodeArray(i) = Right(strPayCodeArray(i), Len(Trim(strPayCodeArray(i))) - 1)
            End If
            Set tempitem = .listItems.Add(, , Trim(strPayCodeArray(i)))
            'tempitem.SubItems(1) = Trim(m_PayCodeRecSet!paycode)
            'm_PayCodeRecSet.MoveNext
    
        'Loop
        Next i
    
    End With
    
Exit Sub
    
FillPayCodeListFromArray_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "frmReportWizard|FillPayCodeListFromArray"
    
End Sub

Public Sub FillPayCodeListIDsFromArray(strPayCodeIDArray() As String)

Dim i As Integer
Dim tempitem As listitem

    i = 1
    
    For Each tempitem In lvPayCodeTarget.listItems
    
        Set tempitem = lvPayCodeTarget.listItems(i)
        
        If i = 1 Then
            strPayCodeIDArray(i - 1) = Right(strPayCodeIDArray(i - 1), Len(Trim(strPayCodeIDArray(i - 1))) - 1)
        End If

        tempitem.SubItems(1) = Trim(strPayCodeIDArray(i - 1))
        tempitem.Tag = Trim(strPayCodeIDArray(i - 1))
        
        i = i + 1
        
    Next tempitem
    
End Sub

Public Sub FillLateMinTextFromArray(strLateMinArray() As String)

    strLateMinArray(0) = Right(strLateMinArray(0), Len(Trim(strLateMinArray(0))) - 1)
    mskLateMin = Trim(strLateMinArray(0))
    
End Sub

Public Sub FillPointTextFromArray(strPointArray() As String)

    strPointArray(0) = Right(strPointArray(0), Len(Trim(strPointArray(0))) - 1)
    mskLowerPointBound = Format(Val(strPointArray(0)), "00.0")
    strPointArray(1) = Right(strPointArray(1), Len(Trim(strPointArray(1))))
    mskUpperPointBound = Format(Val(strPointArray(1)), "00.0")
    
End Sub

Public Sub FillUpperPointTextFromArray(strUpperPointArray() As String)

    strUpperPointArray(0) = Right(strUpperPointArray(0), Len(Trim(strUpperPointArray(0))) - 1)
    mskUpperPointBound = Trim(strUpperPointArray(0))
    
End Sub

Public Sub FillDateTextFromArray(strDateArray() As String)

    m_Date = Right(strDateArray(0), Len(Trim(strDateArray(0))) - 1)
    
End Sub

Public Sub CalcStartDateFromStartDateDiff(strDateRangeArray() As String)

Dim iStartDateDiff As Integer

    iStartDateDiff = Right(strDateRangeArray(0), Len(Trim(strDateRangeArray(0))) - 1)
    
    m_StartDate = Format(DateAdd("d", Date, iStartDateDiff), "mm/dd/yyyy")
    ucDatePicker1.StartDate = m_StartDate
    
End Sub

Public Sub CalcEndDateFromRangeDuration(strDateRangeArray() As String)

Dim iRangeDuration As Integer

    iRangeDuration = Trim(strDateRangeArray(1))
    
    m_EndDate = Format(DateAdd("d", iRangeDuration, m_StartDate), "mm/dd/yyyy")
    ucDatePicker1.EndDate = m_EndDate
    
End Sub

Public Sub FillDateRangeFromPayPeriodArray(strDateRangeArray() As String)

Dim iPayPeriodID As Integer
Dim iRelPayPeriod As Long

    iPayPeriodID = Right(strDateRangeArray(0), Len(Trim(strDateRangeArray(0))) - 1)
    iRelPayPeriod = Trim(strDateRangeArray(1))
    
    ucDatePicker1.PayPeriodID = iPayPeriodID
    ucDatePicker1.RelPayPeriod = iRelPayPeriod
    ucDatePicker1.CalculateDates
    
End Sub

Public Sub FillDateRangeTextFromArray(strDateRangeArray() As String)

    m_StartDate = Right(strDateRangeArray(0), Len(Trim(strDateRangeArray(0))) - 1)
    m_EndDate = Trim(strDateRangeArray(1))
    
End Sub

Public Sub FillReportList()
Dim i As Integer
Dim strFileName As String

On Error GoTo LocalErr:

    lstReports.Clear

    i = 0

    strPath = App.path & "\Reports"
    If Right(Trim(strPath), 1) = "\" Then strPath = Left(strPath, (Len(Trim(strPath)) - 1))
    strFileName = dir((strPath & "\*.rpd"))
        Do While strFileName <> ""   ' Start the loop.
            If (UCase$(strFileName) <> "TEMPLATE.RPD") Then
                i = i + 1
                ReDim Preserve grptMatrix(1 To 17, i)
                If UCase$(strFileName) <> "TEMPLATE.RPD" Then
                    strFileName = strPath & "\" & strFileName
                    grptMatrix(1, i) = INIGetSettingString("Crystal Report Definition", "FileName", strFileName)
                    grptMatrix(2, i) = INIGetSettingString("Crystal Report Definition", "Description", strFileName)
                    grptMatrix(3, i) = INIGetSettingString("Crystal Report Definition", "DSN", strFileName, "")
                    grptMatrix(4, i) = INIGetSettingString("DESTINATIONS", "Viewable", strFileName, "1")
                    grptMatrix(5, i) = INIGetSettingString("DESTINATIONS", "Printable", strFileName, "1")
                    grptMatrix(6, i) = INIGetSettingString("DESTINATIONS", "Mailable", strFileName, "1")
                    grptMatrix(7, i) = INIGetSettingString("Crystal Report Definition", "ShortName", strFileName, "")
                    grptMatrix(8, i) = INIGetSettingString("Prompt For", "Date", strFileName, "0")
                    grptMatrix(9, i) = INIGetSettingString("Prompt For", "Employee", strFileName, "0")
                    grptMatrix(10, i) = INIGetSettingString("Prompt For", "DateRange", strFileName, "0")
                    grptMatrix(11, i) = INIGetSettingString("Prompt For", "Department", strFileName, "0")
                    grptMatrix(12, i) = INIGetSettingString("Prompt For", "Users", strFileName, "0")
                    grptMatrix(13, i) = INIGetSettingString("Prompt For", "DocumentID", strFileName, "0")
                    grptMatrix(14, i) = INIGetSettingString("Prompt For", "Summary", strFileName, "0")
                    grptMatrix(15, i) = INIGetSettingString("Prompt For", "LateMin", strFileName, "0")
                    grptMatrix(16, i) = INIGetSettingString("Prompt For", "PayCode", strFileName, "0")
                    grptMatrix(17, i) = INIGetSettingString("Prompt For", "Point", strFileName, "0")
                    
                End If
            End If
            strFileName = dir
        Loop
        
        SortReports
       
        ' no report definition files found.
        If i = 0 Then
            ReDim Preserve grptMatrix(1 To 7, 1)
            grptMatrix(1, 1) = "NA"
            grptMatrix(2, 1) = "No Reports are currently defined."
            grptMatrix(3, 1) = ""
            grptMatrix(4, 1) = 0
            grptMatrix(5, 1) = 0
            grptMatrix(6, 1) = 0
            grptMatrix(7, 1) = ""
        End If
    
    ' Fill Report types
    For i = 1 To UBound(grptMatrix(), 2)
        lstReports.AddItem grptMatrix(2, i)
        lstReports.ItemData(lstReports.NewIndex) = i
        If grptMatrix(1, i) = "NA" Then
            lstReports.Enabled = False
        End If
    Next 'i
    
Exit Sub

LocalErr:
    
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmReportWizard|FillReportList"

End Sub
Public Sub FillSummaryPanel()
Dim tempitem As listitem
Dim tempitem2 As listitem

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
    
    m_StartDate = ucDatePicker1.StartDate
    m_EndDate = ucDatePicker1.EndDate

    txtSumStartdate.Text = m_StartDate
    
    If grptMatrix(8, lstReports.ItemData(lstReports.ListIndex)) Then 'Single Date.
        txtSumStopdate.Text = ""
    Else
        txtSumStopdate.Text = m_EndDate
    End If

End Sub

Public Sub ClearLists()

    LVDeptSummary.listItems.Clear
    LVCardSummary.listItems.Clear
    LVDeptTarget.listItems.Clear
    LVCardTarget.listItems.Clear
    
End Sub

Public Function PopComboBoxTwoFields(strSQL As String, CmbCtrl As ComboBox) As Boolean

Dim intI As Integer
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String
Dim tempStr As String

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
        'temp = colId.item(intI)
    rsParam.MoveNext
Next

PopComboBoxTwoFields = True
rsParam.Close

End Function
Public Function PopComboBoxOneField(strSQL As String, CmbCtrl As ComboBox) As Boolean

Dim intI As Integer
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String
Dim tempStr As String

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
        'temp = colId.item(intI)
    rsParam.MoveNext
Next

Debug.Print m_colValueId.item(1)

PopComboBoxOneField = True
rsParam.Close

End Function

Public Property Get BadgeWhereClause() As String

    BadgeWhereClause = m_BadgeWhereClause
    
End Property

Public Property Get WhereClause() As Variant

    WhereClause = m_WhereClause
    
End Property

Public Property Let sValue(ByVal vNewValue As Variant)

    m_sValue = vNewValue
    
End Property

Public Property Get StartDate() As Variant

    StartDate = m_StartDate
    
End Property

Public Property Get EndDate() As Variant

    EndDate = m_EndDate
    
End Property

Public Property Get Departments() As Variant

    Departments = m_DepartmentID
    
End Property

Public Property Get Employees() As Variant

    Employees = m_EmployeeID
    
End Property

Public Property Get Users() As Variant

    Users = m_UserID
    
End Property
Public Property Get PayCodes() As Variant

    PayCodes = m_PayCodeID
    
End Property
Public Property Get PointsBadgeNos() As Variant

    PointsBadgeNos = m_PointsBadgeNo
    
End Property

Public Property Get LateMin() As Variant

    LateMin = m_LateMin
    
End Property
Public Property Get LowerPointBound() As Variant

    LowerPointBound = m_LowerPointBound
    
End Property
Public Property Get UpperPointBound() As Variant

    UpperPointBound = m_UpperPointBound
    
End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DepartmentRecSet = vNewValue

End Property

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue

End Property

Public Property Let PayPeriodTypeRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodTypeRecSet = vNewValue

End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property
Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue

End Property
Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property

Public Property Get rptMatrix() As Variant

    rptMatrix = grptMatrix
    
End Property

Public Sub HideFrames()

fraReport.Visible = False
'fraEmployee.Visible = False
FraPayCode.Visible = False
fraLateMin.Visible = False
frEmployee.Visible = False
frSummary.Visible = False
fraDepartment.Visible = False
ucDatePicker1.Visible = False
fraFinished.Visible = False
fraUser.Visible = False
fraNamedReports.Visible = False
fraPointRange.Visible = False

cmdDelete.Visible = False

End Sub

Public Sub CheckForListBoxesNeeded()

Dim tempitem As listitem
Dim intI As Integer

    If grptMatrix(12, lstReports.ItemData(lstReports.ListIndex)) Then 'Users. tkr
    
        ReDim m_UserID(lvUserTarget.listItems.Count - 1)
        For Each tempitem In lvUserTarget.listItems
        
            m_UserID(intI) = tempitem.SubItems(1)
            intI = intI + 1
                
        Next tempitem
        
    End If
    
    intI = 0
    If grptMatrix(11, lstReports.ItemData(lstReports.ListIndex)) Then 'Department. tkr
    
        ReDim m_DepartmentID(LVDeptTarget.listItems.Count - 1)
        For Each tempitem In LVDeptTarget.listItems
        
            m_DepartmentID(intI) = tempitem.SubItems(1)
            intI = intI + 1
                
        Next tempitem
        
    End If

    intI = 0
    If grptMatrix(16, lstReports.ItemData(lstReports.ListIndex)) Then 'Pay Code.
    
        ReDim m_PayCodeID(lvPayCodeTarget.listItems.Count - 1)
        For Each tempitem In lvPayCodeTarget.listItems
        
            m_PayCodeID(intI) = tempitem.SubItems(1)
            intI = intI + 1
                
        Next tempitem
        
    End If

    intI = 0
    If grptMatrix(9, lstReports.ItemData(lstReports.ListIndex)) Then 'Employees
    
        ReDim m_EmployeeID(LVCardTarget.listItems.Count - 1)
        For Each tempitem In LVCardTarget.listItems 'Cycle through listbox and put id's in the array. tkr
        
            m_EmployeeID(intI) = tempitem.SubItems(1)
            intI = intI + 1
                
        Next tempitem
        
    End If

End Sub

Public Sub FillPointArray()

Dim tempitem As listitem
Dim BadgeWhereClause As String
Dim intI As Integer
Dim i As Integer
Dim sSql As String
Dim BadgePointRecSet As ADODB.Recordset
Dim LowerPointBound As Single
Dim UpperPointBound As Single

On Error GoTo FillPointCollection_ERROR

    If LVCardTarget.listItems.Count <> 0 Then

        BadgeWhereClause = "("
    
        For i = 1 To LVCardTarget.listItems.Count
            BadgeWhereClause = BadgeWhereClause + " d.Badge ='" + Trim(LVCardTarget.listItems(i).SubItems(1)) + "'"
            If i = LVCardTarget.listItems.Count Then Exit For
            BadgeWhereClause = BadgeWhereClause + " OR "
        Next i
    
        BadgeWhereClause = BadgeWhereClause + ")"
    
    Else
    
        BadgeWhereClause = ""
    
    End If

    If Right(mskLowerPointBound, 3) = "_._" Then
        LowerPointBound = Val(Mid(Trim(mskLowerPointBound.Text), 1, 1))
    ElseIf Right(mskLowerPointBound, 2) = "._" Then
        LowerPointBound = Val(Mid(Trim(mskLowerPointBound.Text), 1, 2))
    Else
        LowerPointBound = Val(mskLowerPointBound.Text)
    End If
    
    If Right(mskUpperPointBound, 3) = "_._" Then
        UpperPointBound = Val(Mid(Trim(mskUpperPointBound.Text), 1, 1))
    ElseIf Right(mskUpperPointBound, 2) = "._" Then
        UpperPointBound = Val(Mid(Trim(mskUpperPointBound.Text), 1, 2))
    Else
        UpperPointBound = Val(mskUpperPointBound.Text)
    End If
    
    m_StartDate = ucDatePicker1.StartDate
    m_EndDate = ucDatePicker1.EndDate

    sSql = " Select d.Badge, SUM(a.Points) AS Expr1 From DAY_HOUR_EMPLOYEE d inner join"
    sSql = sSql & " ATTENDANCECODE a ON d.att_code = a.id and " & BadgeWhereClause & ""
    sSql = sSql & " and d.pay_date >= '" & Format(m_StartDate, "yyyy/mm/dd") & "'"
    sSql = sSql & " and d.pay_date <= '" & Format(m_EndDate, "yyyy/mm/dd") & "'"
    sSql = sSql & " Group By d.badge Having"
    sSql = sSql & " Sum(a.points) >= " & LowerPointBound & ""
    sSql = sSql & " And Sum(a.points) <= " & UpperPointBound & ""

    Set BadgePointRecSet = New ADODB.Recordset
    
    BadgePointRecSet.CursorLocation = adUseClient
    BadgePointRecSet.LockType = adLockReadOnly
    BadgePointRecSet.CursorType = adOpenStatic

    BadgePointRecSet.Open sSql, gApp.Database.ADOConnection
    
    ReDim m_PointsBadgeNo(BadgePointRecSet.RecordCount)

    If Not (BadgePointRecSet.BOF And BadgePointRecSet.EOF) Then
    
        BadgePointRecSet.MoveFirst
        
        Do While Not BadgePointRecSet.EOF

            m_PointsBadgeNo(intI) = Trim(BadgePointRecSet!badge)
            intI = intI + 1
                
            BadgePointRecSet.MoveNext
            
        Loop
        
    End If


Exit Sub
    
FillPointCollection_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "frmReportWizard|FillPointCollection"

End Sub

Private Sub mskUpperPointBound_GotFocus()

    mskUpperPointBound.SelStart = 0
    mskUpperPointBound.SelLength = Len(Trim(mskUpperPointBound.Text))
    
End Sub

Private Sub mskLowerPointBound_GotFocus()

    mskLowerPointBound.SelStart = 0
    mskLowerPointBound.SelLength = Len(Trim(mskLowerPointBound.Text))
    
End Sub

Private Sub PreProcessCalls()

    

    Select Case grptMatrix(1, lstReports.ItemData(lstReports.ListIndex))
    
        Case "tv_attend_perfect.rpt", "tv_attend_points_detail.rpt", _
             "tv_attend_points_sum.rpt"
             
             FillPointArray
             
        Case "tle_at_work_sunday.rpt"
        
            BuildSundayDHE m_StartDate, m_EndDate
            
        Case "tle_vacation_pc.rpt"
        
            BuildPTOOpenBal
            
        Case "PTOSummary.rpt"
        
            BuildPTOSummary

             
    End Select
    
    
    
End Sub

Public Sub SortReports()
Dim temp(17) As String
Dim i As Integer
Dim j As Integer
Dim k As Integer

    For i = 1 To UBound(grptMatrix(), 2)
        For j = 1 To UBound(grptMatrix(), 2) - i
        
            If grptMatrix(2, j + 1) < grptMatrix(2, j) Then
            
                For k = 1 To 17
                    temp(k) = grptMatrix(k, j)
                Next k
                
                For k = 1 To 17
                    grptMatrix(k, j) = grptMatrix(k, j + 1)
                Next k
                
                For k = 1 To 17
                    grptMatrix(k, j + 1) = temp(k)
                Next k
                
            End If
                
        Next j
    
    Next i


End Sub


Public Sub BuildSundayDHE(StartDate As String, EndDate As String)
Dim Count As Integer
Dim NextSun As String
Dim FirstSun  As String
Dim iStartDay As Integer
Dim SunDayDates As Collection
Dim m_TempRecSet As ADODB.Recordset
Dim sSql As String
Dim i As Integer
Dim sunwhereclause As String

    On Error GoTo GetSundayDates_ERROR
    
    Count = 0
    iStartDay = Weekday(StartDate)
    
    sSql = "Delete SundayDHE"
    gApp.Database.ADOConnection.Execute sSql
    
    Set SunDayDates = New Collection

    If iStartDay = 1 Then
        FirstSun = StartDate
    Else
        FirstSun = Format(DateAdd("d", 8 - iStartDay, StartDate), "yyyy/mm/dd")
    End If
    
    If FirstSun > Format(EndDate, "yyyy/mm/dd") Then
        Exit Sub
    End If
    
    NextSun = FirstSun
    
    SunDayDates.Add Format(DateAdd("d", 7, NextSun), "yyyy/mm/dd")
    
    Do While NextSun < Format(EndDate, "yyyy/mm/dd")
        NextSun = Format(DateAdd("d", 7, NextSun), "yyyy/mm/dd")
        SunDayDates.Add NextSun
    Loop
    
    For i = 1 To SunDayDates.Count
        sunwhereclause = sunwhereclause & " Pay_date='" & CStr(SunDayDates.item(i)) & "' "
        
        If i <> SunDayDates.Count Then
            sunwhereclause = sunwhereclause & " or "
        End If
        
    Next i
    
    sSql = "Select * from day_hour_employee where (" & sunwhereclause & ") and pay_hours<>0"
    
    Set m_TempRecSet = New ADODB.Recordset
    m_TempRecSet.CursorLocation = adUseClient
    m_TempRecSet.CursorType = adOpenKeyset
    m_TempRecSet.LockType = adLockOptimistic
    
    m_TempRecSet.Open sSql, gApp.Database.ADOConnection
    
    For i = 1 To m_TempRecSet.RecordCount
        
        m_TempRecSet.Move i - 1, 1
        
        sSql = "Insert Into SundayDHE values('" & m_TempRecSet!badge & "'," & m_TempRecSet!Pay_Hours & ",'" & m_TempRecSet!paycode & "','" & m_TempRecSet!Pay_Date & "')"
        gApp.Database.ADOConnection.Execute sSql
        
    Next i
    
    Exit Sub
    
GetSundayDates_ERROR:

  gApp.ErrorHandler.HandleError Err, Error, "GetSundayDates"
            
End Sub

Public Sub BuildPTOOpenBal()
Dim startDay As String
Dim m_TempRecSet As ADODB.Recordset
Dim sSql As String
Dim i As Integer
Dim remaining As Integer

    On Error GoTo BuildPTOOpenBal_ERROR
    
    sSql = "Delete  OpenPTO"
    gApp.Database.ADOConnection.Execute sSql
    
    startDay = Format(DateAdd("d", -45, Date), "yyyy/mm/dd")

    sSql = "Select badge,sum(dhe.Pay_hours) PTO from day_hour_employee dhe,paycode p where dhe.paycode=p.paycode and p.Vacation=1 and payroll_processed=0 and pay_date>'" & startDay & "' group by badge"
    
    Set m_TempRecSet = New ADODB.Recordset
    m_TempRecSet.CursorLocation = adUseClient
    m_TempRecSet.CursorType = adOpenKeyset
    m_TempRecSet.LockType = adLockOptimistic
    
    m_TempRecSet.Open sSql, gApp.Database.ADOConnection
    
    For i = 1 To m_EmployeeRecSet.RecordCount
        
        m_EmployeeRecSet.Move i - 1, 1
        
        m_TempRecSet.Find "badge='" & m_EmployeeRecSet!badge & "'", 0, adSearchForward, 1
        
        If m_TempRecSet.EOF Then
            remaining = m_EmployeeRecSet!Vacation
        Else
            remaining = m_EmployeeRecSet!Vacation - m_TempRecSet!pto
        End If
        
        sSql = "Insert Into OpenPTO values('" & m_EmployeeRecSet!badge & "'," & remaining & ",1)"
        gApp.Database.ADOConnection.Execute sSql
        
    Next i
    
    sSql = "Select badge,sum(dhe.Pay_hours) PTO from day_hour_employee dhe,paycode p where dhe.paycode=p.paycode and p.Sick=1 and payroll_processed=0 and pay_date>'" & startDay & "' group by badge"
    
    Set m_TempRecSet = New ADODB.Recordset
    m_TempRecSet.CursorLocation = adUseClient
    m_TempRecSet.CursorType = adOpenKeyset
    m_TempRecSet.LockType = adLockOptimistic
    
    m_TempRecSet.Open sSql, gApp.Database.ADOConnection
    
    For i = 1 To m_EmployeeRecSet.RecordCount
        
        m_EmployeeRecSet.Move i - 1, 1
        
        m_TempRecSet.Find "badge='" & m_EmployeeRecSet!badge & "'", 0, adSearchForward, 1
        
        If m_TempRecSet.EOF Then
            remaining = m_EmployeeRecSet!Sick
        Else
            remaining = m_EmployeeRecSet!Sick - m_TempRecSet!pto
        End If
        
        sSql = "Insert Into OpenPTO values('" & m_EmployeeRecSet!badge & "'," & remaining & ",2)"
        gApp.Database.ADOConnection.Execute sSql
        
    Next i
    
    sSql = "Select badge,sum(dhe.Pay_hours) PTO from day_hour_employee dhe,paycode p where dhe.paycode=p.paycode and p.Personal=1 and payroll_processed=0 and pay_date>'" & startDay & "' group by badge"
    
    Set m_TempRecSet = New ADODB.Recordset
    m_TempRecSet.CursorLocation = adUseClient
    m_TempRecSet.CursorType = adOpenKeyset
    m_TempRecSet.LockType = adLockOptimistic
    
    m_TempRecSet.Open sSql, gApp.Database.ADOConnection
    
    For i = 1 To m_EmployeeRecSet.RecordCount
        
        m_EmployeeRecSet.Move i - 1, 1

        m_TempRecSet.Find "badge='" & m_EmployeeRecSet!badge & "'", 0, adSearchForward, 1
        
        If m_TempRecSet.EOF Then
            remaining = m_EmployeeRecSet!Personal
        Else
            remaining = m_EmployeeRecSet!Personal - m_TempRecSet!pto
        End If
        
        sSql = "Insert Into OpenPTO values('" & m_EmployeeRecSet!badge & "'," & remaining & ",3)"
        gApp.Database.ADOConnection.Execute sSql
        
    Next i
    
    
    Exit Sub
    
BuildPTOOpenBal_ERROR:

    gApp.ErrorHandler.HandleError Err, Error, "BuildPTOOpenBal"

End Sub

Public Sub BuildPTOSummary()
Dim YTDVacHours As Integer
Dim YTDSickHours As Integer
Dim YTDPerHours As Integer
Dim OpenVacHours As Integer
Dim OpenSickHours As Integer
Dim OpenPerHours As Integer
Dim StartVacHours As Integer
Dim StartSickHours As Integer
Dim StartPerHours As Integer
Dim HolidayRecSet As ADODB.Recordset
Dim sSql As String
Dim i As Long
Dim badge As String
Dim stQuery As ADODB.Command
Dim param As ADODB.Parameter
Dim Vacparam As ADODB.Parameter
Dim Perparam As ADODB.Parameter
Dim Sickparam As ADODB.Parameter
Dim HolidayHours As Long

    On Error GoTo BuildPTOSummary_ERROR
    
    gApp.Database.ADOConnection.Execute "Delete from PTOSummary"

    Set HolidayRecSet = Nothing
    Set HolidayRecSet = New ADODB.Recordset
    
    HolidayRecSet.CursorLocation = adUseClient
    HolidayRecSet.LockType = adLockOptimistic
    HolidayRecSet.CursorType = adOpenKeyset
    
    sSql = "select e.badge,sum(pay_hours) HolidayHours,Vacation,Sick,Personal from employee e ,day_hour_employee dhe where e.badge*=dhe.badge and (dhe.paycode='920' or dhe.paycode='PH') group by e.badge,e.vacation,e.sick,e.personal"
    HolidayRecSet.Open sSql, gApp.Database.ADOConnection

    For i = 1 To HolidayRecSet.RecordCount
        
        HolidayRecSet.Move i - 1, 1
        badge = HolidayRecSet!badge
                
        '
        ' get YTD hours
        '
        Set stQuery = New ADODB.Command
        stQuery.ActiveConnection = gApp.Database.ADOConnection
        
        
        stQuery.CommandText = "GetYTDHours"
        stQuery.CommandType = adCmdStoredProc
                
        Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 9)
        param.Value = badge
        stQuery.Parameters.Append param
        
        Set param = stQuery.CreateParameter("BeginDate", adChar, adParamInput, 10)
        param.Value = CStr(DatePart("yyyy", Date) - 1) & "/12/31"
        stQuery.Parameters.Append param
        
        
        Set Vacparam = stQuery.CreateParameter("VHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Vacparam
        
        Set Perparam = stQuery.CreateParameter("PHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Perparam
        
        Set Sickparam = stQuery.CreateParameter("SHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Sickparam
        
        stQuery.Execute
        
        YTDVacHours = Vacparam
        YTDSickHours = Sickparam
        YTDPerHours = Perparam
        
        Set stQuery = New ADODB.Command
        stQuery.ActiveConnection = gApp.Database.ADOConnection
        
        stQuery.CommandText = "GetUnprocessedHours"
        stQuery.CommandType = adCmdStoredProc
                
        Set param = stQuery.CreateParameter("Badge", adChar, adParamInput, 9)
        param.Value = badge
        stQuery.Parameters.Append param
        
        Set param = stQuery.CreateParameter("BeginDate", adChar, adParamInput, 10)
        param.Value = Format(DateAdd("d", -40, Date$), "yyyy/mm/dd")
        stQuery.Parameters.Append param
        
        Set Vacparam = stQuery.CreateParameter("VHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Vacparam
        
        Set Perparam = stQuery.CreateParameter("PHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Perparam
        
        Set Sickparam = stQuery.CreateParameter("SHourSum", adInteger, adParamOutput, 4)
        stQuery.Parameters.Append Sickparam
        
        stQuery.Execute
        
        OpenVacHours = Vacparam
        OpenSickHours = Sickparam
        OpenPerHours = Perparam
        
        StartVacHours = YTDVacHours + HolidayRecSet!Vacation
        StartSickHours = YTDSickHours + HolidayRecSet!Sick
        StartPerHours = YTDPerHours + HolidayRecSet!Personal
        
        If IsNull(HolidayRecSet!HolidayHours) Then
            HolidayHours = 0
        Else
            HolidayHours = HolidayRecSet!HolidayHours
        End If
        
        sSql = "Insert Into PTOSummary values('Vacation','" & badge & "'," & StartVacHours & "," & YTDVacHours & "," & OpenVacHours & "," & HolidayRecSet!Vacation - OpenVacHours & ")"
        gApp.Database.ADOConnection.Execute sSql
        
        sSql = "Insert Into PTOSummary values('Sick','" & badge & "'," & StartSickHours & "," & YTDSickHours & "," & OpenSickHours & "," & HolidayRecSet!Sick - OpenSickHours & ")"
        gApp.Database.ADOConnection.Execute sSql
        
        sSql = "Insert Into PTOSummary values('Personal','" & badge & "'," & StartPerHours & "," & YTDPerHours & "," & OpenPerHours & "," & HolidayRecSet!Personal - OpenPerHours & ")"
        gApp.Database.ADOConnection.Execute sSql
        
        sSql = "Insert Into PTOSummary values('Holiday','" & badge & "',4500," & YTDPerHours & ",0," & 4500 - HolidayHours & ")"
        gApp.Database.ADOConnection.Execute sSql
        
    Next i
    
    Exit Sub
    
BuildPTOSummary_ERROR:

    gApp.ErrorHandler.HandleError Err, Error, "BuildPTOSummary"

End Sub
