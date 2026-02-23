VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmTimeRule 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Rulesets Parameters"
   ClientHeight    =   6720
   ClientLeft      =   3420
   ClientTop       =   2790
   ClientWidth     =   10740
   Icon            =   "frmTimeRule.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6720
   ScaleWidth      =   10740
   ShowInTaskbar   =   0   'False
   Begin TabDlg.SSTab SSTab1 
      Height          =   5895
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10398
      _Version        =   393216
      Tabs            =   11
      Tab             =   10
      TabsPerRow      =   4
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   "General"
      TabPicture(0)   =   "frmTimeRule.frx":030A
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Overtime"
      TabPicture(1)   =   "frmTimeRule.frx":0326
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame2"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Holidays"
      TabPicture(2)   =   "frmTimeRule.frx":0342
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Rounding"
      TabPicture(3)   =   "frmTimeRule.frx":035E
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame4"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "Time Card Config."
      TabPicture(4)   =   "frmTimeRule.frx":037A
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Frame6"
      Tab(4).ControlCount=   1
      TabCaption(5)   =   "Auto Lunch/Paid Break"
      TabPicture(5)   =   "frmTimeRule.frx":0396
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Frame10"
      Tab(5).Control(1)=   "Frame14"
      Tab(5).ControlCount=   2
      TabCaption(6)   =   "Vacation Accrual"
      TabPicture(6)   =   "frmTimeRule.frx":03B2
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "Frame7"
      Tab(6).ControlCount=   1
      TabCaption(7)   =   "Sick Accrual"
      TabPicture(7)   =   "frmTimeRule.frx":03CE
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "Frame8"
      Tab(7).ControlCount=   1
      TabCaption(8)   =   "Personal Accrual"
      TabPicture(8)   =   "frmTimeRule.frx":03EA
      Tab(8).ControlEnabled=   0   'False
      Tab(8).Control(0)=   "Frame11"
      Tab(8).ControlCount=   1
      TabCaption(9)   =   "Pay Code Rates"
      TabPicture(9)   =   "frmTimeRule.frx":0406
      Tab(9).ControlEnabled=   0   'False
      Tab(9).Control(0)=   "Frame12"
      Tab(9).ControlCount=   1
      TabCaption(10)  =   "Attend. Point Eval."
      TabPicture(10)  =   "frmTimeRule.frx":0422
      Tab(10).ControlEnabled=   -1  'True
      Tab(10).Control(0)=   "Frame13"
      Tab(10).Control(0).Enabled=   0   'False
      Tab(10).ControlCount=   1
      Begin VB.Frame Frame14 
         Caption         =   "Paid Break"
         Height          =   1692
         Left            =   -74640
         TabIndex        =   94
         Top             =   3360
         Width           =   5052
         Begin VB.TextBox txtPaidBreakDescript 
            Height          =   285
            Left            =   2640
            TabIndex        =   98
            Top             =   840
            Width           =   2175
         End
         Begin MSMask.MaskEdBox MskPaidBreak 
            Height          =   255
            Left            =   2640
            TabIndex        =   95
            Top             =   480
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Paid Break Description:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   372
            Index           =   18
            Left            =   120
            TabIndex        =   97
            Top             =   840
            Width           =   2172
         End
         Begin VB.Label Label2 
            Caption         =   "Maximum Hours for Paid Break:"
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
            TabIndex        =   96
            Top             =   480
            Width           =   2775
         End
      End
      Begin VB.Frame Frame13 
         Height          =   2175
         Left            =   360
         TabIndex        =   90
         Top             =   1080
         Width           =   6015
         Begin VB.TextBox txtDaySpan 
            Height          =   375
            Left            =   4440
            MaxLength       =   4
            TabIndex        =   92
            Top             =   1080
            Width           =   975
         End
         Begin VB.CheckBox ChkEnableAutoPointEval 
            Alignment       =   1  'Right Justify
            Caption         =   "Enable Auto Attendance Evaluation:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   960
            TabIndex        =   91
            Top             =   480
            Width           =   3615
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Attendance Time Duration (in Days):"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   17
            Left            =   480
            TabIndex        =   93
            Top             =   1200
            Width           =   3615
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "Pay Code Rates"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4695
         Left            =   -74760
         TabIndex        =   77
         Top             =   1140
         Width           =   9135
         Begin FPSpread.vaSpread sprPayCodeRate 
            Height          =   3615
            Left            =   1320
            TabIndex        =   78
            Top             =   600
            Width           =   6615
            _Version        =   196608
            _ExtentX        =   11668
            _ExtentY        =   6376
            _StockProps     =   64
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   3
            MaxRows         =   1
            ScrollBars      =   2
            SpreadDesigner  =   "frmTimeRule.frx":043E
            VisibleCols     =   1
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "Personal Accrual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4695
         Left            =   -74760
         TabIndex        =   70
         Top             =   1140
         Width           =   9855
         Begin VB.CommandButton cmdDelete 
            Caption         =   "&Delete"
            Height          =   375
            Index           =   2
            Left            =   7920
            TabIndex        =   76
            Top             =   4080
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "&Add"
            Height          =   375
            Index           =   2
            Left            =   6480
            TabIndex        =   74
            Top             =   4080
            Width           =   1335
         End
         Begin FPSpread.vaSpread sprPersonal 
            Height          =   3375
            Left            =   240
            TabIndex        =   80
            Top             =   480
            Width           =   9375
            _Version        =   196608
            _ExtentX        =   16536
            _ExtentY        =   5953
            _StockProps     =   64
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   6
            MaxRows         =   1
            ScrollBars      =   2
            SpreadDesigner  =   "frmTimeRule.frx":0726
            VisibleCols     =   1
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Sick Accrual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4695
         Left            =   -74760
         TabIndex        =   69
         Top             =   1140
         Width           =   9855
         Begin VB.CommandButton cmdDelete 
            Caption         =   "&Delete"
            Height          =   375
            Index           =   1
            Left            =   7920
            TabIndex        =   75
            Top             =   4080
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "&Add"
            Height          =   375
            Index           =   1
            Left            =   6480
            TabIndex        =   73
            Top             =   4080
            Width           =   1335
         End
         Begin FPSpread.vaSpread sprSick 
            Height          =   3375
            Left            =   240
            TabIndex        =   79
            Top             =   480
            Width           =   9375
            _Version        =   196608
            _ExtentX        =   16536
            _ExtentY        =   5953
            _StockProps     =   64
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   6
            MaxRows         =   1
            ScrollBars      =   2
            SpreadDesigner  =   "frmTimeRule.frx":0AAA
            VisibleCols     =   1
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Vacation Accrual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4695
         Left            =   -74760
         TabIndex        =   67
         Top             =   1140
         Width           =   9855
         Begin VB.CommandButton cmdDelete 
            Caption         =   "&Delete"
            Height          =   375
            Index           =   0
            Left            =   7920
            TabIndex        =   72
            Top             =   4080
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "&Add"
            Height          =   375
            Index           =   0
            Left            =   6480
            TabIndex        =   71
            Top             =   4080
            Width           =   1335
         End
         Begin FPSpread.vaSpread sprVacation 
            Height          =   3375
            Left            =   240
            TabIndex        =   68
            Top             =   480
            Width           =   9375
            _Version        =   196608
            _ExtentX        =   16536
            _ExtentY        =   5953
            _StockProps     =   64
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   6
            MaxRows         =   1
            ScrollBars      =   2
            SpreadDesigner  =   "frmTimeRule.frx":0E2E
            VisibleCols     =   1
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Auto Lunch"
         Height          =   1692
         Left            =   -74640
         TabIndex        =   58
         Top             =   1320
         Width           =   5052
         Begin VB.CheckBox chkAutoLunch 
            Caption         =   "Auto Lunch"
            Height          =   255
            Left            =   480
            TabIndex        =   29
            Top             =   360
            Width           =   1335
         End
         Begin MSMask.MaskEdBox mskAutoLunch 
            Height          =   255
            Left            =   3120
            TabIndex        =   30
            Top             =   720
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin MSMask.MaskEdBox mskMinimumHours 
            Height          =   255
            Left            =   3120
            TabIndex        =   31
            Top             =   1080
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin VB.Label Label28 
            Caption         =   "Minimum Hours for Auto Lunch:"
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
            Left            =   120
            TabIndex        =   60
            Top             =   1080
            Width           =   2775
         End
         Begin VB.Label Label27 
            Caption         =   "Auto Lunch Time:"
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
            Left            =   1320
            TabIndex        =   59
            Top             =   720
            Width           =   1575
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Time Card Configuration"
         Height          =   3975
         Left            =   -74640
         TabIndex        =   49
         Top             =   1260
         Width           =   5175
         Begin FPSpread.vaSpread sprFillWeekdays 
            Height          =   2175
            Left            =   480
            TabIndex        =   26
            Top             =   480
            Width           =   3495
            _Version        =   196608
            _ExtentX        =   6165
            _ExtentY        =   3836
            _StockProps     =   64
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   3
            MaxRows         =   7
            SpreadDesigner  =   "frmTimeRule.frx":11B2
         End
         Begin MSMask.MaskEdBox mskRegularHours 
            Height          =   255
            Left            =   2040
            TabIndex        =   27
            Top             =   2880
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin MSMask.MaskEdBox mskHolidayHours 
            Height          =   255
            Left            =   2040
            TabIndex        =   28
            Top             =   3240
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Holiday Hours:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   5
            Left            =   360
            TabIndex        =   51
            Top             =   3240
            Width           =   1455
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Regular Hours:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   4
            Left            =   360
            TabIndex        =   50
            Top             =   2880
            Width           =   1455
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Rounding"
         Height          =   3375
         Left            =   -74640
         TabIndex        =   47
         Top             =   1380
         Width           =   6135
         Begin VB.CheckBox Check1 
            Caption         =   "Rounding Punches"
            Height          =   375
            Index           =   4
            Left            =   480
            TabIndex        =   22
            Top             =   360
            Width           =   1815
         End
         Begin VB.ComboBox cmbRoundPeriod 
            Height          =   315
            ItemData        =   "frmTimeRule.frx":22BA
            Left            =   2400
            List            =   "frmTimeRule.frx":22CD
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   720
            Width           =   615
         End
         Begin VB.TextBox txtRoundIncrement 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2400
            Locked          =   -1  'True
            MaxLength       =   2
            TabIndex        =   24
            Text            =   "00"
            Top             =   1185
            Width           =   375
         End
         Begin VB.ComboBox cmbUpDown 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmTimeRule.frx":22E4
            Left            =   2400
            List            =   "frmTimeRule.frx":22EE
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   1560
            Width           =   855
         End
         Begin ComCtl2.UpDown udRoundPoint 
            Height          =   285
            Left            =   2760
            TabIndex        =   61
            Top             =   1185
            Width           =   240
            _ExtentX        =   450
            _ExtentY        =   503
            _Version        =   327681
            BuddyControl    =   "txtRoundIncrement"
            BuddyDispid     =   196630
            OrigLeft        =   3000
            OrigTop         =   1080
            OrigRight       =   3240
            OrigBottom      =   1335
            Max             =   30
            SyncBuddy       =   -1  'True
            BuddyProperty   =   65547
            Enabled         =   -1  'True
         End
         Begin VB.Label Label6 
            Caption         =   "Increment:"
            Height          =   255
            Left            =   1560
            TabIndex        =   64
            Top             =   750
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Rounding Point:"
            Height          =   255
            Left            =   1200
            TabIndex        =   63
            Top             =   1200
            Width           =   1215
         End
         Begin VB.Label Label7 
            Caption         =   "Split Rounding Direction?"
            Height          =   255
            Left            =   480
            TabIndex        =   62
            Top             =   1590
            Width           =   1815
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Holidays"
         Height          =   4215
         Left            =   -74640
         TabIndex        =   41
         Top             =   1260
         Width           =   5055
         Begin VB.TextBox txtMinForHolQual 
            Height          =   315
            Left            =   3480
            Locked          =   -1  'True
            TabIndex        =   84
            Top             =   1680
            Width           =   495
         End
         Begin VB.VScrollBar VScroll1 
            Height          =   315
            Left            =   3960
            Max             =   100
            Min             =   -100
            TabIndex        =   83
            Top             =   1680
            Width           =   255
         End
         Begin VB.ComboBox cmbHoliday 
            Height          =   315
            Index           =   1
            Left            =   2160
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   1200
            Width           =   2535
         End
         Begin VB.ComboBox cmbHoliday 
            Height          =   315
            Index           =   0
            Left            =   2160
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   720
            Width           =   2535
         End
         Begin VB.CommandButton cmdDeleteDate 
            Caption         =   "Delete"
            Height          =   375
            Left            =   3720
            TabIndex        =   21
            Top             =   3480
            Width           =   975
         End
         Begin VB.CommandButton cmdAddDate 
            Caption         =   "Add"
            Height          =   375
            Left            =   2760
            TabIndex        =   20
            Top             =   3480
            Width           =   975
         End
         Begin ComctlLib.ListView lvDate 
            Height          =   1215
            Left            =   360
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   2280
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   2143
            View            =   3
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            _Version        =   327682
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   2
            BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
               Key             =   ""
               Object.Tag             =   ""
               Text            =   "Description"
               Object.Width           =   2540
            EndProperty
            BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
               SubItemIndex    =   1
               Key             =   ""
               Object.Tag             =   ""
               Text            =   "Date"
               Object.Width           =   2540
            EndProperty
         End
         Begin MSMask.MaskEdBox txtHoliday 
            Height          =   375
            Index           =   0
            Left            =   2160
            TabIndex        =   17
            Top             =   240
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   661
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "#.##"
            PromptChar      =   "#"
         End
         Begin VB.Label lbCustsetup 
            Caption         =   "Min Employment for Qualification"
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
            Index           =   16
            Left            =   360
            TabIndex        =   85
            Top             =   1680
            Width           =   3015
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Multiplier:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   9
            Left            =   600
            TabIndex        =   46
            Top             =   240
            Width           =   1455
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Work Pay Code:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   7
            Left            =   240
            TabIndex        =   45
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Holiday Pay Code:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   8
            Left            =   240
            TabIndex        =   44
            Top             =   720
            Width           =   1815
         End
         Begin VB.Label Label5 
            Caption         =   "Holidays:"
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
            TabIndex        =   43
            Top             =   2040
            Width           =   855
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Overtime"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3855
         Left            =   -74640
         TabIndex        =   38
         Top             =   1380
         Width           =   9255
         Begin VB.Frame frmOTDept 
            Caption         =   "Overtime Department"
            Height          =   1095
            Left            =   5160
            TabIndex        =   86
            Top             =   840
            Width           =   2775
            Begin VB.OptionButton opLast 
               Caption         =   "Non-Home Department"
               Height          =   195
               Left            =   240
               TabIndex        =   89
               Top             =   720
               Width           =   2415
            End
            Begin VB.OptionButton opCurrent 
               Caption         =   "Current Department"
               Height          =   195
               Left            =   240
               TabIndex        =   88
               Top             =   480
               Width           =   1815
            End
            Begin VB.OptionButton OpHome 
               Caption         =   "Home Department"
               Height          =   195
               Left            =   240
               TabIndex        =   87
               Top             =   240
               Value           =   -1  'True
               Width           =   1815
            End
         End
         Begin VB.CheckBox chkCalOT 
            Height          =   255
            Left            =   3240
            TabIndex        =   82
            Top             =   480
            Width           =   255
         End
         Begin VB.ComboBox cmbDTPaycode 
            Height          =   315
            Left            =   2400
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1320
            Width           =   2535
         End
         Begin VB.Frame Frame9 
            Caption         =   "Double Time Hours"
            Height          =   1455
            Left            =   3720
            TabIndex        =   55
            Top             =   2160
            Width           =   3135
            Begin VB.CheckBox chkDTWeekly 
               Caption         =   "Weekly"
               Height          =   255
               Left            =   240
               TabIndex        =   11
               Top             =   600
               Width           =   975
            End
            Begin VB.CheckBox chkDTDaily 
               Caption         =   "Daily"
               Height          =   255
               Left            =   240
               TabIndex        =   15
               Top             =   960
               Width           =   975
            End
            Begin MSMask.MaskEdBox mskDTWeekly 
               Height          =   255
               Left            =   1680
               TabIndex        =   12
               Top             =   600
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   450
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin MSMask.MaskEdBox mskDTDaily 
               Height          =   255
               Left            =   1680
               TabIndex        =   16
               Top             =   960
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   450
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "DT Cutoff Hours:"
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
               Index           =   1
               Left            =   1440
               TabIndex        =   57
               Top             =   240
               Width           =   1455
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Type:"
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
               Index           =   0
               Left            =   360
               TabIndex        =   56
               Top             =   240
               Width           =   495
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "Overtime Hours"
            Height          =   1455
            Left            =   360
            TabIndex        =   52
            Top             =   2160
            Width           =   3135
            Begin VB.CheckBox chkDaily 
               Caption         =   "Daily"
               Height          =   255
               Left            =   240
               TabIndex        =   13
               Top             =   960
               Width           =   975
            End
            Begin VB.CheckBox chkWeekly 
               Caption         =   "Weekly"
               Height          =   255
               Left            =   240
               TabIndex        =   9
               Top             =   600
               Width           =   975
            End
            Begin MSMask.MaskEdBox mskOTWeekly 
               Height          =   255
               Left            =   1800
               TabIndex        =   10
               Top             =   600
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   450
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin MSMask.MaskEdBox mskOTDaily 
               Height          =   255
               Left            =   1800
               TabIndex        =   14
               Top             =   960
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   450
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Type:"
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
               Index           =   12
               Left            =   360
               TabIndex        =   54
               Top             =   240
               Width           =   495
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "OT Cutoff Hours:"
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
               Index           =   13
               Left            =   1440
               TabIndex        =   53
               Top             =   240
               Width           =   1455
            End
         End
         Begin VB.ComboBox cmbStartDay 
            Height          =   315
            Index           =   1
            ItemData        =   "frmTimeRule.frx":22FC
            Left            =   2400
            List            =   "frmTimeRule.frx":2315
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   1680
            Width           =   2535
         End
         Begin VB.ComboBox cmbOverTime 
            Height          =   288
            Index           =   1
            ItemData        =   "frmTimeRule.frx":2359
            Left            =   2400
            List            =   "frmTimeRule.frx":235B
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   960
            Width           =   2535
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Apply California Overtime Rules:"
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
            Index           =   15
            Left            =   195
            TabIndex        =   81
            Top             =   480
            Width           =   2880
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Double Time Paycode:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   65
            Top             =   1320
            Width           =   2175
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Work Week Start day:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   14
            Left            =   240
            TabIndex        =   40
            Top             =   1680
            Width           =   2055
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Overtime Pay Code:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   11
            Left            =   120
            TabIndex        =   39
            Top             =   960
            Width           =   2175
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "General"
         Height          =   3975
         Left            =   -74640
         TabIndex        =   34
         Top             =   1380
         Width           =   5175
         Begin MSMask.MaskEdBox MaskEdBox1 
            Height          =   375
            Left            =   3000
            TabIndex        =   1
            Top             =   360
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   661
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin VB.ComboBox cmbRegular 
            Height          =   315
            Index           =   0
            Left            =   3000
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   840
            Width           =   1815
         End
         Begin MSMask.MaskEdBox mskTimeOff 
            Height          =   255
            Left            =   3000
            TabIndex        =   5
            Top             =   2280
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin MSMask.MaskEdBox mskDoublePunch 
            Height          =   255
            Left            =   3000
            TabIndex        =   3
            Top             =   1320
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin MSMask.MaskEdBox mskPunch 
            Height          =   255
            Left            =   3000
            TabIndex        =   4
            Top             =   1800
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   450
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Punch Margin:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   3
            Left            =   360
            TabIndex        =   66
            Top             =   1800
            Width           =   2535
         End
         Begin VB.Label Label1 
            Caption         =   "Time off the clock before new shift assumed:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   600
            TabIndex        =   48
            Top             =   2160
            Width           =   2295
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Maximum Shift Hours:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   10
            Left            =   960
            TabIndex        =   37
            Top             =   360
            Width           =   1935
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Default Pay Code:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   6
            Left            =   1080
            TabIndex        =   36
            Top             =   840
            Width           =   1815
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "Double Punch Filter"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   20
            Left            =   360
            TabIndex        =   35
            Top             =   1320
            Width           =   2535
         End
      End
   End
   Begin VB.CommandButton CmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   8280
      TabIndex        =   32
      Top             =   6240
      Width           =   975
   End
   Begin VB.CommandButton CmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   9360
      TabIndex        =   33
      Top             =   6240
      Width           =   975
   End
End
Attribute VB_Name = "frmTimeRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim m_PayCodeRecSet As ADODB.Recordset
Dim m_RulesetsRecSet As ADODB.Recordset
Dim m_ConfigRecSet As ADODB.Recordset
Dim m_HolidaysRecSet As ADODB.Recordset
Dim m_AccrualRecSet As ADODB.Recordset
Dim m_PayCodeRateMapRecSet As ADODB.Recordset
Dim m_RO(5) As Integer

Dim m_Utility As cUtility

Dim m_strID As String
Dim intLevel As Integer
Dim m_MaxPoint As Integer
Dim strSection As String
Dim boolLoadingSpread As Boolean

Private m_lbStatus As Control
Private m_pbStatus As Control

Private Sub chkDaily_Click()

If chkDTDaily.Value = Checked And chkDaily.Value <> Checked Then

    MsgBox "You can't have Double Time without Overtime."
    chkDTDaily.Value = Unchecked
    
End If

End Sub

Private Sub chkDTDaily_Click()

If chkDTDaily.Value = Checked And chkDaily.Value <> Checked Then

    MsgBox "You can't have Double Time without Overtime."
    chkDTDaily.Value = Unchecked
    
End If

End Sub

Private Sub chkDTWeekly_Click()

If chkDTWeekly.Value = Checked And chkWeekly.Value <> Checked Then

    MsgBox "You can't have Double Time without Overtime."
    chkDTWeekly.Value = Unchecked
    
End If
    
End Sub

Private Sub chkWeekly_Click()

If chkDTWeekly.Value = Checked And chkWeekly.Value = Unchecked Then

    MsgBox "You can't have Double Time without Overtime."
    chkDTWeekly.Value = Unchecked
    
End If

End Sub

Private Sub cmbRoundPeriod_Click()

    m_MaxPoint = Fix(CInt(Trim(cmbRoundPeriod.Text)) / 2)
    udRoundPoint.Max = m_MaxPoint
    txtRoundIncrement.Text = m_MaxPoint
    
End Sub


Private Sub cmdAddDate_Click()
Dim seldate As String
Dim listitem As listitem
Dim rowcount As Long

On Error GoTo LocalErr:

    frmDate.seldate = Format(Date, "mm/dd/yyyy")
    frmDate.Show 1
    seldate = frmDate.seldate
    
    If frmDate.Description <> "" Then
    
        m_HolidaysRecSet.AddNew
        m_HolidaysRecSet!Description = frmDate.Description
        m_HolidaysRecSet!Holidays_Date = seldate
        m_HolidaysRecSet!Rulesets_ID = m_strID
        m_HolidaysRecSet.Update
        m_HolidaysRecSet.MoveFirst
        
        Set listitem = lvDate.listItems.Add(, , frmDate.Description)
        listitem.SubItems(1) = seldate
        
        Do While Not m_HolidaysRecSet.EOF
            rowcount = rowcount + 1
            m_HolidaysRecSet.MoveNext
        Loop
        
        listitem.Tag = rowcount
        
    End If
    Unload frmDate
    
Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|cmdAddDate|Click"
         
End Sub

Public Property Let HolidayRecSet(ByVal vNewValue As Variant)

    Set m_HolidaysRecSet = vNewValue
    
End Property

Public Sub FillHolidayList()
Dim i As Integer
Dim listitem As listitem

    lvDate.listItems.Clear
    
    Set m_HolidaysRecSet = New ADODB.Recordset
    
    m_HolidaysRecSet.Open "select * from " & gApp.Database.Identifier & "holidays where rulesets_id = '" & m_strID & "'", gApp.Database.ADOConnection, adOpenDynamic, adLockOptimistic
    
    If m_HolidaysRecSet.EOF And m_HolidaysRecSet.BOF Then
        Exit Sub
    End If
    
    m_HolidaysRecSet.MoveFirst
    i = 1

    Do While Not m_HolidaysRecSet.EOF
    
        Set listitem = lvDate.listItems.Add(, , Trim(m_HolidaysRecSet!Description))
        listitem.SubItems(1) = Trim(m_HolidaysRecSet!Holidays_Date)
        listitem.Tag = CStr(i)
    
        m_HolidaysRecSet.MoveNext
        i = i + 1
    Loop

End Sub


Private Sub cmdDeleteDate_Click()

    m_HolidaysRecSet.MoveFirst
    m_HolidaysRecSet.Move CInt(lvDate.SelectedItem.Tag) - 1
    m_HolidaysRecSet.Delete
    Me.FillHolidayList

End Sub

Private Sub cmdCancel_Click()

    Me.Hide
    
End Sub

Private Sub cmdok_Click()
Dim TabsEnabled As Boolean
Dim intI As Integer
    
    '
    ' Check to see if there are tabs enabled. If so,
    ' then we need to save. If none are enabled, then
    ' don't commit. tkr
    '
    
    For intI = 0 To 10
        If SSTab1.TabEnabled(intI) Then
            TabsEnabled = True
            Exit For
        Else
            TabsEnabled = False
        End If
    Next
    
    If TabsEnabled Then
    
        If CommitUpdate Then
            Me.Hide
        End If
        
    Else
    
        Me.Hide
        
    End If
    
End Sub

Public Sub FillScreenwithCurrentRecord()

On Error GoTo LocalErr:

Set m_Utility = New cUtility

With m_RulesetsRecSet
   
    'Fill General Max. Shift, and Punch Margin. tkr
    strSection = "Fill General Max. Shift, and Punch Margin."
    MaskEdBox1.Text = Trim(m_Utility.ConvertMinutestoTime(!max_hours))
    mskDoublePunch.Text = Trim(m_Utility.ConvertMinutestoTime(!Punch_Margin_Filter))
    mskPunch.Text = Trim(m_Utility.ConvertMinutestoTime(!Punch_Margin))
    mskTimeOff = Trim(m_Utility.ConvertMinutestoTime(!Time_Off_Clock))
    
    'Multiplier, Regular Hours, Holiday Hours. tkr
    strSection = "Fill Multiplier, Regular, Holiday hours."
    
    If IsNull(.Fields("Multiplier")) Then
        txtHoliday(0).Text = "#.##"
    ElseIf Len(.Fields("Multiplier")) = 1 Then
        txtHoliday(0).Text = .Fields("Multiplier") & ".00"
    ElseIf Len(.Fields("Multiplier")) = 3 Then
        txtHoliday(0).Text = .Fields("multiplier") & "0"
    End If
    mskRegularHours = Trim(m_Utility.ConvertMinutestoTime(!regular_hours)) 'Regular Hours
    mskHolidayHours = Trim(m_Utility.ConvertMinutestoTime(!holiday_hours)) 'Holiday Hours.
       
    txtMinForHolQual = !MinForHolidayQual
    
    'Rounding Rules. tkr
    
    strSection = "Fill Rounding Rules"
    Check1(4).Value = !r_hours
    cmbRoundPeriod.ListIndex = !rh_increment
    txtRoundIncrement.Text = !rh_point
    cmbUpDown.ListIndex = !rh_direction
    
    'Set Auto Lunch Time, Time off lunch,. tkr
    strSection = "Set Auto Lunch Time, Time off lunch"

    chkAutoLunch.Value = !Auto_Lunch
    mskAutoLunch = Trim(m_Utility.ConvertMinutestoTime(!Auto_Lunch_Time))
    mskMinimumHours = Trim(m_Utility.ConvertMinutestoTime(!Minimum_Hours_lunch))
    MskPaidBreak = Trim(m_Utility.ConvertMinutestoTime(!MaxPaidBreak))
    txtPaidBreakDescript.Text = !PaidBreak_Descript
    
    strSection = "Set Overtime Items."
    chkWeekly = !OT_Weekly
    chkDaily = !OT_Daily
    mskOTDaily = Trim(m_Utility.ConvertMinutestoTime(!OT_Cut_Daily))
    mskOTWeekly = Trim(m_Utility.ConvertMinutestoTime(!OT_Cut_Week))
    chkDTWeekly = !DT_Weekly
    chkDTDaily = !DT_Daily
    mskDTDaily = Trim(m_Utility.ConvertMinutestoTime(!DT_Cut_Daily))
    mskDTWeekly = Trim(m_Utility.ConvertMinutestoTime(!DT_Cut_Week))
    chkCalOT = !Cal_OT
    
    If !dept_ot = 0 Then
        OpHome.Value = True
    ElseIf !dept_ot = 1 Then
        opCurrent.Value = True
    Else
        opLast.Value = True
    End If
    
    ChkEnableAutoPointEval.Value = !Enable_Point_Eval
    txtDaySpan.Text = !Time_Duration

    strSection = "Fill Week combo."
    cmbStartDay(1).ListIndex = .Fields("start_week") - 1
        
    strSection = "FillHoursSpread"
    FillHoursSpread
    
End With

    strSection = "SetComboBoxes"
    SetComboBoxes
    
Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|FillScreenwithCurrentRecord", strSection
          
End Sub

Public Sub AddNewRecord()
Dim i As Integer

On Error GoTo ADDNEWRECORD_ERROR
    
    '
    ' Set record to add mode
    '
    
    strSection = "Rulesetsrecset.AddNew"
    m_RulesetsRecSet.AddNew
    
    strSection = "Adding Multiplier, Punch Margin Filter and Punch Margin, Regular Hours, Holiday Hours."
    MaskEdBox1 = "12:00"
    mskDoublePunch = "00:01" 'Punch Margin Filter
    mskPunch = "02:00" 'Punch Margin changed from 1 min to 2 hrs. tb.
    txtHoliday(0).Text = "1.00" 'Multiplier,  tkr
    mskRegularHours = "08:00" 'Regular Hours
    mskHolidayHours = "08:00" 'Holiday Hours.
    txtMinForHolQual = 0
    
    '
    'General Items. tkr
    '
    
    strSection = "General Items."
    mskTimeOff = "02:00" '!Time off clock before new transaction assumed. tkr
    
    '
    ' Auto Lunch Hours. tkr
    '
    
    chkAutoLunch.Value = Unchecked
    mskAutoLunch = "08:00" '!Auto_Lunch Hours. tkr
    mskMinimumHours = "04:00"  '!Min. hours before auto lunch. tkr
    
    '
    'Rounding Rules. tkr
    '
    
    strSection = "Rounding Rules"
    Check1(4).Value = Unchecked     'r_hours
    cmbRoundPeriod.ListIndex = 0    'rh_increment
    txtRoundIncrement.Text = "00"   'rh_point
    cmbUpDown.ListIndex = 0         'rh_direction
    
    '
    'Overtime Hours. tkr
    '
    
    strSection = "OT & DT Hours"
    chkWeekly = Unchecked
    chkDaily = Unchecked
    mskOTDaily = "10:00"
    mskOTWeekly = "50:00"
    chkDTWeekly = Unchecked
    chkDTDaily = Unchecked
    chkCalOT = Unchecked
    mskDTDaily = "12:00"
    mskDTWeekly = "60:00"
    
    strSection = "Adding defaults to combo boxes. Setting List indices to 0."
    For i = 0 To 1 'Holiday paycode, work pay code, hourly. tkr
        cmbHoliday(i).ListIndex = 0
    Next
    
    cmbRegular(0).ListIndex = 0
    cmbStartDay(1).ListIndex = 0 'Start Week. tkr
    cmbOverTime(1).ListIndex = 0 'Overtime Paycode. tkr
    cmbDTPaycode.ListIndex = 0 'Double Time Paycode. tkr
    
    SetTabs
    
Exit Sub
    
ADDNEWRECORD_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|AddNewRecord", strSection
          
End Sub

Public Sub FillComboBoxes()
Dim i As Integer

On Error GoTo LocalErr:
    
    '
    ' Clear all combos
    '
    
    strSection = "Clear combos."
    For i = 0 To 1 'Holiday paycode, work pay code. tkr
        cmbHoliday(i).Clear
    Next
    
    cmbRegular(0).Clear 'Default paycode. tkr
    cmbOverTime(1).Clear 'Overtime paycode. tkr
    cmbDTPaycode.Clear 'DT Paycode. tkr
    
    '
    ' Fill holiday and work paycode combo
    '
    
    strSection = "Fill holiday and Work paycode combos."
    For i = 0 To 1 'Holiday paycode, work pay code. tkr
        If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
        
            m_PayCodeRecSet.MoveFirst
            Do While Not m_PayCodeRecSet.EOF
                cmbHoliday(i).AddItem m_PayCodeRecSet!Description
                m_PayCodeRecSet.MoveNext
            Loop
            
        End If
    Next
    
    '
    ' Fill default paycode combo
    '
    
    strSection = "Fill default paycode combo."
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        Do While Not m_PayCodeRecSet.EOF
            cmbRegular(0).AddItem m_PayCodeRecSet!Description
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill overtime paycode combo
    '
    
    strSection = "Fill overtime Paycode Combo."
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
        
        m_PayCodeRecSet.MoveFirst
        Do While Not m_PayCodeRecSet.EOF
            cmbOverTime(1).AddItem m_PayCodeRecSet!Description
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill double time paycode combo
    '
    
    strSection = "Fill Double Time Paycode Combo."
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        Do While Not m_PayCodeRecSet.EOF
            cmbDTPaycode.AddItem m_PayCodeRecSet!Description
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
    
       
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|FillComboBoxes", strSection

End Sub

Public Sub SetComboBoxes()
Dim i, j As Integer

On Error GoTo LocalErr:
    
    strSection = "Set Holiday and work paycode combos to first item."
    For i = 0 To 1 'Holiday paycode, work pay code. tkr
        cmbHoliday(i).ListIndex = 0
    Next
        
    '
    ' Set holiday paycode combo
    '
    strSection = "Set holiday paycode"
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 0
        
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!paycode) = Trim(m_RulesetsRecSet!Holiday_Pay_Code) Then
                cmbHoliday(0).ListIndex = j
                Exit Do
            End If
        
            m_PayCodeRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If
        
    '
    ' Set work paycode combo
    '
    strSection = "Set Work Paycode"
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 0
        
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!paycode) = Trim(m_RulesetsRecSet!Work_Pay_Code) Then
                cmbHoliday(1).ListIndex = j
                Exit Do
            End If
        
            m_PayCodeRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If
    
    '
    ' Set default paycode combo
    '
    
    strSection = "Set Default Paycode"
    cmbRegular(0).ListIndex = 0

    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 0
        
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!paycode) = Trim(m_RulesetsRecSet!Default_Pay_Code) Then
                cmbRegular(0).ListIndex = j
                Exit Do
            End If
        
            m_PayCodeRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If
    
    '
    ' Set overtime paycode combo
    '
    
    strSection = "Set Overtime Paycode"
    cmbOverTime(1).ListIndex = 0

    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 0
        
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!paycode) = Trim(m_RulesetsRecSet!OT_Pay_Code) Then
                cmbOverTime(1).ListIndex = j
                Exit Do
            End If
        
            m_PayCodeRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If
    
    '
    ' Set double time paycode combo
    '
    
    strSection = "Set Double Time Paycode"
    cmbDTPaycode.ListIndex = 0

    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 0
        
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!paycode) = Trim(m_RulesetsRecSet!DT_Pay_Code) Then
                cmbDTPaycode.ListIndex = j
                Exit Do
            End If
        
            m_PayCodeRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If
        

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|SetComboBoxes", strSection

End Sub

Public Sub SaveComboBoxes()

On Error GoTo LocalErr:
    
    strSection = "Holiday Paycode"
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbHoliday(0).ListIndex
        m_RulesetsRecSet!Holiday_Pay_Code = Trim(m_PayCodeRecSet!paycode)
    
    strSection = "Work Paycode"
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbHoliday(1).ListIndex
        m_RulesetsRecSet!Work_Pay_Code = Trim(m_PayCodeRecSet!paycode)

    strSection = "Default Paycode"
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbRegular(0).ListIndex
        m_RulesetsRecSet!Default_Pay_Code = Trim(m_PayCodeRecSet!paycode)

    strSection = "Overtime Paycode"
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbOverTime(1).ListIndex
        m_RulesetsRecSet!OT_Pay_Code = Trim(m_PayCodeRecSet!paycode)
    
    strSection = "Double Time Paycode"
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbDTPaycode.ListIndex
        m_RulesetsRecSet!DT_Pay_Code = Trim(m_PayCodeRecSet!paycode)
        
        

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|SaveComboBoxes", strSection

End Sub

Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue

End Property

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to set the tabs based on the config, and how
' the user is coming to this form.
'
'--------------------------------------------------------------------------------------

Public Sub SetTabs()
Dim intI As Integer

On Local Error GoTo LocalErr:

    strSection = "Set Tabs to Disabled."
    For intI = 0 To 10 ' Loop through tabs and set all to 'Disabled'. tkr
        
        strSection = "Set Tabs to Enabled. Tab: " & CStr(intI)
        SSTab1.TabEnabled(intI) = False
        
    Next
    
    DisableFrames ' Disable all frames, and we'll enable them as we see which should be enabled. tkr

'
' Decide where we're coming from, then set the level
' in the config recset that we're looking for. tkr
'

    strSection = "Set Level based on ID."
    Select Case Left(m_strID, 3)
    
        Case "CMP" 'Coming from Company Screen. tkr
            
            intLevel = 0
        
        Case "EMC" 'Coming from Employee Class screen. tkr
        
            intLevel = 2
        
        Case "DPT" 'Coming from Department screen. tkr
        
            intLevel = 1
        
        Case "EMP" 'Coming from Employee screen. tkr
        
            intLevel = 3
        
        Case "CFG" ' Coming from config screen. tkr
            
            intLevel = 5
        
    End Select
    
    If intLevel = 5 Then Exit Sub ' User came from the config screen, and
                                  ' all items are already enabled. tkr
    
    With m_ConfigRecSet
    
        If Not (.EOF And .BOF) Then
            
            .MoveFirst
            
            strSection = "Set Tabs to Enabled/Disabled for this level. Level: " & CStr(intLevel)
            For intI = 0 To 10 'Loop through and set tabs. tkr
            
                If .Fields(intI) = intLevel Then
                    
                    SSTab1.TabEnabled(intI) = True 'Set tab to enabled. tkr
                    SetFrame (intI) 'Set Frame to enabled. tkr
                    
                End If
            
            Next
            
            '
            ' set if ruleset override
            '
            
            'OT RSO
            If m_RO(0) = 1 Then
                SSTab1.TabEnabled(1) = True 'Time confiq RSO
                SetFrame (1) 'Time confiq RSO
            End If
            'Time confiq RSO
            If m_RO(1) = 1 Then
                SSTab1.TabEnabled(4) = True 'Time confiq RSO
                SetFrame (4) 'Time confiq RSO
            End If
            'General RSO
            If m_RO(2) = 1 Then
                SSTab1.TabEnabled(0) = True 'Time confiq RSO
                SetFrame (0) 'Time confiq RSO
            End If
            'Auto Lunch RSO
            If m_RO(3) = 1 Then
                SSTab1.TabEnabled(5) = True 'Time confiq RSO
                SetFrame (5) 'Time confiq RSO
            End If
            'Rounding RSO
            If m_RO(4) = 1 Then
                SSTab1.TabEnabled(3) = True 'Time confiq RSO
                SetFrame (3) 'Time confiq RSO
            End If
            
            strSection = "Set focus to the first tab."
            For intI = 0 To 10 ' Loop through tabs 1 more time and set focus to the
                              ' first one that's enabled. tkr
            
                If SSTab1.TabEnabled(intI) Then
                    
                    SSTab1.Tab = intI
                    Exit Sub
                    
                End If
            
            Next
        
        Else
        
            Exit Sub
            
        End If
    
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|SetTabs", strSection

End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to open the rulesets recordset. If there are no records
' for the recordset, then we go to the 'AddNewRecord' function.
'
' InputParm:    strID is to find out which record on what screen we're coming from. This
'               will have to be set on each screen that calls this form.
'
'--------------------------------------------------------------------------------------

Public Sub OpenDynaset(strID As String)

On Local Error GoTo LocalErr:
    
    Set m_RulesetsRecSet = New ADODB.Recordset
    
    strSection = "Set ID"
    m_strID = strID

    With m_RulesetsRecSet
    
        .CursorLocation = adUseClient
        
        strSection = "Open rulesets recordset."
        
        m_RulesetsRecSet.CursorLocation = adUseClient
        m_RulesetsRecSet.CursorType = adOpenKeyset
        m_RulesetsRecSet.LockType = adLockOptimistic
        
        .Open "select * from " & gApp.Database.Identifier & "rulesets where id = '" & strID & "'", gApp.Database.ADOConnection
        
        If Not (.EOF And .BOF) Then
            
            strSection = "MoveFirst, FillScreenwithCurrentRecord."
            .MoveFirst
            FillScreenwithCurrentRecord
            
        Else
        
            strSection = "AddNewRecord"
            AddNewRecord
            
        End If
    
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|OpenDynaset", strSection

End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to save the rulesets recordset, and any changes
' that were made.
'
'--------------------------------------------------------------------------------------

Public Function CommitUpdate() As Boolean

On Error GoTo LocalErr:

Set m_Utility = New cUtility

    With m_RulesetsRecSet
        
        strSection = "Set ID. Id: " & m_strID
        .Fields("ID") = Trim(m_strID)
        
        strSection = "Set Max. Shift and Punch Margin."
        .Fields("max_hours") = m_Utility.ConvertTimetoMinutes(CStr(MaskEdBox1.Text))

        .Fields("punch_margin_filter") = m_Utility.ConvertTimetoMinutes(CStr(mskDoublePunch.Text))
        .Fields("punch_margin") = m_Utility.ConvertTimetoMinutes(CStr(mskPunch.Text))
        
        'Auto Lunch Time, Time off lunch, hours before new transaction. tkr
        
        strSection = "Set Auto Lunch Time, Time off lunch, hours before new transaction."
        
        !Auto_Lunch = chkAutoLunch.Value
        .Fields("Auto_Lunch_Time") = m_Utility.ConvertTimetoMinutes(CStr(mskAutoLunch.Text))
        .Fields("Minimum_Hours_Lunch") = m_Utility.ConvertTimetoMinutes(CStr(mskMinimumHours.Text))
        .Fields("Time_Off_Clock") = m_Utility.ConvertTimetoMinutes(CStr(mskTimeOff.Text))
        !PaidBreak_Descript = txtPaidBreakDescript.Text

        
        'Multiplier, Regular Hours, Holiday Hours. tkr
        strSection = "Set multiplier, regular, holiday hours."
        
        'Paid Break
        !MaxPaidBreak = m_Utility.ConvertTimetoMinutes(CStr(MskPaidBreak.Text))
        
        If ValidateData(txtHoliday(0)) Then 'Multiplier
            .Fields("multiplier") = IIf(Trim(txtHoliday(0).Text) = "#.##", Null, Trim(txtHoliday(0).Text))
        Else
            CommitUpdate = False
            Exit Function
        End If
        
        !MinForHolidayQual = txtMinForHolQual
        
        .Fields("Regular_hours") = m_Utility.ConvertTimetoMinutes(CStr(mskRegularHours.Text))
        .Fields("Holiday_hours") = m_Utility.ConvertTimetoMinutes(CStr(mskHolidayHours.Text))

        'Rounding Rules. tkr
        strSection = "Rounding Rules"
        !r_hours = Check1(4).Value
        !rh_increment = cmbRoundPeriod.ListIndex
        !rh_point = CInt(Trim(txtRoundIncrement.Text))
        !rh_direction = cmbUpDown.ListIndex

        .Fields("start_week") = cmbStartDay(1).ListIndex + 1
        
        strSection = "Save Spread."
        .Fields("fill_weekdays") = SaveHoursSpread
        
        strSection = "Set OT and DT"
        !OT_Weekly = chkWeekly
        !OT_Daily = chkDaily
        !OT_Cut_Daily = m_Utility.ConvertTimetoMinutes(CStr(mskOTDaily.Text))
        !OT_Cut_Week = m_Utility.ConvertTimetoMinutes(CStr(mskOTWeekly.Text))
        !DT_Weekly = chkDTWeekly
        !DT_Daily = chkDTDaily
        !DT_Cut_Daily = m_Utility.ConvertTimetoMinutes(CStr(mskDTDaily.Text))
        !DT_Cut_Week = m_Utility.ConvertTimetoMinutes(CStr(mskDTWeekly.Text))
        !Cal_OT = chkCalOT
        
        If OpHome.Value Then
            !dept_ot = 0
        ElseIf opCurrent.Value Then
            !dept_ot = 1
        Else
            !dept_ot = 2
        End If
        
        !Enable_Point_Eval = ChkEnableAutoPointEval.Value
        !Time_Duration = Val(txtDaySpan.Text)
        
        strSection = "SaveComboBoxes"
        SaveComboBoxes
        
        strSection = "Update"
        .Update
        
        CommitUpdate = True
        
        'gApp.Database.ADOConnection.BeginTrans

        DeleteAccrual
        SaveAccrualSpread sprVacation, 0
        SaveAccrualSpread sprSick, 1
        SaveAccrualSpread sprPersonal, 2
        
        DeletePayCodeRate
        SavePayCodeRateSpread
        
        'gApp.Database.ADOConnection.CommitTrans

    End With
    
Exit Function
    
LocalErr:

    If CommitUpdate = True Then
        'gApp.Database.ADOConnection.RollbackTrans
    End If

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|CommitUpdate", strSection
          
End Function

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to make sure the masked edit boxes don't have any
' illegal characters.
'
' Input:    ctlObject   - Masked Edit box for which we're validating data.
'
' Output:   True        - If the text in the maskededit box is valid.
'           False       - If the text in the maskededit box is not valid.
'
'--------------------------------------------------------------------------------------

Public Function ValidateData(ctlObject As MaskEdBox) As Boolean

On Error GoTo LocalErr:

    ValidateData = True
    
    With ctlObject
    
        If InStr(.Text, "'") Then
            ValidateData = False
        End If
        
        If InStr(.Text, "-") Then
            ValidateData = False
        End If
        
        If InStr(.Text, "*") Then
            ValidateData = False
        End If

        If InStr(.Text, "+") Then
            ValidateData = False
        End If
    
        If InStr(.Text, "/") Then
            ValidateData = False
        End If
    
        If InStr(.Text, "?") Then
            ValidateData = False
        End If
    
        If InStr(.Text, "!") Then
            ValidateData = False
        End If
        
        If InStr(.Text, "#") Then
            ValidateData = False
        End If
    
        If Not ValidateData Then
        
            MsgBox "Invalid characters in the field: " & Trim(.Text) & Chr(13) & Chr(10) & _
                "Field is not saved. Please re-enter this field before you save."
            
        End If
    
        End With
    
Exit Function

LocalErr:
    
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|ValidateData"
    ValidateData = False

End Function

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to Disable all the frames on the tab control.
'
'--------------------------------------------------------------------------------------

Public Sub DisableFrames()

    Frame1.Enabled = False
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to set the frames on the tab control.
'
' Input:    intFrame - Which frame we're enabling. tkr
'
'--------------------------------------------------------------------------------------

Public Sub SetFrame(intFrame As Integer)

    Select Case intFrame
    
        Case 0 'For General Tab
            
            Frame1.Enabled = True
    
    End Select

End Sub


Private Sub MaskEdBox1_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print MaskEdBox1.Text
    
    st = MaskEdBox1.Text
    If Mid(MaskEdBox1.Text, 4, 1) <> "#" Then
        If CInt(Mid(MaskEdBox1.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            MaskEdBox1.Text = st
            Beep
        End If
    End If
    
End Sub

Private Sub mskAutoLunch_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskAutoLunch.Text
    
    st = mskAutoLunch.Text
    If Mid(mskAutoLunch.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskAutoLunch.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskAutoLunch.Text = st
            Beep
        End If
    End If
End Sub

Private Sub mskDoublePunch_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskDoublePunch.Text
    
    st = mskDoublePunch.Text
    If Mid(mskDoublePunch.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskDoublePunch.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskDoublePunch.Text = st
            Beep
        End If
    End If

End Sub

Private Sub mskDTDaily_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskDTDaily.Text
    
    st = mskDTDaily.Text
    If Mid(mskDTDaily.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskDTDaily.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskDTDaily.Text = st
            Beep
        End If
    End If
End Sub

Private Sub mskDTDaily_LostFocus()
Set m_Utility = New cUtility

If m_Utility.ConvertTimetoMinutes(mskDTDaily.Text) <= m_Utility.ConvertTimetoMinutes(mskOTDaily.Text) Then
    MsgBox "Double Time must be higher than Overtime.", vbInformation, "Time and Attendance"
    mskDTDaily.SetFocus
    Exit Sub
End If
        
End Sub

Private Sub mskDTWeekly_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskDTWeekly.Text
    
    st = mskDTWeekly.Text
    If Mid(mskDTWeekly.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskDTWeekly.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskDTWeekly.Text = st
            Beep
        End If
    End If
End Sub

Private Sub mskDTWeekly_LostFocus()
Set m_Utility = New cUtility

If m_Utility.ConvertTimetoMinutes(mskDTWeekly.Text) <= m_Utility.ConvertTimetoMinutes(mskOTWeekly.Text) Then
    
    MsgBox "Double Time must be higher than Overtime.", vbInformation, "Time and Attendance"
    mskDTWeekly.SetFocus
    Exit Sub
    
End If

End Sub

Private Sub mskHolidayHours_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskHolidayHours.Text
    
    st = mskHolidayHours.Text
    If Mid(mskHolidayHours.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskHolidayHours.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskHolidayHours.Text = st
            Beep
        End If
    End If

End Sub

Private Sub mskMinimumHours_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskMinimumHours.Text
    
    st = mskMinimumHours.Text
    If Mid(mskMinimumHours.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskMinimumHours.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskMinimumHours.Text = st
            Beep
        End If
    End If
End Sub

Private Sub mskOTDaily_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskOTDaily.Text
    
    st = mskOTDaily.Text
    If Mid(mskOTDaily.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskOTDaily.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskOTDaily.Text = st
            Beep
        End If
    End If
End Sub

Private Sub mskOTWeekly_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskOTWeekly.Text
    
    st = mskOTWeekly.Text
    If Mid(mskOTWeekly.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskOTWeekly.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskOTWeekly.Text = st
            Beep
        End If
    End If
End Sub

Private Sub MskPaidBreak_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print MskPaidBreak.Text
    
    st = mskAutoLunch.Text
    If Mid(MskPaidBreak.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskAutoLunch.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            MskPaidBreak.Text = st
            Beep
        End If
    End If

End Sub

Private Sub mskPunch_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    'Debug.Print mskPunch.Text
    
    st = mskPunch.Text
    If Mid(mskPunch.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskPunch.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskPunch.Text = st
            Beep
        End If
    End If
End Sub

Private Sub mskRegularHours_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskRegularHours.Text
    
    st = mskRegularHours.Text
    If Mid(mskRegularHours.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskRegularHours.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskRegularHours.Text = st
            Beep
        End If
    End If

End Sub

Private Sub mskTimeOff_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskTimeOff.Text
    
    st = mskTimeOff.Text
    If Mid(mskTimeOff.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskTimeOff.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskTimeOff.Text = st
            Beep
        End If
    End If
End Sub


Private Sub sprFillWeekdays_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

sprFillWeekdays.Col = Col
sprFillWeekdays.Row = Row
Dim intValue As Integer
intValue = sprFillWeekdays.Value

    If boolLoadingSpread Then Exit Sub
    
    If Col = 3 And intValue = 1 Then
        sprFillWeekdays.Col = 2
        sprFillWeekdays.Row = Row
        boolLoadingSpread = True
        If sprFillWeekdays.Value = 0 Then
            sprFillWeekdays.Value = 1
        End If
        boolLoadingSpread = False
        Exit Sub
    End If
    
    If Col = 2 And intValue = 0 Then
        sprFillWeekdays.Col = 3
        sprFillWeekdays.Row = Row
        boolLoadingSpread = True
        If sprFillWeekdays.Value = 1 Then
            sprFillWeekdays.Value = 0
        End If
    End If
    
boolLoadingSpread = False

End Sub


Private Sub txtRoundIncrement_Change()

With txtRoundIncrement

    If CInt(Trim(.Text)) = m_MaxPoint And (CInt(cmbRoundPeriod.Text) = 10 Or CInt(cmbRoundPeriod.Text) = 30 _
      Or CInt(cmbRoundPeriod.Text) = 60) Then
        cmbUpDown.Enabled = True
    Else
        cmbUpDown.Enabled = False
    End If
        
End With

End Sub

Public Sub FillHoursSpread()
Dim strArray() As String
Dim intRow As Integer

On Error GoTo FillHoursSpread_Error:

With m_RulesetsRecSet

    If .EOF And .BOF Then Exit Sub
    
    If .Fields("Fill_weekdays") = "" Then Exit Sub
    
    Set m_Utility = New cUtility
    boolLoadingSpread = True
    
    m_Utility.UTTokenize Trim(.Fields("fill_weekdays")), ",", strArray()
    intRow = 1
    
    For intRow = 1 To 7
    
        sprFillWeekdays.Row = intRow
        sprFillWeekdays.Col = 2
        sprFillWeekdays.Value = strArray((intRow - 1) * 2) '1 becomes 0, 2 becomes 2, 3 becomes 4, 4 becomes 6, 5 becomes 8. tkr
        sprFillWeekdays.Col = 3
        sprFillWeekdays.Value = strArray(intRow + (intRow - 1)) '1 becomes 1, 2 becomes 3, 3 becomes 5, 4 becomes 7, 5 becomes 9. tkr
        
    Next
    
End With

boolLoadingSpread = False

Exit Sub

FillHoursSpread_Error:

    boolLoadingSpread = False
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmTimeRule|FillHoursSpread"

End Sub

Public Sub FillAccrualSpreads()

    sprVacation.MaxRows = 0
    sprSick.MaxRows = 0
    sprPersonal.MaxRows = 0

    If OpenAccrualRecSet Then
             
        m_AccrualRecSet.MoveFirst
        
        Do While Not m_AccrualRecSet.EOF
        
            Select Case m_AccrualRecSet!Type
                
                Case 0
                    
                    AddRowToAccrualSpreads sprVacation
                    
                Case 1
                
                    AddRowToAccrualSpreads sprSick
                    
                Case 2
                
                    AddRowToAccrualSpreads sprPersonal
                    
            End Select
            
            m_AccrualRecSet.MoveNext
            
        Loop
        
    End If
     
End Sub


Public Sub AddRowToAccrualSpreads(sprAccural As vaSpread)

On Error GoTo AddRowToVacationSpread_ERROR
       
    If m_AccrualRecSet.EOF And m_AccrualRecSet.BOF Then
        Exit Sub
    End If
    
    With sprAccural
        
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        ' lock row
        '.Row2 = .Row
        '.Col = 1
        '.col2 = 6
        '.BlockMode = True
        '.Lock = True
        '.LockBackColor = &HE0E0E0
        '.BlockMode = False
        
        .Row = .MaxRows
        
        .Col = 1
        .CellType = CellTypeComboBox
        .TypeHAlign = TypeHAlignCenter
        .TypeComboBoxList = "Fixed" & Chr(9) & "Accrue rate %"
        If IsNumeric(m_AccrualRecSet!method) Then
            .TypeComboBoxCurSel = m_AccrualRecSet!method
        End If
        
        .Col = 2
        .CellType = CellTypeInteger
        .TypeIntegerMax = 20000
        .TypeIntegerMin = 0
        .TypeHAlign = TypeHAlignCenter
        .Text = m_AccrualRecSet!startDay
        
        .Col = 3
        .CellType = CellTypeInteger
        .TypeIntegerMax = 20000
        .TypeIntegerMin = 0
        .TypeHAlign = TypeHAlignCenter
        .Text = m_AccrualRecSet!endday
                
        .Col = 4
        .CellType = CellTypeFloat
        .TypeHAlign = TypeHAlignCenter
        .TypeFloatDecimalPlaces = 2
        .Text = Format(m_AccrualRecSet!pcent, "$###,##0.00;($###,##0.00)")
        If m_AccrualRecSet!method = 0 Then
            .Lock = True
            .BackColor = &HE0E0E0
        Else
            .Lock = False
            .BackColor = &HFFFFFF
        End If
        
        .Col = 5
        .CellType = CellTypeInteger
        .TypeIntegerMax = 20000
        .TypeIntegerMin = 0
        .TypeHAlign = TypeHAlignCenter
        .Text = m_AccrualRecSet!fixed
        If m_AccrualRecSet!method = 1 Then
            .Lock = True
            .BackColor = &HE0E0E0
        Else
            .Lock = False
            .BackColor = &HFFFFFF
        End If
        
        .Col = 6
        .CellType = CellTypeCheckBox
        .TypeHAlign = TypeHAlignCenter
        .Text = m_AccrualRecSet!repeat
    
        '.Row2 = .Row
        '.Col = 1
        '.col2 = 6
        '.BlockMode = True
        '.Lock = False
        '.LockBackColor = &HE0E0E0
        '.BlockMode = False
          
        '.Protect = False
    
    End With

    
Exit Sub

AddRowToVacationSpread_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmTimeRule|AddRowToVacationSpread"

End Sub


Public Function OpenAccrualRecSet() As Boolean

Dim sSql As String

On Error GoTo OpenAccrualRecSet_ERROR:

    sSql = "select * from " & gApp.Database.Identifier & "ACCRUAL"
    
    Set m_AccrualRecSet = New ADODB.Recordset
    
    m_AccrualRecSet.CursorLocation = adUseClient
    m_AccrualRecSet.CursorType = adOpenKeyset
    m_AccrualRecSet.LockType = adLockOptimistic
    
    m_AccrualRecSet.Open sSql, gApp.Database.ADOConnection
        
    If Not (m_AccrualRecSet.BOF And m_AccrualRecSet.EOF) Then
        OpenAccrualRecSet = True
    Else
        OpenAccrualRecSet = False
    End If

Exit Function

OpenAccrualRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucTimeRule|OpenAccrualRecSet"

End Function

Public Sub FillPayCodeRateSpread()

On Error GoTo AddRowToVacationSpread_ERROR

    sprPayCodeRate.MaxRows = 0
    
    If OpenPayCodeRateMapRecSet Then
    
        m_PayCodeRateMapRecSet.MoveFirst
        
        Do While Not m_PayCodeRateMapRecSet.EOF
        
            With sprPayCodeRate
                
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                ' lock row
                '.Row2 = .Row
                '.Col = 1
                '.col2 = 3
                '.BlockMode = True
                '.Lock = True
                '.LockBackColor = &HE0E0E0
                '.BlockMode = False
                
                .Row = .MaxRows
                
                .Col = 1
                .CellType = CellTypeEdit
                .TypeHAlign = TypeHAlignCenter
                .Text = Trim(m_PayCodeRateMapRecSet!paycode)
                
                .Col = 2
                .CellType = CellTypeEdit
                .TypeHAlign = TypeHAlignCenter
                .Text = Trim(m_PayCodeRateMapRecSet!Description)
                
                .Col = 3
                .CellType = CellTypeFloat
                .TypeHAlign = TypeHAlignCenter
                .TypeFloatDecimalPlaces = 2
                If IsNull(m_PayCodeRateMapRecSet!Rate) Then
                    .Text = Format(0, "$###,##0.00;($###,##0.00)")
                Else
                    .Text = Format(m_PayCodeRateMapRecSet!Rate, "$###,##0.00;($###,##0.00)")
                End If
                
                '.Row2 = .Row
                '.Col = 1
                '.col2 = 3
                '.BlockMode = True
                '.Lock = False
                '.LockBackColor = &HE0E0E0
                '.BlockMode = False
                  
                '.Protect = False
            
            End With
        
            m_PayCodeRateMapRecSet.MoveNext
            
        Loop
        
    End If

    
Exit Sub

AddRowToVacationSpread_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmTimeRule|AddRowToVacationSpread"

End Sub


Public Function OpenPayCodeRateMapRecSet() As Boolean

Dim sSql As String

On Error GoTo OpenPayCodeRateMapRecSet_ERROR:

    sSql = "select * from " & gApp.Database.Identifier & "PAYCODE_RATE_MAP Left Outer join PAYCODE On paycode.paycode = paycode_rate_map.paycode "
    sSql = sSql & "where paycode_rate_map.levelid = '" & m_strID & "'"

    
    Set m_PayCodeRateMapRecSet = New ADODB.Recordset
    
    m_PayCodeRateMapRecSet.CursorLocation = adUseClient
    m_PayCodeRateMapRecSet.CursorType = adOpenKeyset
    m_PayCodeRateMapRecSet.LockType = adLockOptimistic
    
    m_PayCodeRateMapRecSet.Open sSql, gApp.Database.ADOConnection
        
    If Not (m_PayCodeRateMapRecSet.BOF And m_PayCodeRateMapRecSet.EOF) Then
        OpenPayCodeRateMapRecSet = True
    Else
        OpenPayCodeRateMapRecSet = False
    End If

Exit Function

OpenPayCodeRateMapRecSet_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucTimeRule|OpenPayCodeRateMapRecSet"

End Function

Public Function SaveHoursSpread() As String
Dim strHolder As String
Dim intI, intJ As Integer

On Error GoTo SaveHoursSpread_Error

With m_RulesetsRecSet

    If .EOF And .BOF Then
        SaveHoursSpread = ""
        Exit Function
    End If
    strHolder = ""
    
    For intI = 1 To 7
    
        sprFillWeekdays.Row = intI
        
        For intJ = 2 To 3
            sprFillWeekdays.Col = intJ
            strHolder = strHolder & sprFillWeekdays.Value
            strHolder = strHolder & ","
        Next
    
    Next
    SaveHoursSpread = strHolder
       
End With

Exit Function

SaveHoursSpread_Error:

    SaveHoursSpread = ""
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmTimeRule|SaveHoursSpread"

End Function
Public Sub SavePayCodeRateSpread()

Dim sPayCode As String
Dim dRate As Double

Dim i As Integer
Dim sSql As String

On Error GoTo SavePayCodeRateSpread_ERROR
    
    With sprPayCodeRate
    
        For i = 1 To .MaxRows
        
            .Row = i
            
            .Col = 1
            sPayCode = .Text

            .Col = 3
            dRate = .Text
            
            sSql = "insert into " + gApp.Database.Identifier + "PAYCODE_RATE_MAP "
            sSql = sSql & " values ('" & Trim(m_strID) & "',"
            sSql = sSql & "'" & Trim(sPayCode) & "',"
            sSql = sSql & "" & dRate & ")"
            
            gApp.Database.ADOConnection.Execute sSql

        Next i
        
    End With
    
Exit Sub

SavePayCodeRateSpread_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmTimeRule|SavePayCodeRateSpread"
    
End Sub


Public Sub SaveAccrualSpread(sprAccural As vaSpread, iType As Integer)

Dim iMethod As Integer
Dim iStartDay As Integer
Dim iEndDay As Integer
Dim sActiveDate As String
Dim dPcent As Single
Dim iFixed As Single
Dim iRepeat As String
Dim i As Integer
Dim sSql As String

On Error GoTo SaveAccrualSpread_ERROR
    
    With sprAccural
    
        For i = 1 To .MaxRows
        
            .Row = i
            
            .Col = 1
            iMethod = .TypeComboBoxCurSel

            .Col = 2
            iStartDay = .Text

            .Col = 3
            iEndDay = .Text
            
            .Col = 4
            dPcent = .Text
            
            .Col = 5
            iFixed = .Text
            
            .Col = 6
            iRepeat = .Text

            sSql = "insert into " + gApp.Database.Identifier + "ACCRUAL "
            sSql = sSql & " values ('" & Trim(m_strID) & "',"
            sSql = sSql & "" & Trim(iType) & ","
            sSql = sSql & "" & i & ","
            sSql = sSql & "" & Trim(iMethod) & ","
            sSql = sSql & "'" & Trim(iStartDay) & "',"
            sSql = sSql & "'" & Trim(iEndDay) & "',"
            sSql = sSql & "" & Trim(dPcent) & ","
            sSql = sSql & "" & Trim(iFixed) & ","
            sSql = sSql & "'" & Trim(iRepeat) & "')"
            
            gApp.Database.ADOConnection.Execute sSql

        Next i
        
    End With
    
Exit Sub

SaveAccrualSpread_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmTimeRule|SaveAccrualSpread"
    
End Sub


Public Sub DeleteAccrual()

Dim sSql As String

    sSql = "delete from " & gApp.Database.Identifier & "ACCRUAL "

    gApp.Database.ADOConnection.Execute sSql
    
End Sub

Public Sub DeletePayCodeRate()

Dim sSql As String

    sSql = "delete from " & gApp.Database.Identifier & "PAYCODE_RATE_MAP "
    sSql = sSql & "where levelid = '" & m_strID & "'"

    gApp.Database.ADOConnection.Execute sSql
    
End Sub


Private Sub DeleteRowAccrualSpr(sprAccural As vaSpread)
    
    If sprAccural.SelBlockRow = 0 Then
        Exit Sub
    End If
    
    sprAccural.Row = sprAccural.SelBlockRow
    sprAccural.Action = 5
    sprAccural.MaxRows = sprAccural.MaxRows - 1
    
End Sub

Private Sub sprVacation_Change(ByVal Col As Long, ByVal Row As Long)

    With sprVacation
    
        If Col = 1 Then
            
            .Row = Row
            .Col = 1
            
            Select Case .TypeComboBoxCurSel
            
                Case 0
                    
                    .Col = 4
                    .Lock = True
                    .BackColor = &HE0E0E0
                    
                    .Col = 5
                    .Lock = False
                    .BackColor = &HFFFFFF
                
                Case 1
                    
                    .Col = 4
                    .Lock = False
                    .BackColor = &HFFFFFF
                    
                    .Col = 5
                    .Lock = True
                    .BackColor = &HE0E0E0
                    
            End Select
                        
        End If
        
    End With
            
End Sub
Private Sub sprSick_Change(ByVal Col As Long, ByVal Row As Long)

    With sprSick
    
        If Col = 1 Then
            
            .Row = Row
            .Col = 1
            
            Select Case .TypeComboBoxCurSel
            
                Case 0
                    
                    .Col = 4
                    .Lock = True
                    .BackColor = &HE0E0E0
                    
                    .Col = 5
                    .Lock = False
                    .BackColor = &HFFFFFF
                
                Case 1
                    
                    .Col = 4
                    .Lock = False
                    .BackColor = &HFFFFFF
                    
                    .Col = 5
                    .Lock = True
                    .BackColor = &HE0E0E0
                    
            End Select
                        
        End If
        
    End With
            
End Sub

Private Sub sprPersonal_Change(ByVal Col As Long, ByVal Row As Long)

    With sprPersonal
    
        If Col = 1 Then
            
            .Row = Row
            .Col = 1
            
            Select Case .TypeComboBoxCurSel
            
                Case 0
                    
                    .Col = 4
                    .Lock = True
                    .BackColor = &HE0E0E0
                    
                    .Col = 5
                    .Lock = False
                    .BackColor = &HFFFFFF
                
                Case 1
                    
                    .Col = 4
                    .Lock = False
                    .BackColor = &HFFFFFF
                    
                    .Col = 5
                    .Lock = True
                    .BackColor = &HE0E0E0
                    
            End Select
                        
        End If
        
    End With
            
End Sub


Private Sub cmdAdd_Click(Index As Integer)

    Select Case Index
    
        Case 0
        
            InsertRowAccrualSpr sprVacation
            
        Case 1
        
            InsertRowAccrualSpr sprSick
            
        Case 2
        
            InsertRowAccrualSpr sprPersonal
                        
    End Select

End Sub

Public Function GetPayCodesForCombo() As String

Dim i As Integer
Dim holder As String
    
    m_PayCodeRecSet.MoveFirst
    
    Do While Not m_PayCodeRecSet.EOF
        holder = holder + Trim(m_PayCodeRecSet!Description) + Chr(9)
        m_PayCodeRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetPayCodesForCombo = holder
    
End Function


Public Sub InsertRowShiftDiffSpr(sprAccural As vaSpread)

    With sprAccural
    
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        .Col = 1
        .CellType = CellTypeEdit
        .TypeHAlign = TypeHAlignCenter
        .Text = ""
        
        .Col = 2
        .CellType = CellTypeEdit
        .TypeHAlign = TypeHAlignCenter
        .Text = ""
        
        .Col = 3
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour24HourClock
        .TypeHAlign = TypeHAlignCenter
        .Text = 0
        
        .Col = 4
        .CellType = CellTypeComboBox
        .TypeHAlign = TypeHAlignCenter
        .TypeComboBoxList = GetPayCodesForCombo
        .UserResizeCol = UserResizeOn
        .TypeComboBoxCurSel = 0
        
        .Col = 5
        .CellType = CellTypeEdit
        .TypeHAlign = TypeHAlignCenter
        .Text = ""

        ' lock row
        '.Row2 = .Row
        '.Col = 2
        '.Col2 = 5
        '.BlockMode = True
        '.Lock = True
        '.LockBackColor = &HE0E0E0
        '.BlockMode = False

    End With

End Sub

Public Sub InsertRowAccrualSpr(sprAccural As vaSpread)

    With sprAccural
    
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        .Col = 1
        .CellType = CellTypeComboBox
        .TypeHAlign = TypeHAlignCenter
        .TypeComboBoxList = "Fixed" & Chr(9) & "Accrue rate %"
        .TypeComboBoxCurSel = 0

        .Col = 2
        .CellType = CellTypeInteger
        .TypeIntegerMax = 20000
        .TypeIntegerMin = 0
        .TypeHAlign = TypeHAlignCenter
        .Text = 0
        
        .Col = 3
        .CellType = CellTypeInteger
        .TypeIntegerMax = 20000
        .TypeIntegerMin = 0
        .TypeHAlign = TypeHAlignCenter
        .Text = 0
        
        .Col = 4
        .CellType = CellTypeFloat
        .TypeHAlign = TypeHAlignCenter
        .TypeFloatDecimalPlaces = 2
        .Text = "0.00"

        .Col = 5
        .CellType = CellTypeInteger
        .TypeIntegerMax = 20000
        .TypeIntegerMin = 0
        .TypeHAlign = TypeHAlignCenter
        .Text = 0
        
        .Col = 6
        .CellType = CellTypeCheckBox
        .TypeHAlign = TypeHAlignCenter
        .Text = 0
        
        ' lock row
        '.Row2 = .Row
        '.Col = 2
        '.Col2 = 5
        '.BlockMode = True
        '.Lock = True
        '.LockBackColor = &HE0E0E0
        '.BlockMode = False

    End With

End Sub

Private Sub cmdDelete_Click(Index As Integer)

    Select Case Index
    
        Case 0
        
            DeleteRowAccrualSpr sprVacation
            
        Case 1
        
            DeleteRowAccrualSpr sprSick
            
        Case 2
        
            DeleteRowAccrualSpr sprPersonal
                       
        End Select

End Sub

Private Sub VScroll1_Change()

    txtMinForHolQual = VScroll1.Value * (-1)
    
End Sub


Public Sub SetOverride(ROValue As Integer)
Dim i As Integer

    For i = 4 To 0 Step -1
        If ROValue >= 2 ^ i Then
            m_RO(i) = 1
            ROValue = ROValue - (2 ^ i)
        Else
            m_RO(i) = 0
        End If
    Next i

End Sub
