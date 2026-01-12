VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.UserControl ucUserMain 
   ClientHeight    =   10020
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14610
   ScaleHeight     =   10020
   ScaleWidth      =   14610
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   87
      Top             =   0
      Width           =   6975
      _LayoutVersion  =   1
      _ExtentX        =   12303
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucUserMain.ctx":0000
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   9135
      Left            =   0
      TabIndex        =   52
      Top             =   720
      Width           =   14325
      _ExtentX        =   25268
      _ExtentY        =   16113
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      Tab             =   1
      TabsPerRow      =   4
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "General"
      TabPicture(0)   =   "ucUserMain.ctx":C588
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "frmCustMain"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Employee Mapping"
      TabPicture(1)   =   "ucUserMain.ctx":C5A4
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "lblUserName(0)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "frmAssocMap"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Time Card Permissions"
      TabPicture(2)   =   "ucUserMain.ctx":C5C0
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lblUserName(1)"
      Tab(2).Control(1)=   "Frame11"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "Department Mapping"
      TabPicture(3)   =   "ucUserMain.ctx":C5DC
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "lblUserName(2)"
      Tab(3).Control(1)=   "frDept"
      Tab(3).ControlCount=   2
      Begin VB.Frame frDept 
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
         Left            =   -74520
         TabIndex        =   89
         Top             =   840
         Width           =   6975
         Begin VB.CommandButton cmdRemoveAllDept 
            Caption         =   "<< All"
            Height          =   375
            Left            =   2880
            TabIndex        =   93
            Top             =   3240
            Width           =   975
         End
         Begin VB.CommandButton cmdRemoveDept 
            Caption         =   "<< Remove"
            Height          =   375
            Left            =   2880
            TabIndex        =   92
            Top             =   2760
            Width           =   975
         End
         Begin VB.CommandButton cmdAddAllDept 
            Caption         =   "All >>"
            Height          =   375
            Left            =   2880
            TabIndex        =   91
            Top             =   1800
            Width           =   975
         End
         Begin VB.CommandButton cmdAddDept 
            Caption         =   "Add >>"
            Height          =   375
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   90
            Top             =   1320
            Width           =   975
         End
         Begin ComctlLib.ListView LVDeptSource 
            Height          =   2895
            Left            =   360
            TabIndex        =   94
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
            TabIndex        =   95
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
            TabIndex        =   96
            Top             =   240
            Width           =   2085
         End
      End
      Begin VB.Frame frmAssocMap 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5055
         Left            =   120
         TabIndex        =   68
         Top             =   720
         Width           =   9375
         Begin VB.CommandButton cmdRemoveAllEmp 
            Caption         =   "<< All"
            Height          =   375
            Left            =   3240
            TabIndex        =   78
            Top             =   3960
            Width           =   975
         End
         Begin VB.CommandButton cmdAddAllEmp 
            Caption         =   "All >>"
            Height          =   375
            Left            =   3240
            TabIndex        =   77
            Top             =   2640
            Width           =   975
         End
         Begin VB.CommandButton cmdAddEmp 
            Caption         =   "Add >>"
            Height          =   375
            Left            =   3240
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   2160
            Width           =   975
         End
         Begin VB.CommandButton cmdRemoveEmp 
            Caption         =   "<< Remove"
            Height          =   375
            Left            =   3240
            TabIndex        =   75
            Top             =   3480
            Width           =   975
         End
         Begin VB.Frame Frame12 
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
            TabIndex        =   69
            Top             =   240
            Width           =   6495
            Begin VB.ComboBox cboAttribute 
               Height          =   315
               ItemData        =   "ucUserMain.ctx":C5F8
               Left            =   360
               List            =   "ucUserMain.ctx":C60B
               Style           =   2  'Dropdown List
               TabIndex        =   74
               Top             =   360
               Width           =   2055
            End
            Begin VB.ComboBox cboValue 
               Height          =   315
               Left            =   360
               Style           =   2  'Dropdown List
               TabIndex        =   73
               Top             =   840
               Width           =   2055
            End
            Begin VB.Frame Frame13 
               Caption         =   "Active Filter"
               Height          =   1095
               Left            =   2760
               TabIndex        =   70
               Top             =   240
               Width           =   3375
               Begin VB.OptionButton opActiveOnly 
                  Caption         =   "Active Only"
                  Height          =   255
                  Left            =   1680
                  TabIndex        =   72
                  Top             =   480
                  Width           =   1215
               End
               Begin VB.OptionButton opActiveAll 
                  Caption         =   "All"
                  Height          =   255
                  Left            =   600
                  TabIndex        =   71
                  Top             =   480
                  Value           =   -1  'True
                  Width           =   975
               End
            End
         End
         Begin ComctlLib.ListView LVEmpSource 
            Height          =   2895
            Left            =   480
            TabIndex        =   79
            Top             =   1800
            Width           =   2295
            _ExtentX        =   4048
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
               Text            =   "Associates"
               Object.Width           =   5292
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
            Height          =   3015
            Left            =   4680
            TabIndex        =   80
            Top             =   1800
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   5318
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
               Text            =   "Selected Associates"
               Object.Width           =   5292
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
      Begin VB.Frame Frame11 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5655
         Left            =   -74880
         TabIndex        =   66
         Top             =   720
         Width           =   8295
         Begin FPSpread.vaSpread sprPermissions 
            Height          =   5295
            Left            =   720
            TabIndex        =   67
            Top             =   240
            Width           =   5895
            _Version        =   196608
            _ExtentX        =   10398
            _ExtentY        =   9340
            _StockProps     =   64
            ColsFrozen      =   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   4
            MaxRows         =   1
            Protect         =   0   'False
            ScrollBars      =   2
            SpreadDesigner  =   "ucUserMain.ctx":C651
            VisibleCols     =   3
         End
      End
      Begin VB.Frame frmCustMain 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8655
         Left            =   -74880
         TabIndex        =   53
         Top             =   360
         Width           =   13935
         Begin VB.CheckBox CKInactive 
            Alignment       =   1  'Right Justify
            Caption         =   " Inactive:"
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
            Left            =   6360
            TabIndex        =   105
            Top             =   240
            Width           =   1095
         End
         Begin VB.Frame Frame18 
            Caption         =   "Time Card Wizard"
            Height          =   1215
            Left            =   240
            TabIndex        =   98
            Top             =   7080
            Width           =   2895
            Begin VB.OptionButton optEnableDeptSel 
               Caption         =   "Allow Department Select"
               Height          =   255
               Left            =   120
               TabIndex        =   13
               Top             =   720
               Width           =   2655
            End
            Begin VB.OptionButton optEnableEmpSel 
               Caption         =   "Allow Employee Select"
               Height          =   255
               Left            =   120
               TabIndex        =   12
               Top             =   240
               Width           =   2655
            End
         End
         Begin VB.TextBox txtEmail 
            Height          =   375
            Left            =   6480
            MaxLength       =   50
            TabIndex        =   4
            Top             =   840
            Width           =   3135
         End
         Begin VB.TextBox txtPassword 
            Height          =   375
            IMEMode         =   3  'DISABLE
            Left            =   4680
            MaxLength       =   10
            PasswordChar    =   "*"
            TabIndex        =   3
            Top             =   840
            Width           =   1455
         End
         Begin VB.Frame framTA 
            Caption         =   "Time and Attendance"
            Height          =   4215
            Left            =   240
            TabIndex        =   62
            Top             =   2640
            Width           =   2895
            Begin VB.CheckBox chkApplyTimePeriodLockAcess 
               Caption         =   "Apply Time Period Lock Out (No Access)"
               Height          =   375
               Left            =   240
               TabIndex        =   104
               Top             =   3360
               Width           =   2535
            End
            Begin VB.CheckBox chkApplyTimePeriodLock 
               Caption         =   "Apply Time Period Lock Out (Read Only)"
               Height          =   375
               Left            =   240
               TabIndex        =   11
               Top             =   2520
               Width           =   2535
            End
            Begin VB.CheckBox chkAllowSchedOverride 
               Caption         =   "Allow Schedule Override"
               Height          =   435
               Left            =   240
               TabIndex        =   10
               Top             =   1800
               Width           =   2535
            End
            Begin VB.CheckBox chkAllowFutureEvent 
               Caption         =   "Allow Future Event"
               Height          =   255
               Left            =   240
               TabIndex        =   9
               Top             =   1320
               Width           =   2535
            End
            Begin VB.CheckBox chRowInsertion 
               Caption         =   "Allow Row Insertion"
               Height          =   255
               Index           =   1
               Left            =   240
               TabIndex        =   8
               Top             =   840
               Width           =   2535
            End
            Begin VB.CheckBox chRowDeletion 
               Caption         =   "Allow Row Deletion"
               Height          =   255
               Index           =   0
               Left            =   240
               TabIndex        =   7
               Top             =   360
               Width           =   2535
            End
         End
         Begin VB.Frame Frame1 
            Caption         =   "System Role"
            Height          =   1095
            Left            =   120
            TabIndex        =   61
            Top             =   1320
            Width           =   3015
            Begin VB.CheckBox chPayOfficer 
               Caption         =   "Payroll Officer"
               Height          =   195
               Left            =   240
               TabIndex        =   6
               Top             =   720
               Width           =   2655
            End
            Begin VB.CheckBox chAttOfficer 
               Caption         =   "Attendance Officer"
               Height          =   195
               Left            =   240
               TabIndex        =   5
               Top             =   360
               Width           =   2655
            End
         End
         Begin VB.TextBox txtLastName 
            Height          =   375
            Left            =   1320
            MaxLength       =   60
            TabIndex        =   1
            Top             =   840
            Width           =   1935
         End
         Begin VB.TextBox txtIDNumber 
            Height          =   375
            Left            =   4680
            MaxLength       =   20
            TabIndex        =   2
            Top             =   360
            Width           =   1455
         End
         Begin VB.TextBox txtFirstName 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   1320
            MaxLength       =   60
            TabIndex        =   0
            Top             =   360
            Width           =   1935
         End
         Begin VB.Frame frmPermissions 
            Caption         =   "System Permissions"
            Height          =   7095
            Left            =   3240
            TabIndex        =   59
            Top             =   1320
            Width           =   10455
            Begin VB.CheckBox chkPTOaccess 
               Caption         =   "Allow Emp. PTO Access"
               Height          =   195
               Left            =   6240
               TabIndex        =   103
               Top             =   6600
               Width           =   3015
            End
            Begin VB.Frame Frame2 
               Caption         =   "Shift Differential"
               Height          =   1695
               Left            =   2640
               TabIndex        =   102
               Top             =   4200
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   11
                  Left            =   240
                  TabIndex        =   43
                  Top             =   1320
                  Width           =   1815
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   195
                  Index           =   11
                  Left            =   240
                  TabIndex        =   42
                  Top             =   840
                  Width           =   1815
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   11
                  Left            =   240
                  TabIndex        =   41
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame10 
               Caption         =   "Shift Maintenance"
               Height          =   1695
               Left            =   7680
               TabIndex        =   101
               Top             =   4200
               Width           =   2295
               Begin VB.OptionButton Option1 
                  Caption         =   "Full Access"
                  Height          =   255
                  Index           =   7
                  Left            =   240
                  TabIndex        =   46
                  Top             =   480
                  Value           =   -1  'True
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Security Only"
                  Height          =   255
                  Index           =   7
                  Left            =   240
                  TabIndex        =   47
                  Top             =   960
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame6 
               Caption         =   "Schedule Maint."
               Height          =   1695
               Left            =   5160
               TabIndex        =   100
               Top             =   4200
               Width           =   2295
               Begin VB.OptionButton Option2 
                  Caption         =   "Security Only"
                  Height          =   255
                  Index           =   3
                  Left            =   240
                  TabIndex        =   45
                  Top             =   960
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Full Access"
                  Height          =   255
                  Index           =   3
                  Left            =   240
                  TabIndex        =   44
                  Top             =   480
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame14 
               Caption         =   "Logon Authentication"
               Height          =   975
               Left            =   240
               TabIndex        =   99
               Top             =   6000
               Width           =   2775
               Begin VB.CheckBox chkTrustedConnect 
                  Caption         =   "Trusted Connection"
                  Height          =   195
                  Left            =   360
                  TabIndex        =   48
                  Top             =   480
                  Width           =   2295
               End
            End
            Begin VB.Frame Frame17 
               Caption         =   "Attendance Code"
               Height          =   1695
               Left            =   120
               TabIndex        =   88
               Top             =   4200
               Width           =   2295
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   10
                  Left            =   240
                  TabIndex        =   38
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   195
                  Index           =   10
                  Left            =   240
                  TabIndex        =   39
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   10
                  Left            =   240
                  TabIndex        =   40
                  Top             =   1320
                  Width           =   1815
               End
            End
            Begin VB.Frame Frame16 
               Caption         =   "Cost Center"
               Height          =   1815
               Left            =   7680
               TabIndex        =   85
               Top             =   2280
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   9
                  Left            =   240
                  TabIndex        =   37
                  Top             =   1440
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   9
                  Left            =   240
                  TabIndex        =   36
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   9
                  Left            =   240
                  TabIndex        =   35
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame15 
               Caption         =   "Pay Period"
               Height          =   1815
               Left            =   5160
               TabIndex        =   84
               Top             =   2280
               Width           =   2295
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   8
                  Left            =   240
                  TabIndex        =   32
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   8
                  Left            =   240
                  TabIndex        =   33
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   8
                  Left            =   240
                  TabIndex        =   34
                  Top             =   1440
                  Width           =   1935
               End
            End
            Begin VB.CheckBox chIntellisync 
               Caption         =   "Allow Intellisync"
               Height          =   255
               Index           =   0
               Left            =   6240
               TabIndex        =   51
               Top             =   6120
               Width           =   2775
            End
            Begin VB.Frame Frame9 
               Caption         =   "System Config."
               Height          =   1935
               Left            =   7680
               TabIndex        =   60
               Top             =   240
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   6
                  Left            =   240
                  TabIndex        =   25
                  Top             =   1440
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   6
                  Left            =   240
                  TabIndex        =   24
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   6
                  Left            =   240
                  TabIndex        =   23
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame8 
               Caption         =   "Department "
               Height          =   1815
               Left            =   2640
               TabIndex        =   58
               Top             =   2280
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   5
                  Left            =   240
                  TabIndex        =   31
                  Top             =   1440
                  Width           =   1815
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   5
                  Left            =   240
                  TabIndex        =   30
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   5
                  Left            =   240
                  TabIndex        =   29
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame7 
               Caption         =   "Employee Class "
               Height          =   1815
               Left            =   120
               TabIndex        =   57
               Top             =   2280
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   4
                  Left            =   240
                  TabIndex        =   28
                  Top             =   1440
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   4
                  Left            =   240
                  TabIndex        =   27
                  Top             =   840
                  Width           =   1815
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   4
                  Left            =   240
                  TabIndex        =   26
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame5 
               Caption         =   "Pay Code "
               Height          =   1935
               Left            =   5160
               TabIndex        =   56
               Top             =   240
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   2
                  Left            =   240
                  TabIndex        =   22
                  Top             =   1440
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   2
                  Left            =   240
                  TabIndex        =   21
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   2
                  Left            =   240
                  TabIndex        =   20
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame4 
               Caption         =   "Employee"
               Height          =   1935
               Left            =   2640
               TabIndex        =   55
               Top             =   240
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   1
                  Left            =   240
                  TabIndex        =   19
                  Top             =   1440
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   1
                  Left            =   240
                  TabIndex        =   18
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   1
                  Left            =   240
                  TabIndex        =   17
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.Frame Frame3 
               Caption         =   "User"
               Height          =   1935
               Left            =   120
               TabIndex        =   54
               Top             =   240
               Width           =   2295
               Begin VB.OptionButton Option3 
                  Caption         =   "No Access"
                  Height          =   195
                  Index           =   0
                  Left            =   240
                  TabIndex        =   16
                  Top             =   1440
                  Width           =   1935
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Read Only"
                  Height          =   255
                  Index           =   0
                  Left            =   240
                  TabIndex        =   15
                  Top             =   840
                  Width           =   1935
               End
               Begin VB.OptionButton Option1 
                  Caption         =   "Read/Write"
                  Height          =   255
                  Index           =   0
                  Left            =   240
                  TabIndex        =   14
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   1935
               End
            End
            Begin VB.CheckBox chReport 
               Caption         =   "Allow Report Viewing"
               Height          =   255
               Index           =   8
               Left            =   3120
               TabIndex        =   49
               Top             =   6120
               Width           =   3015
            End
            Begin VB.CheckBox chPayroll 
               Caption         =   "Allow Payroll Export"
               Height          =   195
               Index           =   4
               Left            =   3120
               TabIndex        =   50
               Top             =   6600
               Width           =   3015
            End
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Email:"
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
            Index           =   2
            Left            =   6480
            TabIndex        =   86
            Top             =   600
            Width           =   555
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Password:"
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
            Index           =   4
            Left            =   3600
            TabIndex        =   83
            Top             =   840
            Width           =   945
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Last Name:"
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
            Left            =   120
            TabIndex        =   65
            Top             =   840
            Width           =   1020
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            Caption         =   "User Logon:"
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
            Left            =   3480
            TabIndex        =   64
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "First Name:"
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
            Left            =   120
            TabIndex        =   63
            Top             =   360
            Width           =   1020
         End
      End
      Begin VB.Label lblUserName 
         Caption         =   "Label1"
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
         Index           =   2
         Left            =   -74520
         TabIndex        =   97
         Top             =   480
         Width           =   3615
      End
      Begin VB.Label lblUserName 
         Caption         =   "Label1"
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
         Index           =   0
         Left            =   600
         TabIndex        =   82
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label lblUserName 
         Caption         =   "Label1"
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
         Index           =   1
         Left            =   -74160
         TabIndex        =   81
         Top             =   480
         Width           =   1695
      End
   End
End
Attribute VB_Name = "ucUserMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_recSet As ADODB.Recordset
Private m_CopyUserRecSet As ADODB.Recordset
Private m_EmployeeRecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset
Private m_PermRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private m_ScreenUpdateInProcess As Boolean
Dim Employee_Permissions_MapRecSet As ADODB.Recordset

Private m_TCProfileInsertSQL As String
Private msValue As String
Private msValueFilter As String
Private m_SupressAttribute_Click As Boolean
Private mbFoundSome As Boolean
Private m_TempEmployeeRecSet As ADODB.Recordset
Private User_Emp_MapRecSet_All As ADODB.Recordset
Private m_colValueId As Collection
Private m_colSourceId As Collection

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

    On Error GoTo ACBCLICK_ERROR
    
    Select Case Tool.ID
    
        Case 1
        
            AddNewRecord
            
            FillSourceListAllEmployees
            FillSourceListAllDepts
            
        Case 2
        
            EditRecord
            
            
        Case 3
        
            m_recSet.MoveFirst
            
            msValue = "ALL"
            m_SupressAttribute_Click = True
            cboAttribute.ListIndex = 0
            m_SupressAttribute_Click = False

            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_recSet.BOF Then
                m_recSet.MovePrevious
            End If
            
            If m_recSet.BOF Then
               m_recSet.MoveFirst
            End If
            
            msValue = "ALL"
            m_SupressAttribute_Click = True
            cboAttribute.ListIndex = 0
            m_SupressAttribute_Click = False

            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_recSet.EOF Then
                m_recSet.MoveNext
            End If
            
            If m_recSet.EOF Then
                m_recSet.MoveLast
            End If
            
            msValue = "ALL"
            m_SupressAttribute_Click = True
            cboAttribute.ListIndex = 0
            m_SupressAttribute_Click = False

            FillScreenwithCurrentRecord
            
        Case 6
        
            msValue = "ALL"
            m_SupressAttribute_Click = True
            cboAttribute.ListIndex = 0
            m_SupressAttribute_Click = False
        
            m_recSet.MoveLast
            FillScreenwithCurrentRecord
            
        Case 7
        
            Screen.MousePointer = vbHourglass
            CommitUpdate
            frmMain.SetFocus
            Screen.MousePointer = vbDefault
            
        Case 8
        
            msValue = "ALL"
            m_SupressAttribute_Click = True
            cboAttribute.ListIndex = 0
            m_SupressAttribute_Click = False
        
            CancelUpdate
            frmMain.SetFocus
    
        Case 9
        
            DeleteRecord

        Case 0
            
            FindRecord

        Case 10
            
            CopyUser

            
    End Select
        
    Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|ACBCustMain|Click"

End Sub
Public Sub FindRecord()
Dim headersColl As Collection
Dim positionsColl As Collection

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "First Name"
    headersColl.Add "Last Name"
    headersColl.Add "User Logon"
    
    positionsColl.Add 0
    positionsColl.Add 1
    positionsColl.Add 2
    
    frmFind.SetValues headersColl, positionsColl, m_recSet
            
    frmFind.Show 1
     
    If frmFind.UserSet Then
        FillScreenwithCurrentRecord
    End If
    
    Unload frmFind
    
    
End Sub

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to Fill the screen with the current record from
' the users recordset.
'
'-------------------------------------------------------------------------------------

Public Sub FillScreenwithCurrentRecord()
Dim i As Integer

'On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    m_ScreenUpdateInProcess = True
    
    With m_recSet
    
        If Not (.EOF And .BOF) Then 'As long as there are users in the recordset. tkr
        
            txtFirstName = Trim(!FirstName)
            txtLastName = Trim(!Lastname)
            txtIDNumber = Trim(!ID)
            chAttOfficer.Value = Trim(!AttOfficer)
            chPayOfficer.Value = Trim(!PayOfficer)
            
            If Not IsNull(!email) Then
                txtEmail = Trim(!email)
            Else
                txtEmail = ""
            End If
            
        If !trustedconnect = 0 Then
            txtPassword.Locked = False
            txtPassword.BackColor = &H80000005
            txtPassword = Trim(!Password)
        Else
            txtPassword.BackColor = &H80000004
            txtPassword.Locked = True
            txtPassword = ""
        End If
        
            '
            ' Set Radio buttons for User Maintenance. tkr
            '
            
            If !UserMaint = 2 Then
                Option1.item(0).Value = True
            ElseIf !UserMaint = 1 Then
                Option2.item(0).Value = True
            ElseIf !UserMaint = 0 Then
                Option3.item(0).Value = True
            End If
            
            '
            ' Set Radio buttons for Associate Maintenance. tkr
            '
            
            If !AssocMaint = 2 Then
                Option1.item(1).Value = True
            ElseIf !AssocMaint = 1 Then
                Option2.item(1).Value = True
            ElseIf !AssocMaint = 0 Then
                Option3.item(1).Value = True
            End If

            '
            ' Set Radio buttons for PayCode Maintenance. tkr
            '
            
            If !PaycodeMaint = 2 Then
                Option1.item(2).Value = True
            ElseIf !PaycodeMaint = 1 Then
                Option2.item(2).Value = True
            ElseIf !PaycodeMaint = 0 Then
                Option3.item(2).Value = True
            End If

            '
            ' Set Radio buttons for Scheduler Maintenance. tkr
            '
            
            If !SchedMaint = 2 Then
                Option1.item(3).Value = True
            ElseIf !SchedMaint = 1 Then
                Option2.item(3).Value = True
            End If
            
            '
            ' Set Radio buttons for Employee Class Maintenance. tkr
            '
            
            If !EmplMaint = 2 Then
                Option1.item(4).Value = True
            ElseIf !EmplMaint = 1 Then
                Option2.item(4).Value = True
            ElseIf !EmplMaint = 0 Then
                Option3.item(4).Value = True
            End If

            '
            ' Set Radio buttons for Department Maintenance. tkr
            '
            
            If !DeptMaint = 2 Then
                Option1.item(5).Value = True
            ElseIf !DeptMaint = 1 Then
                Option2.item(5).Value = True
            ElseIf !DeptMaint = 0 Then
                Option3.item(5).Value = True
            End If

            '
            ' Set Radio buttons for System Configuration. tkr
            '
            
            If !SystemMaint = 2 Then
                Option1.item(6).Value = True
            ElseIf !SystemMaint = 1 Then
                Option2.item(6).Value = True
            ElseIf !SystemMaint = 0 Then
                Option3.item(6).Value = True
            End If
            
            If !payperiodMaint = 2 Then
                Option1.item(8).Value = True
            ElseIf !payperiodMaint = 1 Then
                Option2.item(8).Value = True
            ElseIf !payperiodMaint = 0 Then
                Option3.item(8).Value = True
            End If
            
            If !costcentermaint = 2 Then
                Option1.item(9).Value = True
            ElseIf !costcentermaint = 1 Then
                Option2.item(9).Value = True
            ElseIf !costcentermaint = 0 Then
                Option3.item(9).Value = True
            End If
            
            If !attcodemaint = 2 Then
                Option1.item(10).Value = True
            ElseIf !attcodemaint = 1 Then
                Option2.item(10).Value = True
            ElseIf !attcodemaint = 0 Then
                Option3.item(10).Value = True
            End If
            
            If !shiftdiffmaint = 2 Then
                Option1.item(11).Value = True
            ElseIf !shiftdiffmaint = 1 Then
                Option2.item(11).Value = True
            ElseIf !shiftdiffmaint = 0 Then
                Option3.item(11).Value = True
            End If
            '
            ' Set Radio buttons for Shift Maintenance. tkr
            '
            
            If !ShiftMaint = 2 Then
                Option1.item(7).Value = True
            ElseIf !ShiftMaint = 1 Then
                Option2.item(7).Value = True
            End If
            
            chPayroll.item(4).Value = !Payroll
            chReport.item(8).Value = !Report
            chIntellisync.item(0).Value = !IntelliSync
            chRowDeletion.item(0).Value = !RowDelete
            chRowInsertion.item(1).Value = !RowInsert
            chkTrustedConnect.Value = !trustedconnect
            chkAllowFutureEvent = !FutureEvent
            chkAllowSchedOverride = !SchedOverride
            chkApplyTimePeriodLock = !TimePeriodLock
            chkApplyTimePeriodLockAcess = !TimePeriodLockAccess
            chkPTOaccess = !PTO_Access

            If !Enable_EmpSel = 1 Then
                optEnableEmpSel.Value = True
            Else
                optEnableEmpSel.Value = False
            End If
            
            If !Enable_DeptSel = 1 Then
                optEnableDeptSel.Value = True
            Else
                optEnableDeptSel.Value = False
            End If
            
            If !Inactive Then
                CKInactive.Value = 1
            Else
                CKInactive.Value = 0
            End If

            FillTargetListMappedEmployees
            FillSourceListAllEmployees
            FillTargetListMappedDepts
            FillSourceListAllDepts
            
        Else
            
            LVEmpSource.listItems.Clear
            LVEmpTarget.listItems.Clear
            
        End If
        
    End With
    
    FillUserSPR
    ''CheckPermissions
    
    m_ScreenUpdateInProcess = False
    Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    txtFirstName = ""
    txtLastName = ""
    txtIDNumber = ""
    txtEmail = ""
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|FillScreenwithCurrentRecord"

    m_ScreenUpdateInProcess = False
      
End Sub

Public Sub SetEditMode(Mode As Integer)
Dim i  As Integer
Dim editMode As Boolean

    '
    ' Set screen for editing. tkr
    '
    m_Mode = Mode
    
    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
    
    EnableDisableButtons
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to add a record to the current recordset and set
' all of the controls to the default.
'
'--------------------------------------------------------------------------------------

Public Sub AddNewRecord()


    On Error GoTo ADDNEWRECORD_ERROR
'
'   Set toolbar buttons to edit mode. tkr
'
    SetEditMode KAdd
    
    m_recSet.AddNew
        
    ClearScreen
    
    If txtFirstName.Visible Then
        txtFirstName.SetFocus
    End If
    
Exit Sub
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|AddNewRecord"
    End If
          
End Sub

Public Sub ClearScreen()

Dim i As Integer

On Error GoTo ClearScreen_ERROR:

    txtFirstName.Text = ""
    txtLastName.Text = ""
    txtIDNumber.Text = ""
    txtEmail = ""
    txtPassword.Text = ""
    chAttOfficer.Value = 0
    chPayOfficer.Value = 0
    
    For i = 0 To 10
    
        Option1.item(i).Value = True
        
    Next
    
    chPayroll.item(4).Value = 0
    chReport.item(8).Value = 0
    chIntellisync.item(0).Value = 0
    chRowDeletion.item(0).Value = 0
    chRowInsertion.item(1).Value = 0
    chkAllowFutureEvent.Value = 0
    chkAllowSchedOverride.Value = 0
    chkApplyTimePeriodLock.Value = 0
    chkPTOaccess.Value = 0

    optEnableEmpSel.Value = True
    optEnableDeptSel.Value = False
    
    LVEmpTarget.listItems.Clear
    LVDeptTarget.listItems.Clear

    
    FillUserSPR

Exit Sub
ClearScreen_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|ClearScreen"

End Sub

Public Sub ClearScreenFromCopyUser()

Dim i As Integer

On Error GoTo ClearScreenFromCopyUser_ERROR:

    chAttOfficer.Value = 0
    chPayOfficer.Value = 0
    
    For i = 0 To 10
    
        Option1.item(i).Value = True
        
    Next
    
    chPayroll.item(4).Value = 0
    chReport.item(8).Value = 0
    chIntellisync.item(0).Value = 0
    chRowDeletion.item(0).Value = 0
    chRowInsertion.item(1).Value = 0
    chkAllowFutureEvent.Value = 0
    chkAllowSchedOverride.Value = 0
    chkApplyTimePeriodLock.Value = 0
    chkPTOaccess.Value = 0
    
    optEnableEmpSel.Value = True
    optEnableDeptSel.Value = False

    FillUserSPR

Exit Sub
ClearScreenFromCopyUser_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|ClearScreenFromCopyUser"

End Sub


'--------------------------------------------------------------------------------------
'
' The purpose of this function is to save the current record to the recordset, then
' to the database.
'
'--------------------------------------------------------------------------------------

Public Sub CommitUpdate()

Dim i As Integer
Dim SaveRecord As Boolean

On Error GoTo CommitUpdate_ERROR
    
    SaveRecord = DataValidation()
    
    If SaveRecord = False Then
        Exit Sub
    End If

    With m_recSet
    
        !FirstName = Trim(txtFirstName.Text)
        !Lastname = Trim(txtLastName.Text)
        
        If Not Trim(txtEmail) = "" Then
            !email = Trim(txtEmail)
        Else
            !email = Null
        End If
        
        If chkTrustedConnect.Value = 0 Then
            !Password = Trim(txtPassword.Text)
        Else
            !Password = ""
        End If

        '
        ' Validate to make sure logon ID doesn't contain certain characters. tkr
        '
        
        If InStr(txtIDNumber.Text, "'") > 0 Or InStr(txtIDNumber.Text, "/") > 0 Or InStr(txtIDNumber.Text, "\") > 0 Or InStr(txtIDNumber.Text, "*") > 0 Or InStr(txtIDNumber.Text, "#") > 0 Then
            MsgBox "The Logon ID box contains an invalid character."
            Exit Sub
        End If
        
        !ID = Trim(txtIDNumber.Text)
        !AttOfficer = chAttOfficer.Value
        !PayOfficer = chPayOfficer.Value
        
        '
        ' Check Radio buttons for User Maintenance. tkr
        '
        
        If Option1.item(0).Value = True Then
            !UserMaint = 2
        ElseIf Option2.item(0).Value = True Then
            !UserMaint = 1
        ElseIf Option3.item(0).Value = True Then
            !UserMaint = 0
        End If
        
        '
        ' Check Radio buttons for Associate Maintenance. tkr
        '
        
        If Option1.item(1).Value = True Then
            !AssocMaint = 2
        ElseIf Option2.item(1).Value = True Then
            !AssocMaint = 1
        ElseIf Option3.item(1).Value = True Then
            !AssocMaint = 0
        End If
        
        '
        ' Check Radio buttons for Pay Code Maintenance. tkr
        '
        
        If Option1.item(2).Value = True Then
            !PaycodeMaint = 2
        ElseIf Option2.item(2).Value = True Then
            !PaycodeMaint = 1
        ElseIf Option3.item(2).Value = True Then
            !PaycodeMaint = 0
        End If

        '
        ' Check Radio buttons for Scheduler Maintenance. tkr
        '
        
        If Option1.item(3).Value = True Then
            !SchedMaint = 2
        ElseIf Option2.item(3).Value = True Then
            !SchedMaint = 1
        End If
        
        '
        ' Check Radio buttons for Employee Class Maintenance. tkr
        '
        
        If Option1.item(4).Value = True Then
            !EmplMaint = 2
        ElseIf Option2.item(4).Value = True Then
            !EmplMaint = 1
        ElseIf Option3.item(4).Value = True Then
            !EmplMaint = 0
        End If
        
        '
        ' Check Radio buttons for Department Maintenance. tkr
        '
        
        If Option1.item(5).Value = True Then
            !DeptMaint = 2
        ElseIf Option2.item(5).Value = True Then
            !DeptMaint = 1
        ElseIf Option3.item(5).Value = True Then
            !DeptMaint = 0
        End If
        
        '
        ' Check Radio buttons for System Maintenance. tkr
        '
        
        If Option1.item(6).Value = True Then
            !SystemMaint = 2
        ElseIf Option2.item(6).Value = True Then
            !SystemMaint = 1
        ElseIf Option3.item(6).Value = True Then
            !SystemMaint = 0
        End If
        
        If Option1.item(8).Value = True Then
            !payperiodMaint = 2
        ElseIf Option2.item(8).Value = True Then
            !payperiodMaint = 1
        ElseIf Option3.item(8).Value = True Then
            !payperiodMaint = 0
        End If
        
        If Option1.item(9).Value = True Then
            !costcentermaint = 2
        ElseIf Option2.item(9).Value = True Then
            !costcentermaint = 1
        ElseIf Option3.item(9).Value = True Then
            !costcentermaint = 0
        End If
        
        If Option1.item(10).Value = True Then
            !attcodemaint = 2
        ElseIf Option2.item(10).Value = True Then
            !attcodemaint = 1
        ElseIf Option3.item(10).Value = True Then
            !attcodemaint = 0
        End If
        
        If Option1.item(11).Value = True Then
            !shiftdiffmaint = 2
        ElseIf Option2.item(11).Value = True Then
            !shiftdiffmaint = 1
        ElseIf Option3.item(11).Value = True Then
            !shiftdiffmaint = 0
        End If
        
        !Inactive = CKInactive.Value
        
    
        '
        ' Check Radio buttons for Shift Maintenance. tkr
        '
        
        If Option1.item(7).Value = True Then
            !ShiftMaint = 2
        ElseIf Option2.item(7).Value = True Then
            !ShiftMaint = 1
        End If
                
        !Payroll = chPayroll.item(4).Value
        !Report = chReport.item(8).Value
        !IntelliSync = chIntellisync.item(0).Value
        !RowDelete = chRowDeletion.item(0).Value
        !RowInsert = chRowInsertion.item(1).Value
        !ClockEdit = 0
        !IOEdit = 0
        !DateEdit = 0
        !MemoEdit = 0
        !DeptEdit = 0
        !trustedconnect = chkTrustedConnect.Value
        !FutureEvent = chkAllowFutureEvent
        !SchedOverride = chkAllowSchedOverride
        !TimePeriodLock = chkApplyTimePeriodLock
        !TimePeriodLockAccess = chkApplyTimePeriodLockAcess
        !PTO_Access = chkPTOaccess
        
        If optEnableEmpSel.Value = True Then
            !Enable_EmpSel = 1
        Else
            !Enable_EmpSel = 0
        End If
        
        If optEnableDeptSel.Value = True Then
            !Enable_DeptSel = 1
        Else
            !Enable_DeptSel = 0
        End If
        
        .Update
        
        SaveListItems
        SaveDeptListItems
        SaveUserSpr
        
        If frmCopyUser.CopyTimeCardProfile Then
            
            CopyTimeCardProfile
            
        End If

    End With
        
    SetEditMode False
    
    Exit Sub
    
CommitUpdate_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|CommitUpdate"
    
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
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|CancelUpdate"
    End If


End Sub

Public Sub EditRecord()

On Error GoTo EDITRECORD_ERROR
'
'   set buttons to edit mode
'
    SetEditMode KEdit
        
    Exit Sub
    
EDITRECORD_ERROR:

    SetEditMode False
    If err = 3021 Then
        MsgBox "No current record. You must add a record before editing."
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|EditRecord"
    End If

End Sub
'----------------------------------------------------------------------------------
'
' Purpose: Checks for data that the user is required to enter.  Returns True if
'          data is found, False if not found.
'
'----------------------------------------------------------------------------------
Public Function DataValidation() As Boolean

On Error GoTo LocalErr
    
    If txtFirstName = "" Then
        MsgBox ("A First Name is required before saving.")
        txtFirstName.SetFocus
        txtFirstName.SelStart = 0
        txtFirstName.SelLength = Len(Trim(txtFirstName.Text))
        DataValidation = False
        Exit Function
    End If
  
    If txtLastName = "" Then
        MsgBox ("A Last Name is required before saving.")
        txtLastName.SetFocus
        txtLastName.SelStart = 0
        txtLastName.SelLength = Len(Trim(txtLastName.Text))
        DataValidation = False
        Exit Function
    End If
  
    If txtIDNumber = "" Then
        MsgBox ("A User Logon is required before saving.")
        txtIDNumber.SetFocus
        txtIDNumber.SelStart = 0
        txtIDNumber.SelLength = Len(Trim(txtIDNumber.Text))
        DataValidation = False
        Exit Function
    End If

    If chkTrustedConnect = 0 Then
        If txtPassword = "" Then
            MsgBox ("A Password is required before saving if Trusted Connection is unchecked.")
            txtPassword.SetFocus
            txtPassword.SelStart = 0
            txtPassword.SelLength = Len(Trim(txtPassword.Text))
            DataValidation = False
            Exit Function
        End If
    End If
    
    DataValidation = True

Exit Function

LocalErr:
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUser|DataValidation"

End Function

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to set the toolbar to allow for 'Add', 'Edit',
' 'Delete', etc.
'
'--------------------------------------------------------------------------------------
Public Sub EnableDisableButtons()

Dim i As Integer
Dim editMode As Boolean

    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
  
    If gApp.UserObject.UserMain = 1 Then 'Read Only
    
        If Not (m_recSet.EOF And m_recSet.BOF) Then
            'Records are present
            For i = 1 To 2
                ACBCustMain.Tools(i).Enabled = False
            Next i
            For i = 3 To 6
                ACBCustMain.Tools(i).Enabled = True
            Next i
            For i = 7 To 9
                ACBCustMain.Tools(i).Enabled = False
            Next i
            ACBCustMain.Tools(0).Enabled = True
        Else
            'No Records present- Empty Record Set
            For i = 1 To 9
                ACBCustMain.Tools(i).Enabled = False
            Next i
            ACBCustMain.Tools(0).Enabled = False
        End If
                
        ACBCustMain.Tools(10).Enabled = False
        
    Else   ' Full Access!!!!!!
    
        If Not (m_recSet.EOF And m_recSet.BOF) Then 'Records are present
            
            If editMode = True Then
                'Edit Mode
                For i = 1 To 6
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                For i = 7 To 8
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                ACBCustMain.Tools(9).Enabled = False
                ACBCustMain.Tools(0).Enabled = False
                ACBCustMain.Tools(10).Enabled = True
            Else
                'Non-Edit mode
                For i = 1 To 6
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                For i = 7 To 8
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(9).Enabled = True
                ACBCustMain.Tools(0).Enabled = True
                ACBCustMain.Tools(10).Enabled = False
            End If
        
        Else  'No Records present- Empty Rec Set!!!
        
            If editMode = True Then
                'Edit Mode
                For i = 1 To 6
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                For i = 7 To 8
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                ACBCustMain.Tools(9).Enabled = False
                ACBCustMain.Tools(0).Enabled = False
            Else
                'Non-Edit mode
                ACBCustMain.Tools(1).Enabled = True
                For i = 2 To 9
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = False
            End If
            
            ACBCustMain.Tools(10).Enabled = False
            
        End If
        
    End If

End Sub



Public Sub DeleteRecord()
Dim result As Integer

    On Error GoTo DeleteRecord_ERROR
    
    '
    ' confirm delete
    '
    
    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub
     
    m_recSet.Delete
    DeleteTAPermissions
    
    '
    ' move to next record
    '
    
    If m_recSet.EOF = True Then
        m_recSet.MoveLast
    Else
        m_recSet.MoveNext
        If m_recSet.EOF Then
            On Error Resume Next
            m_recSet.MoveLast
        End If
    End If
    
    FillScreenwithCurrentRecord
    EnableDisableButtons
    
    Exit Sub
    
DeleteRecord_ERROR:

    FillScreenwithCurrentRecord
    EnableDisableButtons
    
    
End Sub
'--------------------------------------------------------------------------------------
'
' The purpose of this function is to move the recordset to the first record, and
' to set the toolbar buttons.
'
'--------------------------------------------------------------------------------------

Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_recSet.EOF And m_recSet.BOF) Then
        m_recSet.MoveFirst
    End If
    
    SSTab1.Tab = 0
    
Exit Sub
        
SetToBookMark_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|SetToBookMark"
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to check to see if their are any changes that need
' to be saved before exiting.
'
'--------------------------------------------------------------------------------------

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to this user?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            msValue = "ALL"
            cboAttribute.ListIndex = 0
            CancelUpdate
        End If
        
    End If

End Sub


Private Sub chAttOfficer_Click()

    sprPermissions.Col = 3
    sprPermissions.Row = 16
    
    If chAttOfficer.Value = Checked Then 'If check attendance officer, check read/write for the att. officer column. tkr
    
        sprPermissions.Text = True
        sprPermissions.Col = 2 'Remove the readonly checkbox, if there is one. tkr
        sprPermissions.Text = False
        
    Else ' Else unchecking att. officer, so remove read/write from att. officer column. tkr
    
        sprPermissions.Text = False
        
    End If

End Sub


Private Sub chkTrustedConnect_Click()

    If chkTrustedConnect = 1 Then
        
        txtPassword.BackColor = &H80000004
        txtPassword.Locked = True
        txtPassword = ""
        
    Else
    
        txtPassword.BackColor = &H80000005
        txtPassword.Enabled = True
        txtPassword.Locked = False
        
    End If
 
End Sub

Private Sub chPayOfficer_Click()
    
    sprPermissions.Col = 3
    sprPermissions.Row = 17
    
    If chPayOfficer.Value = Checked Then 'If check Payroll officer, check read/write for the pay. officer column. tkr
        
        sprPermissions.Text = True
        sprPermissions.Col = 2 'Remove the readonly checkbox, if there is one. tkr
        sprPermissions.Text = False
        
    Else ' Else unchecking pay. officer, so remove read/write from pay. officer column. tkr
        
        sprPermissions.Text = False
        
    End If
    
End Sub

Public Sub OpenDynasets(UserID As String, userType As Integer)

Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OPENDYNASETS_ERROR

'---------------------------------------------------------------------
'@@ NO User Mappings. Use ALL employees.                     |
'---------------------------------------------------------------------

whereStr = ""

AddValueFilter

SQLStr = "Select * from " & gApp.Database.Identifier & "employee T " & whereStr & msValueFilter
Set m_TempEmployeeRecSet = New ADODB.Recordset

m_TempEmployeeRecSet.Open SQLStr, gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic

If Not (m_TempEmployeeRecSet.BOF And m_TempEmployeeRecSet.EOF) Then
    InitListboxes
End If

Exit Sub
    
OPENDYNASETS_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|OpenDynasets"
    
End Sub

Public Sub InitListboxes()
Dim tempitem As listitem
    
    'stepCounter = 1
    'ShowPanel
    
    '
    ' load employees into employee list box
    '
    
    FillTargetListMappedEmployees
    FillSourceListAllEmployees
    
End Sub

Public Sub AddValueFilter()

Dim temp As String

On Error GoTo LocalErr:

    Select Case msValue
    
        Case "ALL"
        
            msValueFilter = ""
            
        Case "EMP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " where employee_class = '" & m_colValueId.item(cboValue.ListIndex + 1) & "'"
            
        Case "DEP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " where dept_id = '" & m_colValueId.item(cboValue.ListIndex + 1) & "'"
    
        Case "COS"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " where costcenter_id = '" & Trim(m_colValueId.item(cboValue.ListIndex + 1)) & "'"

        Case "ATT" '@@ Attendance Officer Filter.
        
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            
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
                
                'msValueFilter = " and badge in ("
                msValueFilter = " where badge in ("
                
                Do While Not .EOF
                
                    msValueFilter = msValueFilter & "'" & .Fields("employee_id") & "', "
                
                    .MoveNext
                Loop
                
                msValueFilter = Left(msValueFilter, Len(msValueFilter) - 2) & ")"
                
            End With
        
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|AddValueFilter"

End Sub
Private Sub cboAttribute_Click()

Dim sSql As String
Dim userType As Integer

On Error GoTo LocalErr:
    
    If m_SupressAttribute_Click Then Exit Sub
    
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
            LVEmpSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "EMP"
    
            cboValue.ListIndex = 0
            
        Case "DEPARTMENT"
    
            sSql = "select description, dept_id from " & gApp.Database.Identifier & "DEPARTMENT order by description"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "DEP"
        
            cboValue.ListIndex = 0
            
        Case "ATTENDANCE OFFICER"
        
            sSql = "select lastname, firstname, id from " & gApp.Database.Identifier & "users "
            sSql = sSql & " where attofficer = '1'"
            sSql = sSql & "order by lastname"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxTwoFields sSql, cboValue
            
            ValueComboToggle
            
            msValue = "ATT"
        
            cboValue.ListIndex = 0
            
        Case "COST CENTER"
    
            sSql = "select description, id from " & gApp.Database.Identifier & "COST_CENTER order by description"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxOneField sSql, cboValue
            
            ValueComboToggle
            
            msValue = "COS"
        
            cboValue.ListIndex = 0

    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|cboAttribute|Click"
    
End Sub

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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|cboValue|Click"

End Sub

Public Sub ValueComboToggle()

If mbFoundSome Then
    cboValue.Enabled = True
Else
    cboValue.Enabled = False
End If

End Sub
Public Sub StartProc()

Dim userType As Integer

    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection

    
    msValue = "ALL"
    m_SupressAttribute_Click = True
    cboAttribute.ListIndex = 0
    m_SupressAttribute_Click = False
    cboValue.Enabled = False
    
    OpenDynasets gApp.UserObject.UserID, userType
    

End Sub

Public Function CheckTarget(sSourceId As String) As Boolean

Dim sTargetItem As listitem
Dim temp1 As String
Dim temp2 As String

CheckTarget = False

If LVEmpTarget.listItems.Count <> 0 Then

    For Each sTargetItem In LVEmpTarget.listItems

        temp1 = sTargetItem.Tag
        temp2 = sSourceId
        
        If sSourceId = sTargetItem.Tag Then
            
            CheckTarget = True
            Exit Function
            
        End If
        
    Next sTargetItem
    
End If

End Function
Public Function CheckDeptTarget(sSourceId As String) As Boolean

Dim sTargetItem As listitem
Dim temp1 As String
Dim temp2 As String

CheckDeptTarget = False

If LVDeptTarget.listItems.Count <> 0 Then

    For Each sTargetItem In LVDeptTarget.listItems

        temp1 = sTargetItem.Tag
        temp2 = sSourceId
        
        If sSourceId = sTargetItem.Tag Then
            
            CheckDeptTarget = True
            Exit Function
            
        End If
        
    Next sTargetItem
    
End If

End Function

Public Function CheckLVEmpSourceList(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim i As Integer
Dim temp1 As String
Dim temp2 As String

CheckLVEmpSourceList = False

If LVEmpSource.listItems.Count <> 0 Then

    For i = 1 To LVEmpSource.listItems.Count
    
        temp1 = LVEmpSource.listItems(i).Tag
        temp2 = sTargetId
        
        If sTargetId = LVEmpSource.listItems(i).Tag Then
        
            CheckLVEmpSourceList = True
            Exit Function
            
        End If
        
    Next i
    
End If

End Function
Public Function CheckLVEmpSourceColl(sTargetId As String) As Boolean

Dim sSourceId As Variant
Dim temp1 As String
Dim temp2 As String

CheckLVEmpSourceColl = False

For Each sSourceId In m_colSourceId

    temp1 = sSourceId
    temp2 = sTargetId
    
    If sTargetId = sSourceId Then
        
        CheckLVEmpSourceColl = True
        Exit Function
        
    End If
        
Next sSourceId

End Function

Private Sub cmdAddEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

For Each tempitem In LVEmpSource.listItems

    If tempitem.Selected Then
    
        If InStr(1, tempitem.Tag, "#") Then
            tempitem.Tag = Right(tempitem.Tag, Len(tempitem.Tag) - 1)
        End If
        
        If CheckTarget(tempitem.Tag) = False Then
            Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = tempitem.Tag
        End If
        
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

Private Sub cmdAddAllEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

'
' add items to target
'

 For Each tempitem In LVEmpSource.listItems
 
    If CheckTarget(tempitem.Tag) = False Then
    
        Set tempitem2 = LVEmpTarget.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        tempitem2.Tag = tempitem.Tag
        
    End If
     
 Next tempitem
 
'
' remove items from source
'

For i = LVEmpSource.listItems.Count To 1 Step -1
 
    LVEmpSource.listItems.Remove i
        
Next i

End Sub

Private Sub cmdRemoveEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

    For Each tempitem In LVEmpTarget.listItems
    
        If tempitem.Selected Then
        
            Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
            tempitem2.SubItems(1) = tempitem.SubItems(1)
            tempitem2.Tag = "#" & tempitem.Tag
            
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

Private Sub cmdRemoveAllEmp_Click()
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



Private Sub LVDeptSource_DblClick()

    cmdAddDept_Click
    
End Sub

Private Sub LVDeptTarget_DblClick()

    cmdRemoveDept_Click
    
End Sub

Private Sub LVEmpSource_DblClick()
'
' add item to target
'
cmdAddEmp_Click
    
End Sub

Private Sub LVEmpTarget_DblClick()
'
' add item to target
'
cmdRemoveEmp_Click

End Sub

Private Sub opActiveAll_Click()

    'FillListBoxes
    'FillEmpListActiveFilterOnly
    'FillSourceListAllEmployees
    FillTargetListMappedEmployees
    FillSourceListAllEmployees
    
End Sub

Private Sub opActiveOnly_Click()

    'FillListBoxes
    'FillEmpListActiveFilterOnly
    'FillSourceListAllEmployees
    FillTargetListMappedEmployees
    FillSourceListAllEmployees
    
End Sub

Public Function SetEmployeeRecSetTobadge(Badge As String) As Boolean

On Error GoTo SetEmployeeRecSetTobadge_ERROR

'
' @@add alias find code
'

    If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then

        m_EmployeeRecSet.MoveFirst
        m_EmployeeRecSet.Find "badge='" + Trim(Badge) + "'", 0, adSearchForward, 0

        If Not m_EmployeeRecSet.EOF Then
            SetEmployeeRecSetTobadge = True
            Exit Function
        End If

    End If

    Exit Function

SetEmployeeRecSetTobadge_ERROR:

End Function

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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|PopComboBoxTwoFields"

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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucFutureEventWiz|PopComboBoxOneField"

End Function

Public Sub FillSourceListAllEmployees()
'uses Active option button filter only

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String
Dim bMappedEmp As Boolean
Dim sSql As String
Dim sMsg As String

On Error GoTo FillSourceListAllEmployees_ERROR
    
LVEmpSource.listItems.Clear

Set m_colSourceId = Nothing
Set m_colSourceId = New Collection

Screen.MousePointer = vbHourglass

If Not (m_TempEmployeeRecSet.BOF And m_TempEmployeeRecSet.EOF) Then
    m_TempEmployeeRecSet.MoveFirst
    
    LVEmpSource.listItems.Clear
    
    With LVEmpSource
        
        Do While Not m_TempEmployeeRecSet.EOF
                                   
            If opActiveOnly.Value Then
            
                If Not m_TempEmployeeRecSet!Inactive Then
                                            
                    If CheckTarget(Trim(m_TempEmployeeRecSet!ID)) = False Then
                    
                        Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + ", " + Trim(m_TempEmployeeRecSet!FirstName))
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                        sTemp = Trim(m_TempEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    End If
                    
                End If
                
            Else
                                
                If CheckTarget(Trim(m_TempEmployeeRecSet!ID)) = False Then
                
                    Set tempitem = .listItems.Add(, , Trim(m_TempEmployeeRecSet!Lastname) + ", " + Trim(m_TempEmployeeRecSet!FirstName))
                    tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                    tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                    sTemp = Trim(m_TempEmployeeRecSet!ID)
                    m_colSourceId.Add sTemp
                    
                End If
                            
            End If
            
            m_TempEmployeeRecSet.MoveNext
    
        Loop
    
    End With

End If

Screen.MousePointer = vbDefault

Exit Sub

FillSourceListAllEmployees_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|FillSourceListAllEmployees"
    
End Sub

Public Sub FillTargetListMappedEmployees()

'   Call this method before you fill the source list view (FillSourceListAllEmployees)!
'   FillSourceListAllEmployees checks against the Target list view
'   when filling the Source list view.

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String
Dim bMappedEmp As Boolean
Dim sSql As String
Dim sMsg As String
Dim m_TargetEmployeeRecSet As ADODB.Recordset

On Error GoTo FillTargetListMappedEmployees_ERROR
    
    Set m_TargetEmployeeRecSet = Nothing
    Set m_TargetEmployeeRecSet = New ADODB.Recordset
    
    m_TargetEmployeeRecSet.CursorLocation = adUseClient
    m_TargetEmployeeRecSet.LockType = adLockOptimistic
    m_TargetEmployeeRecSet.CursorType = adOpenKeyset
    
    sSql = "Select * from " & gApp.Database.Identifier & ""
    sSql = sSql & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
    sSql = sSql & "where USER_EMPLOYEE_MAP.Users_ID='" & Trim(m_recSet!ID) & "' "
    sSql = sSql & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "

    m_TargetEmployeeRecSet.Open sSql, gApp.Database.ADOConnection
    
    LVEmpTarget.listItems.Clear
    
    Screen.MousePointer = vbHourglass

If Not (m_TargetEmployeeRecSet.BOF And m_TargetEmployeeRecSet.EOF) Then
    m_TargetEmployeeRecSet.MoveFirst
    
    With LVEmpTarget
        
        Do While Not m_TargetEmployeeRecSet.EOF
                                   
            If opActiveOnly.Value Then
            
                If Not m_TargetEmployeeRecSet!Inactive Then
                
                    If CheckTarget(Trim(m_TargetEmployeeRecSet!ID)) = False Then
                                            
                        Set tempitem = .listItems.Add(, , Trim(m_TargetEmployeeRecSet!Lastname) + ", " + Trim(m_TargetEmployeeRecSet!FirstName))
                        tempitem.SubItems(1) = m_TargetEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TargetEmployeeRecSet!ID)
                        sTemp = Trim(m_TargetEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    End If
                    
                End If
                
            Else
                                
                    If CheckTarget(Trim(m_TargetEmployeeRecSet!ID)) = False Then
                    
                        Set tempitem = .listItems.Add(, , Trim(m_TargetEmployeeRecSet!Lastname) + ", " + Trim(m_TargetEmployeeRecSet!FirstName))
                        tempitem.SubItems(1) = m_TargetEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TargetEmployeeRecSet!ID)
                        sTemp = Trim(m_TargetEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    End If
                            
            End If
            
            m_TargetEmployeeRecSet.MoveNext
    
        Loop
    
    End With

End If

Screen.MousePointer = vbDefault

Exit Sub

FillTargetListMappedEmployees_ERROR:

    Screen.MousePointer = vbDefault
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|FillTargetListMappedEmployees"
    
End Sub

Private Sub SaveListItems()

Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim sSql As String

On Error GoTo LocalErr:

    '
    ' Delete current entries from the database
    '
    
    sSql = "delete from " & gApp.Database.Identifier & "User_Employee_Map where "
    sSql = sSql & "users_id= '" + Trim(m_recSet!ID) + "'"
    
    gApp.Database.ADOConnection.Execute sSql
    
    '
    ' Send inserts to the database
    '
    For Each tempitem In LVEmpTarget.listItems
            
        sSql = "Insert into " & gApp.Database.Identifier & "User_Employee_Map "
        sSql = sSql & "Values('" & Trim(m_recSet!ID) & "','" & Trim(tempitem.SubItems(1)) & "')"
        'sSql = sSql & "Values('" & Trim(m_recSet!ID) & "','" & Trim(tempitem.Tag) & "')"
        
        gApp.Database.ADOConnection.Execute sSql
            
    Next tempitem
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|SaveListItems"
            
End Sub

Private Sub SaveDeptListItems()

Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim sSql As String

On Error GoTo SaveDeptListItems_ERROR:

    '
    ' Delete current entries from the database
    '
    
    sSql = "delete from " & gApp.Database.Identifier & "USER_DEPT_MAP where "
    sSql = sSql & "users_id= '" + Trim(m_recSet!ID) + "'"
    
    gApp.Database.ADOConnection.Execute sSql
    
    '
    ' Send inserts to the database
    '
    For Each tempitem In LVDeptTarget.listItems
            
        sSql = "Insert into " & gApp.Database.Identifier & "USER_DEPT_MAP "
        'sSql = sSql & "Values('" & Trim(m_recSet!id) & "','" & Trim(tempitem.SubItems(1)) & "')"
        sSql = sSql & "Values('" & Trim(m_recSet!ID) & "','" & Trim(tempitem.Tag) & "')"
        
        gApp.Database.ADOConnection.Execute sSql
            
    Next tempitem
    
Exit Sub

SaveDeptListItems_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|SaveDeptListItems"
            
End Sub

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue
    
End Property

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue
    
End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue
    
End Property

Public Property Let CopyUserRecSet(ByVal vNewValue As Variant)

    Set m_CopyUserRecSet = vNewValue
    
End Property

'-------------------------------------------------------------------------------------
'
' The purpose of this sub is to save the user spread.
'
'--------------------------------------------------------------------------------------

Public Sub SaveUserSpr()
Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim SelectedRow As Boolean
Dim intFieldNum As Integer

On Error GoTo LocalErr:

    If Not (Employee_Permissions_MapRecSet.BOF And Employee_Permissions_MapRecSet.EOF) Then
    
        Employee_Permissions_MapRecSet.MoveFirst
        
    Else ' First time the user's permissions have been entered. rdh

        Employee_Permissions_MapRecSet.AddNew
        
        '
        'Insert User ID into table. rdh
        '
        
        Employee_Permissions_MapRecSet.Fields(0) = txtIDNumber
        
    End If
    
    '
    ' Send inserts to the database
    '
    
    With sprPermissions
    
        For i = 1 To .MaxRows
            
            .Row = i
            
            .Col = 2 'Read Only column. rdh
            SelectedRow = CBool(.Value) 'Checking to make sure read property is checked. tkr
            intFieldNum = (CInt((i - 1) * 3 + .Col))
            Employee_Permissions_MapRecSet.Fields(intFieldNum) = .Text
            
            .Col = 3 'Read/Write column. rdh
            intFieldNum = (CInt((i - 1) * 3 + .Col))
            Employee_Permissions_MapRecSet.Fields(intFieldNum) = .Text
            
            If Not SelectedRow Then 'If read isn't checked, see if write is checked. tkr
                
                SelectedRow = CBool(.Value)
                
            End If
            
            .Col = 4 'Show column. rdh
            intFieldNum = (CInt((i - 1) * 3 + .Col))
            If .Text = 1 Then
                Employee_Permissions_MapRecSet.Fields(intFieldNum) = 0
            Else
                Employee_Permissions_MapRecSet.Fields(intFieldNum) = 1
            End If
            
            If Not SelectedRow Then  'If read and write aren't checked, see if hide is checked. rdh
                
                SelectedRow = CBool(.Value)
                
            End If
    
        Next i
        
    End With

    Employee_Permissions_MapRecSet.Update
    
Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|SaveUserSpr"

End Sub

'-------------------------------------------------------------------------------------
'
' The purpose of this sub is to fill the user spread based on which permissions (users) are
' assigned to this employee.
'
'-------------------------------------------------------------------------------------

Public Sub FillUserSPR()

Dim DynArray() As String
Dim intI As Integer
Dim intK As Integer
Dim intC As Integer
Dim sSql As String

Dim m_Utility As cUtility

On Error GoTo LocalErr:

    sprPermissions.MaxRows = 0
    
    If m_recSet.BOF And m_recSet.EOF Then Exit Sub
    
    '
    ' Run query to pull back all permissions assigned to the user. rdh
    '
    
    Set Employee_Permissions_MapRecSet = New ADODB.Recordset
    Employee_Permissions_MapRecSet.CursorLocation = adUseClient
    Employee_Permissions_MapRecSet.CursorType = adOpenKeyset
    Employee_Permissions_MapRecSet.LockType = adLockOptimistic
    
    sSql = "Select * from " & gApp.Database.Identifier & "Employee_Permissions where "
    sSql = sSql & "Users_ID='" & m_recSet!ID & "'"
    
    Employee_Permissions_MapRecSet.Open sSql, gApp.Database.ADOConnection
    
    '
    ' Add Read/Write/Hide Values to Spread if the user has permissions. rdh
    '
    
    intC = 2
    
    If Not (Employee_Permissions_MapRecSet.EOF And Employee_Permissions_MapRecSet.BOF) Then
    
               
       For intI = 1 To 24
       
           sprPermissions.MaxRows = sprPermissions.MaxRows + 1
           sprPermissions.Row = intI
           
           '
           ' Read column. rdh
           ' Values must be converted to I's for Oracle. tb.
           sprPermissions.Col = 2
           sprPermissions.Text = CInt(Employee_Permissions_MapRecSet.Fields(intC).Value)
           intC = intC + 1
           
           '
           ' Write column. rdh
           ' Values must be converted to I's for Oracle. tb.
           sprPermissions.Col = 3
           sprPermissions.Text = CInt(Employee_Permissions_MapRecSet.Fields(intC).Value)
           intC = intC + 1
           
           '
           ' Show column. rdh
           ' Values must be converted to I's for Oracle. tb.
           sprPermissions.Col = 4
           
            If Employee_Permissions_MapRecSet.Fields(intC).Value Then
                sprPermissions.Text = 0
            Else
                sprPermissions.Text = 1
            End If
            
           intC = intC + 1

           '
           ' Column Name column. rdh
           '
           sprPermissions.Col = 1
    
           Select Case intK
               
               Case 0
                   sprPermissions.Text = "Badge #"
               Case 1
                   sprPermissions.Text = "Pay Date"
               Case 2
                   sprPermissions.Text = "Scheduled Date In"
               Case 3
                   sprPermissions.Text = "Actual Date In"
               Case 4
                   sprPermissions.Text = "Pay Date In"
               Case 5
                   sprPermissions.Text = "Scheduled Time In"
               Case 6
                   sprPermissions.Text = "Actual Time In"
               Case 7
                   sprPermissions.Text = "Pay Time In"
               Case 8
                   sprPermissions.Text = "Scheduled Date Out"
               Case 9
                   sprPermissions.Text = "Actual Date Out"
               Case 10
                   sprPermissions.Text = "Pay Date Out"
               Case 11
                   sprPermissions.Text = "Scheduled Time Out"
               Case 12
                   sprPermissions.Text = "Actual Time Out"
               Case 13
                   sprPermissions.Text = "Pay Time Out"
               Case 14
                   sprPermissions.Text = "Clock Hours"
               Case 15
                   sprPermissions.Text = "Attendance Off. Hours"
               Case 16
                   sprPermissions.Text = "Payroll Off. Hours"
               Case 17
                   sprPermissions.Text = "Paycode"
               Case 18
                   sprPermissions.Text = "Attendance Code"
               Case 19
                   sprPermissions.Text = "Department"
               Case 20
                   sprPermissions.Text = "Memo"
               Case 21
                   sprPermissions.Text = "State"
               Case 22
                   sprPermissions.Text = "Cost Center"
               Case 23
                   sprPermissions.Text = "Job Code"

           End Select
           
           intK = intK + 1
           sprPermissions.Lock = True
           
       Next
                                      
    Else 'This user hasn't been set up before, so create defaults in the spread. tkr
    
           For intI = 1 To 24
        
               sprPermissions.MaxRows = sprPermissions.MaxRows + 1
               sprPermissions.Row = sprPermissions.MaxRows
                
               sprPermissions.Row = intI
               sprPermissions.Col = 2
               sprPermissions.Text = Checked   'tb
               sprPermissions.Col = 3
               sprPermissions.Text = Unchecked
               sprPermissions.Col = 4
               sprPermissions.Text = Unchecked
    
               '
               ' Column Name column. rdh
               '
               sprPermissions.Col = 1
       
               Select Case intK
                   
                    Case 0
                       sprPermissions.Text = "Badge #"
                    Case 1
                       sprPermissions.Text = "Pay Date"
                    Case 2
                       sprPermissions.Text = "Scheduled Date In"
                    Case 3
                       sprPermissions.Text = "Actual Date In"
                    Case 4
                       sprPermissions.Text = "Pay Date In"
                    Case 5
                       sprPermissions.Text = "Scheduled Time In"
                    Case 6
                       sprPermissions.Text = "Actual Time In"
                    Case 7
                       sprPermissions.Text = "Pay Time In"
                    Case 8
                       sprPermissions.Text = "Scheduled Date Out"
                    Case 9
                       sprPermissions.Text = "Actual Date Out"
                    Case 10
                       sprPermissions.Text = "Pay Date Out"
                    Case 11
                       sprPermissions.Text = "Scheduled Time Out"
                    Case 12
                       sprPermissions.Text = "Actual Time Out"
                    Case 13
                       sprPermissions.Text = "Pay Time Out"
                    Case 14
                       sprPermissions.Text = "Clock Hours"
                    Case 15
                       sprPermissions.Text = "Attendance Off. Hours"
                    Case 16
                       sprPermissions.Text = "Payroll Off. Hours"
                    Case 17
                       sprPermissions.Text = "Paycode"
                    Case 18
                        sprPermissions.Text = "Attendance Code"
                    Case 19
                       sprPermissions.Text = "Department"
                    Case 20
                       sprPermissions.Text = "Memo"
                    Case 21
                       sprPermissions.Text = "State"
                    Case 22
                        sprPermissions.Text = "Cost Center"
                    Case 23
                        sprPermissions.Text = "Job Code"
               End Select
              
               intK = intK + 1
               sprPermissions.Lock = True
    
       Next
       
    End If
    
        
Exit Sub

LocalErr:

    sprPermissions.MaxRows = 0
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|FillUserSPR"

End Sub

Public Sub CopyUser()

    
    frmCopyUser.UserRecSet = m_CopyUserRecSet
    frmCopyUser.StartProc
    frmCopyUser.FillUserSPR
    frmCopyUser.Show 1
    
    If frmCopyUser.OK Then
    
        If m_Mode = KAdd Then
            ClearScreenFromCopyUser
        End If
        
        If frmCopyUser.CopyGeneralPerm Then
        
            CopyGeneralPerm
            
        End If
        
        If frmCopyUser.CopyTimeCardPerm Then
        
            CopyTimeCardPerm
            
        End If
        
        If frmCopyUser.CopyEmployeeMap Then
        
            CopyEmployeeMap
            
        End If
    
        If frmCopyUser.CopyDepartmentMap Then
        
            CopyDepartmentMap
            
        End If
   

    End If
    
End Sub

Public Sub CopyGeneralPerm()

Dim CopyUserRecSet As ADODB.Recordset
'Dim sUserID As String
Dim sSql As String
    
On Error GoTo CopyGeneralPerm_ERROR:

    Set CopyUserRecSet = New ADODB.Recordset
    
    CopyUserRecSet.CursorLocation = adUseClient
    CopyUserRecSet.CursorType = adOpenStatic
    CopyUserRecSet.LockType = adLockReadOnly
    
    sSql = "select * from USERS where id= '" & Trim(frmCopyUser.UserID) & "'"
    
    CopyUserRecSet.Open sSql, gApp.Database.ADOConnection

    With CopyUserRecSet
    
        If Not (.EOF And .BOF) Then
        
            chAttOfficer.Value = Trim(!AttOfficer)
            chPayOfficer.Value = Trim(!PayOfficer)
                    
            ' Set Radio buttons for User Maintenance.
            
            If !UserMaint = 2 Then
                Option1.item(0).Value = True
            ElseIf !UserMaint = 1 Then
                Option2.item(0).Value = True
            ElseIf !UserMaint = 0 Then
                Option3.item(0).Value = True
            End If

            ' Set Radio buttons for Associate Maintenance.
            
            If !AssocMaint = 2 Then
                Option1.item(1).Value = True
            ElseIf !AssocMaint = 1 Then
                Option2.item(1).Value = True
            ElseIf !AssocMaint = 0 Then
                Option3.item(1).Value = True
            End If
            
            ' Set Radio buttons for PayCode Maintenance.
            
            If !PaycodeMaint = 2 Then
                Option1.item(2).Value = True
            ElseIf !PaycodeMaint = 1 Then
                Option2.item(2).Value = True
            ElseIf !PaycodeMaint = 0 Then
                Option3.item(2).Value = True
            End If

            ' Set Radio buttons for Scheduler Maintenance.
            
            If !SchedMaint = 2 Then
                Option1.item(3).Value = True
            ElseIf !SchedMaint = 1 Then
                Option2.item(3).Value = True
            End If
            
            ' Set Radio buttons for Employee Class Maintenance.
            
            If !EmplMaint = 2 Then
                Option1.item(4).Value = True
            ElseIf !EmplMaint = 1 Then
                Option2.item(4).Value = True
            ElseIf !EmplMaint = 0 Then
                Option3.item(4).Value = True
            End If

            ' Set Radio buttons for Department Maintenance.
            
            If !DeptMaint = 2 Then
                Option1.item(5).Value = True
            ElseIf !DeptMaint = 1 Then
                Option2.item(5).Value = True
            ElseIf !DeptMaint = 0 Then
                Option3.item(5).Value = True
            End If

            ' Set Radio buttons for System Configuration.
            
            If !SystemMaint = 2 Then
                Option1.item(6).Value = True
            ElseIf !SystemMaint = 1 Then
                Option2.item(6).Value = True
            ElseIf !SystemMaint = 0 Then
                Option3.item(6).Value = True
            End If
            
            If !payperiodMaint = 2 Then
                Option1.item(8).Value = True
            ElseIf !payperiodMaint = 1 Then
                Option2.item(8).Value = True
            ElseIf !payperiodMaint = 0 Then
                Option3.item(8).Value = True
            End If
            
            If !costcentermaint = 2 Then
                Option1.item(9).Value = True
            ElseIf !costcentermaint = 1 Then
                Option2.item(9).Value = True
            ElseIf !costcentermaint = 0 Then
                Option3.item(9).Value = True
            End If
            
            If !attcodemaint = 2 Then
                Option1.item(10).Value = True
            ElseIf !attcodemaint = 1 Then
                Option2.item(10).Value = True
            ElseIf !attcodemaint = 0 Then
                Option3.item(10).Value = True
            End If
            
             If !shiftdiffmaint = 2 Then
                Option1.item(11).Value = True
            ElseIf !shiftdiffmaint = 1 Then
                Option2.item(11).Value = True
            ElseIf !shiftdiffmaint = 0 Then
                Option3.item(11).Value = True
            End If
           
            ' Set Radio buttons for Shift Maintenance.
            
            If !ShiftMaint = 2 Then
                Option1.item(7).Value = True
            ElseIf !ShiftMaint = 1 Then
                Option2.item(7).Value = True
            End If
            
            If !ShiftMaint = 2 Then
                Option1.item(7).Value = True
            ElseIf !ShiftMaint = 1 Then
                Option2.item(7).Value = True
            End If
            
            If !ShiftMaint = 2 Then
                Option1.item(7).Value = True
            ElseIf !ShiftMaint = 1 Then
                Option2.item(7).Value = True
            End If

            chPayroll.item(4).Value = !Payroll
            chReport.item(8).Value = !Report
            chIntellisync.item(0).Value = !IntelliSync
            chRowDeletion.item(0).Value = !RowDelete
            chRowInsertion.item(1).Value = !RowInsert
            chkTrustedConnect.Value = !trustedconnect
            chkAllowFutureEvent = !FutureEvent
            chkAllowSchedOverride = !SchedOverride
            chkApplyTimePeriodLock = !TimePeriodLock
            chkPTOaccess = !PTO_Access
            
            If !Enable_EmpSel = 1 Then
                optEnableEmpSel.Value = True
            Else
                optEnableEmpSel.Value = False
            End If
            
            If !Enable_DeptSel = 1 Then
                optEnableDeptSel.Value = True
            Else
                optEnableDeptSel.Value = False
            End If


            If chkTrustedConnect = 1 Then
                txtPassword.BackColor = &H80000004
                txtPassword.Locked = True
                txtPassword = ""
            Else
                txtPassword.BackColor = &H80000005
                txtPassword.Enabled = True
                txtPassword.Locked = False
            End If

            
        End If
        
    End With
     
Exit Sub
CopyGeneralPerm_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|CopyGeneralPerm"

End Sub

Public Sub CopyTimeCardPerm()

Dim DynArray() As String
Dim intI As Integer
Dim intK As Integer
Dim intC As Integer
Dim sSql As String
Dim CopyTimeCardRecSet As ADODB.Recordset

Dim m_Utility As cUtility

On Error GoTo CopyTimeCardPerm_ERROR:

    sprPermissions.MaxRows = 0
    
    If m_recSet.BOF And m_recSet.EOF Then Exit Sub

    ' Run query to pull back all permissions assigned to the user.

    Set CopyTimeCardRecSet = New ADODB.Recordset
    
    CopyTimeCardRecSet.CursorLocation = adUseClient
    CopyTimeCardRecSet.CursorType = adOpenStatic
    CopyTimeCardRecSet.LockType = adLockReadOnly
    
    sSql = "Select * from " & gApp.Database.Identifier & "Employee_Permissions where "
    sSql = sSql & "Users_ID='" & Trim(frmCopyUser.UserID) & "'"
    
    CopyTimeCardRecSet.Open sSql, gApp.Database.ADOConnection

    intC = 2
    
    If Not (CopyTimeCardRecSet.EOF And CopyTimeCardRecSet.BOF) Then
                  
        For intI = 1 To 24
        
            sprPermissions.MaxRows = sprPermissions.MaxRows + 1
            sprPermissions.Row = intI
            
            ' Read column.
            ' Values must be converted to I's for Oracle. tb.
            sprPermissions.Col = 2
            sprPermissions.Text = CInt(CopyTimeCardRecSet.Fields(intC).Value)
            intC = intC + 1
            
            ' Write column.
            ' Values must be converted to I's for Oracle. tb.
            sprPermissions.Col = 3
            sprPermissions.Text = CInt(CopyTimeCardRecSet.Fields(intC).Value)
            intC = intC + 1

            ' Show column.
            ' Values must be converted to I's for Oracle. tb.
            sprPermissions.Col = 4
            
             If CopyTimeCardRecSet.Fields(intC).Value Then
                 sprPermissions.Text = 0
             Else
                 sprPermissions.Text = 1
             End If
             
            intC = intC + 1

            ' Column Name column.

            sprPermissions.Col = 1
        
            Select Case intK
                
                Case 0
                    sprPermissions.Text = "Badge #"
                Case 1
                    sprPermissions.Text = "Pay Date"
                Case 2
                    sprPermissions.Text = "Scheduled Date In"
                Case 3
                    sprPermissions.Text = "Actual Date In"
                Case 4
                    sprPermissions.Text = "Pay Date In"
                Case 5
                    sprPermissions.Text = "Scheduled Time In"
                Case 6
                    sprPermissions.Text = "Actual Time In"
                Case 7
                    sprPermissions.Text = "Pay Time In"
                Case 8
                    sprPermissions.Text = "Scheduled Date Out"
                Case 9
                    sprPermissions.Text = "Actual Date Out"
                Case 10
                    sprPermissions.Text = "Pay Date Out"
                Case 11
                    sprPermissions.Text = "Scheduled Time Out"
                Case 12
                    sprPermissions.Text = "Actual Time Out"
                Case 13
                    sprPermissions.Text = "Pay Time Out"
                Case 14
                    sprPermissions.Text = "Clock Hours"
                Case 15
                    sprPermissions.Text = "Attendance Off. Hours"
                Case 16
                    sprPermissions.Text = "Payroll Off. Hours"
                Case 17
                    sprPermissions.Text = "Paycode"
                Case 18
                    sprPermissions.Text = "Department"
                Case 19
                    sprPermissions.Text = "Memo"
                Case 20
                    sprPermissions.Text = "State"
                Case 21
                    sprPermissions.Text = "Cost Center"
                Case 22
                    sprPermissions.Text = "Attendance Code"
                Case 23
                    sprPermissions.Text = "Job Code"
        
            End Select
            
            intK = intK + 1
            sprPermissions.Lock = True
            
        Next
               
    End If
        
Exit Sub
CopyTimeCardPerm_ERROR:

    sprPermissions.MaxRows = 0
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|CopyTimeCardPerm"

End Sub

Public Sub CopyEmployeeMap()

    FillTargetListCopyMappedEmployees
    FillSourceListAllEmployees
    
End Sub

Public Sub CopyDepartmentMap()

    FillTargetListCopyMappedDepts
    FillSourceListAllDepts
    
End Sub


Public Sub CopyTimeCardProfile()

Dim CopyTCProfileRecSet As ADODB.Recordset
Dim sSql As String
Dim iFieldCnt As Integer
Dim i As Integer
Dim temp As Integer
Dim m_Utility As New cUtility

    If Trim(txtIDNumber.Text = "") Then
        MsgBox "Set the Logon ID before copying from another user's permissions"
        Exit Sub
    End If

    Set CopyTCProfileRecSet = New ADODB.Recordset
    
    CopyTCProfileRecSet.CursorLocation = adUseClient
    CopyTCProfileRecSet.CursorType = adOpenStatic
    CopyTCProfileRecSet.LockType = adLockReadOnly
    
    sSql = "Select * from " & gApp.Database.Identifier & "TIMEEDITPROFILES where "
    sSql = sSql & "Users_ID='" & Trim(frmCopyUser.UserID) & "'"
    
    CopyTCProfileRecSet.Open sSql, gApp.Database.ADOConnection
    
    iFieldCnt = 53

    If Not (CopyTCProfileRecSet.EOF And CopyTCProfileRecSet.BOF) Then
    
        CopyTCProfileRecSet.MoveFirst
        
        Do While Not CopyTCProfileRecSet.EOF
        
            sSql = "'" & CopyTCProfileRecSet.Fields(2) & "',"
            sSql = sSql & "'" & Trim(m_Utility.UTReplaceChars(CopyTCProfileRecSet.Fields(3), "'", "`")) & " ',"
            sSql = sSql & CStr(CInt(CopyTCProfileRecSet.Fields(4))) & ","
            
            For i = 5 To iFieldCnt - 1
                
                If i < 28 Then
                    If CopyTCProfileRecSet.Fields(i) Then
                        temp = 1
                    Else
                        temp = 0
                    End If
                Else
                    temp = CopyTCProfileRecSet.Fields(i)
                End If
                
                If Not i = 53 Then
                
                    sSql = sSql & "" & temp & ","
                    
                Else
                
                    sSql = sSql & "" & temp & ")"
                    
                End If
                
            Next i
            
            sSql = "Insert TIMEEDITPROFILES values ('" & Trim(txtIDNumber.Text) & "'," & sSql
            
            gApp.Database.ADOConnection.Execute sSql
                
            CopyTCProfileRecSet.MoveNext
            
        Loop
        
    End If
    
End Sub

Public Sub SaveTCProfile()

Dim sSql As String

On Error GoTo SaveTCProfile_ERROR

    sSql = "Insert TIMEEDITPROFILES values ('" & Trim(m_recSet!ID) & "',"
    m_TCProfileInsertSQL = sSql & m_TCProfileInsertSQL
    
    gApp.Database.ADOConnection.Execute m_TCProfileInsertSQL
    
Exit Sub

SaveTCProfile_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|SaveTCProfile"

End Sub

Public Sub FillTargetListCopyMappedEmployees() 'uses Active option button filter only


'   Call this method before you fill the source list view (FillSourceListAllEmployees)!
'   FillSourceListAllEmployees checks against the Target list view
'   when filling the Source list view.

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String
Dim bMappedEmp As Boolean
Dim sSql As String
Dim sMsg As String
Dim m_TargetEmployeeRecSet As ADODB.Recordset

On Error GoTo FillTargetListCopyMappedEmployees_ERROR
    
    Set m_TargetEmployeeRecSet = Nothing
    Set m_TargetEmployeeRecSet = New ADODB.Recordset
    
    m_TargetEmployeeRecSet.CursorLocation = adUseClient
    m_TargetEmployeeRecSet.LockType = adLockOptimistic
    m_TargetEmployeeRecSet.CursorType = adOpenKeyset
    
    sSql = "Select * from " & gApp.Database.Identifier & ""
    sSql = sSql & "EMPLOYEE, " & gApp.Database.Identifier & "USER_EMPLOYEE_MAP "
    sSql = sSql & "where USER_EMPLOYEE_MAP.Users_ID='" & Trim(frmCopyUser.UserID) & "' "
    sSql = sSql & "and USER_EMPLOYEE_MAP.employee_ID=EMPLOYEE.badge "

    m_TargetEmployeeRecSet.Open sSql, gApp.Database.ADOConnection
    
    LVEmpTarget.listItems.Clear
    
    Screen.MousePointer = vbHourglass

If Not (m_TargetEmployeeRecSet.BOF And m_TargetEmployeeRecSet.EOF) Then
    m_TargetEmployeeRecSet.MoveFirst
    
    With LVEmpTarget
        
        Do While Not m_TargetEmployeeRecSet.EOF
                                   
            If opActiveOnly.Value Then
            
                If Not m_TargetEmployeeRecSet!Inactive Then
                                            
                    Set tempitem = .listItems.Add(, , Trim(m_TargetEmployeeRecSet!Lastname) + ", " + Trim(m_TargetEmployeeRecSet!FirstName))
                    tempitem.SubItems(1) = m_TargetEmployeeRecSet!Badge
                    tempitem.Tag = Trim(m_TargetEmployeeRecSet!ID)
                    sTemp = Trim(m_TargetEmployeeRecSet!ID)
                    m_colSourceId.Add sTemp
                    
                End If
                
            Else
                                
                Set tempitem = .listItems.Add(, , Trim(m_TargetEmployeeRecSet!Lastname) + ", " + Trim(m_TargetEmployeeRecSet!FirstName))
                tempitem.SubItems(1) = m_TargetEmployeeRecSet!Badge
                tempitem.Tag = Trim(m_TargetEmployeeRecSet!ID)
                sTemp = Trim(m_TargetEmployeeRecSet!ID)
                m_colSourceId.Add sTemp
                            
            End If
            
            m_TargetEmployeeRecSet.MoveNext
    
        Loop
    
    End With

End If

Screen.MousePointer = vbDefault

Exit Sub

FillTargetListCopyMappedEmployees_ERROR:

    Screen.MousePointer = vbDefault
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|FillTargetListCopyMappedEmployees"
    
End Sub
Public Sub FillTargetListCopyMappedDepts()

'   Call this method before you fill the source list view (FillSourceListAllDepts)!
'   FillSourceListAllDepts checks against the Target list view
'   when filling the Source list view.

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String
Dim bMappedEmp As Boolean
Dim sSql As String
Dim sMsg As String
Dim m_TargetDeptRecSet As ADODB.Recordset

On Error GoTo FillTargetListCopyMappedDepts_ERROR
    
    Set m_TargetDeptRecSet = Nothing
    Set m_TargetDeptRecSet = New ADODB.Recordset
    
    m_TargetDeptRecSet.CursorLocation = adUseClient
    m_TargetDeptRecSet.LockType = adLockOptimistic
    m_TargetDeptRecSet.CursorType = adOpenKeyset
    
    sSql = "Select * from " & gApp.Database.Identifier & ""
    sSql = sSql & "DEPARTMENT, " & gApp.Database.Identifier & "USER_DEPT_MAP "
    sSql = sSql & "where USER_DEPT_MAP.Users_ID='" & Trim(frmCopyUser.UserID) & "' "
    sSql = sSql & "and USER_DEPT_MAP.dept_ID=DEPARTMENT.dept_id "

    m_TargetDeptRecSet.Open sSql, gApp.Database.ADOConnection
    
    LVDeptTarget.listItems.Clear
    
    Screen.MousePointer = vbHourglass

If Not (m_TargetDeptRecSet.BOF And m_TargetDeptRecSet.EOF) Then
    m_TargetDeptRecSet.MoveFirst
    
    With LVDeptTarget
        
        Do While Not m_TargetDeptRecSet.EOF
                                
            Set tempitem = .listItems.Add(, , Trim(m_TargetDeptRecSet!Description))
            'tempitem.SubItems(1) = Trim(m_TargetDeptRecSet!Dept_ID)
            tempitem.Tag = Trim(m_TargetDeptRecSet!Dept_ID)
                        
            m_TargetDeptRecSet.MoveNext
    
        Loop
    
    End With

End If

Screen.MousePointer = vbDefault

Exit Sub

FillTargetListCopyMappedDepts_ERROR:

    Screen.MousePointer = vbDefault
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|FillTargetListCopyMappedDepts"
    
End Sub


Public Sub DeleteTAPermissions()
Dim strSQL As String

On Error GoTo LocalErr:

strSQL = "delete from " & gApp.Database.Identifier & "employee_permissions where rtrim(users_id) = '" & Trim(txtIDNumber.Text) & "'"

gApp.Database.ADOConnection.Execute strSQL

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucUserMain|DeleteTAPermissions"

End Sub


Private Sub sprPermissions_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

    With sprPermissions
    
        .Row = Row
        .Col = Col
        
        Select Case Col
        
            Case 2  'Read Only column
            
                If .Text = 1 Then
                    .Col = 3
                    .Text = 0
                End If
                
            Case 3 'Read/Write Column
            
                If .Text = 1 Then
                    .Col = 2
                    .Text = 0
                End If
                
        End Select
                
    End With
    
End Sub

Private Sub txtFirstName_GotFocus()

    txtFirstName.SelStart = 0
    txtFirstName.SelLength = Len(Trim(txtFirstName.Text))
    
End Sub
Private Sub txtLastName_GotFocus()

    txtLastName.SelStart = 0
    txtLastName.SelLength = Len(Trim(txtLastName.Text))
    
End Sub
Private Sub txtIDNumber_GotFocus()

    txtIDNumber.SelStart = 0
    txtIDNumber.SelLength = Len(Trim(txtIDNumber.Text))
    
End Sub
Private Sub txtPassword_GotFocus()

    txtPassword.SelStart = 0
    txtPassword.SelLength = Len(Trim(txtPassword.Text))
    
End Sub
Private Sub txtEmail_GotFocus()

    txtEmail.SelStart = 0
    txtEmail.SelLength = Len(Trim(txtEmail.Text))
    
End Sub

Private Sub txtFirstName_Change()

lblUserName(0) = txtLastName & ", " & txtFirstName
lblUserName(1) = txtLastName & ", " & txtFirstName
lblUserName(2) = txtLastName & ", " & txtFirstName

End Sub

Private Sub txtLastName_Change()

lblUserName(0) = txtLastName & ", " & txtFirstName
lblUserName(1) = txtLastName & ", " & txtFirstName
lblUserName(2) = txtLastName & ", " & txtFirstName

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

Public Sub FillSourceListAllDepts()

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String

On Error GoTo FILLDepartmentLIST_ERROR

    LVDeptSource.listItems.Clear
    
    If m_DeptRecSet.EOF And m_DeptRecSet.BOF Then
        Exit Sub
    End If
   
    m_DeptRecSet.MoveFirst
    
    With LVDeptSource
    
        Do While Not m_DeptRecSet.EOF

            If CheckDeptTarget(Trim(m_DeptRecSet!Dept_ID)) = False Then
            
                Set tempitem = .listItems.Add(, , Trim(m_DeptRecSet!Description))
                'tempitem.SubItems(1) = Trim(m_DeptRecSet!Dept_ID)
                tempitem.Tag = Trim(m_DeptRecSet!Dept_ID)
                
            End If
            
            m_DeptRecSet.MoveNext
                            
        Loop
    
    End With
    
Exit Sub
    
FILLDepartmentLIST_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmReportWizard|FillDepartmentList"
    
End Sub

Public Sub FillTargetListMappedDepts() 'uses Active option button filter only

'   Call this method before you fill the source list view (FillSourceListAllDepts)!
'   FillSourceListAllDepts checks against the Target list view
'   when filling the Source list view.

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String
Dim bMappedEmp As Boolean
Dim sSql As String
Dim sMsg As String
Dim m_TargetDeptRecSet As ADODB.Recordset

On Error GoTo FillTargetListMappedDepts_ERROR
    
    Set m_TargetDeptRecSet = Nothing
    Set m_TargetDeptRecSet = New ADODB.Recordset
    
    m_TargetDeptRecSet.CursorLocation = adUseClient
    m_TargetDeptRecSet.LockType = adLockOptimistic
    m_TargetDeptRecSet.CursorType = adOpenKeyset
    
    sSql = "Select * from " & gApp.Database.Identifier & ""
    sSql = sSql & "DEPARTMENT, " & gApp.Database.Identifier & "USER_DEPT_MAP "
    sSql = sSql & "where USER_DEPT_MAP.Users_ID='" & Trim(m_recSet!ID) & "' "
    sSql = sSql & "and USER_DEPT_MAP.dept_ID=DEPARTMENT.dept_id "

    m_TargetDeptRecSet.Open sSql, gApp.Database.ADOConnection
    
    LVDeptTarget.listItems.Clear
    
    Screen.MousePointer = vbHourglass

If Not (m_TargetDeptRecSet.BOF And m_TargetDeptRecSet.EOF) Then
    m_TargetDeptRecSet.MoveFirst
    
    With LVDeptTarget
        
        Do While Not m_TargetDeptRecSet.EOF
                                
            Set tempitem = .listItems.Add(, , Trim(m_TargetDeptRecSet!Description))
            tempitem.Tag = Trim(m_TargetDeptRecSet!Dept_ID)
                        
            m_TargetDeptRecSet.MoveNext
    
        Loop
    
    End With

End If

Screen.MousePointer = vbDefault

Exit Sub

FillTargetListMappedDepts_ERROR:

    Screen.MousePointer = vbDefault
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucUserMain|FillTargetListMappedDepts"
    
End Sub

