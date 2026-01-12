VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.UserControl ucShiftMain 
   ClientHeight    =   8160
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10710
   ScaleHeight     =   8160
   ScaleWidth      =   10710
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   103
      Top             =   0
      Width           =   6615
      _LayoutVersion  =   1
      _ExtentX        =   11668
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucShiftMain.ctx":0000
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6975
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   12303
      _Version        =   393216
      Style           =   1
      Tab             =   1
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
      TabPicture(0)   =   "ucShiftMain.ctx":B3D4
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "frmMain"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Work Periods"
      TabPicture(1)   =   "ucShiftMain.ctx":B3F0
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label21"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label4"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Label19"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "lblShift"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "mskMinHours"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "mskBreakAdjustment"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "mskMultiplier"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "frmExtra"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "cmdDelete"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "cmdAdd"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "cmdFirst"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "cmdPrevious"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "cmdNext"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "cmdLast"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "frmStart"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "frmEnd"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "lvWorkPeriod"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).ControlCount=   17
      TabCaption(2)   =   "Shift Security"
      TabPicture(2)   =   "ucShiftMain.ctx":B40C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lblShift2"
      Tab(2).Control(1)=   "Frame9"
      Tab(2).ControlCount=   2
      Begin VB.Frame Frame9 
         Height          =   5655
         Left            =   -74760
         TabIndex        =   95
         Top             =   720
         Width           =   8895
         Begin FPSpread.vaSpread SprOfficers 
            Height          =   5175
            Left            =   600
            TabIndex        =   96
            Top             =   240
            Width           =   5145
            _Version        =   196608
            _ExtentX        =   9075
            _ExtentY        =   9128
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
            MaxCols         =   4
            MaxRows         =   1
            ScrollBars      =   2
            SpreadDesigner  =   "ucShiftMain.ctx":B428
            VisibleCols     =   3
         End
      End
      Begin ComctlLib.ListView lvWorkPeriod 
         Height          =   1695
         Left            =   480
         TabIndex        =   87
         Top             =   840
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   2990
         View            =   3
         LabelEdit       =   1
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
            Text            =   "Work Period"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
            SubItemIndex    =   1
            Key             =   ""
            Object.Tag             =   ""
            Text            =   "id"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.Frame frmEnd 
         Caption         =   "End"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5175
         Left            =   6720
         TabIndex        =   55
         Top             =   720
         Width           =   2535
         Begin VB.Frame Frame4 
            Height          =   1695
            Left            =   120
            TabIndex        =   75
            Top             =   2520
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Rounding Punches"
               Height          =   375
               Index           =   4
               Left            =   240
               TabIndex        =   31
               Top             =   120
               Width           =   1815
            End
            Begin VB.ComboBox cmbRoundEndIncrement 
               Height          =   315
               ItemData        =   "ucShiftMain.ctx":B785
               Left            =   1320
               List            =   "ucShiftMain.ctx":B798
               Style           =   2  'Dropdown List
               TabIndex        =   32
               Top             =   480
               Width           =   615
            End
            Begin VB.ComboBox cmbEndUpDown 
               Enabled         =   0   'False
               Height          =   315
               ItemData        =   "ucShiftMain.ctx":B7AF
               Left            =   1320
               List            =   "ucShiftMain.ctx":B7B9
               Style           =   2  'Dropdown List
               TabIndex        =   34
               Top             =   1200
               Width           =   855
            End
            Begin MSComCtl2.DTPicker dtpEndRoundPoint 
               Height          =   300
               Left            =   1320
               TabIndex        =   33
               Top             =   840
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   529
               _Version        =   393216
               CustomFormat    =   "mm"
               Format          =   211484675
               UpDown          =   -1  'True
               CurrentDate     =   0.333333333333333
            End
            Begin VB.Label Label30 
               Caption         =   "Increment:"
               Height          =   255
               Left            =   360
               TabIndex        =   78
               Top             =   480
               Width           =   735
            End
            Begin VB.Label Label14 
               Caption         =   "Rounding Point:"
               Height          =   255
               Left            =   120
               TabIndex        =   77
               Top             =   840
               Width           =   1215
            End
            Begin VB.Label Label13 
               Caption         =   "Split Rounding Direction?"
               Height          =   375
               Left            =   120
               TabIndex        =   76
               Top             =   1200
               Width           =   1215
            End
         End
         Begin VB.ComboBox cmbEndDay 
            Height          =   315
            ItemData        =   "ucShiftMain.ctx":B7C7
            Left            =   1200
            List            =   "ucShiftMain.ctx":B7D4
            Style           =   2  'Dropdown List
            TabIndex        =   29
            Top             =   720
            Width           =   1095
         End
         Begin VB.Frame Frame3 
            Height          =   855
            Left            =   120
            TabIndex        =   63
            Top             =   4200
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Minimum  Late Hours Paid"
               Height          =   375
               Index           =   3
               Left            =   240
               TabIndex        =   35
               Top             =   120
               Width           =   1935
            End
            Begin MSMask.MaskEdBox mskLatePaidTime 
               Height          =   300
               Left            =   1320
               TabIndex        =   86
               Top             =   480
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label Label24 
               Caption         =   "Time:"
               Height          =   255
               Left            =   360
               TabIndex        =   64
               Top             =   480
               Width           =   495
            End
         End
         Begin VB.Frame Frame5 
            Height          =   1455
            Left            =   120
            TabIndex        =   60
            Top             =   1080
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Early Clock Out Grace Period"
               Height          =   375
               Index           =   5
               Left            =   240
               TabIndex        =   30
               Top             =   240
               Width           =   1695
            End
            Begin MSMask.MaskEdBox mskClockOutGrace 
               Height          =   300
               Left            =   1320
               TabIndex        =   83
               Top             =   720
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin MSMask.MaskEdBox mskClockOutPenalty 
               Height          =   300
               Left            =   1320
               TabIndex        =   84
               Top             =   1080
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label Label15 
               Caption         =   "Penalty:"
               Height          =   255
               Left            =   480
               TabIndex        =   62
               Top             =   1080
               Width           =   615
            End
            Begin VB.Label Label16 
               Caption         =   "Grace:"
               Height          =   255
               Left            =   480
               TabIndex        =   61
               Top             =   720
               Width           =   615
            End
         End
         Begin VB.Frame Frame7 
            Height          =   855
            Left            =   120
            TabIndex        =   56
            Top             =   5160
            Visible         =   0   'False
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Flexible Clock Out"
               Height          =   375
               Index           =   7
               Left            =   240
               TabIndex        =   57
               Top             =   120
               Width           =   1935
            End
            Begin MSComCtl2.DTPicker dtpFlexOut 
               Height          =   300
               Left            =   1200
               TabIndex        =   58
               Top             =   480
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   529
               _Version        =   393216
               CustomFormat    =   "hh:mm"
               Format          =   211484675
               UpDown          =   -1  'True
               CurrentDate     =   36783
            End
            Begin VB.Label Label12 
               Caption         =   "Break Hours:"
               Height          =   255
               Left            =   240
               TabIndex        =   59
               Top             =   480
               Width           =   975
            End
         End
         Begin MSComCtl2.DTPicker dtpEndTime 
            Height          =   300
            Left            =   1200
            TabIndex        =   28
            Top             =   360
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "hh:mm tt"
            Format          =   211484675
            UpDown          =   -1  'True
            CurrentDate     =   36783
         End
         Begin VB.Label Label26 
            Caption         =   "Relevant Day:"
            Height          =   255
            Left            =   120
            TabIndex        =   67
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label Label17 
            Caption         =   "Time of Day:"
            Height          =   255
            Left            =   120
            TabIndex        =   65
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame frmStart 
         Caption         =   "Start "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5175
         Left            =   4200
         TabIndex        =   44
         Top             =   720
         Width           =   2535
         Begin VB.Frame Frame8 
            Height          =   1695
            Left            =   120
            TabIndex        =   71
            Top             =   2520
            Width           =   2295
            Begin VB.ComboBox cmbStartUpDown 
               Enabled         =   0   'False
               Height          =   315
               ItemData        =   "ucShiftMain.ctx":B7F1
               Left            =   1320
               List            =   "ucShiftMain.ctx":B7FB
               Style           =   2  'Dropdown List
               TabIndex        =   26
               Top             =   1200
               Width           =   855
            End
            Begin VB.ComboBox cmbRoundPeriod 
               Height          =   315
               ItemData        =   "ucShiftMain.ctx":B809
               Left            =   1320
               List            =   "ucShiftMain.ctx":B81C
               Style           =   2  'Dropdown List
               TabIndex        =   24
               Top             =   480
               Width           =   615
            End
            Begin VB.CheckBox Check1 
               Caption         =   "Rounding Punches"
               Height          =   375
               Index           =   1
               Left            =   240
               TabIndex        =   23
               Top             =   120
               Width           =   1815
            End
            Begin MSComCtl2.DTPicker dtpStartRoundPoint 
               Height          =   300
               Left            =   1320
               TabIndex        =   25
               Top             =   840
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   529
               _Version        =   393216
               CustomFormat    =   "mm"
               Format          =   131727363
               UpDown          =   -1  'True
               CurrentDate     =   0.333333333333333
            End
            Begin VB.Label Label29 
               Caption         =   "Split Rounding Direction?"
               Height          =   375
               Left            =   120
               TabIndex        =   74
               Top             =   1200
               Width           =   1215
            End
            Begin VB.Label Label8 
               Caption         =   "Rounding Point:"
               Height          =   255
               Left            =   120
               TabIndex        =   73
               Top             =   840
               Width           =   1215
            End
            Begin VB.Label Label7 
               Caption         =   "Increment:"
               Height          =   255
               Left            =   360
               TabIndex        =   72
               Top             =   480
               Width           =   735
            End
         End
         Begin VB.ComboBox cmbStartDay 
            Height          =   315
            ItemData        =   "ucShiftMain.ctx":B833
            Left            =   1200
            List            =   "ucShiftMain.ctx":B840
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   720
            Width           =   1095
         End
         Begin VB.Frame frmStartRound 
            Height          =   1455
            Left            =   120
            TabIndex        =   51
            Top             =   1080
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Late Clock In Grace Period"
               Height          =   375
               Index           =   0
               Left            =   240
               TabIndex        =   22
               Top             =   240
               Width           =   1695
            End
            Begin MSMask.MaskEdBox mskClockInGrace 
               Height          =   300
               Left            =   1320
               TabIndex        =   81
               Top             =   720
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin MSMask.MaskEdBox mskClockInPenalty 
               Height          =   300
               Left            =   1320
               TabIndex        =   82
               Top             =   1080
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label Label10 
               Caption         =   "Grace:"
               Height          =   255
               Left            =   360
               TabIndex        =   53
               Top             =   720
               Width           =   615
            End
            Begin VB.Label Label9 
               Caption         =   "Penalty:"
               Height          =   255
               Left            =   360
               TabIndex        =   52
               Top             =   1080
               Width           =   735
            End
         End
         Begin VB.Frame frmClockIn 
            Height          =   855
            Left            =   120
            TabIndex        =   49
            Top             =   4200
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Minimum Early Hours Paid"
               Height          =   375
               Index           =   2
               Left            =   240
               TabIndex        =   27
               Top             =   120
               Width           =   1935
            End
            Begin MSMask.MaskEdBox mskEarlyPaidTime 
               Height          =   300
               Left            =   1320
               TabIndex        =   85
               Top             =   480
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label Label23 
               Caption         =   "Time:"
               Height          =   255
               Left            =   360
               TabIndex        =   50
               Top             =   480
               Width           =   495
            End
         End
         Begin VB.Frame Frame6 
            Height          =   855
            Left            =   120
            TabIndex        =   45
            Top             =   5160
            Visible         =   0   'False
            Width           =   2295
            Begin VB.CheckBox Check1 
               Caption         =   "Flexible Clock In"
               Height          =   375
               Index           =   6
               Left            =   240
               TabIndex        =   46
               Top             =   120
               Width           =   1935
            End
            Begin MSComCtl2.DTPicker dtpFlexIn 
               Height          =   300
               Left            =   1200
               TabIndex        =   47
               Top             =   480
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   529
               _Version        =   393216
               CustomFormat    =   "hh:mm"
               Format          =   132841475
               UpDown          =   -1  'True
               CurrentDate     =   36783
            End
            Begin VB.Label Label5 
               Caption         =   "Work Hours:"
               Height          =   255
               Left            =   240
               TabIndex        =   48
               Top             =   480
               Width           =   975
            End
         End
         Begin MSComCtl2.DTPicker dtpStartTime 
            Height          =   300
            Left            =   1200
            TabIndex        =   20
            Top             =   360
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "hh:mm tt"
            Format          =   132841475
            UpDown          =   -1  'True
            CurrentDate     =   0.333333333333333
         End
         Begin VB.Label Label20 
            Caption         =   "Relevant Day:"
            Height          =   255
            Left            =   120
            TabIndex        =   66
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label Label11 
            Caption         =   "Time of Day:"
            Height          =   255
            Left            =   240
            TabIndex        =   54
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.CommandButton cmdLast 
         Caption         =   ">>"
         Height          =   255
         Left            =   2040
         TabIndex        =   42
         ToolTipText     =   "Last Record"
         Top             =   6000
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   ">"
         Height          =   255
         Left            =   1440
         TabIndex        =   40
         ToolTipText     =   "Next Record"
         Top             =   6000
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CommandButton cmdPrevious 
         Caption         =   "<"
         Height          =   255
         Left            =   840
         TabIndex        =   38
         ToolTipText     =   "Previous Record"
         Top             =   6000
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CommandButton cmdFirst 
         Caption         =   "<<"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         ToolTipText     =   "First Record"
         Top             =   6000
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Enabled         =   0   'False
         Height          =   315
         Left            =   960
         Picture         =   "ucShiftMain.ctx":B85D
         TabIndex        =   19
         ToolTipText     =   "Add Record"
         Top             =   2640
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         Enabled         =   0   'False
         Height          =   315
         Left            =   2280
         Picture         =   "ucShiftMain.ctx":C4A0
         TabIndex        =   18
         ToolTipText     =   "Delete Record"
         Top             =   2640
         Width           =   1095
      End
      Begin VB.Frame frmExtra 
         Height          =   2655
         Left            =   240
         TabIndex        =   13
         Top             =   3240
         Width           =   3975
         Begin VB.ComboBox cmbOTPaycode 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   1200
            Width           =   2655
         End
         Begin VB.ComboBox cmbDepartment 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   240
            Width           =   2655
         End
         Begin VB.ComboBox cmbPaycode 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   720
            Width           =   2655
         End
         Begin VB.ComboBox cmbDTPaycode 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   43
            Top             =   1680
            Width           =   2655
         End
         Begin MSMask.MaskEdBox mskTimeOffClock 
            Height          =   300
            Left            =   1440
            TabIndex        =   110
            Top             =   2040
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "#"
         End
         Begin VB.Label Label33 
            Caption         =   "Time off clock:"
            Height          =   375
            Left            =   120
            TabIndex        =   109
            Top             =   2040
            Width           =   1335
         End
         Begin VB.Label Label18 
            Caption         =   "Overtime Paycode:"
            Height          =   375
            Left            =   120
            TabIndex        =   17
            Top             =   1080
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Department:"
            Height          =   255
            Left            =   120
            TabIndex        =   16
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label3 
            Caption         =   "Paycode:"
            Height          =   255
            Left            =   120
            TabIndex        =   15
            Top             =   720
            Width           =   1215
         End
         Begin VB.Label Label25 
            Caption         =   "Double Time Paycode:"
            Height          =   375
            Left            =   120
            TabIndex        =   14
            Top             =   1560
            Width           =   1095
         End
      End
      Begin VB.Frame frmMain 
         Height          =   5055
         Left            =   -74880
         TabIndex        =   1
         Top             =   360
         Width           =   8775
         Begin VB.ComboBox cmbForcePayDirection 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "ucShiftMain.ctx":D0E3
            Left            =   4080
            List            =   "ucShiftMain.ctx":D0ED
            Style           =   2  'Dropdown List
            TabIndex        =   107
            Top             =   3720
            Width           =   855
         End
         Begin VB.CheckBox CkAutoClockIn 
            Caption         =   "Auto clock in if working"
            Height          =   375
            Left            =   360
            TabIndex        =   105
            Top             =   4080
            Width           =   2415
         End
         Begin VB.ComboBox cmbForcedIncrement 
            Height          =   315
            ItemData        =   "ucShiftMain.ctx":D0FB
            Left            =   2160
            List            =   "ucShiftMain.ctx":D10E
            Style           =   2  'Dropdown List
            TabIndex        =   104
            Top             =   3720
            Width           =   615
         End
         Begin VB.TextBox txtShiftID 
            Height          =   285
            Left            =   6720
            TabIndex        =   98
            Top             =   120
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Frame Frame2 
            Height          =   1695
            Left            =   240
            TabIndex        =   68
            Top             =   840
            Width           =   8295
            Begin VB.CheckBox chkAutoApprove 
               Caption         =   "Auto Approve Schedule Times"
               Height          =   375
               Left            =   4680
               TabIndex        =   102
               Top             =   600
               Width           =   2535
            End
            Begin VB.CheckBox chkAutoFill 
               Caption         =   "Auto Fill Hours"
               Height          =   375
               Left            =   4680
               TabIndex        =   101
               Top             =   240
               Width           =   1575
            End
            Begin VB.TextBox txtShiftDiff 
               Height          =   315
               Left            =   6120
               MaxLength       =   6
               TabIndex        =   99
               Top             =   1200
               Width           =   615
            End
            Begin VB.CheckBox chkAutoLunch 
               Caption         =   "Auto Lunch"
               Height          =   255
               Left            =   480
               TabIndex        =   3
               Top             =   360
               Width           =   1215
            End
            Begin MSMask.MaskEdBox mskAutoLunch 
               Height          =   300
               Left            =   2880
               TabIndex        =   79
               Top             =   720
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin MSMask.MaskEdBox mskMinAutoLunch 
               Height          =   300
               Left            =   2880
               TabIndex        =   80
               Top             =   1080
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               Mask            =   "##:##"
               PromptChar      =   "#"
            End
            Begin VB.Label Label28 
               AutoSize        =   -1  'True
               Caption         =   "Shift Differential:"
               Height          =   195
               Index           =   1
               Left            =   4680
               TabIndex        =   100
               Top             =   1200
               Width           =   1155
            End
            Begin VB.Label Label27 
               Caption         =   "Auto Lunch Time:"
               Height          =   255
               Left            =   480
               TabIndex        =   70
               Top             =   840
               Width           =   1335
            End
            Begin VB.Label Label28 
               Caption         =   "Minimum Hours for Auto Lunch:"
               Height          =   255
               Index           =   0
               Left            =   480
               TabIndex        =   69
               Top             =   1200
               Width           =   2295
            End
         End
         Begin VB.TextBox txtCreator 
            Height          =   285
            Left            =   6720
            TabIndex        =   8
            Top             =   480
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Frame Frame1 
            Caption         =   "Shift Type: "
            Height          =   1335
            Left            =   6360
            TabIndex        =   4
            Top             =   2880
            Visible         =   0   'False
            Width           =   1815
            Begin VB.OptionButton optType 
               Caption         =   "Flex"
               Height          =   375
               Index           =   1
               Left            =   360
               TabIndex        =   6
               Top             =   720
               Width           =   1335
            End
            Begin VB.OptionButton optType 
               Caption         =   "Fixed"
               Height          =   375
               Index           =   0
               Left            =   360
               TabIndex        =   5
               Top             =   360
               Value           =   -1  'True
               Width           =   1335
            End
         End
         Begin VB.TextBox Text1 
            Height          =   285
            Index           =   1
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   2
            Top             =   480
            Width           =   3735
         End
         Begin MSComCtl2.DTPicker dtpMinOvertime 
            Height          =   300
            Left            =   2760
            TabIndex        =   11
            Top             =   2760
            Visible         =   0   'False
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "hh:mm"
            Format          =   211812355
            UpDown          =   -1  'True
            CurrentDate     =   36783
         End
         Begin MSComCtl2.DTPicker dtpShiftHours 
            Height          =   300
            Left            =   2760
            TabIndex        =   12
            Top             =   3120
            Visible         =   0   'False
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   529
            _Version        =   393216
            CustomFormat    =   "hh:mm"
            Format          =   211812355
            UpDown          =   -1  'True
            CurrentDate     =   36783
         End
         Begin VB.Label Label32 
            Caption         =   "Split Rounding Direction?"
            Height          =   375
            Left            =   2880
            TabIndex        =   108
            Top             =   3720
            Width           =   1215
         End
         Begin VB.Label Label31 
            Caption         =   "Force Pay Increment:"
            Height          =   255
            Left            =   360
            TabIndex        =   106
            Top             =   3720
            Width           =   1575
         End
         Begin VB.Label Label22 
            Caption         =   "Total Hours this Shift:"
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   3120
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label Label6 
            Caption         =   "Minimum Overtime (minutes):"
            Height          =   255
            Left            =   240
            TabIndex        =   9
            Top             =   2760
            Visible         =   0   'False
            Width           =   2055
         End
         Begin VB.Label Label1 
            Caption         =   "Description:"
            Height          =   255
            Left            =   240
            TabIndex        =   7
            Top             =   480
            Width           =   975
         End
      End
      Begin MSMask.MaskEdBox mskMultiplier 
         Height          =   300
         Left            =   1440
         TabIndex        =   88
         Top             =   6480
         Visible         =   0   'False
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   5
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskBreakAdjustment 
         Height          =   300
         Left            =   3360
         TabIndex        =   89
         Top             =   6600
         Visible         =   0   'False
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   5
         Mask            =   "##:##"
         PromptChar      =   "#"
      End
      Begin MSMask.MaskEdBox mskMinHours 
         Height          =   300
         Left            =   6360
         TabIndex        =   90
         Top             =   6480
         Visible         =   0   'False
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   5
         Mask            =   "##:##"
         PromptChar      =   "#"
      End
      Begin VB.Label lblShift2 
         Caption         =   "There are currently no Shift records."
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
         Left            =   -74160
         TabIndex        =   97
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label lblShift 
         Alignment       =   2  'Center
         Caption         =   "There are currently no Shift records."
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
         Left            =   480
         TabIndex        =   94
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label19 
         Caption         =   "Break Adjustment:"
         Height          =   375
         Left            =   2280
         TabIndex        =   93
         Top             =   6480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Hour Multiplier:"
         Height          =   255
         Left            =   240
         TabIndex        =   92
         Top             =   6480
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label21 
         Caption         =   "Minimum Hours Worked for Break Deduction:"
         Height          =   375
         Left            =   4320
         TabIndex        =   91
         Top             =   6480
         Visible         =   0   'False
         Width           =   1935
      End
   End
End
Attribute VB_Name = "ucShiftMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_recSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant

Private m_Mode As Integer
Private m_MaxStartPoint As Integer
Private m_MaxEndPoint As Integer
Private strSection As String
Private strCreator As String
Private bWorkPeriodAdd As Boolean

Private m_ScreenUpdateInProcess As Boolean
Private m_FillingScreen As Boolean
Private m_lbStatus As Control
Private m_pbStatus As Control
Private m_Utility As cUtility
Private m_WorkPeriod As CWorkPeriods

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2



Private Sub cmbForcedIncrement_Click()
On Error GoTo cmbForcedIncrement_Click_ERROR:

    
    If (CInt(cmbForcedIncrement.Text) = 10 Or CInt(cmbForcedIncrement.Text) = 30 _
      Or CInt(cmbForcedIncrement.Text) = 60) Then
        cmbForcePayDirection.Enabled = True
    Else
        cmbForcePayDirection.Enabled = False
    End If
            
    
Exit Sub

cmbForcedIncrement_Click_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|cmbForcedIncrement_Click_ERROR"

End Sub

Private Sub mskHoursOffClock_Change()

    CheckMskEdtBox mskTimeOffClock
    
End Sub

Private Sub SprOfficers_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

On Error GoTo SprOfficers_ButtonClicked_ERROR

    With SprOfficers
    
        .Row = Row
        .Col = Col
        
        Select Case Col
        
            Case 1  'Read Only column
            
                If .Text = 1 Then
                    .Col = 2
                    .Text = 0
                End If
                
            Case 2 'Read/Write Column
            
                If .Text = 1 Then
                    .Col = 1
                    .Text = 0
                End If
                
        End Select
                
    End With
    
Exit Sub

SprOfficers_ButtonClicked_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|SprOfficers_ButtonClicked"
    
End Sub

Private Sub txtShiftDiff_GotFocus()

    txtShiftDiff.SelStart = 0
    txtShiftDiff.SelLength = Len(Trim(txtShiftDiff.Text))

End Sub

Private Sub UserControl_Initialize()

    Set m_Utility = New cUtility
    Set m_WorkPeriod = New CWorkPeriods
    
    bWorkPeriodAdd = False
    
End Sub

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue
    
End Property

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
Dim WorkPeriodItem As CWorkPeriodItem

     Select Case Tool.ID
    
        Case 1
        
            AddNewRecord
            
        Case 2
            
            EditRecord
            
        Case 3
           
            m_recSet.MoveFirst
            FillScreenwithCurrentRecord
           
        Case 4
        
            If Not m_recSet.BOF Then
                m_recSet.MovePrevious
            End If
            
            If m_recSet.BOF Then
               m_recSet.MoveFirst
            End If
            
            FillScreenwithCurrentRecord
            
        Case 5

            If Not m_recSet.EOF Then
                m_recSet.MoveNext
            End If
            
            If m_recSet.EOF Then
                m_recSet.MoveLast
            End If
            
            FillScreenwithCurrentRecord

        Case 6
 
            m_recSet.MoveLast
            FillScreenwithCurrentRecord

        Case 7

            If CheckTime Then
                FillObjectFromWorkPeriodControls
                m_WorkPeriod.WriteWorkPeriodItems Trim(txtShiftID)
                CommitUpdate
                FillScreenwithCurrentRecord
            End If
       
        Case 8
        
            CancelUpdate
            
        Case 9
            
            DeleteRecord
            
        Case 0
            
            FindRecord
            
   
    End Select
    
Exit Sub

ACBCLICK_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|ACBCustMain|Click"
    
End Sub



Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    If Not (m_recSet.EOF And m_recSet.BOF) Then
        m_recSet.MoveFirst
        Me.EnableDisableButtons
    End If
    
    SSTab1.Tab = 0
    
Exit Sub

SetToBookMark_ERROR:

End Sub

Public Sub FillScreenwithCurrentRecord()
Dim i As Integer
Dim temp As Integer

On Error GoTo FillScreenwithCurrentRecord_ERROR

m_FillingScreen = True
    
    With m_recSet

        If Not (.EOF And .BOF) Then
            
            Text1(1).Text = Trim(!Description)
            txtCreator = Trim(!creator)
            txtShiftID = Trim(!ID)
            txtShiftDiff = Trim(!shiftdifferential)
            
            If !Type = 0 Then
                optType(0).Value = True
            ElseIf !Type = 1 Then
                optType(1).Value = True
            End If
            
            chkAutoLunch = !Auto_Lunch 'Auto Lunch check box. tkr
            dtpMinOvertime = m_Utility.ConvertMinutestoTime(!Minimum_OT)  'Minimum Overtime
            dtpShiftHours = m_Utility.ConvertMinutestoTime(!Total_Hours) 'Total Hours this shift.
            mskAutoLunch = m_Utility.ConvertMinutestoTime(!Auto_Lunch_Time) 'Auto Lunch Time.
            mskMinAutoLunch = m_Utility.ConvertMinutestoTime(!Minimum_Hours_lunch) 'Min. Hours.
            chkAutoFill = !Auto_fill
            chkAutoApprove = !Auto_approve
            CkAutoClockIn.Value = !AutoClockIn
            cmbForcedIncrement.ListIndex = !ForceIncrement
            cmbForcePayDirection.ListIndex = !ForceIncrementDIr

            m_WorkPeriod.CreateWorkPeriodRecSetAndObject CInt(txtShiftID)
            
            FillWorkPerListViewFromObject
            FillWorkPeriodControlsFromObject

        Else
        
            Text1(1).Text = "" 'Description
            
            optType(0).Value = True
            
            chkAutoLunch = Unchecked
            dtpMinOvertime = "00:01" 'Minimum Overtime
            dtpShiftHours = "08:00" 'Total Hours this shift.
            mskAutoLunch = "01:00" 'Auto Lunch Time.
            mskMinAutoLunch = "01:00"
            mskMinHours = "04:00" 'Min. Hours.
            chkAutoFill = Unchecked
            chkAutoApprove = Unchecked

        End If
        
    End With

    FillUserSPR
    EnableDisableButtons
    CheckPermissions
    
    m_FillingScreen = False
    
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucShiftMain|FillScreenwithCurrentRecord", strSection
    m_FillingScreen = False
    m_ScreenUpdateInProcess = False
    
End Sub

Public Sub SetEditMode(Mode As Integer)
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
    
    cmdAdd.Enabled = editMode
    cmdDelete.Enabled = editMode
    
    EnableDisableButtons
    
End Sub

Public Sub AddNewRecord()

Dim i As Integer

On Error GoTo ADDNEWRECORD_ERROR
    
    SetEditMode KAdd
    
    m_recSet.AddNew
    
    SSTab1.Tab = 0
    
    txtShiftID.Text = gApp.GetMaxID("shifts")
    Text1(1).Text = ""
    txtShiftDiff = ""
    txtCreator = Trim(gApp.UserID)
    optType(0).Value = True
    chkAutoLunch.Value = Unchecked
    chkAutoFill = Unchecked
    chkAutoApprove = Unchecked
    dtpMinOvertime = "00:01"                    'Minimum Overtime
    dtpShiftHours = "08:00"                     'Total Hours this shift.
    mskAutoLunch = "01:00"                      'Auto Lunch Time.
    mskMinAutoLunch = "01:00"
    mskMinHours = "04:00"                       'Min. Hours.
    cmbForcedIncrement.ListIndex = 0
    CkAutoClockIn.Value = Unchecked
    
    FillUserSPR
    CheckPermissions
    
    m_WorkPeriod.CreateFirstWorkPeriod txtShiftID
    FillWorkPerListViewFromObject
    FillWorkPeriodControlsFromObject
        
    Text1(1).SetFocus
    
Exit Sub

ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError _
        err.Number, err.Description, "ucShiftMain|AddNewRecord"
    End If

End Sub

Public Sub CommitUpdate()

On Error GoTo CommitUpdate_ERROR:

    With m_recSet
    
        !Description = Trim(Text1(1).Text) 'Description. tkr
        !shiftdifferential = Trim(txtShiftDiff)
        
        If optType(0).Value = True Then  'Type. tkr
            !Type = 0
        ElseIf optType(1).Value = True Then
            !Type = 1
        End If
        
        '
        ' General Tab. tkr
        '
        
        !Auto_Lunch = chkAutoLunch
        !Minimum_OT = m_Utility.ConvertTimetoMinutes(dtpMinOvertime)  'Minimum Overtime
        !Total_Hours = m_Utility.ConvertTimetoMinutes(dtpShiftHours) 'Total Hours this shift.
        !Auto_Lunch_Time = m_Utility.ConvertTimetoMinutes(mskAutoLunch) 'Auto Lunch Time.
        !Minimum_Hours_lunch = m_Utility.ConvertTimetoMinutes(mskMinAutoLunch) 'Min. Hours.

        !Auto_fill = chkAutoFill
        !Auto_approve = chkAutoApprove

        !creator = Trim(txtCreator)
        !ID = CInt(txtShiftID)
        
        !AutoClockIn = CkAutoClockIn.Value
        !ForceIncrement = cmbForcedIncrement.ListIndex
        !ForceIncrementDIr = cmbForcePayDirection.ListIndex
        
        .Update
        
        If m_Mode = KAdd Then
            .MoveLast
        End If
        
        SaveUserSpr
        
        bWorkPeriodAdd = False

    End With
    
    SetEditMode False
    
Exit Sub

CommitUpdate_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|CommitUpdate"
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to make sure the Masked Edit box doesn't have any
' illegal characters.
'
' Input:    ctlObject   - Masked Edit box for which we're validating data.
'
' Output:   True        - If the text in the Masked Edit box is valid.
'           False       - If the text in the Masked Edit box is not valid.
'
'--------------------------------------------------------------------------------------

Public Function ValidateData(ctlObject As MaskEdBox) As Boolean

On Error GoTo ValidateData_ERROR:
    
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
        
        If Not ValidateData Then
        
            MsgBox "Invalid characters in the field: " & Trim(.Text) & Chr(13) & Chr(10) & _
                "Field is not saved. Please re-enter this field before you save."
            
        End If
        
    End With
    
Exit Function

ValidateData_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|ValidateData"
    ValidateData = False

End Function

Public Sub CancelUpdate()

On Error GoTo CANCELUPDATE_ERROR

    m_recSet.CancelUpdate
    SetEditMode False
    bWorkPeriodAdd = False
    m_recSet.Bookmark = m_CurrentBookmark
    FillScreenwithCurrentRecord
    
Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError _
        err.Number, err.Description, "ucShiftMain|CancelUpdate"
    End If

End Sub

Public Sub EditRecord()

On Error GoTo EDITRECORD_ERROR
    '
    ' set buttons to edit mode
    '
    SetEditMode KEdit
    
Exit Sub
    
EDITRECORD_ERROR:

    SetEditMode False
    If err = 3021 Then
        MsgBox "No current record. You must add a record before editing."
    Else
        gApp.ErrorHandler.HandleError _
        err.Number, err.Description, "ucShiftMain|EditRecord"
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
       gApp.ErrorHandler.HandleError _
       err.Number, err.Description, "ucShiftMain|InitScreen"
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

    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
  
   ' Full Access!!!!!!
    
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

    End If
        
End Sub


Public Sub DeleteRecord()
Dim result As Integer

On Error GoTo DeleteRecord_ERROR
    
    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub
    
    DeleteTiedWorkPeriods m_recSet.Fields("id")
    DeleteTiedUserMappings m_recSet.Fields("id")
    
    m_recSet.Delete
    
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

Public Function DeleteTiedWorkPeriods(intShiftID As Integer)

Dim sSql As String

On Error GoTo DeleteTiedWorkPeriods_ERROR:

sSql = "delete from " & gApp.Database.Identifier & ""
sSql = sSql & "work_periods where shift_id = " & intShiftID

gApp.Database.ADOConnection.Execute sSql

Exit Function
DeleteTiedWorkPeriods_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|DeleteTiedWorkPeriods"

End Function

Public Sub DeleteTiedUserMappings(intShiftID As Integer)

Dim sSql As String

On Error GoTo DeleteTiedUserMappings_ERROR:

sSql = "delete from " & gApp.Database.Identifier & ""
sSql = sSql & "User_Shift_Map where shifts_ID=" & intShiftID

gApp.Database.ADOConnection.Execute sSql
    
Exit Sub
DeleteTiedUserMappings_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|DeleteTiedUserMappings"

End Sub

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to Shifts?", 36)
        
        If result = 6 Then
            If CheckTime Then
                FillObjectFromWorkPeriodControls
                m_WorkPeriod.WriteWorkPeriodItems Trim(txtShiftID)
                CommitUpdate
            End If
        Else
            CancelUpdate
        End If
        
    End If

End Sub

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue

End Property

Public Property Let ShiftRecset(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue

End Property

Public Sub FindRecord()

Dim headersColl As Collection
Dim positionsColl As Collection

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "Shift Description"
    
    positionsColl.Add 1
    
    frmFind.SetValues headersColl, positionsColl, m_recSet
            
    frmFind.Show 1
    
    If frmFind.UserSet Then
        Me.FillScreenwithCurrentRecord
    End If
    
    Unload frmFind
    
End Sub

Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

Public Sub FillComboBoxes()

Dim i As Integer

On Error GoTo FillComboBoxes_ERROR:
    
    '
    ' Clear all combos
    '
    cmbPaycode.Clear
    cmbOTPaycode.Clear
    cmbDTPaycode.Clear
    cmbDepartment.Clear
    
    '
    ' Fill department combo
    '
    cmbDepartment.AddItem "* System Default *"
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then

        m_DeptRecSet.MoveFirst
        
        Do While Not m_DeptRecSet.EOF
            cmbDepartment.AddItem Trim(m_DeptRecSet!Description)
            m_DeptRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill paycode combo
    '
    cmbPaycode.AddItem "* System Default *"
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        Do While Not m_PayCodeRecSet.EOF
            cmbPaycode.AddItem Trim(m_PayCodeRecSet!Description)
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill OT paycode combo
    '
    cmbOTPaycode.AddItem "* System Default *"
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        Do While Not m_PayCodeRecSet.EOF
            cmbOTPaycode.AddItem Trim(m_PayCodeRecSet!Description)
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill DT paycode combo
    '
    cmbDTPaycode.AddItem "* System Default *"
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
        
        m_PayCodeRecSet.MoveFirst
        Do While Not m_PayCodeRecSet.EOF
            cmbDTPaycode.AddItem Trim(m_PayCodeRecSet!Description)
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
Exit Sub

FillComboBoxes_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|FillComboBoxes"
    
End Sub

Public Sub SetWorkPeriodComboBoxes() 'works with WorkPeriodItem object now

Dim j As Integer
Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo SetWorkPeriodComboBoxes_ERROR:
    
    strSection = "Set paycode and department combos to first item."
    cmbDepartment.ListIndex = 0
    cmbPaycode.ListIndex = 0
    cmbOTPaycode.ListIndex = 0
    cmbDTPaycode.ListIndex = 0
    
    '
    ' Set paycode combo
    '

    Set WorkPeriodItem = m_WorkPeriod.GetCurrentWorkPeriodItem

    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 1
        
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!PayCode) = Trim(WorkPeriodItem.PayCode) Then
                cmbPaycode.ListIndex = j
                Exit Do
            End If
        
            m_PayCodeRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If
        
    '
    ' Set OT paycode combo
    '
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
        
        m_PayCodeRecSet.MoveFirst
        j = 1
        
        Do While Not m_PayCodeRecSet.EOF
            
            If Trim(m_PayCodeRecSet!PayCode) = Trim(WorkPeriodItem.OTPaycode) Then
                cmbOTPaycode.ListIndex = j
                Exit Do
            End If
            
            m_PayCodeRecSet.MoveNext
            j = j + 1
            
        Loop
        
    End If
    
    '
    ' Set DT paycode combo
    '
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
        m_PayCodeRecSet.MoveFirst
        j = 1
        
        Do While Not m_PayCodeRecSet.EOF
            
            If Trim(m_PayCodeRecSet!PayCode) = Trim(WorkPeriodItem.DTPaycode) Then
                cmbDTPaycode.ListIndex = j
                Exit Do
            End If
            
            m_PayCodeRecSet.MoveNext
            j = j + 1
            
        Loop
        
    End If
        
    '
    ' Set department combo
    '
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
    
        m_DeptRecSet.MoveFirst
        j = 1
        
        Do While Not m_DeptRecSet.EOF
    
            If Trim(m_DeptRecSet!Dept_ID) = Trim(WorkPeriodItem.Department) Then
                cmbDepartment.ListIndex = j
                Exit Do
            End If
        
            m_DeptRecSet.MoveNext
            j = j + 1
    
        Loop
        
    End If

Exit Sub

SetWorkPeriodComboBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|SetWorkPeriodComboBoxes"

End Sub

Public Sub SaveWorkPeriodComboBoxes() 'works with WorkPeriodItem object now

Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo SaveWorkPeriodComboBoxes_ERROR:
    
    Set WorkPeriodItem = m_WorkPeriod.GetCurrentWorkPeriodItem
    
    If cmbPaycode.ListIndex <> 0 Then 'Paycode
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbPaycode.ListIndex - 1
        WorkPeriodItem.PayCode = Trim(m_PayCodeRecSet!PayCode)
    Else
        WorkPeriodItem.PayCode = ""
    End If
    
    If cmbOTPaycode.ListIndex <> 0 Then 'OT Paycode
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbOTPaycode.ListIndex - 1
        WorkPeriodItem.OTPaycode = Trim(m_PayCodeRecSet!PayCode)
    Else
        WorkPeriodItem.OTPaycode = ""
    End If
    
    If cmbDTPaycode.ListIndex <> 0 Then 'DT Paycode
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cmbDTPaycode.ListIndex - 1
        WorkPeriodItem.DTPaycode = Trim(m_PayCodeRecSet!PayCode)
    Else
        WorkPeriodItem.DTPaycode = ""
    End If
    
    If cmbDepartment.ListIndex <> 0 Then 'Department
        m_DeptRecSet.MoveFirst
        m_DeptRecSet.Move cmbDepartment.ListIndex - 1
        WorkPeriodItem.Department = Trim(m_DeptRecSet!Dept_ID)
    Else
        WorkPeriodItem.Department = ""
    End If
    
    
Exit Sub

SaveWorkPeriodComboBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|SaveWorkPeriodComboBoxes"

End Sub

Public Sub FillUserSPR() 'fill the user spread based on which users are assigned to this employee.
                            
Dim User_Shift_MapRecSet As ADODB.Recordset
Dim i, j As Integer

On Error GoTo FillUserSPR_ERROR:
        
    SprOfficers.MaxRows = 0
    
    If m_recSet.BOF Or m_recSet.EOF Then Exit Sub
    
    '
    ' Run query to pull back all users assigned to the shift. tkr
    '
    
    Set User_Shift_MapRecSet = New ADODB.Recordset
    User_Shift_MapRecSet.CursorLocation = adUseClient
    User_Shift_MapRecSet.CursorType = adOpenKeyset
    User_Shift_MapRecSet.LockType = adLockOptimistic
    
    If m_Mode = 1 Then 'Add mode, don't need to select any rows. tkr
        User_Shift_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "User_Shift_Map where Shifts_ID=0", gApp.Database.ADOConnection
    Else
        User_Shift_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "User_Shift_Map where Shifts_ID=" & m_recSet!ID, gApp.Database.ADOConnection
    End If
    
    '
    ' Fill in user spread. tkr
    '
    
    If Not (m_UserRecSet.BOF And m_UserRecSet.EOF) Then
    
        m_UserRecSet.MoveFirst
    
        Do While Not m_UserRecSet.EOF
        
            SprOfficers.MaxRows = SprOfficers.MaxRows + 1
            SprOfficers.Row = SprOfficers.MaxRows
            
            '
            ' Add Read/Write Values to Spread if the user has permissions. tkr
            '
            
            If Not (User_Shift_MapRecSet.EOF And User_Shift_MapRecSet.BOF) Then
            
                User_Shift_MapRecSet.MoveFirst
                Do While Not User_Shift_MapRecSet.EOF
                    
                    SprOfficers.Col = 4
                        
                        If Trim(m_UserRecSet!ID) = Trim(User_Shift_MapRecSet!Users_ID) Then
                            SprOfficers.Col = 1
                            SprOfficers.Text = CInt(User_Shift_MapRecSet!Read_access)
                            
                            SprOfficers.Col = 2
                            SprOfficers.Text = CInt(User_Shift_MapRecSet!Write_access)
                            Exit Do
                        End If
                    
                    User_Shift_MapRecSet.MoveNext
                    
                Loop
                
            End If
            
            '
            ' Add name to user spread
            '
            
            SprOfficers.Col = 3
            SprOfficers.Text = Trim(m_UserRecSet!Lastname) + ", " + Trim(m_UserRecSet!FirstName)
            
            '
            ' Add user id to user spread
            '
            
            SprOfficers.Col = 4
            SprOfficers.Text = Trim(m_UserRecSet!ID)
            
            If Trim(SprOfficers.Text) = Trim(txtCreator) Then 'If row is the creator, mark them as read/write. tkr
                    
                    For i = 1 To 2
                        SprOfficers.Col = i
                        SprOfficers.Text = 1
                    Next i
                    
            End If

            m_UserRecSet.MoveNext
        
        Loop
    
    End If
    
    '
    ' Lock the name and userid columns. tkr
    '
    
    With SprOfficers
    
        For i = 1 To .MaxRows
        
            .Row = i
            
            For j = 3 To 4
            
                .Col = j
                .Lock = True
            
            Next j
            
        Next i
            
    End With
            
Exit Sub
        
FillUserSPR_ERROR:

    SprOfficers.MaxRows = 0
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|FillUserSPR"

End Sub

Public Sub SaveUserSpr() 'Save the USER spread

Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim SelectedRow As Boolean
Dim strRead As String
Dim strWrite As String
Dim strSQL As String
Dim iRows As Integer

On Error GoTo SaveUserSpr_ERROR:

    '
    ' Delete current entries from the database
    '

    gApp.Database.ADOConnection.Execute "delete from " & gApp.Database.Identifier & "User_Shift_Map where shifts_ID=" & Trim(m_recSet!ID)
    
    '
    ' Send inserts to the database
    '
    
    For i = 1 To SprOfficers.MaxRows
        SprOfficers.Row = i
        SprOfficers.Col = 1 'Read Only Column.
        SelectedRow = CBool(SprOfficers.Value) 'move read Only value to SelectedRow
        strRead = SprOfficers.Value
        SprOfficers.Col = 2 'Read/Write column.
        strWrite = SprOfficers.Value
        
        If Not SelectedRow Then 'If read Only isn't checked-
            SelectedRow = CBool(SprOfficers.Value) 'move read/write value to SelectedRow
        End If
        
        If Not SelectedRow Then 'If not read or write is checked, but the row is the logged in user's row, we want to save that row. tkr
            SprOfficers.Col = 4
            If SprOfficers.Text = gApp.UserID Then SelectedRow = True
        End If
        
        If SelectedRow Then 'If neither read nor write is checked, don't save that row. tkr
        
            SprOfficers.Col = 4
            If m_Mode = 1 Then 'If this shift is from an addnew, then mark the user record as having read/write privileges. tkr
            
                gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Shift_Map Values('" + Trim(SprOfficers.Text) + "', " & Trim(m_recSet!ID) & ", 0, 1)"
                
            Else
            
                If Trim(SprOfficers.Text) = Trim(txtCreator) Then
                
                    gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Shift_Map Values('" + Trim(SprOfficers.Text) + "', " & Trim(m_recSet!ID) & ", 0, 1)"
                
                Else
                
                    gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Shift_Map Values('" + Trim(SprOfficers.Text) + "', " & Trim(m_recSet!ID) & ", " & strRead & ", " & strWrite & ")"
                    
                End If
                
            End If
            
        End If
            
    Next i
    
    'FillUserSPR
    
Exit Sub
    
SaveUserSpr_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|SaveUserSpr"

End Sub

Public Sub CheckPermissions()

    If gApp.UserObject.ShiftMain = 2 Or Trim(gApp.UserID) = Trim(txtCreator) Or m_Mode = 1 Then
        SSTab1.TabEnabled(2) = True
    Else
        SSTab1.TabEnabled(2) = False
        If SSTab1.Tab = 2 Then
            SSTab1.Tab = 0
        End If
    End If

End Sub

Private Sub cmbRoundEndIncrement_Click()

    m_MaxEndPoint = Fix(CInt(Trim(cmbRoundEndIncrement.Text)) / 2)
    dtpEndRoundPoint_Change
    
End Sub

Private Sub cmbRoundPeriod_Click()

    m_MaxStartPoint = Fix(CInt(Trim(cmbRoundPeriod.Text)) / 2)
    dtpStartRoundPoint_Change
    
End Sub

Private Sub cmdAdd_Click() 'pressed WORK PERIOD add button

Dim sMsg As String

On Error GoTo cmdAdd_Click_ERROR:
    
    If CheckTime Then 'commit
        FillObjectFromWorkPeriodControls
    Else
        Exit Sub
    End If
    
    If Not m_WorkPeriod.CheckForFinalWorkPeriod Then
        sMsg = "Cannot add work period later than 11:59 of next work period!    "
        MsgBox sMsg, vbCritical
        Exit Sub
    End If
    
    bWorkPeriodAdd = True
    
    m_WorkPeriod.AddItemToWorkPeriod Trim(txtShiftID)
    
    FillWorkPerListViewFromObject
    FillWorkPeriodControlsFromObject

    Set lvWorkPeriod.SelectedItem = lvWorkPeriod.listItems(m_WorkPeriod.GetWorkPeriodItemCount)

Exit Sub

cmdAdd_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|cmdAdd_Click"
    
End Sub

Public Sub FillWorkPerListViewFromObject()

Dim tempitem As listitem
Dim i As Integer
Dim itemStr As String
Dim sTemp As String
Dim tempStartTime As String
Dim tempEndTime As String
Dim iItemCnt As Integer
Dim WorkPeriodItem As CWorkPeriodItem
Dim tempPtr As Integer

On Error GoTo FillWorkPerListViewFromObject_ERROR

lvWorkPeriod.listItems.Clear

iItemCnt = m_WorkPeriod.GetWorkPeriodItemCount
    
    tempPtr = m_WorkPeriod.GetCurrentWorkPeriodItemIndex
    
    With lvWorkPeriod

        For i = 1 To iItemCnt
    
            m_WorkPeriod.MoveToWorkPeriodItem i
            Set WorkPeriodItem = m_WorkPeriod.GetCurrentWorkPeriodItem
            
                If WorkPeriodItem.ItemStatus <> 0 Then  'not marked for delete
                
                    tempStartTime = m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.StartTime)
                    tempEndTime = m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.EndTime)
                    Set tempitem = .listItems.Add(, , tempStartTime + " to " + tempEndTime)
                    tempitem.SubItems(1) = WorkPeriodItem.WorkPeriodID
                    tempitem.Tag = Trim(m_recSet!ID)
                    sTemp = Trim(m_recSet!ID)
                         
                End If
                
        Next i
    
    End With

    m_WorkPeriod.MoveToWorkPeriodItem (tempPtr)
    Set lvWorkPeriod.SelectedItem = lvWorkPeriod.listItems(m_WorkPeriod.GetCurrentWorkPeriodItemIndex)
    
Exit Sub
    
FillWorkPerListViewFromObject_ERROR:

    If err = 3021 Then
    
    Else
        MsgBox Error
    End If
    
End Sub

Private Sub cmdDelete_Click()

On Error GoTo cmdDelete_Click_ERROR

    If m_WorkPeriod.GetWorkPeriodItemCount = 1 Then
    
        MsgBox "This is the only work period and can not be deleted.", vbOKOnly
    
    ElseIf MsgBox("Are you sure you want to delete this Work Period record?", vbYesNo) = vbYes Then
    
        m_WorkPeriod.DeleteWorkPeriod
        
        FillWorkPerListViewFromObject
        FillWorkPeriodControlsFromObject
        
    End If
    
    Set lvWorkPeriod.SelectedItem = lvWorkPeriod.listItems(m_WorkPeriod.GetCurrentWorkPeriodItemIndex)

Exit Sub

cmdDelete_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|cmdDelete_Click"
    
End Sub

Public Sub FillWorkPeriodControlsFromObject()

Dim intI As Integer
Dim tempRecCount As Integer
Dim WorkPeriodItem As CWorkPeriodItem
Dim i As Integer

On Error GoTo FillWorkPeriodControlsFromObject_ERROR

    Set WorkPeriodItem = m_WorkPeriod.GetCurrentWorkPeriodItem
    
    Check1(0).Value = WorkPeriodItem.LateClkInGrace
    Check1(1).Value = WorkPeriodItem.RoundingIn
    Check1(2).Value = WorkPeriodItem.EarlyHrsPaid
    Check1(3).Value = WorkPeriodItem.LateHrsPaid
    Check1(4).Value = WorkPeriodItem.RoundingOut
    Check1(5).Value = WorkPeriodItem.EarlyClkOutGrace
    Check1(6).Value = WorkPeriodItem.FlexStart
    Check1(7).Value = WorkPeriodItem.FlexEnd
    
    
    dtpStartTime = m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.StartTime)
    cmbStartDay.ListIndex = Trim(WorkPeriodItem.startDay)
    mskClockInGrace.Text = m_Utility.ConvertMinutestoTime(WorkPeriodItem.ClkInGrace)
    mskClockInPenalty.Text = m_Utility.ConvertMinutestoTime(WorkPeriodItem.ClkInPenalty)
    dtpStartRoundPoint.Minute = WorkPeriodItem.RoundingInPeriod
    cmbRoundPeriod.ListIndex = WorkPeriodItem.RoundingInIncrement
    cmbStartUpDown.ListIndex = WorkPeriodItem.RoundingInDirection
    
    mskEarlyPaidTime = m_Utility.ConvertMinutestoTime(WorkPeriodItem.EarlyPaidTime)
    dtpFlexIn = m_Utility.ConvertMinutestoTime(WorkPeriodItem.WorkHrs)
    dtpEndTime = m_Utility.ConvertMinutestoTimeAMPM(WorkPeriodItem.EndTime)
    cmbEndDay.ListIndex = Trim(WorkPeriodItem.endday)
    mskClockOutGrace.Text = m_Utility.ConvertMinutestoTime(WorkPeriodItem.ClkOutGrace)
    mskClockOutPenalty.Text = m_Utility.ConvertMinutestoTime(WorkPeriodItem.ClkOutPenalty)

    dtpEndRoundPoint.Minute = WorkPeriodItem.RoundingOutPeriod
    cmbRoundEndIncrement.ListIndex = WorkPeriodItem.RoundingOutIncrement
    cmbEndUpDown.ListIndex = WorkPeriodItem.RoundingOutDirection
    mskLatePaidTime = m_Utility.ConvertMinutestoTime(WorkPeriodItem.LatePaidTime)
    dtpFlexOut = m_Utility.ConvertMinutestoTime(WorkPeriodItem.BreakHrs)
    mskMultiplier = Trim(WorkPeriodItem.Multiplier)
    mskBreakAdjustment = m_Utility.ConvertMinutestoTime(WorkPeriodItem.BreakAdj)
    mskMinHours = m_Utility.ConvertMinutestoTime(WorkPeriodItem.MinHrsBreak)
    mskTimeOffClock = m_Utility.ConvertMinutestoTime(WorkPeriodItem.TimeOffClock)
           
    m_MaxStartPoint = Fix(CInt(Trim(cmbRoundPeriod.Text)) / 2)
    m_MaxEndPoint = Fix(CInt(Trim(cmbRoundEndIncrement.Text)) / 2)
    
    SetWorkPeriodComboBoxes
    
Exit Sub

FillWorkPeriodControlsFromObject_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|FillWorkPeriodCurrentRecord"
    
End Sub


Public Sub AddNewWorkPeriodFromShift() 'SHIFT add button
Dim intI As Integer
Dim intMinutes As Integer
Dim boolNoRecords As Boolean

On Error GoTo AddNewWorkPeriodFromShift_ERROR:

    lvWorkPeriod.listItems.Clear
    
    bWorkPeriodAdd = True

    m_WorkPeriod.CreateFirstWorkPeriod txtShiftID
    FillWorkPerListViewFromObject
    FillWorkPeriodControlsFromObject
        
Exit Sub
    
AddNewWorkPeriodFromShift_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError _
        err.Number, err.Description, "ucShiftMain|AddNewWorkPeriodFromShift"
    End If
    
End Sub

Public Function FillObjectFromWorkPeriodControls()

Dim WorkPeriodItem As CWorkPeriodItem

On Error GoTo FillObjectFromWorkPeriodControls_ERROR

Set WorkPeriodItem = m_WorkPeriod.GetCurrentWorkPeriodItem

With WorkPeriodItem
    
    .StartTime = m_Utility.ConvertTimetoMinutesAMPM(Format(dtpStartTime, "hh:mm AMPM"))
    .startDay = cmbStartDay.ListIndex
    .LateClkInGrace = Check1(0).Value
    
    If ValidateData(mskClockInGrace) Then
        .ClkInGrace = m_Utility.ConvertTimetoMinutes(mskClockInGrace)
    Else
        Exit Function
    End If
    If ValidateData(mskClockInPenalty) Then
        .ClkInPenalty = m_Utility.ConvertTimetoMinutes(mskClockInPenalty)
    Else
        Exit Function
    End If
    
    .RoundingIn = Check1(1).Value
    .RoundingInPeriod = dtpStartRoundPoint.Minute
    .RoundingInIncrement = cmbRoundPeriod.ListIndex
    .RoundingInDirection = cmbStartUpDown.ListIndex
    .EarlyHrsPaid = Check1(2).Value
    .EarlyPaidTime = m_Utility.ConvertTimetoMinutes(mskEarlyPaidTime)
    .FlexStart = Check1(6).Value
    .WorkHrs = m_Utility.ConvertTimetoMinutes(dtpFlexIn)
    .EndTime = m_Utility.ConvertTimetoMinutesAMPM(Format(dtpEndTime, "hh:mm AMPM"))
    .endday = cmbEndDay.ListIndex
    .EarlyClkOutGrace = Check1(5).Value
    
    If ValidateData(mskClockOutGrace) Then
        .ClkOutGrace = m_Utility.ConvertTimetoMinutes(mskClockOutGrace)
    Else
        Exit Function
    End If
    If ValidateData(mskClockOutPenalty) Then
        .ClkOutPenalty = m_Utility.ConvertTimetoMinutes(mskClockOutPenalty)
    Else
        Exit Function
    End If
    
    .RoundingOut = Check1(4).Value
    .RoundingOutPeriod = dtpEndRoundPoint.Minute
    .RoundingOutIncrement = cmbRoundEndIncrement.ListIndex
    .RoundingOutDirection = cmbEndUpDown.ListIndex
    .LateHrsPaid = Check1(3).Value
    .LatePaidTime = m_Utility.ConvertTimetoMinutes(mskLatePaidTime)
    .FlexEnd = Check1(7).Value
    .BreakHrs = m_Utility.ConvertTimetoMinutes(dtpFlexOut)
    .TimeOffClock = m_Utility.ConvertTimetoMinutes(mskTimeOffClock)
    .ShiftID = Trim(txtShiftID)
    .MinHrsBreak = mskMultiplier
    .BreakAdj = m_Utility.ConvertTimetoMinutes(mskBreakAdjustment)
    .MinHrsBreak = m_Utility.ConvertTimetoMinutes(mskMinHours)
    
    SaveWorkPeriodComboBoxes
    
    bWorkPeriodAdd = False
    
End With
    
Exit Function

FillObjectFromWorkPeriodControls_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|FillObjectFromWorkPeriodControls"
    
End Function

Public Function CalcTimeSpan(Tim As String, Rel As Integer) As Integer

Dim iMin As Integer
    
    iMin = m_Utility.ConvertTimetoMinutesAMPM(Format(Tim, "hh:mm AMPM"))
    
    CalcTimeSpan = iMin + (Rel * 1440)

End Function

Public Function CheckTime() As Boolean

Dim sMsg As String

If CalcTimeSpan(dtpStartTime, cmbStartDay.ListIndex) > CalcTimeSpan(dtpEndTime, cmbEndDay.ListIndex) Then
    sMsg = "End time cannot precede the Start time!    "
    MsgBox sMsg, vbCritical
    CheckTime = False
    Exit Function
End If

m_WorkPeriod.GetPreviousTimeOut

If Not m_WorkPeriod.FirstWorkPerRecord Then
    If CalcTimeSpan(dtpStartTime, cmbStartDay.ListIndex) <= CalcTimeSpan(m_WorkPeriod.LastTimeOut, m_WorkPeriod.LastRelEndDay) Then
        sMsg = "Current Work Period Start time cannot equal or precede the previous Work Period End time!    "
        MsgBox sMsg, vbCritical
        CheckTime = False
        Exit Function
    End If
End If

m_WorkPeriod.GetNextTimeIn

If Not m_WorkPeriod.LastWorkPerRecord Then
    If Not bWorkPeriodAdd Then
        If CalcTimeSpan(dtpEndTime, cmbStartDay.ListIndex) >= CalcTimeSpan(m_WorkPeriod.NextTimeIn, m_WorkPeriod.NextRelStartDay) Then
            sMsg = "Current Work Period End time cannot equal or come after the next Work Period Start time!    "
            MsgBox sMsg, vbCritical
            CheckTime = False
            Exit Function
        End If
    End If
End If

CheckTime = True

End Function

Private Sub lvWorkPeriod_Click()

On Error GoTo lvWorkPeriod_Click_ERROR:

Dim iRow As Integer

    If m_Mode = KAdd Or m_Mode = KEdit Then
        If CheckTime Then
            FillObjectFromWorkPeriodControls
        End If
    End If

    iRow = CInt(lvWorkPeriod.SelectedItem.Index)
    
    'iRow = lvWorkPeriod.listItems(CInt(lvWorkPeriod.SelectedItem.Index)).Tag
    
    m_WorkPeriod.MoveToWorkPeriodItem iRow
    
    FillWorkPerListViewFromObject
    FillWorkPeriodControlsFromObject

Exit Sub
lvWorkPeriod_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|lvWorkPeriod_Click"
    
End Sub

Public Function CheckSecurityAccess() As Boolean

Dim rsSecurity As ADODB.Recordset
Dim ssqlMap As String

On Error GoTo CheckSecurityAccess_ERROR:

Set rsSecurity = New ADODB.Recordset
    
    rsSecurity.CursorLocation = adUseClient
    rsSecurity.CursorType = adOpenStatic
    rsSecurity.LockType = adLockReadOnly
    
    ssqlMap = "select * from " & gApp.Database.Identifier & "user_shift_map "
    ssqlMap = ssqlMap & "where shifts_id = " & m_recSet.Fields("id") & " "
    ssqlMap = ssqlMap & "and users_id = '" & gApp.UserID & "'"
    rsSecurity.Open "select * from " & gApp.Database.Identifier & "user_shift_map where shifts_id = " & m_recSet.Fields("id") & " and users_id = '" & gApp.UserID & "'", gApp.Database.ADOConnection
    
    If rsSecurity.EOF And rsSecurity.BOF Then
        
        CheckSecurityAccess = False
        Exit Function
        
    End If
    
    rsSecurity.MoveFirst
    
    If rsSecurity.Fields("write_access") = 1 Then
        
        CheckSecurityAccess = True
        
    Else
        
        CheckSecurityAccess = False
        
    End If

Exit Function

CheckSecurityAccess_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|CheckSecurityAccess"

End Function

Private Sub dtpEndRoundPoint_Change()

On Error GoTo dtpEndRoundPoint_Change_ERROR:

    With dtpEndRoundPoint
    
        If .Minute > m_MaxEndPoint Then
            .Minute = m_MaxEndPoint
        End If
    
        If .Minute = m_MaxEndPoint And (CInt(cmbRoundEndIncrement.Text) = 10 Or CInt(cmbRoundEndIncrement.Text) = 30 _
          Or CInt(cmbRoundEndIncrement.Text) = 60) Then
            cmbEndUpDown.Enabled = True
        Else
            cmbEndUpDown.Enabled = False
        End If
            
    End With
    
Exit Sub

dtpEndRoundPoint_Change_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|dtpEndRoundPoint_Change"

End Sub

Private Sub dtpStartRoundPoint_Change()

On Error GoTo dtpStartRoundPoint_Change_ERROR:

    With dtpStartRoundPoint
    
        If .Minute > m_MaxStartPoint Then
            .Minute = m_MaxStartPoint
        End If
    
        If .Minute = m_MaxStartPoint And (CInt(cmbRoundPeriod.Text) = 10 Or CInt(cmbRoundPeriod.Text) = 30 _
          Or CInt(cmbRoundPeriod.Text) = 60) Then
            cmbStartUpDown.Enabled = True
        Else
            cmbStartUpDown.Enabled = False
        End If
            
    End With
    
Exit Sub

dtpStartRoundPoint_Change_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|dtpStartRoundPoint_Change"

End Sub

Private Sub mskAutoLunch_Change()

    CheckMskEdtBox mskAutoLunch
    
End Sub

Private Sub mskBreakAdjustment_Change()

    CheckMskEdtBox mskBreakAdjustment
    
End Sub

Private Sub mskClockInGrace_Change()

    CheckMskEdtBox mskClockInGrace
    
End Sub

Private Sub mskClockInPenalty_Change()

    CheckMskEdtBox mskClockInPenalty
    
End Sub

Private Sub mskClockOutGrace_Change()

    CheckMskEdtBox mskClockOutGrace
    
End Sub

Private Sub mskClockOutPenalty_Change()
    
    CheckMskEdtBox mskClockOutPenalty

End Sub

Private Sub mskEarlyPaidTime_Change()

    CheckMskEdtBox mskEarlyPaidTime
    
End Sub

Private Sub mskLatePaidTime_Change()

    CheckMskEdtBox mskLatePaidTime

End Sub

Private Sub mskMinAutoLunch_Change()

    CheckMskEdtBox mskMinAutoLunch
    
End Sub

Private Sub mskMinHours_Change()

    CheckMskEdtBox mskMinHours
    
End Sub

Public Sub CheckMskEdtBox(mskBox As MaskEdBox)
Dim st As String
Static appchanged As Boolean

On Error GoTo CheckMskEdtBox_ERROR:

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskBox.Text
    
    st = mskBox.Text
    If Mid(mskBox.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskBox.Text, 4, 1)) >= 6 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskBox.Text = st
            Beep
        End If
    End If

Exit Sub

CheckMskEdtBox_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftMain|CheckMskEdtBox"

End Sub

Private Sub Text1_Change(Index As Integer)

    lblShift = Text1(1)
    lblShift2 = Text1(1)
    
End Sub

Private Sub Text1_GotFocus(Index As Integer)

    Text1(1).SelStart = 0
    Text1(1).SelLength = Len(Trim(Text1(1).Text))

End Sub

