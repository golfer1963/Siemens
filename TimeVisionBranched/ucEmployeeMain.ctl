VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl ucEmployeeMain 
   ClientHeight    =   10845
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   16230
   ScaleHeight     =   10845
   ScaleWidth      =   16230
   Begin TabDlg.SSTab SSTab1 
      Height          =   9975
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   15975
      _ExtentX        =   28178
      _ExtentY        =   17595
      _Version        =   393216
      Style           =   1
      Tabs            =   4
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
      TabPicture(0)   =   "ucEmployeeMain.ctx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "frmEnable"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Officer Mapping"
      TabPicture(1)   =   "ucEmployeeMain.ctx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "frOfficers"
      Tab(1).Control(1)=   "lblUserName(0)"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Alias Mapping"
      TabPicture(2)   =   "ucEmployeeMain.ctx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "frAlias"
      Tab(2).Control(1)=   "lblUserName(1)"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "Shift Differential Mapping"
      TabPicture(3)   =   "ucEmployeeMain.ctx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "frShiftDiff"
      Tab(3).Control(1)=   "lblUserName(2)"
      Tab(3).ControlCount=   2
      Begin VB.Frame frShiftDiff 
         Height          =   4095
         Left            =   -74760
         TabIndex        =   42
         Top             =   840
         Width           =   6855
         Begin VB.Frame Frame5 
            Caption         =   "Shift Differentials"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3735
            Left            =   120
            TabIndex        =   43
            Top             =   240
            Width           =   6615
            Begin VB.CheckBox chkShiftDiffSelOnly 
               Caption         =   "Selected Items only"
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
               TabIndex        =   44
               Top             =   360
               Width           =   2415
            End
            Begin FPSpread.vaSpread sprShiftDiff 
               Height          =   2175
               Left            =   1320
               TabIndex        =   45
               Top             =   720
               Width           =   3960
               _Version        =   196608
               _ExtentX        =   6985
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
               MaxRows         =   1
               ScrollBars      =   2
               SpreadDesigner  =   "ucEmployeeMain.ctx":0070
               VisibleCols     =   3
            End
         End
      End
      Begin VB.Frame frAlias 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3615
         Left            =   -74760
         TabIndex        =   32
         Top             =   840
         Width           =   7815
         Begin VB.Frame Frame3 
            Caption         =   "Alias"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3255
            Left            =   120
            TabIndex        =   33
            Top             =   240
            Width           =   7455
            Begin VB.CommandButton cmdAddAlias 
               Caption         =   "Add"
               Height          =   375
               Left            =   3720
               TabIndex        =   36
               Top             =   2520
               Width           =   975
            End
            Begin VB.CommandButton cmdDeleteAlias 
               Caption         =   "Delete"
               Height          =   375
               Left            =   4680
               TabIndex        =   35
               Top             =   2520
               Width           =   975
            End
            Begin VB.CheckBox ckOverride 
               Caption         =   "Override System Rulesets"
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
               Left            =   960
               TabIndex        =   34
               Top             =   360
               Visible         =   0   'False
               Width           =   2775
            End
            Begin ComctlLib.ListView lvAlias 
               Height          =   1695
               Left            =   960
               TabIndex        =   37
               Top             =   720
               Width           =   4695
               _ExtentX        =   8281
               _ExtentY        =   2990
               View            =   3
               LabelWrap       =   -1  'True
               HideSelection   =   -1  'True
               _Version        =   327682
               ForeColor       =   -2147483640
               BackColor       =   -2147483643
               BorderStyle     =   1
               Appearance      =   1
               NumItems        =   4
               BeginProperty ColumnHeader(1) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
                  Key             =   ""
                  Object.Tag             =   ""
                  Text            =   "Badge"
                  Object.Width           =   1147
               EndProperty
               BeginProperty ColumnHeader(2) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
                  SubItemIndex    =   1
                  Key             =   ""
                  Object.Tag             =   ""
                  Text            =   "Paycode"
                  Object.Width           =   1764
               EndProperty
               BeginProperty ColumnHeader(3) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
                  SubItemIndex    =   2
                  Key             =   ""
                  Object.Tag             =   ""
                  Text            =   "Department"
                  Object.Width           =   1764
               EndProperty
               BeginProperty ColumnHeader(4) {0713E8C7-850A-101B-AFC0-4210102A8DA7} 
                  SubItemIndex    =   3
                  Key             =   ""
                  Object.Tag             =   ""
                  Text            =   "State"
                  Object.Width           =   529
               EndProperty
            End
         End
      End
      Begin VB.Frame frOfficers 
         Height          =   4095
         Left            =   -74760
         TabIndex        =   28
         Top             =   840
         Width           =   6855
         Begin VB.Frame Frame4 
            Caption         =   "Officers"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3735
            Left            =   120
            TabIndex        =   29
            Top             =   240
            Width           =   6615
            Begin VB.CheckBox chkSelectedOnly 
               Caption         =   "Selected Items only"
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
               TabIndex        =   30
               Top             =   360
               Width           =   2415
            End
            Begin FPSpread.vaSpread SprOfficers 
               Height          =   2175
               Left            =   1320
               TabIndex        =   31
               Top             =   720
               Width           =   3840
               _Version        =   196608
               _ExtentX        =   6773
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
               MaxCols         =   4
               MaxRows         =   1
               ScrollBars      =   2
               SpreadDesigner  =   "ucEmployeeMain.ctx":033F
               VisibleCols     =   4
            End
         End
      End
      Begin VB.Frame frmEnable 
         Height          =   9495
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   14055
         Begin VB.Frame frmCustMain 
            Caption         =   "Employee Information"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   9255
            Left            =   120
            TabIndex        =   3
            Top             =   120
            Width           =   13575
            Begin VB.Frame Frame2 
               Caption         =   "Schedule Mover"
               Height          =   855
               Left            =   120
               TabIndex        =   61
               Top             =   6360
               Width           =   9375
               Begin MSComCtl2.DTPicker DTScheduleMover 
                  Height          =   375
                  Left            =   480
                  TabIndex        =   64
                  Top             =   240
                  Width           =   1695
                  _ExtentX        =   2990
                  _ExtentY        =   661
                  _Version        =   393216
                  Format          =   221642753
                  CurrentDate     =   40735
               End
               Begin VB.ComboBox cbMoveSchedule 
                  Height          =   315
                  Left            =   3600
                  Style           =   2  'Dropdown List
                  TabIndex        =   62
                  Top             =   240
                  Width           =   3495
               End
               Begin VB.Label lbCustsetup 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Schedule:"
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
                  Index           =   13
                  Left            =   2400
                  TabIndex        =   63
                  Top             =   240
                  Width           =   1095
               End
            End
            Begin VB.Frame Frame1 
               Caption         =   "Ruleset Override"
               Height          =   855
               Left            =   3120
               TabIndex        =   53
               Top             =   2880
               Width           =   9975
               Begin VB.CheckBox chRO 
                  Caption         =   "Rounding"
                  Height          =   255
                  Index           =   4
                  Left            =   6720
                  TabIndex        =   58
                  Top             =   360
                  Width           =   1815
               End
               Begin VB.CheckBox chRO 
                  Caption         =   "Auto Lunch"
                  Height          =   255
                  Index           =   3
                  Left            =   5040
                  TabIndex        =   57
                  Top             =   360
                  Width           =   1575
               End
               Begin VB.CheckBox chRO 
                  Caption         =   "General"
                  Height          =   255
                  Index           =   2
                  Left            =   3480
                  TabIndex        =   56
                  Top             =   360
                  Width           =   1455
               End
               Begin VB.CheckBox chRO 
                  Caption         =   "Time Card Config"
                  Height          =   255
                  Index           =   1
                  Left            =   1560
                  TabIndex        =   55
                  Top             =   360
                  Width           =   1815
               End
               Begin VB.CheckBox chRO 
                  Caption         =   "Overtime"
                  Height          =   255
                  Index           =   0
                  Left            =   240
                  TabIndex        =   54
                  Top             =   360
                  Width           =   1215
               End
            End
            Begin VB.Frame fraPTO 
               Height          =   2175
               Left            =   120
               TabIndex        =   47
               Top             =   3720
               Width           =   13215
               Begin VB.Frame fraPTO1 
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   9.75
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   1695
                  Left            =   120
                  TabIndex        =   48
                  Top             =   120
                  Width           =   12975
                  Begin VB.CheckBox Check1 
                     Caption         =   "Lock"
                     Height          =   375
                     Left            =   10920
                     TabIndex        =   73
                     Top             =   840
                     Width           =   1335
                  End
                  Begin MSMask.MaskEdBox txtPTO 
                     Height          =   375
                     Left            =   2040
                     TabIndex        =   49
                     Top             =   240
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin MSMask.MaskEdBox txtUPTO 
                     Height          =   375
                     Left            =   4800
                     TabIndex        =   50
                     Top             =   240
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin MSMask.MaskEdBox txtSick 
                     Height          =   375
                     Left            =   11040
                     TabIndex        =   65
                     Top             =   240
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin MSMask.MaskEdBox txtPPL 
                     Height          =   375
                     Left            =   7680
                     TabIndex        =   68
                     Top             =   240
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin MSMask.MaskEdBox txtNonAccural 
                     Height          =   375
                     Left            =   4800
                     TabIndex        =   74
                     Top             =   840
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin MSMask.MaskEdBox txtBeginPTO 
                     Height          =   375
                     Left            =   7680
                     TabIndex        =   75
                     Top             =   840
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin MSMask.MaskEdBox txtCOPTO 
                     Height          =   375
                     Left            =   9840
                     TabIndex        =   76
                     Top             =   840
                     Width           =   735
                     _ExtentX        =   1296
                     _ExtentY        =   661
                     _Version        =   393216
                     AllowPrompt     =   -1  'True
                     MaxLength       =   6
                     Mask            =   "999:99"
                     PromptChar      =   "#"
                  End
                  Begin VB.Label lbYear 
                     Alignment       =   1  'Right Justify
                     Caption         =   "Current Year"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   9.75
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   255
                     Left            =   0
                     TabIndex        =   72
                     Top             =   840
                     Width           =   2655
                  End
                  Begin VB.Label lbVacation 
                     Alignment       =   1  'Right Justify
                     Caption         =   "Non-Accural:"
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
                     Left            =   3000
                     TabIndex        =   71
                     Top             =   840
                     Width           =   1695
                  End
                  Begin VB.Label lbVacation 
                     Alignment       =   1  'Right Justify
                     Caption         =   "Beginning PTO:"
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
                     Index           =   1
                     Left            =   5520
                     TabIndex        =   70
                     Top             =   840
                     Width           =   2055
                  End
                  Begin VB.Label lbFlexPTO 
                     Alignment       =   1  'Right Justify
                     Caption         =   "PPL:"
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
                     Left            =   6120
                     TabIndex        =   69
                     Top             =   240
                     Width           =   1455
                  End
                  Begin VB.Label lbVacation 
                     Alignment       =   1  'Right Justify
                     Caption         =   "CO PTO:"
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
                     Left            =   7920
                     TabIndex        =   67
                     Top             =   840
                     Width           =   1815
                  End
                  Begin VB.Label lbVacation 
                     Alignment       =   1  'Right Justify
                     Caption         =   "Sick:"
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
                     Left            =   9720
                     TabIndex        =   66
                     Top             =   240
                     Width           =   1215
                  End
                  Begin VB.Label lbVacation 
                     Alignment       =   1  'Right Justify
                     Caption         =   "UPTO:"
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
                     Index           =   0
                     Left            =   2880
                     TabIndex        =   52
                     Top             =   240
                     Width           =   1815
                  End
                  Begin VB.Label lbVacation 
                     Alignment       =   1  'Right Justify
                     Caption         =   "PTO:"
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
                     Left            =   480
                     TabIndex        =   51
                     Top             =   240
                     Width           =   1455
                  End
               End
            End
            Begin VB.TextBox txtAccessId 
               Height          =   375
               Left            =   1440
               TabIndex        =   38
               Top             =   2280
               Width           =   1215
            End
            Begin VB.ComboBox cbEmplyCodes 
               Height          =   288
               Left            =   6480
               Locked          =   -1  'True
               Style           =   2  'Dropdown List
               TabIndex        =   10
               Top             =   360
               Width           =   3495
            End
            Begin VB.ComboBox cbDepartments 
               Height          =   288
               Left            =   6480
               Locked          =   -1  'True
               Style           =   2  'Dropdown List
               TabIndex        =   9
               Top             =   840
               Width           =   3495
            End
            Begin VB.CheckBox ckSync 
               Alignment       =   1  'Right Justify
               Caption         =   "Synchronize with Payroll"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   492
               Left            =   8160
               TabIndex        =   8
               Top             =   2160
               Width           =   1812
            End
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
               Left            =   3000
               TabIndex        =   7
               Top             =   1800
               Width           =   1095
            End
            Begin VB.ComboBox cbSchedule 
               Height          =   315
               Left            =   6480
               Style           =   2  'Dropdown List
               TabIndex        =   6
               Top             =   1800
               Width           =   3495
            End
            Begin VB.ComboBox cboCostCenter 
               Height          =   288
               Left            =   6480
               Locked          =   -1  'True
               Style           =   2  'Dropdown List
               TabIndex        =   5
               Top             =   1320
               Width           =   3495
            End
            Begin VB.TextBox txtPassword 
               Height          =   375
               IMEMode         =   3  'DISABLE
               Left            =   1440
               MaxLength       =   10
               PasswordChar    =   "*"
               TabIndex        =   4
               Top             =   3240
               Width           =   1455
            End
            Begin MSMask.MaskEdBox txtBadge 
               Height          =   375
               Left            =   1440
               TabIndex        =   11
               Top             =   1800
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   661
               _Version        =   393216
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox txtIDNumber 
               Height          =   375
               Left            =   1440
               TabIndex        =   12
               Top             =   1320
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   661
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   16
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox txtFirstName 
               Height          =   375
               Left            =   1440
               TabIndex        =   13
               Top             =   360
               Width           =   2655
               _ExtentX        =   4683
               _ExtentY        =   661
               _Version        =   393216
               MaxLength       =   25
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox txtLastName 
               Height          =   375
               Left            =   1440
               TabIndex        =   14
               Top             =   840
               Width           =   2655
               _ExtentX        =   4683
               _ExtentY        =   661
               _Version        =   393216
               MaxLength       =   25
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox txtState 
               Height          =   375
               Left            =   3600
               TabIndex        =   15
               Top             =   1320
               Width           =   495
               _ExtentX        =   873
               _ExtentY        =   661
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskActiveDate 
               Height          =   375
               Left            =   1440
               TabIndex        =   16
               Top             =   2760
               Width           =   1155
               _ExtentX        =   2037
               _ExtentY        =   661
               _Version        =   393216
               MaxLength       =   10
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "mm/dd/yyyy"
               Mask            =   "##/##/####"
               PromptChar      =   "#"
            End
            Begin MSMask.MaskEdBox txtBase_Rate 
               Height          =   252
               Left            =   6480
               TabIndex        =   59
               Top             =   2160
               Width           =   612
               _ExtentX        =   1085
               _ExtentY        =   450
               _Version        =   393216
               MaxLength       =   5
               Format          =   "$#,##0.00;($#,##0.00)"
               Mask            =   "##.##"
               PromptChar      =   "_"
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Base Rate:"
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
               Index           =   12
               Left            =   4680
               TabIndex        =   60
               Top             =   2160
               Width           =   1692
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Access ID:"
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
               Left            =   240
               TabIndex        =   39
               Top             =   2280
               Width           =   1095
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Employee Class:"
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
               Left            =   4560
               TabIndex        =   27
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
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
               Height          =   375
               Index           =   7
               Left            =   240
               TabIndex        =   26
               Top             =   840
               Width           =   1095
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Badge No:"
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
               Index           =   1
               Left            =   240
               TabIndex        =   25
               Top             =   1800
               Width           =   1095
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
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
               Height          =   375
               Index           =   0
               Left            =   240
               TabIndex        =   24
               Top             =   360
               Width           =   1095
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Payroll ID:"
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
               Left            =   240
               TabIndex        =   23
               Top             =   1320
               Width           =   1095
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Default Department:"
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
               Left            =   4560
               TabIndex        =   22
               Top             =   840
               Width           =   1815
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "State:"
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
               Index           =   9
               Left            =   2880
               TabIndex        =   21
               Top             =   1320
               Width           =   615
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Active Date:"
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
               Left            =   240
               TabIndex        =   20
               Top             =   2760
               Width           =   1080
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Schedule:"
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
               Left            =   4560
               TabIndex        =   19
               Top             =   1800
               Width           =   1815
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
               Caption         =   "Default Cost Center:"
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
               Left            =   4560
               TabIndex        =   18
               Top             =   1320
               Width           =   1815
            End
            Begin VB.Label lbCustsetup 
               Alignment       =   1  'Right Justify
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
               Height          =   255
               Index           =   11
               Left            =   360
               TabIndex        =   17
               Top             =   3240
               Width           =   975
            End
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
         Left            =   -74640
         TabIndex        =   46
         Top             =   600
         Width           =   4815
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
         Left            =   -74640
         TabIndex        =   41
         Top             =   600
         Width           =   4935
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
         Left            =   -74640
         TabIndex        =   40
         Top             =   600
         Width           =   4815
      End
   End
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8055
      _LayoutVersion  =   1
      _ExtentX        =   14208
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucEmployeeMain.ctx":061D
   End
End
Attribute VB_Name = "ucEmployeeMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Private m_EmployeeRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_EmployeeClassRecSet As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_CostCenterRecSet As ADODB.Recordset
Private m_HolidaysRecSet As ADODB.Recordset
Private m_ScheduleRecSet As ADODB.Recordset
Private m_Alias As ADODB.Recordset
Private m_AttCodeRecSet As ADODB.Recordset
Private m_SDGroupRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset



Private m_Utility As cUtility
Private m_Mode As Integer
Private m_lbStatus As Control
Private m_pbStatus As Control

Dim strSection As String













Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2


Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property



Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

     Set m_AttCodeRecSet = vNewValue

End Property

Public Property Let CostCenterRecSet(ByVal vNewValue As Variant)

     Set m_CostCenterRecSet = vNewValue

End Property

Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

     Set m_ScheduleRecSet = vNewValue

End Property

Public Property Let EmplCodeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeClassRecSet = vNewValue

End Property

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
    Select Case Tool.ID
    
        Case 1
        
            AddNewRecord
            
        Case 2
        
            EditRecord
                        
        Case 3
        
            m_EmployeeRecSet.MoveFirst
            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_EmployeeRecSet.BOF Then
                m_EmployeeRecSet.MovePrevious
            End If
            
            If m_EmployeeRecSet.BOF Then
               m_EmployeeRecSet.MoveFirst
            End If
            
            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_EmployeeRecSet.EOF Then
                m_EmployeeRecSet.MoveNext
            End If
            
            If m_EmployeeRecSet.EOF Then
                m_EmployeeRecSet.MoveLast
            End If

            FillScreenwithCurrentRecord
            
        Case 6
        
            m_EmployeeRecSet.MoveLast
            FillScreenwithCurrentRecord
            
        Case 7
               
            CommitUpdate
            frmMain.SetFocus
            
        Case 8
        
            CancelUpdate
            frmMain.SetFocus
            
        Case 9
        
            DeleteRecord
            
        Case 10
        
            FindRecord

        Case 11
        
            Load frmTimeRule
            frmTimeRule.PayCodeRecSet = m_PayCodeRecSet
            frmTimeRule.ConfigRecSet = m_ConfigRecSet
            frmTimeRule.HolidayRecSet = m_HolidaysRecSet
            frmTimeRule.FillComboBoxes
            frmTimeRule.OpenDynaset ("EMP" & Trim(txtIDNumber.Text))
            frmTimeRule.FillPayCodeRateSpread
            frmTimeRule.FillHolidayList
            frmTimeRule.FillAccrualSpreads
            frmTimeRule.SetOverride m_EmployeeRecSet!Override_rulesets
            frmTimeRule.SetTabs
            frmTimeRule.Show 1
            Unload frmTimeRule

        Case 12
        
            Load frmFillSlots
            frmFillSlots.BadgeMapRecSet = m_Alias
            frmFillSlots.ConfigRecSet = m_ConfigRecSet
            frmFillSlots.EmployeeClassRecSet = m_EmployeeClassRecSet
            frmFillSlots.EmployeeRecSet = m_EmployeeRecSet
            frmFillSlots.DepartmentRecSet = m_DeptRecSet
            frmFillSlots.ScheduleRecSet = m_ScheduleRecSet
            frmFillSlots.AttCodeRecSet = m_AttCodeRecSet
            frmFillSlots.Badge = Trim(txtIDNumber.Text)
            frmFillSlots.PayPeriodRecSet = m_PayPeriodRecSet
            frmFillSlots.Show 1
            Unload frmFillSlots
            
        Case 0
        
            RunIntelliSync
            
    End Select
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|ACBCustMain|Click"

End Sub


Public Sub FillScreenwithCurrentRecord()
Dim ClockMin As Single
Dim i As Integer
Dim ROValue As Integer

On Error GoTo FillScreenwithCurrentRecord_ERROR

Set m_Utility = New cUtility

    If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then

        strSection = "Setting textbox: Firstname"
        txtFirstName.Text = Trim(m_EmployeeRecSet!FirstName)
        strSection = "Setting textbox: Lastname"
        txtLastName.Text = Trim(m_EmployeeRecSet!Lastname)
        strSection = "Setting textbox: ID"
        txtIDNumber.Text = Trim(m_EmployeeRecSet!ID)
        strSection = "Setting textbox: Badge"
        txtBadge.Text = Trim(m_EmployeeRecSet!Badge)
        strSection = "Setting textbox: State"
        txtState.Text = Trim(m_EmployeeRecSet!State)
        strSection = "Setting textbox: Password"
        txtPassword.Text = Trim(m_EmployeeRecSet!Password)
        strSection = "Setting textbox: Access ID"
        txtAccessId = Trim(m_EmployeeRecSet!access_id)
        If IsNull(m_EmployeeRecSet!ActiveDate) Or m_EmployeeRecSet!ActiveDate = "" Then
            mskActiveDate.Text = "##/##/####"
        Else
            mskActiveDate.Text = Format(Trim(m_EmployeeRecSet!ActiveDate), "mm/dd/yyyy")
        End If

        strSection = "Fill check boxes from Database."
        If m_EmployeeRecSet!Inactive Then
            CKInactive.Value = 1
        Else
            CKInactive.Value = 0
        End If
        
        If m_EmployeeRecSet!Payroll_Sync Then
            ckSync.Value = 1
        Else
            ckSync.Value = 0
        End If
        
        ROValue = m_EmployeeRecSet!Override_rulesets
        For i = 4 To 0 Step -1
            If ROValue >= 2 ^ i Then
                chRO(i).Value = 1
                ROValue = ROValue - (2 ^ i)
            Else
                chRO(i).Value = 0
            End If
        Next i
        
        strSection = "Fill vacation, sick, personal time."
        txtPTO.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!PTO)
        txtUPTO.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!UPTO)
        txtBeginPTO.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!BeginningPTO)
        txtCOPTO.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!COPTO)
        txtSick.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!Sick)
        txtPPL.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!PPL)
        txtNonAccural.Text = m_Utility.ConvertMinutestoTime3HourPlaces(m_EmployeeRecSet!nonAccural)
        txtBase_Rate.Text = Format(m_EmployeeRecSet!Base_Rate, "00.00")
        
        
        If Not IsNull(m_EmployeeRecSet!Sch_Move_Date) Then
            DTScheduleMover.Value = Format(m_EmployeeRecSet!Sch_Move_Date, "mm/dd/yyyy")
        End If
              
        strSection = "SetComboBoxes"
        SetComboBoxes
        
        strSection = "FillUserSpr"
        If chkSelectedOnly = 1 Then
            FillUserSPRSelectedOnly
        Else
            FillUserSPR
        End If
       
        strSection = "FillShiftDiffSpr"
        If chkShiftDiffSelOnly = 1 Then
            FillShiftDiffSPRSelectedOnly
        Else
            FillShiftDiffSPR
        End If
       
        strSection = "FillAliasList"
        FillAliasList
        
    Else
    
        txtFirstName.Text = ""
        txtLastName.Text = ""
        txtIDNumber.Text = ""
        txtBadge.Text = ""
        txtPTO.Text = "000:00"
        txtUPTO.Text = "000:00"
        txtBeginPTO.Text = "000:00"
        txtCOPTO.Text = "000:00"
        txtSick.Text = "000:00"
        txtPPL.Text = "000:00"
        txtNonAccural.Text = "000:00"
        
        
        txtBase_Rate.Text = "000:00"
        
        ckOverride.Value = 0
        ckSync.Value = 0
        CKInactive.Value = 0
        txtState = ""
        txtPassword.Text = ""
        txtAccessId = ""
        
        strSection = "Setting combo boxes index to 0."
        cbEmplyCodes.ListIndex = 0
        cboCostCenter.ListIndex = 0
        cbDepartments.ListIndex = 0
        cbSchedule.ListIndex = 0
        
    End If
    
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:
  
    txtFirstName.Text = ""
    txtLastName.Text = ""
    txtIDNumber.Text = ""
    txtBadge.Text = ""
    txtPTO.Text = "000:00"
    txtUPTO.Text = "000:00"
    txtBeginPTO.Text = "000:00"
    txtCOPTO.Text = "000:00"
    txtSick.Text = "000:00"
    txtPPL.Text = "000:00"
    txtNonAccural.Text = "000:00"
    txtBase_Rate.Text = "00.00"
    ckOverride.Value = 0
    ckSync.Value = 0
    CKInactive.Value = 0
    txtState = ""
    txtPassword.Text = ""
    txtAccessId = ""
    cbEmplyCodes.ListIndex = 0
    cboCostCenter.ListIndex = 0
    cbDepartments.ListIndex = 0
    cbSchedule.ListIndex = 0
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|FillScreenwithCurrentRecord", strSection
        
End Sub

Public Sub SetEditMode(Mode As Integer)
Dim i  As Integer
Dim editMode As Boolean

    '
    ' Set screen for editing
    '
    m_Mode = Mode
    
    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
    
    cbEmplyCodes.Locked = Not editMode
    cbDepartments.Locked = Not editMode
    cboCostCenter.Locked = Not editMode
    cbSchedule.Locked = Not editMode
    
    EnableDisableButtons
    
End Sub

Public Sub AddNewRecord()

On Error GoTo ADDNEWRECORD_ERROR
    '
    ' Set buttons to edit mode
    '
    SetEditMode KAdd
    
    '
    ' Set record to add mode
    '
    
    lvAlias.listItems.Clear
    
    
    strSection = "m_Employeerecset.AddNew"
    m_EmployeeRecSet.AddNew

    strSection = "FillUserSpr"
    FillUserSPR
    
    strSection = "FillShifrDiffSpr"
    FillShiftDiffSPR

    strSection = "Set Defaults"
    
    txtFirstName.Text = ""
    txtLastName.Text = ""
    txtIDNumber.Text = ""
    txtBadge.Text = ""
    mskActiveDate.Text = "##/##/####"
    txtPTO.Text = "000:00"
    txtUPTO.Text = "000:00"
    txtBeginPTO.Text = "000:00"
    txtCOPTO.Text = "000:00"
    txtSick.Text = "000:00"
    txtPPL.Text = "000:00"
    txtNonAccural.Text = "000:00"
    txtBase_Rate.Text = "00.00"
    
    ckOverride.Value = 0
    ckSync.Value = 0
    CKInactive.Value = 0
    txtState = ""
    txtPassword.Text = ""
    txtAccessId = ""
    
    strSection = "Setting combo boxes index to 0."
    cbEmplyCodes.ListIndex = 0
    cbDepartments.ListIndex = 0
    cboCostCenter.ListIndex = 0
    cbSchedule.ListIndex = 0
    
    strSection = "SetFocus on FirstName"
    If txtFirstName.Visible Then
        'txtFirstName.SetFocus
    End If
    
    Exit Sub
    
ADDNEWRECORD_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|AddNewRecord", strSection
          
End Sub

Public Sub CommitUpdate()
Dim i As Integer
Dim ROValue As Integer
Dim prevBadge As String
Dim sMsg As String
Dim SQLStr As String
On Error GoTo LocalErr:

Set m_Utility = New cUtility

    If Not ValidateData Then
        Exit Sub
    End If
    
    With m_EmployeeRecSet
    
        If IsNull(!Badge) Then
            prevBadge = "-1"
        Else
            prevBadge = !Badge
        End If
    
        !FirstName = txtFirstName.Text
        !Lastname = txtLastName.Text
        !ID = txtIDNumber.Text
        !Badge = Trim(m_Utility.UTReplaceChars(txtBadge.Text, "#", " "))
        !ActiveDate = Trim(mskActiveDate.Text)
        !Sch_Move_Date = Format(DTScheduleMover.Value, "yyyy/mm/dd")
        
        
                    
        If ValidateMaskEditData(txtPTO) Then
            !PTO = m_Utility.ConvertTimetoMinutes(txtPTO.Text)
        Else
            Exit Sub
        End If
        
        If ValidateMaskEditData(txtUPTO) Then
            !UPTO = m_Utility.ConvertTimetoMinutes(txtUPTO.Text)
        Else
            Exit Sub
        End If
                        
        If ValidateMaskEditData(txtCOPTO) Then
            !COPTO = m_Utility.ConvertTimetoMinutes(txtCOPTO.Text)
        Else
            Exit Sub
        End If
        
        If ValidateMaskEditData(txtPPL) Then
            !PPL = m_Utility.ConvertTimetoMinutes(txtPPL.Text)
        Else
            Exit Sub
        End If
                        
        If ValidateMaskEditData(txtNonAccural) Then
            !nonAccural = m_Utility.ConvertTimetoMinutes(txtNonAccural.Text)
        Else
            Exit Sub
        End If
                
        
        If ValidateMaskEditData(txtBeginPTO) Then
            !BeginningPTO = m_Utility.ConvertTimetoMinutes(txtBeginPTO)
        Else
            Exit Sub
        End If

                                       
        
        !Inactive = CKInactive.Value
        !Override_rulesets = ckOverride.Value
        !Payroll_Sync = ckSync.Value
        !State = Trim(txtState.Text)
        !Password = Trim(txtPassword.Text)
        !Base_Rate = txtBase_Rate.Text
        !access_id = Trim(txtAccessId)
        !Sick = 0
        
        
        !UsedPTO = 0
        !COPTO1 = 0
        !COPTOBalance = 0
 
        '
        ' rule set overirde
        '
        
        For i = 0 To 4
            If chRO(i).Value = 1 Then
                ROValue = ROValue + 2 ^ i
            End If
        Next i
        
        
        
        
        
        
        !Override_rulesets = ROValue
        
        SaveComboBoxes
        SaveUserSpr
        
        If m_Mode = KAdd Then
            UpdateRings
        End If
            
        .Update
        
        If prevBadge <> "" And prevBadge <> !Badge Then
        
            sMsg = "Do you want to update badge data for employee?"
    
            If MsgBox(sMsg, vbYesNo, "Employee Maintenance") Then
             
                SQLStr = "Update " & gApp.Database.Identifier & " Day_hour_Employee set badge = '" & !Badge & "'"
                SQLStr = SQLStr & " where badge = '" & prevBadge & "' "
                
                gApp.Database.ADOConnection.Execute SQLStr
                
                SQLStr = "Update " & gApp.Database.Identifier & " User_Employee_Map set Employee_ID = '" & !Badge & "'"
                SQLStr = SQLStr & " where Employee_ID  = '" & prevBadge & "' "
                
                gApp.Database.ADOConnection.Execute SQLStr
                
            End If
            
        End If
        
        If m_Mode = KAdd Then
            .MoveLast
        End If
        
    End With
    
    SetEditMode False

Exit Sub
    
LocalErr:
    
    If err.Number = -2147217900 Then
    
        MsgBox "You have tried to save a badge number that already exists in the database. Please try a different badge number and resave."
        txtBadge.SetFocus
        txtBadge.SelStart = 0
        Exit Sub
        
    End If
    
    MsgBox Error
    
    MsgBox "TimeVision detected updated data", vbInformation
    frmMain.InitControls
    m_Mode = 0
    EnableDisableButtons
    FillScreenwithCurrentRecord
    
    Exit Sub
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|CommitUpdate"
    
End Sub

Public Sub UpdateRings()

Dim sMsg As String
Dim SQLStr As String

    sMsg = "Do you want to process rings for the new employee?"
    
    If MsgBox(sMsg, vbYesNo, "Employee Maintenance") Then
     
        SQLStr = "Update " & gApp.Database.Identifier & " RINGS set processed = 0 "
        SQLStr = SQLStr & " where badge = '" & Trim(m_EmployeeRecSet!Badge) & "' "
        SQLStr = SQLStr & "and processed = 2"
        
        gApp.Database.ADOConnection.Execute SQLStr
        
    End If
    
End Sub

Public Sub CancelUpdate()

On Error GoTo CANCELUPDATE_ERROR

    If m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF Then Exit Sub

    m_EmployeeRecSet.CancelUpdate
    SetEditMode False
    FillScreenwithCurrentRecord
    
Exit Sub
    
CANCELUPDATE_ERROR:
 
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|CancelUpdate"

End Sub

Public Sub EditRecord()

On Error GoTo EDITRECORD_ERROR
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
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|EditRecord"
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
        frmCustMain.Enabled = False
    End If
    
    ACBCustMain.Tools(0).Enabled = gApp.IsIntellisyncPresent 'Intellisync button
  
    If gApp.UserObject.PTO_Access = 0 Then 'No PTO access
        fraPTO.Enabled = False
    End If
    
    If gApp.UserObject.AssocMain = 1 Then 'Read Only
    
        If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then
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
            ACBCustMain.Tools(10).Enabled = True
            ACBCustMain.Tools(11).Enabled = False
            ACBCustMain.Tools(12).Enabled = False
            ACBCustMain.Tools(0).Enabled = False
        Else
            'No Records present- Empty Record Set
            For i = 1 To 12
                ACBCustMain.Tools(i).Enabled = False
            Next i
            ACBCustMain.Tools(0).Enabled = False
        End If
                
    Else   ' Full Access!!!!!!
    
        If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then 'Records are present
            
            If editMode = True Then
                'Edit Mode
                For i = 1 To 6
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                For i = 7 To 8
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                For i = 9 To 12
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = False
                frmCustMain.Enabled = True
            Else
                'Non-Edit mode
                For i = 1 To 6
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                For i = 7 To 8
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                For i = 9 To 12
                    ACBCustMain.Tools(i).Enabled = True
                Next i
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
                For i = 9 To 12
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = False
            Else
                'Non-Edit mode
                ACBCustMain.Tools(1).Enabled = True
                For i = 2 To 12
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = True
            End If

        End If
        
    End If


End Sub



Public Sub DeleteRecord()
Dim result As Integer
Dim recPlace As Variant

On Error GoTo DeleteRecord_ERROR
    '
    ' Confirm delete
    '
    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub
    
    m_EmployeeRecSet.Delete
    m_EmployeeRecSet.Update
    
    '
    ' Move to next record
    '
    If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then
    
        If m_EmployeeRecSet.EOF = True Then
            m_EmployeeRecSet.MoveLast
        Else
           m_EmployeeRecSet.MoveNext
            If m_EmployeeRecSet.EOF Then
                On Error Resume Next
                m_EmployeeRecSet.MoveLast
            End If
        End If
        
    End If
      
    FillScreenwithCurrentRecord
    EnableDisableButtons
    
    Exit Sub
    
DeleteRecord_ERROR:

    FillScreenwithCurrentRecord
    EnableDisableButtons

  
End Sub

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property


Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue
    
End Property

Public Property Let SDGroupRecSet(ByVal vNewValue As Variant)

    Set m_SDGroupRecSet = vNewValue
    
End Property


Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then
        m_EmployeeRecSet.MoveFirst
    End If
    
Exit Sub
        
SetToBookMark_ERROR:

    

End Sub


Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to employees?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub

Public Sub FillComboBoxes()
Dim temp As String

On Error GoTo LocalErr:


    '
    ' Clear all combos
    '
    
    cbEmplyCodes.Clear
    cbDepartments.Clear
    cboCostCenter.Clear
    cbSchedule.Clear
    cbMoveSchedule.Clear
    
    '
    ' Fill employee class combo
    '
    
    cbEmplyCodes.AddItem "* Unassigned *"
    If Not (m_EmployeeClassRecSet.EOF And m_EmployeeClassRecSet.BOF) Then
    
        m_EmployeeClassRecSet.MoveFirst
        Do While Not m_EmployeeClassRecSet.EOF
            cbEmplyCodes.AddItem m_EmployeeClassRecSet!Description
            m_EmployeeClassRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill department combo
    '
    
    cbDepartments.AddItem "* Unassigned *"
    
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then

        m_DeptRecSet.MoveFirst
        Do While Not m_DeptRecSet.EOF
            cbDepartments.AddItem Trim(m_DeptRecSet!Description)
            m_DeptRecSet.MoveNext
        Loop
        
    End If
    
    '
    ' Fill Cost Center combo
    '
    
    cboCostCenter.AddItem "* Unassigned *"
    
    If Not (m_CostCenterRecSet.EOF And m_CostCenterRecSet.BOF) Then

        m_CostCenterRecSet.MoveFirst
        Do While Not m_CostCenterRecSet.EOF
            cboCostCenter.AddItem Trim(m_CostCenterRecSet!Description)
            m_CostCenterRecSet.MoveNext
        Loop
        
    End If
    
    cbSchedule.AddItem "* Unassigned *"
    
    If Not (m_ScheduleRecSet.EOF And m_ScheduleRecSet.BOF) Then

        m_ScheduleRecSet.MoveFirst
        Do While Not m_ScheduleRecSet.EOF
            cbSchedule.AddItem Trim(m_ScheduleRecSet!Description)
            m_ScheduleRecSet.MoveNext
        Loop
        
    End If
    
    cbMoveSchedule.AddItem "* Unassigned *"
    
    If Not (m_ScheduleRecSet.EOF And m_ScheduleRecSet.BOF) Then

        m_ScheduleRecSet.MoveFirst
        Do While Not m_ScheduleRecSet.EOF
            cbMoveSchedule.AddItem Trim(m_ScheduleRecSet!Description)
            m_ScheduleRecSet.MoveNext
        Loop
        
    End If
    
   
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|FillComboBoxes"

End Sub

Public Sub SetComboBoxes()
Dim i As Integer

On Error GoTo LocalErr:

    '
    ' Set employee class/code combo
    '
    
    cbEmplyCodes.ListIndex = 0
    
    If Not (m_EmployeeClassRecSet.EOF And m_EmployeeClassRecSet.BOF) Then
    
        m_EmployeeClassRecSet.MoveFirst
        i = 1
        
        Do While Not m_EmployeeClassRecSet.EOF
    
            If Trim(m_EmployeeClassRecSet!EmployeeClass_ID) = Trim(m_EmployeeRecSet!Employee_Class) Then
                cbEmplyCodes.ListIndex = i
                Exit Do
            End If
        
            m_EmployeeClassRecSet.MoveNext
            i = i + 1
    
        Loop
        
    End If
        
    '
    ' Set department combo
    '
    cbDepartments.ListIndex = 0
    
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
    
        m_DeptRecSet.MoveFirst
        i = 1
        
        Do While Not m_DeptRecSet.EOF
    
            If Trim(m_DeptRecSet!Dept_ID) = Trim(m_EmployeeRecSet!Dept_ID) Then
                cbDepartments.ListIndex = i
                Exit Do
            End If
        
            m_DeptRecSet.MoveNext
            i = i + 1

        Loop
    
    End If
    
    '
    ' Set department combo
    '
    cboCostCenter.ListIndex = 0
    
    If Not (m_CostCenterRecSet.EOF And m_CostCenterRecSet.BOF) Then
    
        m_CostCenterRecSet.MoveFirst
        i = 1
        
        Do While Not m_CostCenterRecSet.EOF
    
            If Trim(m_CostCenterRecSet!ID) = Trim(m_EmployeeRecSet!CostCenter_ID) Then
                cboCostCenter.ListIndex = i
                Exit Do
            End If
        
            m_CostCenterRecSet.MoveNext
            i = i + 1

        Loop
    
    End If
  
    '
    ' Set Schedule combo
    '
    cbSchedule.ListIndex = 0
    
    If Not (m_ScheduleRecSet.EOF And m_ScheduleRecSet.BOF) Then
    
    
        m_ScheduleRecSet.MoveFirst
        i = 1
        
        Do While Not m_ScheduleRecSet.EOF
    
            If Trim(m_ScheduleRecSet!ID) = Trim(m_EmployeeRecSet!schedule_ID) Then
                cbSchedule.ListIndex = i
                Exit Do
            End If
        
            m_ScheduleRecSet.MoveNext
            i = i + 1

        Loop
    
    End If
    
     '
    ' Set Schedule combo
    '
    cbMoveSchedule.ListIndex = 0
    
    If Not (m_ScheduleRecSet.EOF And m_ScheduleRecSet.BOF) Then
    
    
        m_ScheduleRecSet.MoveFirst
        i = 1
        
        Do While Not m_ScheduleRecSet.EOF
    
            If Trim(m_ScheduleRecSet!ID) = Trim(m_EmployeeRecSet!Sch_Move_ID) Then
                cbMoveSchedule.ListIndex = i
                Exit Do
            End If
        
            m_ScheduleRecSet.MoveNext
            i = i + 1

        Loop
    
    End If
   
    

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|SetComboBoxes"

End Sub


Public Sub SaveComboBoxes()
On Error GoTo LocalErr:

    '
    ' Get employee class from employee class rec set
    '
    If cbEmplyCodes.ListIndex <> 0 Then
        m_EmployeeClassRecSet.MoveFirst
        m_EmployeeClassRecSet.Move cbEmplyCodes.ListIndex - 1
        m_EmployeeRecSet!Employee_Class = m_EmployeeClassRecSet!EmployeeClass_ID
    Else
        m_EmployeeRecSet!Employee_Class = Null
    End If
    
    '
    ' Get department from department rec set
    '
    If cbDepartments.ListIndex <> 0 Then
        m_DeptRecSet.MoveFirst
        m_DeptRecSet.Move cbDepartments.ListIndex - 1
        m_EmployeeRecSet!Dept_ID = m_DeptRecSet!Dept_ID
    Else
        m_EmployeeRecSet!Dept_ID = Null
    End If

    If cboCostCenter.ListIndex <> 0 Then
        m_CostCenterRecSet.MoveFirst
        m_CostCenterRecSet.Move cboCostCenter.ListIndex - 1
        m_EmployeeRecSet!CostCenter_ID = m_CostCenterRecSet!ID
    Else
        m_EmployeeRecSet!CostCenter_ID = Null
    End If

    '
    ' Get Schedule from Schedule rec set
    '
    If cbSchedule.ListIndex <> 0 Then
        m_ScheduleRecSet.MoveFirst
        m_ScheduleRecSet.Move cbSchedule.ListIndex - 1
        m_EmployeeRecSet!schedule_ID = m_ScheduleRecSet!ID
    Else
        m_EmployeeRecSet!schedule_ID = Null
    End If
    
    '
    ' Get Schedule from Schedule rec set
    '
    If cbMoveSchedule.ListIndex <> 0 Then
        m_ScheduleRecSet.MoveFirst
        m_ScheduleRecSet.Move cbMoveSchedule.ListIndex - 1
        m_EmployeeRecSet!Sch_Move_ID = m_ScheduleRecSet!ID
    Else
        m_EmployeeRecSet!Sch_Move_ID = Null
    End If

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|SaveComboBoxes"

End Sub

Public Sub FindRecord()
Dim headersColl As Collection
Dim positionsColl As Collection

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "First Name"
    headersColl.Add "Last Name"
    headersColl.Add "Employee ID"
    headersColl.Add "Badge Number"
    
    positionsColl.Add 0
    positionsColl.Add 1
    positionsColl.Add 2
    positionsColl.Add 3
    
    frmFind.SetValues headersColl, positionsColl, m_EmployeeRecSet
            
    frmFind.Show 1
    
    If frmFind.UserSet Then
        Me.FillScreenwithCurrentRecord
    End If
    
    Unload frmFind
    
End Sub


Private Sub cmdAddAlias_Click()
Dim seldate As String
Dim listitem As listitem
Dim rowcount As Long
Dim deptStr  As String
Dim strPayCode As String

On Error GoTo LocalErr:

    frmAlias.DeptRecSet = m_DeptRecSet
    frmAlias.PayCodeRecSet = m_PayCodeRecSet
    frmAlias.Show 1
    
    If frmAlias.UserSet Then
    
        m_Alias.AddNew
        m_Alias!tmpbadge = Trim(frmAlias.Badge)
        m_Alias!Badge = Trim(txtBadge.Text)
        m_Alias!State = Trim(frmAlias.State)
        m_Alias!Dept_ID = Trim(frmAlias.Department)
        m_Alias!PayCode = Trim(frmAlias.PayCode)
        m_Alias.Update
        m_Alias.MoveFirst
        
        Set listitem = lvAlias.listItems.Add(, , frmAlias.Badge)
        listitem.SubItems(3) = frmAlias.State
        
        '
        ' Set department column
        '
        
        If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
            deptStr = Trim(frmAlias.Department)
        
            m_DeptRecSet.MoveFirst
            
            Do While Not m_DeptRecSet.EOF
        
                If Trim(m_DeptRecSet!Dept_ID) = deptStr Then
                    listitem.SubItems(2) = Trim(m_DeptRecSet!Description)
                    Exit Do
                End If
            
                m_DeptRecSet.MoveNext
                
            Loop

        End If
        
        Do While Not m_Alias.EOF
            rowcount = rowcount + 1
            m_Alias.MoveNext
        Loop
        
        listitem.Tag = rowcount
        
        '
        ' Set Paycode column
        '
        
        If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
            strPayCode = Trim(frmAlias.PayCode)
        
            m_PayCodeRecSet.MoveFirst
            
            Do While Not m_PayCodeRecSet.EOF
        
                If Trim(m_PayCodeRecSet!PayCode) = strPayCode Then
                    listitem.SubItems(1) = Trim(m_PayCodeRecSet!Description)
                    Exit Do
                End If
            
                m_PayCodeRecSet.MoveNext
                
            Loop

        End If
        
        Do While Not m_Alias.EOF
            rowcount = rowcount + 1
            m_Alias.MoveNext
        Loop
        
        listitem.Tag = rowcount
        
    End If
    Unload frmAlias
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|cmdAddAlias|Click"

End Sub


'-------------------------------------------------------------------------------------
'
' The purpose of this sub is to fill the Alias List box for this employee.
'
'--------------------------------------------------------------------------------------

Public Sub FillAliasList()
Dim i As Integer
Dim listitem As listitem

On Error GoTo LocalErr:

    lvAlias.listItems.Clear
    
    If m_Alias.EOF And m_Alias.BOF Then
        Exit Sub
    End If
    
    m_Alias.MoveFirst
    i = 1

    Do While Not m_Alias.EOF
    
        If Trim(m_Alias!Badge) = Trim(m_EmployeeRecSet!Badge) Then
            Set listitem = lvAlias.listItems.Add(, , Trim(m_Alias!tmpbadge))
            listitem.Tag = i
            listitem.SubItems(3) = Trim(m_Alias!State)
            
            
                '
                ' Set department column
                '
                
                If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then
                    
                    m_DeptRecSet.MoveFirst
                    
                    Do While Not m_DeptRecSet.EOF
                
                        If Trim(m_DeptRecSet!Dept_ID) = Trim(m_Alias!Dept_ID) Then
                            listitem.SubItems(1) = Trim(m_DeptRecSet!Description)
                            Exit Do
                        End If
                    
                        m_DeptRecSet.MoveNext
                        
                    Loop
    
                End If
                
                '
                ' Set PayCode column
                '
                
                If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
                    
                    m_PayCodeRecSet.MoveFirst
                    
                    Do While Not m_PayCodeRecSet.EOF
                
                        If Trim(m_PayCodeRecSet!PayCode) = Trim(m_Alias!PayCode) Then
                            listitem.SubItems(2) = Trim(m_PayCodeRecSet!Description)
                            Exit Do
                        End If
                    
                        m_PayCodeRecSet.MoveNext
                        
                    Loop
    
                End If
       
        End If
    
        i = i + 1
        m_Alias.MoveNext
        
    Loop
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|FillAliasList"

End Sub

Private Sub cmdDeleteAlias_Click()

    m_Alias.MoveFirst
    m_Alias.Move CInt(lvAlias.SelectedItem.Tag) - 1
    m_Alias.Delete
    Me.FillAliasList

End Sub


Private Sub txtAccPTO_Change()
Dim st As String
Static appchanged As Boolean


    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    

End Sub

Private Sub txtAccPTOBal_Change()
Dim st As String
Static appchanged As Boolean


    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
End Sub

Private Sub txtPTO_Change()
Dim st As String
Static appchanged As Boolean


    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    st = txtPTO.Text
    If Mid(txtPTO.Text, 5, 1) >= 6 And Mid(txtPTO.Text, 5, 1) <= 9 Then
        Mid$(st, 5, 1) = "0"
        appchanged = True
        txtPTO.Text = st
        Beep
    End If
    
End Sub

Private Sub txtUPTO_Change()
Dim st As String
Static appchanged As Boolean


    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    st = txtUPTO.Text
    If Mid(txtUPTO.Text, 5, 1) >= 6 And Mid(txtUPTO.Text, 5, 1) <= 9 Then
        Mid$(st, 5, 1) = "0"
        appchanged = True
        txtUPTO.Text = st
        Beep
    End If

End Sub

Private Sub UserControl_Initialize()

    Set m_Utility = New cUtility
    
End Sub
Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue

End Property
Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property

Public Property Let HolidaysRecSet(ByVal vNewValue As Variant)

    Set m_HolidaysRecSet = vNewValue

End Property

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue

End Property

Public Property Let AliasRecSet(ByVal vNewValue As Variant)

    Set m_Alias = vNewValue

End Property

Public Sub FillShiftDiffSPR()

Dim ShiftDiff_Emp_MapRecSet As ADODB.Recordset
Dim sSql As String
Dim Badge As String

On Error GoTo FillShiftDiffSPR_ERROR:

        sprShiftDiff.MaxRows = 0
        
        '
        ' Run query to get all employees assigned to the shift diff .
        '
        
        If m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF Then Exit Sub
        
        If IsNull(m_EmployeeRecSet!Badge) Then
            Badge = "-1"
        Else
            Badge = m_EmployeeRecSet!Badge
        End If
        
        Set ShiftDiff_Emp_MapRecSet = Nothing
        Set ShiftDiff_Emp_MapRecSet = New ADODB.Recordset
        
        ShiftDiff_Emp_MapRecSet.CursorLocation = adUseClient
        ShiftDiff_Emp_MapRecSet.CursorType = adOpenKeyset
        ShiftDiff_Emp_MapRecSet.LockType = adLockOptimistic
        
        sSql = "Select * from " & gApp.Database.Identifier & "SHIFTDIFF_EMPLOYEE_MAP where "
        sSql = sSql & "Employee_ID='" + Badge + "'"
        
        ShiftDiff_Emp_MapRecSet.Open sSql, gApp.Database.ADOConnection

        If Not (m_SDGroupRecSet.BOF And m_SDGroupRecSet.EOF) Then
        
             m_SDGroupRecSet.MoveFirst
        
            Do While Not m_SDGroupRecSet.EOF
            
                sprShiftDiff.MaxRows = sprShiftDiff.MaxRows + 1
                sprShiftDiff.Row = sprShiftDiff.MaxRows
                
                '
                ' Add Description to shift diff spread
                '
                
                sprShiftDiff.Col = 2
                sprShiftDiff.Text = Trim(m_SDGroupRecSet!Description)
                
                '
                ' Add SDGroup id to shift diff spread
                '
                
                sprShiftDiff.Col = 3
                sprShiftDiff.Text = Trim(m_SDGroupRecSet!ID)
                
                '
                ' Set check box if shift diff is assigned to employee
                '
                
                If Not (ShiftDiff_Emp_MapRecSet.EOF And ShiftDiff_Emp_MapRecSet.BOF) Then
                
                    ShiftDiff_Emp_MapRecSet.MoveFirst
                    Do While Not ShiftDiff_Emp_MapRecSet.EOF
                    
                        If Trim(m_SDGroupRecSet!ID) = Trim(ShiftDiff_Emp_MapRecSet!group_ID) Then
                            sprShiftDiff.Col = 1
                            sprShiftDiff.Text = 1
                            Exit Do
                        End If
                        
                        ShiftDiff_Emp_MapRecSet.MoveNext
                        
                    Loop
                    
                End If
                
                 m_SDGroupRecSet.MoveNext
    
            Loop
        
        End If

Exit Sub
        
FillShiftDiffSPR_ERROR:

    sprShiftDiff.MaxRows = 0
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucEmployeeMain|FillShiftDiffSPR"

End Sub
Private Sub chkShiftDiffSelOnly_Click()

If chkShiftDiffSelOnly = 1 Then

    FillShiftDiffSPRSelectedOnly
    
Else

    FillShiftDiffSPR

End If
        
End Sub

Public Sub FillShiftDiffSPRSelectedOnly()

Dim ShiftDiff_Emp_MapRecSet As ADODB.Recordset
Dim sSql As String

On Error GoTo FillShiftDiffSPRSelectedOnly_ERROR:

        sprShiftDiff.MaxRows = 0
                
        If m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF Then Exit Sub
        
        Set ShiftDiff_Emp_MapRecSet = Nothing
        Set ShiftDiff_Emp_MapRecSet = New ADODB.Recordset
        
        ShiftDiff_Emp_MapRecSet.CursorLocation = adUseClient
        ShiftDiff_Emp_MapRecSet.CursorType = adOpenKeyset
        ShiftDiff_Emp_MapRecSet.LockType = adLockOptimistic
        
        sSql = "Select * from " & gApp.Database.Identifier & "SHIFTDIFF_EMPLOYEE_MAP where "
        sSql = sSql & "Employee_ID='" + m_EmployeeRecSet!Badge + "'"
        
        ShiftDiff_Emp_MapRecSet.Open sSql, gApp.Database.ADOConnection

        If Not (m_SDGroupRecSet.BOF And m_SDGroupRecSet.EOF) Then
        
            m_SDGroupRecSet.MoveFirst
        
            Do While Not m_SDGroupRecSet.EOF
            
                '
                ' Set check box if shift diff  is assigned to employee
                '
                
                If Not (ShiftDiff_Emp_MapRecSet.EOF And ShiftDiff_Emp_MapRecSet.BOF) Then
                
                    ShiftDiff_Emp_MapRecSet.MoveFirst
                    Do While Not ShiftDiff_Emp_MapRecSet.EOF
                    
                        If Trim(m_SDGroupRecSet!ID) = Trim(ShiftDiff_Emp_MapRecSet!group_ID) Then

                            sprShiftDiff.MaxRows = sprShiftDiff.MaxRows + 1
                            sprShiftDiff.Row = sprShiftDiff.MaxRows

                            sprShiftDiff.Col = 1 'check box
                            sprShiftDiff.Text = 1
                            
                            sprShiftDiff.Col = 2 'name
                            sprShiftDiff.Text = Trim(m_SDGroupRecSet!Description)
                            
                            sprShiftDiff.Col = 3 'group Id
                            sprShiftDiff.Text = Trim(m_SDGroupRecSet!ID)
                            
                            Exit Do
                        End If
                        
                        ShiftDiff_Emp_MapRecSet.MoveNext
                        
                    Loop
                    
                End If
                
                m_SDGroupRecSet.MoveNext
    
            Loop
        
        End If

Exit Sub
        
FillShiftDiffSPRSelectedOnly_ERROR:

    sprShiftDiff.MaxRows = 0
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucEmployeeMain|FillShiftDiffSPRSelectedOnly"

End Sub
Public Sub SaveShiftDiffSpr()

Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim SelectedRow As Boolean

    '
    ' Delete current entries from the database
    '

    gApp.Database.ADOConnection.Execute "delete from " & gApp.Database.Identifier & "SHIFTDIFF_EMPLOYEE_MAP where Employee_ID='" + Trim(m_EmployeeRecSet!Badge) + "'"
    
    '
    ' Sent inserts to the database
    '
    For i = 1 To sprShiftDiff.MaxRows
        sprShiftDiff.Row = i
        sprShiftDiff.Col = 1
        SelectedRow = CBool(sprShiftDiff.Value)
        
        If SelectedRow Then
            sprShiftDiff.Col = 3
            gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "SHIFTDIFF_EMPLOYEE_MAP Values('" + Trim(sprShiftDiff.Text) + "','" + Trim(m_EmployeeRecSet!Badge) + "')"
        End If
            
    Next i

End Sub


Public Sub FillUserSPR()

Dim User_Emp_MapRecSet As ADODB.Recordset
Dim sSql As String
Dim Badge As String

On Error GoTo LocalErr:

        SprOfficers.MaxRows = 0
        
        '
        ' Run query to get all employees assigned to the user. tkr
        '
        
        If m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF Then Exit Sub
        
        If IsNull(m_EmployeeRecSet!Badge) Then
            Badge = "-1"
        Else
            Badge = m_EmployeeRecSet!Badge
        End If
        
        Set User_Emp_MapRecSet = Nothing
        Set User_Emp_MapRecSet = New ADODB.Recordset
        User_Emp_MapRecSet.CursorLocation = adUseClient
        User_Emp_MapRecSet.CursorType = adOpenKeyset
        User_Emp_MapRecSet.LockType = adLockOptimistic
        
        sSql = "Select * from " & gApp.Database.Identifier & "User_Employee_Map where "
        sSql = sSql & "employee_id ='" + Badge + "'"
        
        User_Emp_MapRecSet.Open sSql, gApp.Database.ADOConnection
        m_UserRecSet.MoveFirst
        '
        ' Get att. officer id from user rec set
        '
        If Not (m_UserRecSet.BOF And m_UserRecSet.EOF) Then
        
            m_UserRecSet.MoveFirst
        
            Do While Not m_UserRecSet.EOF
            
                SprOfficers.MaxRows = SprOfficers.MaxRows + 1
                SprOfficers.Row = SprOfficers.MaxRows
                
                '
                ' Add name to user spread
                '
                
                SprOfficers.Col = 2
                SprOfficers.Text = Trim(m_UserRecSet!Lastname) + ", " + Trim(m_UserRecSet!FirstName)
                
                '
                ' Add user id to user spread
                '
                                                
                SprOfficers.Col = 4
                SprOfficers.Text = Trim(m_UserRecSet!ID)
                
                '
                ' Add type to Spread
                '
                SprOfficers.Col = 3

 
                '
                ' Set check box if user is assigned to employee
                '
                
                If Not (User_Emp_MapRecSet.EOF And User_Emp_MapRecSet.BOF) Then
                
                    User_Emp_MapRecSet.MoveFirst
                    Do While Not User_Emp_MapRecSet.EOF
                    
                        If Trim(m_UserRecSet!ID) = Trim(User_Emp_MapRecSet!Users_ID) Then
                            SprOfficers.Col = 1
                            SprOfficers.Text = 1
                            Exit Do
                        End If
                        
                        User_Emp_MapRecSet.MoveNext
                        
                    Loop
                    
                End If
                
                m_UserRecSet.MoveNext
    
            Loop
        
        End If

Exit Sub
        
LocalErr:

    SprOfficers.MaxRows = 0
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|FillUserSPR"

End Sub

Private Sub chkSelectedOnly_Click()

If chkSelectedOnly = 1 Then

    FillUserSPRSelectedOnly
    
Else

    FillUserSPR

End If
        
End Sub

Public Sub FillUserSPRSelectedOnly()

Dim User_Emp_MapRecSet As ADODB.Recordset
Dim sSql As String

On Error GoTo LocalErr:

        SprOfficers.MaxRows = 0
                
        If m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF Then Exit Sub
        
        Set User_Emp_MapRecSet = Nothing
        Set User_Emp_MapRecSet = New ADODB.Recordset
        
        User_Emp_MapRecSet.CursorLocation = adUseClient
        User_Emp_MapRecSet.CursorType = adOpenKeyset
        User_Emp_MapRecSet.LockType = adLockOptimistic
        
        sSql = "Select * from " & gApp.Database.Identifier & "User_Employee_Map where "
        sSql = sSql & "USER_ID='" + gApp.UserID + "'"
        
        User_Emp_MapRecSet.Open sSql, gApp.Database.ADOConnection

        If Not (m_UserRecSet.BOF And m_UserRecSet.EOF) Then
        
            m_UserRecSet.MoveFirst
        
            Do While Not m_UserRecSet.EOF
            
                '
                ' Set check box if user is assigned to employee
                '
                
                If Not (User_Emp_MapRecSet.EOF And User_Emp_MapRecSet.BOF) Then
                
                    User_Emp_MapRecSet.MoveFirst
                    Do While Not User_Emp_MapRecSet.EOF
                    
                        If Trim(m_UserRecSet!ID) = Trim(User_Emp_MapRecSet!Users_ID) Then

                            SprOfficers.MaxRows = SprOfficers.MaxRows + 1
                            SprOfficers.Row = SprOfficers.MaxRows

                            SprOfficers.Col = 1 'check box
                            SprOfficers.Text = 1
                            
                            SprOfficers.Col = 2 'name
                            SprOfficers.Text = Trim(m_UserRecSet!Lastname) + ", " + Trim(m_UserRecSet!FirstName)
                            
                            SprOfficers.Col = 4 'user Id
                            SprOfficers.Text = Trim(m_UserRecSet!ID)
                            
                            SprOfficers.Col = 3 'type
                            

                            Exit Do
                        End If
                        
                        User_Emp_MapRecSet.MoveNext
                        
                    Loop
                    
                End If
                
                m_UserRecSet.MoveNext
    
            Loop
        
        End If

Exit Sub
        
LocalErr:

    SprOfficers.MaxRows = 0
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucEmployeeMain|FillUserSPR"

End Sub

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

    '
    ' Delete current entries from the database
    '

    'gApp.Database.ADOConnection.Execute "delete from " & gApp.Database.Identifier & "User_Employee_Map where Users_ID='" + gApp.UserID + "' and Employoee_ID='" & m_EmployeeRecSet!Badge & "'"
    
    gApp.Database.ADOConnection.Execute "delete from " & gApp.Database.Identifier & "User_Employee_Map where Employee_ID='" & m_EmployeeRecSet!Badge & "'"
    
    '
    ' Sent inserts to the database
    '
    For i = 1 To SprOfficers.MaxRows
        SprOfficers.Row = i
        SprOfficers.Col = 1
        SelectedRow = CBool(SprOfficers.Value)
        
        
        
        If SelectedRow Then
            SprOfficers.Col = 4
            Debug.Print SprOfficers.Text
            gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Employee_Map Values('" + Trim(SprOfficers.Text) + "','" + Trim(m_EmployeeRecSet!Badge) + "')"
        End If
        
            
    Next i

End Sub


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
Public Function ValidateData() As Boolean

On Error GoTo LocalErr:

    ValidateData = True
    
    If txtFirstName = "" Then
        MsgBox ("A First Name is required before saving.")
        txtFirstName.SetFocus
        txtFirstName.SelStart = 0
        txtFirstName.SelLength = Len(Trim(txtFirstName.Text))
        ValidateData = False
        Exit Function
    End If
  
    If txtLastName = "" Then
        MsgBox ("A Last Name is required before saving.")
        txtLastName.SetFocus
        txtLastName.SelStart = 0
        txtLastName.SelLength = Len(Trim(txtLastName.Text))
        ValidateData = False
        Exit Function
    End If
  
    If txtIDNumber = "" Then
        MsgBox ("A Payroll ID is required before saving.")
        txtIDNumber.SetFocus
        txtIDNumber.SelStart = 0
        txtIDNumber.SelLength = Len(Trim(txtIDNumber.Text))
        ValidateData = False
        Exit Function
    End If

    If txtBadge = "" Then
        MsgBox ("A Badge Number is required before saving.")
        txtBadge.SetFocus
        txtBadge.SelStart = 0
        txtBadge.SelLength = Len(Trim(txtBadge.Text))
        ValidateData = False
        Exit Function
    End If
    
    If txtState = "" Then
        MsgBox ("A State is required before saving.")
        txtState.SetFocus
        txtState.SelStart = 0
        txtState.SelLength = Len(Trim(txtState.Text))
        ValidateData = False
        Exit Function
    End If
    
    If txtAccessId = "" Then
        MsgBox ("An Access ID is required before saving.")
        txtAccessId.SetFocus
        txtAccessId.SelStart = 0
        txtAccessId.SelLength = Len(Trim(txtAccessId.Text))
        ValidateData = False
        Exit Function
    End If

    If mskActiveDate.Text = "##/##/####" Then
        MsgBox ("An active date is required before saving.")
        mskActiveDate.SetFocus
        mskActiveDate.SelStart = 0
        mskActiveDate.SelLength = Len(Trim(mskActiveDate.Text))
        ValidateData = False
        Exit Function
    End If

    If cbEmplyCodes.ListIndex = 0 Then
        MsgBox ("An Employee Code is required before saving.")
        ValidateData = False
        Exit Function
    End If
    
    If cbDepartments.ListIndex = 0 Then
        MsgBox ("A Department is required before saving.")
        ValidateData = False
        Exit Function
    End If

    If cboCostCenter.ListIndex = 0 Then
        MsgBox ("A Cost Center is required before saving.")
        ValidateData = False
        Exit Function
    End If

Exit Function

LocalErr:
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmEmployeeMain|ValidateData"
    ValidateData = False

End Function

Public Function ValidateMaskEditData(Optional ctlObject As MaskEdBox) As Boolean
    
            
    ValidateMaskEditData = True
    
    With ctlObject
    
        If InStr(.Text, "'") Then
            ValidateMaskEditData = False
        End If
        
        If InStr(.Text, "-") Then
            ValidateMaskEditData = False
        End If
        
        If InStr(.Text, "*") Then
            ValidateMaskEditData = False
        End If

        If InStr(.Text, "+") Then
            ValidateMaskEditData = False
        End If
    
        If InStr(.Text, "/") Then
            ValidateMaskEditData = False
        End If
    
        If InStr(.Text, "?") Then
            ValidateMaskEditData = False
        End If
    
        If InStr(.Text, "!") Then
            ValidateMaskEditData = False
        End If

        If InStr(.Text, "#") Then
            ValidateMaskEditData = False
        End If
    
        If Not ValidateMaskEditData Then
        
            MsgBox "Invalid characters in the field: " & Trim(.Text) & Chr(13) & Chr(10) & _
                "Field is not saved. Please re-enter this field before you save."
            
        End If
    
     End With
    
    
Exit Function

LocalErr:
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmEmployeeMain|ValidateMaskEditData"
    ValidateMaskEditData = False

End Function

Public Sub TimeEditPermissions()
'''
' check if m_recSet is the correct recordset
'''

    frmColSettings.FillScreenwithCurrentRecord
    frmColSettings.Show 1
    
End Sub

Public Function RunIntelliSync()
Dim IntelliSync As Object
Dim frmSyncEmployee As Form

On Error GoTo RunIntelliSync_ERROR

    Set IntelliSync = gApp.IntelliSync
    
    IntelliSync.ADOConnection = gApp.Database.ADOConnection
    IntelliSync.pbStatus = m_pbStatus
    IntelliSync.lbStatus = m_lbStatus
    IntelliSync.DBName = gApp.Database.DBName

    IntelliSync.DeptRecSet = m_DeptRecSet
    IntelliSync.EmplCodeRecSet = m_EmployeeClassRecSet
    IntelliSync.UserRecSet = m_UserRecSet
    IntelliSync.MainEplyRecSet = m_EmployeeRecSet
    IntelliSync.SystemRecSet = m_ConfigRecSet
    IntelliSync.ScheduleRecSet = m_ScheduleRecSet

    IntelliSync.Sync_Employee_Data
    
    FillScreenwithCurrentRecord
    EnableDisableButtons
    
    Exit Function

RunIntelliSync_ERROR:

    gApp.ErrorHandler.HandleError err, Error, "RunIntelliSync|DeptMain"

End Function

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


