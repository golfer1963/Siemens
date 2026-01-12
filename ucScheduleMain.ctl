VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{E8671A8B-E5DD-11CD-836C-0000C0C14E92}#1.0#0"; "SSCALA32.OCX"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.UserControl ucScheduleMain 
   ClientHeight    =   7755
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11010
   ScaleHeight     =   7755
   ScaleWidth      =   11010
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   49
      Top             =   0
      Width           =   8055
      _LayoutVersion  =   1
      _ExtentX        =   14208
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucScheduleMain.ctx":0000
   End
   Begin TabDlg.SSTab tabSchedule 
      Height          =   6735
      Left            =   0
      TabIndex        =   1
      Top             =   720
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   11880
      _Version        =   393216
      Style           =   1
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
      TabPicture(0)   =   "ucScheduleMain.ctx":B3D4
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FraEnable"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Employee Mapping"
      TabPicture(1)   =   "ucScheduleMain.ctx":B3F0
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblDeptDesc(1)"
      Tab(1).Control(1)=   "frmAssocMap"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Schedule Security"
      TabPicture(2)   =   "ucScheduleMain.ctx":B40C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lblDeptDesc(0)"
      Tab(2).Control(1)=   "frmPermissions"
      Tab(2).ControlCount=   2
      Begin VB.Frame frmPermissions 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5895
         Left            =   -74760
         TabIndex        =   47
         Top             =   720
         Width           =   8775
         Begin FPSpread.vaSpread SprOfficers 
            Height          =   5415
            Left            =   600
            TabIndex        =   48
            Top             =   240
            Width           =   5415
            _Version        =   196608
            _ExtentX        =   9551
            _ExtentY        =   9551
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
            SpreadDesigner  =   "ucScheduleMain.ctx":B428
            VisibleCols     =   3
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
         Left            =   -74760
         TabIndex        =   31
         Top             =   720
         Width           =   9375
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
            TabIndex        =   36
            Top             =   240
            Width           =   6735
            Begin VB.Frame Frame3 
               Caption         =   "Active Filter"
               Height          =   1095
               Left            =   2640
               TabIndex        =   42
               Top             =   240
               Width           =   1815
               Begin VB.OptionButton opActiveOnly 
                  Caption         =   "Active Only"
                  Height          =   255
                  Left            =   360
                  TabIndex        =   44
                  Top             =   720
                  Value           =   -1  'True
                  Width           =   1215
               End
               Begin VB.OptionButton opActiveAll 
                  Caption         =   "All"
                  Height          =   255
                  Left            =   360
                  TabIndex        =   43
                  Top             =   360
                  Width           =   975
               End
            End
            Begin VB.ComboBox cboValue 
               Height          =   315
               Left            =   360
               Style           =   2  'Dropdown List
               TabIndex        =   41
               Top             =   840
               Width           =   2055
            End
            Begin VB.ComboBox cboAttribute 
               Height          =   315
               ItemData        =   "ucScheduleMain.ctx":B79F
               Left            =   360
               List            =   "ucScheduleMain.ctx":B7AF
               Style           =   2  'Dropdown List
               TabIndex        =   40
               Top             =   360
               Width           =   2055
            End
            Begin VB.Frame frmFilter 
               Caption         =   "Assigned Filter"
               Height          =   1095
               Left            =   4680
               TabIndex        =   37
               Top             =   240
               Width           =   1935
               Begin VB.OptionButton opAssignedAll 
                  Caption         =   "All"
                  Height          =   255
                  Left            =   480
                  TabIndex        =   39
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   495
               End
               Begin VB.OptionButton opUnassigned 
                  Caption         =   "Unassigned"
                  Height          =   255
                  Left            =   480
                  TabIndex        =   38
                  Top             =   720
                  Width           =   1215
               End
            End
         End
         Begin VB.CommandButton cmdRemoveEmp 
            Caption         =   "<< Remove"
            Height          =   375
            Left            =   3360
            TabIndex        =   35
            Top             =   3480
            Width           =   975
         End
         Begin VB.CommandButton cmdAddEmp 
            Caption         =   "Add >>"
            Height          =   375
            Left            =   3360
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   2160
            Width           =   975
         End
         Begin VB.CommandButton cmdAddAllEmp 
            Caption         =   "All >>"
            Height          =   375
            Left            =   3360
            TabIndex        =   33
            Top             =   2640
            Width           =   975
         End
         Begin VB.CommandButton cmdRemoveAllEmp 
            Caption         =   "<< All"
            Height          =   375
            Left            =   3360
            TabIndex        =   32
            Top             =   3960
            Width           =   975
         End
         Begin ComctlLib.ListView LVEmpSource 
            Height          =   2895
            Left            =   600
            TabIndex        =   45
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
            Left            =   4800
            TabIndex        =   46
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
      Begin VB.Frame FraEnable 
         Height          =   6135
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   10455
         Begin VB.ComboBox cbHoliday 
            Height          =   315
            ItemData        =   "ucScheduleMain.ctx":B7E8
            Left            =   5520
            List            =   "ucScheduleMain.ctx":B7F5
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   240
            Width           =   2895
         End
         Begin VB.Frame FraSSMonth 
            Height          =   3855
            Left            =   0
            TabIndex        =   3
            Top             =   2280
            Width           =   10455
            Begin SSCalendarWidgets_A.SSMonth SSMonth1 
               Height          =   3855
               Left            =   0
               TabIndex        =   4
               Top             =   0
               Width           =   10455
               _Version        =   65543
               _ExtentX        =   18441
               _ExtentY        =   6800
               _StockProps     =   76
               stylesets.count =   5
               stylesets(0).Name=   "exception"
               stylesets(0).BackColor=   261365
               stylesets(0).HasFont=   -1  'True
               BeginProperty stylesets(0).Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               stylesets(0).Picture=   "ucScheduleMain.ctx":B84A
               stylesets(1).Name=   "exceptionNotWorking"
               stylesets(1).ForeColor=   65535
               stylesets(1).BackColor=   3211511
               stylesets(1).HasFont=   -1  'True
               BeginProperty stylesets(1).Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               stylesets(1).Picture=   "ucScheduleMain.ctx":B866
               stylesets(2).Name=   "working"
               stylesets(2).ForeColor=   0
               stylesets(2).BackColor=   4899121
               stylesets(2).HasFont=   -1  'True
               BeginProperty stylesets(2).Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               stylesets(2).Picture=   "ucScheduleMain.ctx":B882
               stylesets(3).Name=   "notworking"
               stylesets(3).ForeColor=   0
               stylesets(3).BackColor=   3211511
               stylesets(3).HasFont=   -1  'True
               BeginProperty stylesets(3).Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               stylesets(3).Picture=   "ucScheduleMain.ctx":B89E
               stylesets(4).Name=   "ExceptionWorking"
               stylesets(4).ForeColor=   65535
               stylesets(4).BackColor=   4899121
               stylesets(4).HasFont=   -1  'True
               BeginProperty stylesets(4).Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               stylesets(4).Picture=   "ucScheduleMain.ctx":B8BA
               DayCaptionAlignment=   6
               DayNumberAlignment=   8
               ShowSelectedDate=   0   'False
               ShowTodaysDate  =   0   'False
               SelectionType   =   1
               ShowCentury     =   -1  'True
            End
         End
         Begin VB.TextBox txtCreator 
            Height          =   285
            Left            =   7440
            TabIndex        =   26
            Top             =   1680
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.OptionButton opFullView 
            Caption         =   "Full View"
            Height          =   375
            Left            =   120
            TabIndex        =   24
            Top             =   720
            Width           =   975
         End
         Begin VB.OptionButton opPatternView 
            Caption         =   "Pattern View"
            Height          =   375
            Left            =   1200
            TabIndex        =   23
            Top             =   720
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.TextBox txCalView 
            ForeColor       =   &H80000012&
            Height          =   285
            Left            =   4440
            TabIndex        =   22
            Text            =   "1"
            Top             =   840
            Width           =   255
         End
         Begin VB.TextBox txtScheduleId 
            Height          =   285
            Left            =   6840
            TabIndex        =   14
            Top             =   720
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.CommandButton Command1 
            Caption         =   "Mark as Working"
            Height          =   255
            Index           =   0
            Left            =   8520
            TabIndex        =   13
            Top             =   480
            Width           =   1815
         End
         Begin VB.CommandButton Command1 
            Caption         =   "Mark as not working"
            Height          =   255
            Index           =   1
            Left            =   8520
            TabIndex        =   12
            Top             =   120
            Width           =   1815
         End
         Begin VB.CommandButton Command1 
            Caption         =   "Clear"
            Height          =   255
            Index           =   2
            Left            =   8520
            TabIndex        =   11
            Top             =   840
            Width           =   1815
         End
         Begin VB.Frame Frame2 
            Height          =   800
            Left            =   7440
            TabIndex        =   6
            Top             =   1080
            Visible         =   0   'False
            Width           =   2775
            Begin VB.CheckBox ckFixedCycles 
               Caption         =   "Fixed Cycles"
               Height          =   255
               Left            =   120
               TabIndex        =   25
               Top             =   480
               Width           =   1215
            End
            Begin VB.TextBox txCycles 
               Enabled         =   0   'False
               ForeColor       =   &H80000012&
               Height          =   285
               Left            =   1440
               Locked          =   -1  'True
               TabIndex        =   8
               Text            =   "1"
               Top             =   480
               Width           =   375
            End
            Begin VB.CheckBox ckPerpetual 
               Caption         =   "Perpetual Cycles"
               Enabled         =   0   'False
               Height          =   255
               Left            =   120
               TabIndex        =   7
               Top             =   120
               Width           =   1815
            End
            Begin ComCtl2.UpDown udCycles 
               Height          =   270
               Left            =   1800
               TabIndex        =   9
               Top             =   480
               Width           =   240
               _ExtentX        =   450
               _ExtentY        =   476
               _Version        =   327681
               Value           =   1
               OrigLeft        =   2280
               OrigTop         =   600
               OrigRight       =   2520
               OrigBottom      =   975
               Max             =   100
               Min             =   1
               Enabled         =   0   'False
            End
            Begin VB.Label lbCycles 
               Caption         =   "Cycles"
               Enabled         =   0   'False
               Height          =   255
               Left            =   2160
               TabIndex        =   10
               Top             =   480
               Width           =   495
            End
         End
         Begin VB.TextBox txDescription 
            Height          =   285
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   5
            Top             =   240
            Width           =   1695
         End
         Begin FPSpread.vaSpread vaSpread1 
            DragIcon        =   "ucScheduleMain.ctx":B8D6
            Height          =   1095
            Left            =   0
            TabIndex        =   15
            Top             =   1200
            Width           =   10455
            _Version        =   196608
            _ExtentX        =   18441
            _ExtentY        =   1931
            _StockProps     =   64
            DisplayColHeaders=   0   'False
            DisplayRowHeaders=   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   7
            MaxRows         =   1
            ScrollBars      =   1
            SpreadDesigner  =   "ucScheduleMain.ctx":BBE0
            UnitType        =   2
            UserResize      =   2
            Appearance      =   2
         End
         Begin ComCtl2.UpDown CalView 
            Height          =   270
            Left            =   4680
            TabIndex        =   27
            Top             =   840
            Width           =   240
            _ExtentX        =   450
            _ExtentY        =   476
            _Version        =   327681
            Value           =   1
            OrigLeft        =   2280
            OrigTop         =   600
            OrigRight       =   2520
            OrigBottom      =   975
            Max             =   2
            Min             =   1
            Enabled         =   -1  'True
         End
         Begin VB.Label Label2 
            Caption         =   "Calendar View:"
            Height          =   255
            Left            =   3240
            TabIndex        =   21
            Top             =   840
            Width           =   1095
         End
         Begin VB.Label lbDuration 
            AutoSize        =   -1  'True
            Caption         =   "lbDuration"
            Height          =   195
            Left            =   4560
            TabIndex        =   20
            Top             =   480
            Width           =   720
         End
         Begin VB.Label lbStartDate 
            AutoSize        =   -1  'True
            Caption         =   "lbStartDate"
            Height          =   195
            Left            =   4200
            TabIndex        =   19
            Top             =   240
            Width           =   795
         End
         Begin VB.Label Label3 
            Caption         =   "Description:"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   18
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label3 
            Caption         =   "Duration (Days):"
            Height          =   255
            Index           =   1
            Left            =   3240
            TabIndex        =   17
            Top             =   480
            Width           =   1215
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Start date:"
            Height          =   195
            Index           =   2
            Left            =   3240
            TabIndex        =   16
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.Label lblDeptDesc 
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
         TabIndex        =   30
         Top             =   480
         Width           =   3615
      End
      Begin VB.Label lblDeptDesc 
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
         Left            =   -74160
         TabIndex        =   29
         Top             =   480
         Width           =   3615
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   495
      Left            =   10320
      Picture         =   "ucScheduleMain.ctx":147F8
      ScaleHeight     =   435
      ScaleWidth      =   435
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
End
Attribute VB_Name = "ucScheduleMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_StartDate As String
Private m_Duration As Integer
Private mbFirstTime As Boolean
Private mbButtonPress As Boolean
Private miShiftId As Integer
Private miSpreadCol As Integer
Private m_Schedule As cScheduleInterface

Private m_recSet As ADODB.Recordset
Private m_ShiftRecSet As ADODB.Recordset
Private m_PatternRecSet As ADODB.Recordset
Private m_EmployeeRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private m_ScreenUpdateInProcess As Boolean
Private m_DeptMapWhereStr As String

Private User_Shift_Map  As ADODB.Recordset
Private m_TempEmployeeRecSet  As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset
Private msValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private m_colValueId As Collection
Private m_colSourceId As Collection

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2
Private Const KAll = 0
Private Const KUnAssigned = 2

Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_recSet.EOF And m_recSet.BOF) Then
        m_recSet.MoveFirst
    End If
    
Exit Sub
        
SetToBookMark_ERROR:

    
End Sub

Private Sub CalView_Change()

On Error GoTo CalView_Change_ERROR:

    txCalView.Text = CalView.Value
    
Exit Sub
CalView_Change_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|CalView_Change_ERROR"

End Sub

Private Sub ckFixedCycles_Click()

On Error GoTo ckFixedCycles_ERROR:

    m_Schedule.FixedCycle = ckFixedCycles.Value
    If ckFixedCycles.Value = 1 And Not m_ScreenUpdateInProcess Then
        m_ScreenUpdateInProcess = True
        ckPerpetual.Value = 0
        m_ScreenUpdateInProcess = False
    End If
    
    SetInterface
    
Exit Sub
ckFixedCycles_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|ckFixedCycles_ERROR"
    
End Sub

Private Sub ckPerpetual_Click()

On Error GoTo ckPerpetual_Click_ERROR:

    m_Schedule.Perpetual = ckPerpetual.Value
    If ckPerpetual.Value = 1 And Not m_ScreenUpdateInProcess Then
        m_ScreenUpdateInProcess = True
        ckFixedCycles.Value = 0
        m_ScreenUpdateInProcess = False
    End If
    
    SetInterface
    
Exit Sub
ckPerpetual_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|ckPerpetual_Click_ERROR"
    
End Sub


Private Sub Command1_Click(Index As Integer)
Dim Working As Boolean
Dim i As Integer
Dim selBegin  As Integer
Dim selEnd As Integer
Dim Clear As Boolean

On Error GoTo Command1_Click_ERROR:

    Select Case Index
    
    Case 0
    
        Working = True
                
    Case 1
    
        Working = False
        
    Case 2
    
        Clear = True
    
    End Select


    Select Case opFullView
    
        Case True
        
            For i = 0 To SSMonth1.SelectedDays.Count - 1
                m_Schedule.AddException Clear, Format(SSMonth1.SelectedDays.item(i).Date, "yyyy/mm/dd"), Working
            Next i
            
            m_Schedule.WriteFullView ckPerpetual.Value
    
        Case False
        
            If Index = 2 Then
                m_Schedule.ClearitemSeries
            Else
            
                For i = 0 To SSMonth1.SelectedDays.Count - 1
                    m_Schedule.AddItemToPattern SSMonth1.SelectedDays.item(i).Date, 0, "", Working
                Next i
            
                m_Schedule.WritePatternView
            
            End If

            
    End Select
        
Exit Sub
Command1_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|Command1_Click"
                        

End Sub

Public Sub FillShiftPalette()

On Error GoTo FillShiftPalette_ERROR:

Dim i As Integer

    If Not (m_ShiftRecSet.EOF And m_ShiftRecSet.BOF) Then
        m_ShiftRecSet.MoveFirst
    Else
        vaSpread1.MaxCols = vaSpread1.MaxCols + 1
        vaSpread1.Col = vaSpread1.MaxCols
        vaSpread1.CellType = CellTypeButton
        For i = 1 To vaSpread1.MaxCols
           vaSpread1.ColWidth(i) = 3000
        Next i
        vaSpread1.TypeButtonText = "User  " & gApp.UserID & "  has no Mapped Shifts"
        Exit Sub
    End If

    Do While Not m_ShiftRecSet.EOF

           vaSpread1.MaxCols = vaSpread1.MaxCols + 1
           vaSpread1.Col = vaSpread1.MaxCols
           vaSpread1.CellType = CellTypeButton
           vaSpread1.TypeButtonPicture = Picture1.Picture
           vaSpread1.TypeButtonText = Trim(m_ShiftRecSet!Description)
           
           m_ShiftRecSet.MoveNext
           
    Loop
        
    For i = 1 To vaSpread1.MaxCols
       vaSpread1.ColWidth(i) = 1300
    Next i

Exit Sub
FillShiftPalette_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|FillShiftPalette_ERROR"
                        
End Sub

Public Sub FillScheduleObject()

    On Error GoTo FillScheduleObject_ERROR:
    
    Set m_Schedule = Nothing
    Set m_Schedule = New cScheduleInterface

    With m_recSet
    
        If Not (.EOF And .BOF) Then

            m_Schedule.ScheduleID = !ID
            m_Schedule.Description = Trim(!Description)
            m_Schedule.Cycles = !Cycles
            m_Schedule.Duration = !Duration
            m_Schedule.StartDate = !Start_Date
            m_Schedule.SSMonth = UserControl.SSMonth1
            m_Schedule.lbDuration = lbDuration
            m_Schedule.lbStartDate = lbStartDate
            m_Schedule.Holiday_Override = !Holiday_Override
            
            If !fixedCycles Then
                m_Schedule.FixedCycle = 1
            Else
                m_Schedule.FixedCycle = 0
            End If
            
            If !Perpetual Then
                m_Schedule.Perpetual = 1
            Else
                m_Schedule.Perpetual = 0
            End If
            
        Else
            
            m_Schedule.FixedCycle = 0
            m_Schedule.Cycles = 1
            m_Schedule.Perpetual = 0
            m_Schedule.Description = "Schedule 1"
            m_Schedule.lbDuration = lbDuration
            m_Schedule.lbStartDate = lbStartDate
            m_Schedule.SSMonth = SSMonth1
                        
        End If
        
    End With
    
    Exit Sub
    
FillScheduleObject_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|FillScheduleObject"

End Sub

Public Sub FillScreenwithCurrentRecord()
Dim tempDate As String

On Error GoTo FillScreenwithCurrentRecord_ERROR:
    
FillScheduleObject

With m_recSet

    If Not (.EOF And .BOF) Then
    
        If Trim(m_Schedule.StartDate) <> "" Then
            SSMonth1.MinDate = m_Schedule.StartDate
        Else
            tempDate = DateAdd("m", -1, Date)
            SSMonth1.MinDate = Left(Format(tempDate, "mm/dd/yyyy"), 3) + "01" + Right(Format(tempDate, "mm/dd/yyyy"), 5)
        End If

        txtScheduleId = m_Schedule.ScheduleID
        txDescription.Text = m_Schedule.Description
        txtCreator = Trim(!creator)
        txCycles.Text = CStr(m_Schedule.Cycles)
        udCycles.Value = CStr(m_Schedule.Cycles)
        lbDuration.Caption = m_Schedule.Duration
        lbStartDate.Caption = Format(m_Schedule.StartDate, "mm/dd/yyyy")
        cbHoliday.ListIndex = m_Schedule.Holiday_Override

        If Trim(m_Schedule.FixedCycle) Then
            ckFixedCycles.Value = 1
        Else
            ckFixedCycles.Value = 0
        End If
        
        ckPerpetual.Value = 1
        
        GetPatternItemRecords
        GetExceptionItemRecords
        FillUserSPR
        FillListBoxesActiveAssignFilter
        SetInterface

        
    Else
        
        ckFixedCycles = 1
        txCycles = 1
        udCycles.Value = 1
        ckPerpetual = 1
        txDescription = ""
        lbDuration = "0"
        lbStartDate = " "
        LVEmpSource.listItems.Clear
        LVEmpTarget.listItems.Clear
        cbHoliday.ListIndex = 0
                    
    End If
    
End With
    
    EnableDisableButtons
    CheckPermissions

Exit Sub
FillScreenwithCurrentRecord_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|FillScreenwithCurrentRecord"
      
End Sub

Public Function GetPatternItemRecords() As Boolean
Dim PatternRecSet As ADODB.Recordset
Dim sSql As String

On Error GoTo GetPatternItemRecords_ERROR:

    sSql = "select * from " & gApp.Database.Identifier & "PATTERN_ITEM where schedule_id = '" & Trim(txtScheduleId) & "'"
    
    Set PatternRecSet = New ADODB.Recordset
    
    PatternRecSet.CursorLocation = adUseClient
    PatternRecSet.CursorType = adOpenKeyset
    PatternRecSet.LockType = adLockOptimistic
    
    PatternRecSet.Open sSql, gApp.Database.ADOConnection
        
    If Not (PatternRecSet.BOF And PatternRecSet.EOF) Then
        m_Schedule.AddItemToPatternFromRecSet PatternRecSet
        GetPatternItemRecords = True
    Else
        GetPatternItemRecords = True
    End If

Exit Function

GetPatternItemRecords_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|GetPatternItemRecords"

End Function

Private Sub opFullView_Click()

On Error GoTo opFullView_Click_ERROR:

    SetInterface
    
Exit Sub
opFullView_Click_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|opFullView_Click_ERROR"
    
End Sub

Private Sub opPatternView_Click()

On Error GoTo opPatternView_Click_ERROR:

    SetInterface
    
Exit Sub
opPatternView_Click_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|opPatternView_Click_ERROR"
    
End Sub



Private Sub SSMonth1_DragDrop(Source As Control, x As Single, Y As Single)
Dim i As Integer
     
On Error GoTo SSMonth1_DragDrop_ERROR:

m_ShiftRecSet.MoveFirst
m_ShiftRecSet.Move miSpreadCol - 1
miShiftId = m_ShiftRecSet!ID

Select Case opFullView

    Case True
    
        For i = 0 To SSMonth1.SelectedDays.Count - 1
            m_Schedule.AddException False, Format(SSMonth1.SelectedDays.item(i).Date, "yyyy/mm/dd"), True, miShiftId, vaSpread1.TypeButtonText
        Next i
        
        m_Schedule.WriteFullView ckPerpetual.Value
                
    Case False
    
        For i = 0 To SSMonth1.SelectedDays.Count - 1
           m_Schedule.AddItemToPattern SSMonth1.SelectedDays.item(i).Date, miShiftId, vaSpread1.TypeButtonText, True
        Next i

        m_Schedule.WritePatternView
                                         
    End Select
    
Exit Sub
SSMonth1_DragDrop_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SSMonth1_DragDrop"
 
End Sub

Private Sub SSMonth1_InitMonth(MonthNum As Integer, YearNum As Integer, RtnCancel As Integer)

On Error GoTo SSMonth1_InitMonth_ERROR:

    SetInterface
    
Exit Sub
SSMonth1_InitMonth_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SSMonth1_InitMonth_ERROR"
    
End Sub

Private Sub txCalView_Change()

On Error GoTo txCalView_Change_ERROR:

    SSMonth1.NumberOfMonths = CInt(txCalView.Text)
    SetInterface
    
Exit Sub
txCalView_Change_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|txCalView_Change_ERROR"

End Sub

Private Sub txCycles_Change()

    On Error GoTo txCycles_Change_ERROR:
    
    If mbButtonPress = False Then
        m_Schedule.Cycles = CInt(txCycles.Text)
        udCycles.Value = CInt(txCycles.Text)
        SetInterface
    End If
    
    Exit Sub
    
txCycles_Change_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|txCycles_Change"

End Sub

Private Sub txDescription_Change()

On Error GoTo txDescription_Change_ERROR:

    lblDeptDesc(0) = txDescription
    lblDeptDesc(1) = txDescription
    
Exit Sub
txDescription_Change_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|txDescription_Change_ERROR"

End Sub

Private Sub udCycles_Change()

On Error GoTo udCycles_Change_ERROR:

    txCycles.Text = udCycles.Value
    
Exit Sub
udCycles_Change_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|udCycles_Change_ERROR"
    
End Sub

Private Sub UserControl_Initialize()

    mbFirstTime = True

End Sub

Private Sub vaSpread1_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

On Error GoTo vaSpread1_ButtonClicked_ERROR:

    vaSpread1.Col = Col
    miSpreadCol = Col
    SetShiftstoSch
    
Exit Sub
vaSpread1_ButtonClicked_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|vaSpread1_ButtonClicked_ERROR"

End Sub

Private Sub vaSpread1_RightClick(ByVal ClickType As Integer, ByVal Col As Long, ByVal Row As Long, ByVal MouseX As Long, ByVal MouseY As Long)

On Error GoTo vaSpread1_RightClick_ERROR:

    MsgBox "Show Shift Info..." + CStr(ClickType)

Exit Sub
vaSpread1_RightClick_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|vaSpread1_RightClick_ERROR"
    
End Sub

Public Sub SetInterface()
Dim i As Integer
Dim editMode As Boolean

On Error GoTo SetInterface_ERROR:

    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
    
    txDescription.Enabled = editMode
    ckFixedCycles.Enabled = editMode
    ckPerpetual.Enabled = editMode
    vaSpread1.Enabled = editMode
    
    For i = 0 To 2
        Command1(i).Enabled = editMode
    Next i

    ckPerpetual.Enabled = editMode
    ckFixedCycles.Enabled = editMode
    
    If ckFixedCycles.Value = 0 Or Not editMode Then
        txCycles.Enabled = False
        udCycles.Enabled = False
        lbCycles.Enabled = False
    Else
        txCycles.Enabled = True
        udCycles.Enabled = True
        lbCycles.Enabled = True
    End If
                                
    
    If ckFixedCycles.Value = 1 Or ckPerpetual.Value = 1 Then
        opFullView.Enabled = True
    Else
        opFullView.Enabled = False
        opPatternView.Value = 1
    End If
    
    If opFullView.Value = True And (ckFixedCycles.Value = 1 Or ckPerpetual.Value = 1) Then
        m_Schedule.WriteFullView ckPerpetual.Value
    Else
        m_Schedule.WritePatternView
    End If
    
Exit Sub
SetInterface_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SetInterface"
    
End Sub

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
mbButtonPress = True

    Select Case Tool.ID
    
        Case 1
        
            AddNewRecord
            
            FillListBoxesActiveAssignFilter
            
        Case 2
        
            EditRecord
                        
        Case 3
        
            msValue = "ALL"
            cboAttribute.ListIndex = 0
        
            m_recSet.MoveFirst
            
            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_recSet.BOF Then
                m_recSet.MovePrevious
            End If
            
            If m_recSet.BOF Then
               m_recSet.MoveFirst
            End If
            msValue = "ALL"
            cboAttribute.ListIndex = 0
            
            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_recSet.EOF Then
                m_recSet.MoveNext
            End If
            
            If m_recSet.EOF Then
                m_recSet.MoveLast
            End If
            msValue = "ALL"
            cboAttribute.ListIndex = 0
            
            FillScreenwithCurrentRecord
            
        Case 6
        
            msValue = "ALL"
            cboAttribute.ListIndex = 0
            m_recSet.MoveLast
            
            FillScreenwithCurrentRecord
            
        Case 7
               
            CommitUpdate
            frmMain.SetFocus
       
        Case 8
        
            msValue = "ALL"
            cboAttribute.ListIndex = 0
        
            CancelUpdate
            frmMain.SetFocus
            
        Case 9
        
            DeleteRecord
        
        Case 0
        
            FindRecord

    End Select
        
mbButtonPress = False

Exit Sub
ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|ACBCustMain|Click"

End Sub


Public Sub SetEditMode(Mode As Integer)
Dim editMode As Boolean

On Error GoTo SetEditMode_ERROR:
    '
    ' Set screen for editing. tkr
    '
    
    m_Mode = Mode
    
    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
        
    If m_Mode = KAdd Then
        m_Schedule.ClearAllVisibleItems
    End If
        
    EnableDisableButtons
    
Exit Sub
SetEditMode_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SetEditMode"
    
End Sub

Public Sub AddNewRecord()
Dim tempDate As String

On Error GoTo ADDNEWRECORD_ERROR:
'
'   Set buttons to edit mode
'
    SetEditMode KAdd
    
    Set m_Schedule = Nothing
    Set m_Schedule = New cScheduleInterface
    
    txtCreator = Trim(gApp.UserID)
                
    m_Schedule.Description = ""
    m_Schedule.FixedCycle = 0
    m_Schedule.StartDate = ""
    m_Schedule.Duration = 0
    m_Schedule.Perpetual = 1
    m_Schedule.Cycles = 1
    m_Schedule.SSMonth = UserControl.SSMonth1
    m_Schedule.lbDuration = lbDuration
    m_Schedule.lbStartDate = lbStartDate

'
'   Set record to add mode
'
    m_recSet.AddNew
    
    
    txCycles = "1"
    ckPerpetual = 1
    ckFixedCycles = 0
    udCycles.Value = 1
    txDescription = ""
    lbDuration = ""
    lbStartDate = ""
    
    tempDate = Format(DateAdd("m", -1, Date), "mm/dd/yyyy")
    SSMonth1.MinDate = Left(tempDate, 3) + "01" + Right(tempDate, 5)
    
    SetInterface
    FillUserSPR
    CheckPermissions
    txDescription.SetFocus

Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError _
        err.Number, err.Description, "ucScheduleInterfaceMain|AddNewRecord"
    End If
          
End Sub

Public Function GetExceptionItemRecords() As Boolean
Dim sSql As String
Dim ExceptionRecSet As ADODB.Recordset

On Error GoTo GetExceptionItemRecords_ERROR:

    sSql = "select * from " & gApp.Database.Identifier & "EXCEPTION_ITEM where schedule_id = '" & Trim(txtScheduleId) & "'"
    
    Set ExceptionRecSet = New ADODB.Recordset
    
    ExceptionRecSet.CursorLocation = adUseClient
    ExceptionRecSet.CursorType = adOpenKeyset
    ExceptionRecSet.LockType = adLockOptimistic
    
    ExceptionRecSet.Open sSql, gApp.Database.ADOConnection
    
    If Not (ExceptionRecSet.BOF And ExceptionRecSet.EOF) Then
        m_Schedule.AddItemToExceptionFromRecSet ExceptionRecSet
        GetExceptionItemRecords = True
    Else
        GetExceptionItemRecords = True
    End If

Exit Function

GetExceptionItemRecords_ERROR:
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|GetExceptionItemRecords"

End Function

Public Sub CommitUpdate()

On Error GoTo CommitUpdate_ERROR:

        If m_Schedule.PatternCount = 0 Then
            MsgBox "Cannot save with no pattern items", vbExclamation, "Schedule Main"
            Exit Sub
        End If
        
    With m_recSet
    
        If m_Mode = KAdd Then
            !ID = gApp.GetMaxID("Schedule")
        End If
    
        !Description = Trim(txDescription)
        !Start_Date = m_Schedule.StartDate
        !Duration = m_Schedule.Duration
        !fixedCycles = m_Schedule.FixedCycle
        !Perpetual = m_Schedule.Perpetual
        !Cycles = m_Schedule.Cycles
        !creator = Trim(txtCreator)
        !Holiday_Override = cbHoliday.ListIndex
        .Update
        
        SaveListItems


        m_Schedule.WritePatternItems !ID
        m_Schedule.WriteExceptionItems !ID
        
        
        
    End With
    
    SetEditMode False
    SetInterface
    SaveUserSpr

    
    Exit Sub

CommitUpdate_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|CommitUpdate"
    
End Sub

Public Sub CancelUpdate()

On Error GoTo CANCELUPDATE_ERROR

    m_recSet.CancelUpdate
    SetEditMode False
    m_recSet.Bookmark = m_CurrentBookmark
    FillScheduleObject
    FillScreenwithCurrentRecord
    SetInterface
    
Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|CancelUpdate"
    End If


End Sub

Public Sub EditRecord()

On Error GoTo EDITRECORD_ERROR
    '
    ' set buttons to edit mode
    '
    SetEditMode KEdit
    SetInterface
    
Exit Sub
    
EDITRECORD_ERROR:

    SetEditMode False
    If err = 3021 Then
        MsgBox "No current record. You must add a record before editing."
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|EditRecord"
    End If

End Sub

Public Sub DeleteRecord()
Dim result As Integer

On Error GoTo DeleteRecord_ERROR

    '
    ' Confirm delete
    '
    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub
    
    
    DeleteTiedPatternItems m_recSet!ID
    DeleteTiedUserMappings m_recSet!ID
    SetEmployeesToNull
    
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
    SetInterface
    EnableDisableButtons
    
Exit Sub
    
DeleteRecord_ERROR:

    FillScreenwithCurrentRecord
    SetInterface
    EnableDisableButtons
    
End Sub
Public Sub DeleteTiedPatternItems(intSchedID As Integer)

Dim sSql As String

On Error GoTo DeleteTiedPatternItems_ERROR:

    sSql = "delete from " & gApp.Database.Identifier & " "
    sSql = sSql & "PATTERN_ITEM where schedule_id =" & intSchedID
 
    gApp.Database.ADOConnection.Execute sSql
    m_EmployeeRecSet.Requery

Exit Sub
DeleteTiedPatternItems_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|DeleteTiedPatternItems"

End Sub

Public Sub DeleteTiedUserMappings(intSchedID As Integer)

Dim sSql As String

On Error GoTo DeleteTiedUserMappings_ERROR:

sSql = "delete from " & gApp.Database.Identifier & " "
sSql = sSql & "User_Sched_Map where sched_id=" & intSchedID

gApp.Database.ADOConnection.Execute sSql
    
Exit Sub
DeleteTiedUserMappings_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|DeleteTiedUserMappings"

End Sub

Public Sub EnableDisableControls()

Dim i As Integer
Dim editMode As Boolean

On Error GoTo EnableDisableControls_ERROR:

    If m_Mode = KAdd Or m_Mode = KEdit Then
        editMode = True
    Else
        editMode = False
    End If
    
    txDescription.Enabled = editMode
    ckFixedCycles.Enabled = editMode
    ckPerpetual.Enabled = editMode
    vaSpread1.Enabled = editMode
    
    For i = 0 To 2
        Command1(i).Enabled = editMode
    Next i

Exit Sub
EnableDisableControls_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|EnableDisableControls"

End Sub


Public Sub FindRecord()
Dim headersColl As Collection
Dim positionsColl As Collection

On Error GoTo FindRecord_ERROR:

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "Description"
    
    positionsColl.Add 1
    
    frmFind.SetValues headersColl, positionsColl, m_recSet
            
    frmFind.Show 1
    Unload frmFind
    
    If frmFind.UserSet Then
        FillScreenwithCurrentRecord
    End If
    
Exit Sub
FindRecord_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|FindRecord"
    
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
    
    cmdAddEmp.Enabled = False
    cmdAddAllEmp.Enabled = False
    cmdRemoveEmp.Enabled = False
    cmdRemoveAllEmp.Enabled = False
  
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
            cmdAddEmp.Enabled = True
            cmdAddAllEmp.Enabled = True
            cmdRemoveEmp.Enabled = True
            cmdRemoveAllEmp.Enabled = True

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
            cmdAddEmp.Enabled = False
            cmdAddAllEmp.Enabled = False
            cmdRemoveEmp.Enabled = False
            cmdRemoveAllEmp.Enabled = False
            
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

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to the schedule?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            msValue = "ALL"
            cboAttribute.ListIndex = 0
            CancelUpdate
        End If
        
    End If

End Sub

'
' fill the user spread based on which users are assigned to this schedule.
'
Public Sub FillUserSPR()

Dim User_Sched_MapRecSet As ADODB.Recordset
Dim sTempRead As String
Dim sTempWrite As String

Dim i, j As Integer

On Error GoTo LocalErr:

        SprOfficers.MaxRows = 0
        
        '
        ' Run query to pull back all users assigned to the shift. tkr
        '
        
        Set User_Sched_MapRecSet = New ADODB.Recordset
        
        User_Sched_MapRecSet.CursorLocation = adUseClient
        User_Sched_MapRecSet.CursorType = adOpenKeyset
        User_Sched_MapRecSet.LockType = adLockOptimistic
        
        If m_Mode = 1 Then 'Add mode, don't need to select any rows. tkr
            User_Sched_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "User_Sched_Map where Sched_ID=0", gApp.Database.ADOConnection
        Else
            User_Sched_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "User_Sched_Map where Sched_ID=" & m_recSet!ID, gApp.Database.ADOConnection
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
                ' Add Read/Write Values to Spread
                '
                If Not (User_Sched_MapRecSet.EOF And User_Sched_MapRecSet.BOF) Then
                
                    User_Sched_MapRecSet.MoveFirst
                    Do While Not User_Sched_MapRecSet.EOF
                        
                        SprOfficers.Col = 4

                            If Trim(m_UserRecSet!ID) = Trim(User_Sched_MapRecSet!Users_ID) Then
                                SprOfficers.Col = 1
                                SprOfficers.Text = CInt(User_Sched_MapRecSet!Read_access)
                                SprOfficers.Col = 2
                                SprOfficers.Text = CInt(User_Sched_MapRecSet!Write_access)
                                Exit Do
                            End If
                        
                        User_Sched_MapRecSet.MoveNext
                        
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
        
LocalErr:

    SprOfficers.MaxRows = 0
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|FillUserSPR"

End Sub

'
'save the user spread.
'
Public Sub SaveUserSpr()
Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim SelectedRow As Boolean
Dim strRead As String
Dim strWrite As String
Dim strSQL As String

On Error GoTo LocalErr:

'
' Delete current entries from the database
'
gApp.Database.ADOConnection.Execute "delete from " & gApp.Database.Identifier & "User_Sched_Map where Sched_ID=" & Trim(m_recSet!ID)

'
' Send inserts to the database
'
For i = 1 To SprOfficers.MaxRows
    SprOfficers.Row = i
    SprOfficers.Col = 1 'Read Column. tkr
    SelectedRow = CBool(SprOfficers.Value) 'Checking to make sure read property is checked. tkr
    strRead = SprOfficers.Value
    SprOfficers.Col = 2 'Write column. tkr
    strWrite = SprOfficers.Value
    If Not SelectedRow Then 'If read isn't checked, see if write is checked. tkr
        
        SelectedRow = CBool(SprOfficers.Value)
        
    End If
    
    If Not SelectedRow Then 'If not read or write is checked, but the row is the logged in user's row, we want to save that row. tkr
        SprOfficers.Col = 4
        If SprOfficers.Text = gApp.UserID Then SelectedRow = True
    End If
    
    If SelectedRow Then 'If neither read nor write is checked, don't save that row. tkr
    
        SprOfficers.Col = 4
        If m_Mode = 1 Then 'If this shift is from an addnew, then mark the user record as having read/write privileges. tkr
        
            gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Sched_Map Values('" + Trim(SprOfficers.Text) + "', " & Trim(m_recSet!ID) & ", 1, 1)"
            
        Else
            
            If Trim(SprOfficers.Text) = Trim(txtCreator) Then
            
                gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Sched_Map Values('" + Trim(SprOfficers.Text) + "', " & Trim(m_recSet!ID) & ", 1, 1)"
            
            Else
            
                gApp.Database.ADOConnection.Execute "Insert into " & gApp.Database.Identifier & "User_Sched_Map Values('" + Trim(SprOfficers.Text) + "', " & Trim(m_recSet!ID) & ", " & strRead & ", " & strWrite & ")"
            
            End If
            
        End If
        
    End If
        
Next i

FillUserSPR

Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SaveUserSpr"

End Sub

Private Sub SprOfficers_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

    With SprOfficers
    
        .Row = Row
        .Col = Col
        
        Select Case Col
        
            Case 1  'Read Only column
            'Case 2  'Read Only column @@wrong column! tb.
            
                If .Text = 1 Then
                    '.Col = 3          @@wrong column! tb.
                    .Col = 2
                    .Text = 0
                End If
                
            Case 2 'Read/Write Column
            'Case 3 'Read/Write Column @@wrong column! tb.
            
                If .Text = 1 Then
                    '.Col = 2          @@wrong column! tb.
                    .Col = 1
                    .Text = 0
                End If
                
        End Select
                
    End With
End Sub

Public Sub CheckPermissions()

    If gApp.UserObject.SchMain = 2 Or Trim(gApp.UserID) = Trim(txtCreator) Or m_Mode = 1 Then
        tabSchedule.TabEnabled(2) = True
    Else
        tabSchedule.TabEnabled(2) = False
        If tabSchedule.Tab = 2 Then
            tabSchedule.Tab = 0
        End If
    End If

End Sub

Public Sub SetEmployeesToNull() 'untie employee mappings
Dim sSql As String

On Error GoTo DeleteTiedPatternItems_ERROR:

    sSql = "Update EMPLOYEE Set Schedule_ID=Null "
    sSql = sSql & "where schedule_id = '" & m_recSet!ID & "'"
    
    
    gApp.Database.ADOConnection.Execute sSql
    m_EmployeeRecSet.Requery

Exit Sub
DeleteTiedPatternItems_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|DeleteTiedPatternItems"

End Sub

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue

End Property
Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue

End Property
Public Property Let ShiftRecset(ByVal vNewValue As Variant)

    Set m_ShiftRecSet = vNewValue

End Property

Public Sub OpenDynasets(UserID As String, userType As Integer) 'uses Join SQL

Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OPENDYNASETS_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    Screen.MousePointer = 13
    
    Set m_TempEmployeeRecSet = Nothing
    Set m_TempEmployeeRecSet = New ADODB.Recordset
    
    m_TempEmployeeRecSet.CursorLocation = adUseClient
    m_TempEmployeeRecSet.LockType = adLockOptimistic
    m_TempEmployeeRecSet.CursorType = adOpenKeyset
    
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
    
    m_TempEmployeeRecSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_TempEmployeeRecSet.RecordCount
    
    If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then
        MsgBox "There are no employees in this grouping.         ", vbInformation
    End If

    InitListboxes
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OPENDYNASETS_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucImportWiz|OpenDynasets"
    
End Sub

Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    m_DeptMapWhereStr = vNewValue
    
End Property

Public Sub OpenKeysetEmployeeMapped() ' NOT USED!!!!!!!!!
Dim SQLStr As String
Dim whereStr As String
Dim temp As Integer

On Error GoTo OpenKeysetEmployeeMapped_ERROR

    '
    ' run query to get all employees currently assigned to the user
    '
    
    Set User_Emp_MapRecSet = Nothing
    Set User_Emp_MapRecSet = New ADODB.Recordset
    
    User_Emp_MapRecSet.CursorLocation = adUseClient
    User_Emp_MapRecSet.LockType = adLockOptimistic
    User_Emp_MapRecSet.CursorType = adOpenKeyset
    
    SQLStr = "Select users_id, employee_id from " & gApp.Database.Identifier & "User_Employee_Map "
    SQLStr = SQLStr & "where Users_ID='" & gApp.UserID & "'"
    
    User_Emp_MapRecSet.Open SQLStr, gApp.Database.ADOConnection
    
    whereStr = "where ("
    
    If Not (User_Emp_MapRecSet.EOF And User_Emp_MapRecSet.BOF) Then
        User_Emp_MapRecSet.MoveFirst
        Do While True
            whereStr = whereStr + " T.Badge='" + User_Emp_MapRecSet!Employee_ID + "'"
            User_Emp_MapRecSet.MoveNext
            If User_Emp_MapRecSet.EOF Then Exit Do
            whereStr = whereStr + " OR "
        Loop
    Else
        whereStr = whereStr + " 1=2"
    End If
    
    whereStr = whereStr + ")"
    
    AddValueFilter
    
    SQLStr = "Select * from " & gApp.Database.Identifier & "EMPLOYEE T " & whereStr & msValueFilter
    Set m_TempEmployeeRecSet = New ADODB.Recordset
    'Debug.Print SQLStr
    
    m_TempEmployeeRecSet.CursorLocation = adUseClient
    m_TempEmployeeRecSet.CursorType = adOpenKeyset
    m_TempEmployeeRecSet.LockType = adLockOptimistic
    
    m_TempEmployeeRecSet.Open SQLStr, gApp.Database.ADOConnection
    temp = m_TempEmployeeRecSet.RecordCount
    
    InitListboxes

Exit Sub
    
OpenKeysetEmployeeMapped_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|OpenKeysetEmployeeMapped"
    
End Sub
Public Sub InitListboxes()
Dim tempitem As listitem
    
    'stepCounter = 1
    'ShowPanel
    
    '
    ' load employees into employee list box
    '
    
    FillListBoxesActiveAssignFilter
    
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
            msValueFilter = " and employee_class = '" & m_colValueId.item(cboValue.ListIndex + 1) & "'"
            
        Case "DEP"
    
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            msValueFilter = " and dept_id = '" & m_colValueId.item(cboValue.ListIndex + 1) & "'"
    
        Case "ATT" '@@ Attendance Officer Filter.
        
            temp = m_colValueId.Count
            temp = m_colValueId.item(cboValue.ListIndex + 1)
            
            Set User_Emp_MapRecSet = Nothing
            Set User_Emp_MapRecSet = New ADODB.Recordset
            
            With User_Emp_MapRecSet
            
                .CursorLocation = adUseClient
                .Open "select * from " & gApp.Database.Identifier & "User_Employee_Map where users_id = '" & temp & "'", gApp.Database.ADOConnection, adOpenDynamic, adLockOptimistic
                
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
        
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|AddValueFilter"

End Sub

Private Sub cboAttribute_Click()

Dim sSql As String
Dim userType As Integer

On Error GoTo LocalErr:
    
    Screen.MousePointer = vbHourglass
    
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
            
            'OpenKeysetEmployeeMapped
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
        
            sSql = "select lastname, firstname, id from " & gApp.Database.Identifier & "USERS "
            sSql = sSql & " where attofficer = '1'"
            sSql = sSql & "order by lastname"
    
            cboValue.Clear
            LVEmpSource.listItems.Clear
            PopComboBoxTwoFields sSql, cboValue
            
            ValueComboToggle
            
            msValue = "ATT"
        
            cboValue.ListIndex = 0
            
    End Select
    
    Screen.MousePointer = vbDefault
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|cboAttribute|Click"
    
End Sub

Private Sub cboValue_Click()

Dim userType As Integer

On Error GoTo cboValue_Click_ERROR:

    Screen.MousePointer = vbHourglass
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    'OpenKeysetEmployeeMapped
    OpenDynasets gApp.UserObject.UserID, userType
    
    Screen.MousePointer = vbDefault
    
Exit Sub

cboValue_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|cboValue|Click"

End Sub

Public Sub ValueComboToggle()

If mbFoundSome Then
    cboValue.Enabled = True
Else
    cboValue.Enabled = False
End If

End Sub
Public Sub StartProc()

Dim i As Integer
Dim icnt As Integer
Dim userType As Integer

On Error GoTo StartProc_ERROR:

    vaSpread1.MaxCols = 0
    vaSpread1.Row = 1
    
    Me.EnableDisableButtons
    
    mbFirstTime = False
    msValue = "ALL"
    cboAttribute.ListIndex = 0
    cboValue.Enabled = False
    
    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection
    
    If gApp.UserObject.AttOfficer Then
        userType = 0
    ElseIf gApp.UserObject.PayOfficer Then
        userType = 1
    Else
        userType = 2
    End If
    
    FillShiftPalette

    FillScreenwithCurrentRecord

    '
    'set month control properties
    '
    SSMonth1.MaxDate = DateAdd("yyyy", 1, Date$)
    vaSpread1.Row = 1
        
    SetInterface

    
Exit Sub
StartProc_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|StartProc"
                            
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
            
        End If
            
    Next sSourceId

End Function

Private Sub cmdAddEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

On Error GoTo cmdAddEmp_Click_ERROR:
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

Exit Sub
cmdAddEmp_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|cmdAddEmp_Click_ERROR"

End Sub

Private Sub cmdAddAllEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

On Error GoTo cmdAddAllEmp_Click_ERROR:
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

Exit Sub
cmdAddAllEmp_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|cmdAddAllEmp_Click_ERROR"

End Sub

Private Sub cmdRemoveEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

On Error GoTo cmdRemoveEmp_Click_ERROR:

For Each tempitem In LVEmpTarget.listItems

    If tempitem.Selected Then
    
        Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.SubItems(1) = tempitem.SubItems(1)
        
    End If
    
Next tempitem
'
' remove items from target
'

For i = LVEmpTarget.listItems.Count To 1 Step -1

    If LVEmpTarget.listItems(i).Selected Then
        LVEmpTarget.listItems.Remove i
    End If
    
Next i

Exit Sub
cmdRemoveEmp_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|cmdRemoveEmp_Click_ERROR"

End Sub

Private Sub cmdRemoveAllEmp_Click()
Dim tempitem As listitem
Dim tempitem2 As listitem
Dim i As Integer

On Error GoTo cmdRemoveAllEmp_Click_ERROR:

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

Exit Sub
cmdRemoveAllEmp_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|cmdRemoveAllEmp_Click_ERROR"

End Sub

Private Sub LVEmpSource_DblClick()
'
' add item to target
'
If m_Mode <> KEdit And m_Mode <> KAdd Then Exit Sub
cmdAddEmp_Click
    
End Sub

Private Sub LVEmpTarget_DblClick()
'
' add item to target
'
If m_Mode <> KEdit And m_Mode <> KAdd Then Exit Sub
cmdRemoveEmp_Click

End Sub

Private Sub opActiveAll_Click()
'
    FillListBoxesActiveAssignFilter

End Sub

Private Sub opActiveOnly_Click()
'
    FillListBoxesActiveAssignFilter

End Sub

Private Sub opAssignedAll_Click()
'
    FillListBoxesActiveAssignFilter

End Sub

Private Sub opUnassigned_Click()
'
    FillListBoxesActiveAssignFilter
    
End Sub


Public Sub FillListBoxesActiveAssignFilter()
'uses both Assign and Active option button filters.

On Error GoTo FillListBoxesActiveAssignFilter_ERROR

Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim NameStr As String
Dim sTemp As String

If m_recSet.EOF And m_recSet.BOF And m_Mode <> KAdd Then
    Exit Sub
End If

'If m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF Then
If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then
    Exit Sub
End If

Set m_colSourceId = Nothing
Set m_colSourceId = New Collection

LVEmpSource.listItems.Clear
LVEmpTarget.listItems.Clear

'm_TempEmployeeRecSet.MoveLast
m_TempEmployeeRecSet.MoveFirst
i = 1
    
Select Case opAssignedAll.Value 'assigned and unassigned (all)

    Case True

        Do While Not m_TempEmployeeRecSet.EOF
            NameStr = Trim(m_TempEmployeeRecSet!Lastname) + "," + Trim(m_TempEmployeeRecSet!FirstName)
            
            Select Case opActiveOnly.Value
            
                Case True 'Active only
                
                    If Not m_TempEmployeeRecSet!Inactive Then
        
                        If Trim(m_TempEmployeeRecSet!schedule_ID) = Trim(m_recSet!ID) Then
                            Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                            sTemp = Trim(m_TempEmployeeRecSet!ID)
                            m_colSourceId.Add sTemp
                            
                        Else
                            Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                            sTemp = Trim(m_TempEmployeeRecSet!ID)
                            m_colSourceId.Add sTemp
                            
                        End If
                        
                    End If
                                            
                Case False 'all
                    
                    If Trim(m_TempEmployeeRecSet!schedule_ID) = Trim(m_recSet!ID) Then
                        Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                        sTemp = Trim(m_TempEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    Else
                        Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                        sTemp = Trim(m_TempEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    End If
                    
            End Select
                                
            m_TempEmployeeRecSet.MoveNext
            i = i + 1
        Loop
        
    Case False 'assigned only
    
        Do While Not m_TempEmployeeRecSet.EOF
            NameStr = Trim(m_TempEmployeeRecSet!Lastname) + "," + Trim(m_TempEmployeeRecSet!FirstName)
            
            Select Case opActiveOnly.Value
            
                Case True 'Active only
                
                    If Not m_TempEmployeeRecSet!Inactive Then
                
                        If Trim(m_TempEmployeeRecSet!schedule_ID) = Trim(m_recSet!ID) Then
                            Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                            sTemp = Trim(m_TempEmployeeRecSet!ID)
                            m_colSourceId.Add sTemp
                            
                        ElseIf IsNull(m_TempEmployeeRecSet!schedule_ID) Then
                            Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                            sTemp = Trim(m_TempEmployeeRecSet!ID)
                            m_colSourceId.Add sTemp
                            
                        End If
                        
                    End If
                    
                Case False 'all
                
                     If Trim(m_TempEmployeeRecSet!schedule_ID) = Trim(m_recSet!ID) Then
                        Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                        sTemp = Trim(m_TempEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    ElseIf IsNull(m_TempEmployeeRecSet!schedule_ID) Then
                        Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!Badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!ID)
                        sTemp = Trim(m_TempEmployeeRecSet!ID)
                        m_colSourceId.Add sTemp
                        
                    End If
                   
            End Select
            
            m_TempEmployeeRecSet.MoveNext
            i = i + 1
        Loop

End Select
         
Exit Sub
FillListBoxesActiveAssignFilter_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|FillListBoxesActiveAssignFilter_ERROR"
         
End Sub
Private Sub SaveListItems()

Dim tempitem As listitem
Dim colPlace As Integer

On Error GoTo SaveListItems_ERROR
    '
    ' update employees to current department
    '
    For Each tempitem In LVEmpTarget.listItems
            
        SetEmployeeRecSetTobadge tempitem.SubItems(1)
        m_TempEmployeeRecSet!schedule_ID = Trim(m_recSet!ID)
        m_TempEmployeeRecSet.Update
            
    Next tempitem
    
    '
    ' Mark changed associates to unassigned
    '
    For Each tempitem In LVEmpSource.listItems
    
        SetEmployeeRecSetTobadge tempitem.SubItems(1)
        Debug.Print m_TempEmployeeRecSet!schedule_ID & " " & m_TempEmployeeRecSet!Lastname
        If m_TempEmployeeRecSet!schedule_ID = m_recSet!ID Then
            m_TempEmployeeRecSet!schedule_ID = Null
            m_TempEmployeeRecSet.Update
        End If
            
    Next tempitem
    
Exit Sub
SaveListItems_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SaveListItems_ERROR"
    
End Sub
Public Function SetEmployeeRecSetTobadge(Badge As String) As Boolean

On Error GoTo SetEmployeeRecSetTobadge_ERROR

'
' @@add alias find code
'

    If Not (m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF) Then

        m_TempEmployeeRecSet.MoveFirst
        m_TempEmployeeRecSet.Find "badge='" + Trim(Badge) + "'", 0, adSearchForward, 0

        If Not m_TempEmployeeRecSet.EOF Then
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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|PopComboBoxTwoFields"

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

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucScheduleInterfaceMain|PopComboBoxOneField"

End Function


Public Sub SetShiftstoSch()
Dim i As Integer
     
On Error GoTo SetShiftstoSch_ERROR:

m_ShiftRecSet.MoveFirst
m_ShiftRecSet.Move miSpreadCol - 1
miShiftId = m_ShiftRecSet!ID

Select Case opFullView

    Case True
    
        For i = 0 To SSMonth1.SelectedDays.Count - 1
            m_Schedule.AddException False, Format(SSMonth1.SelectedDays.item(i).Date, "yyyy/mm/dd"), True, miShiftId, vaSpread1.TypeButtonText
        Next i
        
        m_Schedule.WriteFullView ckPerpetual.Value
                
    Case False
    
        For i = 0 To SSMonth1.SelectedDays.Count - 1
           m_Schedule.AddItemToPattern SSMonth1.SelectedDays.item(i).Date, miShiftId, vaSpread1.TypeButtonText, True
        Next i

        m_Schedule.WritePatternView
                                         
    End Select
    
Exit Sub
SetShiftstoSch_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucScheduleInterfaceMain|SetShiftstoSch"
End Sub
