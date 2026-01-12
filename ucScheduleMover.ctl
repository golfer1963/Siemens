VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "Actbar2.ocx"
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.UserControl ucScheduleMover 
   ClientHeight    =   7215
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10140
   ScaleHeight     =   7215
   ScaleWidth      =   10140
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   6495
      _LayoutVersion  =   1
      _ExtentX        =   11456
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucScheduleMover.ctx":0000
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5895
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   10398
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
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
      TabPicture(0)   =   "ucScheduleMover.ctx":B3D4
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "frmSchMain"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Employee Mapping"
      TabPicture(1)   =   "ucScheduleMover.ctx":B3F0
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblDeptDesc"
      Tab(1).Control(1)=   "frmAssocMap"
      Tab(1).ControlCount=   2
      Begin VB.Frame frmSchMain 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5175
         Left            =   120
         TabIndex        =   17
         Top             =   480
         Width           =   9375
         Begin VB.TextBox txtID 
            Height          =   375
            Left            =   5760
            TabIndex        =   30
            Text            =   "Text1"
            Top             =   480
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.Frame fraDateRange 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3255
            Left            =   240
            TabIndex        =   23
            Top             =   1200
            Width           =   7695
            Begin VB.CheckBox chkOnGoing 
               Caption         =   "On-Going End Date"
               Height          =   375
               Left            =   360
               TabIndex        =   29
               Top             =   1680
               Width           =   1935
            End
            Begin VB.OptionButton opStart 
               Caption         =   "Start Date"
               Height          =   375
               Left            =   240
               TabIndex        =   27
               Top             =   600
               Value           =   -1  'True
               Width           =   1095
            End
            Begin VB.OptionButton opStop 
               Caption         =   "End Date"
               Height          =   375
               Left            =   240
               TabIndex        =   26
               Top             =   1080
               Width           =   1095
            End
            Begin VB.TextBox txtStartdate 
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
               Left            =   1440
               Locked          =   -1  'True
               TabIndex        =   25
               Top             =   600
               Width           =   1215
            End
            Begin VB.TextBox txtStopdate 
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
               Left            =   1440
               Locked          =   -1  'True
               TabIndex        =   24
               Top             =   1080
               Width           =   1215
            End
            Begin MSACAL.Calendar Calendar1 
               Height          =   2775
               Left            =   3000
               TabIndex        =   28
               Top             =   360
               Width           =   4455
               _Version        =   524288
               _ExtentX        =   7858
               _ExtentY        =   4895
               _StockProps     =   1
               BackColor       =   -2147483633
               Year            =   1998
               Month           =   6
               Day             =   29
               DayLength       =   1
               MonthLength     =   0
               DayFontColor    =   0
               FirstDay        =   1
               GridCellEffect  =   1
               GridFontColor   =   10485760
               GridLinesColor  =   -2147483632
               ShowDateSelectors=   -1  'True
               ShowDays        =   -1  'True
               ShowHorizontalGrid=   -1  'True
               ShowTitle       =   -1  'True
               ShowVerticalGrid=   -1  'True
               TitleFontColor  =   12582912
               ValueIsNull     =   0   'False
               BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
         End
         Begin VB.ComboBox cboSchedule 
            Height          =   315
            Left            =   1320
            TabIndex        =   21
            Text            =   "Combo1"
            Top             =   840
            Width           =   2535
         End
         Begin VB.TextBox txtDescription 
            Height          =   375
            Left            =   1320
            MaxLength       =   25
            TabIndex        =   20
            Top             =   360
            Width           =   2655
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   240
            Index           =   1
            Left            =   240
            TabIndex        =   22
            Top             =   840
            Width           =   900
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Description:"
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
            Left            =   240
            TabIndex        =   18
            Top             =   360
            Width           =   1065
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
         Left            =   -74880
         TabIndex        =   1
         Top             =   720
         Width           =   9375
         Begin VB.CommandButton cmdRemoveAllEmp 
            Caption         =   "<< All"
            Height          =   375
            Left            =   3240
            TabIndex        =   14
            Top             =   4560
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.CommandButton cmdAddAllEmp 
            Caption         =   "All >>"
            Height          =   375
            Left            =   3240
            TabIndex        =   13
            Top             =   3240
            Width           =   975
         End
         Begin VB.CommandButton cmdAddEmp 
            Caption         =   "Add >>"
            Height          =   375
            Left            =   3240
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   2760
            Width           =   975
         End
         Begin VB.CommandButton cmdRemoveEmp 
            Caption         =   "<< Remove"
            Height          =   375
            Left            =   3240
            TabIndex        =   11
            Top             =   4080
            Visible         =   0   'False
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
            TabIndex        =   5
            Top             =   240
            Width           =   6495
            Begin VB.ComboBox cboAttribute 
               Height          =   315
               ItemData        =   "ucScheduleMover.ctx":B40C
               Left            =   360
               List            =   "ucScheduleMover.ctx":B41C
               Style           =   2  'Dropdown List
               TabIndex        =   10
               Top             =   360
               Width           =   2055
            End
            Begin VB.ComboBox cboValue 
               Height          =   315
               Left            =   360
               Style           =   2  'Dropdown List
               TabIndex        =   9
               Top             =   840
               Width           =   2055
            End
            Begin VB.Frame Frame2 
               Caption         =   "Active Filter"
               Height          =   1095
               Left            =   2760
               TabIndex        =   6
               Top             =   240
               Width           =   3375
               Begin VB.OptionButton opActiveAll 
                  Caption         =   "All"
                  Height          =   255
                  Left            =   600
                  TabIndex        =   8
                  Top             =   480
                  Width           =   975
               End
               Begin VB.OptionButton opActiveOnly 
                  Caption         =   "Active Only"
                  Height          =   255
                  Left            =   1680
                  TabIndex        =   7
                  Top             =   480
                  Value           =   -1  'True
                  Width           =   1215
               End
            End
         End
         Begin VB.Frame frmFilter 
            Caption         =   "Assigned Filter"
            Height          =   1095
            Left            =   7200
            TabIndex        =   2
            Top             =   480
            Visible         =   0   'False
            Width           =   1935
            Begin VB.OptionButton opAssignedAll 
               Caption         =   "All"
               Height          =   255
               Left            =   480
               TabIndex        =   4
               Top             =   360
               Value           =   -1  'True
               Width           =   495
            End
            Begin VB.OptionButton opUnassigned 
               Caption         =   "Unassigned"
               Height          =   255
               Left            =   480
               TabIndex        =   3
               Top             =   720
               Width           =   1215
            End
         End
         Begin ComctlLib.ListView LVEmpSource 
            Height          =   2895
            Left            =   480
            TabIndex        =   15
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
            TabIndex        =   16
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
         Left            =   -74280
         TabIndex        =   19
         Top             =   480
         Width           =   3615
      End
   End
End
Attribute VB_Name = "ucScheduleMover"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_recSet As ADODB.Recordset
Private m_EmployeeRecSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset
Private m_TempEmployeeRecSet  As ADODB.Recordset
Private m_ScheduleRecSet  As ADODB.Recordset

Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private msValue As String
Private msValueFilter As String
Private mbFoundSome As Boolean
Private m_ScreenUpdateInProcess As Boolean

Private m_lbStatus As Control
Private m_pbStatus As Control

Private m_colValueId As Collection
Private m_colSourceId As Collection
Private colTextBox As Collection
Private colComboBox As Collection

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR

    Select Case Tool.id
    
        Case 1
        
            AddNewRecord
            
            'FillListBoxesActiveAssignFilter
            FillEmpListActiveFilterOnly
            
        Case 2
        
            EditRecord
            
        Case 3
        
            m_recSet.MoveFirst
            msValue = "ALL"
            cboAttribute.ListIndex = 0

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
        
            m_recSet.MoveLast
            msValue = "ALL"
            cboAttribute.ListIndex = 0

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
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucSchedulerMover|ACBCustMain|Click"
    
End Sub

Private Sub ACBCustMain_PreCustomizeMenu(ByVal Cancel As ActiveBarLibraryCtl.ReturnBool)
    Cancel = True
End Sub

Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_recSet.EOF And m_recSet.BOF) Then
        m_recSet.MoveFirst
    End If
    
Exit Sub
        
SetToBookMark_ERROR:
    
End Sub

Public Sub FillScreenwithCurrentRecord()
Dim i As Integer

    On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    With m_recSet
    
        If Not (.EOF And .BOF) Then
            
            SetTextBoxes
            SetComboBoxes

            'FillListBoxesActiveAssignFilter
            FillEmpListActiveFilterOnly
            
        Else
            
            ClearScreen

            LVEmpSource.listItems.Clear
            LVEmpTarget.listItems.Clear
            
        End If
        
    End With
        
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    If Err = 40009 Then

        ClearScreen
    
    Else
        gApp.ErrorHandler.HandleError Err.Number, _
        Err.Description, "ucSchedulerMover|FillScreenwithCurrentRecord"
    End If

    m_ScreenUpdateInProcess = False
      
End Sub

Public Sub SetEditMode(Mode As Integer)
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
        
    EnableDisableButtons
    
End Sub

Public Sub AddNewRecord()
Dim i As Integer

On Error GoTo ADDNEWRECORD_ERROR

    ' Set buttons to edit mode
    
    SetEditMode KAdd

    ' Set record to add mode

    m_recSet.AddNew
    
    ClearScreen
    
    txtStartdate.Text = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    txtStopdate.Text = Format(Date$, "mm/dd/yyyy")
    Calendar1.Day = Mid$(Format(Date$, "mm/dd/yyyy"), 4, 2)
    Calendar1.Month = Mid$(Format(Date$, "mm/dd/yyyy"), 1, 2)
    Calendar1.Year = Mid$(Format(Date$, "mm/dd/yyyy"), 7, 4)

    txtDescription.SetFocus

Exit Sub
    
ADDNEWRECORD_ERROR:

    If Err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError Err.Number, _
        Err.Description, "ucSchedulerMover|InitScreen"
    End If
          
End Sub

Public Sub CommitUpdate()

Dim i As Integer
Dim bSaveRecord As Boolean

On Error GoTo CommitUpdate_ERROR

    bSaveRecord = DataValidation()
    
    If bSaveRecord = False Then
        Exit Sub
    End If

    With m_recSet
    
        If m_Mode = KAdd Then
            txtID = gApp.GetMaxID("SCHEDULEMOVER")
        End If

        SaveTextBoxes
        SaveComboBoxes
        
        .Update
        
        If m_Mode = KAdd Then
            .MoveLast
        End If
        
    End With
    
    SetEditMode False
    Exit Sub
    
CommitUpdate_ERROR:

    If Err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError Err.Number, _
        Err.Description, "ucSchedulerMover|CommitUpdate"
    End If
          
End Sub

Public Sub CancelUpdate()

    On Error GoTo CANCELUPDATE_ERROR

    m_recSet.CancelUpdate
    SetEditMode False
    m_recSet.Bookmark = m_CurrentBookmark
    FillScreenwithCurrentRecord
    
    Exit Sub
    
CANCELUPDATE_ERROR:
 
    If Err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError Err.Number, _
        Err.Description, "ucSchedulerMover|CancelUpdate"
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
    If Err = 3021 Then
        MsgBox "No current record. You must add a record before editing."
    Else
        gApp.ErrorHandler.HandleError Err.Number, _
        Err.Description, "ucSchedulerMover|EditRecord"
    End If

End Sub

Public Sub InitScreen()

On Error GoTo InitScreen_ERROR

    m_recSet.MoveFirst
    FillScreenwithCurrentRecord
    
Exit Sub

InitScreen_ERROR:

    If Err = 3021 Then
    
    Else
       gApp.ErrorHandler.HandleError Err.Number, _
       Err.Description, "ucSchedulerMover|InitScreen"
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
  
    'If gApp.UserObject.schedulemover = 1 Then 'Read Only
    
        'If Not (m_recSet.EOF And m_recSet.BOF) Then
            'Records are present
            'For i = 1 To 2
                'ACBCustMain.Tools(i).Enabled = False
            'Next i
            'For i = 3 To 6
                'ACBCustMain.Tools(i).Enabled = True
            'Next i
            'For i = 7 To 9
                'ACBCustMain.Tools(i).Enabled = False
            'Next i
            'ACBCustMain.Tools(0).Enabled = True
        'Else
            'No Records present- Empty Record Set
            'For i = 1 To 9
                'aCBCustMain.Tools(i).Enabled = False
            'Next i
            'ACBCustMain.Tools(0).Enabled = False
        'End If
                
    'Else   ' Full Access!!!!!!
    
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
        
    'End If

End Sub

Public Sub DeleteRecord()
Dim result As Integer
Dim recPlace As Long
    
On Error GoTo DeleteRecord_ERROR
    
    '
    ' Confirm delete
    '
    
    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub
    
    m_recSet.Delete
          
    '
    ' Move to next record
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
Public Sub FindRecord()
Dim headersColl As Collection
Dim positionsColl As Collection

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "Schedule Mover ID"
    headersColl.Add "Description"
    
    positionsColl.Add 0
    positionsColl.Add 1
    
    frmFind.SetValues headersColl, positionsColl, m_recSet
            
    frmFind.Show 1
    Unload frmFind
    
    If frmFind.UserSet Then
        Me.FillScreenwithCurrentRecord
    End If
    
End Sub

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to departments?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            msValue = "ALL"
            cboAttribute.ListIndex = 0
            CancelUpdate
        End If
        
    End If

End Sub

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

    InitListboxes
    
    Screen.MousePointer = 0
    
    Exit Sub
    
OPENDYNASETS_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucImportWiz|OpenDynasets"
    
End Sub
Public Sub InitListboxes()
Dim tempitem As listitem
    
    'stepCounter = 1
    'ShowPanel
    
    '
    ' load employees into employee list box
    '
    
    FillEmpListActiveFilterOnly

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
                .Open "select * from " & gApp.Database.Identifier & "user_Employee_Map where users_id = '" & temp & "'", gApp.Database.ADOConnection, adOpenDynamic, adLockOptimistic
                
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

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|AddValueFilter"

End Sub

Private Sub Calendar1_Click()
'**
Dim seldate As String

    seldate = Format(CStr(Calendar1.Month) + "/" + CStr(Calendar1.Day) + "/" + CStr(Calendar1.Year), "mm/dd/yyyy")

    If opStart.Value = True Then
        txtStartdate.Text = seldate
    Else
        txtStopdate.Text = seldate
    End If
      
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
            
    End Select
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|cboAttribute|Click"
    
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

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|cboValue|Click"

End Sub

Public Sub ValueComboToggle()

If mbFoundSome Then
    cboValue.Enabled = True
Else
    cboValue.Enabled = False
End If

End Sub
Public Sub StartProc()

    Set colTextBox = New Collection
        colTextBox.Add txtDescription
        colTextBox.Add txtID

    Set colComboBox = New Collection
        colComboBox.Add cboSchedule

    msValue = "ALL"
    cboAttribute.ListIndex = 0
    cboValue.Enabled = False
    
    Set m_colValueId = New Collection
    Set m_colSourceId = New Collection

    SetEditMode KOff

    FillComboBoxes
     
    If Not (m_recSet.BOF And m_recSet.EOF) Then
    
        m_recSet.MoveFirst
        FillScreenwithCurrentRecord
        
    End If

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
    
        If CheckLVEmpSourceColl(tempitem.Tag) = True Then
            If CheckLVEmpSourceList(tempitem.Tag) = False Then
                Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
                tempitem2.SubItems(1) = tempitem.SubItems(1)
                tempitem2.Tag = "#" & tempitem.Tag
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

If CheckLVEmpSourceColl(tempitem.Tag) = True Then

    If CheckLVEmpSourceList(tempitem.Tag) = False Then
    
        Set tempitem2 = LVEmpSource.listItems.Add(, , tempitem.Text, , tempitem.SmallIcon)
        tempitem2.Tag = tempitem.Tag
        tempitem2.SubItems(1) = tempitem.SubItems(1)

    End If
    
    tempitem.Tag = "#" & tempitem.Tag
    
End If

Next tempitem

'
' remove items from source
'

For i = LVEmpTarget.listItems.Count To 1 Step -1
 
    If Mid(LVEmpTarget.listItems(i).Tag, 1, 1) = "#" Then
        
        LVEmpTarget.listItems.Remove i
                
    End If
    
Next i

End Sub



Private Sub LVEmpSource_DblClick()
'
' add item to target
'
cmdAddEmp_Click
    
End Sub

Private Sub opActiveAll_Click()
'
    'If m_Mode = KAdd Or m_Mode = KEdit Then
        'FillListBoxesActiveAssignFilter
    'Else
        FillEmpListActiveFilterOnly
    'End If
    
End Sub

Private Sub opActiveOnly_Click()
'
    'If m_Mode = KAdd Or m_Mode = KEdit Then
        'FillListBoxesActiveAssignFilter
    'Else
        FillEmpListActiveFilterOnly
    'End If
    
End Sub

Private Sub opAssignedAll_Click()
'
    If m_Mode = KAdd Or m_Mode = KEdit Then
        FillListBoxesActiveAssignFilter
    Else
        FillEmpListActiveFilterOnly
    End If
    
End Sub

Private Sub opUnassigned_Click()
'
    If m_Mode = KAdd Or m_Mode = KEdit Then
        FillListBoxesActiveAssignFilter
    Else
        FillEmpListActiveFilterOnly
    End If
    
End Sub

Public Sub FillEmpListActiveFilterOnly()
'uses Active option button filter only

Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim sTemp As String

On Error GoTo FILLCUSTOMERLIST_ERROR
    
LVEmpSource.listItems.Clear

Set m_colSourceId = Nothing
Set m_colSourceId = New Collection

If m_TempEmployeeRecSet.EOF And m_TempEmployeeRecSet.BOF Then Exit Sub

Screen.MousePointer = vbHourglass

m_TempEmployeeRecSet.MoveFirst

With LVEmpSource
    
    Do While Not m_TempEmployeeRecSet.EOF
        
        '
        ' fill list box
        '
        
        If opActiveOnly.Value Then
        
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

    Loop

End With

Screen.MousePointer = vbDefault

Exit Sub

FILLCUSTOMERLIST_ERROR:

    Screen.MousePointer = vbDefault
    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|FillEmpListActiveFilterOnly"
    
End Sub
Public Sub FillListBoxesActiveAssignFilter()
'uses both Assign and Active option button filters.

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

LVEmpSource.listItems.Clear
LVEmpTarget.listItems.Clear
m_TempEmployeeRecSet.MoveLast
m_TempEmployeeRecSet.MoveFirst
i = 1
    
Select Case opAssignedAll.Value

    Case True

        Do While Not m_TempEmployeeRecSet.EOF
            NameStr = Trim(m_TempEmployeeRecSet!Lastname) + "," + Trim(m_TempEmployeeRecSet!FirstName)
            
            Select Case opActiveOnly.Value
            
                Case True 'Active only
                
                    If Not m_TempEmployeeRecSet!Inactive Then
        
                        If Trim(m_TempEmployeeRecSet!Dept_ID) = Trim(m_recSet!Dept_ID) Then
                            Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                            sTemp = Trim(m_TempEmployeeRecSet!id)
                            m_colSourceId.Add sTemp
                            
                        Else
                            Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                            sTemp = Trim(m_TempEmployeeRecSet!id)
                            m_colSourceId.Add sTemp
                            
                        End If
                        
                    End If
                                            
                Case False 'all
                    
                    If Trim(m_TempEmployeeRecSet!Dept_ID) = Trim(m_recSet!Dept_ID) Then
                        Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                        sTemp = Trim(m_TempEmployeeRecSet!id)
                        m_colSourceId.Add sTemp
                        
                    Else
                        Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                        sTemp = Trim(m_TempEmployeeRecSet!id)
                        m_colSourceId.Add sTemp
                        
                    End If
                    
            End Select
                                
            m_TempEmployeeRecSet.MoveNext
            i = i + 1
        Loop
        
    Case False
    
        Do While Not m_TempEmployeeRecSet.EOF
            NameStr = Trim(m_TempEmployeeRecSet!Lastname) + "," + Trim(m_TempEmployeeRecSet!FirstName)
            
            Select Case opActiveOnly.Value
            
                Case True
                
                    If Not m_TempEmployeeRecSet!Inactive Then
                
                        If Trim(m_TempEmployeeRecSet!Dept_ID) = Trim(m_recSet!Dept_ID) Then
                            Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                            sTemp = Trim(m_TempEmployeeRecSet!id)
                            m_colSourceId.Add sTemp
                            
                        ElseIf IsNull(m_TempEmployeeRecSet!Dept_ID) Then  '@@
                            Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                            tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                            tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                            sTemp = Trim(m_TempEmployeeRecSet!id)
                            m_colSourceId.Add sTemp
                            
                        End If
                        
                    End If
                    
                Case False
                
                     If Trim(m_TempEmployeeRecSet!Dept_ID) = Trim(m_recSet!Dept_ID) Then
                        Set tempitem = LVEmpTarget.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                        sTemp = Trim(m_TempEmployeeRecSet!id)
                        m_colSourceId.Add sTemp
                        
                    ElseIf IsNull(m_TempEmployeeRecSet!Dept_ID) Then  '@@
                        Set tempitem = LVEmpSource.listItems.Add(, , NameStr)
                        tempitem.SubItems(1) = m_TempEmployeeRecSet!badge
                        tempitem.Tag = Trim(m_TempEmployeeRecSet!id)
                        sTemp = Trim(m_TempEmployeeRecSet!id)
                        m_colSourceId.Add sTemp
                        
                    End If
                   
            End Select
            
            m_TempEmployeeRecSet.MoveNext
            i = i + 1
        Loop

End Select
         
End Sub
Public Sub FillComboBoxes()

Dim objComboBox As ComboBox
Dim i As Integer

On Error GoTo FillComboBoxes_ERROR:
    
    For Each objComboBox In colComboBox
        objComboBox.Clear
    Next
    
    If Not (m_ScheduleRecSet.EOF And m_ScheduleRecSet.BOF) Then
    
        m_ScheduleRecSet.MoveFirst
        i = 0
        
        Do While Not m_ScheduleRecSet.EOF
            cboSchedule.AddItem Trim(m_ScheduleRecSet!Description)
            cboSchedule.ItemData(i) = Trim(m_ScheduleRecSet!id)
            m_ScheduleRecSet.MoveNext
            i = i + 1
        Loop
        
    End If

Exit Sub

FillComboBoxes_ERROR:
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucScheduleMover|FillComboBoxes"
    
End Sub


Public Sub SetTextBoxes()

On Error GoTo LocalErr

    With m_recSet
        
        txtDescription = Trim(!Description)
        txtID = !id
        txtStartdate = Format(!StartDate, "mm/dd/yyyy")
        
        If IsNull(!EndDate) Then
            txtStopdate = ""
            chkOnGoing = 1
        Else
            chkOnGoing = 0
            txtStopdate = Format(!EndDate, "mm/dd/yyyy")
        End If
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|SetTextBoxes"

End Sub
Public Sub SetComboBoxes()

Dim i As Integer

On Error GoTo LocalErr
    
    cboSchedule.ListIndex = -1
    
    If Not (m_ScheduleRecSet.EOF And m_ScheduleRecSet.BOF) Then
    
        m_ScheduleRecSet.MoveFirst
        i = 0
        
        Do While Not m_ScheduleRecSet.EOF
    
            If Trim(m_ScheduleRecSet!id) = Trim(m_recSet!ScheduleID) Then
                cboSchedule.ListIndex = i
                Exit Do
            ElseIf Trim(IsNull(m_recSet!ScheduleID)) Then
                cboSchedule.ListIndex = -1
                Exit Do
            End If
        
            m_ScheduleRecSet.MoveNext
            i = i + 1

        Loop
    
    End If

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|SetComboBoxes"

End Sub


Public Sub SaveTextBoxes()

On Error GoTo LocalErr

    With m_recSet
    
        !Description = Trim(txtDescription)
        !id = txtID
        !StartDate = Format(Trim(txtStartdate), "yyyy/dd/mm")
        
        If chkOnGoing = 0 Then
            !EndDate = Format(Trim(txtStopdate), "yyyy/dd/mm")
        Else
            !EndDate = Null
        End If
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|SaveTextBoxes"

End Sub
Public Sub SaveComboBoxes()

On Error GoTo LocalErr

    If cboSchedule.ListIndex <> -1 Then
        m_ScheduleRecSet.MoveFirst
        m_ScheduleRecSet.Move cboSchedule.ListIndex
        m_recSet!ScheduleID = Trim(m_ScheduleRecSet!id)
    Else
        m_recSet!ScheduleID = Null
    End If

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|SaveComboBoxes"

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
    
    sSql = "delete from " & gApp.Database.Identifier & "ScheduleMover_Employee_Map where "
    sSql = sSql & "schedulemoverid= '" + Trim(m_recSet!id) + "'"
    
    gApp.Database.ADOConnection.Execute sSql
    
    '
    ' Send inserts to the database
    '
    For Each tempitem In LVEmpTarget.listItems
            
        sSql = "Insert into " & gApp.Database.Identifier & "ScheduleMover_Employee_Map "
        sSql = sSql & "Values('" & Trim(m_recSet!id) & "','" & Trim(tempitem.SubItems(1)) & "')"
        'sSql = sSql & "Values('" & Trim(m_recSet!ID) & "','" & Trim(tempitem.Tag) & "')"
        
        gApp.Database.ADOConnection.Execute sSql
            
    Next tempitem
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|SaveListItems"
            
End Sub
Public Function DataValidation() As Boolean

On Error GoTo DataValidation_ERROR
    
    If txtDescription.Text = "" Then
        MsgBox ("A Description is required before saving.")
        txtDescription.SetFocus
        DataValidation = False
        Exit Function
    End If

    If txtStartdate.Text = "" Then
        MsgBox ("A Start Date is required before saving.")
        txtStartdate.SetFocus
        DataValidation = False
        Exit Function
    End If
    
    If chkOnGoing = 0 And txtStopdate.Text = "" Then
        MsgBox ("A End Date is required before saving if the On-Going End Date is checked.")
        txtStopdate.SetFocus
        DataValidation = False
        Exit Function
    End If
        
    If cboSchedule.ListIndex = -1 Then
        MsgBox ("Please choose a Schedule before saving.")
        cboSchedule.SetFocus
        DataValidation = False
        Exit Function
    End If
    
    DataValidation = True

Exit Function

DataValidation_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucScheduleMover|DataValidation"
    
End Function

Public Sub ClearScreen()

Dim objTextBox As TextBox
Dim objComboBox As ComboBox

On Error GoTo LocalErr

    For Each objTextBox In colTextBox
        objTextBox.Text = ""
    Next
            
    For Each objComboBox In colComboBox
        objComboBox.ListIndex = -1
    Next

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|ClearScreen"

End Sub


Public Function SetEmployeeRecSetTobadge(badge As String) As Boolean

On Error GoTo SetEmployeeRecSetTobadge_ERROR

'
' @@add alias find code
'

    If Not (m_EmployeeRecSet.EOF And m_EmployeeRecSet.BOF) Then

        m_EmployeeRecSet.MoveFirst
        m_EmployeeRecSet.Find "badge='" + Trim(badge) + "'", 0, adSearchForward, 0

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

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|PopComboBoxTwoFields"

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

    gApp.ErrorHandler.HandleError Err.Number, _
    Err.Description, "ucScheduleMover|PopComboBoxOneField"

End Function

Private Sub txtDescription_Change()

    lblDeptDesc = Trim(txtDescription)

End Sub

Private Sub txtDescription_GotFocus()

    txtDescription.SelStart = 0
    txtDescription.SelLength = Len(Trim(txtDescription.Text))
    
End Sub

Public Property Let ScheduleMoverRecSet(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue
    
End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue
    
End Property
Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

    Set m_ScheduleRecSet = vNewValue
    
End Property


