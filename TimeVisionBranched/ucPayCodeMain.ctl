VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ucPayCodeMain 
   ClientHeight    =   9450
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11400
   ScaleHeight     =   9450
   ScaleWidth      =   11400
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   120
      TabIndex        =   32
      Top             =   0
      Width           =   8175
      _LayoutVersion  =   1
      _ExtentX        =   14420
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucPayCodeMain.ctx":0000
   End
   Begin VB.Frame Frame3 
      Height          =   1095
      Left            =   8280
      TabIndex        =   20
      Top             =   4680
      Visible         =   0   'False
      Width           =   2055
      Begin VB.CheckBox chkDTPaycode 
         Caption         =   "Double Time Paycode"
         Height          =   375
         Left            =   360
         TabIndex        =   22
         Top             =   600
         Width           =   1455
      End
      Begin VB.CheckBox chkOTPaycode 
         Caption         =   "Overtime Paycode"
         Height          =   375
         Left            =   360
         TabIndex        =   21
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frPayCode 
      Height          =   6015
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   8055
      Begin VB.CheckBox ckHideInTotal 
         Height          =   255
         Left            =   3000
         TabIndex        =   39
         Top             =   4680
         Width           =   255
      End
      Begin VB.CheckBox chkVerifyflma 
         Height          =   255
         Left            =   3000
         TabIndex        =   36
         Top             =   4320
         Width           =   255
      End
      Begin VB.CheckBox chkFLMA 
         Height          =   255
         Left            =   3000
         TabIndex        =   35
         Top             =   3960
         Width           =   255
      End
      Begin VB.CheckBox chWebAccess 
         Height          =   375
         Left            =   3000
         TabIndex        =   33
         Top             =   3480
         Width           =   255
      End
      Begin VB.Frame Frame6 
         Height          =   855
         Left            =   3480
         TabIndex        =   29
         Top             =   3600
         Width           =   1935
         Begin VB.OptionButton optNonWorked 
            Caption         =   "Non-Worked"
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
            TabIndex        =   31
            Top             =   480
            Width           =   1455
         End
         Begin VB.OptionButton optWorked 
            Caption         =   "Worked"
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
            TabIndex        =   30
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame5 
         Height          =   855
         Left            =   5520
         TabIndex        =   26
         Top             =   3600
         Width           =   1935
         Begin VB.OptionButton optNonOvertime 
            Caption         =   "Non-Overtime"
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
            TabIndex        =   28
            Top             =   480
            Width           =   1575
         End
         Begin VB.OptionButton optOvertime 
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
            Height          =   255
            Left            =   240
            TabIndex        =   27
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frame4 
         Height          =   855
         Left            =   6240
         TabIndex        =   23
         Top             =   1560
         Width           =   1455
         Begin VB.OptionButton optInDirect 
            Caption         =   "InDirect"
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
            Left            =   240
            TabIndex        =   25
            Top             =   480
            Width           =   975
         End
         Begin VB.OptionButton optDirect 
            Caption         =   "Direct"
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
            TabIndex        =   24
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.CheckBox chOTSplit 
         Height          =   375
         Left            =   3000
         TabIndex        =   18
         Top             =   3120
         Width           =   255
      End
      Begin VB.Frame Frame2 
         Caption         =   "Decrements"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   3600
         TabIndex        =   13
         Top             =   1440
         Width           =   2415
         Begin VB.CheckBox chDecPPL 
            Height          =   255
            Left            =   2010
            TabIndex        =   43
            Top             =   1440
            Width           =   255
         End
         Begin VB.CheckBox chDecSick 
            Height          =   255
            Left            =   2040
            TabIndex        =   41
            Top             =   1080
            Width           =   255
         End
         Begin VB.CheckBox chkDecUPTO 
            Height          =   255
            Left            =   2040
            TabIndex        =   15
            Top             =   720
            Width           =   255
         End
         Begin VB.CheckBox chkDecPTO 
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
            Left            =   2040
            TabIndex        =   14
            Top             =   360
            Width           =   255
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   240
            Index           =   21
            Left            =   1560
            TabIndex        =   44
            Top             =   1440
            Width           =   420
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   240
            Index           =   11
            Left            =   1560
            TabIndex        =   42
            Top             =   1080
            Width           =   435
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Unscheduled PTO:"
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
            Index           =   10
            Left            =   285
            TabIndex        =   17
            Top             =   720
            Width           =   1710
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   240
            Index           =   9
            Left            =   1485
            TabIndex        =   16
            Top             =   360
            Width           =   465
         End
      End
      Begin VB.CheckBox chkCountTowardsOT 
         Height          =   375
         Left            =   3000
         TabIndex        =   5
         Top             =   2160
         Width           =   255
      End
      Begin VB.CheckBox ChInactive 
         Height          =   255
         Left            =   3000
         TabIndex        =   3
         Top             =   1440
         Width           =   375
      End
      Begin VB.CheckBox ChAtt 
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   1800
         Width           =   375
      End
      Begin MSMask.MaskEdBox txtItem 
         Height          =   375
         Index           =   0
         Left            =   3000
         TabIndex        =   2
         Top             =   960
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   50
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtItem 
         Height          =   375
         Index           =   1
         Left            =   3000
         TabIndex        =   1
         Top             =   360
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   8
         PromptChar      =   "#"
      End
      Begin MSMask.MaskEdBox txtItem 
         Height          =   375
         Index           =   2
         Left            =   3000
         TabIndex        =   6
         Top             =   2640
         Width           =   255
         _ExtentX        =   450
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   1
         Mask            =   "9"
         PromptChar      =   "#"
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hide in Timecard Total:"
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
         Index           =   16
         Left            =   810
         TabIndex        =   40
         Top             =   4680
         Width           =   2100
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "FMLA:"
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
         Left            =   2280
         TabIndex        =   38
         Top             =   3960
         Width           =   570
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Verify FMLA:"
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
         Index           =   14
         Left            =   1755
         TabIndex        =   37
         Top             =   4320
         Width           =   1125
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Allow Employee Web Access:"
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
         Left            =   120
         TabIndex        =   34
         Top             =   3480
         Width           =   2775
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Split for Overtime:"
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
         TabIndex        =   19
         Top             =   3150
         Width           =   2535
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Count Towards Overtime:"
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
         Index           =   8
         Left            =   360
         TabIndex        =   12
         Top             =   2205
         Width           =   2535
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Increments:"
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
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   2640
         Width           =   2775
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Inactive:"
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
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   1440
         Width           =   2775
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Allow Attendance Officer to Set:"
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
         Left            =   120
         TabIndex        =   9
         Top             =   1800
         Width           =   2775
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Pay Code ID:"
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
         TabIndex        =   8
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Pay Code Description:"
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
         TabIndex        =   7
         Top             =   960
         Width           =   2655
      End
   End
End
Attribute VB_Name = "ucPayCodeMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_recSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private m_ScreenUpdateInProcess As Boolean
Private m_lbStatus As Control
Private m_pbStatus As Control

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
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
        
            CommitUpdate
            frmMain.SetFocus
            
        Case 8
        
            CancelUpdate
            frmMain.SetFocus
            
        Case 9
        
            DeleteRecord
            
        Case 10
        
            FindRecord

        Case 0 'SyncData. tkr
        
            RunIntelliSync

    End Select
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayCodeMain|ACBCustMain|Click"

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

Public Sub StartProc()

    SetEditMode KOff
    
End Sub

Public Sub FillScreenwithCurrentRecord()

On Error GoTo FillScreenwithCurrentRecord_ERROR

    
    With m_recSet
        If Not (.EOF And .BOF) Then
            
            txtItem(0).Text = Trim(.Fields("description"))
            txtItem(1).Text = Trim(.Fields("paycode"))
            txtItem(2).Text = Trim(.Fields("paycode_increment"))
            
            If .Fields("allowattoff") Then
                ChAtt.Value = 1
            Else
                ChAtt.Value = 0
            End If
            
            If .Fields("Inactive") Then
                ChInactive.Value = 1
            Else
                ChInactive.Value = 0
            End If
                        
            If .Fields("Count_Towards_Overtime") Then
                chkCountTowardsOT = Checked
            Else
                chkCountTowardsOT = Unchecked
            End If
            
            If .Fields("OT_Paycode") Then
                chkOTPaycode = Checked
                chkDTPaycode.Enabled = False
            Else
                chkOTPaycode = Unchecked
                chkDTPaycode.Enabled = True
            End If
            
            If .Fields("DT_Paycode") Then
                chkDTPaycode = Checked
                chkOTPaycode.Enabled = False
            Else
                chkDTPaycode = Unchecked
                chkOTPaycode.Enabled = True
            End If
            
            If .Fields("DecFromPTO") Then
                chkDecPTO.Value = 1
            Else
                chkDecPTO.Value = 0
            End If
            
            If .Fields("DecFromUPTO") Then
                chkDecUPTO.Value = 1
            Else
                chkDecUPTO.Value = 0
            End If
            
            If .Fields("DecFromSick") Then
                chDecSick.Value = 1
            Else
                chDecSick.Value = 0
            End If
            
            If .Fields("DecFromPPL") Then
                chDecPPL.Value = 1
            Else
                chDecPPL.Value = 0
            End If

                        
            If .Fields("OTSplit") Then
                chOTSplit.Value = 1
            Else
                chOTSplit.Value = 0
            End If
            
            If !FMLA = 1 Then
                chkFLMA.Value = 1
            Else
                chkFLMA.Value = 0
            End If
            
            If !verify_FMLA = 1 Then
                chkVerifyflma.Value = 1
            Else
                chkVerifyflma.Value = 0
            End If

            If .Fields("direct") Then
                optDirect.Value = 1
            Else
                optInDirect.Value = 0
            End If

            If .Fields("overtime") Then
                optOvertime.Value = 1
            Else
                optNonOvertime.Value = 0
            End If
            
            If .Fields("worked") Then
                optWorked.Value = 1
            Else
                optNonWorked.Value = 0
            End If
            
            If .Fields("employee_web_access") Then
                chWebAccess.Value = 1
            Else
                chWebAccess.Value = 0
            End If
            
            If !HideInTotal = 1 Then
                ckHideInTotal.Value = 1
            Else
                ckHideInTotal.Value = 0
            End If
            

        Else
            
            txtItem(0).Text = ""
            txtItem(1).Text = "   "
            txtItem(2).Text = "0"
            ChAtt.Value = 0
            ChInactive.Value = 0
            chOTSplit.Value = 0
            chkOTPaycode.Value = Unchecked
            chkDTPaycode.Value = Unchecked
            chkCountTowardsOT = Unchecked
            chkDecPTO.Value = 0
            chkDecUPTO.Value = 0
            optDirect.Value = 0
            optInDirect.Value = 0
            optOvertime.Value = 0
            optNonOvertime.Value = 0
            optWorked.Value = 0
            optNonWorked.Value = 0
            
        End If
        
    End With
    
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:
Dim i As Integer

    If err = 40009 Then
        For i = 0 To 1
            txtItem(i).Text = ""
        Next i
        
    Else
    
        gApp.ErrorHandler.HandleError _
        err.Number, err.Description, "ucPayCodeMain|FillScreenwithCurrentRecord"
        
    End If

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
            
    EnableDisableButtons
    
End Sub

Public Sub AddNewRecord()

On Error GoTo ADDNEWRECORD_ERROR
'
'   Set buttons to edit mode
'
    SetEditMode KAdd
    
'
'   Set record to add mode
'
    m_recSet.AddNew
    
    txtItem(0).Text = ""
    txtItem(1).Text = ""
    txtItem(2).Text = "#"
    
    ChAtt.Value = 1
    ChInactive.Value = 0
    chkOTPaycode.Value = Unchecked
    chkDTPaycode.Value = Unchecked
    chkCountTowardsOT = Unchecked
    chkDecPTO.Value = 0
    chkDecUPTO.Value = 0
    chWebAccess.Value = 0
    
    If txtItem(1).Visible Then
        txtItem(1).SetFocus 'Set PayCode ID to be the first item with focus. tkr
    End If
        
Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayCodeMain|AddNewRecord"
    End If
          
End Sub

Public Sub CommitUpdate()

On Error GoTo LocalErr:

    With m_recSet
    
        .Fields("description") = Trim(txtItem(0).Text)
        .Fields("paycode") = Trim(txtItem(1).Text)
        .Fields("allowattoff") = ChAtt.Value
        .Fields("Inactive") = ChInactive.Value
        .Fields("paycode_increment") = IIf(Trim(txtItem(2).Text) = "", 0, Trim((txtItem(2).Text)))
        .Fields("count_towards_overtime") = chkCountTowardsOT
        .Fields("OT_Paycode") = chkOTPaycode
        .Fields("DT_Paycode") = chkDTPaycode
        .Fields("DecFromPTO") = chkDecPTO.Value
        .Fields("DecFromUPTO") = chkDecUPTO.Value
        .Fields("DecFromSick") = chDecSick.Value
        .Fields("DecFromPPL") = chDecPPL.Value
        .Fields("OTSplit") = chOTSplit.Value
        .Fields("direct") = optDirect.Value
        .Fields("overtime") = optOvertime.Value
        .Fields("worked") = optWorked.Value
        .Fields("employee_web_access") = chWebAccess.Value
        .Fields("FMLA") = chkFLMA.Value
        .Fields("verify_FMLA") = chkVerifyflma.Value
        !HideInTotal = ckHideInTotal.Value


        .Update
        
        If m_Mode = KAdd Then
            .MoveLast
        End If
        
    End With
    
    
    SetEditMode False
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayCodeMain|CommitUpdate"
    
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
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayCodeMain|CancelUpdate"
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
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayCodeMain|EditRecord"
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
       gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayCodeMain|InitScreen"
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
    
    ACBCustMain.Tools(0).Enabled = gApp.IsIntellisyncPresent 'Intellisync button
  
    If gApp.UserObject.PayCode = 1 Then 'Read Only
    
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
            ACBCustMain.Tools(10).Enabled = True
            ACBCustMain.Tools(0).Enabled = False
        Else
            'No Records present- Empty Record Set
            For i = 1 To 10
                ACBCustMain.Tools(i).Enabled = False
            Next i
            ACBCustMain.Tools(0).Enabled = False
        End If
                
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
                For i = 9 To 10
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = False
            Else
                'Non-Edit mode
                For i = 1 To 6
                    ACBCustMain.Tools(i).Enabled = True
                Next i
                For i = 7 To 8
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                For i = 9 To 10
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
                For i = 9 To 10
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = False
            Else
                'Non-Edit mode
                ACBCustMain.Tools(1).Enabled = True
                For i = 2 To 10
                    ACBCustMain.Tools(i).Enabled = False
                Next i
                ACBCustMain.Tools(0).Enabled = False
            End If

        End If
        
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


Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to pay codes?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue

End Property

Public Sub FindRecord()
Dim headersColl As Collection
Dim positionsColl As Collection

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "Pay Code Description"
    headersColl.Add "Pay Code ID"
    
    positionsColl.Add 0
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


Private Sub chkDTPaycode_Click()

    If chkDTPaycode = Checked Then
        chkOTPaycode.Enabled = False
    Else
        chkOTPaycode.Enabled = True
    End If
    
End Sub

Private Sub chkOTPaycode_Click()

    If chkOTPaycode = Checked Then
        chkDTPaycode.Enabled = False
    Else
        chkDTPaycode.Enabled = True
    End If
    
End Sub


Public Function RunIntelliSync()
Dim IntelliSync As Object
Dim frmSyncEmployee As Form

On Error GoTo RunIntelliSync_ERROR

    Set IntelliSync = gApp.IntelliSync
    
    IntelliSync.ADOConnection = gApp.Database.ADOConnection
    IntelliSync.DBName = gApp.Database.DBName
    IntelliSync.PayCodeRecSet = m_recSet
    IntelliSync.Sync_Paycodes_Data
    
    FillScreenwithCurrentRecord
    Me.EnableDisableButtons
    
    m_pbStatus.Value = 3
    m_lbStatus.Caption = "Idle"

    Screen.MousePointer = 0
    m_pbStatus.Value = 0
    
    Exit Function
    
RunIntelliSync_ERROR:

    gApp.ErrorHandler.HandleError err, Error, "RunIntelliSync|DeptMain"

End Function

