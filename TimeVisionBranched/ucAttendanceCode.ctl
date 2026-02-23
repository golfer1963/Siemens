VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ucAttendCode 
   ClientHeight    =   6945
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10725
   ScaleHeight     =   6945
   ScaleWidth      =   10725
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   6255
      _LayoutVersion  =   1
      _ExtentX        =   11033
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucAttendanceCode.ctx":0000
   End
   Begin VB.Frame frmAttend 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6012
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   9015
      Begin VB.CheckBox ckEarlyCode 
         Height          =   255
         Left            =   3120
         TabIndex        =   37
         Top             =   2160
         Width           =   255
      End
      Begin VB.CheckBox ckLateCode 
         Height          =   255
         Left            =   3120
         TabIndex        =   35
         Top             =   1920
         Width           =   255
      End
      Begin VB.CheckBox ckAbsentCode 
         Height          =   255
         Left            =   3120
         TabIndex        =   33
         Top             =   1680
         Width           =   255
      End
      Begin VB.CheckBox ckHideInTotal 
         Height          =   255
         Left            =   8040
         TabIndex        =   30
         Top             =   1560
         Width           =   255
      End
      Begin VB.CheckBox ckConductcode 
         Height          =   255
         Left            =   8040
         TabIndex        =   29
         Top             =   1200
         Width           =   255
      End
      Begin VB.CheckBox chkFLMA 
         Height          =   255
         Left            =   8040
         TabIndex        =   26
         Top             =   480
         Width           =   255
      End
      Begin VB.CheckBox chkVerifyflma 
         Height          =   255
         Left            =   8040
         TabIndex        =   25
         Top             =   840
         Width           =   255
      End
      Begin VB.TextBox txtAttendCodeId 
         Height          =   375
         Left            =   8160
         TabIndex        =   24
         Top             =   4680
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Frame Frame1 
         Caption         =   "Auto set from Schedule Information"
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
         Left            =   360
         TabIndex        =   7
         Top             =   2520
         Width           =   7575
         Begin VB.Frame Frame3 
            Height          =   2655
            Left            =   4800
            TabIndex        =   11
            Top             =   360
            Width           =   2535
            Begin VB.Frame Frame5 
               Height          =   1815
               Left            =   120
               TabIndex        =   19
               Top             =   720
               Width           =   2295
               Begin VB.OptionButton optLateClockInPaidTime 
                  Caption         =   "Use Paid Time"
                  Height          =   195
                  Left            =   360
                  TabIndex        =   21
                  Top             =   600
                  Width           =   1695
               End
               Begin VB.OptionButton optLateClockInActualTime 
                  Caption         =   "Use Actual Time"
                  Height          =   255
                  Left            =   360
                  TabIndex        =   20
                  Top             =   240
                  Width           =   1815
               End
               Begin MSMask.MaskEdBox mskLateClockInMinutes 
                  Height          =   375
                  Left            =   1320
                  TabIndex        =   23
                  Top             =   1200
                  Width           =   615
                  _ExtentX        =   1085
                  _ExtentY        =   661
                  _Version        =   393216
                  MaxLength       =   5
                  Mask            =   "##:##"
                  PromptChar      =   "#"
               End
               Begin VB.Label lbCustsetup 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  Caption         =   "Minutes:"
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
                  Left            =   360
                  TabIndex        =   22
                  Top             =   1200
                  Width           =   735
               End
            End
            Begin VB.CheckBox chkLateClockIn 
               Caption         =   "Late Clock In"
               Height          =   255
               Left            =   480
               TabIndex        =   13
               Top             =   360
               Width           =   1455
            End
         End
         Begin VB.Frame Frame2 
            Height          =   2655
            Left            =   2040
            TabIndex        =   10
            Top             =   360
            Width           =   2535
            Begin VB.Frame Frame4 
               Height          =   1815
               Left            =   120
               TabIndex        =   14
               Top             =   720
               Width           =   2295
               Begin VB.OptionButton optEarlyClockOutActualTime 
                  Caption         =   "Use Actual Time"
                  Height          =   255
                  Left            =   360
                  TabIndex        =   16
                  Top             =   240
                  Width           =   1695
               End
               Begin VB.OptionButton optEarlyClockOutPaidTime 
                  Caption         =   "Use Paid Time"
                  Height          =   255
                  Left            =   360
                  TabIndex        =   15
                  Top             =   600
                  Width           =   1575
               End
               Begin MSMask.MaskEdBox mskEarlyClockOutMinutes 
                  Height          =   375
                  Left            =   1320
                  TabIndex        =   17
                  Top             =   1200
                  Width           =   615
                  _ExtentX        =   1085
                  _ExtentY        =   661
                  _Version        =   393216
                  MaxLength       =   5
                  Mask            =   "##:##"
                  PromptChar      =   "#"
               End
               Begin VB.Label lbCustsetup 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  Caption         =   "Minutes:"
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
                  Left            =   360
                  TabIndex        =   18
                  Top             =   1200
                  Width           =   735
               End
            End
            Begin VB.CheckBox chkEarlyClockOut 
               Caption         =   "Early Clock Out"
               Height          =   255
               Left            =   360
               TabIndex        =   12
               Top             =   360
               Width           =   1695
            End
         End
         Begin VB.CheckBox chkAbsent 
            Caption         =   "Absent"
            Height          =   255
            Left            =   480
            TabIndex        =   8
            Top             =   720
            Width           =   1335
         End
      End
      Begin MSMask.MaskEdBox mskPoints 
         Height          =   372
         Left            =   3120
         TabIndex        =   1
         Top             =   960
         Width           =   492
         _ExtentX        =   873
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   4
         Mask            =   "##.#"
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkDefaultCode 
         Height          =   255
         Left            =   3120
         TabIndex        =   2
         Top             =   1440
         Width           =   255
      End
      Begin VB.TextBox txtDescription 
         Height          =   375
         Left            =   3120
         MaxLength       =   50
         TabIndex        =   0
         Top             =   480
         Width           =   3732
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Early Leave Code:"
         Height          =   192
         Index           =   11
         Left            =   1728
         TabIndex        =   38
         Top             =   2160
         Width           =   1332
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Late Code:"
         Height          =   192
         Index           =   10
         Left            =   2280
         TabIndex        =   36
         Top             =   1920
         Width           =   780
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Absent Code:"
         Height          =   192
         Index           =   9
         Left            =   2088
         TabIndex        =   34
         Top             =   1680
         Width           =   972
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Conduct Code:"
         Height          =   192
         Index           =   8
         Left            =   6912
         TabIndex        =   32
         Top             =   1200
         Width           =   1056
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hide in Timecard Total:"
         Height          =   192
         Index           =   7
         Left            =   6300
         TabIndex        =   31
         Top             =   1560
         Width           =   1680
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Verify FMLA:"
         Height          =   192
         Index           =   6
         Left            =   7020
         TabIndex        =   28
         Top             =   840
         Width           =   900
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "FMLA:"
         Height          =   192
         Index           =   5
         Left            =   7440
         TabIndex        =   27
         Top             =   480
         Width           =   456
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Default:"
         Height          =   192
         Index           =   2
         Left            =   2520
         TabIndex        =   6
         Top             =   1440
         Width           =   540
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Points:"
         Height          =   192
         Index           =   1
         Left            =   2436
         TabIndex        =   5
         Top             =   960
         Width           =   480
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Attendance Code Description:"
         Height          =   192
         Index           =   0
         Left            =   780
         TabIndex        =   4
         Top             =   480
         Width           =   2136
      End
   End
End
Attribute VB_Name = "ucAttendCode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_AttendCodeRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private m_ScreenUpdateInProcess As Boolean
Private m_lbStatus As Control
Private m_pbStatus As Control
Private colTextBox As Collection
Private colMaskEditBox As Collection
Private colCheckBox As Collection
Private colFrame As Collection
Private m_ID As Integer
Private m_Utility As cUtility

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_AttendCodeRecSet.EOF And m_AttendCodeRecSet.BOF) Then
        m_AttendCodeRecSet.MoveFirst
    End If
    
Exit Sub
        
SetToBookMark_ERROR:

End Sub


Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
    Select Case Tool.ID
    
        Case 1
        
            AddNewRecord
            
        Case 2
        
            EditRecord
            
        Case 3
        
            m_AttendCodeRecSet.MoveFirst

            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_AttendCodeRecSet.BOF Then
                m_AttendCodeRecSet.MovePrevious
            End If
            
            If m_AttendCodeRecSet.BOF Then
               m_AttendCodeRecSet.MoveFirst
            End If
            
            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_AttendCodeRecSet.EOF Then
                m_AttendCodeRecSet.MoveNext
            End If
            
            If m_AttendCodeRecSet.EOF Then
                m_AttendCodeRecSet.MoveLast
            End If

            FillScreenwithCurrentRecord
            
        Case 6
        
            m_AttendCodeRecSet.MoveLast

            FillScreenwithCurrentRecord
            
        Case 7
        
            CommitUpdate
            frmMain.SetFocus
            
        Case 8
        
            CancelUpdate
            frmMain.SetFocus
            
        Case 9
        
            DeleteRecord
            
        Case 0
        
            FindRecord

    End Select
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|ACBCustMain|Click"
    
End Sub

Public Sub FillScreenwithCurrentRecord()
Dim i As Integer

    On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    With m_AttendCodeRecSet
    
        If Not (.EOF And .BOF) Then
            
            SetTextBoxes
            SetCheckBoxes
            SetMaskedEditBoxes
            SetOptionButtons
            
        Else
                                    
        End If
        
    End With
        
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    If err = 40009 Then
    
        ClearScreen

    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendCode|FillScreenwithCurrentRecord"
    End If

    m_ScreenUpdateInProcess = False
      
End Sub

Public Sub SetEditMode(Mode As Integer)

Dim editMode As Boolean
Dim objFrame As Frame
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
    '
    ' Set buttons to edit mode
    '
    
    SetEditMode KAdd
    
    '
    ' Set record to add mode
    '
    
    m_AttendCodeRecSet.AddNew
    
    ClearScreen

    txtDescription.SetFocus
    
Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendCode|InitScreen"
    End If
          
End Sub


Public Sub CommitUpdate()

Dim i As Integer
Dim SaveRecord As Boolean

On Error GoTo CommitUpdate_ERROR

    SaveRecord = DataValidation()
    
    If SaveRecord = False Then
        Exit Sub
    End If

    If m_Mode = KAdd Then
        txtAttendCodeId = GetLastIdValue
    End If

    With m_AttendCodeRecSet
        
        SaveTextBoxes
        SaveCheckBoxes
        SaveOptionButtons
        SaveMaskedEditBoxes
        
        .Update
        
        CheckMutExclusiveFields
        
        i = .AbsolutePosition
        
        .Requery
        
        .Move i - 1
            
        If m_Mode = KAdd Then
            .MoveLast
        End If
    
    End With
    
    SetEditMode False
    
Exit Sub
CommitUpdate_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|CommitUpdate"
          
End Sub
Public Function DataValidation() As Boolean

    With m_AttendCodeRecSet
    
        If Left(mskPoints, 1) = "_" Then
            MsgBox ("Points is required before saving.")
            mskPoints.SetFocus
            mskPoints.SelStart = 0
            mskPoints.SelLength = Len(Trim(mskPoints.Text))
            DataValidation = False
            Exit Function
        End If
        
    End With

    DataValidation = True
    
End Function
Public Function GetLastIdValue() As Long

Dim strSQL As String
Dim RsAttendCodeId As ADODB.Recordset
Dim i As Integer
Dim temp As String

On Error GoTo GetLastIdValue_ERROR

Set RsAttendCodeId = New ADODB.Recordset

RsAttendCodeId.CursorLocation = adUseClient
RsAttendCodeId.CursorType = adOpenStatic
RsAttendCodeId.LockType = adLockReadOnly

strSQL = "Select max(id) from ATTENDANCECODE"

RsAttendCodeId.Open strSQL, gApp.Database.ADOConnection
temp = RsAttendCodeId.RecordCount

If Not (RsAttendCodeId.BOF = True And RsAttendCodeId.EOF = True) Then
    If IsNull(RsAttendCodeId.Fields(0)) Then
        GetLastIdValue = 1
    Else
        GetLastIdValue = RsAttendCodeId.Fields(0) + 1
    End If
End If

Exit Function
GetLastIdValue_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendCode|GetLastIdValue"
    
End Function


Public Sub CheckMutExclusiveFields()

    If chkDefaultCode = 1 Then
        ClearDefaultFields
    End If
    
    If chkAbsent = 1 Then
        ClearAbsentFields
    End If
    
    If chkEarlyClockOut = 1 Then
        ClearEarlyClockOutFields
    End If
    
    If chkLateClockIn = 1 Then
        ClearLateClockInFields
    End If

End Sub

Public Sub ClearDefaultFields()

Dim sSql As String

On Error GoTo ClearDefaultFields_ERROR

    sSql = "Update ATTENDANCECODE set defaultcode = 0"
            
    gApp.Database.ADOConnection.Execute sSql
    
    sSql = "Update ATTENDANCECODE set defaultcode = 1 "
    sSql = sSql & "where id = " & Trim(txtAttendCodeId) & ""
    
    gApp.Database.ADOConnection.Execute sSql

Exit Sub
ClearDefaultFields_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|ClearDefaultFields"

End Sub

Public Sub ClearAbsentFields()

Dim sSql As String

On Error GoTo ClearAbsentFields_ERROR

    sSql = "Update ATTENDANCECODE set absent = 0"
            
    gApp.Database.ADOConnection.Execute sSql

    sSql = "Update ATTENDANCECODE set absent = 1 "
    sSql = sSql & "where id = " & Trim(txtAttendCodeId) & ""
    
    gApp.Database.ADOConnection.Execute sSql

Exit Sub
ClearAbsentFields_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|ClearAbsentFields"
          
End Sub

Public Sub ClearLateClockInFields()

Dim sSql As String

On Error GoTo ClearLateClockInFields_ERROR

    sSql = "Update ATTENDANCECODE set lateclockin = 0"
            
    gApp.Database.ADOConnection.Execute sSql

    sSql = "Update ATTENDANCECODE set lateclockin = 1 "
    sSql = sSql & "where id = " & Trim(txtAttendCodeId) & ""
    
    gApp.Database.ADOConnection.Execute sSql

Exit Sub
ClearLateClockInFields_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|ClearLateClockInFields"

End Sub
Public Sub ClearEarlyClockOutFields()

Dim sSql As String

On Error GoTo ClearEarlyClockOutFields_ERROR

    sSql = "Update ATTENDANCECODE set earlyclockout = 0"
            
    gApp.Database.ADOConnection.Execute sSql

    sSql = "Update ATTENDANCECODE set earlyclockout = 1 "
    sSql = sSql & "where id = " & Trim(txtAttendCodeId) & ""
    
    gApp.Database.ADOConnection.Execute sSql

Exit Sub
ClearEarlyClockOutFields_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|ClearEarlyClockOutFields"

End Sub


Public Sub ClearDefaultFieldsX() 'not used

Dim i As Integer
Dim pos As Integer

On Error GoTo ClearDefaultFields_ERROR

    With m_AttendCodeRecSet
        
        If !defaultcode = 1 Then
            .MoveFirst
            i = 0
            Do While Not .EOF
                If Not m_ID = !ID Then
                    !defaultcode = 0
                Else
                    pos = i
                End If
                i = i + 1
                .MoveNext
            Loop
            .MoveFirst
            .Move pos
        End If
        
        If !Absent = 1 Then
            .MoveFirst
            i = 0
            Do While Not .EOF
                If Not m_ID = !ID Then
                    !Absent = 0
                Else
                    pos = i
                End If
                i = i + 1
                .MoveNext
            Loop
            .MoveFirst
            .Move pos
        End If
        
        If !LateclockIn = 1 Then
            .MoveFirst
            i = 0
            Do While Not .EOF
                If Not m_ID = !ID Then
                    !LateclockIn = 0
                Else
                    pos = i
                End If
                i = i + 1
                .MoveNext
            Loop
            .MoveFirst
            .Move pos
        End If
        
        If !EarlyclockOut = 1 Then
            .MoveFirst
            i = 0
            Do While Not .EOF
                If Not m_ID = !ID Then
                    !EarlyclockOut = 0
                Else
                    pos = i
                End If
                i = i + 1
                .MoveNext
            Loop
        End If
              
        .MovePrevious
        .Update
        .MoveFirst
        .Move pos
        
    End With
    
Exit Sub
ClearDefaultFields_ERROR:
    
    If err = 3021 Then
        Resume Next
    End If
        
    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendCode|ClearDefaultFields"
          
End Sub


Public Sub CancelUpdate()

    On Error GoTo CANCELUPDATE_ERROR

    
    m_AttendCodeRecSet.CancelUpdate
    SetEditMode False
    m_AttendCodeRecSet.Bookmark = m_CurrentBookmark
    FillScreenwithCurrentRecord
    
    Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendCode|CancelUpdate"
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
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendCode|EditRecord"
    End If

End Sub


Public Sub InitScreen()

On Error GoTo InitScreen_ERROR

    m_AttendCodeRecSet.MoveFirst
    FillScreenwithCurrentRecord
    
Exit Sub

InitScreen_ERROR:

    If err = 3021 Then
    
    Else
       gApp.ErrorHandler.HandleError err.Number, _
       err.Description, "ucAttendCode|InitScreen"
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
  
    If gApp.UserObject.AttendCode = 1 Then 'Read Only
    
        If Not (m_AttendCodeRecSet.EOF And m_AttendCodeRecSet.BOF) Then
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
                
    Else   ' Full Access!!!!!!
    
        If Not (m_AttendCodeRecSet.EOF And m_AttendCodeRecSet.BOF) Then 'Records are present
            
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
        
    End If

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
    
    m_AttendCodeRecSet.Delete
          
    '
    ' Move to next record
    '
    If m_AttendCodeRecSet.EOF = True Then
        m_AttendCodeRecSet.MoveLast
    Else
        m_AttendCodeRecSet.MoveNext
        If m_AttendCodeRecSet.EOF Then
            On Error Resume Next
            m_AttendCodeRecSet.MoveLast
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

    headersColl.Add "Description"
    headersColl.Add "Points"
    headersColl.Add "Default"
    headersColl.Add "Absent"
    headersColl.Add "Late Clock In"
    headersColl.Add "Early Clock Out"
    
    positionsColl.Add 1
    positionsColl.Add 2
    positionsColl.Add 3
    positionsColl.Add 4
    positionsColl.Add 5
    positionsColl.Add 6
    
    frmFind.SetValues headersColl, positionsColl, m_AttendCodeRecSet
            
    frmFind.Show 1
    Unload frmFind
    
    If frmFind.UserSet Then
        Me.FillScreenwithCurrentRecord
    End If
    
End Sub

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to cost centers?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub
Public Sub SetTextBoxes()

On Error GoTo LocalErr

    With m_AttendCodeRecSet
        
        txtAttendCodeId = Trim(!ID)
        txtDescription = Trim(!Description)
        mskPoints.Text = Format(!points, "00.0")
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendCode|SetTextBoxes"

End Sub


Public Sub SetOptionButtons()
    
On Error GoTo SetOptionButtons_ERROR

    With m_AttendCodeRecSet
    
        If !EarlyClockOutTimeMode = 1 Then
            optEarlyClockOutActualTime.Value = True
        Else
            optEarlyClockOutPaidTime.Value = True
        End If
    
        If !lateClockinTimeMode = 1 Then
            optLateClockInActualTime.Value = True
        Else
            optLateClockInPaidTime.Value = True
        End If
        
    End With

Exit Sub

SetOptionButtons_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendCode|SetOptionButtons"

End Sub


Public Sub SetMaskedEditBoxes()

On Error GoTo SetMaskedEditBoxes_ERROR

    With m_AttendCodeRecSet
        
        mskEarlyClockOutMinutes = Trim(m_Utility.ConvertMinutestoTime(!EarlyClockOutMinutes))
        mskLateClockInMinutes = Trim(m_Utility.ConvertMinutestoTime(!lateClockinMinutes))
        
    End With

Exit Sub

SetMaskedEditBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendCode|SetMaskedEditBoxes"

End Sub

Public Sub SetCheckBoxes()

    With m_AttendCodeRecSet
    
        If !defaultcode = 1 Then
            chkDefaultCode.Value = 1
        Else
            chkDefaultCode.Value = 0
        End If
        
        If !Absent = 1 Then
            chkAbsent.Value = 1
        Else
            chkAbsent.Value = 0
        End If
        
        If !LateclockIn = 1 Then
            chkLateClockIn.Value = 1
        Else
            chkLateClockIn.Value = 0
        End If
        
        If !EarlyclockOut = 1 Then
            chkEarlyClockOut.Value = 1
        Else
            chkEarlyClockOut.Value = 0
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
        
        If !conductCode = 1 Then
            ckConductcode.Value = 1
        Else
            ckConductcode.Value = 0
        End If
        
        If !HideInTotal = 1 Then
            ckHideInTotal.Value = 1
        Else
            ckHideInTotal.Value = 0
        End If
        
        ckLateCode.Value = !LateCode
        ckAbsentCode.Value = !AbsentCode
        ckEarlyCode.Value = !EarlyLeaveCode
        
    End With
    
End Sub

Public Sub SaveTextBoxes()

Dim tempPoints As String
Dim temp As String

On Error GoTo LocalErr

    With m_AttendCodeRecSet
    
        !ID = Trim(txtAttendCodeId)
        !Description = Trim(txtDescription)

        If Right(mskPoints, 1) = "_" Then
            temp = Mid(Trim(mskPoints), 1, 2)
            temp = temp & "0"
            !points = Format(temp, "##.0")
            mskPoints = Format(temp, "##.0")
        Else
            !points = Format(mskPoints, "##.0")
        End If
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucAttendCode|SaveTextBoxes"

End Sub

Public Sub SaveMaskedEditBoxes()

Dim tempPoints As String
Dim temp As String

On Error GoTo SaveMaskedEditBoxes_ERROR

    With m_AttendCodeRecSet
    
        !EarlyClockOutMinutes = m_Utility.ConvertTimetoMinutes(CStr(mskEarlyClockOutMinutes))
        !lateClockinMinutes = m_Utility.ConvertTimetoMinutes(CStr(mskLateClockInMinutes))
        
    End With

Exit Sub

SaveMaskedEditBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendCode|SaveTextBoxes"

End Sub

Public Sub SaveOptionButtons()

Dim tempPoints As String
Dim temp As String

On Error GoTo SaveOptionButtonsBoxes_ERROR

    With m_AttendCodeRecSet
    
        If optEarlyClockOutActualTime.Value = True Then
            !EarlyClockOutTimeMode = 1
        Else
            !EarlyClockOutTimeMode = 0
        End If

        If optLateClockInActualTime.Value = True Then
            !lateClockinTimeMode = 1
        Else
            !lateClockinTimeMode = 0
        End If

    End With

Exit Sub

SaveOptionButtonsBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendCode|SaveOptionButtonsBoxes"

End Sub

Public Sub SaveCheckBoxes()

    With m_AttendCodeRecSet
    
        If chkDefaultCode.Value = 1 Then
            !defaultcode = 1
        Else
            !defaultcode = 0
        End If
 
        If chkAbsent.Value = 1 Then
            !Absent = 1
        Else
            !Absent = 0
        End If
        
        If chkLateClockIn.Value = 1 Then
            !LateclockIn = 1
        Else
            !LateclockIn = 0
        End If
        
        If chkEarlyClockOut.Value = 1 Then
            !EarlyclockOut = 1
        Else
            !EarlyclockOut = 0
        End If
 
        If chkFLMA.Value = 1 Then
            !FMLA = 1
        Else
            !FMLA = 0
        End If
        
        If chkVerifyflma.Value = 1 Then
            !verify_FMLA = 1
        Else
            !verify_FMLA = 0
        End If
        
        !conductCode = ckConductcode.Value
        !HideInTotal = ckHideInTotal.Value
        !LateCode = ckLateCode.Value
        !AbsentCode = ckAbsentCode.Value
        !EarlyLeaveCode = ckEarlyCode.Value
        

    End With
    
End Sub

Public Sub ClearScreen()

Dim objTextBox As TextBox
Dim objMaskEditBox As MaskEdBox
Dim objCheckBox As CheckBox

On Error GoTo ClearScreen_ERROR
    
    For Each objTextBox In colTextBox
        objTextBox.Text = ""
    Next
        
    For Each objCheckBox In colCheckBox
        objCheckBox.Value = 0
    Next
    
    mskPoints = "__._"
    optEarlyClockOutActualTime.Value = True
    optLateClockInActualTime.Value = True
    mskEarlyClockOutMinutes = Trim(m_Utility.ConvertMinutestoTime(0))
    mskEarlyClockOutMinutes = Trim(m_Utility.ConvertMinutestoTime(0))

Exit Sub

ClearScreen_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendanceCode|ClearScreen"

End Sub


Public Sub StartProc()

    Set colFrame = New Collection
        colFrame.Add frmAttend

    Set colTextBox = New Collection
        colTextBox.Add txtDescription
                
    Set colCheckBox = New Collection
        colCheckBox.Add chkDefaultCode
        colCheckBox.Add chkAbsent
        colCheckBox.Add chkLateClockIn
        colCheckBox.Add chkEarlyClockOut
        
    SetEditMode KOff

    If Not (m_AttendCodeRecSet.BOF And m_AttendCodeRecSet.EOF) Then
    
        m_AttendCodeRecSet.MoveFirst
        FillScreenwithCurrentRecord
        
    End If

End Sub



Private Sub mskEarlyClockOutMinutes_Change()

Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskEarlyClockOutMinutes.Text
    
    st = mskEarlyClockOutMinutes.Text
    If Mid(mskEarlyClockOutMinutes.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskEarlyClockOutMinutes.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskEarlyClockOutMinutes.Text = st
            Beep
        End If
    End If

End Sub

Private Sub mskEarlyClockOutMinutes_GotFocus()

    mskEarlyClockOutMinutes.SelStart = 0
    mskEarlyClockOutMinutes.SelLength = Len(Trim(mskEarlyClockOutMinutes.Text))

End Sub
Private Sub msklateClockinMinutes_GotFocus()

    mskLateClockInMinutes.SelStart = 0
    mskLateClockInMinutes.SelLength = Len(Trim(mskLateClockInMinutes.Text))

End Sub

Private Sub mskLateClockInMinutes_Change()

Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    Debug.Print mskLateClockInMinutes.Text
    
    st = mskLateClockInMinutes.Text
    If Mid(mskLateClockInMinutes.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskLateClockInMinutes.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskLateClockInMinutes.Text = st
            Beep
        End If
    End If

End Sub

Private Sub mskPoints_GotFocus()

    mskPoints.SelStart = 0
    mskPoints.SelLength = Len(Trim(mskPoints.Text))
    
End Sub

Private Sub txtAttentCodeId_Change()

End Sub

Private Sub txtDescription_GotFocus()

    txtDescription.SelStart = 0
    txtDescription.SelLength = Len(Trim(txtDescription.Text))
    
End Sub

Public Property Let AttendCodeRecSet(ByVal vNewValue As Variant)

    Set m_AttendCodeRecSet = vNewValue

End Property

Private Sub UserControl_Initialize()

    Set m_Utility = New cUtility
    
End Sub
