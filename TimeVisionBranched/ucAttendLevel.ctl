VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ucAttendLevel 
   ClientHeight    =   7440
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11220
   ScaleHeight     =   7440
   ScaleWidth      =   11220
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
      Height          =   3015
      Left            =   0
      TabIndex        =   1
      Top             =   720
      Width           =   6975
      Begin VB.TextBox txtDescription 
         Height          =   375
         Left            =   3720
         MaxLength       =   30
         TabIndex        =   3
         Top             =   480
         Width           =   2895
      End
      Begin VB.TextBox txtAttendLevelId 
         Height          =   375
         Left            =   5520
         TabIndex        =   2
         Top             =   2040
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSMask.MaskEdBox mskLowerPointBound 
         Height          =   330
         Left            =   3720
         TabIndex        =   5
         Top             =   1200
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   4
         Mask            =   "##.#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskUpperPointBound 
         Height          =   330
         Left            =   3720
         TabIndex        =   6
         Top             =   1680
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   4
         Mask            =   "##.#"
         PromptChar      =   "_"
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Lower Point Bound:"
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
         Left            =   1680
         TabIndex        =   8
         Top             =   1200
         Width           =   1710
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Upper Point Bound:"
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
         Left            =   1680
         TabIndex        =   7
         Top             =   1680
         Width           =   1740
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Attendance Point Level Description:"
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
         TabIndex        =   4
         Top             =   480
         Width           =   3165
      End
   End
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7095
      _LayoutVersion  =   1
      _ExtentX        =   12515
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucAttendLevel.ctx":0000
   End
End
Attribute VB_Name = "ucAttendLevel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_AttendLevelRecSet As ADODB.Recordset
Private m_AttendCodeRecSet As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Private m_Mode As Integer
Private colTextBox As Collection
Private colMaskEditBox As Collection
Private colFrame As Collection
Private m_Utility As cUtility

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_AttendLevelRecSet.EOF And m_AttendLevelRecSet.BOF) Then
        m_AttendLevelRecSet.MoveFirst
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
        
            m_AttendLevelRecSet.MoveFirst

            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_AttendLevelRecSet.BOF Then
                m_AttendLevelRecSet.MovePrevious
            End If
            
            If m_AttendLevelRecSet.BOF Then
               m_AttendLevelRecSet.MoveFirst
            End If
            
            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_AttendLevelRecSet.EOF Then
                m_AttendLevelRecSet.MoveNext
            End If
            
            If m_AttendLevelRecSet.EOF Then
                m_AttendLevelRecSet.MoveLast
            End If

            FillScreenwithCurrentRecord
            
        Case 6
        
            m_AttendLevelRecSet.MoveLast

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
            
        Case 10
        
            Build_Attend_Level_Table

    End Select
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendLevel|ACBCustMain|Click"
    
End Sub

Public Sub FillScreenwithCurrentRecord()
Dim i As Integer

    On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    With m_AttendLevelRecSet
    
        If Not (.EOF And .BOF) Then
            
            SetTextBoxes
            SetMaskedEditBoxes
            
        Else
                                    
        End If
        
    End With
        
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    If err = 40009 Then
    
        ClearScreen

    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendLevel|FillScreenwithCurrentRecord"
    End If
      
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
    
    m_AttendLevelRecSet.AddNew
    
    ClearScreen

    txtDescription.SetFocus
    
Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendLevel|InitScreen"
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
        txtAttendLevelId = GetLastIdValue
    End If

    With m_AttendLevelRecSet
        
        SaveTextBoxes
        SaveMaskedEditBoxes
        
        .Update
        
        If m_Mode = KAdd Then
            .MoveLast
        End If
    
    End With
    
    SetEditMode False
    
Exit Sub
CommitUpdate_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucAttendLevel|CommitUpdate"
          
End Sub
Public Function DataValidation() As Boolean

    With m_AttendLevelRecSet
    
        If Right(mskLowerPointBound, 3) = "__._" Then
            MsgBox ("Lower Point Bound is required before saving.")
            mskLowerPointBound.SetFocus
            mskLowerPointBound.SelStart = 0
            mskLowerPointBound.SelLength = Len(Trim(mskLowerPointBound.Text))
            DataValidation = False
            Exit Function
        End If
        
        If Right(mskUpperPointBound, 3) = "__._" Then
            MsgBox ("Upper Point Bound is required before saving.")
            mskUpperPointBound.SetFocus
            mskUpperPointBound.SelStart = 0
            mskUpperPointBound.SelLength = Len(Trim(mskUpperPointBound.Text))
            DataValidation = False
            Exit Function
        End If
        
    End With

    DataValidation = True
    
End Function
Public Function GetLastIdValue() As Long

Dim strSQL As String
Dim RsAttendLevelId As ADODB.Recordset
Dim i As Integer
Dim temp As String

On Error GoTo GetLastIdValue_ERROR

Set RsAttendLevelId = New ADODB.Recordset

RsAttendLevelId.CursorLocation = adUseClient
RsAttendLevelId.CursorType = adOpenStatic
RsAttendLevelId.LockType = adLockReadOnly

strSQL = "Select max(id) from ATTENDANCELEVEL"

RsAttendLevelId.Open strSQL, gApp.Database.ADOConnection
temp = RsAttendLevelId.RecordCount

If Not (RsAttendLevelId.BOF = True And RsAttendLevelId.EOF = True) Then
    If IsNull(RsAttendLevelId.Fields(0)) Then
        GetLastIdValue = 1
    Else
        GetLastIdValue = RsAttendLevelId.Fields(0) + 1
    End If
End If

Exit Function
GetLastIdValue_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendLevel|GetLastIdValue"
    
End Function


Public Sub CancelUpdate()

    On Error GoTo CANCELUPDATE_ERROR
    
    m_AttendLevelRecSet.CancelUpdate
    SetEditMode False
    m_AttendLevelRecSet.Bookmark = m_CurrentBookmark
    FillScreenwithCurrentRecord
    
    Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucAttendLevel|CancelUpdate"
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
        err.Description, "ucAttendLevel|EditRecord"
    End If

End Sub


Public Sub InitScreen()

On Error GoTo InitScreen_ERROR

    m_AttendLevelRecSet.MoveFirst
    FillScreenwithCurrentRecord
    
Exit Sub

InitScreen_ERROR:

    If err = 3021 Then
    
    Else
       gApp.ErrorHandler.HandleError err.Number, _
       err.Description, "ucAttendLevel|InitScreen"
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
    
        If Not (m_AttendLevelRecSet.EOF And m_AttendLevelRecSet.BOF) Then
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
    
        If Not (m_AttendLevelRecSet.EOF And m_AttendLevelRecSet.BOF) Then 'Records are present
            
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
    
    m_AttendLevelRecSet.Delete
          
    '
    ' Move to next record
    '
    If m_AttendLevelRecSet.EOF = True Then
        m_AttendLevelRecSet.MoveLast
    Else
        m_AttendLevelRecSet.MoveNext
        If m_AttendLevelRecSet.EOF Then
            On Error Resume Next
            m_AttendLevelRecSet.MoveLast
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
    headersColl.Add "Lower Point Bound"
    headersColl.Add "Upper Point Bound"
    
    positionsColl.Add 1
    positionsColl.Add 2
    positionsColl.Add 3
    
    frmFind.SetValues headersColl, positionsColl, m_AttendLevelRecSet
            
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

    With m_AttendLevelRecSet
        
        txtAttendLevelId = Trim(!ID)
        txtDescription = Trim(!Description)
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendLevel|SetTextBoxes"

End Sub

Public Sub SetMaskedEditBoxes()

On Error GoTo SetMaskedEditBoxes_ERROR

    With m_AttendLevelRecSet
                
        mskLowerPointBound.Text = Format(!LowerPointBound, "00.0")
        mskUpperPointBound.Text = Format(!UpperPointBound, "00.0")
        
    End With

Exit Sub

SetMaskedEditBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendLevel|SetMaskedEditBoxes"

End Sub

Public Sub SaveTextBoxes()

Dim tempPoints As String
Dim temp As String

On Error GoTo LocalErr

    With m_AttendLevelRecSet
    
        !ID = Trim(txtAttendLevelId)
        !Description = Trim(txtDescription)
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucAttendLevel|SaveTextBoxes"

End Sub

Public Sub SaveMaskedEditBoxes()

Dim tempPoints As String
Dim temp As String
Dim LowerPointBound As Single
Dim UpperPointBound As Single

On Error GoTo SaveMaskedEditBoxes_ERROR

    With m_AttendLevelRecSet
    
        If Right(mskLowerPointBound, 3) = "_._" Then
            LowerPointBound = Val(Mid(mskLowerPointBound.Text, 1, 1))
        ElseIf Right(mskLowerPointBound, 2) = "._" Then
            LowerPointBound = Val(Mid(mskLowerPointBound.Text, 1, 2))
        Else
            LowerPointBound = Val(mskLowerPointBound.Text)
        End If
        
        If Right(mskUpperPointBound, 3) = "_._" Then
            UpperPointBound = Val(Mid(mskUpperPointBound.Text, 1, 1))
        ElseIf Right(mskUpperPointBound, 2) = "._" Then
            UpperPointBound = Val(Mid(mskUpperPointBound.Text, 1, 2))
        Else
            UpperPointBound = Val(mskUpperPointBound.Text)
        End If
        
        !LowerPointBound = LowerPointBound
        !UpperPointBound = UpperPointBound

    End With

Exit Sub

SaveMaskedEditBoxes_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucAttendLevel|SaveTextBoxes"

End Sub

Public Sub ClearScreen()

Dim objTextBox As TextBox
Dim objMaskEditBox As MaskEdBox
Dim objCheckBox As CheckBox

On Error GoTo ClearScreen_ERROR
    
    For Each objTextBox In colTextBox
        objTextBox.Text = ""
    Next
    
    For Each objMaskEditBox In colMaskEditBox
        objMaskEditBox.Text = "__._"
    Next
    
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
                
    Set colMaskEditBox = New Collection
        colMaskEditBox.Add mskLowerPointBound
        colMaskEditBox.Add mskUpperPointBound
        
    SetEditMode KOff

    If Not (m_AttendLevelRecSet.BOF And m_AttendLevelRecSet.EOF) Then
    
        m_AttendLevelRecSet.MoveFirst
        FillScreenwithCurrentRecord
        
    End If

End Sub



Private Sub mskLowerPointBound_GotFocus()

    mskLowerPointBound.SelStart = 0
    mskLowerPointBound.SelLength = Len(Trim(mskLowerPointBound.Text))
    
End Sub

Private Sub mskUpperPointBound_GotFocus()

    mskUpperPointBound.SelStart = 0
    mskUpperPointBound.SelLength = Len(Trim(mskUpperPointBound.Text))
    
End Sub

Private Sub txtDescription_GotFocus()

    txtDescription.SelStart = 0
    txtDescription.SelLength = Len(Trim(txtDescription.Text))
    
End Sub

Public Property Let AttendLevelRecSet(ByVal vNewValue As Variant)

    Set m_AttendLevelRecSet = vNewValue

End Property

Private Sub UserControl_Initialize()

    Set m_Utility = New cUtility
    
End Sub

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    Set m_ConfigRecSet = vNewValue

End Property

Public Property Let AttendCodeRecSet(ByVal vNewValue As Variant)

    Set m_AttendCodeRecSet = vNewValue

End Property

Public Sub Build_Attend_Level_Table()
Dim Days As Integer
Dim LastRundate As String
Dim AttItemsRecset As ADODB.Recordset
Dim Level_Coll As Collection
Dim Date_Coll As Collection
Dim totalpoints As Single
Dim AbsentCount As Integer
Dim LateClockInCount As Integer
Dim EarlyclockOut As Integer
Dim BeginTrans As Boolean
Dim lower As Single
Dim AttOffMapRecset As ADODB.Recordset
Dim SQL As String
Dim RuleSets As cRulesets
Dim AutoGen As Boolean
Dim PayDate As String
Dim prevBadge As String
Dim i As Integer
Dim AttOfficer As String
Dim LastWarningLevel As String
Dim LastWarningDate As String
Dim j As Integer
Dim Lastname As String
Dim FirstName As String
Dim schedule As String
Dim Dept As String
Dim Description As String
Dim Pay_Date As String
                            
On Error GoTo Build_Attend_Level_Table_ERROR

    Set RuleSets = New cRulesets
    
    '
    ' retreive att officer info
    '
    Set AttOffMapRecset = Nothing
    Set AttOffMapRecset = New ADODB.Recordset
    SQL = "select u.firstname,u.lastname,uem.employee_id from user_employee_map uem , users u where u.attofficer=1 and u.id=uem.users_id"
    AttOffMapRecset.Open SQL, gApp.Database.ADOConnection, adOpenDynamic, adLockReadOnly
    

    '
    ' Building Attendance level table
    '
    
    RuleSets.AttCodeRecSet = m_AttendCodeRecSet
    RuleSets.ConfigRecSet = m_ConfigRecSet
    RuleSets.GetAutoGenAttLevel AutoGen, Days, " "
        
    gApp.Database.ADOConnection.Execute "delete " & gApp.Database.Identifier & "Employee_Attend_Level_items"

    PayDate = Format(DateAdd("d", -Days, Date), "yyy/mm/dd")
    SQL = "select e.badge,e.lastname,e.firstname,e.dept_id,dhe.pay_date,s.description,ac.points,ac.AbsentCode,ac.LateCode,ac.EarlyLeaveCode,d.description as dept_descript from department d ,day_hour_employee dhe,employee e  left outer join schedule s on e.schedule_id=s.id , attendancecode ac where e.badge=dhe.badge and ac.ConductCode=0 and ac.id=dhe.att_code and d.dept_id=e.dept_id and dhe.pay_date>='" & PayDate & "' and ac.points<>0 order by e.badge,pay_date"
                               
    Set AttItemsRecset = Nothing
    Set AttItemsRecset = New ADODB.Recordset

    AttItemsRecset.Open SQL, gApp.Database.ADOConnection, adOpenDynamic, adLockReadOnly
                            
    If Not (AttItemsRecset.BOF And AttItemsRecset.EOF) Then
    
        gApp.Database.ADOConnection.BeginTrans
        BeginTrans = True
    
        AttItemsRecset.MoveFirst
        Set Level_Coll = New Collection
        prevBadge = ""

        Do While Not AttItemsRecset.EOF
        
            If prevBadge <> Trim(AttItemsRecset!Badge) Then
            
                If prevBadge <> "" Then
                
                    AttOffMapRecset.Find "Employee_ID='" & prevBadge & "'", , , 1
                    
                    If AttOffMapRecset.EOF = True Then
                        AttOfficer = ""
                    Else
                        AttOfficer = Trim(AttOffMapRecset!FirstName) & " " & Trim(AttOffMapRecset!Lastname)
                    End If
                    
                    
                End If
                    
            
                If Level_Coll.Count <> 0 Then
                    LastWarningLevel = Level_Coll.item(Level_Coll.Count)
                    LastWarningDate = Date_Coll.item(Level_Coll.Count)
                    
                    For j = 1 To Level_Coll.Count
                        
                        SQL = "insert into " & gApp.Database.Identifier & "Employee_Attend_Level_items values('" & prevBadge & "','" & Lastname & "','" & FirstName & "','" & schedule & "','" & Dept & "','" _
                        & LastWarningLevel & "','" & LastWarningDate & "','" & Date_Coll(j) & "','" & Level_Coll(j) & "'," & AbsentCount & "," & LateClockInCount & "," & EarlyclockOut & ",'" & AttOfficer & "')"
                        gApp.Database.ADOConnection.Execute SQL
                        
                    Next j
                    
                End If
                
                totalpoints = 0
                AbsentCount = 0
                LateClockInCount = 0
                EarlyclockOut = 0
                
                prevBadge = Trim(AttItemsRecset!Badge)
                Lastname = Trim(AttItemsRecset!Lastname)
                FirstName = Trim(AttItemsRecset!FirstName)
                
                If IsNull(AttItemsRecset!Description) Then
                    schedule = ""
                Else
                    schedule = Trim(AttItemsRecset!Description)
                End If
                
                Dept = Trim(AttItemsRecset!dept_descript)
                
                Set Level_Coll = New Collection
                Set Date_Coll = New Collection
                m_AttendLevelRecSet.MoveFirst
                                                
            End If
        
            If Not m_AttendLevelRecSet.EOF Then
                totalpoints = totalpoints + AttItemsRecset!points
                lower = m_AttendLevelRecSet!LowerPointBound
            End If
            
            If AttItemsRecset!AbsentCode Then
                AbsentCount = AbsentCount + 1
            End If
            
            If AttItemsRecset!LateCode Then
                LateClockInCount = LateClockInCount + 1
            End If
            
            If AttItemsRecset!EarlyLeaveCode Then
                EarlyclockOut = EarlyclockOut + 1
            End If
        
            If totalpoints >= lower And Not m_AttendLevelRecSet.EOF Then
        
                Description = m_AttendLevelRecSet!Description
                Pay_Date = AttItemsRecset!Pay_Date
                Level_Coll.Add Trim(Description)
                Date_Coll.Add Pay_Date
                m_AttendLevelRecSet.MoveNext
                
                
            End If
                
                
            AttItemsRecset.MoveNext
                
        Loop
        
        If Level_Coll.Count <> 0 Then
            LastWarningLevel = Level_Coll.item(Level_Coll.Count)
            LastWarningDate = Date_Coll.item(Level_Coll.Count)
                    
            For j = 1 To Level_Coll.Count
                    
                SQL = "insert into Employee_Attend_Level_items values('" & prevBadge & "','" & Lastname & "','" & FirstName & "','" & schedule & "','" & Dept & "','" _
                & LastWarningLevel & "','" & LastWarningDate & "','" & Date_Coll(j) & "','" & Level_Coll(j) & "'," & AbsentCount & "," & LateClockInCount & "," & EarlyclockOut & ",'" & AttOfficer & "')"
                gApp.Database.ADOConnection.Execute SQL
                        
            Next j
                    
        End If

                
        gApp.Database.ADOConnection.CommitTrans
        BeginTrans = False
    
    End If
                                                             
    Exit Sub

Build_Attend_Level_Table_ERROR:

    gApp.ErrorHandler.HandleError err, Error, "ucAttendLevel|Build_Attend_Level_Table"

    If BeginTrans Then
        gApp.Database.ADOConnection.RollbackTrans
    End If
    
    

End Sub



