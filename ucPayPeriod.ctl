VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl ucPayPeriod 
   ClientHeight    =   7245
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10800
   ScaleHeight     =   7245
   ScaleWidth      =   10800
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   7095
      _LayoutVersion  =   1
      _ExtentX        =   12515
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucPayPeriod.ctx":0000
   End
   Begin VB.Frame Frame1 
      Height          =   6015
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   7455
      Begin VB.Frame frmLockOut 
         Caption         =   "Attendance Officer Lockout"
         Height          =   1335
         Left            =   4560
         TabIndex        =   8
         Top             =   600
         Width           =   2535
         Begin VB.CheckBox chLockOut 
            Caption         =   "Lockout"
            Height          =   255
            Left            =   240
            TabIndex        =   9
            Top             =   360
            Width           =   1215
         End
         Begin MSMask.MaskEdBox mskLockOutHours 
            Height          =   255
            Left            =   1440
            TabIndex        =   10
            Top             =   840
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
            AutoSize        =   -1  'True
            Caption         =   "After # Hours:"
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
            Left            =   195
            TabIndex        =   11
            Top             =   840
            Width           =   1185
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   360
         TabIndex        =   5
         Top             =   2040
         Width           =   2055
         Begin MSComCtl2.DTPicker DTStart 
            Height          =   255
            Left            =   240
            TabIndex        =   12
            Top             =   600
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   212336641
            CurrentDate     =   39149
         End
         Begin VB.Label lbCustsetup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Start Date"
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
            Left            =   240
            TabIndex        =   6
            Top             =   240
            Width           =   885
         End
      End
      Begin VB.ComboBox cboType 
         Height          =   315
         Left            =   480
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1440
         Width           =   2295
      End
      Begin VB.TextBox txtDescription 
         Height          =   315
         Left            =   480
         MaxLength       =   25
         TabIndex        =   1
         Top             =   720
         Width           =   3495
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Type"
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
         Left            =   480
         TabIndex        =   4
         Top             =   1200
         Width           =   480
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Description"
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
         Left            =   480
         TabIndex        =   2
         Top             =   480
         Width           =   1020
      End
   End
End
Attribute VB_Name = "ucPayPeriod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_PayPeriodRecSet As ADODB.Recordset
Private m_PayPeriodTypeRecSet As ADODB.Recordset

Private m_Utility As cUtility

Private m_Mode As Integer

Private colFrame As Collection
Private colTextBox As Collection
Private colComboBox As Collection

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

Public Sub StartProc()

On Error GoTo StartProc_ERROR
    
    Set colTextBox = New Collection
        colTextBox.Add txtDescription
        
    Set colComboBox = New Collection
        colComboBox.Add cboType
    
    SetEditMode KOff
    
    FillComboBoxes

    If Not (m_PayPeriodRecSet.BOF And m_PayPeriodRecSet.EOF) Then
    
        m_PayPeriodRecSet.MoveFirst
        FillScreenwithCurrentRecord
        
    End If
    
Exit Sub

StartProc_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucPayPeriod|StartProc"

End Sub
Public Sub SetEditMode(Mode As Integer)

Dim editMode As Boolean
Dim objFrame As Frame

    '
    ' Set screen for editing. rdh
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
  
    If gApp.UserObject.PayPeriod = 1 Then 'Read Only
    
        If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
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
    
        If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then 'Records are present
            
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

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
    Select Case Tool.ID
    
        Case 1
        
            AddNewRecord
            
        Case 2
        
            EditRecord
                        
        Case 3
        
            m_PayPeriodRecSet.MoveFirst
            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_PayPeriodRecSet.BOF Then
                m_PayPeriodRecSet.MovePrevious
            End If
            
            If m_PayPeriodRecSet.BOF Then
               m_PayPeriodRecSet.MoveFirst
            End If
            
            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_PayPeriodRecSet.EOF Then
                m_PayPeriodRecSet.MoveNext
            End If
            
            If m_PayPeriodRecSet.EOF Then
                m_PayPeriodRecSet.MoveLast
            End If

            FillScreenwithCurrentRecord
            
        Case 6
        
            m_PayPeriodRecSet.MoveLast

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
    err.Description, "ucPayPeriod|ACBCustMain|Click"
    
End Sub
Public Sub AddNewRecord()

On Error GoTo ADDNEWRECORD_ERROR

    '
    ' Set buttons to add mode. rdh
    '
    SetEditMode KAdd
    
    '
    ' Set record to add mode. rdh
    '
    m_PayPeriodRecSet.AddNew
    
    ClearScreen
    
    DTStart.Value = Format(Date, "mm/dd/yyyy")
    
    If txtDescription.Visible Then
        txtDescription.SetFocus
    End If
    
Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        MsgBox Error
    End If
          
End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Sets edit mode to allow an edit of the current record. rdh
'
'----------------------------------------------------------------------------------

Public Sub EditRecord()

On Error GoTo EDITRECORD_ERROR

    '
    ' Set buttons to edit mode. rdh
    '
    SetEditMode KEdit
    
Exit Sub
    
EDITRECORD_ERROR:

    SetEditMode KOff
    
    If err = 3021 Then
        MsgBox "No current record. You must add a record before editing."
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|EditRecord"
    End If

End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Deletes the current record from the database. rdh
'
'----------------------------------------------------------------------------------

Public Sub DeleteRecord()

Dim result As Integer

On Error GoTo DeleteRecord_ERROR
    
    '
    ' Confirm delete. rdh
    '
    result = MsgBox("Are you sure you want to delete the selected entry?", vbOKCancel + vbExclamation)
    If result <> 1 Then Exit Sub
    
    m_PayPeriodRecSet.Delete
    
    '
    ' Move to next record. rdh
    '
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
    
        If m_PayPeriodRecSet.EOF = True Then
        
            m_PayPeriodRecSet.MoveLast
            
        Else
        
            m_PayPeriodRecSet.MoveNext
           
            If m_PayPeriodRecSet.EOF Then
                m_PayPeriodRecSet.MoveLast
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

'----------------------------------------------------------------------------------
'
' Purpose: Saves changes made to the recordset. rdh
'
'----------------------------------------------------------------------------------

Public Sub CommitUpdate()

Dim SaveRecord As Boolean

On Error GoTo LocalErr

    SaveRecord = DataValidation()
    
    If SaveRecord = False Then
        Exit Sub
    End If
    
    SaveTextBoxes
    SaveComboBoxes
    
    m_PayPeriodRecSet.Update
        
    If m_Mode = KAdd Then
        m_PayPeriodRecSet.MoveLast
    End If
    
    SetEditMode KOff
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|CommitUpdate"

End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Cancels any changes made to the recordset. rdh
'
'----------------------------------------------------------------------------------

Public Sub CancelUpdate()

On Error GoTo CANCELUPDATE_ERROR

    m_PayPeriodRecSet.CancelUpdate
    SetEditMode KOff
    FillScreenwithCurrentRecord
    
Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        MsgBox Error
    End If

End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Checks for data that the user is required to enter.  Returns True if
'          data is found, False if not found. rdh
'
'----------------------------------------------------------------------------------

Public Function DataValidation() As Boolean

On Error GoTo LocalErr
    
    If txtDescription.Text = "" Then
        MsgBox ("A Description is required before saving.")
        txtDescription.SetFocus
        DataValidation = False
        Exit Function
    End If
        
    If cboType.ListIndex = -1 Then
        MsgBox ("Please select a Type.")
        cboType.SetFocus
        DataValidation = False
        Exit Function
    End If
    
    DataValidation = True

Exit Function

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|DataValidation"

End Function

'----------------------------------------------------------------------------------
'
' Purpose: Clears data from textboxes, comboboxes, etc. rdh
'
'----------------------------------------------------------------------------------

Public Sub ClearScreen()

Dim objTextBox As TextBox
Dim objComboBox As ComboBox

On Error GoTo LocalErr

    '
    ' Clears each textbox in the textbox collection. rdh
    '
    For Each objTextBox In colTextBox
        objTextBox.Text = ""
    Next
        
    '
    ' Clears the display of each combobox. rdh
    '
    For Each objComboBox In colComboBox
        objComboBox.ListIndex = -1
    Next
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|ClearScreen"

End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Sets the column headers, sends them to the Find form, and calls
'          the Find form. rdh
'
'----------------------------------------------------------------------------------

Public Sub FindRecord()

Dim headersColl As Collection
Dim positionsColl As Collection

On Error GoTo FindRecord_ERROR

    Set headersColl = New Collection
    Set positionsColl = New Collection

    headersColl.Add "ID"
    headersColl.Add "Description"
    
    positionsColl.Add 0
    positionsColl.Add 1
    
    frmFind.SetValues headersColl, positionsColl, m_PayPeriodRecSet
            
    frmFind.Show 1
    Unload frmFind
    
    If frmFind.UserSet Then
        Me.FillScreenwithCurrentRecord
    End If
    
Exit Sub

FindRecord_ERROR:
         
    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|FindRecord"
    
End Sub


Public Sub FillScreenwithCurrentRecord()

On Error GoTo FillScreenwithCurrentRecord_ERROR

    With m_PayPeriodRecSet
    
        If Not (.EOF And .BOF) Then
        
            SetTextBoxes
            
            SetComboBoxes
    
        Else
        
            ClearScreen
            
        End If
    
    End With
    
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    ClearScreen
    
End Sub

Public Sub CheckIfDirty()

Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to Pay Periods?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub

Public Sub FillComboBoxes()

Dim objComboBox As ComboBox

On Error GoTo FillComboBoxes_ERROR:
    
    '
    ' Clear all combos. rdh
    '
    For Each objComboBox In colComboBox
        objComboBox.Clear
    Next
    
    '
    ' Fill State combo with entire state name. rdh
    '
    If Not (m_PayPeriodTypeRecSet.EOF And m_PayPeriodTypeRecSet.BOF) Then
    
        m_PayPeriodTypeRecSet.MoveFirst
        
        Do While Not m_PayPeriodTypeRecSet.EOF
            cboType.AddItem Trim(m_PayPeriodTypeRecSet!Type)
            m_PayPeriodTypeRecSet.MoveNext
        Loop
        
    End If

Exit Sub

FillComboBoxes_ERROR:
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucPayPeriod|FillComboBoxes"
    
End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Sets comboboxes to the values of the current record. rdh
'
'----------------------------------------------------------------------------------

Public Sub SetComboBoxes()

Dim i As Integer

On Error GoTo LocalErr
    
    '
    ' Set state combo. rdh
    '
    cboType.ListIndex = 0
    
    If Not (m_PayPeriodTypeRecSet.EOF And m_PayPeriodTypeRecSet.BOF) Then
    
        m_PayPeriodTypeRecSet.MoveFirst
        i = 0
        
        Do While Not m_PayPeriodTypeRecSet.EOF
    
            If Trim(m_PayPeriodTypeRecSet!ID) = Trim(m_PayPeriodRecSet!Type) Then
                cboType.ListIndex = i
                Exit Do
            ElseIf Trim(IsNull(m_PayPeriodRecSet!Type)) Then
                cboType.ListIndex = -1
                Exit Do
            End If
        
            m_PayPeriodTypeRecSet.MoveNext
            i = i + 1

        Loop
    
    End If

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|SetComboBoxes"

End Sub

'----------------------------------------------------------------------------------
'
' Purpose: Sets textboxes to the values of the current record. rdh
'
'----------------------------------------------------------------------------------

Public Sub SetTextBoxes()

On Error GoTo LocalErr

    With m_PayPeriodRecSet
        
        txtDescription = Trim(!Description)
        DTStart.Value = Format(!StartDate, "mm/dd/yyyy")
        
        mskLockOutHours.Text = m_Utility.ConvertMinutestoTime(!Lockouttime)
        
        If !lockout Then
            chLockOut.Value = 1
        Else
            chLockOut.Value = 0
        End If


    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|SetTextBoxes"

End Sub

Public Sub SaveComboBoxes()

On Error GoTo LocalErr

    '
    ' Get state (for patients recordset) from state recordset. rdh
    '
    If cboType.ListIndex <> -1 Then
        m_PayPeriodTypeRecSet.MoveFirst
        m_PayPeriodTypeRecSet.Move cboType.ListIndex
        m_PayPeriodRecSet!Type = Trim(m_PayPeriodTypeRecSet!ID)
    Else
        m_PayPeriodRecSet!Type = Null
    End If

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|SaveComboBoxes"

End Sub

Public Sub SaveTextBoxes()

On Error GoTo LocalErr

    With m_PayPeriodRecSet
    
        !Description = Trim(txtDescription.Text)
        !StartDate = Format(DTStart.Value, "yyyy/mm/dd")
        !Lockouttime = m_Utility.ConvertTimetoMinutes(CStr(mskLockOutHours.Text))
        !lockout = chLockOut.Value
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|SaveTextBoxes"

End Sub
Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_PayPeriodRecSet.EOF And m_PayPeriodRecSet.BOF) Then
        m_PayPeriodRecSet.MoveFirst
    End If
    
Exit Sub
        
SetToBookMark_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucPayPeriod|SetToBookMark"
    
End Sub

Private Sub Calendar1_Click()
'**
Dim seldate As String

    seldate = Format(DTStart.Value, "mm/dd/yyyy")
      
End Sub



Private Sub mskLockOutHours_Change()
Dim st As String
Static appchanged As Boolean

    If appchanged = True Then
        appchanged = False
        Exit Sub
    End If
    
    st = mskLockOutHours.Text
    If Mid(mskLockOutHours.Text, 4, 1) <> "#" Then
        If CInt(Mid(mskLockOutHours.Text, 4, 1)) > 5 Then
            Mid$(st, 4, 1) = "0"
            appchanged = True
            mskLockOutHours.Text = st
            Beep
        End If
    End If
    
End Sub

Private Sub txtDescription_GotFocus()

    txtDescription.SelStart = 0
    txtDescription.SelLength = Len(Trim(txtDescription.Text))
    
End Sub

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
End Property

Public Property Let PayPeriodTypeRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodTypeRecSet = vNewValue
    
End Property

Private Sub UserControl_Initialize()

    Set m_Utility = New cUtility
    
End Sub
