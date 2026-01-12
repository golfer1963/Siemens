VERSION 5.00
Object = "{0F987290-56EE-11D0-9C43-00A0C90F29FC}#1.0#0"; "ACTBAR.OCX"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.OCX"
Begin VB.UserControl ucPermissions 
   ClientHeight    =   7245
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7935
   ScaleHeight     =   7245
   ScaleWidth      =   7935
   Begin FPSpread.vaSpread SprOfficers 
      Height          =   5775
      Left            =   840
      TabIndex        =   0
      Top             =   600
      Width           =   6015
      _Version        =   196608
      _ExtentX        =   10610
      _ExtentY        =   10186
      _StockProps     =   64
      Enabled         =   0   'False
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
      SpreadDesigner  =   "ucPermissions.ctx":0000
      VisibleCols     =   3
   End
   Begin ActiveBarLibraryCtl.ActiveBar ACBCustMain 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Bands           =   "ucPermissions.ctx":037C
   End
End
Attribute VB_Name = "ucPermissions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_PermRecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset
Private m_WorkPeriodRecSet As ADODB.Recordset
Private m_CurrentBookmark As Variant
Dim Employee_Permissions_MapRecSet As ADODB.Recordset

Private m_Mode As Integer
Dim strSection As String
Dim strCreator As String
Dim strMinStartTime As String
Dim strRelevantDay As String
Dim boolWorkPeriodAdd As Boolean
Dim intScreen As Integer
Private m_ScreenUpdateInProcess As Boolean
Private m_lbStatus As Control
Private m_pbStatus As Control
Private m_Utility As cUtility

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2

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
        
    Else ' First time the user's/employee's permissions have been entered. rdh

        Employee_Permissions_MapRecSet.AddNew
        
        If intScreen = 0 Then
            
            ' From User Maintenance screen. rdh
            Employee_Permissions_MapRecSet.Fields(0) = m_PermRecSet!ID 'Insert User ID into table. rdh
        
        Else
        
            ' From Employee Maintenance screen. rdh
            Employee_Permissions_MapRecSet.Fields(1) = m_PermRecSet!badge 'Insert Employee ID into table. rdh
        
        End If
        
    End If
        
    '
    ' Send inserts to the database
    '
    For i = 1 To SprOfficers.MaxRows
    
        SprOfficers.Row = i
        
        SprOfficers.Col = 2 'Read column. rdh
        SelectedRow = CBool(SprOfficers.Value) 'Checking to make sure read property is checked. tkr
        intFieldNum = (CInt((i - 1) * 3 + SprOfficers.Col))
        Employee_Permissions_MapRecSet.Fields(intFieldNum) = SprOfficers.Text
        
        SprOfficers.Col = 3 'Write column. rdh
        intFieldNum = (CInt((i - 1) * 3 + SprOfficers.Col))
        Employee_Permissions_MapRecSet.Fields(intFieldNum) = SprOfficers.Text
        If Not SelectedRow Then 'If read isn't checked, see if write is checked. tkr
            
            SelectedRow = CBool(SprOfficers.Value)
            
        End If
        
        SprOfficers.Col = 4 'Hide column. rdh
        intFieldNum = (CInt((i - 1) * 3 + SprOfficers.Col))
        Employee_Permissions_MapRecSet.Fields(intFieldNum) = SprOfficers.Text
        If Not SelectedRow Then 'If read and write aren't checked, see if hide is checked. rdh
            
            SelectedRow = CBool(SprOfficers.Value)
            
        End If

    Next i

    Employee_Permissions_MapRecSet.Update
    
Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucPermissions|SaveUserSpr"

End Sub

'-------------------------------------------------------------------------------------
'
' The purpose of this sub is to fill the user spread based on which permissions (users) are
' assigned to this employee.
'
'-------------------------------------------------------------------------------------

Public Sub FillUserSPR()
Dim i, j As Integer
Dim DynArray() As String
Dim intC As Integer
Dim intI As Integer
Dim intK As Integer
Dim m_Utility As cUtility
Dim temp As Integer

On Error GoTo LocalErr:

        SprOfficers.MaxRows = 0
        intC = 2  'Skips Users_ID and Employee_ID fields. rdh
        
        If m_PermRecSet.BOF And m_PermRecSet.EOF Then Exit Sub

        '
        ' Run query to pull back all permissions assigned to the user. rdh
        '
        Set Employee_Permissions_MapRecSet = New ADODB.Recordset
        Employee_Permissions_MapRecSet.CursorLocation = adUseClient

        Employee_Permissions_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "Employee_Permissions where Users_ID='" & m_PermRecSet!ID & "'", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        
        '
        ' Add Read/Write/Hide Values to Spread if the user has permissions. rdh
        '
                
        If Not (Employee_Permissions_MapRecSet.EOF And Employee_Permissions_MapRecSet.BOF) Then

            Employee_Permissions_MapRecSet.MoveFirst
            
            Do While Not Employee_Permissions_MapRecSet.EOF
                        
                SprOfficers.Col = 4
  
                If Trim(m_PermRecSet!ID) = Trim(Employee_Permissions_MapRecSet!Users_ID) Then
                    
                    For intI = 1 To 18
                    
                        SprOfficers.MaxRows = SprOfficers.MaxRows + 1
                        SprOfficers.Row = SprOfficers.MaxRows
        
                        SprOfficers.Row = intI
                        
                        '
                        ' Read column. rdh
                        '
                        SprOfficers.Col = 2
                        SprOfficers.Text = Employee_Permissions_MapRecSet.Fields(intC).Value
                        intC = intC + 1
                        
                        '
                        ' Write column. rdh
                        '
                        SprOfficers.Col = 3
                        SprOfficers.Text = Employee_Permissions_MapRecSet.Fields(intC).Value
                        intC = intC + 1
                        
                        '
                        ' Hide column. rdh
                        '
                        SprOfficers.Col = 4
                        SprOfficers.Text = Employee_Permissions_MapRecSet.Fields(intC).Value
                        intC = intC + 1

                        '
                        ' Column Name column. rdh
                        '
                        SprOfficers.Col = 1
                 
                        Select Case intK
                            
                            Case 0
                                SprOfficers.Text = "Pay Date"
                            Case 1
                                SprOfficers.Text = "Scheduled Date In"
                            Case 2
                                SprOfficers.Text = "Scheduled Time In"
                            Case 3
                                SprOfficers.Text = "Actual Date In"
                            Case 4
                                SprOfficers.Text = "Actual Time In"
                            Case 5
                                SprOfficers.Text = "Pay Date In"
                            Case 6
                                SprOfficers.Text = "Pay Time In"
                            Case 7
                                SprOfficers.Text = "Scheduled Date Out"
                            Case 8
                                SprOfficers.Text = "Scheduled Time Out"
                            Case 9
                                SprOfficers.Text = "Actual Date Out"
                            Case 10
                                SprOfficers.Text = "Actual Time Out"
                            Case 11
                                SprOfficers.Text = "Pay Date Out"
                            Case 12
                                SprOfficers.Text = "Pay Time Out"
                            Case 13
                                SprOfficers.Text = "Paycode"
                            Case 14
                                SprOfficers.Text = "Clock Hours"
                            Case 15
                                SprOfficers.Text = "Department ID"
                            Case 16
                                SprOfficers.Text = "Memo"
                            Case 17
                                SprOfficers.Text = "State"
                                
                        End Select
                        
                        intK = intK + 1
                    Next
                    
                End If
                        
                Employee_Permissions_MapRecSet.MoveNext
                    
            Loop
    
         Else 'This user hasn't been set up before, so create defaults in the spread. tkr
    
                For intI = 1 To 18
             
                    SprOfficers.MaxRows = SprOfficers.MaxRows + 1
                    SprOfficers.Row = SprOfficers.MaxRows
                     
                    SprOfficers.Row = intI
                    SprOfficers.Col = 2
                    SprOfficers.Text = Unchecked
                    SprOfficers.Col = 3
                    SprOfficers.Text = Unchecked
                    SprOfficers.Col = 4
                    SprOfficers.Text = Unchecked

                    '
                    ' Column Name column. rdh
                    '
                    SprOfficers.Col = 1
            
                    Select Case intK
                       
                        Case 0
                            SprOfficers.Text = "Pay Date"
                        Case 1
                            SprOfficers.Text = "Scheduled Date In"
                        Case 2
                            SprOfficers.Text = "Scheduled Time In"
                        Case 3
                            SprOfficers.Text = "Actual Date In"
                        Case 4
                            SprOfficers.Text = "Actual Time In"
                        Case 5
                            SprOfficers.Text = "Pay Date In"
                        Case 6
                            SprOfficers.Text = "Pay Time In"
                        Case 7
                            SprOfficers.Text = "Scheduled Date Out"
                        Case 8
                            SprOfficers.Text = "Scheduled Time Out"
                        Case 9
                            SprOfficers.Text = "Actual Date Out"
                        Case 10
                            SprOfficers.Text = "Actual Time Out"
                        Case 11
                            SprOfficers.Text = "Pay Date Out"
                        Case 12
                            SprOfficers.Text = "Pay Time Out"
                        Case 13
                            SprOfficers.Text = "Paycode"
                        Case 14
                            SprOfficers.Text = "Clock Hours"
                        Case 15
                            SprOfficers.Text = "Department ID"
                        Case 16
                            SprOfficers.Text = "Memo"
                        Case 17
                            SprOfficers.Text = "State"
                           
                    End Select
                   
                    intK = intK + 1

             Next
    
         End If
        
Exit Sub
        
LocalErr:

    SprOfficers.MaxRows = 0
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucPermissions|FillUserSPR"

End Sub

Private Sub ACBCustMain_Click(ByVal Tool As ActiveBarLibraryCtl.Tool)

On Error GoTo ACBCLICK_ERROR
    
    Select Case Tool.ToolID
    
''        Case 1
        
''            AddNewRecord
            
        Case 2
            
            EditRecord
            
''        Case 3
            
''            FindRecord
            
''        Case 4
           
''            m_recSet.MoveFirst
''            FillScreenwithCurrentRecord
           
''        Case 5
        
''            If Not m_recSet.BOF Then
''                m_recSet.MovePrevious
''            End If
            
''            If m_recSet.BOF Then
''               m_recSet.MoveFirst
''            End If
            
''            FillScreenwithCurrentRecord
            
''        Case 6

''            If Not m_recSet.EOF Then
''                m_recSet.MoveNext
''            End If
            
''            If m_recSet.EOF Then
''                m_recSet.MoveLast
''            End If
            
''            FillScreenwithCurrentRecord

''        Case 7
 
''            m_recSet.MoveLast
''            FillScreenwithCurrentRecord

        Case 8

''            If CheckStartTimeDay Then
            
                CancelUpdate
                
''            End If
            
        Case 9
        
''            If CheckStartTimeDay Then
            
''                CommitWorkPeriodUpdate
                CommitUpdate
            
''            End If
            
            
''        Case 10
            
''            DeleteRecord
            
    End Select
    
Exit Sub

ACBCLICK_ERROR:
    
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftMain|ACBCustMain|Click"
    
End Sub


Public Sub CommitUpdate()

On Error GoTo LocalErr:

''Set m_Utility = New cUtility

''    With m_recSet
    
''        !Description = Trim(Text1(1).Text) 'Description. tkr
        
''        If optType(0).Value = True Then  'Type. tkr
''            !Type = 0
''        ElseIf optType(1).Value = True Then
''            !Type = 1
''        End If
        
        '
        ' General Tab. tkr
        '
    
''        !Minimum_OT = m_Utility.ConvertTimetoMinutes(dtpMinOvertime)  'Minimum Overtime
''        !Total_Hours = m_Utility.ConvertTimetoMinutes(dtpShiftHours) 'Total Hours this shift.
''        !Auto_Lunch = m_Utility.ConvertTimetoMinutes(dtpAutoLunchTime) 'Auto Lunch Time.
''        !Minimum_Hours_Lunch = m_Utility.ConvertTimetoMinutes(dtpMinHoursLunch) 'Min. Hours.

''        !creator = Trim(txtCreator)
''        !ID = Trim(txtShiftID)
        
''        .Update
        
''        If m_Mode = KAdd Then
''            .MoveLast
''        End If
        
        SaveUserSpr
        
''    End With
    
    SetEditMode False
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftCodeMain|CommitUpdate"
    
End Sub

Public Sub CancelUpdate()

On Error GoTo CANCELUPDATE_ERROR

    m_PermRecSet.CancelUpdate
    m_PermRecSet.Bookmark = m_CurrentBookmark
    FillScreenwithCurrentRecord
    
Exit Sub
    
CANCELUPDATE_ERROR:
 
    If Err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftCodeMain|CancelUpdate"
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
        gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftMain|EditRecord"
    End If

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
    
    frmMain.Enabled = editMode
''    frmStart.Enabled = editMode
''    frmEnd.Enabled = editMode
''    frmStart.Enabled = editMode
''    frmEnd.Enabled = editMode
''    frmExtra.Enabled = editMode
    SprOfficers.Enabled = editMode
''    cmdAdd.Enabled = editMode
''    cmdDelete.Enabled = editMode
    
''    EnableDisableButtons
    
End Sub

'-------------------------------------------------------------------------------------------
'
' Value is passed to this function from the User Maintenance or Employee Maintenance screen.
'   If value is zero, then it's from User; if value is one, then it's from Employee.
'
'-------------------------------------------------------------------------------------------

Public Function FillScreenwithCurrentRecord(Screen As Integer)

On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    SprOfficers.Enabled = True
    
    intScreen = Screen
    
    If intScreen = "0" Then
    
        FillUserSPR
        
    Else
    
        FillEmployeeSPR
        
    End If

Exit Function
    
FillScreenwithCurrentRecord_ERROR:
    
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftMain|FillScreenwithCurrentRecord", strSection
    m_ScreenUpdateInProcess = False
      
End Function

'-------------------------------------------------------------------------------------
'
' The purpose of this sub is to fill the user spread based on which permissions (users) are
' assigned to this employee.
'
'-------------------------------------------------------------------------------------

Public Sub FillEmployeeSPR()
Dim i, j As Integer
Dim DynArray() As String
Dim intC As Integer
Dim intI As Integer
Dim intK As Integer
Dim m_Utility As cUtility
Dim temp As Integer

On Error GoTo LocalErr:

        SprOfficers.MaxRows = 0
        intC = 2  'Skips Users_ID and Employee_ID fields. rdh
        
        If m_PermRecSet.BOF And m_PermRecSet.EOF Then Exit Sub

        '
        ' Run query to pull back all permissions assigned to the user. rdh
        '
        Set Employee_Permissions_MapRecSet = New ADODB.Recordset
        Employee_Permissions_MapRecSet.CursorLocation = adUseClient

        Employee_Permissions_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "Employee_Permissions where Employee_ID='" & m_PermRecSet!badge & "'", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        
        '
        ' Add Read/Write/Hide Values to Spread if the user has permissions. rdh
        '
                
        If Not (Employee_Permissions_MapRecSet.EOF And Employee_Permissions_MapRecSet.BOF) Then

            Employee_Permissions_MapRecSet.MoveFirst
            
            Do While Not Employee_Permissions_MapRecSet.EOF
                        
                SprOfficers.Col = 4
  
                If Trim(m_PermRecSet!badge) = Trim(Employee_Permissions_MapRecSet!Employee_ID) Then
                    
                    For intI = 1 To 18
                    
                        SprOfficers.MaxRows = SprOfficers.MaxRows + 1
                        SprOfficers.Row = SprOfficers.MaxRows
        
                        SprOfficers.Row = intI
                        
                        '
                        ' Read column. rdh
                        '
                        SprOfficers.Col = 2
                        SprOfficers.Text = Employee_Permissions_MapRecSet.Fields(intC).Value
                        intC = intC + 1
                        
                        '
                        ' Write column. rdh
                        '
                        SprOfficers.Col = 3
                        SprOfficers.Text = Employee_Permissions_MapRecSet.Fields(intC).Value
                        intC = intC + 1
                        
                        '
                        ' Hide column. rdh
                        '
                        SprOfficers.Col = 4
                        SprOfficers.Text = Employee_Permissions_MapRecSet.Fields(intC).Value
                        intC = intC + 1

                        '
                        ' Column Name column. rdh
                        '
                        SprOfficers.Col = 1
                 
                        Select Case intK
                            
                            Case 0
                                SprOfficers.Text = "Pay Date"
                            Case 1
                                SprOfficers.Text = "Scheduled Date In"
                            Case 2
                                SprOfficers.Text = "Scheduled Time In"
                            Case 3
                                SprOfficers.Text = "Actual Date In"
                            Case 4
                                SprOfficers.Text = "Actual Time In"
                            Case 5
                                SprOfficers.Text = "Pay Date In"
                            Case 6
                                SprOfficers.Text = "Pay Time In"
                            Case 7
                                SprOfficers.Text = "Scheduled Date Out"
                            Case 8
                                SprOfficers.Text = "Scheduled Time Out"
                            Case 9
                                SprOfficers.Text = "Actual Date Out"
                            Case 10
                                SprOfficers.Text = "Actual Time Out"
                            Case 11
                                SprOfficers.Text = "Pay Date Out"
                            Case 12
                                SprOfficers.Text = "Pay Time Out"
                            Case 13
                                SprOfficers.Text = "Paycode"
                            Case 14
                                SprOfficers.Text = "Clock Hours"
                            Case 15
                                SprOfficers.Text = "Department ID"
                            Case 16
                                SprOfficers.Text = "Memo"
                            Case 17
                                SprOfficers.Text = "State"
                                
                        End Select
                        
                        intK = intK + 1
                    Next
                    
                End If
                        
                Employee_Permissions_MapRecSet.MoveNext
                    
            Loop
    
         Else 'This user hasn't been set up before, so create defaults in the spread. tkr
    
                For intI = 1 To 18
             
                    SprOfficers.MaxRows = SprOfficers.MaxRows + 1
                    SprOfficers.Row = SprOfficers.MaxRows
                     
                    SprOfficers.Row = intI
                    SprOfficers.Col = 2
                    SprOfficers.Text = Unchecked
                    SprOfficers.Col = 3
                    SprOfficers.Text = Unchecked
                    SprOfficers.Col = 4
                    SprOfficers.Text = Unchecked

                    '
                    ' Column Name column. rdh
                    '
                    SprOfficers.Col = 1
            
                    Select Case intK
                       
                        Case 0
                            SprOfficers.Text = "Pay Date"
                        Case 1
                            SprOfficers.Text = "Scheduled Date In"
                        Case 2
                            SprOfficers.Text = "Scheduled Time In"
                        Case 3
                            SprOfficers.Text = "Actual Date In"
                        Case 4
                            SprOfficers.Text = "Actual Time In"
                        Case 5
                            SprOfficers.Text = "Pay Date In"
                        Case 6
                            SprOfficers.Text = "Pay Time In"
                        Case 7
                            SprOfficers.Text = "Scheduled Date Out"
                        Case 8
                            SprOfficers.Text = "Scheduled Time Out"
                        Case 9
                            SprOfficers.Text = "Actual Date Out"
                        Case 10
                            SprOfficers.Text = "Actual Time Out"
                        Case 11
                            SprOfficers.Text = "Pay Date Out"
                        Case 12
                            SprOfficers.Text = "Pay Time Out"
                        Case 13
                            SprOfficers.Text = "Paycode"
                        Case 14
                            SprOfficers.Text = "Clock Hours"
                        Case 15
                            SprOfficers.Text = "Department ID"
                        Case 16
                            SprOfficers.Text = "Memo"
                        Case 17
                            SprOfficers.Text = "State"
                           
                    End Select
                   
                    intK = intK + 1

             Next
    
         End If
        
Exit Sub
        
LocalErr:

    SprOfficers.MaxRows = 0
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucPermissions|FillUserSPR"

End Sub

Public Property Let PermRecSet(ByVal vNewValue As Variant)

    Set m_PermRecSet = vNewValue
    
End Property
