VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.OCX"
Begin VB.Form frmColSettings 
   Caption         =   "Hide/Unhide Columns"
   ClientHeight    =   5580
   ClientLeft      =   3300
   ClientTop       =   1815
   ClientWidth     =   4770
   Icon            =   "frmColSettings.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5580
   ScaleWidth      =   4770
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   5040
      Width           =   975
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   1920
      TabIndex        =   1
      Top             =   5040
      Width           =   975
   End
   Begin FPSpread.vaSpread sprPermissions 
      Height          =   4575
      Left            =   720
      TabIndex        =   0
      Top             =   240
      Width           =   3255
      _Version        =   196608
      _ExtentX        =   5741
      _ExtentY        =   8070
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
      SpreadDesigner  =   "frmColSettings.frx":030A
      VisibleCols     =   3
   End
End
Attribute VB_Name = "frmColSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Employee_Permissions_MapRecSet As ADODB.Recordset
Dim strSection As String
Private m_Utility As cUtility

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
        Employee_Permissions_MapRecSet.Fields(0) = Trim(gApp.UserID) 'Insert User ID into table. rdh
        
    End If
        
    '
    ' Send inserts to the database
    '
    
    For i = 1 To sprPermissions.MaxRows
    
        sprPermissions.Row = i
        
        sprPermissions.Col = 2 'Read column. rdh
        SelectedRow = CBool(sprPermissions.Value) 'Checking to make sure read property is checked. tkr
        intFieldNum = (CInt((i - 1) * 3 + sprPermissions.Col))
        Employee_Permissions_MapRecSet.Fields(intFieldNum) = sprPermissions.Text
        
        sprPermissions.Col = 3 'Write column. rdh
        intFieldNum = (CInt((i - 1) * 3 + sprPermissions.Col))
        Employee_Permissions_MapRecSet.Fields(intFieldNum) = sprPermissions.Text
        If Not SelectedRow Then 'If read isn't checked, see if write is checked. tkr
            
            SelectedRow = CBool(sprPermissions.Value)
            
        End If
        
        sprPermissions.Col = 4 'Hide column. rdh
        intFieldNum = (CInt((i - 1) * 3 + sprPermissions.Col))
        Employee_Permissions_MapRecSet.Fields(intFieldNum) = sprPermissions.Text
        If Not SelectedRow Then 'If read and write aren't checked, see if hide is checked. rdh
            
            SelectedRow = CBool(sprPermissions.Value)
            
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
Dim intC As Integer
Dim intI As Integer
Dim intK As Integer

On Error GoTo LocalErr:

        sprPermissions.MaxRows = 0
        intC = 2  'Skips Users_ID and Employee_ID fields. rdh

        '
        ' Run query to pull back all permissions assigned to the user. rdh
        '
        Set Employee_Permissions_MapRecSet = New ADODB.Recordset
        Employee_Permissions_MapRecSet.CursorLocation = adUseClient

        Employee_Permissions_MapRecSet.Open "Select * from " & gApp.Database.Identifier & "Employee_Permissions where Users_ID='" & Trim(gApp.UserID) & "'", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        
        '
        ' Add Read/Write/Hide Values to Spread if the user has permissions. rdh
        '
                
        If Not (Employee_Permissions_MapRecSet.EOF And Employee_Permissions_MapRecSet.BOF) Then

            Employee_Permissions_MapRecSet.MoveFirst
            sprPermissions.Col = 4

                For intI = 1 To 21
                
                    sprPermissions.MaxRows = sprPermissions.MaxRows + 1
                    sprPermissions.Row = sprPermissions.MaxRows
    
                    sprPermissions.Row = intI
                    
                    '
                    ' Read column. rdh
                    '
                    sprPermissions.Col = 2
                    sprPermissions.ColHidden = True
                    sprPermissions.Text = CInt(Employee_Permissions_MapRecSet.Fields(intC).Value)
                    intC = intC + 1
                    
                    '
                    ' Write column. rdh
                    '
                    sprPermissions.Col = 3
                    sprPermissions.ColHidden = True
                    sprPermissions.Text = CInt(Employee_Permissions_MapRecSet.Fields(intC).Value)
                    intC = intC + 1
                    
                    '
                    ' Hide column. rdh
                    '
                    sprPermissions.Col = 4
                    sprPermissions.Text = CInt(Employee_Permissions_MapRecSet.Fields(intC).Value)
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
                        sprPermissions.Text = "Department"
                    Case 19
                        sprPermissions.Text = "Memo"
                    Case 20
                        sprPermissions.Text = "State"
                End Select
                    
                    intK = intK + 1
                    
                Next

         Else 'This user hasn't been set up before, so create defaults in the spread. tkr
    
                For intI = 1 To 21
             
                    sprPermissions.MaxRows = sprPermissions.MaxRows + 1
                    sprPermissions.Row = sprPermissions.MaxRows
                     
                    sprPermissions.Row = intI
                    sprPermissions.Col = 2
                    sprPermissions.Text = Unchecked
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
                            sprPermissions.Text = "Department"
                        Case 19
                            sprPermissions.Text = "Memo"
                        Case 20
                            sprPermissions.Text = "State"
                    End Select
                   
                    intK = intK + 1

             Next
    
         End If
        
Exit Sub
        
LocalErr:

    sprPermissions.MaxRows = 0
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucPermissions|FillUserSPR"

End Sub

'-------------------------------------------------------------------------------------------
'
' Value is passed to this function from the User Maintenance or Employee Maintenance screen.
'
'-------------------------------------------------------------------------------------------

Public Function FillScreenwithCurrentRecord()

On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    sprPermissions.Enabled = True
    FillUserSPR
   
Exit Function
    
FillScreenwithCurrentRecord_ERROR:
    
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftMain|FillScreenwithCurrentRecord", strSection
      
End Function

Private Sub cmdCancel_Click()

On Error GoTo CANCELUPDATE_ERROR

    Me.Hide
    Unload Me
        
Exit Sub
    
CANCELUPDATE_ERROR:
 
    If Err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucShiftCodeMain|CancelUpdate"
    End If
    
End Sub

Private Sub cmdSave_Click()

    SaveUserSpr
    Me.Hide
    Unload Me
    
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
