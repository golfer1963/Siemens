VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.UserControl ucShiftDiff 
   ClientHeight    =   7545
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11100
   ScaleHeight     =   7545
   ScaleWidth      =   11100
   Begin VB.Frame frShiftDiffGroup 
      Height          =   6495
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   10815
      Begin VB.Frame Frame3 
         Caption         =   "Shift Differential Items"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4935
         Left            =   240
         TabIndex        =   5
         Top             =   1320
         Width           =   10335
         Begin VB.CommandButton cmdDeleteSDItem 
            Caption         =   "&Delete Item"
            Height          =   375
            Left            =   8760
            TabIndex        =   9
            Top             =   4080
            Width           =   1215
         End
         Begin VB.CommandButton cmdAddSDItem 
            Caption         =   "&Add Item"
            Height          =   375
            Left            =   7440
            TabIndex        =   8
            Top             =   4080
            Width           =   1215
         End
         Begin FPSpread.vaSpread sprSDItem 
            Height          =   3615
            Left            =   240
            TabIndex        =   6
            Top             =   360
            Width           =   9855
            _Version        =   196608
            _ExtentX        =   17383
            _ExtentY        =   6376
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
            MaxCols         =   9
            MaxRows         =   1
            ScrollBars      =   2
            SpreadDesigner  =   "ucShiftDiff.ctx":0000
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   240
         TabIndex        =   2
         Top             =   120
         Width           =   10455
         Begin VB.TextBox txtSDGroupId 
            Height          =   375
            Left            =   9120
            TabIndex        =   7
            Top             =   600
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.TextBox txtDescription 
            Height          =   315
            Left            =   360
            TabIndex        =   3
            Top             =   480
            Width           =   4095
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
            Left            =   360
            TabIndex        =   4
            Top             =   240
            Width           =   1020
         End
      End
   End
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6375
      _LayoutVersion  =   1
      _ExtentX        =   11245
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucShiftDiff.ctx":03EE
   End
End
Attribute VB_Name = "ucShiftDiff"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_SDGroupRecSet As ADODB.Recordset
Private m_SDItemRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset

Private m_Mode As Integer

Private m_CurrentBookmark As Variant
Private m_Utility As cUtility
Private m_frmDays As frmShiftDiffDays

Private m_colDays As Collection
Private colTextBox As Collection
Private colFrame As Collection

Private Const KOff = 0
Private Const KAdd = 1
Private Const KEdit = 2


Public Sub SetToBookMark()

On Error GoTo SetToBookMark_ERROR

    Me.EnableDisableButtons
    If Not (m_SDGroupRecSet.EOF And m_SDGroupRecSet.BOF) Then
        m_SDGroupRecSet.MoveFirst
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
        
            m_SDGroupRecSet.MoveFirst

            FillScreenwithCurrentRecord
            
        Case 4
        
            If Not m_SDGroupRecSet.BOF Then
                m_SDGroupRecSet.MovePrevious
            End If
            
            If m_SDGroupRecSet.BOF Then
               m_SDGroupRecSet.MoveFirst
            End If
            
            FillScreenwithCurrentRecord
            
        Case 5
        
            If Not m_SDGroupRecSet.EOF Then
                m_SDGroupRecSet.MoveNext
            End If
            
            If m_SDGroupRecSet.EOF Then
                m_SDGroupRecSet.MoveLast
            End If

            FillScreenwithCurrentRecord
            
        Case 6
        
            m_SDGroupRecSet.MoveLast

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
    err.Description, "ucShiftDiff|ACBCustMain|Click"
    
End Sub

Public Sub FillScreenwithCurrentRecord()
Dim i As Integer

    On Error GoTo FillScreenwithCurrentRecord_ERROR
    
    With m_SDGroupRecSet
    
        If Not (.EOF And .BOF) Then
        
            SetTextBoxes
            
        Else
        
            ClearScreen
            
        End If
        
    End With
        
    FillShiftDiffItemSpread

Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    If err = 40009 Then
        ClearScreen
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucShiftDiff|FillScreenwithCurrentRecord"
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
    
    m_SDGroupRecSet.AddNew
    
    ClearScreen

    txtDescription.SetFocus
    
Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucShiftDiff|InitScreen"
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
        txtSDGroupId = GetLastIdValue
    End If

    With m_SDGroupRecSet
        
        SaveTextBoxes
        
        .Update
        
        SaveSDItemSpread
        
        'i = .AbsolutePosition
        
        '.Requery

        '.Move i - 1
            
        If m_Mode = KAdd Then
            .MoveLast
        End If
    
    End With
    
    SetEditMode False
    
Exit Sub
CommitUpdate_ERROR:

    gApp.ErrorHandler.HandleError err.Number, _
    err.Description, "ucShiftDiff|CommitUpdate"
          
End Sub
Public Function DataValidation() As Boolean

    With m_SDGroupRecSet
    
        If txtDescription = "" Then
            MsgBox ("A description is required before saving.")
            txtDescription.SetFocus
            txtDescription.SelStart = 0
            txtDescription.SelLength = Len(Trim(txtDescription.Text))
            DataValidation = False
            Exit Function
        End If
        
    End With

    DataValidation = True
    
End Function

Public Function GetLastIdValue() As Long

Dim strSQL As String
Dim RsSDGroupId As ADODB.Recordset
Dim i As Integer
Dim temp As String

On Error GoTo GetLastIdValue_ERROR

Set RsSDGroupId = New ADODB.Recordset

RsSDGroupId.CursorLocation = adUseClient
RsSDGroupId.CursorType = adOpenStatic
RsSDGroupId.LockType = adLockReadOnly

strSQL = "Select max(id) from SHIFTDIFF_GROUP"

RsSDGroupId.Open strSQL, gApp.Database.ADOConnection
temp = RsSDGroupId.RecordCount

If Not (RsSDGroupId.BOF = True And RsSDGroupId.EOF = True) Then
    If IsNull(RsSDGroupId.Fields(0)) Then
        GetLastIdValue = 1
    Else
        GetLastIdValue = RsSDGroupId.Fields(0) + 1
    End If
End If

Exit Function
GetLastIdValue_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|GetLastIdValue"
    
End Function

Public Sub CancelUpdate()

    On Error GoTo CANCELUPDATE_ERROR

    m_SDGroupRecSet.CancelUpdate
    
    SetEditMode False
    
    m_SDGroupRecSet.Bookmark = m_CurrentBookmark
    
    FillScreenwithCurrentRecord
    
    Exit Sub
    
CANCELUPDATE_ERROR:
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, _
        err.Description, "ucShiftDiff|CancelUpdate"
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
        err.Description, "ucShiftDiff|EditRecord"
    End If

End Sub


Public Sub InitScreen()

On Error GoTo InitScreen_ERROR

    m_SDGroupRecSet.MoveFirst
    FillScreenwithCurrentRecord
    
Exit Sub

InitScreen_ERROR:

    If err = 3021 Then
    
    Else
       gApp.ErrorHandler.HandleError err.Number, _
       err.Description, "ucShiftDiff|InitScreen"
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
  
    If gApp.UserObject.ShiftDiff = 1 Then 'Read Only permissions
    
        If Not (m_SDGroupRecSet.EOF And m_SDGroupRecSet.BOF) Then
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
                
    Else   ' Full Access permissions
    
        If Not (m_SDGroupRecSet.EOF And m_SDGroupRecSet.BOF) Then 'Records are present
            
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
    
    m_SDGroupRecSet.Delete
          
    DeleteShiftDiff_Item
    
    '
    ' Move to next record
    '
    If m_SDGroupRecSet.EOF = True Then
        m_SDGroupRecSet.MoveLast
    Else
        m_SDGroupRecSet.MoveNext
        If m_SDGroupRecSet.EOF Then
            On Error Resume Next
            m_SDGroupRecSet.MoveLast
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
    
    positionsColl.Add 1
    
    frmFind.SetValues headersColl, positionsColl, m_SDGroupRecSet
            
    frmFind.Show 1
    Unload frmFind
    
    If frmFind.UserSet Then
        Me.FillScreenwithCurrentRecord
    End If
    
End Sub

Public Sub CheckIfDirty()
Dim result As Integer

    If m_Mode <> KOff Then
        result = MsgBox("Do want to save your changes to Shift Differential?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub

Public Sub SetTextBoxes()

On Error GoTo LocalErr

    With m_SDGroupRecSet
        
        txtSDGroupId = Trim(!ID)
        txtDescription = Trim(!Description)
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|SetTextBoxes"

End Sub

Public Sub SaveTextBoxes()

Dim tempPoints As String
Dim temp As String

On Error GoTo LocalErr

    With m_SDGroupRecSet
    
        !ID = Trim(txtSDGroupId)
        !Description = Trim(txtDescription)
        
    End With

Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucShiftDiff|SaveTextBoxes"

End Sub

Public Sub ClearScreen()

Dim objTextBox As TextBox

On Error GoTo ClearScreen_ERROR
    
    For Each objTextBox In colTextBox
        objTextBox.Text = ""
    Next
        
    sprSDItem.MaxRows = 0

Exit Sub

ClearScreen_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|ClearScreen"

End Sub
Public Sub SetPaycode(PayCode As String)

Dim i As Integer

    '
    ' set regular hours combo
    '
    
    sprSDItem.TypeComboBoxCurSel = 0
    
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then
    
       m_PayCodeRecSet.MoveFirst
       i = 1
       
        Do While Not m_PayCodeRecSet.EOF
    
            If Trim(m_PayCodeRecSet!PayCode) = Trim(PayCode) Then
                sprSDItem.TypeComboBoxCurSel = i
                Exit Do
            End If
        
           m_PayCodeRecSet.MoveNext
           i = i + 1
    
       Loop
        
   End If
   
End Sub

Public Function GetPayCodesForCombo() As String

Dim i As Integer
Dim holder As String
    
    m_PayCodeRecSet.MoveFirst
    
    holder = "*Default" & Chr(9)
    
    Do While Not m_PayCodeRecSet.EOF
        holder = holder + Trim(m_PayCodeRecSet!Description) + Chr(9)
        m_PayCodeRecSet.MoveNext
    Loop
    
    holder = Left(holder, Len(holder) - 1)
    GetPayCodesForCombo = holder
    
End Function

Private Sub txtDescription_GotFocus()

    txtDescription.SelStart = 0
    txtDescription.SelLength = Len(Trim(txtDescription.Text))
    
End Sub

Public Property Let ShiftDiffGroupRecSet(ByVal vNewValue As Variant)

    Set m_SDGroupRecSet = vNewValue

End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property

Public Sub DeleteShiftDiff_Item()

Dim sSql As String

    sSql = "delete from " & gApp.Database.Identifier & "SHIFTDIFF_ITEM "
    sSql = sSql & "where group_id = '" & txtSDGroupId & "'"

    gApp.Database.ADOConnection.Execute sSql
    
End Sub


Public Sub StartProc()
    
    Set colFrame = New Collection
        colFrame.Add frShiftDiffGroup

    Set colTextBox = New Collection
        colTextBox.Add txtDescription
                        
    SetEditMode KOff

    If Not (m_SDGroupRecSet.BOF And m_SDGroupRecSet.EOF) Then
    
        m_SDGroupRecSet.MoveFirst
        FillScreenwithCurrentRecord
        
    End If

End Sub


Private Sub sprSDItem_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)

Dim cItem As cDayItem

On Error GoTo Button_Click_ERROR:

    frmShiftDiffDays.ClearCheckBoxes
    
    Set cItem = GetCollItem(Row)
    
    frmShiftDiffDays.Sunday = cItem.Sunday
    frmShiftDiffDays.Monday = cItem.Monday
    frmShiftDiffDays.Tuesday = cItem.Tuesday
    frmShiftDiffDays.Wednesday = cItem.Wednesday
    frmShiftDiffDays.Thursday = cItem.Thursday
    frmShiftDiffDays.Friday = cItem.Friday
    frmShiftDiffDays.Saturday = cItem.Saturday

    frmShiftDiffDays.Show 1
    
    cItem.Sunday = frmShiftDiffDays.Sunday
    cItem.Monday = frmShiftDiffDays.Monday
    cItem.Tuesday = frmShiftDiffDays.Tuesday
    cItem.Wednesday = frmShiftDiffDays.Wednesday
    cItem.Thursday = frmShiftDiffDays.Thursday
    cItem.Friday = frmShiftDiffDays.Friday
    cItem.Saturday = frmShiftDiffDays.Saturday
    
    sprSDItem.Col = 2
    sprSDItem.Row = Row
    sprSDItem.Text = CreateDayString(AddItemToColl(cItem.Sunday, _
                                        cItem.Monday, cItem.Tuesday, _
                                        cItem.Wednesday, cItem.Thursday, _
                                        cItem.Friday, cItem.Saturday))

Exit Sub

Button_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|Button_Click"

End Sub

Private Sub sprSDItem_DblClick(ByVal Col As Long, ByVal Row As Long)

    sprSDItem_ButtonClicked Col, Row, 0
    
End Sub

Public Function CreateDayString(cItem As cDayItem) As String

On Error GoTo CreateDayString_ERROR:

    CreateDayString = ""
    
    With m_SDItemRecSet
    
        If cItem.Sunday = 1 Then
            CreateDayString = CreateDayString & "Su,"
        End If
        If cItem.Monday = 1 Then
            CreateDayString = CreateDayString & "M,"
        End If
        If cItem.Tuesday = 1 Then
            CreateDayString = CreateDayString & "T,"
        End If
        If cItem.Wednesday = 1 Then
            CreateDayString = CreateDayString & "W,"
        End If
        If cItem.Thursday = 1 Then
            CreateDayString = CreateDayString & "Th,"
        End If
        If cItem.Friday = 1 Then
            CreateDayString = CreateDayString & "F,"
        End If
        If cItem.Saturday = 1 Then
            CreateDayString = CreateDayString & "Sa,"
        End If
        
    End With
    
    If Not Trim(CreateDayString) = "" Then
        CreateDayString = Left(Trim(CreateDayString), Len(Trim(CreateDayString)) - 1)
    End If
    
Exit Function

CreateDayString_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|CreateDayString"

End Function



Public Sub SaveSDItemSpread()

Dim cItem As cDayItem

Dim iDays As Integer
Dim sStartTime As String
Dim sEndTime As String
Dim sDiffStartTime As String
Dim iMinHrsWorked As Integer
Dim iMinHrsShift As Integer
Dim sPayCode As String
Dim sShiftDiffCode As String

Dim i As Integer
Dim sSql As String

On Error GoTo SaveSDItemSpread_ERROR
    
    DeleteShiftDiff_Item
    
    With sprSDItem
    
        For i = 1 To .MaxRows
        
            
            .Row = i
            Set cItem = GetCollItem(.Row)
            
            .Col = 3
            sStartTime = m_Utility.ConvertTimetoMinutesAMPM(.Text)

            .Col = 4
            sEndTime = m_Utility.ConvertTimetoMinutesAMPM(.Text)
            
            .Col = 5
            sDiffStartTime = m_Utility.ConvertTimetoMinutesAMPM(.Text)

            .Col = 6
            iMinHrsWorked = m_Utility.ConvertTimetoMinutes(.Text)
            
            .Col = 7
            iMinHrsShift = m_Utility.ConvertTimetoMinutes(.Text)
            
            .Col = 8
            If .TypeComboBoxCurSel = 0 Then
                sPayCode = "Null"
            Else
                m_PayCodeRecSet.MoveFirst
                m_PayCodeRecSet.Move sprSDItem.TypeComboBoxCurSel - 1
                sPayCode = m_PayCodeRecSet!PayCode
            End If
            
            .Col = 9
            sShiftDiffCode = .Text

            sSql = "insert into " + gApp.Database.Identifier + "SHIFTDIFF_ITEM "
            sSql = sSql & "(group_id,sunday,monday,tuesday,wednesday,thursday,"
            sSql = sSql & "friday,saturday,start_time,end_time,diffstart_time,"
            sSql = sSql & "minhours_worked,minhours_shift,paycode,shiftdiffcode)"
            sSql = sSql & " values (" & Trim(m_SDGroupRecSet!ID) & ","
            sSql = sSql & "" & cItem.Sunday & ","
            sSql = sSql & "" & cItem.Monday & ","
            sSql = sSql & "" & cItem.Tuesday & ","
            sSql = sSql & "" & cItem.Wednesday & ","
            sSql = sSql & "" & cItem.Thursday & ","
            sSql = sSql & "" & cItem.Friday & ","
            sSql = sSql & "" & cItem.Saturday & ","
            sSql = sSql & "'" & Trim(sStartTime) & "',"
            sSql = sSql & "'" & Trim(sEndTime) & "',"
            sSql = sSql & "'" & Trim(sDiffStartTime) & "',"
            sSql = sSql & "" & iMinHrsWorked & ","
            sSql = sSql & "" & iMinHrsShift & ","
            sSql = sSql & "'" & Trim(sPayCode) & "',"
            sSql = sSql & "'" & Trim(sShiftDiffCode) & "')"
            
            gApp.Database.ADOConnection.Execute sSql

        Next i
        
    End With
    
Exit Sub

SaveSDItemSpread_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|SaveSDItemSpread"
    
End Sub

Public Sub FillShiftDiffItemSpread()

Dim strSQL As String


On Error GoTo LocalErr

    Set m_Utility = New cUtility

    sprSDItem.MaxRows = 0
    
    If Not (m_SDGroupRecSet.BOF And m_SDGroupRecSet.EOF) Then
    
        Set m_SDItemRecSet = Nothing
        Set m_SDItemRecSet = New ADODB.Recordset
        
        m_SDItemRecSet.CursorLocation = adUseClient
        m_SDItemRecSet.CursorType = adOpenStatic
        m_SDItemRecSet.LockType = adLockReadOnly
        
        strSQL = "Select * from SHIFTDIFF_ITEM where "
        strSQL = strSQL & "group_id = " & Trim(m_SDGroupRecSet!ID) & " order by id"
        
        m_SDItemRecSet.Open strSQL, gApp.Database.ADOConnection
        
        If m_SDItemRecSet.EOF And m_SDItemRecSet.BOF Then
            Exit Sub
        End If
        
        InstanceColl
        
        m_SDItemRecSet.MoveFirst
        
        With sprSDItem
            
            Do While Not m_SDItemRecSet.EOF
            
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                                
                .Col = 2
                .CellType = CellTypeEdit
                .TypeMaxEditLen = 20
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Lock = True
                .Text = CreateDayString(AddItemToColl(m_SDItemRecSet!Sunday, _
                                        m_SDItemRecSet!Monday, m_SDItemRecSet!Tuesday, _
                                        m_SDItemRecSet!Wednesday, m_SDItemRecSet!Thursday, _
                                        m_SDItemRecSet!Friday, m_SDItemRecSet!Saturday))
                
                .Col = 3
                .CellType = CellTypeTime
                .TypeTime24Hour = TypeTime24Hour12HourClock
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Text = m_Utility.ConvertMinutestoTimeAMPM(m_SDItemRecSet!Start_Time)
                
                .Col = 4
                .CellType = CellTypeTime
                .TypeTime24Hour = TypeTime24Hour12HourClock
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Text = m_Utility.ConvertMinutestoTimeAMPM(m_SDItemRecSet!end_time)
                
                .Col = 5
                .CellType = CellTypeTime
                .TypeTime24Hour = TypeTime24Hour12HourClock
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Text = m_Utility.ConvertMinutestoTimeAMPM(m_SDItemRecSet!diffstart_time)
                
                .Col = 6
                .CellType = CellTypeTime
                .TypeTime24Hour = TypeTime24Hour24HourClock
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Text = m_Utility.ConvertMinutestoTime(m_SDItemRecSet!minhours_worked)

                .Col = 7
                .CellType = CellTypeTime
                .TypeTime24Hour = TypeTime24Hour24HourClock
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Text = m_Utility.ConvertMinutestoTime(m_SDItemRecSet!minhours_shift)

                .Col = 8
                .CellType = CellTypeComboBox
                .TypeHAlign = TypeHAlignCenter
                .TypeComboBoxList = GetPayCodesForCombo
                .UserResizeCol = UserResizeOn
                If IsNull(m_SDItemRecSet!PayCode) Then
                    .TypeComboBoxCurSel = 0
                Else
                    SetPaycode m_SDItemRecSet!PayCode
                End If
                
                .Col = 9
                .CellType = CellTypeEdit
                .TypeHAlign = TypeHAlignCenter
                .UserResizeCol = UserResizeOn
                .Text = Trim(m_SDItemRecSet!shiftdiffcode)
                                
                m_SDItemRecSet.MoveNext
                        
            Loop
        
        End With
    
    End If
    
Exit Sub

LocalErr:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|FillAddOnSpread"

End Sub

Private Sub cmdAddSDItem_Click()

On Error GoTo cmdAddSDItem_Click_ERROR

    If sprSDItem.MaxRows = 0 Then
        InstanceColl
    End If
    
    InsertRowShiftDiffItemSpr
    
    With sprSDItem
    
        .Row = .MaxRows
        
        .Col = 2
        .CellType = CellTypeEdit
        .TypeMaxEditLen = 20
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Lock = True
        .Text = CreateDayString(AddItemToColl(1, 1, 1, 1, 1, 1, 1))
        
        .Col = 3
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour12HourClock
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = m_Utility.ConvertMinutestoTimeAMPM(0)
        
        .Col = 4
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour12HourClock
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = m_Utility.ConvertMinutestoTimeAMPM(0)
        
        .Col = 5
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour12HourClock
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = m_Utility.ConvertMinutestoTimeAMPM(0)
        
        .Col = 6
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour24HourClock
        .TypeMaxEditLen = 6
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = "00:00"
        
        .Col = 7
        .CellType = CellTypeTime
        .TypeTime24Hour = TypeTime24Hour24HourClock
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = "00:00"

        .Col = 8
        .CellType = CellTypeComboBox
        .TypeHAlign = TypeHAlignCenter
        .TypeComboBoxList = GetPayCodesForCombo
        .UserResizeCol = UserResizeOn
        .TypeComboBoxCurSel = 0
        
        .Col = 9
        .CellType = CellTypeEdit
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = ""

    End With
   
Exit Sub

cmdAddSDItem_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|cmdAddSDItem_Click"

End Sub

Public Sub InsertRowShiftDiffItemSpr()

    With sprSDItem
    
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
    End With

End Sub

Private Sub cmdDeleteSDItem_Click()
    
On Error GoTo cmdDeleteSDItem_Click_ERROR:

    If sprSDItem.SelBlockRow = 0 Then
        Exit Sub
    End If
    
    sprSDItem.Row = sprSDItem.SelBlockRow
    sprSDItem.Action = 5
    sprSDItem.MaxRows = sprSDItem.MaxRows - 1
    
Exit Sub

cmdDeleteSDItem_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "ucShiftDiff|cmdDeleteSDItem_Click"

End Sub


Public Function CollCount() As Integer

    CollCount = m_colDays.Count

End Function

Public Function GetCollItem(i As Long) As cDayItem

    Set GetCollItem = m_colDays.item(i)
    
End Function

Private Sub InstanceColl()
    
    Set m_colDays = New Collection

End Sub

Public Function AddItemToColl(iSunday As Long, iMonday As Long, _
                         iTuesday As Long, iWednesday As Long, _
                         iThursday As Long, iFriday As Long, _
                         iSaturday As Long) As cDayItem

Dim cItem As cDayItem
    
    Set cItem = New cDayItem
    
    cItem.Sunday = iSunday
    cItem.Monday = iMonday
    cItem.Tuesday = iTuesday
    cItem.Wednesday = iWednesday
    cItem.Thursday = iThursday
    cItem.Friday = iFriday
    cItem.Saturday = iSaturday
    
    m_colDays.Add cItem
    
    Set AddItemToColl = cItem
    
End Function



