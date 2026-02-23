VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ucJobMain 
   ClientHeight    =   7425
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10005
   ScaleHeight     =   7425
   ScaleWidth      =   10005
   Begin VB.Frame frJob 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   9375
      Begin MSMask.MaskEdBox txtItem 
         Height          =   375
         Index           =   0
         Left            =   2640
         TabIndex        =   2
         Top             =   360
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   40
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtItem 
         Height          =   375
         Index           =   1
         Left            =   2640
         TabIndex        =   3
         Top             =   840
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   5
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtItem 
         Height          =   372
         Index           =   2
         Left            =   2640
         TabIndex        =   4
         Top             =   1320
         Width           =   612
         _ExtentX        =   1085
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   5
         Format          =   "$#,##0.00;($#,##0.00)"
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Job Description:"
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
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Job ID:"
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
         Left            =   720
         TabIndex        =   6
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label lbCustsetup 
         Alignment       =   1  'Right Justify
         Caption         =   "Pay Differential:"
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
         Index           =   1
         Left            =   720
         TabIndex        =   5
         Top             =   1320
         Width           =   1692
      End
   End
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7455
      _LayoutVersion  =   1
      _ExtentX        =   13150
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucJobMain.ctx":0000
   End
End
Attribute VB_Name = "ucJobMain"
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
            


    End Select
        
Exit Sub

ACBCLICK_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|ACBCustMain|Click"
    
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
            
        txtItem(0).Text = m_recSet!Description
        txtItem(1).Text = m_recSet!job_code
        txtItem(2).Text = Format(m_recSet!job_diff, "00.00")
 
        Else
            
            For i = 0 To 1
                txtItem(i).Text = ""
            Next i
            
            txtItem(2).Text = "00.00"
                        
        End If
        
    End With
        
Exit Sub
    
FillScreenwithCurrentRecord_ERROR:

    If err = 40009 Then
        For i = 0 To 2
            txtItem(i).Text = ""
        Next i
        
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|FillScreenwithCurrentRecord"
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
    '
    ' Set buttons to edit mode
    '
    
    SetEditMode KAdd
    
    '
    ' Set record to add mode
    '
    
    m_recSet.AddNew
    
    For i = 0 To 1
        txtItem(i).Text = ""
    Next i
    
    If txtItem(0).Visible Then
        txtItem(0).SetFocus
    End If
    
Exit Sub
    
ADDNEWRECORD_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|InitScreen"
    End If
          
End Sub

Public Sub CommitUpdate()
Dim i As Integer

On Error GoTo CommitUpdate_ERROR

    With m_recSet
    
        m_recSet!Description = txtItem(0).Text
        m_recSet!job_code = txtItem(1).Text
        m_recSet!job_diff = txtItem(2).Text
                        
        .Update
        
        If m_Mode = KAdd Then
            .MoveLast
        End If
        
    End With
    

    SetEditMode False
    Exit Sub
    
CommitUpdate_ERROR:

    If err = 3021 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|CommitUpdate"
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
 
    If err = 3021 Or 13 Then
        Resume Next
    Else
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|CancelUpdate"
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
        gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|EditRecord"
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
       gApp.ErrorHandler.HandleError err.Number, err.Description, "ucDeptMain|InitScreen"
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
  
    If gApp.UserObject.PayOfficer = 0 Then 'Read Only
    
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
            ACBCustMain.Tools(0).Enabled = True
        Else
            'No Records present- Empty Record Set
            For i = 1 To 9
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

    headersColl.Add "Description"
    headersColl.Add "Job ID"
    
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
        result = MsgBox("Do want to save your changes to jobs?", 36)
        
        If result = 6 Then
            CommitUpdate
        Else
            CancelUpdate
        End If
        
    End If

End Sub



Public Sub StartProc()

    SetEditMode KOff
    InitScreen
    
End Sub





Public Property Let JobCodeRecSet(ByVal vNewValue As Variant)

    Set m_recSet = vNewValue

End Property



Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property


