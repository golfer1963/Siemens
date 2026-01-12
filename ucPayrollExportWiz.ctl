VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.UserControl ucPayrollExportWiz 
   ClientHeight    =   4650
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7425
   ScaleHeight     =   4650
   ScaleWidth      =   7425
   Begin VB.CommandButton cmdPrevious 
      Caption         =   "< Previous"
      Enabled         =   0   'False
      Height          =   375
      Left            =   4320
      TabIndex        =   8
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton cmdFinish 
      Caption         =   "Finish"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6240
      TabIndex        =   7
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   375
      Left            =   5280
      TabIndex        =   6
      Top             =   3960
      Width           =   975
   End
   Begin VB.Frame frSummary 
      Caption         =   "Summary"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3732
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   7095
      Begin VB.OptionButton Option1 
         Caption         =   "Workday Export"
         Height          =   252
         Index           =   2
         Left            =   3360
         TabIndex        =   12
         Top             =   2160
         Width           =   2292
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Contractors"
         Height          =   252
         Index           =   1
         Left            =   3360
         TabIndex        =   10
         Top             =   1680
         Width           =   2292
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Hourly Employees"
         Height          =   252
         Index           =   0
         Left            =   3360
         TabIndex        =   9
         Top             =   1200
         Value           =   -1  'True
         Width           =   2292
      End
      Begin VB.TextBox txtSumStartdate 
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
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox txtSumStopdate 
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
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   1680
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Summary of your selection."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2310
         TabIndex        =   5
         Top             =   480
         Width           =   2835
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Start Date:"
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
         Left            =   480
         TabIndex        =   4
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "End Date:"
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
         Left            =   480
         TabIndex        =   3
         Top             =   1680
         Width           =   975
      End
   End
   Begin TLEnterprise.ucPayrollDatePicker ucDatePicker1 
      Height          =   3735
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   7095
      _ExtentX        =   12303
      _ExtentY        =   6588
   End
   Begin ComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   1
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ucPayrollExportWiz.ctx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ucPayrollExportWiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Private stepCounter As Integer
Private m_WhereClause As String
Private m_StartDate As String
Private m_EndDate As String
Private m_BatchId As String
Private m_UserSet As Boolean
Private m_sValue As String
Private m_sValueFilter As String
Private m_bFoundSome As Boolean
Private m_BadgeWhereClause As String
Private m_Hourly As Integer

Private m_colSourceId As Collection
Private m_colValueId As Collection

Private m_Utility As cUtility

Private m_recSet As ADODB.Recordset
Private User_Emp_MapRecSet As ADODB.Recordset
Private Employee_RecSet As ADODB.Recordset
Private m_DeptRecSet As ADODB.Recordset
Private m_ADOConnection As ADODB.Connection
Private m_PayPeriodRecSet As ADODB.Recordset

Public Property Get BatchID() As Variant

    BatchID = m_BatchId
    
End Property

Public Property Let ADOConnection(ByVal vNewValue As Variant)

    Set m_ADOConnection = vNewValue

End Property

Public Property Get DeptRecSet() As Variant

    DeptRecSet = m_DeptRecSet
    
End Property

Public Property Get UserSet() As Variant

    UserSet = m_UserSet
    
End Property


Public Sub ValueComboToggle()


End Sub


Private Sub cmdFinish_Click()

    m_UserSet = True
    Parent.Hide
    
End Sub

Private Sub cmdNext_Click()

    stepCounter = stepCounter + 1
    ShowPanel
                
End Sub

Private Sub cmdPrevious_Click()

    stepCounter = stepCounter - 1
    ShowPanel

End Sub

Public Sub StartProc()
Dim i As Integer

Dim tempitem As listitem

    Set m_Utility = New cUtility

    ucDatePicker1.Top = 10
    ucDatePicker1.Left = 10
    frSummary.Top = 10
    frSummary.Left = 10
    ucDatePicker1.FillPayPeriodCombo
    stepCounter = 1
    ucDatePicker1.StartProc
    m_StartDate = ucDatePicker1.StartDate
    m_EndDate = ucDatePicker1.EndDate
    ucDatePicker1.FillPayPeriodCombo

    ShowPanel
    
End Sub

Public Property Get WhereClause() As Variant

    WhereClause = m_WhereClause
    
End Property

Public Sub ShowPanel()

Select Case stepCounter

        
    Case 1 'date frame
        
        ucDatePicker1.Visible = True
        frSummary.Visible = False
        cmdNext.Enabled = True
        cmdPrevious.Enabled = False
        cmdFinish.Enabled = False
        
        
    Case 2 'summary frame
        
        FillSummaryPanel
        frSummary.Visible = True
        ucDatePicker1.Visible = False
        cmdNext.Enabled = False
        cmdPrevious.Enabled = True
        cmdFinish.Enabled = True
        
End Select
    
End Sub

Public Sub InitListboxes()
Dim tempitem As listitem
    
    stepCounter = 1
    ShowPanel
    
    '
    ' load employees into employee list box
    '
    
    
End Sub

Public Sub FillSummaryPanel()
Dim tempitem As listitem
Dim tempitem2 As listitem

On Error GoTo LocalErr:
    
    txtSumStartdate.Text = ucDatePicker1.StartDate
    txtSumStopdate.Text = ucDatePicker1.EndDate
    
Exit Sub

LocalErr:

    MsgBox Error

End Sub

Public Sub ClearLists()

    
End Sub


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
    
    rsParam.Open strSQL, m_ADOConnection
    
    CmbCtrl.Clear
    
    If rsParam.BOF = True And rsParam.EOF = True Then
        PopComboBoxTwoFields = False
        m_bFoundSome = False
        Exit Function
    End If
    
    m_bFoundSome = True
    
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

    '''gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucImportWiz|PopComboBoxTwoFields"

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
    
    rsParam.Open strSQL, m_ADOConnection
    
    CmbCtrl.Clear
    
    If rsParam.BOF = True And rsParam.EOF = True Then
        PopComboBoxOneField = False
        m_bFoundSome = False
        Exit Function
    End If
    
    m_bFoundSome = True
    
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
    
    'Debug.Print m_colValueId.item(1)
    
    PopComboBoxOneField = True
    rsParam.Close
    
Exit Function

LocalErr:

    '''gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucImportWiz|PopComboBoxOneField"

End Function

Public Property Get StartDate() As Variant

    StartDate = ucDatePicker1.StartDate
    
End Property


Public Property Get EndDate() As Variant

    EndDate = ucDatePicker1.EndDate
    
End Property

Public Property Get BadgeWhereClause() As String

    BadgeWhereClause = m_BadgeWhereClause
    
End Property

Private Sub txtCodes_LostFocus(Index As Integer)
End Sub


Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    ucDatePicker1.PayPeriodRecSet = vNewValue

End Property

Public Property Get WeekNo() As Variant
    
End Property

Public Property Let WeekNo(ByVal vNewValue As Variant)

End Property

Public Property Get Hourly() As Integer

    Hourly = m_Hourly
    
End Property

Private Sub Option1_Click(Index As Integer)

    m_Hourly = Index

End Sub

