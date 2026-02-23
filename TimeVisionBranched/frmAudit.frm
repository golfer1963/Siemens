VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.OCX"
Begin VB.Form frmAudit 
   Caption         =   "Audit Trail"
   ClientHeight    =   4005
   ClientLeft      =   795
   ClientTop       =   1035
   ClientWidth     =   10620
   Icon            =   "frmAudit.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4005
   ScaleWidth      =   10620
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdprint 
      Caption         =   "Print"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   375
      Left            =   9240
      TabIndex        =   1
      Top             =   3480
      Width           =   1095
   End
   Begin FPSpread.vaSpread sprAudit 
      Height          =   3135
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   10095
      _Version        =   196608
      _ExtentX        =   17806
      _ExtentY        =   5530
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
      MaxCols         =   7
      MaxRows         =   1
      ShadowText      =   -2147483641
      SpreadDesigner  =   "frmAudit.frx":030A
      UserResize      =   2
   End
End
Attribute VB_Name = "frmAudit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Utility As cUtility
Private m_RowID As Long
Private m_AuditRecSet As ADODB.Recordset
Private m_DHERecSet As ADODB.Recordset
Private m_UserRecSet As ADODB.Recordset

Private Sub cmdprint_Click()

On Error GoTo cmdprint_Click_ERROR

    sprAudit.PrintType = SS_PRINT_ALL
    sprAudit.Action = SS_ACTION_SMARTPRINT
    
    Exit Sub
    
cmdprint_Click_ERROR:

    gApp.ErrorHandler.HandleError Err, Error, "cmdprint_Click"
    
End Sub

Private Sub Command1_Click()

    Me.Hide
    
End Sub

Public Property Let RowID(ByVal vNewValue As Variant)

    m_RowID = vNewValue
    
End Property

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue
    
End Property

Public Sub StartProc()

    If OpenDHERecSet Then
        FillAuditSpreadFromDHE
    End If

    If OpenAuditRecSet Then
        FillAuditSpreadFromAuditTrail
    End If
    
End Sub

Public Function OpenAuditRecSet() As Boolean

Dim temp As Integer
Dim SQLStr As String

On Error GoTo OpenAuditRecSet_ERROR
        
    Set m_AuditRecSet = Nothing
    Set m_AuditRecSet = New ADODB.Recordset
    
    m_AuditRecSet.CursorLocation = adUseClient
    m_AuditRecSet.LockType = adLockOptimistic
    m_AuditRecSet.CursorType = adOpenKeyset
    
    SQLStr = "Select * from " & gApp.Database.Identifier & " AUDIT_TRAIL "
    SQLStr = SQLStr & "where rowid =" & m_RowID & " "
            
    m_AuditRecSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_AuditRecSet.RecordCount

    If Not (m_AuditRecSet.BOF And m_AuditRecSet.EOF) Then
        OpenAuditRecSet = True
    Else
        OpenAuditRecSet = False
    End If

Exit Function
OpenAuditRecSet_ERROR:

    OpenAuditRecSet = False
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmAudit|OpenAuditRecSet"

End Function

Public Function OpenDHERecSet() As Boolean

Dim temp As Integer
Dim SQLStr As String

On Error GoTo OpenDHERecSet_ERROR

    sprAudit.MaxRows = 0
        
    Set m_DHERecSet = Nothing
    Set m_DHERecSet = New ADODB.Recordset
    
    m_DHERecSet.CursorLocation = adUseClient
    m_DHERecSet.LockType = adLockOptimistic
    m_DHERecSet.CursorType = adOpenKeyset
    
    SQLStr = "Select * from " & gApp.Database.Identifier & " DAY_HOUR_EMPLOYEE "
    SQLStr = SQLStr & "where id =" & m_RowID & " "
            
    m_DHERecSet.Open SQLStr, gApp.Database.ADOConnection

    temp = m_DHERecSet.RecordCount

    If Not (m_DHERecSet.BOF And m_DHERecSet.EOF) Then
        OpenDHERecSet = True
    Else
        OpenDHERecSet = False
    End If

Exit Function
OpenDHERecSet_ERROR:

    OpenDHERecSet = False
    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmAudit|OpenDHERecSet"

End Function

Public Function GetUserName(UserID As String) As String
Dim i As Integer
    
    m_UserRecSet.MoveFirst
    m_UserRecSet.Find "id='" + Trim(UserID) + "'", 0, adSearchForward, 0
    
    If Not m_UserRecSet.EOF Then
        GetUserName = Trim(m_UserRecSet!FirstName) & " " & Trim(m_UserRecSet!Lastname)
    Else
        GetUserName = ""
    End If

End Function

Public Sub FillAuditSpreadFromAuditTrail()

Dim Row As Long
Dim Col As Long
Dim pos As Long
Dim iItemCnt As Integer
Dim rec As Integer

On Error GoTo FillAuditSpreadFromAuditTrail_ERROR
    
    m_AuditRecSet.MoveFirst
        
    Do While Not m_AuditRecSet.EOF
    
        With sprAudit
    
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            
            .Col = 1
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            If UCase(Trim(m_AuditRecSet!UserID)) = "SERVER" Then
                .Text = "System Server"
            Else
                .Text = GetUserName(Trim(m_AuditRecSet!UserID))
            End If
            
            .Col = 2
            .CellType = CellTypeStaticText
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_AuditRecSet!DateChange)
            
            .Col = 3
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_AuditRecSet!TimeChange)
            
            .Col = 4
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_AuditRecSet!ColumnName)
            
            .Col = 5
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignLeft
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_AuditRecSet!OldValue)
            
            .Col = 6
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignLeft
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_AuditRecSet!newValue)

            .Col = 7
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_AuditRecSet!ActionType)

        End With
    
        m_AuditRecSet.MoveNext
        
    Loop
    
Exit Sub
FillAuditSpreadFromAuditTrail_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmAudit|FillAuditSpreadFromAuditTrail"

End Sub

Public Sub FillAuditSpreadFromDHE()

Dim Row As Long
Dim Col As Long
Dim pos As Long
Dim iItemCnt As Integer
Dim rec As Integer

On Error GoTo FillAuditSpreadFromDHE_ERROR
    
    m_DHERecSet.MoveFirst
        
    If IsNull(m_DHERecSet!UserID) Then
        Exit Sub
    End If
    
    Do While Not m_DHERecSet.EOF
    
        With sprAudit
    
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            
            .Col = 1
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            If UCase(Trim(m_DHERecSet!UserID)) = "SERVER" Then
                .Text = "System Server"
            Else
                .Text = GetUserName(Trim(m_DHERecSet!UserID))
            End If
            
            .Col = 2
            .CellType = CellTypeStaticText
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_DHERecSet!DateChange)
            
            .Col = 3
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_DHERecSet!TimeChange)
            
            .Col = 4
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = "N/A"
            
            .Col = 5
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignLeft
            .UserResizeCol = UserResizeOn
            .Text = "N/A"
            
            .Col = 6
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignLeft
            .UserResizeCol = UserResizeOn
            .Text = "N/A"
            
            .Col = 7
            .CellType = CellTypeEdit
            .TypeHAlign = TypeHAlignCenter
            .UserResizeCol = UserResizeOn
            .Text = Trim(m_DHERecSet!ActionType)

        End With
    
        m_DHERecSet.MoveNext
        
    Loop
    
Exit Sub
FillAuditSpreadFromDHE_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmAudit|FillAuditSpreadFromDHE"

End Sub


Private Sub Form_Load()

    Set m_Utility = New cUtility
    
End Sub

