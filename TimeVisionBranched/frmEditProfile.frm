VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.Form frmEditProfile 
   Caption         =   "Edit Profile"
   ClientHeight    =   6000
   ClientLeft      =   4908
   ClientTop       =   2892
   ClientWidth     =   3564
   Icon            =   "frmEditProfile.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6000
   ScaleWidth      =   3564
   Begin VB.CommandButton Command4 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2280
      TabIndex        =   5
      Top             =   5520
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   4
      Top             =   5520
      Width           =   1095
   End
   Begin VB.CheckBox chDefault 
      Caption         =   "Default"
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Top             =   360
      Width           =   855
   End
   Begin VB.TextBox txtDescription 
      Height          =   285
      Left            =   120
      MaxLength       =   40
      TabIndex        =   1
      Top             =   360
      Width           =   2295
   End
   Begin FPSpread.vaSpread sprPermissions 
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   3255
      _Version        =   196608
      _ExtentX        =   5741
      _ExtentY        =   8070
      _StockProps     =   64
      ColsFrozen      =   4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   4
      MaxRows         =   1
      ScrollBars      =   2
      SpreadDesigner  =   "frmEditProfile.frx":030A
      VisibleCols     =   3
   End
   Begin VB.Label Label1 
      Caption         =   "Description:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "frmEditProfile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim m_ProfileRecset As ADODB.Recordset
Dim strSection As String
Private m_Utility As cUtility
Private m_Existing As Boolean



Private Sub cmdSave_Click()

    SaveProfileSpr
    Me.Hide
    
End Sub
'-------------------------------------------------------------------------------------
'
' The purpose of this sub is to save the user spread.
'
'--------------------------------------------------------------------------------------

Public Sub SaveProfileSpr()
Dim tempitem As listitem
Dim i As Integer
Dim colPlace As Integer
Dim SelectedRow As Boolean
Dim intFieldNum As Integer
Dim CurrentValue As Boolean
On Error GoTo LocalErr:

        
    '
    ' Send inserts to the database
    '
    
    If CBool(chDefault.Value) Then
        RemoveDefaults
    End If
        
    If Not m_Existing Then
        m_ProfileRecset.AddNew
    End If
    
    m_ProfileRecset!Description = Trim(txtDescription.Text)
    m_ProfileRecset!Users_ID = gApp.UserID
    m_ProfileRecset!Employee_ID = " "
    
    If m_ProfileRecset.RecordCount = 1 Then
        m_ProfileRecset!Default_Profile = True
    Else
        m_ProfileRecset!Default_Profile = CBool(chDefault.Value)
    End If
    
    sprPermissions.Col = 4
    For i = 1 To sprPermissions.MaxRows
    
        sprPermissions.Row = i
        CurrentValue = CBool(sprPermissions.Value)
        m_ProfileRecset.Fields(i + 4).Value = CurrentValue
        
    Next i

    m_ProfileRecset.Update
    
    If Not m_Existing Then
        m_ProfileRecset.Requery
    End If

    
Exit Sub

LocalErr:

    m_ProfileRecset.CancelUpdate
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmEditProfile|SaveUserSpr"

End Sub


Private Sub Command4_Click()

    Me.Hide
    
End Sub


Public Sub FillUserSPR()
Dim intC As Integer
Dim intI As Integer
Dim intK As Integer

On Error GoTo LocalErr:

    sprPermissions.MaxRows = 0
    intC = 2  'Skips Users_ID and Employee_ID fields. rdh

    
            
    '
    ' Hide column. rdh
    '
    sprPermissions.Col = 4


    For intI = 1 To 24
       
        sprPermissions.MaxRows = sprPermissions.MaxRows + 1
        sprPermissions.Row = sprPermissions.MaxRows

        sprPermissions.Row = intI
        
        
        '
        ' Hide column. rdh
        '
        sprPermissions.Col = 4
           
        If m_Existing Then
            If CInt(m_ProfileRecset.Fields(intI + 4).Value) = 0 Then
                sprPermissions.Text = 0
            Else
                sprPermissions.Text = 1
            End If
        End If
        
        '
        ' Column Name column. rdh
        '
        sprPermissions.Col = 1
    
        Select Case intI
            
            Case 1
                sprPermissions.Text = "Badge #"
            Case 2
                sprPermissions.Text = "Pay Date"
            Case 3
                sprPermissions.Text = "Scheduled Date In"
            Case 4
                sprPermissions.Text = "Actual Date In"
            Case 5
                sprPermissions.Text = "Pay Date In"
            Case 6
                sprPermissions.Text = "Scheduled Time In"
            Case 7
                sprPermissions.Text = "Actual Time In"
            Case 8
                sprPermissions.Text = "Pay Time In"
            Case 9
                sprPermissions.Text = "Scheduled Date Out"
            Case 10
                sprPermissions.Text = "Actual Date Out"
            Case 11
                sprPermissions.Text = "Pay Date Out"
            Case 12
                sprPermissions.Text = "Scheduled Time Out"
            Case 13
                sprPermissions.Text = "Actual Time Out"
            Case 14
                sprPermissions.Text = "Pay Time Out"
            Case 15
                sprPermissions.Text = "Clock Hours"
            Case 16
                sprPermissions.Text = "Attendance Off. Hours"
            Case 17
                sprPermissions.Text = "Payroll Off. Hours"
            Case 18
                sprPermissions.Text = "Paycode"
            Case 19
                sprPermissions.Text = "Attendance Codes"
            Case 20
                sprPermissions.Text = "Department"
            Case 21
                sprPermissions.Text = "Memo"
            Case 22
                sprPermissions.Text = "State"
            Case 23
                sprPermissions.Text = "Cost Center"
            Case 24
                sprPermissions.Text = "Job Code"
        End Select
           
           
    Next
            
Exit Sub
        
LocalErr:

    sprPermissions.MaxRows = 0
    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "ucPermissions|FillUserSPR"

End Sub



Public Sub StartNew()

    
    m_Existing = False
    FillUserSPR
    
End Sub
Public Sub StartExisting()

    txtDescription.Text = Trim(m_ProfileRecset!Description)
    
    If m_ProfileRecset!Default_Profile Then
        chDefault.Value = 1
    Else
        chDefault.Value = 0
    End If
    
    m_Existing = True
    FillUserSPR
    
End Sub


Public Property Let ProfileRecSet(ByVal vNewValue As Variant)

    Set m_ProfileRecset = vNewValue
    
End Property

Public Sub RemoveDefaults()
Dim i As Integer
Dim tempLoc As Long
Dim pos As Variant

    If m_ProfileRecset.EOF And m_ProfileRecset.BOF Then Exit Sub
    
    If m_Existing Then
        pos = m_ProfileRecset.Bookmark
    End If
    
    m_ProfileRecset.MoveFirst
    For i = 1 To m_ProfileRecset.RecordCount
        m_ProfileRecset!Default_Profile = False
        m_ProfileRecset.Update
        m_ProfileRecset.MoveNext
    Next i
    
    If m_Existing Then
        m_ProfileRecset.Bookmark = pos
    End If

End Sub

Private Sub txtDescription_Change()

    If Len(txtDescription.Text) <> 0 Then
        cmdSave.Enabled = True
    Else
        cmdSave.Enabled = False
    End If
    
End Sub
