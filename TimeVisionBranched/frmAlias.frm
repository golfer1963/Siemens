VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmAlias 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Alias Badge"
   ClientHeight    =   2760
   ClientLeft      =   1980
   ClientTop       =   1410
   ClientWidth     =   3990
   Icon            =   "frmAlias.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   3990
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cbPaycode 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   2295
   End
   Begin VB.ComboBox cbDepartments 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   720
      Width           =   2295
   End
   Begin VB.TextBox txtState 
      Height          =   375
      Left            =   1560
      MaxLength       =   2
      TabIndex        =   3
      Top             =   1680
      Width           =   375
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2880
      TabIndex        =   5
      Top             =   2280
      Width           =   975
   End
   Begin VB.CommandButton cmdok 
      Caption         =   "OK"
      Height          =   375
      Left            =   1920
      TabIndex        =   4
      Top             =   2280
      Width           =   975
   End
   Begin MSMask.MaskEdBox txtBadge 
      Height          =   375
      Left            =   1560
      TabIndex        =   0
      Top             =   120
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      _Version        =   393216
      MaxLength       =   6
      Mask            =   "999999"
      PromptChar      =   "#"
   End
   Begin VB.Label lbCustsetup 
      Alignment       =   1  'Right Justify
      Caption         =   "Paycode:"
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
      Left            =   120
      TabIndex        =   9
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label lbCustsetup 
      Alignment       =   1  'Right Justify
      Caption         =   "Department:"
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
      Index           =   4
      Left            =   120
      TabIndex        =   8
      Top             =   720
      Width           =   1335
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "State:"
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
      Left            =   840
      TabIndex        =   7
      Top             =   1680
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Alias Badge #:"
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
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmAlias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_DeptRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_UserSet As Boolean

Private Sub cmdCancel_Click()

    m_UserSet = False
    txtState.Text = ""
    txtBadge.Text = "######"
    Me.Hide
    
End Sub

Private Sub cmdok_Click()

    m_UserSet = True
    Me.Hide
    
End Sub


Public Property Get badge() As Variant

    badge = txtBadge.Text
    
End Property

Public Property Get State() As Variant

    State = txtState.Text
    
End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue
    FillPayCodeCombo

End Property

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue
    FillDepartCombo

End Property


Public Sub FillDepartCombo()

    '
    ' Fill department combo
    '
    
    cbDepartments.AddItem "* Unassigned *"
    
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then

        m_DeptRecSet.MoveFirst
        
        Do While Not m_DeptRecSet.EOF
            cbDepartments.AddItem Trim(m_DeptRecSet!Description)
            m_DeptRecSet.MoveNext
        Loop
        
    End If
    
    cbDepartments.ListIndex = 0

End Sub

Public Sub FillPayCodeCombo()
    '
    ' Fill Paycode combo
    '
On Error GoTo LocalErr:

    cbPaycode.AddItem "* Unassigned *"
    
    If Not (m_PayCodeRecSet.EOF And m_PayCodeRecSet.BOF) Then

        m_PayCodeRecSet.MoveFirst
        
        Do While Not m_PayCodeRecSet.EOF
            cbPaycode.AddItem Trim(m_PayCodeRecSet!Description)
            m_PayCodeRecSet.MoveNext
        Loop
        
    End If
    
    cbPaycode.ListIndex = 0
    
Exit Sub
    
LocalErr:

    gApp.ErrorHandler.HandleError Err.Number, Err.Description, "frmAlias|FillPayCodeCombo"

End Sub

Public Property Get Department() As Variant

    '
    ' Get department from department rec set
    '
    
    If cbDepartments.ListIndex <> 0 Then
        m_DeptRecSet.MoveFirst
        m_DeptRecSet.Move cbDepartments.ListIndex - 1
        Department = m_DeptRecSet!Dept_ID
    Else
        Department = " "
    End If


End Property

Public Property Get Paycode() As Variant

    '
    ' Get Paycode from Paycode rec set
    '
    
    If cbPaycode.ListIndex <> 0 Then
        m_PayCodeRecSet.MoveFirst
        m_PayCodeRecSet.Move cbPaycode.ListIndex - 1
        Paycode = m_PayCodeRecSet!Paycode
    Else
        Paycode = " "
    End If


End Property

Public Property Get UserSet() As Variant

    UserSet = m_UserSet
    
End Property

