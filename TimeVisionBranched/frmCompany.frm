VERSION 5.00
Begin VB.Form frmCompany 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Company Information"
   ClientHeight    =   2430
   ClientLeft      =   3165
   ClientTop       =   2025
   ClientWidth     =   4395
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2430
   ScaleWidth      =   4395
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtID 
      Height          =   285
      Left            =   1680
      MaxLength       =   2
      TabIndex        =   1
      Top             =   600
      Width           =   735
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3120
      TabIndex        =   5
      Top             =   1920
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   1920
      Width           =   975
   End
   Begin VB.TextBox txtDBName 
      Height          =   285
      Left            =   1680
      MaxLength       =   30
      TabIndex        =   3
      Top             =   1440
      Width           =   2535
   End
   Begin VB.TextBox txtServer 
      Height          =   285
      Left            =   1680
      MaxLength       =   30
      TabIndex        =   2
      Top             =   1080
      Width           =   2535
   End
   Begin VB.TextBox txtCompanyName 
      Height          =   285
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   0
      Top             =   240
      Width           =   2535
   End
   Begin VB.Label Label4 
      Caption         =   "Company ID:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Database Name:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Database Server:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Company Name:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmCompany"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim m_Mode As String

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
Dim strSQL As String

Select Case m_Mode

    Case "Add"
        strSQL = "insert into " & gApp.Database.Identifier & "company (id, name, server, dbname) values"
        strSQL = strSQL & " ('" & Trim(txtID) & "', '" & Trim(txtCompanyName) & "', '" & Trim(txtServer) & "', '" & Trim(txtDBName) & "')"
        gApp.Database.ADOConnection.Execute strSQL
        frmDbLogin.OpenDynasets
        frmDbLogin.FillCompanyList
    
    Case "Edit"
        strSQL = "update " & gApp.Database.Identifier & "company  set name = '" & Trim(txtCompanyName) & "',"
        strSQL = strSQL & " server = '" & Trim(txtServer) & "',"
        strSQL = strSQL & " dbname =  '" & Trim(txtDBName) & "'"
        strSQL = strSQL & " where id = '" & Trim(txtID) & "'"
        gApp.Database.ADOConnection.Execute strSQL
        
End Select
Me.Hide
Unload Me

End Sub

Public Sub CreateNew()

m_Mode = "Add"
txtID.Text = "@@"
txtCompanyName.Text = ""
txtServer = ""
txtDBName = ""

End Sub


Public Property Get Mode() As Variant
    Mode = m_Mode
End Property

Public Property Let Mode(ByVal vNewValue As Variant)
    m_Mode = vNewValue
End Property

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

If KeyCode = vbKeyReturn Then
    cmdSave_Click
End If

End Sub

