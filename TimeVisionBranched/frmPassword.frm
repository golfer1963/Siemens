VERSION 5.00
Begin VB.Form frmPassword 
   ClientHeight    =   2880
   ClientLeft      =   3945
   ClientTop       =   3180
   ClientWidth     =   5160
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmPassword.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2880
   ScaleWidth      =   5160
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&OK"
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      Top             =   960
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   360
      TabIndex        =   4
      Top             =   840
      Width           =   2895
      Begin VB.TextBox txtConfirmPassword 
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   360
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   1200
         Width           =   2175
      End
      Begin VB.TextBox txtPassword 
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   360
         PasswordChar    =   "*"
         TabIndex        =   0
         Top             =   480
         Width           =   2175
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Confirm Password"
         Height          =   195
         Index           =   1
         Left            =   360
         TabIndex        =   6
         Top             =   960
         Width           =   1260
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Enter Password"
         Height          =   195
         Index           =   0
         Left            =   360
         TabIndex        =   5
         Top             =   240
         Width           =   1110
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "User ID is same as Password. Please enter a new password"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Index           =   3
      Left            =   1080
      TabIndex        =   8
      Top             =   120
      Width           =   3165
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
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
      Left            =   1080
      TabIndex        =   7
      Top             =   480
      Width           =   45
   End
End
Attribute VB_Name = "frmPassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Status As Boolean
Private m_Password As String
Private m_CompanyRecSet As ADODB.Recordset

Private Sub cmdCancel_Click()

    m_Status = True
    
    Me.Hide

End Sub

Private Sub cmdOK_Click()

Dim sSql As String
Dim sMsg As String

Dim x As Integer
    
    If Not InStr(txtPassword, Chr(32)) = 0 Then
        MsgBox "Please renter a new password with no spaces.  ", vbCritical, "TimeVision Logon"
        txtPassword.SelStart = 0
        txtPassword.SelLength = Len(Trim(txtPassword.Text))
        txtPassword.SetFocus
        Exit Sub
    End If

    If txtPassword = "" Then
        MsgBox "Please enter a new password.  ", vbCritical, "TimeVision Logon"
        txtPassword.SelStart = 0
        txtPassword.SelLength = Len(Trim(txtPassword.Text))
        txtPassword.SetFocus
        Exit Sub
    End If
    
    If txtConfirmPassword = "" Then
        MsgBox "Please confirm the new password.  ", vbCritical, "TimeVision Logon"
        txtConfirmPassword.SetFocus
        Exit Sub
    End If
    
    If Trim(txtPassword) = Trim(txtConfirmPassword) Then
            
        ResetPassword
        
        m_Password = txtPassword
        
        sMsg = "New password updated for user: " & Trim(frmLogin.UserID) & "  "
        MsgBox sMsg, vbInformation, "TimeVision Logon"
        
        m_Status = False
        
        Me.Hide
        
    Else
    
        sMsg = "New password and confirmed password do not match  "
        MsgBox sMsg, vbCritical, "TimeVision Logon"

        txtPassword = ""
        txtConfirmPassword = ""
        txtPassword.SetFocus
        
    End If
    
End Sub

Public Property Get Status() As Variant

    Status = m_Status
    
End Property


Public Property Get Password() As Variant

    Password = m_Password

End Property

Public Property Let CompanyRecSet(ByVal vNewValue As Variant)

    Set m_CompanyRecSet = vNewValue
    
End Property

Public Sub ResetPassword()
Dim i As Integer
Dim sSql As String

    Set m_CompanyRecSet = New ADODB.Recordset
    m_CompanyRecSet.CursorLocation = adUseClient 'So we can use .recordcount. tkr
    m_CompanyRecSet.Open "select * from " & gApp.Database.MainIdentifier & "company order by name", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        
    m_CompanyRecSet.MoveFirst

    For i = 1 To m_CompanyRecSet.RecordCount

        sSql = "update " & m_CompanyRecSet!DBName & ".dbo.USERS set password = '" & Trim(txtPassword) & "'"
        sSql = sSql & " where id = '" & Trim(frmLogin.UserID) & "'"
        
        gApp.Database.ADOConnection.Execute sSql
        
        m_CompanyRecSet.MoveNext
        
    Next i
    

End Sub

