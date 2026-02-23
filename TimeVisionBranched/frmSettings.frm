VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Settings"
   ClientHeight    =   3180
   ClientLeft      =   3975
   ClientTop       =   2295
   ClientWidth     =   5205
   Icon            =   "frmSettings.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3180
   ScaleWidth      =   5205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPassword 
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2520
      PasswordChar    =   "*"
      TabIndex        =   8
      Top             =   1080
      Width           =   2535
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      ItemData        =   "frmSettings.frx":0442
      Left            =   2520
      List            =   "frmSettings.frx":044C
      TabIndex        =   0
      Text            =   "SQL Server"
      Top             =   1800
      Width           =   1695
   End
   Begin VB.TextBox txtDBName 
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Top             =   600
      Width           =   2535
   End
   Begin VB.TextBox txtDBServer 
      Height          =   375
      Left            =   2520
      TabIndex        =   1
      Top             =   120
      Width           =   2535
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3720
      TabIndex        =   5
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label lbPassword 
      Caption         =   "Password:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   9
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lbType 
      Caption         =   "Database Type:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   480
      TabIndex        =   7
      Top             =   1800
      Width           =   1935
   End
   Begin VB.Label lbDBName 
      Caption         =   "Database Name:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   6
      Top             =   600
      Width           =   1935
   End
   Begin VB.Label lbServer 
      Caption         =   "Database Server:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   4
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim m_Password As String
Private Sub cmbType_Click()

    Select Case Trim(cmbType.Text)
    
        Case "SQL Server"
        
            lbServer.Caption = "Database Server:"
            lbDBName.Caption = "Database Name:"
        
        Case "Oracle"
        
            lbServer.Caption = "Oracle Service:"
            lbDBName.Caption = "Schema Name:"
        
    End Select

End Sub

Private Sub cmdCancel_Click()

    Me.Hide
    
End Sub

Private Sub cmdok_Click()

    If Trim(txtDBServer.Text) = "" Or Trim(txtDBName.Text) = "" Or Trim(cmbType.Text) = "" Then
    
        MsgBox "You have to fill in all of the above information to be able to gain access to the database.", vbInformation, "Database Information Left Blank"
        
    Else
    
        SaveSetting "TLEnterprise", "Settings", "DBServer_UAT", txtDBServer.Text
        SaveSetting "TLEnterprise", "Settings", "DBName_v62_UAT", txtDBName.Text
        SaveSetting "TLEnterprise", "Settings", "DBType", Trim(cmbType.Text)
        
        m_Password = encrypts(txtPassword.Text, 2, 100)
        
        SaveSetting "TLEnterprise", "Settings", "Secret", Trim(m_Password)
        Me.Hide
        
    End If

End Sub

Private Sub Form_Load()

    txtDBServer.Text = GetSetting("TLEnterprise", "Settings", "DBServer_UAT", "")
    txtDBName.Text = GetSetting("TLEnterprise", "Settings", "DBName_v62_UAT", "")
    cmbType.Text = GetSetting("TLEnterprise", "Settings", "DBType", "SQL Server")
    
    ' Get password Decrypt
    m_Password = GetSetting("TLEnterprise", "Settings", "Secret", "")
    m_Password = decrypts(m_Password, 2, 100)
    txtPassword.Text = m_Password
    
    
    
    If Trim(cmbType.Text) = "Oracle" Then
    
        lbServer.Caption = "Oracle Service:"
        lbDBName.Caption = "Schema Name:"
        
    End If
    
                
End Sub

Public Function encrypts(ByVal MyString, ByVal MySeed, ByVal MyMax) As String
    Dim temp As String
    Dim tempascii As Integer
    Dim tempString As String
On Error GoTo err:
    For x = 1 To MyMax
        temp = Mid$(MyString, x, 1)
        tempascii = Asc(temp)
        tempascii = tempascii + MySeed
        tempString = tempString & Chr(tempascii)
    Next x
err:
    encrypts = tempString
End Function

Public Function decrypts(ByVal MyString, ByVal MySeed, ByVal MyMax) As String
    Dim temp As String
    Dim tempascii As Integer
    Dim tempString As String
On Error GoTo err:
    For x = 1 To MyMax
        temp = Mid$(MyString, x, 1)
        tempascii = Asc(temp)
        tempascii = tempascii - MySeed
        tempString = tempString & Chr(tempascii)
    Next x
err:
    decrypts = tempString
End Function

