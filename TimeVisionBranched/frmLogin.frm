VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Login"
   ClientHeight    =   1770
   ClientLeft      =   4095
   ClientTop       =   2385
   ClientWidth     =   3795
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1045.774
   ScaleMode       =   0  'User
   ScaleWidth      =   3563.3
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSettings 
      Cancel          =   -1  'True
      Caption         =   "Settings..."
      Height          =   390
      Left            =   2520
      TabIndex        =   6
      Top             =   1320
      Width           =   1140
   End
   Begin VB.TextBox txtLogin 
      Height          =   345
      HideSelection   =   0   'False
      IMEMode         =   3  'DISABLE
      Left            =   1320
      TabIndex        =   1
      Top             =   120
      Width           =   2325
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   120
      TabIndex        =   3
      Top             =   1320
      Width           =   1140
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   390
      Left            =   1320
      TabIndex        =   4
      Top             =   1320
      Width           =   1140
   End
   Begin VB.TextBox txtPassword 
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   1320
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   600
      Width           =   2325
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Login:"
      Height          =   270
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Password:"
      Height          =   270
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   1080
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LoginSucceeded As Boolean
Private m_Mode As Integer
Private m_App As String
Private m_UserID As String
Private m_Password As String
Private m_Cancel As Boolean

'**************************************************************************************
'
'Private Sub ChUseNT_Click()

    'Code no longer used- NT authentication (trusted connection) now set in User Maint
    'screen/table. tb 3/31/02.

'Dim m_Utility As cUtility

'Set m_Utility = New cUtility

    'Select Case ChUseNT
    
        'Case 1
        
            'If GetSetting("TLEnterprise", "Settings", "DBType", "SQL Server") = "Oracle" Then
                
                'MsgBox "You can't have NT Authentication with Oracle.", vbInformation, "Authentication Not Allowed with Oracle"
                'ChUseNT.Value = 0
                'Exit Sub
                
            'Else
            
                'txtLogin.Enabled = False
                'txtPassword.Enabled = False
                'txtLogin.Text = m_Utility.RetUserName
                
            'End If
        
        'Case 0
        
            'txtLogin.Enabled = True
            'txtPassword.Enabled = True
            
    'End Select

'End Sub
'**************************************************************************************

Private Sub cmdCancel_Click()

    'set the global var to false
    'to denote a failed login
    LoginSucceeded = False
    m_Cancel = True
    Me.Hide
    
End Sub

Private Sub cmdok_Click()

Dim DBServer As String
Dim DBName As String
Dim result As Integer

    m_Cancel = False
    
    '
    ' Save this userid as the 'Last Login', to use next time they log in. tkr
    '
    
    SaveSetting "TLEnterprise", "Settings", "LastLogin", Trim(txtLogin.Text)
    'SaveSetting "TLEnterprise", "Settings", "UseNT", ChUseNT
    
    
    
    
    Select Case GetSetting("TLEnterprise", "Settings", "DBType", "SQL Server")
    
        Case "SQL Server"
            
            '
            ' Log onto SQL Server. tkr
            '

            If gApp.AppLogonDB Then
            
                LoginSucceeded = True
                m_UserID = txtLogin.Text
                m_Password = frmLogin.Password
                DBServer = GetSetting("TLEnterprise", "Settings", "DBServer_UAT", "")
                DBName = GetSetting("TLEnterprise", "Settings", "DBName_v62_UAT", "")
                gApp.Database.MainIdentifier = Trim(DBName) & ".dbo."

                result = frmDbLogin.OpenDynasets(m_UserID)
            
                Select Case result
                
                    Case 1 'Multiple companies. tkr
                    
                        frmDbLogin.FillCompanyList
                        Screen.MousePointer = 0
                        frmDbLogin.Show 1
                        gApp.CompanyName = frmDbLogin.SelectedName
                        Screen.MousePointer = 13
                    
                    Case -1 'Failed. tkr
                    
                        CloseApp
                        Exit Sub
                        
                    Case Else
                    
                        '
                        ' Continue, because we have 1 company,
                        ' and we're already logged into that one. tkr
                        '
                
                End Select
               

                                                    
            Else
                
                '
                ' Failed. tkr
                '
                
                LoginSucceeded = False
                
            End If
        
        Case "Oracle"
        
            '
            ' Log onto Oracle. tkr
            '
            
            If gApp.Database.LogOnOracleServer(Trim(txtLogin.Text), Trim(txtPassword.Text)) Then
            
                LoginSucceeded = True
                m_UserID = txtLogin.Text
                m_Password = txtPassword.Text
                DBName = GetSetting("TLEnterprise", "Settings", "DBName_v62_UAT", "")
                gApp.Database.MainIdentifier = Trim(DBName) & "."

                
            Else
            
                '
                'Failed. tkr
                '
                
                LoginSucceeded = False
                
            End If
        
    End Select
            

    Me.Hide
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this sub is to set the Login to use the Trusted connection by NT
' if that's what was used last time and to use the last LoginID if not. Also, the cursor
' will start in the password tab, if there is a 'Last Login'.
'
'--------------------------------------------------------------------------------------


Public Sub SetLogin()

    '
    ' If registry for UseNT is 1, then it used NT Authentication last time, so
    ' we want to use it this time. tkr
    '   1 - Checked
    '   0 - Unchecked
    '
    'Code no longer used- NT authentication (trusted connection) now set in User Maint
    'screen/table. tb 3/31/02.
    
    'If GetSetting("TLEnterprise", "Settings", "UseNT", "0") = "1" Then
        'ChUseNT.Value = 1
        'txtLogin.Enabled = False
        'txtPassword.Enabled = False
        'Exit Sub
    'End If

    txtLogin.Text = GetSetting("TLEnterprise", "Settings", "LastLogin", "")
    
    '
    ' If something is filled in for Login, then there was a 'Last Login', and we
    ' can move cursor down to the Password textbox. tkr
    ' @@ - The sendkeys function is a little unorthodox for this, but I couldn't get
    '      .setfocus to work and didn't want to spend a lot of time on it. tkr
    '
    
    If Trim(txtLogin.Text) <> "" Then
        '
    End If
    
End Sub


Public Property Let App(ByVal vNewValue As Variant)

    m_App = vNewValue
    
End Property

Private Sub cmdSettings_Click()

    frmSettings.Show 1
    Unload frmSettings

End Sub

Public Property Get UserID() As Variant

    UserID = m_UserID

End Property


Public Property Get Password() As Variant

    Password = txtPassword.Text
    
End Property

Public Property Get Cancel() As Variant

    Cancel = m_Cancel
    
End Property

