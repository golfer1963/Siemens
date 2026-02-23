VERSION 5.00
Begin VB.Form frmDbLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Company"
   ClientHeight    =   2415
   ClientLeft      =   2430
   ClientTop       =   2085
   ClientWidth     =   3960
   Icon            =   "frmDbLogin.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2415
   ScaleWidth      =   3960
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   3000
      TabIndex        =   1
      Top             =   1920
      Width           =   855
   End
   Begin VB.ListBox lstCompany 
      Height          =   1035
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   3615
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Select a Company:"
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
      Left            =   1200
      TabIndex        =   2
      Top             =   240
      Width           =   1695
   End
End
Attribute VB_Name = "frmDbLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_recSet As ADODB.Recordset
Private m_UsersDB As Collection
Private m_UsersDBName As Collection
Private m_SelectedName  As String



Private Sub cmdok_Click()

On Error GoTo LoginErr:
    
    
    
    m_SelectedName = m_UsersDB.item(lstCompany.ListIndex + 1)
    
    gApp.Database.ADOConnection.DefaultDatabase = Trim(m_UsersDBName.item(lstCompany.ListIndex + 1))
    gApp.Database.CompanyName = Trim(m_UsersDB.item(lstCompany.ListIndex + 1))
    gApp.Database.DBName = Trim(m_UsersDBName.item(lstCompany.ListIndex + 1))
    
            
    '
    ' Logged into SQL Server. tkr
    '

    gApp.Database.Identifier = Trim(m_UsersDBName.item(lstCompany.ListIndex + 1)) & ".dbo."
        
    
    Unload Me
    
    Exit Sub
    
LoginErr:

        gApp.ErrorHandler.HandleError err, Error, "Select Company"
        Unload Me
End Sub


'-------------------------------------------------------------------------------------
'
' The purpose of this function is to fill the Company Listbox.
'
'--------------------------------------------------------------------------------------

Public Sub FillCompanyList()
Dim cRow As Integer
Dim recCount As Integer
Dim tempitem As listitem
Dim itemStr As String
Dim i As Integer

On Error GoTo FILLCompanyLIST_ERROR

    lstCompany.Clear
    
    With lstCompany
    
        For i = 1 To m_UsersDB.Count
            '
            ' fill list box
            '
            
            .AddItem m_UsersDB.item(i)
            
        Next i
    
    End With
    
    lstCompany.Selected(0) = True
    
    Exit Sub
    
FILLCompanyLIST_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmDBLogin|FillCompanyList"
    
    
End Sub


'-------------------------------------------------------------------------------------
'
' The purpose of this function is to open the Company recordset to be able to
' fill the company listbox.
'
' Return:       Returns a value depending on if the function succeeded or failed and
'               if the recordset has multiple records or not.
'
'               -1 - Failed
'                0 - Succeeded, with 1 company
'                1 - Succeeded, with multiple companies
'
'--------------------------------------------------------------------------------------

Public Function OpenDynasets(UserID As String) As Integer
Dim tempUserRecSet As ADODB.Recordset
Dim i As Integer
Dim sSql As String

On Error GoTo LocalErr:

    Set m_recSet = New ADODB.Recordset
    m_recSet.CursorLocation = adUseClient 'So we can use .recordcount. tkr
    m_recSet.Open "select * from " & gApp.Database.MainIdentifier & "company ", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic
        
    If m_recSet.EOF And m_recSet.BOF Then
        MsgBox "There are no companies setup in the database."
        OpenDynasets = -1 'Return failed. tkr
        Exit Function
    End If
    
    Set m_UsersDB = New Collection
    Set m_UsersDBName = New Collection
    m_recSet.MoveFirst
    gApp.FlexPTOName = m_recSet!FlexPTOName
    
    
    If m_recSet.RecordCount = 1 Then
        
        m_recSet.MoveFirst
        gApp.CompanyName = m_recSet.Fields("Name")
        OpenDynasets = 0 'Return succeeded with 1 company. tkr
    
    Else
    
        For i = 1 To m_recSet.RecordCount
            m_recSet.Move i - 1, 1
            sSql = "select count(*) UserCount from " & Trim(m_recSet!DBName) & ".dbo." & "users where id='" & UserID & "'"
            Set tempUserRecSet = New ADODB.Recordset
            tempUserRecSet.Open sSql, gApp.Database.ADOConnection
            tempUserRecSet.MoveFirst
            If tempUserRecSet!UserCount > 0 Then
                m_UsersDB.Add Trim(m_recSet!Name)
                m_UsersDBName.Add Trim(m_recSet!DBName)
            End If
        Next i
        
        If m_UsersDB.Count > 1 Then
            OpenDynasets = 1 'Return succeeded with multiple companies. tkr
        Else
            OpenDynasets = 0
            gApp.Database.ADOConnection.DefaultDatabase = Trim(m_UsersDBName.item(1))
            gApp.Database.CompanyName = Trim(m_UsersDB.item(1))
            gApp.Database.DBName = Trim(m_UsersDBName.item(1))
            gApp.Database.Identifier = Trim(m_UsersDBName.item(1)) & ".dbo."
        End If
        
    End If
    
Exit Function
    
LocalErr:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "frmDBLogin|OpenDynasets"
    OpenDynasets = -1 'Return failed. tkr

End Function

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to move the Company Recordset to the
' record that was selected from the Listbox.
'
'--------------------------------------------------------------------------------------



Public Property Get SelectedName() As Variant

    SelectedName = m_SelectedName
    
End Property

