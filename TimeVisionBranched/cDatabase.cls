VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDatabase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim m_adoCn As ADODB.Connection
Dim m_Identifier As String
Dim m_CompanyName As String
Dim m_DBName As String
Dim m_ConnectStr As String
Dim m_AppConnectStr As String
Dim m_MainIdentifier As String
Public Function AppLogOnSQLServer(AppUserID As String, AppPassword As String) As Boolean

Dim ADOErr As ADODB.Error
Dim AppConnectStr As String
Dim DBName As String
Dim DBServer As String
            
On Error GoTo AppLogOnSQLServer_ERROR:

    '
    ' Get the Server and Database name from the registry. tkr
    '
    
    DBServer = GetSetting("TLEnterprise", "Settings", "DBServer_UAT", "")
    DBName = GetSetting("TLEnterprise", "Settings", "DBName_v62_UAT", "")
    AppPassword = GetSetting("TLEnterprise", "Settings", "Secret", "")
    AppPassword = decrypts(AppPassword, 2, 100)
    
    '
    ' Identifier is used to tell what database name to make the app. work with
    ' SQL Server or Oracle. tkr
    '
    
    m_Identifier = Trim(DBName) & ".dbo."

    '
    ' Create new instance of connection object.
    '
    
    Set m_adoCn = New Connection
    
 
    AppConnectStr = "UID=" + AppUserID + ";"
    AppConnectStr = AppConnectStr + "PWD=" + AppPassword + ";"
    AppConnectStr = AppConnectStr + "Server=" + DBServer + ";"
    AppConnectStr = AppConnectStr + "Database=" + DBName + ";"
    AppConnectStr = AppConnectStr + "Provider=SQLOLEDB"
    
    '
    ' Set connect string property (Let), so we can use it elsewhere.
    '
    
    m_AppConnectStr = AppConnectStr
    
    '
    ' Using the connection object, open the connection.
    '
    
    With m_adoCn
        .ConnectionTimeout = 40
        .CursorLocation = adUseServer
        .ConnectionString = AppConnectStr
        .CommandTimeout = 0
        .Open
    End With
    
    AppLogOnSQLServer = True
    
Exit Function
    
AppLogOnSQLServer_ERROR:

    AppLogOnSQLServer = False
    
    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "cDatabase|AppLogOnSQLServer"

End Function


'-------------------------------------------------------------------------------------
'
' The purpose of this function is to Log on to the SQL Server.
'
' InputParm:    Userid, Password, and UseNT are passed in from the login form. UseNT is
'               a checkbox that the user can select to use the trusted NT authentication.
'
' Output:       Returns a True/False depending on if the function succeeded or failed.
'
'--------------------------------------------------------------------------------------

Public Function LogOnSQLServer(txtLogin As String, txtPassword As String, useNT As Boolean) As Boolean
Dim ADOErr As ADODB.Error
Dim ConnectStr As String
Dim DBName As String
Dim DBServer As String
            
On Error GoTo CnEh

    '
    ' Get the Server and Database name from the registry. tkr
    '
    
    DBServer = GetSetting("TLEnterprise", "Settings", "DBServer_UAT", "")
    DBName = GetSetting("TLEnterprise", "Settings", "DBName_v62_UAT", "")
    
    '
    ' Identifier is used to tell what database name to make the app. work with
    ' SQL Server or Oracle. tkr
    '
    
    m_Identifier = Trim(DBName) & ".dbo."

    '
    ' Create new instance of connection object. tkr
    '
    
    Set m_adoCn = New Connection
    
    '
    ' If user selected to use the NT authentication, set connect
    ' string appropriately. tkr
    '
    
    If useNT Then
        ConnectStr = ConnectStr + "Server=" + DBServer + ";"
        ConnectStr = ConnectStr + "Database=" + DBName + ";"
        ConnectStr = ConnectStr + "Provider=SQLOLEDB" + ";"
        ConnectStr = ConnectStr + "Trusted_Connection=yes"
    Else
        ConnectStr = "UID=" + txtLogin + ";"
        ConnectStr = ConnectStr + "PWD=" + txtPassword + ";"
        ConnectStr = ConnectStr + "Server=" + DBServer + ";"
        ConnectStr = ConnectStr + "Database=" + DBName + ";"
        ConnectStr = ConnectStr + "Provider=SQLOLEDB"
    End If
    
    '
    ' Set connect string property (Let), so we can use it elsewhere. tkr
    '
    
    m_ConnectStr = ConnectStr
    
    '
    ' Using the connection object, open the connection. tkr
    '
    
    With m_adoCn
        .ConnectionTimeout = 40
        .CursorLocation = adUseServer
        .ConnectionString = ConnectStr
        .Open
    End With
    
    LogOnSQLServer = True
    
Exit Function
    
CnEh:

    LogOnSQLServer = False
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "cDatabase|LogOnSQLServer"

End Function

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to Log on to the Oracle Server.
'
' InputParm:    Userid and Password passed in from the login form.
'
' Output:       Returns a True/False depending on if the function succeeded or failed.
'
'--------------------------------------------------------------------------------------

Public Function LogOnOracleServer(txtLogin As String, txtPassword As String) As Boolean
Dim ADOErr As ADODB.Error
Dim strService As String
Dim ConnectStr As String

On Error GoTo CnEh:

    '
    ' Get the Service name from the registry. We're using the
    ' Server registry slot from the login form. tkr
    '
    
    strService = GetSetting("TLEnterprise", "Settings", "DBServer", "")
    
    '
    ' Identifier is used to tell what database name to make the app work with
    ' SQL Server or Oracle. tkr
    '
    
    m_Identifier = Trim(GetSetting("TLEnterprise", "Settings", "DBName_v62", "")) & "."
    
    ConnectStr = "UID=" & txtLogin & ";"
    ConnectStr = ConnectStr + "PWD=" & txtPassword & ";"
    ConnectStr = ConnectStr + "DBQ=" & strService & ";"
    ConnectStr = ConnectStr + "Driver={Oracle ODBC Driver};"
    
    '
    ' Set connect string property (Let), so we can use it elsewhere. tkr
    '
    
    m_ConnectStr = ConnectStr
    
    '
    ' Using the connection object, open the connection. tkr
    '

    With m_adoCn
        .ConnectionTimeout = 40
        .CursorLocation = adUseServer
        .ConnectionString = ConnectStr
        .Open
    End With
    
    LogOnOracleServer = True
    
Exit Function
    
CnEh:

    LogOnOracleServer = False
    
    gApp.ErrorHandler.HandleError err.Number, err.Description, "cDatabase|LogOnOracleServer"

End Function
Public Property Get ADOConnection() As ADODB.Connection

    Set ADOConnection = m_adoCn
    
End Property
Public Property Get ConnectStr() As String

    ConnectStr = m_ConnectStr
    
End Property

Private Sub Class_Initialize()

    Set m_adoCn = New ADODB.Connection
    
End Sub

Public Sub Logoff()

    m_adoCn.Close

End Sub

Public Property Get Identifier() As Variant

    Identifier = m_Identifier
    
End Property

Public Property Let Identifier(ByVal vNewValue As Variant)

    m_Identifier = vNewValue
    
End Property

Public Property Get CompanyName() As Variant

    CompanyName = m_CompanyName

End Property

Public Property Let CompanyName(ByVal vNewValue As Variant)

    m_CompanyName = vNewValue

End Property

Public Property Get DBName() As String

    DBName = m_DBName

End Property

Public Property Let DBName(ByVal vNewValue As String)

    m_DBName = vNewValue
    
End Property

Public Property Get MainIdentifier() As Variant
    
    MainIdentifier = m_MainIdentifier

End Property

Public Property Let MainIdentifier(ByVal vNewValue As Variant)

    m_MainIdentifier = vNewValue
    
End Property
Public Function decrypts(ByVal MyString, ByVal MySeed, ByVal MyMax) As String
    Dim temp As String
    Dim tempascii As Integer
    Dim tempString As String
    Dim x As Integer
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
