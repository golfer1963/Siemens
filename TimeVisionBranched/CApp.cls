VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CApp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Database As cDatabase
Private m_ErrorHandler As cErrorHandler
Private m_UserRecSet As ADODB.Recordset
Private m_ConfigRecSet As ADODB.Recordset

Private m_UserID As String
Private m_Password As String
Private m_AppUserID As String
Private m_AppPassword As String
Private m_CompanyName As String
Private m_FlexPTOName As String

Private m_User As CCurrentUser
Private m_Config As cConfig
Private m_Intellisync As Object
Private m_IntellisyncPresent As Boolean

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Sub Class_Initialize()
Dim Password  As String
Dim loggedOn As Boolean
Dim exitLogon As Boolean
Dim x As Integer
    
    '
    ' create application database object
    '
    
    Set m_Database = New cDatabase
    
    '
    ' Create errorhandler object. tkr
    '
    
    Set m_ErrorHandler = New cErrorHandler
   
End Sub

Public Property Get Database() As cDatabase

   Set Database = m_Database

End Property

Public Property Let Database(ByVal vNewValue As Variant)

    m_Database = vNewValue
    
End Property
Public Property Get ErrorHandler() As cErrorHandler

   Set ErrorHandler = m_ErrorHandler

End Property

Public Property Let ErrorHandler(ByVal vNewValue As Variant)

    m_ErrorHandler = vNewValue
    
End Property

Public Property Get FlexPTOName() As String

    FlexPTOName = m_FlexPTOName

End Property

Public Property Let FlexPTOName(ByVal vNewValue As String)

    m_FlexPTOName = Trim(vNewValue)
    
End Property

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to bring up the Login form to begin
' the 'logon to database' process.
'
' Return: Returns True/False depending on if the Logon to the database was
'         successful or not.
'
'--------------------------------------------------------------------------------------

Public Function LogonDB() As Boolean

    Screen.MousePointer = 0
    
    '
    ' Set the title, run the SetLogin sub which sets the 'Last Login', and
    ' show the form. tkr
    '
    
    frmLogin.App = App.Title
    frmLogin.SetLogin
    frmLogin.Show 1 'Show modal form. tkr
    Screen.MousePointer = 13
    
    If frmLogin.LoginSucceeded Then
    
        m_UserID = frmLogin.UserID
        m_Password = frmLogin.Password
        Unload frmLogin
        DoEvents
        LogonDB = True 'Function returns true, since Logon succeeded. tkr
        
    Else
    
        Unload frmLogin
        DoEvents
        LogonDB = False 'Function returns false, since Logon didn't succeed. tkr
 
    End If
                            
End Function

Function AppLogonDB() As Boolean

Dim DBServer As String
Dim DBName As String

    m_AppUserID = "TimeVisionApp"
    m_AppPassword = "tvapp"

    '
    ' Save this userid as the 'Last Login', to use next time they log in. tkr
    '
    If gApp.Database.AppLogOnSQLServer(m_AppUserID, m_AppPassword) Then

        AppLogonDB = True

        DBServer = GetSetting("TLEnterprise", "Settings", "DBServer_UAT", "")
        DBName = GetSetting("TLEnterprise", "Settings", "DBName_v62_UAT", "")
        gApp.Database.MainIdentifier = Trim(DBName) & ".dbo."
        gApp.Database.DBName = DBName
                              
    Else
        
        AppLogonDB = False
        
    End If
    
End Function

Public Function Logon() As Boolean

    Screen.MousePointer = 0
        
    frmLogin.App = App.Title
    frmLogin.SetLogin
    frmLogin.Show 1
    Screen.MousePointer = 13
    
    If frmLogin.LoginSucceeded Then
    
        m_UserID = frmLogin.UserID
        m_Password = frmLogin.Password
        Unload frmLogin
        DoEvents
        
        Logon = True
        
    Else
    
        Unload frmLogin
        DoEvents
        
        Logon = False
 
    End If
                            
End Function


Public Sub ShowSplash()
    '
    ' Show splash screen. tkr
    '
    If m_IntellisyncPresent Then
        frmSplash.IntellisyncDescription = "HR Module:SiemensGamesa 2019 Ver 1.0.1"
    End If
    
    frmSplash.Show
    frmSplash.Refresh

End Sub

Public Sub HideSplash()

    Unload frmSplash

End Sub

Public Sub ShowMainWindow()
    '
    ' Open main window
    '
    frmMain.Refresh
    frmMain.Show
    frmMain.WindowState = 2

End Sub

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to get the next ID of the table that is passed in.
'
' Inputs: Table Name that we want the next ID for.
'
' Return: Returns the next ID of the ID column for the table that was passed in, or
'         returns 1 to begin the table, if there are no records in the table.
'
'--------------------------------------------------------------------------------------

Public Function GetMaxID(strTable As String) As Long
On Local Error GoTo LocalErr:

    Dim rsGetID As New ADODB.Recordset

    rsGetID.CursorLocation = adUseClient
    rsGetID.CursorType = adOpenForwardOnly
    rsGetID.Open "select max(id) from " & gApp.Database.Identifier + strTable, gApp.Database.ADOConnection
    GetMaxID = IIf(IsNull(rsGetID.Fields(0)), 1, rsGetID.Fields(0) + 1)

    rsGetID.Close
    
    Exit Function
    
LocalErr:

    GetMaxID = 0
    gApp.ErrorHandler.HandleError err.Number, err.Description, "GetMaxID"
    
End Function
'-------------------------------------------------------------------------------------
'
' The purpose of this function is to populate the config class with information about
' the current configuration.
'
' Return: Returns True/False depending on if the function was
'         successful or not.
'
'--------------------------------------------------------------------------------------

Public Function ValidateUser() As Boolean

On Error GoTo ValidateUser_ERROR:

    Set m_User = New CCurrentUser
    
    OpenUserRecset
    
    With m_UserRecSet
    
        If Not (.EOF And .BOF) Then
                
            If !trustedconnect = 0 Then
            
                If UCase(Trim(!Password)) = UCase(m_Password) Then
                                
                    m_User.FirstName = Trim(!FirstName)
                    m_User.Lastname = Trim(!Lastname)
                    m_User.UserID = Trim(!ID)
                    m_User.AttOfficer = Trim(!AttOfficer)
                    m_User.PayOfficer = Trim(!PayOfficer)
                    m_User.UserMain = Trim(!UserMaint)
                    m_User.AssocMain = Trim(!AssocMaint)
                    m_User.PayCode = Trim(!PaycodeMaint)
                    m_User.SchMain = Trim(!SchedMaint)
                    m_User.ShiftMain = Trim(!ShiftMaint)
                    m_User.EmplyClass = Trim(!EmplMaint)
                    m_User.DeptMain = Trim(!DeptMaint)
                    m_User.CostCenter = Trim(!costcentermaint)
                    m_User.PayPeriod = Trim(!payperiodMaint)
                    m_User.AttendCode = Trim(!attcodemaint)
                    m_User.ShiftDiff = Trim(!shiftdiffmaint)
                    m_User.SysConfig = Trim(!SystemMaint)
                    m_User.ExportPay = Trim(!Payroll)
                    m_User.Reports = Trim(!Report)
                    m_User.DeleteRows = Trim(!RowDelete)
                    m_User.InsertRows = Trim(!RowInsert)
                    m_User.EditClockTime = Trim(!ClockEdit)
                    m_User.EditInOut = Trim(!IOEdit)
                    m_User.Editdate = Trim(!DateEdit)
                    m_User.EditMemo = Trim(!MemoEdit)
                    m_User.EditDept = Trim(!DeptEdit)
                    m_User.FutureEvent = Trim(!FutureEvent)
                    m_User.SchedOverride = Trim(!SchedOverride)
                    m_User.AutoSel_AllDepts = !AutoSel_AllDepts
                    m_User.AutoSel_AllEmps = !AutoSel_AllEmps
                    m_User.AutoSel_DateRange = !AutoSel_DateRange
                    m_User.AutoSel_PayPeriod = !AutoSel_PayPeriod
                    m_User.AutoSel_RelPayPeriod = !AutoSel_RelPayPeriod
                    m_User.Enable_DeptSel = !Enable_DeptSel
                    m_User.Enable_EmpSel = !Enable_EmpSel
                    m_User.TimePeriodLock = !TimePeriodLock
                    m_User.TimePeriodLockAccess = !TimePeriodLockAccess
                    m_User.PTO_Access = !PTO_Access
                    
                    If CheckUserIDPassword Then
                    
                        Screen.MousePointer = 0
                        frmPassword.Show 1
                        
                        Screen.MousePointer = 13
                        
                        If frmPassword.Status Then
                        
                            ValidateUser = False
                            Exit Function
                            
                        Else
                        
                            m_Password = frmPassword.Password
                        
                        End If
                        
                        
                        
                    End If

                    ValidateUser = True
                    
                Else
                
                    CloseAppInvalidUserIncorrectPassword
                    ValidateUser = False
                    
                End If
                
            Else
            
                m_User.FirstName = Trim(!FirstName)
                m_User.Lastname = Trim(!Lastname)
                m_User.UserID = Trim(!ID)
                m_User.AttOfficer = Trim(!AttOfficer)
                m_User.PayOfficer = Trim(!PayOfficer)
                m_User.UserMain = Trim(!UserMaint)
                m_User.AssocMain = Trim(!AssocMaint)
                m_User.PayCode = Trim(!PaycodeMaint)
                m_User.SchMain = Trim(!SchedMaint)
                m_User.ShiftMain = Trim(!ShiftMaint)
                m_User.EmplyClass = Trim(!EmplMaint)
                m_User.DeptMain = Trim(!DeptMaint)
                m_User.CostCenter = Trim(!costcentermaint)
                m_User.PayPeriod = Trim(!payperiodMaint)
                m_User.AttendCode = Trim(!attcodemaint)
                m_User.ShiftDiff = Trim(!shiftdiffmaint)
                m_User.SysConfig = Trim(!SystemMaint)
                m_User.ExportPay = Trim(!Payroll)
                m_User.Reports = Trim(!Report)
                m_User.DeleteRows = Trim(!RowDelete)
                m_User.InsertRows = Trim(!RowInsert)
                m_User.EditClockTime = Trim(!ClockEdit)
                m_User.EditInOut = Trim(!IOEdit)
                m_User.Editdate = Trim(!DateEdit)
                m_User.EditMemo = Trim(!MemoEdit)
                m_User.EditDept = Trim(!DeptEdit)
                m_User.FutureEvent = Trim(!FutureEvent)
                m_User.SchedOverride = Trim(!SchedOverride)
                m_User.AutoSel_AllDepts = !AutoSel_AllDepts
                m_User.AutoSel_AllEmps = !AutoSel_AllEmps
                m_User.AutoSel_DateRange = !AutoSel_DateRange
                m_User.AutoSel_PayPeriod = !AutoSel_PayPeriod
                m_User.AutoSel_RelPayPeriod = !AutoSel_RelPayPeriod
                m_User.Enable_DeptSel = !Enable_DeptSel
                m_User.Enable_EmpSel = !Enable_EmpSel
                m_User.TimePeriodLock = !TimePeriodLock
                m_User.TimePeriodLockAccess = !TimePeriodLockAccess
                m_User.PTO_Access = !PTO_Access
                
                ValidateUser = True
                
            End If
            
        Else
        
            CloseAppInvalidUserDatabaseLogon
            ValidateUser = False
            
        End If
        
        .Close
        
    End With
    
Exit Function
    
ValidateUser_ERROR:

    gApp.ErrorHandler.HandleError _
    err.Number, err.Description, "cApp|ValidateUser"
    
End Function

Public Function OpenUserRecset() As Boolean

Dim sMsg As String

    On Error GoTo OpenUserRecSet_ERROR
    '
    ' Create recordset based on this user's ID. tkr
    '
    Set m_UserRecSet = New ADODB.Recordset
    
    m_UserRecSet.CursorLocation = adUseClient
    m_UserRecSet.CursorType = adOpenStatic
    m_UserRecSet.LockType = adLockReadOnly
    
    sMsg = "Select * from users where id = '" & m_UserID & "'"
    m_UserRecSet.Open sMsg, gApp.Database.ADOConnection
    
    If Not (m_UserRecSet.BOF And m_UserRecSet.EOF) Then
        OpenUserRecset = True
    Else
        OpenUserRecset = False
    End If
    
    Exit Function
    
OpenUserRecSet_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|OpenUserRecSet"
    OpenUserRecset = False
    
End Function

Public Function CheckUserIDPassword() As Boolean

Dim sMsg As String

    On Error GoTo CheckUserIDPassword_ERROR
       
    If Not (m_UserRecSet.BOF And m_UserRecSet.EOF) Then
    
        If Trim(UCase(m_UserRecSet!ID)) = Trim(UCase(m_UserRecSet!Password)) Then
        
            CheckUserIDPassword = True
            
        Else
        
            CheckUserIDPassword = False
        
        End If
        
    Else
    
        CheckUserIDPassword = False
        
    End If

    Exit Function
    
CheckUserIDPassword_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|CheckUserIDPassword"
    CheckUserIDPassword = False
    
End Function


'-------------------------------------------------------------------------------------
'
' The purpose of this function is to populate the config class with information about
' the current configuration.
'
' Return: Returns True/False depending on if the function was
'         successful or not.
'
'--------------------------------------------------------------------------------------

Public Function PopulateUserObject() As Boolean

On Error GoTo PopulateUserObject_Err:

    Set m_User = New CCurrentUser
    OpenDynasets
    
    With m_UserRecSet
    
        If Not (.EOF And .BOF) Then
        
            '
            ' Populate user object for all fields in the table
            '
            
            m_User.FirstName = Trim(!FirstName)
            m_User.Lastname = Trim(!Lastname)
            m_User.UserID = Trim(!ID)
            m_User.AttOfficer = Trim(!AttOfficer)
            m_User.PayOfficer = Trim(!PayOfficer)
            m_User.UserMain = Trim(!UserMaint)
            m_User.AssocMain = Trim(!AssocMaint)
            m_User.PayCode = Trim(!PaycodeMaint)
            m_User.SchMain = Trim(!SchedMaint)
            m_User.ShiftMain = Trim(!ShiftMaint)
            m_User.EmplyClass = Trim(!EmplMaint)
            m_User.DeptMain = Trim(!DeptMaint)
            m_User.PayPeriod = Trim(!payperiodMaint)
            m_User.AttendCode = Trim(!attcodemaint)
            m_User.ShiftDiff = Trim(!shiftdiffmaint)
            m_User.SysConfig = Trim(!SystemMaint)
            m_User.ExportPay = Trim(!Payroll)
            m_User.Reports = Trim(!Report)
            m_User.DeleteRows = Trim(!RowDelete)
            m_User.InsertRows = Trim(!RowInsert)
            m_User.EditClockTime = Trim(!ClockEdit)
            m_User.EditInOut = Trim(!IOEdit)
            m_User.Editdate = Trim(!DateEdit)
            m_User.EditMemo = Trim(!MemoEdit)
            m_User.EditDept = Trim(!DeptEdit)
            m_User.FutureEvent = Trim(!FutureEvent)
            m_User.SchedOverride = Trim(!SchedOverride)
            m_User.AutoSel_AllDepts = !AutoSel_AllDepts
            m_User.AutoSel_AllEmps = !AutoSel_AllEmps
            m_User.AutoSel_DateRange = !AutoSel_DateRange
            m_User.AutoSel_PayPeriod = !AutoSel_PayPeriod
            m_User.AutoSel_RelPayPeriod = !AutoSel_RelPayPeriod
            m_User.Enable_DeptSel = !Enable_DeptSel
            m_User.Enable_EmpSel = !Enable_EmpSel
            m_User.TimePeriodLock = !TimePeriodLock
            m_User.TimePeriodLockAccess = !TimePeriodLockAccess
            m_User.PTO_Access = !PTO_Access
            
            PopulateUserObject = True
            
        Else
        
            PopulateUserObject = False
            
        End If
        
        .Close
        
    End With
    
Exit Function
    
PopulateUserObject_Err:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|PopulateUserObject"
    
End Function

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to populate the userobject with information about
' the current user.
'
' Return: Returns True/False depending on if the function was
'         successful or not.
'
'--------------------------------------------------------------------------------------

Public Function PopulateConfigObject() As Boolean

On Error GoTo PopulateConfigObject_Err:

    Set m_Config = New cConfig
    OpenConfigDynaset
    
    With m_ConfigRecSet
    
        If Not (.EOF And .BOF) Then
        
            '
            ' Populate config object for all fields in the table
            '
            
            m_Config.General = Trim(!General)
            m_Config.Holidays = Trim(!holiday)
            m_Config.Overtime = Trim(!Overtime)
            m_Config.Rounding = Trim(!Rounding)
            m_Config.AutoFillHours = Trim(!AutoFill)
            m_Config.AutoFillLunch = Trim(!AutoLunch)
    
            PopulateConfigObject = True
            
        Else
        
            PopulateConfigObject = False
            
        End If
        
        .Close
        
    End With
    
Exit Function
    
PopulateConfigObject_Err:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|PopulateConfigObject"
    
End Function

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to create the user recordset to get information
' about the current user.
'
' Return: Returns True/False depending on if the function was
'         successful or not.
'
'--------------------------------------------------------------------------------------

Private Function OpenDynasets() As Boolean

    On Error GoTo OPENDYNASETS_ERROR
    '
    ' Create recordset based on this user's ID. tkr
    '
    Set m_UserRecSet = New ADODB.Recordset
    m_UserRecSet.Open "Select * from " & gApp.Database.Identifier & "users where RTRIM(" & gApp.Database.Identifier & "users.ID)='" + m_UserID + "'", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic

    OpenDynasets = True
    
    Exit Function
    
OPENDYNASETS_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|OpenDynasets"
    OpenDynasets = False
    
End Function

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to create the user recordset to get information
' about the current user.
'
' Return: Returns True/False depending on if the function was
'         successful or not.
'
'--------------------------------------------------------------------------------------

Private Function OpenConfigDynaset() As Boolean

    On Error GoTo OpenConfigDynaset_ERROR
    '
    ' Create recordset based on the configuration. tkr
    '
    Set m_ConfigRecSet = New ADODB.Recordset
    m_ConfigRecSet.Open "Select * from " & gApp.Database.Identifier & "config", gApp.Database.ADOConnection, adOpenKeyset, adLockOptimistic

    OpenConfigDynaset = True
    
    Exit Function
    
OpenConfigDynaset_ERROR:

    gApp.ErrorHandler.HandleError err.Number, err.Description, "cApp|OpenConfigDynaset"
    OpenConfigDynaset = False
    
End Function
Public Property Get UserObject() As CCurrentUser

    Set UserObject = m_User
    
End Property

Public Property Get Config() As cConfig

    Set Config = m_Config
    
End Property

Public Sub CloseApp()

    m_Database.Logoff
    gApp.UnloadForms
    
End Sub

'******************************************
' Populate a Combo Box.
' Pass sql statement.
' Note:Only works for a 1 item combo box.
' TKR
'******************************************

Public Sub PopRegComboBox(strSQL As String, CmbCtrl As ComboBox)

Dim intI As Long
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset

rsParam.CursorLocation = adUseClient
rsParam.Open strSQL, gApp.Database.ADOConnection, 0, adLockOptimistic

CmbCtrl.Clear
If rsParam.BOF = True And rsParam.EOF = True Then
    Exit Sub
End If

rsParam.MoveFirst
'Fill in the Combo Box AddItem and The ItemData with the Id.
For intI = 1 To rsParam.RecordCount  'For every record do: tkr
        CmbCtrl.AddItem Trim(rsParam.Fields(0))
        CmbCtrl.ItemData(CmbCtrl.NewIndex) = rsParam.Fields(1)
        rsParam.MoveNext
Next

rsParam.Close
End Sub

Public Function PopRegComboBox2(strSQL As String, CmbCtrl As ComboBox) As Boolean
'******************************************
'Populate a Combo Box.
'Pass sql statement and combo box
'this method adds fills itemdata array. tb.
'******************************************
Dim intI As Long
Dim intNumRecords As Long
Dim rsParam As New ADODB.Recordset
Dim temp As String

rsParam.CursorLocation = adUseClient
rsParam.CursorType = adOpenStatic
rsParam.LockType = adLockReadOnly
rsParam.Open strSQL, gApp.Database.ADOConnection
temp = rsParam.RecordCount

CmbCtrl.Clear

If rsParam.BOF = True And rsParam.EOF = True Then
    PopRegComboBox2 = False
    Exit Function
End If

rsParam.MoveFirst
'Fill in the Combo Box AddItem and The ItemData with the Id.
For intI = 1 To rsParam.RecordCount  'For every record do:
        CmbCtrl.AddItem Trim(rsParam.Fields(0)) & ""
        'CmbCtrl.ItemData(intI - 1) = rsParam.Fields(1)
    rsParam.MoveNext
Next

PopRegComboBox2 = True
rsParam.Close

End Function
Public Sub CloseAppInvalidUserDatabaseLogon()

Dim sMsg As String

    sMsg = "User NOT currently registered in Database: User Logon terminated.     "
    MsgBox sMsg, vbInformation, "TimeVision User Database Logon"

End Sub

Public Sub CloseAppInvalidUserIncorrectPassword()

Dim sMsg As String

    sMsg = "User entered invalid password: User Logon terminated.     "
    MsgBox sMsg, vbInformation, "TimeVision User Database Logon"

End Sub

Public Sub CloseAppInvalidApplicationLogon()

Dim sMsg As String

    sMsg = "Application NOT currently registered in Sql Server: Application Logon terminated.     "
    MsgBox sMsg, vbInformation, "TimeVision Application Sql Server Logon"

End Sub

Public Sub CloseAppUserCanceledLogon()

Dim sMsg As String

    sMsg = "User canceled Logon: User Logon terminated.     "
    MsgBox sMsg, vbInformation, "TimeVision Application Sql Server Logon"

End Sub
Public Sub CloseAppCanceledNewPasswordEntry()

Dim sMsg As String

    sMsg = "User canceled New Password Entry: User Logon terminated.     "
    MsgBox sMsg, vbInformation, "TimeVision Application Sql Server Logon"

End Sub
Public Sub UnloadForms()

Dim Form As Form

    For Each Form In Forms
        Unload Form
    Next

End Sub


Public Property Get Password() As Variant

    Password = m_Password
    
End Property

Public Property Get UserID() As Variant

    UserID = m_UserID
    
End Property

Public Property Get CompanyName() As Variant

    CompanyName = m_CompanyName
    
End Property

Public Property Let CompanyName(ByVal vNewValue As Variant)

    m_CompanyName = vNewValue
    
End Property

Public Sub OpenIntellisync()

On Error GoTo OpenIntellisync_ERROR

    'Set m_Intellisync = CreateObject("TLIntellisync.CApp")
    m_IntellisyncPresent = True
    
    Exit Sub
        
OpenIntellisync_ERROR:

    If err = 429 Then
        m_IntellisyncPresent = False
    Else
        gApp.ErrorHandler.HandleError err, Error, "gApp|OpenIntellisync"
    End If

End Sub

Public Function IsIntellisyncPresent() As Boolean

     'sIntellisyncPresent = m_IntellisyncPresent
    
End Function

Public Property Get IntelliSync() As Variant

    'Set IntelliSync = m_Intellisync
    
End Property
Public Property Get AppUserID() As Variant

    AppUserID = m_AppUserID
    
End Property

Public Property Get AppPassword() As Variant

    AppPassword = m_AppPassword
    
End Property


