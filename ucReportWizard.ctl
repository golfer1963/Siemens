VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "CRViewer.dll"
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "Actbar2.ocx"
Begin VB.UserControl ucReportWizard 
   ClientHeight    =   6852
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9072
   ScaleHeight     =   6852
   ScaleWidth      =   9072
   Begin ActiveBar2LibraryCtl.ActiveBar2 ACBCustMain 
      Height          =   735
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   735
      _LayoutVersion  =   1
      _ExtentX        =   1291
      _ExtentY        =   1291
      _DataPath       =   ""
      Bands           =   "ucReportWizard.ctx":0000
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   5655
      Left            =   720
      TabIndex        =   0
      Top             =   720
      Width           =   8295
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "ucReportWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Dim crxDatabaseTable As CRAXDRT.DatabaseTable
Dim crxApplication As New CRAXDRT.Application
Dim report As CRAXDRT.report

Dim m_DepartmentRecSet As ADODB.Recordset
Dim m_EmployeeRecSet As ADODB.Recordset
Dim m_UserRecSet As ADODB.Recordset
Dim m_PayCodeRecSet As ADODB.Recordset
Dim m_PayPeriodRecSet As ADODB.Recordset
Dim m_PayPeriodTypeRecSet As ADODB.Recordset
Dim m_DeptMapWhereStr As String

Dim grptMatrix()

Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DepartmentRecSet = vNewValue

End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue

End Property
Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue

End Property
Public Property Let PayPeriodTypeRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodTypeRecSet = vNewValue

End Property

Public Property Let UserRecSet(ByVal vNewValue As Variant)

    Set m_UserRecSet = vNewValue

End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue

End Property

Private Sub ACBCustMain_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

    '
    ' Load report wizard form into memory, do initializing of the recordsets,
    ' then show the form. tkr
    '
    
    Load frmReportWizard
    frmReportWizard.DeptMapWhereStr = m_DeptMapWhereStr
    frmReportWizard.DeptRecSet = m_DepartmentRecSet
    frmReportWizard.EmployeeRecSet = m_EmployeeRecSet
    frmReportWizard.UserRecSet = m_UserRecSet
    frmReportWizard.PayCodeRecSet = m_PayCodeRecSet
    frmReportWizard.PayPeriodRecSet = m_PayPeriodRecSet
    frmReportWizard.PayPeriodTypeRecSet = m_PayPeriodTypeRecSet
    frmReportWizard.StartProc
    frmReportWizard.Show 1
    
Exit Sub

ACBCustMain_Click_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucReportWizard|ACBCustMain_Click"
    
End Sub


Private Sub UserControl_Resize()

On Error Resume Next

CRViewer1.Top = 0
CRViewer1.Left = 720
CRViewer1.Height = ScaleHeight
CRViewer1.width = frmMain.width - 2050
    
End Sub

Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    m_DeptMapWhereStr = vNewValue
    
End Property

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to Run the selected report
' through the crystal viewer.
'
'--------------------------------------------------------------------------------------

Public Sub RunReport()

Dim UID As String
Dim PWD As String
Dim strServer As String
Dim strDBName As String
Dim strDBType As String

On Error GoTo RunReport_ERROR:

    UID = gApp.AppUserID
    PWD = gApp.AppPassword
    strServer = GetSetting("TLEnterprise", "Settings", "DBServer", "")
    strDBName = gApp.Database.ADOConnection.DefaultDatabase 'To get the database they're logged into. tkr
    strDBType = GetSetting("TLEnterprise", "Settings", "DBType", "SQL Server")
    
    grptMatrix = frmReportWizard.rptMatrix
    
    Select Case strDBType
    
        Case "SQL Server"
            
            Set report = crxApplication.OpenReport(App.path & "\Reports\" & grptMatrix(1, frmReportWizard.lstReports.ItemData(frmReportWizard.lstReports.ListIndex)), 1)
            
            For Each crxDatabaseTable In report.Database.Tables
                crxDatabaseTable.SetLogOnInfo strServer, strDBName, UID, PWD
                crxDatabaseTable.SetTableLocation strDBName & ".dbo." & crxDatabaseTable.Location, "", ""
            Next

            report.Application.LogOnServer "pdssql.dll", strServer, strDBName, UID, PWD
            
            'For Debug purposes. tkr
            Dim strType As String
            strType = report.Database.Tables.item(1).LogOnDatabaseName
            strType = report.Database.Tables.item(1).LogOnServerName
            strType = report.Database.Tables.item(1).Location
            SetSQLServerParameters
               
        Case "Oracle"
    
    End Select

    CRViewer1.EnableExportButton = True
    CRViewer1.DisplayGroupTree = False
    CRViewer1.ReportSource = report
    CRViewer1.ViewReport

Exit Sub

RunReport_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucReportWizard|RunReport"

End Sub

Public Sub SetSQLServerParameters()
Dim intRow As Integer
Dim dCrit As String
Dim iCrit As Integer
Dim strCrit As String

On Error GoTo SetSQLServerParameters_ERROR:
    
ReDim rptCriteria(intCritNeeded)  ' Clear Criteria Array w/# criteria items as scope
intRow = 0 'Clear rows in the criteria array

Dim crpParamDefs As CRAXDRT.ParameterFieldDefinitions
Dim crpParamDef As CRAXDRT.ParameterFieldDefinition
Dim crxParamDefinition As CRAXDRT.ParameterFieldDefinition

Set crpParamDefs = report.ParameterFields

'
' This code cycles through the ParameterFieldDefinitions collection in the main report.
'

For Each crpParamDef In crpParamDefs

    intRow = intRow + 1

    With crpParamDef
    
        Select Case UCase(.ParameterFieldName)
            '
            ' It finds and sets the appropriate Crystal parameter.
            '
            Case "COMP_NAME"

                strCrit = Trim(gApp.CompanyName)
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue strCrit          'code passes value to 'DATE_From' parameter
            
            Case "DATE_FROM"

                dCrit = Format(CDate(frmReportWizard.StartDate), "yyyy/mm/dd")
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue dCrit                        'code passes value to 'DATE_From' parameter
            
            Case "DATE_TO"
            
                dCrit = Format(CDate(frmReportWizard.EndDate), "yyyy/mm/dd")
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue dCrit                        'code passes value to 'DATE_To' parameter
            
            Case "DATE1"

                dCrit = Format(CDate(frmReportWizard.StartDate), "yyyy/mm/dd")
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue dCrit                        'code passes value to 'DATE1' parameter
            
            Case "LATE_MIN"

                iCrit = CDate(frmReportWizard.LateMin)
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue iCrit                        'code passes value to 'LateMin' parameter
                
            Case "LOWER_POINT_BOUND"

                iCrit = frmReportWizard.LowerPointBound
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue iCrit                        'code passes value to 'LateMin' parameter
            
            Case "UPPER_POINT_BOUND"

                iCrit = frmReportWizard.UpperPointBound
                
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                crxParamDefinition.AddCurrentValue iCrit                        'code passes value to 'LateMin' parameter
                
            Case "POINTSBADGENO"
            
                Dim strPointsBadgeNo() As String

                strPointsBadgeNo = frmReportWizard.PointsBadgeNos
            
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                
                intI = 0
                For Each item In strPointsBadgeNo
                    
                    crxParamDefinition.AddCurrentValue strPointsBadgeNo(intI)
                    intI = intI + 1
                    
                Next

            Case "DEPARTMENTID"
            
                Dim strDeptID() As String

                strDeptID = frmReportWizard.Departments
            
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                
                intI = 0
                For Each item In strDeptID
                    
                    crxParamDefinition.AddCurrentValue strDeptID(intI)
                    intI = intI + 1
                    
                Next
                
            Case "PAYCODEID"
            
                Dim strPayCodeID() As String

                strPayCodeID = frmReportWizard.PayCodes
            
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                
                intI = 0
                For Each item In strPayCodeID
                    
                    crxParamDefinition.AddCurrentValue strPayCodeID(intI)
                    intI = intI + 1
                    
                Next

            Case "EMPLOYEEID"
            
                Dim strEmployeeID() As String

                strEmployeeID = frmReportWizard.Employees
            
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                
                intI = 0
                For Each item In strEmployeeID
                    
                    crxParamDefinition.AddCurrentValue strEmployeeID(intI)
                    intI = intI + 1
                    
                Next
                  
            Case "USERID"
            
                Dim strUserID() As String

                strUserID = frmReportWizard.Users
            
                Set crxParamDefinition = report.ParameterFields.item(intRow)
                
                intI = 0
                For Each item In strUserID
                    
                    crxParamDefinition.AddCurrentValue strUserID(intI)
                    intI = intI + 1
                    
                Next
                
            Case Else
             
        End Select
        
    End With
    
Next
 
Exit Sub

SetSQLServerParameters_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "ucReportWizard|SetSQLServerParameters"
    
End Sub
