VERSION 5.00
Object = "{4932CEF1-2CAA-11D2-A165-0060081C43D9}#2.0#0"; "actbar2.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.UserControl ucExportPay 
   ClientHeight    =   9975
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   18720
   ScaleHeight     =   9975
   ScaleWidth      =   18720
   Begin ActiveBar2LibraryCtl.ActiveBar2 ActiveBar1 
      Height          =   735
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   3375
      _LayoutVersion  =   1
      _ExtentX        =   5953
      _ExtentY        =   1296
      _DataPath       =   ""
      Bands           =   "ucExportPay.ctx":0000
   End
   Begin ComCtl2.UpDown udPage 
      Height          =   240
      Left            =   240
      TabIndex        =   6
      Top             =   720
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   423
      _Version        =   327681
      Orientation     =   1
      Enabled         =   -1  'True
   End
   Begin VB.TextBox txtPayView 
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Index           =   4
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   5
      Top             =   1440
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.TextBox txtPayView 
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Index           =   3
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   4
      Top             =   1440
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.TextBox txtPayView 
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Index           =   2
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   3
      Top             =   1440
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.TextBox txtPayView 
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Index           =   1
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   2
      Top             =   1440
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.TextBox txtPayView 
      BeginProperty Font 
         Name            =   "Fixedsys"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Index           =   0
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   1
      Top             =   1440
      Width           =   4575
   End
   Begin ComctlLib.TabStrip tbExport 
      Height          =   8775
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   17055
      _ExtentX        =   30083
      _ExtentY        =   15478
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   1
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "Payroll Export"
            Key             =   ""
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   9360
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "ucExportPay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_WhereClause As String
Private m_StartDate As String
Private m_EndDate As String
Private m_ExportStr As String
Private m_Utility As cUtility

Private m_EmployeeRecSet As ADODB.Recordset
Private m_PayCodesRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset
Private m_PayPeriodTypeRecSet As ADODB.Recordset
Private m_SchRecSet As ADODB.Recordset

Private m_Deductions As Collection
Private m_EmployeePayItems As Collection
Private m_ExportTxt As String
Private m_lbStatus As Control
Private m_pbStatus As Control
Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue

End Property

Public Property Let PayPeriodTypeRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodTypeRecSet = vNewValue

End Property


Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    Set m_EmployeeRecSet = vNewValue
    
End Property

Private Sub ActiveBar1_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)
    
    Select Case Tool.ID
    
        Case 1
        
             GenExport
    
        Case 2
             
             CommitExport
            
        Case 3
             
            PrintReport
            
        Case 4
        
            MarkProcessed
            
        
            
                 
    End Select
    
End Sub

Private Sub ActiveBar21_ToolClick(ByVal Tool As ActiveBar2LibraryCtl.Tool)

End Sub

Private Sub tbExport_Click()
Dim i As Integer

    For i = 1 To 5
    
        If tbExport.SelectedItem.Index = i Then
            txtPayView(i - 1).Visible = True
        Else
            txtPayView(i - 1).Visible = False
        End If
        
    Next i
        
End Sub

Private Sub UserControl_Initialize()

    Set m_Utility = New cUtility
    Set m_EmployeePayItems = New Collection
    
End Sub

Public Property Let ScheduleRecSet(ByVal vNewValue As Variant)

    Set m_SchRecSet = vNewValue

End Property


Private Sub UserControl_Resize()
Dim i As Integer

    On Error GoTo RESIZE_ERROR
        
    udPage.Left = 20
    udPage.Top = 720
    tbExport.Left = 10
    tbExport.width = UserControl.width - 200
    tbExport.Top = 960
    tbExport.Height = UserControl.Height - 1200
    
    For i = 0 To 4
        txtPayView(i).width = tbExport.width - 450
        txtPayView(i).Height = tbExport.Height - 700
    Next i
    
    
RESIZE_ERROR:
    
End Sub





Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodesRecSet = vNewValue
    
End Property



Public Sub CommitExport()
Dim result As Integer



    ' Set CancelError is True
    CommonDialog1.CancelError = True
    On Error GoTo ErrHandler
    ' Set flags
    CommonDialog1.Flags = cdlOFNHideReadOnly
    ' Set filters
    CommonDialog1.Filter = "All Files (*.*)|*.*|Payroll Export Files" & _
    "(*.txt)|*.txt"
    ' Specify default filter
    CommonDialog1.FilterIndex = 2
    ' set default path
    CommonDialog1.InitDir = GetSetting("TLEnterprise", "Settings", "LastDir", "c:")
    ' set default path
    CommonDialog1.FileName = GetSetting("TLEnterprise", "Settings", "LastPath", "Payrollexport.txt")
    ' Display the Save dialog box
    CommonDialog1.ShowSave
    ' Display name of selected file
    Me.WriteToFile CommonDialog1.FileName
    
    
    SaveSetting "TLEnterprise", "Settings", "LastDir", CommonDialog1.FileName
    SaveSetting "TLEnterprise", "Settings", "LastPath", CommonDialog1.FileTitle

    
  
  Exit Sub
ErrHandler:

  'User pressed the Cancel button  Exit Sub

End Sub

Public Sub WriteToFile(path As String)
Dim filenum As Integer
    '
    ' open file
    '
    If m_Utility.OSFileExists(path) Then
        If MsgBox("Do you wish to replace the existing file?", 33) = vbOK Then
            Kill path
        Else
            Exit Sub
        End If
    End If
        
    filenum = FreeFile()
    Open path For Binary As filenum
    Put filenum, 1, m_ExportTxt
    Close filenum

End Sub

Public Sub BuildRollUpReport()
Dim tempStr As String
Dim PaidCounter As Integer
Dim PayBuckets As Collection
Dim paybucket As cPayBucket
Dim tempEmployeePay As cEmployeePay
Dim i As Integer
Dim j As Integer


   '
   ' calculate paid employees
   '
    For i = 1 To m_EmployeePayItems.Count
        Set tempEmployeePay = m_EmployeePayItems.item(i)
        Set PayBuckets = tempEmployeePay.DailyPayBuckets
        
        For j = 1 To PayBuckets.Count
            Set paybucket = PayBuckets.item(j)
            
            If paybucket.Value <> 0 Then
                PaidCounter = PaidCounter + 1
                Exit For
            End If
            
        Next j
        
    Next i
    
    tempStr = tempStr + "Total Non Paid Employees= " + CStr(m_EmployeePayItems.Count - PaidCounter) + Chr(13) + Chr(10)
    tempStr = tempStr + "Total Paid Employees= " + CStr(PaidCounter) + Chr(13) + Chr(10)

    
    txtPayView(4).Text = tempStr
    
End Sub

Public Sub BuildSummaryReport()
Dim tempStr As String
Dim tempBucket As cPayBucket
Dim tempEmplyPayItem  As cEmployeePay
Dim NameStr As String
Dim Paid As Boolean
Dim ValueStr As String

    
End Sub

Public Function GetEmployeeName(Badge As String) As String
Dim i As Integer

    GetEmployeeName = "* New Employee *"
    
    m_EmployeeRecSet.MoveFirst
    
    Do While Not m_EmployeeRecSet.EOF
    
        If m_EmployeeRecSet!Badge = Badge Then
            GetEmployeeName = Trim(m_EmployeeRecSet!Lastname) + "," + Trim(m_EmployeeRecSet!FirstName)
        End If
        
        m_EmployeeRecSet.MoveNext
        
    Loop
        
End Function

Public Sub BuildExeceptionReport()
Dim tempStr As String
Dim Paid As Boolean
Dim PayBuckets As Collection
Dim paybucket As cPayBucket
Dim tempEmployeePay As cEmployeePay
Dim i As Integer
Dim j As Integer
Dim SQL As String
Dim whereStr As String
Dim tempTARecSet As ADODB.Recordset
Dim NameStr As String


    
    

     
  
     

 

End Sub

Public Sub BuildAvailHoursReport()
Dim tempStr As String
Dim Paid As Boolean
Dim PayBuckets As Collection
Dim paybucket As cPayBucket
Dim tempEmployeePay As cEmployeePay
Dim i As Integer
Dim j As Integer




End Sub

Public Sub PrintReport()

On Error GoTo PrintReport_ERROR
    
    Printer.FontSize = 9
    Printer.FontName = "FixedSys"
    Printer.Print txtPayView(tbExport.SelectedItem.Index - 1).Text
    Printer.EndDoc
    
    Exit Sub
    
PrintReport_ERROR:

gApp.ErrorHandler.HandleError err, Error, "Print Export"
        
End Sub



Public Sub MarkProcessed()

Dim userType As Integer
Dim detailLines As String
Dim totalLine As String
Dim result As Boolean
Dim selectStr As String
Dim SQL As String
Dim whereStr As String

    
    
    frmExport.PayPeriodRecSet = m_PayPeriodRecSet
    frmExport.PayPeriodTypeRecSet = m_PayPeriodTypeRecSet
    frmExport.StartProc
    frmExport.Show 1
    
    Screen.MousePointer = 13
    DoEvents

    m_StartDate = frmExport.ucDatePicker1.StartDate
    m_EndDate = frmExport.ucDatePicker1.EndDate
    
    
    If Not frmExport.UserSet Then
        Screen.MousePointer = 0
        Unload frmExport
        Exit Sub
    End If
    
    If 6 <> MsgBox("Are you sure you want mark the entries from " + m_StartDate + " to " + m_EndDate + " processed by payroll?", 36) Then
        Screen.MousePointer = 0
        Unload frmExport
        Exit Sub
    End If
    
    ProcessPayroll m_StartDate, m_EndDate
    
    selectStr = "Update " + gApp.Database.Identifier + " Day_Hour_Employee  Set Payroll_Processed=1"
    '
    ' build where statment
    '
    whereStr = " where Pay_Date>='" + Format(m_StartDate, "yyyy/mm/dd") + "' and Pay_Date<='" + Format(m_EndDate, "yyyy/mm/dd") + "'"
        
    SQL = selectStr + whereStr
    gApp.Database.ADOConnection.Execute SQL
    Screen.MousePointer = 0
    m_EmployeeRecSet.Requery
    Unload frmExport
    
End Sub

Public Sub GenExport()
Dim IntelliSync As Object

On Error GoTo GenExport_ERROR
    
    Set IntelliSync = New cPayrollApp
    IntelliSync.ADOConnection = gApp.Database.ADOConnection
    IntelliSync.DBName = gApp.Database.DBName
    IntelliSync.pbStatus = m_pbStatus
    IntelliSync.lbStatus = m_lbStatus

    m_ExportTxt = IntelliSync.GenPayrollExport()
    
    If Len(m_ExportTxt) > 26999 Then
        txtPayView(0).Text = Left(m_ExportTxt, 27000)
    Else
        txtPayView(0).Text = m_ExportTxt
    End If
    
    Exit Sub
    
GenExport_ERROR:

    If err = 429 Then
        MsgBox "Intellisync module not impelemented", vbInformation
    Else
        gApp.ErrorHandler.HandleError err, Error, "GenExport"
    End If

End Sub

Public Sub ProcessPayroll(m_StartDate As String, m_EndDate As String)
Dim IntelliSync As Object

On Error GoTo ProcessPayroll_ERROR
    

    Set IntelliSync = New cPayrollApp

    
    Set IntelliSync = New cPayrollApp
    IntelliSync.ADOConnection = gApp.Database.ADOConnection
    IntelliSync.DBName = gApp.Database.DBName
    IntelliSync.ProcessPayroll m_StartDate, m_EndDate
    
    Exit Sub
    
ProcessPayroll_ERROR:

    If err = 429 Or err = 438 Then
        Exit Sub
    Else
        gApp.ErrorHandler.HandleError err, Error, "ProcessPayroll"
    End If

End Sub
Public Property Let pbStatus(ByVal vNewValue As Variant)

    Set m_pbStatus = vNewValue
    
End Property

Public Property Let lbStatus(ByVal vNewValue As Variant)

    Set m_lbStatus = vNewValue
    
End Property

