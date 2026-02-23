VERSION 5.00
Begin VB.Form frmLoad 
   Caption         =   "Load Times"
   ClientHeight    =   7050
   ClientLeft      =   2325
   ClientTop       =   3135
   ClientWidth     =   11055
   Icon            =   "frmLoad.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7050
   ScaleWidth      =   11055
   StartUpPosition =   2  'CenterScreen
   Begin TLEnterprise.ucFutureEventWiz ucFutureEventWiz1 
      Height          =   2415
      Left            =   5400
      TabIndex        =   1
      Top             =   600
      Width           =   2415
      _extentx        =   5106
      _extenty        =   10398
   End
   Begin TLEnterprise.ucImportWiz ucImportWiz1 
      Height          =   2175
      Left            =   720
      TabIndex        =   0
      Top             =   600
      Width           =   3375
      _extentx        =   5741
      _extenty        =   10186
   End
End
Attribute VB_Name = "frmLoad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private m_DeptRecSet As ADODB.Recordset
Private m_PayCodeRecSet As ADODB.Recordset
Private m_PayPeriodRecSet As ADODB.Recordset

Private controlColl As Collection
Private m_WizardType As Integer

Private Const cImportWiz As Integer = 1
Private Const cFutEventWiz As Integer = 2
Private Const cSchedOverrideWiz As Integer = 3


Public Property Let lbStatus(ByVal vNewValue As Variant)

    ucImportWiz1.lbStatus = vNewValue
    
    
End Property

Public Property Let pbStatus(ByVal vNewValue As Variant)

    ucImportWiz1.pbStatus = vNewValue
    
End Property

Public Property Let WizardType(ByVal vNewValue As Variant)

    m_WizardType = vNewValue
    
End Property

Public Property Get BadgeWhereClause() As String
    
Select Case m_WizardType
    
    Case cImportWiz
        
        BadgeWhereClause = ucImportWiz1.BadgeWhereClause
        
    Case cFutEventWiz
    
        BadgeWhereClause = ucFutureEventWiz1.BadgeWhereClause
        
End Select
    
End Property
Public Property Get DeptWhereClause() As String
    
Select Case m_WizardType
    
    Case cImportWiz
        
        DeptWhereClause = ucImportWiz1.DeptWhereClause
                
End Select
    
End Property

Public Property Get DateWhereClause() As Variant

    DateWhereClause = ucImportWiz1.DateWhereClause

End Property


Public Property Get WhereClause() As Variant
  
Select Case m_WizardType
    
    Case cImportWiz
        
        WhereClause = ucImportWiz1.DateWhereClause
        
    Case cFutEventWiz
    
        WhereClause = ucFutureEventWiz1.WhereClause
        
End Select
    
End Property

Public Property Get EndDate() As Variant

Select Case m_WizardType
    
    Case cImportWiz
        
        EndDate = ucImportWiz1.EndDate
        
    Case cFutEventWiz
    
        EndDate = ucFutureEventWiz1.EndDate
        
End Select
    
End Property

Public Property Get StartDate() As Variant
  
Select Case m_WizardType
    
    Case cImportWiz
        
        StartDate = ucImportWiz1.StartDate
        
    Case cFutEventWiz
    
        StartDate = ucFutureEventWiz1.StartDate
        
End Select
    
End Property

Public Sub StartProc()

'
' user type true user= payroll officer  else attendance officer
'

Select Case m_WizardType
    
    Case cImportWiz
        
        Me.Caption = "TimeVision Enterprise - Import Wizard"
        ucImportWiz1.Visible = True
        ucImportWiz1.StartProc
        
    Case cFutEventWiz
    
        Me.Caption = "TimeVision Enterprise - Future Event Wizard"
        ucFutureEventWiz1.Visible = True
        ucFutureEventWiz1.WizMode = 1
        ucFutureEventWiz1.StartProc
        
    Case cSchedOverrideWiz
    
        Me.Caption = "TimeVision Enterprise - Schedule Override Wizard"
        ucFutureEventWiz1.Visible = True
        ucFutureEventWiz1.WizMode = 2
        ucFutureEventWiz1.StartProc
        
        
        
End Select
    
End Sub

Public Sub HideAllControls()

Dim wpControl As Control

        For Each wpControl In controlColl
            wpControl.Visible = False
        Next
            
End Sub


Private Sub Form_Load()

'
' add all controls to the control collection
'

    Set controlColl = New Collection
    
    controlColl.Add ucFutureEventWiz1
    controlColl.Add ucImportWiz1
        
    HideAllControls
    
End Sub
Public Property Get ShowWholeCard() As Variant

    ShowWholeCard = ucImportWiz1.ShowWholeCard
    
End Property


Public Property Get filterWhereclause() As Variant

    filterWhereclause = ucImportWiz1.filterWhereclause
    
End Property

Public Property Let HideExceptionPanel(ByVal vNewValue As Variant)

    ucImportWiz1.HideExceptionPanel = vNewValue
    
End Property

Public Sub ShowFirst()

    ucImportWiz1.ShowFirst
    
End Sub

Public Property Let ConfigRecSet(ByVal vNewValue As Variant)

    ucFutureEventWiz1.ConfigRecSet = vNewValue
        
End Property

Public Property Let EmployeeRecSet(ByVal vNewValue As Variant)

    ucFutureEventWiz1.EmployeeRecSet = vNewValue

End Property

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    If UnloadMode = 0 Then
        ucImportWiz1.DateWhereClause = ""
        Cancel = 1
        Me.Hide
    End If
    
End Sub

Private Sub Form_Resize()

Dim wpControl As Control

    If Me.WindowState = 1 Then
        Exit Sub
    End If
    
    For Each wpControl In controlColl
    
        wpControl.Top = 200
        wpControl.Left = 450
        wpControl.width = Me.width - 900
        wpControl.Height = Me.Height - 1000
        
    Next
        
End Sub
Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue
    
    ucFutureEventWiz1.DeptRecSet = m_DeptRecSet
    
End Property

Public Property Let PayCodeRecSet(ByVal vNewValue As Variant)

    Set m_PayCodeRecSet = vNewValue
    
    ucFutureEventWiz1.PayCodeRecSet = m_PayCodeRecSet
    ucImportWiz1.PayCodeRecSet = m_PayCodeRecSet

End Property

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue
    
    ucImportWiz1.PayPeriodRecSet = m_PayPeriodRecSet

End Property

Public Property Let AttCodeRecSet(ByVal vNewValue As Variant)

    ucFutureEventWiz1.AttCodeRecSet = vNewValue
    
End Property

Public Property Get BadgeColl() As Variant

    Set BadgeColl = ucImportWiz1.BadgeColl
    
End Property

Public Property Get UserSet() As Variant

    UserSet = ucImportWiz1.UserSet
    
End Property

Public Property Let UserSet(ByVal vNewValue As Variant)

    ucImportWiz1.UserSet = vNewValue
    
End Property

Public Property Let LockOutDate(ByVal vNewValue As Variant)

    ucFutureEventWiz1.LockOutDate = vNewValue
    
End Property

Public Property Let DeptMapWhereStr(ByVal vNewValue As Variant)

    ucFutureEventWiz1.DeptMapWhereStr = vNewValue
    
End Property

