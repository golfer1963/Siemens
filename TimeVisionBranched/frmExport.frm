VERSION 5.00
Begin VB.Form frmExport 
   Caption         =   "Payroll Export Wizard"
   ClientHeight    =   4656
   ClientLeft      =   3528
   ClientTop       =   1392
   ClientWidth     =   7812
   Icon            =   "frmExport.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4656
   ScaleWidth      =   7812
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   6120
      TabIndex        =   2
      Top             =   4080
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   4920
      TabIndex        =   1
      Top             =   4080
      Width           =   1215
   End
   Begin TLEnterprise.ucDatePicker ucDatePicker1 
      Height          =   3852
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7332
      _ExtentX        =   12933
      _ExtentY        =   6795
   End
End
Attribute VB_Name = "frmExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private m_PayPeriodRecSet As ADODB.Recordset
Private m_PayPeriodTypeRecSet As ADODB.Recordset
Private m_UserSet As Boolean

Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodRecSet = vNewValue

End Property

Public Property Let PayPeriodTypeRecSet(ByVal vNewValue As Variant)

    Set m_PayPeriodTypeRecSet = vNewValue

End Property

Public Property Get EndDate() As Variant

    EndDate = ucDatePicker1.EndDate
    
End Property

Public Property Get StartDate() As Variant

    StartDate = ucDatePicker1.StartDate
    
End Property

Public Property Get UserSet() As Variant

    UserSet = m_UserSet
    
End Property

Public Sub StartProc()

    ucDatePicker1.PayPeriodRecSet = m_PayPeriodRecSet
    ucDatePicker1.PayPeriodTypeRecSet = m_PayPeriodTypeRecSet
    ucDatePicker1.FillPayPeriodCombo
    ucDatePicker1.StartProc


End Sub

Private Sub cmdCancel_Click()

    Me.Hide
    m_UserSet = False

End Sub

Private Sub cmdOK_Click()

    Me.Hide
    m_UserSet = True
    
End Sub
