VERSION 5.00
Begin VB.Form frmPayrollExport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Payroll Export Wizard"
   ClientHeight    =   4935
   ClientLeft      =   1710
   ClientTop       =   1020
   ClientWidth     =   7755
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   7755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TLEnterprise.ucPayrollExportWiz ucExportWiz1 
      Height          =   4455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   7858
   End
End
Attribute VB_Name = "frmPayrollExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Option Explicit

Private m_ADOConnection As ADODB.Connection



Public Property Let ADOConnection(ByVal vNewValue As Variant)

    Set m_ADOConnection = vNewValue
    ucExportWiz1.ADOConnection = m_ADOConnection

End Property

Public Property Get EndDate() As Variant

    EndDate = ucExportWiz1.EndDate
    
End Property

Public Property Get StartDate() As Variant

    StartDate = ucExportWiz1.StartDate
    
End Property

Public Property Get UserSet() As Variant

    UserSet = ucExportWiz1.UserSet
    
End Property

Public Property Get BatchID() As Variant

    BatchID = ucExportWiz1.BatchID
    
End Property

Public Property Get BadgeWhereClause() As Variant

    BadgeWhereClause = ucExportWiz1.BadgeWhereClause
    
End Property


Public Property Let PayPeriodRecSet(ByVal vNewValue As Variant)

    ucExportWiz1.PayPeriodRecSet = vNewValue
    
End Property

Public Property Get Hourly() As Variant

    Hourly = ucExportWiz1.Hourly
    
End Property

Public Property Let Hourly(ByVal vNewValue As Variant)

End Property

