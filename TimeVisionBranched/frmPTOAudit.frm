VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.Form frmPTOAudit 
   Caption         =   "PTO Audit"
   ClientHeight    =   10110
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12435
   Icon            =   "frmPTOAudit.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10110
   ScaleWidth      =   12435
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPTO 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000E&
      Height          =   375
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox txtUPTO 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000E&
      Height          =   375
      Left            =   5160
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   600
      Width           =   735
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   5520
      TabIndex        =   2
      Top             =   9600
      Width           =   1095
   End
   Begin VB.CommandButton cmdprint 
      Caption         =   "Print"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   9600
      Width           =   1095
   End
   Begin FPSpread.vaSpread sprAudit 
      Height          =   8415
      Left            =   120
      TabIndex        =   0
      Top             =   1080
      Width           =   12255
      _Version        =   196608
      _ExtentX        =   21616
      _ExtentY        =   14843
      _StockProps     =   64
      AllowDragDrop   =   -1  'True
      AllowMultiBlocks=   -1  'True
      AllowUserFormulas=   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   6
      MaxRows         =   1
      Protect         =   0   'False
      ShadowText      =   -2147483641
      SpreadDesigner  =   "frmPTOAudit.frx":000C
   End
   Begin VB.Label lbName 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   120
      Width           =   4455
   End
   Begin VB.Label lbPTO 
      Alignment       =   1  'Right Justify
      Caption         =   "Starting PTO:"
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
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label lbUPTO 
      Alignment       =   1  'Right Justify
      Caption         =   "Starting UPTO:"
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
      Left            =   3240
      TabIndex        =   5
      Top             =   600
      Width           =   1815
   End
End
Attribute VB_Name = "frmPTOAudit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private m_Badge As String
Private m_Name As String
Private m_StartingPTO As Integer
Private m_StartingCOPTO As Integer
Private m_StartingUPTO As Integer
Private m_Utility As cUtility

Public Property Let EmployeeName(ByVal vNewValue As Variant)

    m_Name = vNewValue
    
    
End Property



Public Property Let Badge(ByVal vNewValue As Variant)

    m_Badge = vNewValue
    
    
End Property

Public Property Let StartingPTO(ByVal vNewValue As Variant)

    m_StartingPTO = vNewValue
    
    
End Property

Public Property Let StartingCOPTO(ByVal vNewValue As Variant)

    m_StartingCOPTO = vNewValue
    
End Property

Public Property Let StartingUPTO(ByVal vNewValue As Variant)

    m_StartingUPTO = vNewValue
    
End Property


Public Function PopulateData() As Boolean
Dim PTOHours As Integer
Dim UPTOHours As Integer
Dim EmployeePTO As Integer
Dim EmployeeUPTO As Integer
Dim YearsofService As Integer
Dim HireMonth As Integer
Dim HireDay As Integer
Dim TweleveHourMonths As Integer
Dim MonthsofService As Integer
Dim FivePlusHourMonths As Integer
Dim TenPlusHourMonths As Integer
Dim BeginningPTO As Integer
Dim AllocatedPTO As Integer
Dim AllocatedUPTO As Integer
Dim UsedUPTO As Integer
Dim UsedPTO As Integer
Dim ActiveDate As String
Dim PTOHolder As Single
Dim OveragePTO As Integer
Dim PTORecSet As Recordset
Dim FirstDayofYear As String
Dim LastDayOfYear As String


Dim temp As Integer
Dim SQLStr As String

On Error GoTo PopulateData_ERROR

    FirstDayofYear = CStr(Year(Now)) & "/01/01"
    LastDayOfYear = CStr(Year(Now)) & "/12/31"


    SQL = "Select pay_hours,pay_date,p.paycode,p.UPTO,p.PTO,ISNULL(E.Memo,'') as Comment from day_hour_employee E,paycode P where (P.PTO=1 or P.UPTO=1) and P.paycode=E.Paycode and E.Pay_Date<='" & Format(LastDayOfYear, "yyyy/mm/dd") & "' and e.Pay_Date>='" & Format(FirstDayofYear, "yyyy/mm/dd") & "' and badge='" & Trim(m_Badge) & "'"
    Set PTORecSet = New ADODB.Recordset
    PTORecSet.CursorLocation = adUseClient
    PTORecSet.Open SQL, gApp.Database.ADOConnection, adOpenStatic, adLockReadOnly
    
    
    '
    ' Add carry over hours / minus UPTO
    '
    
    AllocatedPTO = m_StartingPTO + m_StartingCOPTO - m_StartingUPTO
    AllocatedUPTO = m_StartingUPTO
    
    txtPTO.Text = m_Utility.ConvertMinutestoTime3HourPlaces(AllocatedPTO)
    txtUPTO.Text = m_Utility.ConvertMinutestoTime3HourPlaces(AllocatedUPTO)
    lbName.Caption = m_Name

    sprAudit.MaxRows = 0
    
    For i = 1 To PTORecSet.RecordCount
    
        PTORecSet.Move i - 1, 1
    
        With sprAudit
        
        '
        ' calculate the PTO hours
        '
        ' if PTO is negative subtract from UPTO
        If PTORecSet!PTO = 1 Then
            If AllocatedPTO < PTORecSet!Pay_Hours Then
                OveragePTO = AllocatedPTO - PTORecSet!Pay_Hours
                AllocatedPTO = AllocatedPTO - (PTORecSet!Pay_Hours - OveragePTO)
                AllocatedUPTO = AllocatedUPTO + OveragePTO
            Else
                AllocatedPTO = AllocatedPTO - PTORecSet!Pay_Hours
            End If
        End If
        
        
        If PTORecSet!UPTO = 1 Then
            AllocatedUPTO = AllocatedUPTO - PTORecSet!Pay_Hours
        End If


        If AllocatedPTO < 0 Then
           AllocatedPTO = 0
        End If
            
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
           
        .Col = 1
        .CellType = CellTypeStaticText
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = Trim(PTORecSet!PayCode)
        
        .Col = 2
        .CellType = CellTypeStaticText
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = Format(PTORecSet!Pay_Date, "mm/dd/yyyy")
        
        .Col = 3
        .CellType = CellTypeStaticText
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = m_Utility.ConvertMinutestoTime(PTORecSet!Pay_Hours)

        
        .Col = 4
        .CellType = CellTypeStaticText
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = m_Utility.ConvertMinutestoTime3HourPlaces(AllocatedPTO)

         .Col = 5
        .CellType = CellTypeStaticText
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        
        If AllocatedUPTO < 0 Then
            .ForeColor = &HFF&
            .Text = "(" & m_Utility.ConvertMinutestoTime3HourPlaces(-AllocatedUPTO) & ")"
        Else
            .Text = m_Utility.ConvertMinutestoTime3HourPlaces(AllocatedUPTO)
        End If
        
        .Col = 6
        .CellType = CellTypeStaticText
        .TypeHAlign = TypeHAlignCenter
        .UserResizeCol = UserResizeOn
        .Text = Trim(PTORecSet!Comment)
            
        End With

        
    Next i
    
    Exit Function


PopulateData_ERROR:

    
    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "frmPTOAudit|PopulateData"

End Function



Public Sub StartProc()

    Set m_Utility = New cUtility
    PopulateData

End Sub




Private Sub cmdClose_Click()

    Me.Hide

End Sub

Private Sub cmdprint_Click()
On Error GoTo cmdprint_Click_ERROR

    Me.PrintForm
    
    Exit Sub
    
cmdprint_Click_ERROR:

    gApp.ErrorHandler.HandleError Err, Error, "cmdprint_Clic"
End Sub

