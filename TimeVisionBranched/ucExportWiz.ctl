VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "MSCAL.OCX"
Begin VB.UserControl ucExportWiz 
   ClientHeight    =   5265
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7725
   ScaleHeight     =   5265
   ScaleWidth      =   7725
   Begin VB.Frame frmDate 
      Caption         =   "Date Range"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4695
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   7095
      Begin VB.ComboBox cbDepartments 
         Height          =   315
         Left            =   4800
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   360
         Width           =   2055
      End
      Begin VB.CommandButton cmdOK 
         Caption         =   "OK"
         Height          =   375
         Left            =   4920
         TabIndex        =   8
         Top             =   4200
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   5880
         TabIndex        =   7
         Top             =   4200
         Width           =   975
      End
      Begin VB.TextBox txtStopdate 
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   3000
         Width           =   1215
      End
      Begin VB.TextBox txtStartdate 
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   2280
         Width           =   1215
      End
      Begin VB.OptionButton opStop 
         Caption         =   "End Date"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   3000
         Width           =   1215
      End
      Begin VB.OptionButton opStart 
         Caption         =   "Start Date"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   2280
         Value           =   -1  'True
         Width           =   1335
      End
      Begin MSACAL.Calendar Calendar1 
         Height          =   2775
         Left            =   2520
         TabIndex        =   3
         Top             =   1320
         Width           =   4455
         _Version        =   524288
         _ExtentX        =   7858
         _ExtentY        =   4895
         _StockProps     =   1
         BackColor       =   -2147483633
         Year            =   1998
         Month           =   6
         Day             =   29
         DayLength       =   1
         MonthLength     =   2
         DayFontColor    =   0
         FirstDay        =   1
         GridCellEffect  =   1
         GridFontColor   =   10485760
         GridLinesColor  =   -2147483632
         ShowDateSelectors=   -1  'True
         ShowDays        =   -1  'True
         ShowHorizontalGrid=   -1  'True
         ShowTitle       =   -1  'True
         ShowVerticalGrid=   -1  'True
         TitleFontColor  =   12582912
         ValueIsNull     =   0   'False
         BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Department:"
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
         Left            =   2760
         TabIndex        =   10
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Select the date range"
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
         Left            =   240
         TabIndex        =   6
         Top             =   960
         Width           =   6735
      End
   End
   Begin ComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   1
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ucExportWiz.ctx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "ucExportWiz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private stepCounter As Integer
Private m_Utility As cUtility
Private m_WhereClause As String
Private m_StartDate As String
Private m_EndDate As String
Private m_recSet As ADODB.Recordset
Private m_UserSet As Boolean
Private m_DeptRecSet As ADODB.Recordset

Private Sub Calendar1_Click()
Dim seldate As String

    seldate = Format(CStr(Calendar1.Month) + "/" + CStr(Calendar1.Day) + "/" + CStr(Calendar1.Year), "mm/dd/yyyy")

    If opStart.Value = True Then
        txtStartdate.Text = seldate
        m_StartDate = seldate
    Else
        txtStopdate.Text = seldate
        m_EndDate = seldate
    End If
      
End Sub

Private Sub cmdCancel_Click()

    m_UserSet = False
    frmExport.Hide

End Sub

Private Sub cmdok_Click()

    m_StartDate = txtStartdate.Text
    m_EndDate = txtStopdate.Text
    m_UserSet = True
    frmExport.Hide
    
End Sub

Private Sub UserControl_Initialize()
Dim tempitem As listitem

    Set m_Utility = New cUtility

    frmDate.Top = 10
    frmDate.Left = 10

    txtStartdate.Text = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    txtStopdate.Text = Format(DateAdd("d", -1, Date$), "mm/dd/yyyy")
    m_StartDate = Format(DateAdd("d", -7, Date$), "mm/dd/yyyy")
    m_EndDate = Format(Date$, "mm/dd/yyyy")
    Calendar1.Day = Mid$(Format(Date$, "mm/dd/yyyy"), 4, 2)
    Calendar1.Month = Mid$(Format(Date$, "mm/dd/yyyy"), 1, 2)
    Calendar1.Year = Mid$(Format(Date$, "mm/dd/yyyy"), 7, 4)
    
    
End Sub
Public Property Let DeptRecSet(ByVal vNewValue As Variant)

    Set m_DeptRecSet = vNewValue
    FillDeptCombo
    
End Property

Public Property Get StartDate() As Variant

    StartDate = m_StartDate
    
End Property


Public Property Get EndDate() As Variant

    EndDate = m_EndDate
    
End Property


Public Property Get UserSet() As Variant

    UserSet = m_UserSet
    
End Property


Public Sub HideCommandButtons()
cmdCancel.Visible = False
cmdok.Visible = False
End Sub

Public Sub HideEndDates()
opStop.Visible = False
txtStopdate.Visible = False
End Sub

Public Sub FillDeptCombo()
    '
    ' fill department combo
    '
    cbDepartments.AddItem "* All *"
    
    If Not (m_DeptRecSet.EOF And m_DeptRecSet.BOF) Then

        m_DeptRecSet.MoveFirst
        
        Do While Not m_DeptRecSet.EOF
            cbDepartments.AddItem Trim(m_DeptRecSet!Description)
            m_DeptRecSet.MoveNext
        Loop
        
    End If
    
    cbDepartments.ListIndex = 0

End Sub

Public Property Get DeptIndex() As Variant

    DeptIndex = cbDepartments.ListIndex
    
End Property

