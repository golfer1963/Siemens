VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.OCX"
Begin VB.Form frmFind 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Find"
   ClientHeight    =   5505
   ClientLeft      =   1905
   ClientTop       =   1050
   ClientWidth     =   7470
   Icon            =   "frmFind.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   7470
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtValue 
      Height          =   375
      Left            =   5160
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin VB.CommandButton CmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   6360
      TabIndex        =   5
      Top             =   5040
      Width           =   975
   End
   Begin VB.CommandButton CmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   5280
      TabIndex        =   4
      Top             =   5040
      Width           =   975
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "Search"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   1335
   End
   Begin FPSpread.vaSpread sprFind 
      Height          =   3615
      Left            =   120
      TabIndex        =   6
      Top             =   1320
      Width           =   7215
      _Version        =   196608
      _ExtentX        =   12726
      _ExtentY        =   6376
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      OperationMode   =   2
      SelectBlockOptions=   0
      SpreadDesigner  =   "frmFind.frx":0442
   End
   Begin VB.ComboBox cmbColumns 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Search Value:"
      Height          =   375
      Left            =   3840
      TabIndex        =   7
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Search Column:"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmFind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_ColHeadersColl As Collection
Private m_ColPositionsColl As Collection
Private m_recSet As ADODB.Recordset
Private m_UserSet As Boolean

Public Property Get UserSet() As Variant

    UserSet = m_UserSet
    
End Property

Private Sub cmdCancel_Click()

    m_recSet.MoveFirst
    Me.Hide

End Sub

Private Sub cmdok_Click()
Dim Row As Integer

    m_UserSet = True
    
    m_recSet.MoveFirst
    
    If sprFind.SelBlockRow <> 0 Then
    
        sprFind.Row = sprFind.SelBlockRow
        sprFind.Col = sprFind.MaxCols
        Row = CInt(sprFind.Text)
        m_recSet.Move Row - 1
        
    End If
    
    Me.Hide
    
End Sub

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to Set values for the headers of the spread, fill the
' combo box, and set what we're looking for in the 'Find'.
'
'--------------------------------------------------------------------------------------

Public Sub SetValues(ColHeadersColl As Collection, colPositionsColl As Collection, recSet As ADODB.Recordset)

    Set m_ColHeadersColl = ColHeadersColl
    Set m_ColPositionsColl = colPositionsColl
    Set m_recSet = recSet
    
    FillCombo
    SetSprFind
    
End Sub

'-------------------------------------------------------------------------------------
'
' The purpose of this function is to Fill the Combo box with the column headings
' from the spread.
'
'--------------------------------------------------------------------------------------

Public Sub FillCombo()
Dim i As Integer

    For i = 1 To m_ColHeadersColl.Count
        cmbColumns.AddItem m_ColHeadersColl.item(i)
    Next i
    cmbColumns.ListIndex = 0
    
End Sub

Public Sub SetSprFind()
Dim i As Integer
Dim temp As Long

    With sprFind

        .MaxCols = m_ColHeadersColl.Count + 1
            'hide last row
        .Col = .MaxCols
        .ColHidden = True

        .Row = 0
        
        For i = 1 To m_ColHeadersColl.Count
        
            .Col = i
            .Text = m_ColHeadersColl.item(i)
            
        Next i
        
    End With
    
    FillSpr
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this function is to fill the Lookup Spread.
'
'--------------------------------------------------------------------------------------

Public Sub FillSpr()
Dim Row As Long
Dim Col As Long
Dim pos As Long

    m_recSet.MoveFirst
    
    With sprFind
        .MaxRows = 0
        
        Do While Not m_recSet.EOF
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            
            For Col = 1 To m_ColPositionsColl.Count
                .Col = Col
                pos = m_ColPositionsColl.item(Col)
                .Text = Trim(IIf(IsNull(m_recSet.Fields(pos).Value), "", m_recSet.Fields(pos).Value)) & Space(14)
            Next Col
            
            .Col = .MaxCols
            .Text = CStr(.Row)
            m_recSet.MoveNext
        Loop
            
        For Col = 1 To m_ColHeadersColl.Count
            .ColWidth(Col) = .MaxTextColWidth(Col)
        Next Col
    
    End With
    
End Sub

Private Sub cmdSearch_Click()
Dim Row As Long
Dim Col As Long
Dim pos As Long
Dim searchpos As Long

    searchpos = m_ColPositionsColl(cmbColumns.ListIndex + 1)
    sprFind.MaxRows = 0
    m_recSet.MoveFirst
    Row = 1
    
    With sprFind
    
        Do While Not m_recSet.EOF
            
            If InStr(1, m_recSet.Fields(searchpos).Value, txtValue, 1) = 1 Then
            
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                For Col = 1 To m_ColPositionsColl.Count
                    .Col = Col
                    pos = m_ColPositionsColl.item(Col)
                    .Text = Trim(CStr(m_recSet.Fields(pos).Value)) + Space(10)
                Next Col
                
                .Col = .MaxCols
                .Text = CStr(Row)

            End If
            
            m_recSet.MoveNext
            Row = Row + 1
            
        Loop
            
        For Col = 1 To m_ColHeadersColl.Count
            .ColWidth(Col) = .MaxTextColWidth(Col)
        Next Col
    
    End With

End Sub

Private Sub Form_Load()

    m_UserSet = False
    
End Sub

Private Sub sprFind_DblClick(ByVal Col As Long, ByVal Row As Long)

    cmdok_Click

End Sub
