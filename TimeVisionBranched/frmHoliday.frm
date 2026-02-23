VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmDate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Date Selector"
   ClientHeight    =   1785
   ClientLeft      =   450
   ClientTop       =   330
   ClientWidth     =   4830
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   4830
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDescription 
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   120
      Width           =   2295
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3720
      TabIndex        =   2
      Top             =   1200
      Width           =   975
   End
   Begin VB.CommandButton cmdok 
      Caption         =   "OK"
      Height          =   375
      Left            =   2880
      TabIndex        =   1
      Top             =   1200
      Width           =   975
   End
   Begin MSComCtl2.DTPicker DTStart 
      Height          =   255
      Left            =   2280
      TabIndex        =   4
      Top             =   600
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      Format          =   42532865
      CurrentDate     =   39149
   End
   Begin VB.Label lbCustsetup 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   2
      Left            =   1650
      TabIndex        =   5
      Top             =   600
      Width           =   435
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Description:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   960
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "frmDate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Seldate As String

Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub cmdok_Click()
    m_Seldate = Format(DTStart.Value, "mm/dd/yyyy")
    Me.Hide
End Sub


Private Sub Command1_Click()
    Me.Hide
End Sub


Public Property Get seldate() As Variant
    seldate = m_Seldate
End Property

Public Property Let seldate(ByVal vNewValue As Variant)
    m_Seldate = vNewValue
    DTStart.Value = vNewValue
End Property

Public Property Get Description() As Variant

    Description = txtDescription.Text
    
End Property

