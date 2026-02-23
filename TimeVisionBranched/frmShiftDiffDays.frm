VERSION 5.00
Begin VB.Form frmShiftDiffDays 
   Caption         =   "Shift Differential Days"
   ClientHeight    =   5070
   ClientLeft      =   3000
   ClientTop       =   1110
   ClientWidth     =   5925
   ControlBox      =   0   'False
   Icon            =   "frmShiftDiffDays.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5070
   ScaleWidth      =   5925
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4320
      TabIndex        =   13
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   2880
      TabIndex        =   12
      Top             =   4440
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   360
      TabIndex        =   0
      Top             =   0
      Width           =   5175
      Begin VB.CommandButton cmdDeSelect 
         Caption         =   "&DeSelect"
         Height          =   375
         Left            =   3720
         TabIndex        =   11
         Top             =   1080
         Width           =   1215
      End
      Begin VB.CommandButton cmdSelectAll 
         Caption         =   "&Select All"
         Height          =   375
         Left            =   3720
         TabIndex        =   10
         Top             =   600
         Width           =   1215
      End
      Begin VB.Frame Frame2 
         Caption         =   "Shift Differential Days"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3615
         Left            =   480
         TabIndex        =   1
         Top             =   360
         Width           =   2895
         Begin VB.Frame Frame3 
            Height          =   3135
            Left            =   480
            TabIndex        =   2
            Top             =   240
            Width           =   1935
            Begin VB.CheckBox chkSunday 
               Caption         =   "Sunday"
               Height          =   195
               Left            =   360
               TabIndex        =   9
               Top             =   360
               Width           =   1095
            End
            Begin VB.CheckBox chkMonday 
               Caption         =   "Monday"
               Height          =   255
               Left            =   360
               TabIndex        =   8
               Top             =   720
               Width           =   1215
            End
            Begin VB.CheckBox chkTuesday 
               Caption         =   "Tuesday"
               Height          =   195
               Left            =   360
               TabIndex        =   7
               Top             =   1080
               Width           =   1215
            End
            Begin VB.CheckBox chkWednesday 
               Caption         =   "Wednesday"
               Height          =   255
               Left            =   360
               TabIndex        =   6
               Top             =   1440
               Width           =   1455
            End
            Begin VB.CheckBox chkThursday 
               Caption         =   "Thursday"
               Height          =   255
               Left            =   360
               TabIndex        =   5
               Top             =   1800
               Width           =   1095
            End
            Begin VB.CheckBox chkFriday 
               Caption         =   "Friday"
               Height          =   255
               Left            =   360
               TabIndex        =   4
               Top             =   2160
               Width           =   1095
            End
            Begin VB.CheckBox chkSaturday 
               Caption         =   "Saturday"
               Height          =   255
               Left            =   360
               TabIndex        =   3
               Top             =   2520
               Width           =   1215
            End
         End
      End
   End
End
Attribute VB_Name = "frmShiftDiffDays"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Monday As Integer
Private m_Tuesday As Integer
Private m_Wednesday As Integer
Private m_Thursday As Integer
Private m_Friday As Integer
Private m_Saturday As Integer
Private m_Sunday As Integer
Private m_OK As Integer


Private Sub cmdCancel_Click()

    m_OK = False

    Me.Hide
        
End Sub

Public Sub ClearCheckBoxes()

    chkSunday = 0
    chkMonday = 0
    chkTuesday = 0
    chkWednesday = 0
    chkThursday = 0
    chkFriday = 0
    chkSaturday = 0

End Sub

Private Sub cmdDeSelect_Click()

    ClearCheckBoxes
    
End Sub

Private Sub cmdOK_Click()

    m_Monday = chkMonday
    m_Tuesday = chkTuesday
    m_Wednesday = chkWednesday
    m_Thursday = chkThursday
    m_Friday = chkFriday
    m_Saturday = chkSaturday
    m_Sunday = chkSunday
 
    m_OK = True
    
    Me.Hide
    
End Sub

Private Sub cmdSelectAll_Click()

    chkSunday = 1
    chkMonday = 1
    chkTuesday = 1
    chkWednesday = 1
    chkThursday = 1
    chkFriday = 1
    chkSaturday = 1
    
End Sub

Public Property Get Sunday() As Variant

    Sunday = m_Sunday
    
End Property

Public Property Get OK() As Variant

    OK = m_OK
    
End Property

Public Property Let Sunday(ByVal vNewValue As Variant)

    m_Sunday = vNewValue
    chkSunday = m_Sunday
    
End Property

Public Property Get Monday() As Variant

    Monday = m_Monday

End Property

Public Property Let Monday(ByVal vNewValue As Variant)

    m_Monday = vNewValue
    chkMonday = m_Monday

End Property

Public Property Get Tuesday() As Variant

    Tuesday = m_Tuesday
    
End Property

Public Property Let Tuesday(ByVal vNewValue As Variant)

    m_Tuesday = vNewValue
    chkTuesday = m_Tuesday

End Property

Public Property Get Wednesday() As Variant

    Wednesday = m_Wednesday
    
End Property

Public Property Let Wednesday(ByVal vNewValue As Variant)

    m_Wednesday = vNewValue
    chkWednesday = m_Wednesday
    
End Property

Public Property Get Thursday() As Variant

    Thursday = m_Thursday

End Property

Public Property Let Thursday(ByVal vNewValue As Variant)

    m_Thursday = vNewValue
    chkThursday = m_Thursday

End Property

Public Property Get Friday() As Variant

    Friday = m_Friday
    
End Property

Public Property Let Friday(ByVal vNewValue As Variant)

    m_Friday = vNewValue
    chkFriday = m_Friday

End Property

Public Property Get Saturday() As Variant

    Saturday = m_Saturday
    
End Property

Public Property Let Saturday(ByVal vNewValue As Variant)

    m_Saturday = vNewValue
    chkSaturday = m_Saturday

End Property
