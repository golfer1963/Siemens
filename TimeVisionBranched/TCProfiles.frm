VERSION 5.00
Begin VB.Form frmTCProfiles 
   Caption         =   "Time Card Profiles"
   ClientHeight    =   3960
   ClientLeft      =   4248
   ClientTop       =   3360
   ClientWidth     =   4380
   Icon            =   "TCProfiles.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3960
   ScaleWidth      =   4380
   Begin VB.CommandButton cmdSaveCol 
      Caption         =   "Save Size"
      Height          =   375
      Left            =   2880
      TabIndex        =   7
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   2880
      TabIndex        =   6
      Top             =   2760
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2880
      TabIndex        =   5
      Top             =   3240
      Width           =   1095
   End
   Begin VB.CommandButton cmdDefault 
      Caption         =   "Set Default"
      Height          =   375
      Left            =   2880
      TabIndex        =   4
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CommandButton cmdProperties 
      Caption         =   "Properties..."
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CommandButton cmdNew 
      Caption         =   "New..."
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   840
      Width           =   1095
   End
   Begin VB.CommandButton cmdLoad 
      Caption         =   "Load"
      Height          =   375
      Left            =   2880
      TabIndex        =   1
      Top             =   360
      Width           =   1095
   End
   Begin VB.ListBox lstProfile 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3120
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   2415
   End
End
Attribute VB_Name = "frmTCProfiles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim m_ProfileRecset As ADODB.Recordset
Dim m_sprTimeEdit As vaSpread


Private Sub cmdCancel_Click()

    Me.Hide
    
End Sub

Public Sub SetDefaults()
Dim i As Integer
Dim tempLoc As Long

    If m_ProfileRecset.EOF And m_ProfileRecset.BOF Then Exit Sub
        
    m_ProfileRecset.MoveFirst
    For i = 1 To m_ProfileRecset.RecordCount
        m_ProfileRecset!Default_Profile = False
        m_ProfileRecset.Update
        m_ProfileRecset.MoveNext
    Next i
    
    m_ProfileRecset.Move lstProfile.ListIndex, 1
    m_ProfileRecset!Default_Profile = True
    m_ProfileRecset.Update
    
    FillProfileList
    
End Sub

Private Sub cmdDefault_Click()

    SetDefaults
    
End Sub


Private Sub cmdDelete_Click()

    m_ProfileRecset.Move lstProfile.ListIndex, 1
    m_ProfileRecset.Delete
    m_ProfileRecset.Update

    
    FillProfileList
    
End Sub

Private Sub cmdLoad_Click()

    m_ProfileRecset.Move lstProfile.ListIndex, 1
    Me.Hide
    
End Sub


Private Sub cmdNew_Click()

    frmEditProfile.ProfileRecSet = m_ProfileRecset
    frmEditProfile.StartNew
    frmEditProfile.Show 1
    Unload frmEditProfile
    FillProfileList
    
End Sub



Public Property Let ProfileRecSet(ByVal vNewValue As Variant)
Dim i As Integer

    Set m_ProfileRecset = vNewValue
        
    
End Property


Public Sub FillProfileList()
Dim i As Integer
Dim List_default As Integer

    lstProfile.Clear
    
    If Not (m_ProfileRecset.EOF And m_ProfileRecset.BOF) Then
        m_ProfileRecset.MoveFirst
    End If
    
    If m_ProfileRecset.EOF And m_ProfileRecset.BOF Then
        cmdDelete.Enabled = False
        cmdProperties.Enabled = False
        cmdLoad.Enabled = False
        cmdDelete.Enabled = False
        cmdDefault.Enabled = False
        Exit Sub
    End If
    
    m_ProfileRecset.MoveFirst
    
    For i = 1 To m_ProfileRecset.RecordCount
    
        If m_ProfileRecset!Default_Profile Then
            lstProfile.AddItem " **Default**  " + Trim(m_ProfileRecset!Description)
            List_default = i - 1
        Else
            lstProfile.AddItem m_ProfileRecset!Description
        End If
            
        m_ProfileRecset.MoveNext
        
    Next i
    
    lstProfile.ListIndex = List_default
    m_ProfileRecset.MoveFirst
    m_ProfileRecset.Move List_default
    
    If lstProfile.ListCount > 0 Then
        cmdDelete.Enabled = True
        cmdProperties.Enabled = True
        cmdLoad.Enabled = True
        cmdDelete.Enabled = True
        cmdDefault.Enabled = True
    End If
    
End Sub

Public Sub StartProc()

    FillProfileList

End Sub

Private Sub cmdProperties_Click()

    m_ProfileRecset.Move lstProfile.ListIndex, 1
    frmEditProfile.ProfileRecSet = m_ProfileRecset
    frmEditProfile.StartExisting
    frmEditProfile.Show 1
    Unload frmEditProfile
    FillProfileList

End Sub


Private Sub cmdSaveCol_Click()
Dim i As Integer
Dim FldPtr As Integer

On Error GoTo cmdSaveCol_Click

    For i = 1 To 27
    
        If i = 19 Then
            FldPtr = i - 1
        ElseIf i > 25 Then
            FldPtr = i - 3
        ElseIf i > 19 Then
            FldPtr = i - 2
        Else
            FldPtr = i
        End If
        
        Select Case i
        
            Case 18, 20, 25
            
            
            Case Else
            
                m_ProfileRecset.Fields(FldPtr + 28) = m_sprTimeEdit.ColWidth(i)

        End Select
                
    Next i
    
    m_ProfileRecset.Update
    
    Exit Sub
    
cmdSaveCol_Click:
    

End Sub


Public Property Let sprTimeEdit(ByVal vNewValue As Variant)

    Set m_sprTimeEdit = vNewValue
    
End Property

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    If UnloadMode = 0 Then
        Me.Hide
        Cancel = 1
    End If

End Sub

