VERSION 5.00
Begin VB.Form frmError 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exception"
   ClientHeight    =   2100
   ClientLeft      =   2865
   ClientTop       =   2580
   ClientWidth     =   6030
   Icon            =   "frmError.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2100
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCopytoClipboard 
      Caption         =   "Copy Error to Clipboard"
      Height          =   375
      Left            =   3840
      TabIndex        =   5
      Top             =   4920
      Width           =   2055
   End
   Begin VB.CommandButton cmdDetails 
      Caption         =   "Details >>"
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   375
      Left            =   3480
      TabIndex        =   0
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label lblDetailError 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label1"
      Height          =   2415
      Left            =   240
      TabIndex        =   4
      Top             =   2400
      Width           =   5655
   End
   Begin VB.Label Label2 
      Caption         =   "The following error occurred in your application. It may be possible to continue normally."
      Height          =   495
      Left            =   360
      TabIndex        =   3
      Top             =   120
      Width           =   5415
   End
   Begin VB.Label lblError 
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   5775
   End
End
Attribute VB_Name = "frmError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub cmdCopytoClipboard_Click()

    Clipboard.Clear
    Clipboard.SetText lblError.Caption & Chr(13) & Chr(10) & lblDetailError.Caption

End Sub

Private Sub cmdDetails_Click()

With cmdDetails
    If .Caption = "Details >>" Then
        .Caption = "Close <<"
        frmError.Height = 5775
    Else
        .Caption = "Details >>"
        frmError.Height = 2610
    End If

End With


End Sub

Private Sub cmdok_Click()

    Me.Hide
    Unload Me

End Sub

