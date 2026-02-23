VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cErrorHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Public Sub HandleError(lngErrorNumber As Long, strErrorDescription As String, strSubroutine As String, Optional strSection As String)
Dim strMessage As String
Dim strDetail As String
Dim ADOErr As ADODB.Error
    
    strMessage = "The error number is: " & CStr(lngErrorNumber) & "." & Chr(13) & Chr(10)
    strMessage = strMessage & "The error description is: " & strErrorDescription
        
    For Each ADOErr In gApp.Database.ADOConnection.Errors
    
        strDetail = "An ODBC Error occurred. The details are below:" & Chr(13) & Chr(10)
        strDetail = strDetail & Chr(13) & Chr(10)
        strDetail = strDetail & "Source:       " & ADOErr.source & Chr(13) & Chr(10)
        strDetail = strDetail & "Native Error: " & CStr(ADOErr.NativeError) & Chr(13) & Chr(10)
        strDetail = strDetail & "SQL State:    " & CStr(ADOErr.SQLState) & Chr(13) & Chr(10)

    Next

    strDetail = strDetail & Chr(13) & Chr(10)
    strDetail = strDetail & Chr(13) & Chr(10)
    strDetail = strDetail & "The Subroutine is: " & strSubroutine & "." & Chr(13) & Chr(10)
    If strSection <> "" Then
        strDetail = strDetail & "The section of code is: " & strSection
    End If
    
    frmError.lblError.Caption = strMessage
    frmError.lblDetailError = strDetail
    frmError.Height = 2610
    
    frmError.Show 1

End Sub
