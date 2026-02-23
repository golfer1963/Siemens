VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cAudits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Utility As cUtility
Private m_colAudits As Collection
Private m_CurrentItem As Integer


Public Sub AddItemToAudits(iColumnID As Integer, sColumnName As String, _
                            sOldValue As String, sNewValue As String, _
                            lngRowID As Long)
    
Dim AuditItem As cAuditItem

On Error GoTo AddItemToAuduts_ERROR:

Set AuditItem = New cAuditItem

    With AuditItem
    
        .UserID = Trim(gApp.UserID)
        .DateChange = Format(Date, "mm/dd/yyyy")
        .TimeChange = Format(Time, "hh:mm AMPM")
        .ColumnID = iColumnID
        .ColumnName = Trim(sColumnName)
        .OldValue = sOldValue
        .newValue = sNewValue
        .RowID = lngRowID
        
    End With
    
    m_colAudits.Add AuditItem
    m_CurrentItem = m_colAudits.Count

Exit Sub
    
AddItemToAuduts_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CAudits|AddItemToAuduts"

End Sub

Public Sub WriteAuditItems()

Dim sSql As String
Dim i As Integer
Dim AuditItem As cAuditItem

On Error GoTo WriteAuditItems_ERROR:
   
    For i = 1 To m_colAudits.Count
    
        Set AuditItem = m_colAudits.item(i)
        
        With AuditItem
            
            sSql = "INSERT INTO " + gApp.Database.Identifier + "AUDIT_TRAIL "
            sSql = sSql & "(userID,datechange,timechange,columnid,"
            sSql = sSql & "columnname,actiontype,oldvalue,newvalue,rowid)"
            sSql = sSql & " values ('" & .UserID & "',"
            sSql = sSql & "'" & .DateChange & "',"
            sSql = sSql & "'" & .TimeChange & "',"
            sSql = sSql & "" & .ColumnID & ","
            sSql = sSql & "'" & .ColumnName & "',"
            sSql = sSql & "'Edit from Time Card',"
            sSql = sSql & "'" & .OldValue & "',"
            sSql = sSql & "'" & .newValue & "',"
            sSql = sSql & "" & .RowID & ")"
            
        End With
        
        gApp.Database.ADOConnection.Execute sSql
         
    Next i
    
    Set m_colAudits = Nothing
        
Exit Sub
WriteAuditItems_ERROR:

    gApp.ErrorHandler.HandleError _
    Err.Number, Err.Description, "CAudits|WriteAuditItems"

End Sub

Private Sub Class_Initialize()

    Set m_Utility = New cUtility
    Set m_colAudits = New Collection
    
End Sub

Public Sub SetAuditsCollection()

    Set m_colAudits = New Collection
    
End Sub

