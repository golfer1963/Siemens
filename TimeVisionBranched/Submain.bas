Attribute VB_Name = "Submain"
Option Explicit
Global gApp As CApp

Sub Main()

Dim result As Boolean
Dim m_Utility As cUtility
Dim continue As Boolean

On Error GoTo SubMain_ERROR:

    '
    ' Create new instance of the Utility class to add the PayExport Directory.tkr
    '
    
    Set m_Utility = New cUtility
    m_Utility.OSCreatePath App.path + "\PayExport"
    
    '
    ' After directory is created, set the New Utility back to nothing. tkr
    '
    
    Set m_Utility = Nothing

    Screen.MousePointer = 13

    Set gApp = New CApp
    
    '
    ' Open intellisync if present
    '
    gApp.OpenIntellisync

    gApp.ShowSplash
    
    continue = True
    
    Do While continue
    
        If gApp.Logon Then
            
            If gApp.ValidateUser Then
            
                gApp.ShowMainWindow
                gApp.HideSplash
                gApp.PopulateConfigObject
                
                result = True 'So we can go through the next part of the code. tkr
                continue = False
                
            Else
            
                If frmPassword.Status Then
                    gApp.CloseAppCanceledNewPasswordEntry
                End If
                
                continue = True

        
            End If
                    
        
        Else
            
            If frmLogin.Cancel = True Then
            
                gApp.CloseAppUserCanceledLogon
                gApp.HideSplash
                Set gApp = Nothing
                continue = False

                        
            Else
            
                gApp.CloseAppInvalidApplicationLogon
                continue = True

            End If
                 
        End If
        
    Loop
    
    Screen.MousePointer = 0
    
Exit Sub

SubMain_ERROR:
    
    MsgBox Error
    
End Sub

'--------------------------------------------------------------------------------------
'
' The purpose of this sub is to start the application. This is the first routine
' that is run as the application begins.
'
'--------------------------------------------------------------------------------------

Sub main2()
Dim result As Variant
Dim m_Utility As cUtility
Dim m_Config As cConfig

    '
    ' Create new instance of the Utility class to add the PayExport Directory.tkr
    '
    
    Set m_Utility = New cUtility
    m_Utility.OSCreatePath App.path + "\PayExport"
    
    '
    ' After directory is created, set the New Utility back to nothing. tkr
    '
    
    Set m_Utility = Nothing
    
    Screen.MousePointer = 13
    
    '
    ' Create a new instance of the Application object. tkr
    '

    Set gApp = New CApp
    
    '
    ' Open interllisync if present
    '
    gApp.OpenIntellisync
    '
    ' Show splash screen, while logging onto database. tkr
    '
    
    gApp.ShowSplash
    
    '
    ' Begin process of logging onto database. tkr
    '
    
    result = gApp.LogonDB()
    
    If result Then
        '
        ' Logon succeeded, so we'll bring up the company list. tkr
        '
    
        Screen.MousePointer = 0
        
        '
        ' Open the company recordset for DBLogin form.
        '
        
        result = frmDbLogin.OpenDynasets("")
        
        Select Case result
        
            Case 1 'Multiple companies. tkr
            
                frmDbLogin.FillCompanyList
                frmDbLogin.Show 1
                gApp.CompanyName = frmDbLogin.SelectedName
                Screen.MousePointer = 13
            
            Case -1 'Failed. tkr
            
                CloseApp
                Exit Sub
                
            Case Else
            
                '
                ' Continue, because we have 1 company,
                ' and we're already logged into that one. tkr
                '

        End Select
        
        result = True 'So we can go through the next part of the code. tkr
        
    Else
    
        CloseAppLoginFailed
        Exit Sub
        
    End If
    
    If result Then
    
        '
        ' Populate the userobject for this user id. tkr
        '
        
        result = gApp.PopulateUserObject()
        
    Else
    
        CloseAppLoginFailed 'Close application. tkr
        Exit Sub
    
    End If
    
    If result Then
    
        '
        ' Populate the config object. tkr
        '
    
        result = gApp.PopulateConfigObject()
    
    Else
    
        CloseAppLoginFailed 'Close application. tkr
        Exit Sub
    
    End If
    
    If result Then
    
        gApp.ShowMainWindow
        gApp.HideSplash
    
    Else
    
        MsgBox "User is not registered in the system", vbInformation
        gApp.HideSplash
        Set gApp = Nothing
    
    End If
    
    Screen.MousePointer = 0
    
End Sub

Public Sub CloseApp()

    gApp.HideSplash
    Set gApp = Nothing

End Sub

Public Sub CloseAppLoginFailed()

    MsgBox "Logon to database failed", vbInformation
    gApp.HideSplash
    Set gApp = Nothing

End Sub

Public Function OpenBrowser(ByVal URL As String) As Boolean

    Dim res As Long
    
    ' it is mandatory that the URL is prefixed with http:// or https://
    'If InStr(1, URL, "http", vbTextCompare) <> 1 Then URL = "http://" & URL
    
    'res = ShellExecute(0&, "open", URL, vbNullString, vbNullString, vbNormalFocus)
    
    'OpenBrowser = (res > 32)
    
End Function ' OpenBrowser
