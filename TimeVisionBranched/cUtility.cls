VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cUtility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'--------------------------------------------------------------------------------------------
'
' AUTHOR:       Rich Omer
'
'
'
' SYNOPSIS:     Generic m_Utility functions
'
' DESCRIPTION:  This class is a collection of general purpose functions which are generic
'               across most applications and basic operating system call wrappers.
'
' NOTES:        Any application specific m_Utility functions should be placed in their own
'               separate AppSpecific class or BAS module to create unwanted dependencies.
'
'--------------------------------------------------------------------------------------------

Option Explicit

' API declarations
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" _
        (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" _
        (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" _
        (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" _
        (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" _
        (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" _
        (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, _
        ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal y As Long, _
        ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long


' Set window position constants
Const conHwndTopmost = -1
Const conHwndNoTopmost = -2
Const conSwpNoActivate = &H10
Const conSwpShowWindow = &H40


' Reg Key Security Options...
Const READ_CONTROL = &H20000
Const KEY_QUERY_VALUE = &H1
Const KEY_SET_VALUE = &H2
Const KEY_CREATE_SUB_KEY = &H4
Const KEY_ENUMERATE_SUB_KEYS = &H8
Const KEY_NOTIFY = &H10
Const KEY_CREATE_LINK = &H20
Const KEY_ALL_ACCESS = KEY_QUERY_VALUE + KEY_SET_VALUE + _
                       KEY_CREATE_SUB_KEY + KEY_ENUMERATE_SUB_KEYS + _
                       KEY_NOTIFY + KEY_CREATE_LINK + READ_CONTROL
                     
' Reg Key ROOT Types...
Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const ERROR_SUCCESS = 0
Const REG_SZ = 1                         ' Unicode nul terminated string
Const REG_DWORD = 4                      ' 32-bit number

' API Constants
Private Const GWL_STYLE         As Long = (-16)
Private Const WS_CAPTION        As Long = &HC00000
Private Const WS_CAPTION_NOT    As Long = &HFFFFFFFF - WS_CAPTION

Private Const gREGKEYSYSINFOLOC As String = "SOFTWARE\Microsoft\Shared Tools Location"
Private Const gREGKEYSYSINFO    As String = "SOFTWARE\Microsoft\Shared Tools\MSINFO"

Private Const gREGVALSYSINFOLOC As String = "MSINFO"
Private Const gREGVALSYSINFO    As String = "PATH"

' NT location of user name and company
Private Const gNTREGKEYINFO     As String = "SOFTWARE\Microsoft\Windows NT\CurrentVersion"
Private Const gNTREGVALUSER     As String = "RegisteredOwner"
Private Const gNTREGVALCOMPANY  As String = "RegisteredOrganization"

' Win95 locataion of user name and company
Private Const g95REGKEYINFO     As String = "Software\Microsoft\MS Setup (ACME)\User Info"
Private Const g95REGVALUSER     As String = "DefName"
Private Const g95REGVALCOMPANY  As String = "DefCompany"

' Change these to what you want the default name and user info to be
Private Const DEFAULT_USER_NAME As String = "USER INFORMATION NOT AVAILABLE"
Private Const DEFAULT_USER_INFO As String = vbNullString

' Information for warning information at bottom of form
Private Const gWarningInfo      As String = "generic warning information"

Private mBoxHeight              As Integer
Private mStyle                  As StyleType
Private mTitleBarHidden         As Boolean

' Type declarations
Private Type StyleType
    OldStyle As Long
    NewStyle As Long
End Type 'StyleType

Public Function UTRecSetBinarySearch(recSet As ADODB.Recordset, search As Variant, rowCount As Long, fieldPosition As Integer, Location As Long) As Boolean
    Dim Index As Long
    Dim first As Long
    Dim last As Long
    Dim middle As Long
        
        
    If rowCount = 0 Then
        UTRecSetBinarySearch = False
        Exit Function
    End If
    
    first = 1
    last = rowCount
    
    Do
    
        middle = (first + last) \ 2
        recSet.MoveFirst
        recSet.Move middle - 1
        
        If Trim(recSet.Fields(fieldPosition)) = Trim(search) Then
            UTRecSetBinarySearch = True
            Location = middle
            Exit Function
        ElseIf recSet.Fields(fieldPosition) < search Then
            first = middle + 1
        Else
            last = middle - 1
        End If
        
    Loop Until first > last
    
    UTRecSetBinarySearch = False
    
End Function


Public Function UTGenUniqueID() As String
Dim IDStr As String

    Randomize
    IDStr = Format(Date, "YYMMDD")
    IDStr = IDStr + CStr(Int((999999 - 100000 + 1) * Rnd + 100000))
    UTGenUniqueID = IDStr

End Function

Public Sub UTAlwaysOnTop(hwnd As Long, flag As Boolean, xPos As Long, yPos As Long, width As Long, length As Long)
    
    If flag Then
        ' Turn on the TopMost attribute.
        SetWindowPos hwnd, conHwndTopmost, xPos, yPos, width, length, conSwpNoActivate Or conSwpShowWindow
    Else
        ' Turn off the TopMost attribute.
        SetWindowPos hwnd, conHwndNoTopmost, xPos, yPos, width, length, conSwpNoActivate Or conSwpShowWindow
    End If

End Sub


'
' UTAddItemToList()
'
Function UTAddItemToList(aList As Object, item As String, allowDuplicates As Boolean, warnOnDuplicate As Boolean, Optional tokenDelim, Optional tokenToCheck) As Boolean

    Dim i           As Long
    Dim tc          As Long
    Dim td          As String
    Dim tokCheck    As Boolean
    Dim foundDup    As Boolean
    
    If Trim(item$) = "" Then
        UTAddItemToList = False
        Exit Function
    End If
    
    If Not IsMissing(tokenToCheck) And Not IsMissing(tokenDelim) Then
        tc& = tokenToCheck
        td$ = tokenDelim
        tokCheck = True
    End If
    
    If Not allowDuplicates Then
        If tokCheck Then
            Dim itemToken       As String
            itemToken$ = UTTokenAt(item$, td$, tc&)
            For i& = 0 To aList.ListCount - 1
                If Trim(UTTokenAt(aList.List(i&), td$, tc&)) = itemToken$ Then
                    foundDup = True
                    Exit For
                End If
            Next i&
        Else
            For i& = 0 To aList.ListCount - 1
                If Trim(aList.List(i&)) = item$ Then
                    foundDup = True
                    Exit For
                End If
            Next i&
        End If
    End If
    
    If Not foundDup Then
        aList.AddItem item$
        UTAddItemToList = True
    ElseIf warnOnDuplicate Then
        MsgBox UTTokenAt(item$, Chr$(9), 0) + " - already included in list", 48, "Duplicate Found"
        UTAddItemToList = False
    End If
    
End Function



'
' UTApplyMask()
'
Function UTApplyMask(anItem As String, aMask As String, aPrompt As String) As String

    Dim buffer          As String
    Dim i               As Long
    Dim itemPointer     As Long
    Dim aChar           As String
    Dim itemLength      As Long
    
    itemLength& = Len(anItem$)
    itemPointer& = 1
    
    For i& = 0 To Len(aMask$) - 1
        aChar$ = Mid$(aMask$, i& + 1, 1)
        If aChar$ = aPrompt$ Then
            If itemPointer& <= itemLength& Then
                buffer$ = buffer$ + Mid$(anItem$, itemPointer&, 1)
                itemPointer& = itemPointer& + 1
            Else
                buffer$ = buffer$ + " "
            End If
        Else
            buffer$ = buffer$ + aChar$
        End If
    Next i&
    
    UTApplyMask$ = buffer$

End Function


'
' UTCanAddText()
'
Function UTCanAddText(aTextBox As Object, aLength As Integer) As Boolean
   
    Dim txtLen      As Long
    
    txtLen& = Len(aTextBox.Text)
   
    If (txtLen& < aLength) Or (txtLen& = aLength And aTextBox.SelLength > 0) Then
        UTCanAddText = True
    Else
        UTCanAddText = False
    End If
       
End Function


'
' UTClearColl()
'
Sub UTClearColl(aColl As Collection)
    Dim i       As Integer
    
    For i% = 1 To aColl.Count
        aColl.Remove 1
    Next i%
End Sub



'
' UTCommaList()
'
Function UTCommaList(sArray() As String, wrapper As String) As String
    
    On Error GoTo ERROR_UT_COMMA_LIST
    
    Dim i           As Long
    Dim aList       As String
    
    
    For i& = LBound(sArray) To UBound(sArray)
        If aList$ <> "" Then aList$ = aList$ + ","
        
        aList$ = aList$ + wrapper$ + sArray(i&) + wrapper$
    Next i&
    
    UTCommaList$ = aList$
    Exit Function
    
ERROR_UT_COMMA_LIST:
    UTCommaList$ = ""
    Exit Function
End Function

'
' UTCommaListVariant()
'
Function UTCommaListVariant(vArray() As Variant, wrapper As String) As String

    On Error GoTo ERROR_UT_COMMA_LIST_VARIANT
    
    Dim i           As Long
    Dim aList       As String
    
    
    For i& = LBound(vArray) To UBound(vArray)
        If aList$ <> "" Then aList$ = aList$ + ","
        
        aList$ = aList$ + wrapper$ + Trim(CStr(vArray(i&))) + wrapper$
    Next i&
    
    UTCommaListVariant$ = aList$
    Exit Function
    
ERROR_UT_COMMA_LIST_VARIANT:
    UTCommaListVariant$ = ""
    Exit Function

End Function



'
' UTHighlightText()
'
Sub UTHighlightText(aTextBox As Object)

    aTextBox.SelStart = 0
    aTextBox.SelLength = Len(aTextBox.Text)
    
    If aTextBox.Visible And aTextBox.Enabled Then aTextBox.SetFocus

End Sub



'
' UTLeadingZeroPad()
'
Function UTLeadingZeroPad(anItem As String, aLength As Long) As String

    Dim itemLen         As Long
    Dim theString       As String
    
    itemLen& = Len(anItem$)

    If itemLen& < aLength& Then
        theString$ = String$(aLength& - itemLen&, "0") + anItem$
    Else
        theString$ = anItem$
    End If
    
    UTLeadingZeroPad$ = theString$

End Function



'
' UTSetComboIndex()
'
Sub UTSetComboIndex(aCombo As Object, anItem As String)

    Dim i               As Long
    Dim foundItem       As Boolean
    
    For i& = 0 To aCombo.ListCount - 1
        If StrComp(aCombo.List(i&), anItem$, 1) = 0 Then
            foundItem = True
            Exit For
        End If
    Next i&
    
    If foundItem Then
        aCombo.ListIndex = i&
    Else
        aCombo.ListIndex = -1
    End If

End Sub



'
' OSUniqueFilenameInDir
'
' Extension must not begin with a "." and must be 3 chars long.
'
' dirPath may or may not end in "\".
'
Function OSUniqueFilenameInDir(ByVal dirPath As String, ByVal extension As String) As String
    Dim tname As String
    Dim FileName As String
    Dim file As Integer

    If Len(extension) > 3 Then
        extension = Left$(extension, 3)
    End If
    
    If Left$(dirPath, 1) <> "\" Then
        dirPath = dirPath + "\"
    End If
    
    If extension$ <> "" Then
        extension$ = "." & extension$
    End If

    On Error GoTo OSUNIQUEFILENAMEINDIR_ERROR

    tname = Left$(Date$, 2) + Mid$(Time$, 1, 2) + Mid$(Time$, 4, 2) + Mid$(Time$, 7, 2)
    FileName = dirPath + tname + extension

    Do
        file = FreeFile

        If file < 1 Or file > 255 Then
            MsgBox "No free file handles"
            OSUniqueFilenameInDir = ""
            Exit Function
        End If

        Open FileName For Input As file     ' If fails, its good.
        Close file

        tname = Format$(Val(tname) + 1, "00000000") ' Get 8 or more chars.

        If Len(tname) > 8 Then          ' Ensure no more than 8 chars.
            tname = Left$(tname, 8)
        End If

        FileName = dirPath + tname + extension
    Loop

OSUNIQUEFILENAMEINDIR_ERROR:
    OSUniqueFilenameInDir = FileName
    Exit Function
End Function




Sub OSStartSysInfo()
    On Error GoTo SysInfoErr
  
    Dim rc As Long
    Dim SysInfoPath As String
    
    ' Try To Get System Info Program Path\Name From Registry...
    If OSGetKeyValue(HKEY_LOCAL_MACHINE, gREGKEYSYSINFO, gREGVALSYSINFO, SysInfoPath) Then
    ' Try To Get System Info Program Path Only From Registry...
    ElseIf OSGetKeyValue(HKEY_LOCAL_MACHINE, gREGKEYSYSINFOLOC, gREGVALSYSINFOLOC, SysInfoPath) Then
        ' Validate Existence Of Known 32 Bit File Version
        If (Dir(SysInfoPath & "\MSINFO32.EXE") <> "") Then
            SysInfoPath = SysInfoPath & "\MSINFO32.EXE"
            
        ' Error - File Can Not Be Found...
        Else
            GoTo SysInfoErr
        End If
    ' Error - Registry Entry Can Not Be Found...
    Else
        GoTo SysInfoErr
    End If
    
    Call Shell(SysInfoPath, vbNormalFocus)
    
    Exit Sub
SysInfoErr:
    MsgBox "System Information Is Unavailable At This Time", vbOKOnly
End Sub


Sub UTCenterMDIChild(frmParent As Object, frmChild As Object)
    
    Dim iTop As Long
    Dim iLeft As Long

    If frmParent.WindowState <> 0 Or frmChild.WindowState <> 0 Then
        Exit Sub
    End If

    iTop = (frmParent.ScaleHeight - frmChild.Height) \ 2
    iLeft = (frmParent.ScaleWidth - frmChild.width) \ 2

    If iTop And iLeft Then
        frmChild.Move iLeft, iTop
    End If

End Sub































Sub UTRemoveLineFromINI(path As String, section As String, theAttribute As String)
    
    Dim X As Integer

    X% = WritePrivateProfileString(section$, theAttribute$, 0&, path$)

End Sub


Sub UTRemoveSectionFromINI(path As String, section As String)
    
    Dim X As Integer

    X% = WritePrivateProfileString(section$, 0&, 0&, path$)
    
End Sub






Sub UTCopyArrayToArray(source() As String, dest() As String, tc As Long)

    Dim i As Long

    ReDim dest(0 To tc&)
                    
    For i& = 0 To tc& - 1
        dest(i&) = source(i&)
    Next i&

End Sub



Sub UTFillListFromArray(myList As Object, MyArray() As String)

    Dim i As Long
                    
    Dim tc As Long

    tc& = UBound(MyArray)

    myList.Clear
    For i& = 0 To tc&
        If MyArray(i&) <> "" Then
            myList.AddItem MyArray(i&)
        End If
    Next i&

End Sub


Function UTFillTabStringWithList(lst As Object) As String

    Dim i As Long
    Dim MyString As String


    For i& = 0 To lst.ListCount - 1
        MyString$ = MyString + lst.List(i&)
        If i& <> lst.ListCount - 1 Then
            MyString$ = MyString$ + Chr(9)
        End If
    Next i&

    UTFillTabStringWithList$ = MyString$

End Function


Function UTFindNumSelectedInList(myList As Object) As Integer

    Dim i As Long
    Dim counter As Long

    counter& = 0

    For i& = 0 To myList.ListCount - 1
        If myList.Selected(i&) Then
            counter& = counter& + 1
        End If
    Next i&

    UTFindNumSelectedInList% = counter&
    
End Function


Function UTGetIndexesOfSelectedItemsInList(lst As Object) As String

    Dim i As Long
    Dim MyString As String

    For i& = 0 To lst.ListCount - 1
        If lst.Selected(i&) Then
            MyString$ = MyString$ + CStr(i&)
            If i& <> lst.ListCount - 1 Then
                MyString$ = MyString$ + Chr(9)
            End If
        End If
    Next i&

    If Right(MyString$, 1) = Chr(9) Then
        MyString$ = Left(MyString, Len(MyString$) - 1)
    End If
    
    UTGetIndexesOfSelectedItemsInList = MyString$

End Function
Function UTGetIndexFromItem(myList As Object, MyString As String) As Integer

    Dim i As Long

    MyString$ = Trim$(UCase(MyString$))

    For i& = 0 To myList.ListCount - 1
        If MyString$ = UCase(myList.List(i&)) Then
            UTGetIndexFromItem% = i&
            Exit Function
        End If
    Next i&

    UTGetIndexFromItem% = 0

End Function

Function UTGetNumOfFirstSelection(lst As Object) As Integer

    Dim i As Long

    For i& = 0 To lst.ListCount - 1
        If lst.Selected(i&) Then
            UTGetNumOfFirstSelection% = i&
            Exit Function
        End If
    Next i&
    
    UTGetNumOfFirstSelection% = 0

End Function
Function UTGetSelectedItems(lst As Object) As String

    Dim i As Long
    Dim tempStr As String

    For i& = 0 To lst.ListCount - 1
        If lst.Selected(i&) Then
            tempStr$ = tempStr$ + lst.List(i&) + Chr(9)
        End If
    Next i&

    If Right(tempStr$, 1) = Chr(9) Then
        tempStr$ = Left(tempStr$, Len(tempStr$) - 1)
    End If

    UTGetSelectedItems$ = tempStr$

End Function

Private Sub UTHideTitleBar(hwnd As Long)
'   Change the style of the form to not show a title bar
    If mTitleBarHidden Then Exit Sub
    
    mTitleBarHidden = True
    
    With mStyle
        .OldStyle = GetWindowLong(hwnd, GWL_STYLE)
        .NewStyle = .OldStyle And WS_CAPTION_NOT
        SetWindowLong hwnd, GWL_STYLE, .NewStyle
    End With 'mStyle
End Sub



Sub UTMoveSelectedItems(lst As Object, Selections As String, increment As Integer)

    Dim X As Long
    Dim i As Long
    Dim Selection As String
    Dim numSelectedItems As Long
    Dim Index As Long

    numSelectedItems& = UTFindNumSelectedInList(lst)

    If increment% = 1 Then
        If lst.Selected(lst.ListCount - 1) Then
            MsgBox "You cannot move past the end of the list"
            lst.Selected(lst.ListCount - 1) = False
        End If
        For X& = 1 To numSelectedItems&
            For i& = lst.ListCount - 1 To 0 Step -1
                If lst.Selected(i&) Then
                    Selection$ = lst.List(i&)
                    lst.RemoveItem i&
                    lst.AddItem Selection$, i& + 1
                End If
           Next i&
        Next X&
    End If
            
        
    If increment% < 0 Then
        If lst.Selected(0) Then
            MsgBox "You cannot move past the begining of the list"
            lst.Selected(0) = False
        End If
        
        For X& = 1 To numSelectedItems&
            For i& = 0 To lst.ListCount - 1
                If lst.Selected(i&) Then
                    Selection$ = lst.List(i&)
                    lst.RemoveItem i&
                    lst.AddItem Selection$, i& - 1
                End If
           Next i&
        Next X&
    End If

    '
    'Reselect items
    '

    Call UTSelectItemInList(lst, Selections$)

End Sub


Sub UTRemoveItems(lst As Object, Selections As String)

    Dim MyArray() As String
    Dim listItems As String
    Dim DeleteItems As String
    Dim i As Long
    Dim X As Long
    Dim tc As Long
    Dim numDeletes As Long

   '
   'Put list into an array
   '

    ReDim ListArray(0 To lst.ListCount)

    For i& = 0 To lst.ListCount - 1
        ListArray(i&) = lst.List(i&)
    Next i&

    tc& = UTTokenize(Selections$, Chr(9), MyArray())
    
    For i& = 0 To lst.ListCount - 1
        listItems$ = UCase(ListArray(i&))
        For X& = 0 To tc& - 1
            DeleteItems$ = UCase(MyArray(X&))
            If DeleteItems$ = listItems$ Then
                lst.RemoveItem i& - numDeletes&
                numDeletes& = numDeletes& + 1
            End If
        Next X&
    Next i&

End Sub

Function UTRemoveTokenFromDeimString(MyString As String, delim As String, token As Integer) As String

    Dim tc As Long
    Dim MyArray() As String
    Dim i As Long
    Dim result As String

    tc& = UTTokenize(MyString$, Chr(9), MyArray())

    For i& = 0 To tc& - 1
        If i& <> token Then
            result$ = result$ + MyArray(i&) + Chr(9)
        End If
    Next i&

    result$ = UTTrimTab(result$)

    UTRemoveTokenFromDeimString$ = result$

End Function


Sub UTSelectItemInList(lst As Object, item As String)

    Dim i As Long
    Dim tc As Long
    Dim X As Long
    Dim MyArray() As String
    Dim found As Boolean

    tc& = UTTokenize(item$, Chr(9), MyArray())

    found = False

    For X& = 0 To tc - 1
        For i& = 0 To lst.ListCount - 1
            If UCase(MyArray(X&)) = UCase(lst.List(i&)) Then
                lst.Selected(i&) = True
                found = True
            End If
        Next i&
    Next X&

    If Not found And lst.ListCount > 0 Then
        lst.Selected(0) = True
    End If
    
End Sub
Sub UTSetFocus(MyText As Object)

    If MyText.Visible And MyText.Enabled Then
        MyText.SetFocus
        MyText.SelStart = 0
        MyText.SelLength = Len(MyText.Text)
    End If
        
End Sub



'
' UTTokenizeColl2D()
'
Function UTTokenizeColl2D(aColl As Collection, colDelim As String, nRows As Long, nCols As Long, tokens2D() As String, startRow As Integer, endRow As Integer) As Boolean

    On Error GoTo ERROR_UTTOKENIZECOLL2D

    Dim Rows()      As String
    Dim cols()      As String
    Dim tc          As Long
    Dim i           As Long
    Dim j           As Long
        
    Erase tokens2D
    
    nRows& = (endRow - startRow) + 1
    nCols& = 0
        
    For i& = startRow To endRow
        tc& = UTTokenize(aColl(i&), colDelim$, cols$())
        
        If tc& > nCols& Then
            nCols& = tc&
            ReDim Preserve tokens2D(0 To nRows& - 1, 0 To nCols& - 1)
        End If
            
        For j& = 0 To tc& - 1
            tokens2D(i& - startRow, j&) = cols$(j)
        Next j&
        
    Next i&
    
    UTTokenizeColl2D = True
    Exit Function
    
ERROR_UTTOKENIZECOLL2D:
    UTTokenizeColl2D = False
    Exit Function
End Function

Function UTTrimTab(MyString As String) As String

    If Right(MyString$, 1) = Chr(9) Then
        MyString$ = Left(MyString$, Len(MyString$) - 1)
    End If

    UTTrimTab$ = MyString$
    
End Function


'
' UTBoolToString()
'
Function UTBoolToString(Value As Integer) As String
    If Value% Then
        UTBoolToString$ = "YES"
    Else
        UTBoolToString$ = "NO"
    End If
End Function


'
' UTRemoveSpaces()
'
Function UTRemoveSpaces(ByVal s As String) As String
    UTRemoveSpaces$ = UTReplaceStrings$(s$, " ", "")
End Function


'
' UTReplaceChars()
'
Function UTReplaceChars(ByVal s As String, ByVal rep As String, ByVal withValue As String) As String
    Dim c As Long
    Dim i As Long
    Dim ch As String
    Dim temp As String

    '
    ' Ensure s$ is not empty:
    '

    If s$ = "" Then
        UTReplaceChars$ = s$
        Exit Function
    End If

    '
    ' Ensure rep$ has exactly 1 char:
    '

    c& = Len(rep$)

    If c& < 1 Then
        UTReplaceChars$ = s$
        Exit Function
    ElseIf c& > 1 Then
        rep$ = Left$(rep$, 1)
    End If

    '
    ' If the rep$ is not in s$, then there is no need to continue.  This
    ' speeds up this function dramatically.
    '

    If InStr(s$, rep$) = 0 Then
        UTReplaceChars$ = s$
        Exit Function
    End If

    '
    ' Do the work:
    '

    c& = Len(s$)

    temp$ = ""

    For i& = 1 To c&
        ch$ = Mid$(s$, i&, 1)

        If ch$ = rep$ Then
            ch$ = withValue$
        End If

        temp$ = temp$ + ch$
    Next i&

    UTReplaceChars$ = temp$
End Function

'
' UTReplaceStrings()
'
Function UTReplaceStrings(ByVal source As String, ByVal rep As String, ByVal withValue As String) As String
    Dim remainder As String
    Dim result As String
    Dim Index As Long

    If source$ = "" Or rep$ = "" Then
        UTReplaceStrings$ = source$
        Exit Function
    End If

    remainder$ = source$
    result$ = ""
    
    Do
        Index& = InStr(remainder$, rep$)

        If Index& < 1 Then
            result$ = result$ + remainder$
            Exit Do
        End If

        result$ = result$ + Left$(remainder$, Index& - 1) + withValue$
        remainder$ = Right$(remainder$, (Len(remainder$) + 1) - (Index& + Len(rep$)))
    Loop
    
    UTReplaceStrings$ = result$
End Function

'
' UTStringToBool()
'
Function UTStringToBool(ByVal Value As String) As Integer
    UTStringToBool% = UTStringToBoolDefault%(Value$, False)
End Function


Public Function UTStringArrayCount(anArray() As String) As Long
    '
    ' If anArray() has not been dimensioned then an error occurs and the
    ' array count is returned correctly at zero.  Otherwise, add one to the
    ' UBound of anArray() as the count.  It is assumed that all arrays using this
    ' function are zero based:
    '

On Error GoTo ERR_ARRAYCOUNT:

    UTStringArrayCount = UBound(anArray()) + 1
    
    Exit Function
    
ERR_ARRAYCOUNT:
    
    UTStringArrayCount = 0
End Function

'
' UTStringToBoolDefault()
'
Function UTStringToBoolDefault(ByVal Value As String, default As Integer) As Integer
    Dim temp As Boolean

    On Error GoTo UTSTRINGTOBOOLDEFAULT_ERROR

    '
    ' Check for empty value:
    '

    Value$ = UCase$(Trim$(Value$))

    If Value$ = "" Then
        If default% Then
            temp = True
        Else
            temp = False
        End If

        UTStringToBoolDefault% = temp
        Exit Function
    End If
    
    '
    ' Handle numeric case:
    '

    If IsNumeric(Value$) Then
        If CInt(Value$) = 0 Then
            temp = False
        Else
            temp = True
        End If

        UTStringToBoolDefault% = temp
    End If

    '
    ' Handle non-numeric cases:
    '

    Select Case Value$
        Case "T", "TRUE", "Y", "YES"
            temp = True
        Case "F", "FALSE", "N", "NO"
            temp = False
        Case Else
            If default% Then
                temp = True
            Else
                temp = False
            End If
    End Select

    UTStringToBoolDefault% = temp
    Exit Function

UTSTRINGTOBOOLDEFAULT_ERROR:               ' Handles any overflow from CInt()
    If default% Then
        temp = True
    Else
        temp = False
    End If

    UTStringToBoolDefault% = temp
    Exit Function
End Function

'
' UTTokenAt()
'
' This function picks a token out of a string.
'
' NOTE: "index" is zero-based.
'
' See also UTTokenCount().
'
Function UTTokenAt(ByVal s As String, ByVal delim As String, i As Long) As String
    Dim Index As Long
    Dim tc As Long
    Dim temp As String

    If i& < 0 Or s$ = "" Or delim$ = "" Then
        UTTokenAt$ = ""
        Exit Function
    End If

    tc& = 0
    
    Do
        Index& = InStr(s$, delim$)

        If Index& = 0 Then
            temp$ = s$
        Else
            temp$ = Left$(s$, Index& - 1)
            s$ = Right$(s$, Len(s$) - (Index& + Len(delim$) - 1))
        End If

        If tc& = i& Then
            UTTokenAt$ = temp
            Exit Function
        End If

        tc& = tc& + 1

        If Index& = 0 Then
            Exit Do
        End If
    Loop

    UTTokenAt$ = ""
End Function


'
' UTTokenCount()
'
' This function treats "s" as a series of
' tokens separated by delimiters. It returns the
' number of tokens in the string.
'
' An empty string has one (empty) token.
'
' See also UTTokenAt().
'
Function UTTokenCount(ByVal s As String, ByVal delim As String) As Long
    Dim Index As Long
    Dim tc As Long

    '
    ' Take care of trivial cases:
    '

    If s$ = "" Then
        UTTokenCount& = 1
        Exit Function
    End If

    If delim$ = "" Then
        UTTokenCount& = Len(s$)
        Exit Function
    End If

    '
    ' Count the tokens:
    '

    tc& = 0

    Do
        tc& = tc& + 1

        Index& = InStr(s$, delim$)
        
        If Index& = 0 Then
            Exit Do
        Else
            s$ = Right$(s$, Len(s$) - (Index& + Len(delim$) - 1))
        End If
    Loop

    UTTokenCount& = tc&
End Function


Function UTTokenize(tokenString As String, delim As String, DynArray() As String) As Long
    
    Dim Count As Long
    Dim position As Long
    Dim lenAssigned As Long
    Dim currentStrLen As Long
    
    Erase DynArray
    
    '
    ' Initialize variabled:
    '

    Count& = 0
    position& = 1
    lenAssigned& = 1

    currentStrLen& = Len(tokenString$)

    Do
        ReDim Preserve DynArray$(0 To Count&)
        currentStrLen& = (InStr(position&, tokenString$, delim$) - position&)
        If currentStrLen& < 0 Then
            DynArray$(Count&) = Right$(tokenString$, (Len(tokenString$) - (lenAssigned& - 1)))
            Exit Do
        Else
            DynArray$(Count&) = Mid$(tokenString$, position&, currentStrLen&)
        End If
        lenAssigned& = lenAssigned& + (Len(DynArray$(Count&)) + Len(delim$))
        position& = lenAssigned&
        Count& = Count& + 1
    Loop
    
    UTTokenize& = UBound(DynArray$) + 1

End Function

'
' UTVerifyDecimalInput()
'
Function UTVerifyDecimalInput(KeyAscii As Integer) As Boolean

    If InStr("0123456789.", Chr$(KeyAscii)) <> 0 Then
        UTVerifyDecimalInput = True
    Else
        UTVerifyDecimalInput = False
    End If

End Function




'
' UTVerifyEditKeyInput()
'
' Backspace, Delete
'
Function UTVerifyEditKeyInput(KeyAscii As Integer) As Boolean
    
    If KeyAscii% = 8 Then
        UTVerifyEditKeyInput = True
    Else
        UTVerifyEditKeyInput = False
    End If
    
End Function



'
' UTVerifyIntegerInput()
'
Function UTVerifyIntegerInput(KeyAscii As Integer) As Boolean
    
    If InStr("0123456789", Chr$(KeyAscii)) <> 0 Then
        UTVerifyIntegerInput = True
    Else
        UTVerifyIntegerInput = False
    End If
    
End Function




Public Function UTGetItemIndex(ctrl As Object, item As String) As Long

    Dim i As Long

    For i& = 0 To ctrl.ListCount - 1
        If ctrl.List(i&) = item$ Then
            UTGetItemIndex& = i&
            Exit Function
        End If
    Next i&

    UTGetItemIndex& = -1

End Function

'
' UTTokenize2D()
'
Function UTTokenize2D(buffer As String, rowDelim As String, colDelim As String, nRows As Long, nCols As Long, tokens2D() As String) As Boolean

    On Error GoTo ERROR_UTTOKENIZE2D

    Dim Rows()      As String
    Dim cols()      As String
    Dim i           As Long
    Dim j           As Long
        
    Erase tokens2D
    
    nRows& = UTTokenize(buffer$, rowDelim$, Rows$())
    nCols& = UTTokenize(Rows$(0), colDelim$, cols$())
    
    ReDim tokens2D(nRows&, nCols&)
    
    For i& = 0 To nRows& - 1
        UTTokenize Rows$(i&), colDelim$, cols$()
        For j& = 0 To nCols& - 1
            tokens2D(i&, j&) = cols$(j)
        Next j&
    Next i&
    
    UTTokenize2D = True
    Exit Function
    
ERROR_UTTOKENIZE2D:
    UTTokenize2D = False
    Exit Function
End Function



'
' Reviewed: 3/28/96
' Author: RJD
'
Public Function OSDirExists(path As String) As Boolean

    Dim tokenCount As Long
    Dim i As Long
    Dim tempPath As String
    Dim result As String
    Dim tokens() As String
    
    tokenCount& = UTTokenize(path$, "\", tokens())
    
    If tokenCount& < 1 Then
        OSDirExists = False
        Exit Function
    End If
    
    For i& = 0 To tokenCount& - 1
        
        If tempPath$ = "" Then
            tempPath$ = tokens(i&)
        Else
            tempPath$ = tempPath$ & "\" & tokens(i&)
        End If
        result$ = Dir(tempPath$, vbDirectory) <> ""
        If result$ = False Then
            OSDirExists = False
            Exit Function
        End If
        
    Next i&
    
    OSDirExists = True
    
End Function


'
' Reviewed: 3/28/96
' Author: RJD
'
Public Function UTGetIniEntry(ByVal path As String, ByVal section As String, ByVal attrName As String) As String
    Dim buffer As String
    Dim result As Long
    
    '
    ' Allocate a buffer and attempt to get the value:
    '

    buffer$ = String$(255, " ")

    result& = GetPrivateProfileString(section$, attrName$, "", buffer$, Len(buffer$), path$)

    '
    ' If we got a value, return it:
    '

    If result& > 0 Then
        UTGetIniEntry$ = Trim$(Left$(buffer$, result&))
    Else
        UTGetIniEntry$ = ""
    End If

End Function


'
' Reviewed: 3/28/96
' Author: RJD
'
Sub UTSetIniEntry(ByVal path As String, ByVal section As String, ByVal attrName As String, ByVal Value As String)
    Dim ignore As Long

    ignore& = WritePrivateProfileString(section$, attrName$, Value$, path$)
End Sub


Private Sub UTShowTitleBar(hwnd As Long)
'   Change the style of the form to show a title bar
    If Not mTitleBarHidden Then Exit Sub
    mTitleBarHidden = False
    SetWindowLong hwnd, GWL_STYLE, mStyle.OldStyle
End Sub



'
' OSFilenameFromPath()
'
' Returns the last path component from the path given,
' with no "\" anywhere. The extension (if any) is left
' intact.
'
Function OSFilenameFromPath(ByVal path As String) As String
    Dim c As Long
    Dim i As Long
    Dim temp As String
    Dim ch As String

    '
    ' Strip the last path component from the path:
    '

    c& = Len(path$)

    temp$ = ""

    For i& = c& To 1 Step -1
        ch$ = Mid$(path$, i&, 1)

        If ch$ = "\" Then
            Exit For
        End If

        temp$ = ch$ + temp$
    Next i&

    OSFilenameFromPath$ = temp$
End Function


Public Function OSFileNameWithoutExtension(FileName As String) As String

    Dim Count As Long

    Count& = InStr(FileName$, ".")

    If Count& = 0 Then
        OSFileNameWithoutExtension$ = FileName$
        Exit Function
    Else
        OSFileNameWithoutExtension$ = Left$(FileName$, Count& - 1)
    End If

End Function
Private Function OSGetKeyValue(KeyRoot As Long, KeyName As String, SubKeyRef As String, ByRef KeyVal As String) As Boolean
    Dim i As Long                                           ' Loop Counter
    Dim rc As Long                                          ' Return Code
    Dim hKey As Long                                        ' Handle To An Open Registry Key
    Dim hDepth As Long                                      '
    Dim KeyValType As Long                                  ' Data Type Of A Registry Key
    Dim tmpVal As String                                    ' Temporary Storage For A Registry Key Value
    Dim KeyValSize As Long                                  ' Size Of Registry Key Variable
    '------------------------------------------------------------
    ' Open RegKey Under KeyRoot {HKEY_LOCAL_MACHINE...}
    '------------------------------------------------------------
    rc = RegOpenKeyEx(KeyRoot, KeyName, 0, KEY_ALL_ACCESS, hKey) ' Open Registry Key
    
    If (rc <> ERROR_SUCCESS) Then GoTo GetKeyError          ' Handle Error...
    
    tmpVal = String$(1024, 0)                             ' Allocate Variable Space
    KeyValSize = 1024                                       ' Mark Variable Size
    
    '------------------------------------------------------------
    ' Retrieve Registry Key Value...
    '------------------------------------------------------------
    rc = RegQueryValueEx(hKey, SubKeyRef, 0, _
                         KeyValType, tmpVal, KeyValSize)    ' Get/Create Key Value
                        
    If (rc <> ERROR_SUCCESS) Then GoTo GetKeyError          ' Handle Errors
    
    If (Asc(Mid(tmpVal, KeyValSize, 1)) = 0) Then           ' Win95 Adds Null Terminated String...
        tmpVal = Left(tmpVal, KeyValSize - 1)               ' Null Found, Extract From String
    Else                                                    ' WinNT Does NOT Null Terminate String...
        tmpVal = Left(tmpVal, KeyValSize)                   ' Null Not Found, Extract String Only
    End If
    '------------------------------------------------------------
    ' Determine Key Value Type For Conversion...
    '------------------------------------------------------------
    Select Case KeyValType                                  ' Search Data Types...
    Case REG_SZ                                             ' String Registry Key Data Type
        KeyVal = tmpVal                                     ' Copy String Value
    Case REG_DWORD                                          ' Double Word Registry Key Data Type
        For i = Len(tmpVal) To 1 Step -1                    ' Convert Each Bit
            KeyVal = KeyVal + Hex(Asc(Mid(tmpVal, i, 1)))   ' Build Value Char. By Char.
        Next
        KeyVal = Format$("&h" + KeyVal)                     ' Convert Double Word To String
    End Select
    
    OSGetKeyValue = True                                      ' Return Success
    rc = RegCloseKey(hKey)                                  ' Close Registry Key
    Exit Function                                           ' Exit
    
GetKeyError:      ' Cleanup After An Error Has Occurred...
    KeyVal = ""                                             ' Set Return Val To Empty String
    OSGetKeyValue = False                                     ' Return Failure
    rc = RegCloseKey(hKey)                                  ' Close Registry Key
End Function
Private Function OSGetUserCompany() As String
    Dim KeyVal As String
    
'   For WindowsNT
    If (OSGetKeyValue(HKEY_LOCAL_MACHINE, gNTREGKEYINFO, gNTREGVALCOMPANY, KeyVal)) Then
        OSGetUserCompany = KeyVal
'   For Windows95
    ElseIf (OSGetKeyValue(HKEY_CURRENT_USER, g95REGKEYINFO, g95REGVALCOMPANY, KeyVal)) Then
        OSGetUserCompany = KeyVal
'   None of the above
    Else
        OSGetUserCompany = DEFAULT_USER_INFO
    End If
End Function
Private Function OSGetUserName() As String
    Dim KeyVal As String
            
'   For WindowsNT
    If (OSGetKeyValue(HKEY_LOCAL_MACHINE, gNTREGKEYINFO, gNTREGVALUSER, KeyVal)) Then
        OSGetUserName = KeyVal
'   For Windows95
    ElseIf (OSGetKeyValue(HKEY_CURRENT_USER, g95REGKEYINFO, g95REGVALUSER, KeyVal)) Then
        OSGetUserName = KeyVal
'   None of the above
    Else
        OSGetUserName = DEFAULT_USER_NAME
    End If
End Function




'
' Reviewed: 3/28/96
' Author: RJD
'
Function OSReturnPathOnly(ByVal path As String) As String
    Dim c As Long
    Dim i As Long
    Dim temp As String
    Dim ch As String

    '
    ' Strip the file component from the path:
    '

    c& = Len(path$)

    temp$ = ""

    For i& = c& To 1 Step -1
        ch$ = Mid$(path$, i&, 1)

        If ch$ = "\" Then
            Exit For
        End If
        
    Next i&

    temp$ = Left$(path, c& - (c& - i&))

    OSReturnPathOnly$ = temp$

End Function



'
' Reviewed: 3/28/96
' Author: RJD
'
Sub UTCenterFormOnScreen(frm As Object)
    
    '
    ' Prepare for error handling:
    '

    On Error GoTo CENTERFORM_ERROR

    frm.Left = (Screen.width / 2) - (frm.width / 2)
    frm.Top = (Screen.Height / 2) - (frm.Height / 2)
    Exit Sub

CENTERFORM_ERROR:
    Exit Sub

End Sub



Function UTCheckpathSize(appVersion As String) As String

    Dim tc As Long
    Dim newpath As String
    Dim i As Long
    Dim tokens() As String

    tc& = UTTokenize(appVersion$, "\", tokens())

    If tc& > 5 Then
        newpath$ = tokens(0) + "\...\"
        For i& = 3 To tc& - 1
            newpath$ = newpath$ + tokens(i&)
        If i& <> tc& - 1 Then
             newpath$ = newpath$ + "\"
        End If
        Next i&
    Else
        newpath$ = appVersion
    End If
    
    UTCheckpathSize$ = newpath$

End Function


'
' OSCreatePath()
'
' Create the path contained in DestPath$
' First char must be drive letter, followed by
' a ":\" followed by the path, if any.
'
Function OSCreatePath(ByVal destPath$) As Integer
    Dim backPos As Long
    Dim forePos As Long
    Dim temp As String
    
    '
    ' Prepare for error handling:
    '

    On Error GoTo OSCREATEPATH_ERROR

    '
    ' Add slash to end of path if not there already
    '

    If Right$(destPath$, 1) <> "\" Then
        destPath$ = destPath$ + "\"
    End If
          
    '
    ' Change to the root dir of the drive
    '

    ChDrive destPath$
    ChDir "\"

    '
    ' Attempt to make each directory, then change to it
    '

    backPos& = 3
    forePos& = InStr(4, destPath$, "\")

    Do While forePos& <> 0
        temp$ = Mid$(destPath$, backPos& + 1, forePos& - backPos& - 1)

        MkDir temp$
        ChDir temp$

        backPos = forePos
        forePos = InStr(backPos + 1, destPath$, "\")
    Loop
                 
    '
    ' Wrap up:
    '

    OSCreatePath% = True
    Exit Function
                 
OSCREATEPATH_ERROR:
    If Err = 75 Then
        Resume Next
    End If

    OSCreatePath% = False
    Exit Function
End Function






Public Function OSFileExists(path As String) As Integer
    Dim file As Integer

    file% = FreeFile

    If file% < 1 Or file% > 255 Then
        OSFileExists% = False
        Exit Function
    End If

    On Error GoTo OSFILEEXISTS_ERROR

    Open path$ For Input As file%
    Close file%

    OSFileExists% = True
    Exit Function

OSFILEEXISTS_ERROR:
    OSFileExists% = False
    Exit Function
End Function


Public Sub UTCenterForm(frm As Object)
    
    '
    ' Prepare for error handling:
    '

    On Error GoTo CENTERFORM_ERROR

    frm.Left = (Screen.width / 2) - (frm.width / 2)
    frm.Top = 0
    Exit Sub

CENTERFORM_ERROR:
    Exit Sub

End Sub
Public Sub UTCenterFormOnForm(frm As Object, OnFrm As Object)
    frm.Left = OnFrm.Left + (0.5 * OnFrm.width) - (0.5 * frm.width)
    frm.Top = OnFrm.Top + (0.5 * OnFrm.Height) - (0.5 * frm.Height)
End Sub







Public Function OSExtensionFromPath(path As String) As String

    Dim extension As String
    Dim i As Integer
    Dim temp As String
    
    '
    ' Check to see if there is an extension:
    '
    
    extension$ = Right$(path$, 4)
    
    If InStr(path$, ".") = 0 Then
        OSExtensionFromPath$ = ""
        Exit Function
    End If
    
    '
    ' Bump through the path pulling off the extension:
    '
    
    extension$ = Right$(path$, 1)
    
    path$ = Left$(path$, Len(path$) - 1)
    
    For i% = 0 To 2
        temp$ = Right$(path$, 1)
        If temp$ = "." Then
            Exit For
        Else
            extension$ = temp$ & extension$
        End If
        path$ = Left$(path$, Len(path$) - 1)
    Next i%

    OSExtensionFromPath$ = extension$

End Function


Public Function UTRepeatString(repeatString As String, numTimes As Long) As String

    Dim i As Long
    Dim tempString As String

    For i& = 0 To numTimes& - 1
        tempString$ = tempString$ & repeatString$
    Next i&
    
    UTRepeatString$ = tempString$

End Function

Public Function OSGetWindowDirectory() As String
Dim tempWinDir As String
Dim dirlen As Long
Dim result As Long

    dirlen = 128
    tempWinDir = Space(128)
    
    result = GetWindowsDirectory(tempWinDir, dirlen)
    OSGetWindowDirectory = Left(tempWinDir, result)
    
End Function

