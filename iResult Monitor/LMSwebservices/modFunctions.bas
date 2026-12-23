Attribute VB_Name = "modFunctions"
Option Explicit
Public myConnection As New ADODB.Connection
Public sdConnection As New ADODB.Connection
Public FileStream As New ADODB.Stream
Public IsDBconnected As Boolean
Public sdConnectionString As String
Public myTestIP As String
Public myTestPort As String
Public mDefaultProfile As String
Public Declare Function SHGetSpecialFolderPath Lib "shell32.dll" Alias "SHGetSpecialFolderPathA" (ByVal hwnd As Long, ByVal pszPath As String, ByVal csidl As Long, ByVal fCreate As Long) As Long
Public Const MAX_PATH = 260
Private Type SYSTEMTIME
   wYear         As Integer
   wMonth        As Integer
   wDayOfWeek    As Integer
   wDay          As Integer
   wHour         As Integer
   wMinute       As Integer
   wSecond       As Integer
   wMilliseconds As Integer
End Type

Private Type TIME_ZONE_INFORMATION
   Bias As Long
   StandardName(63) As Byte  'unicode (0-based)
   StandardDate As SYSTEMTIME
   StandardBias As Long
   DaylightName(63) As Byte  'unicode (0-based)
   DaylightDate As SYSTEMTIME
   DaylightBias As Long
End Type

Private Declare Function GetTimeZoneInformation Lib "kernel32" (lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long
Public localIP As String
Public websocketport As String
Private mParser As New Parser
Public PendingMessage As String

Public Function GetUDTDateTime() As String
    Const TIME_ZONE_ID_DAYLIGHT As Long = 2
    Dim tzi As TIME_ZONE_INFORMATION
    Dim dwBias As Long
    Dim sZone As String
    Dim tmp As String
    Select Case GetTimeZoneInformation(tzi)
        Case TIME_ZONE_ID_DAYLIGHT
            dwBias = tzi.Bias + tzi.DaylightBias
            sZone = " (" & Left$(tzi.DaylightName, 1) & "DT)"
        Case Else
            dwBias = tzi.Bias + tzi.StandardBias
            sZone = " (" & Left$(tzi.StandardName, 1) & "ST)"
    End Select
    tmp = "  " & Right$("00" & CStr(dwBias \ 60), 2) & Right$("00" & CStr(dwBias Mod 60), 2) & sZone
    If dwBias > 0 Then
        Mid$(tmp, 2, 1) = "-"
    Else
        Mid$(tmp, 2, 2) = "+0"
    End If
    GetUDTDateTime = Format$(Now, "ddd, dd mmm yyyy Hh:Mm:Ss") & tmp
End Function

Public Function GetSpecialFolderPath(ByVal folder_number As Long) As String
Dim Path As String

    Path = Space$(MAX_PATH)
    If SHGetSpecialFolderPath(721092, Path, _
        folder_number, False) _
    Then
        GetSpecialFolderPath = Left$(Path, InStr(Path, Chr$(0)))
    Else
        GetSpecialFolderPath = "???"
    End If
End Function

Public Sub CreateProfile(mName As String)
Dim adoCat As ADOX.Catalog, adoTable As ADOX.Table
Dim tblCollection As Collection
Dim Filenm As String, strConn As String

If Len(Dir(App.Path & "\PROFILE", vbDirectory)) = 0 Then
    MkDir App.Path & "\PROFILE"
End If

Filenm = App.Path & "\PROFILE\" & mName & ".LWP"
Set adoCat = New ADOX.Catalog
Set tblCollection = New Collection
Set adoTable = New ADOX.Table
strConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
          "Data Source=" & Filenm & ";"

On Error Resume Next
Kill Filenm
On Error GoTo 0
 
adoCat.Create (strConn)
tblCollection.Add "TEMPLATE"
With adoTable
    .Name = "TEMPLATE"
    .Columns.Append "TEMPLATENAME", adWChar, 100
    .Columns.Append "DESCRIPTION", adWChar
    .Columns("DESCRIPTION").Attributes = adColNullable
    .Columns.Append "TPHVAL", adLongVarWChar
    .Columns("TPHVAL").Attributes = adColNullable
    .Columns.Append "TPCVAL", adLongVarWChar
    .Columns("TPCVAL").Attributes = adColNullable
    .Columns.Append "TPSVAL", adLongVarWChar
    .Columns("TPSVAL").Attributes = adColNullable
    .Columns.Append "TPPVAL", adLongVarWChar
    .Columns("TPPVAL").Attributes = adColNullable
End With
adoCat.Tables.Append adoTable
Set adoTable = Nothing

Set adoTable = New ADOX.Table
tblCollection.Add "RESOURCES"
With adoTable
    .Name = "RESOURCES"
    .Columns.Append "LOCATION", adWChar, 100
    .Columns.Append "FILENAME", adWChar, 100
    .Columns.Append "FILE", adLongVarBinary
    .Columns.Append "FILEDATE", adWChar, 16
End With
adoCat.Tables.Append adoTable
Set adoTable = Nothing

Set adoTable = New ADOX.Table
tblCollection.Add "SESSIONS"
With adoTable
    .Name = "SESSIONS"
    .Columns.Append "REMOTEHOST", adWChar, 50
    .Columns.Append "SESSIONID", adWChar, 50
    .Columns.Append "SESSIONTIME", adWChar, 50
End With
adoCat.Tables.Append adoTable
Set adoTable = Nothing

Set adoTable = New ADOX.Table
tblCollection.Add "SESSIONVALUES"
With adoTable
    .Name = "SESSIONVALUES"
    .Columns.Append "SESSIONID", adWChar, 50
    .Columns.Append "PAGESOURCE", adWChar, 50
    .Columns.Append "FIELDNAME", adWChar, 50
    .Columns.Append "VALUE", adWChar, 50
End With
adoCat.Tables.Append adoTable
Set adoTable = Nothing


Set tblCollection = Nothing
Set adoCat = Nothing
 
MsgBox "New LWP Created - '" & Filenm & "'", vbInformation

End Sub

Public Sub OpenProfileConnection(mName As String)
On Error GoTo errFound
    If myConnection.State = 1 Then myConnection.Close
    myConnection.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & mName & ";User Id=;Password=;" & "Jet OLEDB:Database Password=;"
    myConnection.ConnectionTimeout = 30
    myConnection.CursorLocation = adUseClient
    myConnection.Open
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                MsgBox "Unable to connect to local database." & vbCrLf & vbCrLf & "Please check database settings.", vbExclamation + vbOKOnly, App.ProductName
            Case Else
                MsgBox Err.Description & vbCrLf & "Please Contact your Systems Administrator.", vbExclamation + vbOKOnly, App.ProductName
        End Select
        IsDBconnected = False
    Else
        IsDBconnected = True
    End If
End Sub

Public Sub OpenSourceDB()
On Error GoTo errFound
If Len(Trim(sdConnectionString)) > 0 Then
    sdConnection.ConnectionString = sdConnectionString
    sdConnection.ConnectionTimeout = 30
    sdConnection.CursorLocation = adUseClient
    sdConnection.Open
End If
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                'MsgBox "Unable to connect to local database." & vbCrLf & vbCrLf & "Please check database settings.", vbExclamation + vbOKOnly, App.ProductName
            Case Else
                'MsgBox Err.Description & vbCrLf & "Please Contact your Systems Administrator.", vbExclamation + vbOKOnly, App.ProductName
        End Select
    End If
End Sub

Public Function LoadTemplateValues(mTemplate As String, Optional mFldIndex As String = "", Optional mRequester As String = "", Optional mPostValues As String, Optional mReferer As String = "", Optional mIndex As Integer = 0) As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
Dim tempCSS As String
Dim tempScript As String
Dim tempProc As String
Dim FontFile As String
Dim FontDir As String
Dim LocalObject As String
Dim LocalObjectDir As String
Dim arrProc() As String
Dim ctr As Integer
Dim countFile As Integer
Dim arrScript() As String
Dim arrSource() As String
Dim FileDate As String
On Error GoTo errFound

If UCase(Left(Trim(mTemplate), 11)) = "/RESOURCES/" And Len(Trim(mTemplate)) > 11 Then
    If InStr(1, mTemplate, "FONTS", vbTextCompare) > 0 Then
        FontFile = Mid(Trim(mTemplate), InStr(1, Trim(mTemplate), "/fonts/", vbTextCompare) + 7)
        FontDir = Trim(GetSpecialFolderPath(20))
        FontDir = Replace(FontDir, Chr(0), "")
        If Len(Dir(FontDir & "\" & FontFile)) > 0 Then
            tempStr = LoadBinary(FontDir & "\" & FontFile)
        End If
    ElseIf InStr(1, mTemplate, "LOCALDISK", vbTextCompare) > 0 Then
        LocalObjectDir = ""
        arrSource = Split(mTemplate, "/")
        countFile = UBound(arrSource)
        LocalObject = arrSource(countFile)
        If UCase(arrSource(2)) = "LOCALDISK" Then
            For ctr = 3 To countFile - 1
                If ctr = 3 Then
                    LocalObjectDir = arrSource(ctr) & ":\"
                Else
                    LocalObjectDir = LocalObjectDir & arrSource(ctr) & "\"
                End If
            Next ctr
        End If
        If Len(Dir(LocalObjectDir & LocalObject)) > 0 Then
            tempStr = LoadBinary(LocalObjectDir & LocalObject)
        End If
    Else
        tempStr = LoadBinary(App.Path & Replace(Trim(mTemplate), "/", "\"))
    End If
ElseIf UCase(Trim(mTemplate)) = "/FAVICON.ICO" Then
    tempStr = LoadBinary(App.Path & "\RESOURCES\FAVICON.ICO")
Else
    If InStr(1, mTemplate, "?") > 0 Then
        mTemplate = Mid(mTemplate, 1, InStr(1, mTemplate, "?") - 1)
    End If
    Set rstTemp = myConnection.Execute("Select * from template where TEMPLATENAME = '" & Replace(mTemplate, "/", "") & "'")
    If rstTemp.RecordCount > 0 Then
        If Len(Trim(mFldIndex)) > 0 Then
            If IsNumeric(mFldIndex) Then
                tempStr = rstTemp.Fields(Val(mFldIndex)).Value & ""
            Else
                tempStr = rstTemp.Fields(mFldIndex).Value & ""
            End If
        Else
            tempStr = rstTemp.Fields("TPHVAL").Value & ""
            tempStr = ProcessLMSCommand(tempStr, mRequester)
            tempCSS = rstTemp.Fields("TPCVAL").Value & ""
            tempScript = rstTemp.Fields("TPSVAL").Value & ""
            tempScript = ProcessLMSCommand(tempScript, mRequester)
            tempProc = rstTemp.Fields("TPPVAL").Value & ""
            If InStr(1, tempScript, "#SP#") > 0 Then
                arrScript = Split(tempScript, "#SP#")
                If UBound(arrScript) >= 1 Then
                    If InStr(1, tempStr, "</head>", vbTextCompare) Then
                        tempStr = InsertString(tempStr, "</head>", arrScript(0), True)
                    End If
                    
                    If InStr(1, tempStr, "</body>", vbTextCompare) Then
                        tempStr = InsertString(tempStr, "</body>", arrScript(1), True)
                    Else
                        tempStr = InsertString(tempStr, "</html>", arrScript(1), True)
                    End If
                Else
                    tempStr = InsertString(tempStr, "</head>", tempScript, True)
                End If
            Else
                tempStr = InsertString(tempStr, "</head>", tempScript, True)
            End If
            tempStr = InsertString(tempStr, "</head>", tempCSS, True)
            arrProc = Split(tempProc, vbCrLf)
            For ctr = 0 To UBound(arrProc)
                tempStr = ProcessHTML(tempStr, arrProc(ctr), mRequester, mPostValues, mReferer)
                If tempStr = "AUTH_ERROR" Then
                    Exit For
                End If
            Next ctr
        End If
    End If
End If
LoadTemplateValues = tempStr
errFound:
    If Err.Number > 0 Then
        If Err.Number = 3265 Then
            Err.Clear
            Resume Next
        Else
            MsgBox Err.Number & "(" & mTemplate & "): " & Err.Description
        End If
    End If
Set rstTemp = Nothing
End Function

Public Function InsertString(mStr As String, mFindStr As String, mInsertString As String, Optional InsertBefore As Boolean = True) As String
Dim mLstr As String
Dim mRstr As String
Dim tempStr As String
If InStr(1, mStr, mFindStr, vbTextCompare) > 0 Then
    If InsertBefore Then
        mLstr = Mid(mStr, 1, InStr(1, mStr, mFindStr, vbTextCompare) - 1)
        mRstr = Mid(mStr, InStr(1, mStr, mFindStr, vbTextCompare) - 1)
        tempStr = mLstr & vbCrLf & mInsertString & vbCrLf & mRstr
    Else
        mLstr = Mid(mStr, 1, InStr(1, mStr, mFindStr, vbTextCompare) + Len(mFindStr))
        mRstr = Mid(mStr, InStr(1, mStr, mFindStr, vbTextCompare) + Len(mFindStr))
        tempStr = mLstr & vbCrLf & mInsertString & vbCrLf & mRstr
    End If
Else
    tempStr = mStr
End If
InsertString = tempStr
End Function

Private Function LoadBinary(ByVal strFileName As String) As String
Dim ff As Integer
    ff = FreeFile
    Open strFileName For Binary As #ff
        LoadBinary = Input(FileLen(strFileName), #ff)
        'LoadBinary = Base64Encode(strFileName)
    Close #ff
End Function

Public Sub ExtractResources()
Dim rstTemp As New ADODB.Recordset
Dim mFileStream As New ADODB.Stream
Dim mFileName As String
If Len(Trim(Dir(App.Path & "\resources", vbDirectory))) > 0 Then
    Do While Len(Trim(Dir(App.Path & "\RESOURCES\"))) > 0
        Kill App.Path & "\RESOURCES\" & Trim(Dir(App.Path & "\RESOURCES\"))
    Loop
Else
    MkDir App.Path & "\RESOURCES"
End If
Set rstTemp = myConnection.Execute("Select * from Resources")
If rstTemp.RecordCount > 0 Then
    With mFileStream
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .Type = adTypeBinary
            .Open
            .Write rstTemp.Fields("File").Value
            .SaveToFile App.Path & "\RESOURCES\" & rstTemp.Fields("FileName").Value, adSaveCreateOverWrite
            rstTemp.MoveNext
            .Close
        Loop
    End With
End If
End Sub

Public Function ProcessHTML(mHTML As String, lmsCommand As String, Optional nRequester As String = "", Optional mPostQuery As String = "", Optional nReferer As String = "", Optional mIndex As Integer) As String
Dim arrCommand() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim mHolder As String
Dim mSql As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
Dim tempLMScommand As String
Dim HeaderVal As String
Dim PageFound As Boolean
Dim cntString As Integer
Dim tempBody As String
Dim tempHeader As String
Dim mArrPostQuery() As String
Dim TempPostStr As String
Dim TempPostValue As String
Dim ctrPOST As Integer
mArrPostQuery = Split(mPostQuery, "&")
HeaderVal = ""
tempBody = ""
tempHeader = ""
tempStr = mHTML
cntString = 0
'Debug.Print GetSetting("LMSWS", "Wait", nRequester & "-" & mPostQuery, "2")
If Len(Trim(lmsCommand)) > 0 Then
    
    arrCommand = Split(Trim(lmsCommand), vbCr)
    For ctr = 0 To UBound(arrCommand)
        tempLMScommand = ProcessLMSCommand(arrCommand(ctr), nRequester)
        Select Case Trim(Mid(tempLMScommand, 1, InStr(1, tempLMScommand, " ")))
            Case "TOBINARY"
                If InStr(1, tempLMScommand, "GETPOST(") > 0 Then
                    cntString = InstrCount(tempLMScommand, "GETPOST(")
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        If Len(Trim(mPostQuery)) > 0 And InStr(1, mPostQuery, "=") Then
                            tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/"))
                        End If
                        cntString = cntString - 1
                        If cntString = 0 Then Exit Do
                    Loop
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), "")
                    Loop
                End If
                If InStr(1, tempLMScommand, "GETRESULTPDF(") > 0 Then
                    cntString = InstrCount(tempLMScommand, "GETRESULTPDF(")
                    Do While Not InStr(1, tempLMScommand, "GETRESULTPDF(") = 0
                        'GetResultFileLocation (Mid(tempLMScommand, InStr(1, tempLMScommand, "GETRESULTPDF(") + 13, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETRESULTPDF(") + 13) - 1))
                        tempLMScommand = Replace(tempLMScommand, "GETRESULTPDF(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETRESULTPDF(") + 13, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETRESULTPDF(") + 13)), GetResultFileLocation(Mid(tempLMScommand, InStr(1, tempLMScommand, "GETRESULTPDF(") + 13, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETRESULTPDF(") + 13) - 1)))
                        cntString = cntString - 1
                        If cntString = 0 Then Exit Do
                    Loop
                    Do While Not InStr(1, tempLMScommand, "GETRESULTPDF(") = 0
                        tempLMScommand = Replace(tempLMScommand, "GETRESULTPDF(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETRESULTPDF(") + 13, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETRESULTPDF(") + 13) - 1), "")
                    Loop
                End If
                mHolder = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, " "), InStr(1, tempLMScommand, "=") - InStr(1, tempLMScommand, " ")))
                mSql = ToBinary(Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, "=") + 1, InStr(1, tempLMScommand, ";") - 1 - InStr(1, tempLMScommand, "="))), True)
                tempStr = Replace(tempStr, mHolder, mSql)
                If InStr(1, tempStr, "|HEADSTART|") > 0 And InStr(1, tempStr, "|HEADSTOP|") > 0 Then
                    tempBody = Mid(tempStr, InStr(1, tempStr, "|HEADSTOP|") + 10)
                    tempHeader = Mid(tempStr, InStr(1, tempStr, "|HEADSTART|"), (InStr(1, tempStr, "|HEADSTOP|") + 10) - InStr(1, tempStr, "|HEADSTART|"))
                End If
            Case "!RSET"
                If InStr(1, tempLMScommand, "GETPOST(") > 0 Then
                    cntString = InstrCount(tempLMScommand, "GETPOST(")
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        If Len(Trim(mPostQuery)) > 0 And InStr(1, mPostQuery, "=") Then
                            TempPostStr = "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1)
                            TempPostStr = Mid(TempPostStr, 1, InStr(1, TempPostStr, ")"))
                            TempPostValue = Mid(TempPostStr, InStr(1, TempPostStr, "(") + 1)
                            TempPostValue = UCase(Mid(TempPostValue, 1, InStr(1, TempPostValue, ")") - 1))
                            For ctrPOST = 0 To UBound(mArrPostQuery)
                                If UCase(Mid(mArrPostQuery(ctrPOST), 1, InStr(1, mArrPostQuery(ctrPOST), "=") - 1)) = TempPostValue Then
                                    tempLMScommand = Replace(tempLMScommand, TempPostStr, Mid(mArrPostQuery(ctrPOST), InStr(1, mArrPostQuery(ctrPOST), "=") + 1))
                                End If
                            Next ctrPOST
                            'tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/"))
                        End If
                        cntString = cntString - 1
                        If cntString = 0 Then Exit Do
                    Loop
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), "")
                    Loop
                End If
'                Do While InStr(1, tempLMScommand, "GETPOST(") > 0
'                    If Len(Trim(mPostQuery)) > 0 And InStr(1, mPostQuery, "=") Then
'                        tempLMScommand = Replace(tempLMScommand, "GETPOST(" & UCase(Left(mPostQuery, InStr(1, mPostQuery, "=") - 1)) & ")", Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1))
'                    End If
'                Loop
                mHolder = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, " "), InStr(1, tempLMScommand, "=") - InStr(1, tempLMScommand, " ")))
                mSql = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, "=") + 1, InStr(1, tempLMScommand, ";") - 1 - InStr(1, tempLMScommand, "=")))
                Set rstTemp = sdConnection.Execute(mSql)
                If rstTemp.RecordCount > 0 Then
                    rstTemp.MoveFirst
                    For ctr2 = 0 To rstTemp.Fields.Count
                        If InStr(1, tempStr, mHolder & ".fld" & String(2 - Len(CStr(ctr2)), "0") & CStr(ctr2), vbTextCompare) > 0 Then
                            tempStr = Replace(tempStr, mHolder & ".fld" & String(2 - Len(CStr(ctr2)), "0") & CStr(ctr2), rstTemp.Fields(ctr2).Value & "", , , vbTextCompare)
                        End If
                    Next ctr2
                Else
                End If
            Case "!RSETJSON"
                If InStr(1, tempLMScommand, "GETPOST(") > 0 Then
                    cntString = InstrCount(tempLMScommand, "GETPOST(")
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        If Len(Trim(mPostQuery)) > 0 And InStr(1, mPostQuery, "=") Then
                            TempPostStr = "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1)
                            TempPostStr = Mid(TempPostStr, 1, InStr(1, TempPostStr, ")"))
                            TempPostValue = Mid(TempPostStr, InStr(1, TempPostStr, "(") + 1)
                            TempPostValue = UCase(Mid(TempPostValue, 1, InStr(1, TempPostValue, ")") - 1))
                            For ctrPOST = 0 To UBound(mArrPostQuery)
                                If UCase(Mid(mArrPostQuery(ctrPOST), 1, InStr(1, mArrPostQuery(ctrPOST), "=") - 1)) = TempPostValue Then
                                    tempLMScommand = Replace(tempLMScommand, TempPostStr, Mid(mArrPostQuery(ctrPOST), InStr(1, mArrPostQuery(ctrPOST), "=") + 1))
                                End If
                            Next ctrPOST
                            'tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/"))
                        End If
                        cntString = cntString - 1
                        If cntString = 0 Then Exit Do
                    Loop
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), "")
                    Loop
                End If
                mHolder = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, " "), InStr(1, tempLMScommand, "=") - InStr(1, tempLMScommand, " ")))
                mSql = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, "=") + 1, InStr(1, tempLMScommand, ";") - 1 - InStr(1, tempLMScommand, "=")))
                Set rstTemp = sdConnection.Execute(mSql)
                If rstTemp.RecordCount > 0 Then
                    If InStr(1, tempStr, mHolder & ".json", "0") > 0 Then
                        tempStr = Replace(tempStr, mHolder & ".json", RStoJSON(rstTemp))
                    End If
                Else
                    tempStr = Replace(tempStr, mHolder & ".json", "[]")
                End If
            Case "!RSETJSONC"
                If InStr(1, tempLMScommand, "GETPOST(") > 0 Then
                    cntString = InstrCount(tempLMScommand, "GETPOST(")
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        If Len(Trim(mPostQuery)) > 0 And InStr(1, mPostQuery, "=") Then
                            tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/"))
                        End If
                        cntString = cntString - 1
                        If cntString = 0 Then Exit Do
                    Loop
                    Do While Not InStr(1, tempLMScommand, "GETPOST(") = 0
                        tempLMScommand = Replace(tempLMScommand, "GETPOST(" & Mid(tempLMScommand, InStr(1, tempLMScommand, "GETPOST(") + 8, Len(tempLMScommand) - (InStr(1, tempLMScommand, "GETPOST(") + 8) - 1), "")
                    Loop
                End If
                mHolder = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, " "), InStr(1, tempLMScommand, "=") - InStr(1, tempLMScommand, " ")))
                mSql = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, "=") + 1, InStr(1, tempLMScommand, ";") - 1 - InStr(1, tempLMScommand, "=")))
                Set rstTemp = sdConnection.Execute(mSql)
                If rstTemp.RecordCount > 0 Then
                    If InStr(1, tempStr, mHolder & ".json", "0") > 0 Then
                        tempStr = Replace(tempStr, mHolder & ".json", RStoJSON(rstTemp, True))
                    End If
                Else
                    tempStr = Replace(tempStr, mHolder & ".json", "[]")
                End If
            Case "HEADER"
                If Len(HeaderVal) = 0 Then
                    HeaderVal = Trim(Mid(tempLMScommand, 7))
                Else
                    HeaderVal = HeaderVal & vbCrLf & Trim(Mid(tempLMScommand, 7))
                End If
'                tempStr = HeaderVal & vbCrLf & tempStr
'                mHolder = Trim(Mid(tempLMScommand, InStr(1, tempLMScommand, " "), InStr(1, tempLMScommand, "=") - InStr(1, tempLMScommand, " ")))
            Case "SSE"
                'tempStr
                tempStr = tempStr & "data: " & Format(Now, "mm/dd/yyyy HH:mm:ss") & vbCrLf & vbCrLf
            Case "MAKEPDF"
                If InStr(1, tempLMScommand, "MAKEPDF ") > 0 Then
                    If InStr(1, mPostQuery, "?") > 0 Then
                        mPostQuery = Trim(Mid(mPostQuery, InStr(1, mPostQuery, "?") + 1))
                    End If
                    cntString = InstrCount(tempLMScommand, "MAKEPDF ")
                    Do While Not InStr(1, tempLMScommand, "MAKEPDF ") = 0
                        If Len(Trim(mPostQuery)) > 0 And InStr(1, mPostQuery, "=") Then
                            mParser.RaiseProcessPostEvent "MAKEPDF", Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/"), mIndex
                           'mParser.InitEvent "MAKEPDF", Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/")
                           'mParser.RaiseProcessPostEvent "MAKEPDF", Replace(Mid(mPostQuery, InStr(1, mPostQuery, "=") + 1), "%2F", "/")
                           tempLMScommand = Replace(tempLMScommand, arrCommand(ctr), "")
                        End If
                        cntString = cntString - 1
                        If cntString = 0 Then Exit Do
                    Loop
                End If
            Case Else
                Select Case Trim(tempLMScommand)
                    Case "AUTHENTICATEU"
                    Case "AUTHENTICATEW"
                        tempLMScommand = ""
                        Set rstTemp = sdConnection.Execute("Select * from tbWorkStations where WSNAME like 'WEB_%' and WSSTATUS = '1' and WSIP = '" & nRequester & "'")
                        If rstTemp.RecordCount = 0 Then
                            tempStr = "AUTH_ERROR"
                        End If
                    Case Else
                        tempLMScommand = Replace(tempLMScommand, arrCommand(ctr), "")
                End Select
        End Select
    Next ctr
End If
Set rstTemp = Nothing
If Len(Trim(HeaderVal)) > 0 Then
    If InStr(1, tempStr, "|HEADSTOP|") > 0 Then
        tempStr = AppendHeader(tempStr, HeaderVal)
    Else
        HeaderVal = "|HEADSTART|" & HeaderVal & "|HEADSTOP|"
        tempStr = HeaderVal & tempStr
    End If
End If
ProcessHTML = tempStr
'ProcessHTML = Replace(tempStr, "now()", Format(Now, "HH:mm:ss"))
'If Left(ProcessHTML, 4) = "data" Then Debug.Print ProcessHTML
End Function

Private Function ProcessLMSCommand(mLMScommand As String, mRequester As String) As String
Dim tempStr As String
tempStr = mLMScommand
If InStr(1, mLMScommand, "wsv.remoteip") > 0 Then
    tempStr = Replace(tempStr, "wsv.remoteip", mRequester)
End If
If InStr(1, mLMScommand, "wsv.localip") > 0 Then
    tempStr = Replace(tempStr, "wsv.localip", localIP)
End If
If InStr(1, mLMScommand, "wsv.websocketport") > 0 Then
    tempStr = Replace(tempStr, "wsv.websocketport", websocketport)
End If
ProcessLMSCommand = tempStr
End Function

Private Function StringOccurence(Expression As String, StringToFind As String) As Integer
Dim mStart As Integer
Dim tempCtr As Integer
mStart = 1
tempCtr = 0
Do While InStr(mStart, Expression, StringToFind) > 0
    mStart = InStr(mStart, Expression, StringToFind) + 1
    tempCtr = tempCtr + 1
Loop
StringOccurence = tempCtr
End Function

Public Function GetFieldValues(mHeader As String, mFieldName As String) As String
Dim tempStr As String
Dim arrHeader() As String
Dim ctr As Integer
arrHeader = Split(mHeader, vbCrLf)
tempStr = ""
For ctr = 0 To UBound(arrHeader)
    If UCase(Left(arrHeader(ctr), Len(mFieldName))) = UCase(mFieldName) Then
        If InStr(1, arrHeader(ctr), ":") > 0 Then
            tempStr = Trim(Mid(arrHeader(ctr), InStr(1, arrHeader(ctr), mFieldName, vbTextCompare) + Len(mFieldName) + 1))
        End If
        Exit For
    End If
Next ctr
If InStr(1, tempStr, ",") > 0 Then
    GetFieldValues = Mid(tempStr, 1, InStr(1, tempStr, ",") - 1)
Else
    GetFieldValues = tempStr
End If
End Function


Private Function ToBinary(mValue As String, AsJsonData As Boolean) As String
Dim LocalObject As String
Dim LocalObjectDir As String
Dim arrSource() As String
Dim countFile As Integer
Dim ctr As Integer
Dim arrDirectory() As String
Dim tempBinStr As String
Dim ctrArr As Integer
Dim strHolder As String
Dim hasValue As Boolean
Dim arrReportVal() As String
Dim mReportDesc As String
hasValue = False
strHolder = ""
tempBinStr = ""
mReportDesc = ""
If Len(Trim(mValue)) = 0 Then
    tempBinStr = ""
Else
    arrDirectory = Split(mValue, "|")
    For ctrArr = 0 To UBound(arrDirectory)
        If InStr(1, arrDirectory(ctrArr), "^") = 0 Then
            arrReportVal = Split("^" & arrDirectory(ctrArr), "^")
        Else
            arrReportVal = Split(arrDirectory(ctrArr), "^")
        End If
        LocalObjectDir = ""
        arrSource = Split(arrReportVal(1), "/")
        countFile = UBound(arrSource)
        LocalObject = arrSource(countFile)
        If UCase(arrSource(2)) = "LOCALDISK" Then
            For ctr = 3 To countFile - 1
                If ctr = 3 Then
                    LocalObjectDir = arrSource(ctr) & ":\"
                Else
                    LocalObjectDir = LocalObjectDir & arrSource(ctr) & "\"
                End If
            Next ctr
        End If
        If Len(Dir(LocalObjectDir & LocalObject)) > 0 Then
            'ToBinary = LoadBinary(LocalObjectDir & LocalObject)
            'ToBinary = Base64EncodeString(LoadBinary(LocalObjectDir & LocalObject))
            strHolder = Base64Encode(ReadFile2(LocalObjectDir & LocalObject))
            If Len(strHolder) > 0 And Not hasValue Then
                hasValue = True
            End If
            If Len(tempBinStr) = 0 Then
                If AsJsonData Then
                    tempBinStr = """" & strHolder & """"
                    mReportDesc = """" & arrReportVal(0) & """"
                Else
                    tempBinStr = strHolder
                End If
            Else
                If AsJsonData Then
                    tempBinStr = tempBinStr & ",""" & strHolder & """"
                    mReportDesc = mReportDesc & ",""" & arrReportVal(0) & """"
                Else
                    tempBinStr = tempBinStr & "," & strHolder
                End If
            End If
            'ToBinary = ReadFile2(LocalObjectDir & LocalObject)
        '    Kill LocalObjectDir & LocalObject
        End If
    Next ctrArr
End If
If AsJsonData Then
    If hasValue Then
        ToBinary = "{" & vbCrLf & """data"":[" & tempBinStr & "]" & "," & """reportname"":[" & mReportDesc & "]" & vbCrLf & "}"
    Else
        ToBinary = "[]"
    End If
Else
    If hasValue Then
        ToBinary = tempBinStr
    Else
        ToBinary = "[]"
    End If
End If
End Function

Private Function ReadFile2(sFile As String) As Byte()
Dim nFile As Integer
Dim errTime  As Long
Dim loopCount As Integer
loopCount = 0
On Error GoTo errFound
    nFile = FreeFile
    Open sFile For Binary Access Read As #nFile
    If LOF(nFile) > 0 Then
        ReDim ReadFile2(0 To LOF(nFile) - 1)
        Get nFile, , ReadFile2
    End If
    Close #nFile
errFound:
    errTime = Timer
    If Err.Number <> 0 Then
        Do While (Timer - errTime) <= 1
            
        Loop
        loopCount = loopCount + 1
        Err.Clear
        If loopCount <= 2 Then
            Resume
        End If
    End If
End Function

Public Function SetSSE(msg As String) As String
Dim tempStr As String
tempStr = "data: " & msg
SetSSE = tempStr
End Function

Public Function InstrCount(StringToSearch As String, StringToFind As String) As Long
    If Len(StringToFind) Then
        InstrCount = UBound(Split(StringToSearch, StringToFind))
    End If
End Function

Public Function GetResultFileLocation(mSampleID As String) As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
Dim arrFileName() As String
Dim arrReportDesc() As String
Dim ctr As Integer
tempStr = ""
If sdConnection.State = 1 Then
    sdConnection.Close
    sdConnection.Open
End If
Set rstTemp = sdConnection.Execute("Select ExportLocation, ExportReportName from ftbResultExport where SampleID = '" & mSampleID & "' and ExportStatus = '5' and ExportCommand = '0'")
If rstTemp.RecordCount > 0 Then
    arrFileName = Split(rstTemp.Fields("ExportLocation").Value & "", "|")
    arrReportDesc = Split(rstTemp.Fields("ExportReportName").Value & "", "|")
    For ctr = 0 To UBound(arrFileName)
        If Len(Trim(arrFileName(ctr))) = 0 Then
            tempStr = ""
        Else
            If Left(arrFileName(ctr), 2) <> "//" And Mid(arrFileName(ctr), 2, 1) = ":" Then
                If Len(tempStr) = 0 Then
                    tempStr = arrReportDesc(ctr) & "^" & "//LOCALDISK/" & Left(arrFileName(ctr), 1) & Replace(Mid(arrFileName(ctr), 3), "\", "/")
                Else
                    tempStr = tempStr & "|" & arrReportDesc(ctr) & "^" & "//LOCALDISK/" & Left(arrFileName(ctr), 1) & Replace(Mid(arrFileName(ctr), 3), "\", "/")
                End If
            End If
        End If
    Next ctr
End If
Set rstTemp = Nothing
GetResultFileLocation = tempStr
End Function

Public Function AppendHeader(mStrValue As String, mStrToInsert As String) As String
Dim tempStr As String
Dim mStart As Integer
Dim mLen As Integer
Dim mRight As String
tempStr = ""
mStart = InStr(1, mStrValue, "|HEADSTART|")
mLen = InStr(1, mStrValue, "|HEADSTOP|")
If mStart > 0 And mLen > 0 And mLen > mStart Then
    mStart = mStart + 11
    mLen = mLen - mStart
    tempStr = Mid(mStrValue, mStart, mLen)
    tempStr = tempStr & vbCrLf & mStrToInsert
    mRight = Trim(Mid(mStrValue, InStr(1, mStrValue, "|HEADSTOP|") + 10))
    tempStr = "|HEADSTART|" & tempStr & "|HEADSTOP|" & mRight
Else
    tempStr = mStrValue
End If
AppendHeader = tempStr
End Function

Public Function RedirectPage(mUrl As String, mDelay As Integer) As String
Dim tempStr As String
If Len(mUrl) > 0 Then
    tempStr = "<!DOCTYPE html>" & vbCrLf & _
    "<html>" & vbCrLf & _
    "    <head>" & vbCrLf & _
    "    <style>.glyphicon-refresh-animate {-animation: spin .7s infinite linear;-webkit-animation: spin2 .7s infinite linear;}" & vbCrLf & _
    "    @-webkit-keyframes spin2 { from { -webkit-transform: rotate(0deg);}  to { -webkit-transform: rotate(360deg);}}" & vbCrLf & _
    "    @keyframes spin {from { transform: scale(1) rotate(0deg);}to { transform: scale(1) rotate(360deg);}}</style>" & vbCrLf & _
    "        <meta http-equiv=""refresh"" content=""" & mDelay & ";url=" & mUrl & """ />" & vbCrLf & _
    "    </head> " & vbCrLf & _
    "    <body> Please wait..." & vbCrLf & _
    "       <!--<button class=""btn btn-sm btn-warning""><span class=""glyphicon glyphicon-refresh glyphicon-refresh-animate""></span> Please wait...</button> -->" & vbCrLf & _
    "    </body>" & vbCrLf & _
    "</html>"
Else
    tempStr = ""
End If
RedirectPage = tempStr
End Function
