VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MessageDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Property Get InstrumentID() As String
    InstrumentID = mInstrumentID
End Property

Public Property Get Version() As String
    Version = App.Major & "." & App.Minor & "." & App.Revision
End Property

Public Property Get Comments() As String
    Comments = App.Comments
End Property

Public Property Get CompanyName() As String
    CompanyName = App.CompanyName
End Property

Public Property Get MessageFormat() As String
    MessageFormat = mMessageFormat
End Property

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
End Property

Public Sub saveMsgToFile(msg As String)
    Dim mFile
    Dim Fieldir As String
    Dim FileName As String
    Dim errFound

    If GetSetting(App.Title, "Settings", "MsgSaveToFile", "0") = "1" Then
        Fieldir = GetSetting(App.Title, "Settings", "MsgFieldir", "")
        If Len(Fieldir) > 0 Then
            On Error GoTo errFound
            Fieldir = IIf(Right(Fieldir, 1) = "\", Fieldir, Fieldir & "\")
            FileName = Mid(msg, InStr(1, msg, vbCr) + 1)
            FileName = Mid(FileName, 5)
            FileName = Mid(FileName, 1, InStr(1, FileName, Chr(13)) - 2)
            If InStr(1, FileName, ".txt") = 0 Then
                FileName = FileName & ".txt"
            End If
            
            Set mFile = fsoFiles.CreateTExtFile(Fieldir & FileName, True)
            mFile.write msg
            mFile.Close
        End If
    End If
    
errFound:
    If Err.Number > 0 Then
        Resume Next
    End If
End Sub

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Public Function NAKZero() As String
    NAKZero = GetSetting(App.Title, "Settings", "NAKZero", "0")
End Function

Public Function ACKTimeOut() As String
    ACKTimeOut = GetSetting(App.Title, "Settings", "ACKTimeOut", "4")
End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim strTemp As String
Dim strTemp2 As String
Dim strHeader As String
Dim ctr As Integer
    
    '''''''''''''''''''''''''''''''''''''
    'Field(00)="ORI"
    'Field(01)=InstrumentID
    'Field(02)=Name / Patient ID
    'Field(03)=Sample ID Number
    'Field(04)=Rack Number
    'Field(05)=Tube Position
    'Field(06)=Sequence Number
    'Field(07)=Patient ID
    'Field(08)=Birthdate
    'Field(09)=Room
    'Field(10)=Age
    'Field(11)=Sex
    'Field(12)=Specimen
    'Field(13)=Reserve 6 - definitive
    'Field(14)=Doctor
    'Field(15)=Reserve 8
    'Field(16)=Reserve 9
    'Field(17)=Operator
    'Field(18)=Comments
    '''''''''''''''''''''''''''''''''''''

On Error GoTo errFound
arrTemp = Split(mess, vbCr)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
For ctr = 0 To UBound(arrTemp)
    If Len(Trim(strTemp)) = 0 Then
        If Mid(arrTemp(ctr), 4, 1) = "D" Then
            strTemp = strHeader & strTemp
            strTemp2 = Mid(arrTemp(ctr), 5, Len(arrTemp(ctr)))
            strTemp2 = Replace(strTemp2, "##", "#")
            strTemp = strTemp & "|"
            strTemp = strTemp & Trim(Mid(strTemp2, 26, 15)) & "|"
            strTemp = strTemp & Trim(Mid(strTemp2, 11, 15)) & "|"
            strTemp = strTemp & Asc(Trim(Mid(strTemp2, 43, 1))) - 32 & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            Select Case Trim(Mid(strTemp2, 41, 1))
                Case "1"
                    strTemp = strTemp & "SERUM|"
                Case "2"
                    strTemp = strTemp & "CSF|"
                Case "3"
                   strTemp = strTemp & "URINE|"
            End Select
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
            strTemp = strTemp & "|"
        End If
    End If
Next
segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim arrTemp() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim TempResult As String
Dim tempFlag As String
Dim getDateResult As Boolean
On Error GoTo errFound
getDateResult = True
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbCr)
    
    For ctr = 0 To UBound(arrTemp)
        If Mid(arrTemp(ctr), 4, 1) = "D" Then
            sampleresult = sampleresult & Mid(arrTemp(ctr), 5, Len(Mid(arrTemp(ctr), 5)) - 1)
        End If
    Next
    If Len(sampleresult) > 0 Then
        sampleresult = Replace(sampleresult, "##", "#")
        'Debug.Print sampleresult
        arrTemp = Split(sampleresult, "}")
        For ctr = 0 To UBound(arrTemp)
            If ctr = 0 Then
                If Len(Trim(Mid(arrTemp(ctr), 26, 15))) > 10 Then
                    If YearOccur(Mid(arrTemp(ctr), 26, 2)) = True Then
                        StrDate = Mid(arrTemp(ctr), 7, 2) & "/" & Mid(arrTemp(ctr), 9, 2) & "/" & Year("01/01/" & Mid(arrTemp(ctr), 26, 2))
                        StrDate = Format(StrDate, "YYYYMMdd") & Mid(arrTemp(ctr), 1, 6)
                    Else
                        StrDate = Mid(arrTemp(ctr), 7, 2) & "/" & Mid(arrTemp(ctr), 9, 2) & "/" & Year(Now)
                        StrDate = Format(StrDate, "YYYYMMdd") & Mid(arrTemp(ctr), 1, 6)
                    End If
                Else
                    StrDate = Mid(arrTemp(ctr), 7, 2) & "/" & Mid(arrTemp(ctr), 9, 2) & "/" & Year(Now)
                    StrDate = Format(StrDate, "YYYYMMdd") & Mid(arrTemp(ctr), 1, 6)
                End If
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
                ctr2 = ctr2 + 1
                ExamName = Trim(Str(Asc(Mid(arrTemp(ctr), 50, 1))))
                TempResult = Trim(Mid(arrTemp(ctr), 51, 9))

                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & TempResult & "|||" & tempFlag & strEndString
            Else
                If ctr < UBound(arrTemp) Then
                    ctr2 = ctr2 + 1
                    ExamName = Trim(Str(Asc(Mid(arrTemp(ctr), 1, 1))))
                    TempResult = Trim(Mid(arrTemp(ctr), 2, 9))
                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & TempResult & "|||" & tempFlag & strEndString
                End If
            End If
        Next
        
    End If

    If Len(Trim(strTemp)) > 0 Then
        segment_OBX = strTemp
    Else
        segment_OBX = "ERRCONV"
    End If
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo() As String
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX() As String
Dim arrOBI() As String
Dim tempstr As String
If segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempstr = ""
    arrOBX = Split(segment_OBX(message), "<SP>")
    arrOBI = Split(segment_OBI(message), vbCrLf)
    ctrOBX = UBound(arrOBX)
    ctrOBI = UBound(arrOBI)
    If ctrOBX = ctrOBI Then
        If ctrOBX > 0 Then
            For ctr = 0 To ctrOBX
                msgHL7format = arrOBX(ctr)
                OtherInfo = Split(arrOBI(ctr), "|")
                tempstr = tempstr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next ctr
        Else
            msgHL7format = segment_OBX(message)
            OtherInfo = Split(segment_OBI(message), "|")
            tempstr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempstr
End If
End Function

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String

'myMessage Fields'''''''''''''''''''''''
'Field(00)-HostID
'Field(01)-SampleNumber
'Field(02)-Rack
'Field(03)-CassPos
'Field(04)-TestReq
'Field(05)-Status
'Field(06)-RequestDate
'Field(07)-RequestBy
'Field(08)-RequestLocation
'Field(09)-RequestWard
'Field(10)-RequestRoom
'Field(11)-RequestAge
'Field(12)-RequestPriority
'Field(13)-RequestPType
'Field(14)-RequestComment
'Field(15)-RequestStatus
'Field(16)-RequestPhysicianID
'Field(17)-Reserve1
'Field(18)-Reserve2
'Field(19)-Reserve3
'Field(20)-Reserve4
'Field(21)-Reserve5
'Field(22)-PID
'Field(23)-PDISPLAYNAME
'Field(24)-PGENDER
'Field(25)-PDOB
'Field(26)-PLNAME
'Field(27)-PFNAME
'Field(28)-PMNAME
'Field(29)-Specimen
'Field(30)-Dilution
'Field(31)-RVStatus
'Field(32)-SpecimenRun
'Field(33)-Runcount
'Field(34)-SID2
'Field(35)-PeriodRUn
'Field(36)-ConcatinatedTestReq
''''''''''''''''''''''''''''''''''''''''
    Dim arrReqDet() As String
    Dim arrTestReq() As String
    Dim arrLongMsgDet() As String
    Dim ctrTestReq As Integer
    Dim ctrMsg As Integer
    Dim TempMsg As String
    Dim strLongData As String
    Dim ReturnMsg As String
    
    ctrMsg = 32
    If Len(Trim(myMessage)) > 0 Then
        arrReqDet = Split(myMessage, "|")
        arrTestReq = Split(arrReqDet(UBound(arrReqDet)), ",")
        'Header
        TempMsg = Chr(ctrMsg) & "S~R @-#N1" & Chr(32)
        TempMsg = Chr((Len(TempMsg) + 1) + 32) & TempMsg
        ReturnMsg = Chr(1) & TempMsg & OneCharCheckSumDec(TempMsg) & Chr(13)
        'FileName
        ctrMsg = ctrMsg + 1
        TempMsg = Chr(ctrMsg) & "FS" & Trim(arrReqDet(0)) & "_" & Trim(arrReqDet(1))
        TempMsg = Chr((Len(TempMsg) + 1) + 32) & TempMsg
        ReturnMsg = ReturnMsg & Chr(1) & TempMsg & OneCharCheckSumDec(TempMsg) & Chr(13)
        'Detail
        ctrMsg = ctrMsg + 1
        TempMsg = Trim(arrReqDet(1)) & String(15 - Len(arrReqDet(1)), Chr(32)) 'samplenumber
        If arrReqDet(29) = "SERUM" Then 'Specimen
            TempMsg = TempMsg & "1"
        ElseIf InStr(1, arrReqDet(29), "URINE") > 0 Then
            TempMsg = TempMsg & "3"
        Else
            TempMsg = TempMsg & "2"
        End If
        TempMsg = TempMsg & "0" 'stat
        TempMsg = TempMsg & Chr(32) 'cup position
        If Val(arrReqDet(30)) = 0 Then 'dilution factor
            TempMsg = TempMsg & "1.000"
        Else
            If Val(Mid(arrReqDet(30), 1, 5)) < 2 Then
                TempMsg = TempMsg & "1.000"
            ElseIf Val(Mid(arrReqDet(30), 1, 5)) > 9999 Then
                TempMsg = TempMsg & "9999."
            Else
                If InStr(1, Mid(arrReqDet(30), 1, 5), ".") Then
                    TempMsg = TempMsg & Mid(arrReqDet(30), 1, 5) & Mid("00000", Len(Mid(arrReqDet(30), 1, 5)) + 1)
                Else
                    TempMsg = TempMsg & Mid(arrReqDet(30), 1, 5) & "." & Mid("00000", Len(Mid(arrReqDet(30), 1, 5) & ".") + 1)
                End If
            End If
        End If
        For ctrTestReq = 0 To UBound(arrTestReq) 'test request
            If Len(Trim(arrTestReq(ctrTestReq))) > 0 Then
                If IsNumeric(arrTestReq(ctrTestReq)) Then
                    If Chr(arrTestReq(ctrTestReq)) = "#" Then
                        TempMsg = TempMsg & String(2, "#")
                    Else
                        TempMsg = TempMsg & Chr(arrTestReq(ctrTestReq))
                    End If
                End If
            End If
        Next
        TempMsg = TempMsg & "|" 'field separator
        TempMsg = TempMsg & Mid(arrReqDet(26), 1, 15) & String(15 - Len(Mid(arrReqDet(26), 1, 15)), Chr(32)) 'lname
        TempMsg = TempMsg & Mid(arrReqDet(27), 1, 9) & String(9 - Len(Mid(arrReqDet(27), 1, 9)), Chr(32)) 'fname
        TempMsg = TempMsg & IIf(Len(arrReqDet(28)) > 0, Left(arrReqDet(28), 1), Chr(32)) 'mname
        TempMsg = TempMsg & "]" 'end of sample
        If Len(TempMsg) > 87 Then
            Do While Len(TempMsg) > 0
                strLongData = Chr(ctrMsg) & "D" & Mid(TempMsg, 1, 87)
                strLongData = Chr(Len(strLongData) + 1 + 32) & strLongData
                ReturnMsg = ReturnMsg & Chr(1) & strLongData & OneCharCheckSumDec(strLongData) & Chr(13)
                strLongData = ""
                TempMsg = Mid(TempMsg, 88)
                ctrMsg = ctrMsg + 1
            Loop
        Else
            TempMsg = Chr(ctrMsg) & "D" & TempMsg
            TempMsg = Chr((Len(TempMsg) + 1) + 32) & TempMsg
            ReturnMsg = ReturnMsg & Chr(1) & TempMsg & OneCharCheckSumDec(TempMsg) & Chr(13)
            ctrMsg = ctrMsg + 1
        End If
        'End of file
        TempMsg = Chr(ctrMsg) & "Z"
        TempMsg = Chr(Len(TempMsg) + 1 + 32) & TempMsg
        ReturnMsg = ReturnMsg & Chr(1) & TempMsg & OneCharCheckSumDec(TempMsg) & Chr(13)
        'End of transmission
        ctrMsg = ctrMsg + 1
        TempMsg = Chr(ctrMsg) & "B"
        TempMsg = Chr(Len(TempMsg) + 1 + 32) & TempMsg
        ReturnMsg = ReturnMsg & Chr(1) & TempMsg & OneCharCheckSumDec(TempMsg) & Chr(13)
        ProcessRequest = ReturnMsg
    End If
End Function

Public Function msgACK(Optional strMsg As String) As String
    Dim tempMessage As String
    Dim ReturnMessage As String
    
    Select Case Mid(strMsg, 4, 1)
        Case "S"
            tempMessage = Mid(strMsg, 3, 1) & "Y~R" & Mid(strMsg, 7, 6) & Chr(32)
            tempMessage = Chr((Len(tempMessage) + 1) + 32) & tempMessage
            ReturnMessage = Chr(1) & tempMessage & OneCharCheckSumDec(tempMessage) & Chr(13)
        Case "F", "D", "Z", "B"
            tempMessage = Mid(strMsg, 3, 1) & "Y"
            tempMessage = Chr((Len(tempMessage) + 1) + 32) & tempMessage
            ReturnMessage = Chr(1) & tempMessage & OneCharCheckSumDec(tempMessage) & Chr(13)
    End Select
    
    msgACK = ReturnMessage
End Function

Public Function msgNAK(Optional strMsg As String) As String
    Dim tempMessage As String
    Dim ReturnMessage As String

    tempMessage = Mid(strMsg, 3, 1) & "E"
    tempMessage = Chr((Len(tempMessage) + 1) + 32) & tempMessage
    ReturnMessage = Chr(1) & tempMessage & OneCharCheckSumDec(tempMessage) & Chr(13)

    msgNAK = ReturnMessage

End Function

Private Sub Class_Initialize()
    Set fsoFiles = CreateObject("Scripting.FileSystemObject")
End Sub



