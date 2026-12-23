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

Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrtemp3 As Variant
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim getDateResult As Boolean
Dim myResult As String
On Error GoTo errFound
mess = PartMess(mess)
getDateResult = True
mess = Replace(mess, Chr(2), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
myResult = ""
arrTemp = Split(mess, vbCr)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 2, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "| & instrumentid & vbCr"
        ElseIf Mid(arrTemp(ctr), 1, 1) = "P" Then
            If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
            getDateResult = True
        ElseIf Mid(arrTemp(ctr), 1, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(strEndString)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & vbCr
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") > 0 Then
                arrtemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrtemp3(3), ">")
            End If
            'strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & arrTemp2(3) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
            myResult = arrTemp2(3)
            If Trim(myResult) = "" And UBound(arrTemp2) >= 6 Then myResult = arrTemp2(6)
            If UBound(arrTemp2) = 3 Then
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & myResult & "|" & "" & "||" & strEndString
            Else
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & myResult & "|" & arrTemp2(4) & "||" & strEndString
            End If
        End If
    Next ctr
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

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim arrTempC() As String
Dim arrTempO() As String
Dim arrPtCal() As String
Dim arrOrder() As String
Dim myComment As String
Dim strTemp As String
Dim strHeader As String
Dim ctr As Integer
On Error GoTo errFound
myComment = ""
mess = PartMess(mess)
mess = Replace(mess, Chr(2), "")
arrTemp = Split(mess, vbCr)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 1, 1) = "P" Then
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        If UBound(arrTemp2) = 1 Then
            strTemp = strTemp & "<name>" & "|" & "" & "|"
            strTemp = strTemp & "||" & "" & "|" & ""
            strTemp = strTemp & "|" & "" & "|||" & "" & "||||||~?|?~" & vbCrLf
        Else
            If InStr(1, arrTemp2(5), "^") Then
                arrtemp3 = Split(arrTemp2(5), "^")
                If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
                    strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & arrTemp2(2) & "|"
                Else
                    If Len(Trim(arrTemp2(2))) > 0 Then
                        strTemp = strTemp & arrTemp2(2) & "|" & arrTemp2(2) & "|"
                    Else
                        strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & arrTemp2(2) & "|"
                    End If
                End If
            Else
                strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
            End If
            strTemp = strTemp & "||" & arrTemp2(2) & "|" & arrTemp2(3)
            strTemp = strTemp & "|" & Format(formatDT(arrTemp2(7), 1), "mm/dd/yyyy") & "|||" & arrTemp2(8) & "||||||~?|?~" & vbCrLf
        End If
    ElseIf Mid(arrTemp(ctr), 1, 1) = "C" Then
        arrTempC = Split(arrTemp(ctr), "|")
        myComment = arrTempC(3)
        strTemp = Replace(strTemp, "?~", myComment)
    ElseIf Mid(arrTemp(ctr), 1, 1) = "R" Then
        If Mid(arrTemp(ctr), 3, 2) = "1|" Then
            arrTempO = Split(arrTemp(ctr), "|")
            strTemp = Replace(strTemp, "~?", arrTempO(10))
        End If
    ElseIf Mid(arrTemp(ctr), 1, 1) = "O" Then
        If InStr(1, strTemp, "<name>") > 0 Then
            arrOrder = Split(arrTemp(ctr), "|")
            strTemp = Replace(strTemp, "<name>", arrOrder(15))
        End If
    End If
Next ctr
strTemp = Replace(strTemp, "~?", "")
strTemp = Replace(strTemp, "?~", "")
strTemp = Mid(strTemp, 1, Len(strTemp) - 1)
segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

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
    SectionCode = GetSetting(App.Title, "Settings", "SectionCode", "PLMO")
End Property

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo As Variant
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

Private Function PartMess(mess As String) As String
Dim tempstr As String
Dim tempStrAll As String
Dim start As Integer
Dim done As Boolean
done = False
tempStrAll = ""
tempstr = mess
Do While done = False
    start = InStr(1, tempstr, Chr(23))
    If start = 0 Then
        done = True
        tempStrAll = tempStrAll & tempstr
    Else
        tempStrAll = tempStrAll & Mid(tempstr, 1, start - 1)
        tempstr = Mid(tempstr, start + 7)
    End If
Loop
PartMess = tempStrAll
End Function

Public Function HandleInput(mess As String) As String
Dim Reply As String
Dim arrMess() As String
Dim TempMess As String
Dim ctr As Integer
Dim HasTrailer As Boolean
Dim HasResult As Boolean
Dim IsQuery As Boolean
IsQuery = False
HasTrailer = False
HasResult = False
Reply = ""
Select Case Right(mess, "1")
    Case Chr(4) 'EOT
        If Me.HasQuery Then
            Reply = Chr(5)
            SendMode = True
            RequestBlock = 1
            SampleIDOnprocess = SampleID
        End If
    Case Chr(5) 'ENQ
        Reply = Chr(6) 'Send Ack
    Case Chr(6) 'ACK
        If SendMode Then
            If RequestBlock = 1 Then
                QueryToSend = Me.ProcessRequest(SampleIdValues)
                Reply = QueryReply(RequestBlock)
                RequestBlock = RequestBlock + 1
            ElseIf RequestBlock = 0 Then
                QueryToSend = ""
                Reply = Chr(4)
                SampleID = ""
                SendMode = False
            Else
                Reply = QueryReply(RequestBlock)
                If Len(Trim(Reply)) > 0 Then
                    RequestBlock = RequestBlock + 1
                Else
                    RequestBlock = 0
                    Reply = Chr(4)
                    SampleID = ""
                    SendMode = False
                End If
            End If
        End If
    Case Chr(21) 'NAK
        If PingMode Then
            PingMode = False
            MessageSave = ""
        End If
    Case Chr(10) 'LF
        MessageSave = MessageSave & mess
        If InStr(1, MessageSave, Chr(3)) > 0 And InStr(1, MessageSave, Chr(2)) > 0 Then
            TempMess = Mid(MessageSave, InStr(1, MessageSave, Chr(2)) + 1)
            TempMess = Left(TempMess, InStr(1, MessageSave, Chr(3)) + 1)
            If ASTMChecksum(Left(TempMess, Len(TempMess) - 3)) = Right(TempMess, 2) Then
                arrMess = Split(TempMess, vbCr)
                For ctr = 0 To UBound(arrMess)
                    Select Case Flags(2, arrMess(ctr))
                        Case "R"
                            HasResult = True
                        Case "L"
                            HasTrailer = True
                        Case "Q"
                            IsQuery = True
                    End Select
                Next ctr
            End If
            
            If IsQuery And HasTrailer Then
                Reply = Chr(6)
                If Len(Trim(SampleID)) = 0 Then
                    SampleID = ProcessHostQuery(MessageSave)
                Else
                    SampleID = SampleID & "|" & ProcessHostQuery(MessageSave)
                End If
                MessageSave = ""
            ElseIf HasResult And HasTrailer Then
                Reply = Chr(6)
                ResultRaw = MessageSave
                MessageSave = ""
                HasResultToProcess = True
            End If
        ElseIf InStr(1, MessageSave, Chr(23)) > 0 Then
            MessageSave = MessageSave & mess
            Reply = Chr(6)
        End If
    Case Else
        MessageSave = MessageSave & mess
End Select
HandleInput = Reply
End Function

Private Sub Class_Initialize()
    mAck = Chr(6)
    PingMode = False
    SendMode = False
    MessageSave = ""
    WaitAck = False
    SampleID = ""
    HasResultToProcess = False
    ResultRaw = ""
    RequestBlock = 0
    SampleIDOnprocess = ""
    SampleIdValues = ""
    QueryToSend = ""
End Sub

Public Property Get HasQuery() As Boolean
    If Len(Trim(SampleID)) > 0 Then HasQuery = True Else HasQuery = False
End Property

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempstr As String
Dim tempstr2 As String
Dim ctr2 As Integer
Dim ctr3 As Integer
Dim msgArr() As String
Dim myArr() As String
Dim SPArr() As String
Dim SPCtr As Integer
Dim PSeqNumCtr As Integer
Dim OSeqNumCtr As Integer
Dim PrevPID As String
ctr2 = 1

'''''''''''''''''''''''''''''''''''''''''
'myMessage Parameters
'Field(00)=HostID
'Field(01)=SampleNumber
'Field(02)=Rack
'Field(03)=CassPos
'Field(04)=TestReq
'Field(05)=Status
'Field(06)=RequestDate
'Field(07)=RequestBy
'Field(08)=RequestLocation
'Field(09)=RequestWard
'Field(10)=RequestRoom
'Field(11)=RequestAge
'Field(12)=RequestPriority
'Field(13)=RequestPType
'Field(14)=RequestComment
'Field(15)=RequestStatus
'Field(16)=RequestPhysicianID
'Field(17)=Reserve1
'Field(18)=Reserve2
'Field(19)=Reserve3
'Field(20)=Reserve4
'Field(21)=Reserve5
'Field(22)=PID
'Field(23)=PDISPLAYNAME
'Field(24)=PGENDER
'Field(25)=PDOB
'Field(26)=PLNAME
'Field(27)=PFNAME
'Field(28)=PMNAME
'Field(29)=Specimen
'Field(30)=Dilution
'Field(31)=RVStatus
'Field(32)=SpecimenRun
'Field(33)=Runcount
'Field(34)=SID2
'Field(35)=PeriodRun
'Field(END)=Exam Codes Seperated by ","
'''''''''''''''''''''''''''''''''''''''''

If Len(Trim(myMessage)) > 0 Then
    msgArr = Split(myMessage, "|")
        If Len(msgArr(ctr3)) > 0 Then
            myArr = Split(msgArr(ctr3), "|")
            tempstr2 = ctr2 & "H|\^&||||||||||P|LIS2-A|" & Format(msgArr(25), "yyyyMMddHHmmss")
            'tempstr2 = ctr2 & "H|\^&||||||||||||" & "20200918184520" 'Format(Now, "yyyyMMddHHmmss")
            tempstr = tempstr & tempstr2 & vbCr

            tempstr2 = "Q|1|^" & msgArr(1) & "^^SPECIMENID" & "||||||||||F"
            tempstr = tempstr & tempstr2 & vbCr
            
            If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
            tempstr2 = "P|1||" & msgArr(22) & "||" & msgArr(26) & "^" & msgArr(27) & "^" & Left(msgArr(28), 1) & "||" & Format(msgArr(25), "yyyyMMdd") & "|" & Left(msgArr(24), 1)
            tempstr = tempstr & tempstr2 & vbCr

            If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
            OSeqNumCtr = OSeqNumCtr + 1
'            tempstr2 = "O|" & OSeqNumCtr & "|" & msgArr(1) & "||||||||||||O" '& msgArr(1)
'            tempstr = tempstr & tempstr2 & vbCr
            If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
            tempstr2 = "L|1"
            tempstr = tempstr & tempstr2 & vbCr
            tempstr = Chr(2) & tempstr & Chr(3) & ASTMChecksum(tempstr) & vbCrLf
            PrevPID = msgArr(22)
        End If

    PrevPID = ""
End If
ProcessRequest = tempstr

End Function

Public Function QueryReply(mBlock As Integer) As String
Dim arrStr() As String
arrStr = Split(vbLf & QueryToSend, vbLf)
If Len(Trim(arrStr(mBlock))) > 0 Then
    QueryReply = arrStr(mBlock) & vbLf
Else
    QueryReply = ""
End If
End Function

Public Function Flags(mTrans As Integer, mMsg As String) As String
Dim mString As String
If mTrans = 1 Then
ElseIf mTrans = 2 Then
    Flags = Mid(mMsg, 1, 1)
End If
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArryQ() As String
Dim ArryQ2() As String
Dim ctr As Integer

rtrnSampleID = ""
tempAllMessage = AllMessage

myArr = Split(tempAllMessage, vbCr)
For ctr = 0 To UBound(myArr)
    If Left(myArr(ctr), 1) = "Q" Then
        ArryQ = Split(myArr(ctr), "|")
        ArryQ2 = Split(ArryQ(2), "^")
        If Len(rtrnSampleID) > 0 Then
            rtrnSampleID = rtrnSampleID & "|" & ArryQ2(1)
        Else
            rtrnSampleID = ArryQ2(1)
        End If
    End If
Next ctr
ProcessHostQuery = rtrnSampleID
End Function

Public Function ASTMChecksum(myStr As String) As String
    Dim CheckSum As Long
    Dim lenCtr As Integer
    
    CheckSum = 0
    lenCtr = 1
    
    Do While lenCtr <= Len(myStr)
        CheckSum = CheckSum + Asc(Mid(myStr, lenCtr, 1)) And 255
        lenCtr = lenCtr + 1
    Loop
    
    
    If Len(myStr) = 240 Then
        ASTMChecksum = Right(Hex$(Val(CheckSum) + 23), 2)
    Else
        ASTMChecksum = Right(Hex$(Val(CheckSum) + 3), 2)
    End If
    
    If Len(ASTMChecksum) = 1 Then
        ASTMChecksum = "0" & ASTMChecksum
    End If
    
End Function

Public Property Get HasResult() As Boolean
    HasResult = HasResultToProcess
End Property

Public Function RawData(Optional Clear As Boolean = True) As String
    RawData = ResultRaw
    If Clear Then
        ResultRaw = ""
        HasResultToProcess = False
    End If
End Function

Public Property Get CurrentSampleID() As String
    CurrentSampleID = SampleIDOnprocess
End Property

Public Property Get CurrentSampleIDCount() As Integer
    CurrentSampleIDCount = RequestBlock
End Property

Public Property Let SetSampleIDValues(mNewValues As String)
    SampleIdValues = mNewValues
End Property

Public Property Get ProcessedSampleID() As String
    ProcessedSampleID = ""
End Property

Public Property Get ClearToSend() As Boolean
    ClearToSend = True
End Property

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Public Property Get QueryMode() As Boolean
    QueryMode = mQuerymode
End Property
