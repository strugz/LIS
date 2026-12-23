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
Public Event SendMessage(MyMessage As String)
Public Event GetRequest(MySampleNumber As String)
Public Event ProcResult(MySampleNumber As String)
Public Event LogReceived(Message As String)
Public Event DisplayText(Message As String)
Public Event UpdateRequestStatus(SampleID As String, Rack As String, CasPos As String, PeriodRun As String)
Private Obj_Receiver As Object
Private Obj_Name As String

Private Sub Class_Initialize()
    AllMessage = ""
    SegmentMsg = ""
    PartMessage = ""
    WaitAck = False
End Sub

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Public Function segment_OBX(mess As String) As String
Dim arrMsg() As String
Dim arrFld() As String
Dim arrTemp() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim tempMsg As String
Dim StrDate  As String
Dim strEndString As String
'On Error GoTo errFound
ctr2 = 1
If GetFormat = "HL7" Then
    arrMsg = Split(mess, vbCr)
    tempMsg = ""
    For ctr = 0 To UBound(arrMsg)
        arrFld = Split(arrMsg(ctr), "|")
        Select Case Trim(arrFld(0))
            Case "MSH"
                StrDate = arrFld(6)
                strEndString = "||||||" & StrDate & "|" & mInstrumentID & ""
            Case "OBX"
                arrTemp = Split(arrFld(3), "^")
                If Len(tempMsg) = 0 Then
                    tempMsg = "OBX|" & ctr2 & "|ST|" & arrTemp(3) & "||" & arrFld(5) & "|" & arrFld(6) & "|" & arrFld(7) & "|" & strEndString
                Else
                    tempMsg = tempMsg & vbCrLf & "OBX|" & ctr2 & "|ST|" & arrTemp(3) & "||" & arrFld(5) & "|" & arrFld(6) & "|" & arrFld(7) & "|" & strEndString
                End If
        End Select
        ctr2 = ctr2 + 1
    Next ctr
Else
    arrMsg = Split(mess, vbCr)
    tempMsg = ""
    For ctr = 0 To UBound(arrMsg)
        If Len(Trim(arrMsg(ctr))) > 0 Then
            arrFld = Split(arrMsg(ctr), "|")
            Select Case Trim(arrFld(0))
                Case "R"
                    If UBound(arrFld) > 11 Then
                        StrDate = arrFld(12)
                    End If
                    strEndString = "||||||" & StrDate & "|" & mInstrumentID & ""
                    arrTemp = Split(arrFld(2), "^")
                    If UBound(arrFld) > 4 Then
                        If Len(tempMsg) = 0 Then
                            tempMsg = "OBX|" & ctr2 & "|ST|" & arrTemp(3) & "||" & arrFld(3) & "|" & arrFld(4) & "|" & arrFld(5) & "|" & strEndString
                        Else
                            tempMsg = tempMsg & vbCrLf & "OBX|" & ctr2 & "|ST|" & arrTemp(3) & "||" & arrFld(3) & "|" & arrFld(4) & "|" & arrFld(5) & "|" & strEndString
                        End If
                    Else
                        If Len(tempMsg) = 0 Then
                            tempMsg = "OBX|" & ctr2 & "|ST|" & arrTemp(3) & "||" & arrFld(3) & "|" & arrFld(4) & "||" & strEndString
                        Else
                            tempMsg = tempMsg & vbCrLf & "OBX|" & ctr2 & "|ST|" & arrTemp(3) & "||" & arrFld(3) & "|" & arrFld(4) & "||" & strEndString
                        End If
                    End If
            End Select
        End If
        ctr2 = ctr2 + 1
    Next ctr
End If
segment_OBX = tempMsg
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
'On Error GoTo errFound
For ctr = 0 To 18
    If ctr = 0 Then
        strHeader = "<FLD" & ctr & ">"
    Else
        strHeader = strHeader & "|" & "<FLD" & ctr & ">"
    End If
Next ctr
If GetFormat = "HL7" Then
    strHeader = Replace(strHeader, "<FLD0>", "ORI")
    strHeader = Replace(strHeader, "<FLD1>", InstrumentID)
    arrTemp = Split(mess, vbCr)
    For ctr = 0 To UBound(arrTemp) - 1
        arrTemp2 = Split(arrTemp(ctr), "|")
        Select Case Trim(arrTemp2(0))
            Case "PID"
                If UBound(arrTemp2) > 4 Then
                    arrtemp3 = Split(arrTemp2(5), "^")
                    If UBound(arrtemp3) > 1 Then
                        strHeader = Replace(strHeader, "<FLD2>", arrtemp3(0) & ", " & arrtemp3(1) & " " & arrtemp3(2))
                    ElseIf UBound(arrtemp3) > 0 Then
                        strHeader = Replace(strHeader, "<FLD2>", arrtemp3(0) & ", " & arrtemp3(1))
                    End If
                    strHeader = Replace(strHeader, "<FLD7>", arrTemp2(3))
                    If UBound(arrTemp2) > 5 Then
                        strHeader = Replace(strHeader, "<FLD8>", Format(formatDT(arrTemp2(7), 1), "MM/dd/yyyy"))
                        strHeader = Replace(strHeader, "<FLD11>", arrTemp2(8))
                    End If
                End If
            Case "ORC"
                If UBound(arrTemp2) > 11 Then
                    strHeader = Replace(strHeader, "<FLD8>", arrTemp2(12))
                End If
                If UBound(arrTemp2) > 2 Then
                    strHeader = Replace(strHeader, "<FLD3>", arrTemp2(3))
                End If
            Case "OBX"
        End Select
    Next ctr
    For ctr = 0 To 18
        strHeader = Replace(strHeader, "<FLD" & ctr & ">", "")
    Next ctr
    strTemp = strHeader
Else
    For ctr = 0 To 18
        If ctr = 0 Then
            strHeader = "<FLD" & ctr & ">"
        Else
            strHeader = strHeader & "|" & "<FLD" & ctr & ">"
        End If
    Next ctr
    myComment = ""
    arrTemp = Split(mess, vbCr)
    strTemp = ""
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 1, 1) = "P" Then
            If UBound(arrTemp2) > 4 Then
                arrtemp3 = Split(arrTemp2(5), "^")
                If UBound(arrtemp3) > 1 Then
                    strHeader = Replace(strHeader, "<FLD2>", arrtemp3(0) & ", " & arrtemp3(1) & " " & arrtemp3(2))
                ElseIf UBound(arrtemp3) > 0 Then
                    strHeader = Replace(strHeader, "<FLD2>", arrtemp3(0) & ", " & arrtemp3(1))
                End If
                strHeader = Replace(strHeader, "<FLD7>", arrTemp2(3))
                If UBound(arrTemp2) > 5 Then
                    strHeader = Replace(strHeader, "<FLD8>", Format(formatDT(arrTemp2(7), 1), "MM/dd/yyyy"))
                    strHeader = Replace(strHeader, "<FLD11>", arrTemp2(8))
                End If
            End If
        ElseIf Mid(arrTemp(ctr), 1, 1) = "C" Then
    '        arrTempC = Split(arrTemp(ctr), "|")
    '        myComment = arrTempC(3)
    '        strTemp = Replace(strTemp, "?~", myComment)
        ElseIf Mid(arrTemp(ctr), 1, 1) = "R" Then
            If UBound(arrTemp2) > 11 Then
                strHeader = Replace(strHeader, "<FLD8>", arrTemp2(12))
            End If
        ElseIf Mid(arrTemp(ctr), 1, 1) = "O" Then
            strHeader = Replace(strHeader, "<FLD3>", arrTemp2(3))
        End If
    Next ctr
    For ctr = 0 To 18
        strHeader = Replace(strHeader, "<FLD" & ctr & ">", "")
    Next ctr
    strTemp = strHeader
End If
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

Public Function TextDisplay(Message As String) As String
Dim msgHL7format As String
Dim OtherInfo As Variant
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX() As String
Dim arrOBI() As String
Dim tempstr As String
If segment_OBX(Message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempstr = ""
    arrOBX = Split(segment_OBX(Message), "<SP>")
    arrOBI = Split(segment_OBI(Message), vbCrLf)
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
            msgHL7format = segment_OBX(Message)
            OtherInfo = Split(segment_OBI(Message), "|")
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

Public Function ProcessResult(MyMessage As String) As String
Dim arrReq() As String
Dim tempstr As String
Dim ControlNum As String
ControlNum = Int(Rnd * 999999)
ControlNum = String(6 - Len(ControlNum), "0") & ControlNum
If GetFormat = "HL7" Then
    arrReq = Split(GetSegment("MSH", MyMessage), "|")
    tempstr = "MSH|^~\&|||||" & Format(Now, "yyyyMMddHHmmss") & "||ACK|" & ControlNum & "|||||NE|NE" & vbCr
    tempstr = tempstr & "MSA|AA|" & arrReq(9) & "" & vbCr
    'tempStr = Chr(11) & tempStr & Chr(28) & vbCr
    tempstr = SetLLP(tempstr)
    
    'tempstr = Chr(11) & tempstr & "MSH|^~\&|||||" & Format(Now, "yyyyMMddHHmmss") & "||ACK|" & ControlNum & "|||||NE|NE" & vbCr
    'tempstr = tempstr & "MSA|AA|" & arrReq(9) & "" & vbCr
    'tempstr = tempstr & Chr(28) & vbCr
ElseIf GetFormat = "ASTM" Then
    
End If
ProcessResult = tempstr
End Function

Public Function ProcessRequest(MyMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "", Optional MyRequest As String = "", Optional mIndex As Integer = 0) As String
Dim myArr() As String
Dim arrReq() As String
Dim arrTemp() As String
Dim arrFld() As String
Dim tempstr As String
Dim ControlNum As String
If GetFormat = "HL7" Then
    ControlNum = Int(Rnd * 999999)
    ControlNum = String(6 - Len(ControlNum), "0") & ControlNum
    tempstr = ""
    arrReq = Split(MyRequest, vbCr)
    If Len(MyMessage) > 0 Then
        myArr = Split(MyMessage, "|")
        tempstr = "MSH|^~\&|||||" & Format(Now, "yyyyMMddHHmmss") & "||ADR^A19|" & ControlNum & "|P|2.4" & vbCr
        arrTemp = Split(GetSegment("MSH", MyRequest), "|")
        tempstr = tempstr & "MSA|AA|" & arrTemp(9) & vbCr & GetSegment("QRD", MyRequest) & vbCr & GetSegment("QRF", MyRequest) & vbCr
        tempstr = tempstr & "PID|1||" & myArr(22) & "||" & myArr(26) & "^" & myArr(27) & "^" & myArr(28) & "||" & Format(myArr(25), "yyyyMMddHHmmss") & "|" & IIf(Len(myArr(24)) > 0, Left(myArr(24), 1), "U") & vbCr
        tempstr = tempstr & "PV1|1|U" & vbCr
        RaiseDisplayText "[REQUEST FOUND]" & vbCrLf & myArr(26) & "," & myArr(27) & " " & myArr(28)
        arrTemp = Split(GetSegment("QRD", MyRequest), "|")
        RaiseUpdateRequestStatus mIndex, arrTemp(8)
    Else
        tempstr = "MSH|^~\&|||||" & Format(Now, "yyyyMMddHHmmss") & "||ACK|" & ControlNum & "|||||NE|NE" & vbCr
        arrTemp = Split(GetSegment("MSH", MyRequest), "|")
        tempstr = tempstr & "MSA|AE|" & arrTemp(9) & vbCr & GetSegment("QRD", MyRequest) & vbCr & GetSegment("QRF", MyRequest) & vbCr
        arrTemp = Split(GetSegment("QRD", MyRequest), "|")
        RaiseDisplayText "[SAMPLE NUMBER NOT FOUND]" & vbCrLf & arrTemp(8)
    End If
    If Val(GetSetting(App.Title, "Settings", "UseLLP", "0")) = 1 Then
        ProcessRequest = SetLLP(tempstr)
    Else
        ProcessRequest = Chr(11) & tempstr & Chr(28) & vbCr
    End If
ElseIf GetFormat = "ASTM" Then
    tempstr = ""
    arrReq = Split(MyRequest, vbCr)
    myArr = Split(MyMessage, "|")
    If Len(MyMessage) > 0 Then
        tempstr = "H|@^\||||||||||P|LIS2-A|" & Format(Now, "yyyyMMddHHmmss") & "" & vbCr
        tempstr = tempstr & GetSegment("Q", MyRequest) & vbCr
        tempstr = tempstr & "P|1||" & myArr(22) & "||" & myArr(26) & "^" & myArr(27) & "^" & myArr(28) & "|" & Format(myArr(25), "yyyyMMddHHmmss") & "|" & IIf(Len(myArr(24)) > 0, Left(myArr(24), 1), "U") & vbCr
        tempstr = tempstr & "L|1|I" & vbCr
        If Val(GetSetting(App.Title, "Settings", "UseLLP", "0")) = 1 Then
            tempstr = SetLLP(tempstr)
        End If
        RaiseDisplayText "[REQUEST FOUND]" & vbCrLf & myArr(26) & "," & myArr(27) & " " & myArr(28)
        arrTemp = Split(GetSegment("Q", MyRequest), "|")
        arrFld = Split(arrTemp(2), "^")
        RaiseUpdateRequestStatus mIndex, arrFld(1)
    Else
        tempstr = "H|@^\||||||||||P|LIS2-A|" & Format(Now, "yyyyMMddHHmmss") & "" & vbCr
        tempstr = tempstr & GetSegment("Q", MyRequest) & vbCr
        tempstr = tempstr & "L|1|I" & vbCr
        arrTemp = Split(GetSegment("Q", MyRequest), "|")
        arrFld = Split(arrTemp(2), "^")
        RaiseDisplayText "[SAMPLE NUMBER NOT FOUND]" & vbCrLf & arrFld(1)
    End If
    ProcessRequest = tempstr
End If
End Function

Private Function SetLLP(myStr As String) As String
Dim tempstr As String
Dim mLen As Integer
Dim mLenstr As String
Dim mCS As String
If GetFormat = "HL7" Then
    If Val(GetSetting(App.Title, "Settings", "UseLLP", "0")) = 1 Then
        tempstr = Chr(11) & "D24" & vbCr & myStr
        mLen = Len(tempstr)
        mLenstr = Trim(CStr(mLen))
        mLenstr = String(5 - Len(mLenstr), "0") & mLenstr
        mCS = LLPChecksum(tempstr)
        SetLLP = tempstr & mLenstr & mCS & Chr(28) & vbCr
    Else
        SetLLP = Chr(11) & myStr & Chr(28) & vbCr
    End If
ElseIf GetFormat = "ASTM" Then
    tempstr = "1" & myStr & Chr(3)
    mLen = Len(tempstr)
    mCS = ASTMChecksum(tempstr)
    tempstr = Chr(2) & tempstr & mCS & vbCrLf
    SetLLP = tempstr
End If
End Function


Private Function GetSegment(MsgType As String, MsgExpression As String) As String
Dim arrMsg() As String
Dim ArrSeg() As String
Dim ctr As Integer
Dim tempstr As String
tempstr = ""
arrMsg = Split(MsgExpression, vbCr)
For ctr = 0 To UBound(arrMsg)
    ArrSeg = Split(arrMsg(ctr), "|")
    If Trim(ArrSeg(0)) = MsgType Then
        tempstr = arrMsg(ctr)
        Exit For
    End If
Next ctr
GetSegment = tempstr
End Function

Public Function RawData(Optional Clear As Boolean = True) As String
    RawData = ResultRaw
    If Clear Then
        ResultRaw = ""
        HasResultToProcess = False
    End If
End Function

Public Property Get hasQuery() As Boolean
    If Len(Trim(SampleID)) > 0 Then hasQuery = True Else hasQuery = False
End Property

Public Property Get hasResult() As Boolean
    hasResult = HasResultToProcess
End Property

Public Property Let hasResult(mNewValues As Boolean)
    HasResultToProcess = mNewValues
End Property

Public Property Get CurrentSampleIDCount() As Integer
    CurrentSampleIDCount = RequestBlock
End Property

Public Property Get CurrentSampleID() As String
    CurrentSampleID = SampleIDOnprocess
End Property

Public Property Let SetSampleIDValues(mNewValues As String)
    SampleIdValues = mNewValues
End Property

Public Property Get ACK(Optional Incoming As String = "") As String
If PingMode Then
    Select Case Incoming
        Case Chr(4)
            ACK = Chr(5)
            WaitAck = False
        Case Chr(6)
            If Not WaitAck Then
                ACK = MessageSave
                WaitAck = True
            Else
                ACK = Chr(4)
                WaitAck = False
                PingMode = False
            End If
        Case Else
            ACK = mAck
    End Select
Else
    ACK = mAck
End If
End Property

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
Dim arrStr() As String
Dim ArrSeg() As String
Dim ctr As Integer
Dim tempstr As String
Dim hasResult As Boolean
Dim hasQuery As Boolean
If GetFormat = "HL7" Then
    hasResult = False
    hasQuery = False
    tempstr = ""
    arrStr = Split(mMsg, Chr(13))
    For ctr = 0 To UBound(arrStr) - 1
        ArrSeg = Split(arrStr(ctr), "|")
        Select Case Trim(ArrSeg(0))
            Case "QRD"
                hasQuery = True
            Case "OBX"
                hasResult = True
        End Select
    Next ctr
    If hasQuery Then
        tempstr = "Q"
    ElseIf hasResult And Not hasQuery Then
        tempstr = "R"
    End If
ElseIf GetFormat = "ASTM" Then
    hasResult = False
    hasQuery = False
    tempstr = ""
    arrStr = Split(mMsg, Chr(13))
    For ctr = 0 To UBound(arrStr) - 1
        ArrSeg = Split(arrStr(ctr), "|")
        Select Case Trim(ArrSeg(0))
            Case "Q"
                hasQuery = True
            Case "R"
                hasResult = True
        End Select
    Next ctr
    If hasQuery Then
        tempstr = "Q"
    ElseIf hasResult And Not hasQuery Then
        tempstr = "R"
    End If
End If
Flags = tempstr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArrQry() As String
Dim arrFld() As String
Dim ctr As Integer
rtrnSampleID = ""
If GetFormat = "HL7" Then
    myArr = Split(AllMessage, vbCr)
    For ctr = 0 To UBound(myArr) - 1
        ArrQry = Split(myArr(ctr), "|")
        If Trim(ArrQry(0)) = "QRD" And UBound(ArrQry) >= 9 Then
            If Len(Trim(rtrnSampleID)) = 0 Then
                rtrnSampleID = ArrQry(8)
            Else
                rtrnSampleID = rtrnSampleID & "|" & ArrQry(8)
            End If
        End If
    Next ctr
ElseIf GetFormat = "ASTM" Then
    myArr = Split(AllMessage, vbCr)
    For ctr = 0 To UBound(myArr) - 1
        ArrQry = Split(myArr(ctr), "|")
        If Trim(ArrQry(0)) = "Q" And UBound(ArrQry) >= 3 Then
            arrFld = Split(Trim(ArrQry(2)), "^")
            If Len(Trim(rtrnSampleID)) = 0 Then
                rtrnSampleID = arrFld(1)
            Else
                rtrnSampleID = rtrnSampleID & "|" & arrFld(1)
            End If
        End If
    Next ctr
End If
ProcessHostQuery = rtrnSampleID
End Function

Public Function ASTMChecksum(myStr As String) As String
    Dim CheckSum As String
    Dim lenCtr As Integer
    
    CheckSum = 0
    lenCtr = 1
    
    
    Do While lenCtr <= Len(myStr)
        CheckSum = CheckSum + Asc(Mid(myStr, lenCtr, 1)) 'And 255
        lenCtr = lenCtr + 1
    Loop
'    If Len(myStr) = 240 Then
'        ASTMChecksum = Right(Hex$(Val(CheckSum) + 23), 2)
'    Else
'        ASTMChecksum = Right(Hex$(Val(CheckSum) + 3), 2)
'    End If
'
'    If Len(ASTMChecksum) = 1 Then
'        ASTMChecksum = "0" & ASTMChecksum
'    End If
    CheckSum = Right(Hex$(Val(CheckSum)), 2)
    ASTMChecksum = String(2 - Len(Trim(CheckSum)), "0") & CheckSum
End Function

Public Function LLPChecksum(myStr As String) As String
    Dim CheckSum As Long
    Dim lenCtr As Integer
    CheckSum = 0
    lenCtr = 1
    Do While lenCtr <= Len(myStr)
        If lenCtr = 1 Then
            CheckSum = Asc(Mid(myStr, lenCtr, 1))
        Else
            CheckSum = CheckSum Xor Asc(Mid(myStr, lenCtr, 1))
        End If
        lenCtr = lenCtr + 1
    Loop
    LLPChecksum = String(3 - Len(Trim(CStr(CheckSum))), "0") & Trim(CStr(CheckSum))
End Function

Private Sub ProcessMessage(mIndex As Integer, myMess As String)
Dim tempMess As String
Dim tempMess2 As String
Dim sendStr As String
Dim arrTemp() As String
Dim ctr As Integer
sendStr = ""
tempMess = ""
tempMess2 = ""
If GetFormat = "HL7" Then
    tempMess = Mid(myMess, InStr(1, myMess, Chr(11)) + 1)
    tempMess = Mid(tempMess, 1, InStr(1, tempMess, Chr(28)))
    Select Case Me.Flags(2, tempMess)
        Case "R"
            sendStr = Me.ProcessResult(tempMess)
            RaiseProcResult mIndex, tempMess
        Case "Q"
            RaiseDisplayText "[REQUEST RECEIVED]" & vbCrLf & Me.ProcessHostQuery(tempMess)
            sendStr = Me.ProcessRequest(RaiseGetRequest(mIndex, Me.ProcessHostQuery(tempMess)), , , tempMess, mIndex)
    End Select
ElseIf GetFormat = "ASTM" Then
    arrTemp = Split(myMess, vbLf)
    For ctr = 0 To UBound(arrTemp) - 1
        If InStr(1, arrTemp(ctr), Chr(2)) > 0 Then
            tempMess2 = Mid(arrTemp(ctr), InStr(1, arrTemp(ctr), Chr(2)) + 2)
        Else
            tempMess2 = arrTemp(ctr)
        End If
        If InStr(1, tempMess2, Chr(23)) > 0 Then
            tempMess = tempMess & Mid(tempMess2, 1, InStr(1, tempMess2, Chr(23)) - 1)
        ElseIf InStr(1, tempMess2, Chr(3)) > 0 Then
            tempMess = tempMess & Mid(tempMess2, 1, InStr(1, tempMess2, Chr(3)) - 1)
        Else
            tempMess = tempMess & tempMess2
        End If
        tempMess2 = ""
    Next ctr
    Select Case Me.Flags(2, tempMess)
        Case "R"
            RaiseProcResult mIndex, tempMess
        Case "Q"
            RaiseDisplayText "[REQUEST RECEIVED]" & vbCrLf & Me.ProcessHostQuery(tempMess)
            sendStr = Me.ProcessRequest(RaiseGetRequest(mIndex, Me.ProcessHostQuery(tempMess)), , , tempMess, mIndex)
            AllMessage = sendStr
            WaitAck = True
            sendStr = Chr(5)
    End Select
End If
If Len(sendStr) > 0 Then RaiseSendMessage mIndex, sendStr
End Sub

Public Function HandleInput(mIndex As Integer, mess As String) As String
Dim mNoError As Boolean
mNoError = False
If GetFormat = "HL7" Then
    If Right(mess, 2) = Chr(28) & Chr(13) Then
        If Len(PartMessage) > 0 Then
            PartMessage = ""
        End If
        AllMessage = AllMessage & mess
        RaiseLogReceived mIndex, AllMessage
        ProcessMessage mIndex, AllMessage
        AllMessage = ""
    Else
        'RaiseLogReceived mIndex, mess
        PartMessage = PartMessage & mess
        AllMessage = AllMessage & mess
    End If
ElseIf GetFormat = "ASTM" Then
    Select Case Right(mess, 1)
        Case Chr(10) 'LF
            If InStr(1, mess, Chr(2)) > 0 Then
                mNoError = IsMessageOk(mess)
            Else
                If InStr(1, PartMessage, Chr(2)) > 0 Then
                    PartMessage = PartMessage & mess
                    mNoError = IsMessageOk(PartMessage)
                End If
            End If
            If mNoError Then
                AllMessage = AllMessage & mess
                RaiseLogReceived mIndex, mess
                RaiseSendMessage mIndex, Chr(6)
            Else
                RaiseLogReceived mIndex, mess
                RaiseSendMessage mIndex, Chr(21)
                RaiseDisplayText "Error in message received..."
                RaiseDisplayText "Sending NAK..."
            End If
        Case Chr(5) 'ENQ
            RaiseLogReceived mIndex, mess
            RaiseSendMessage mIndex, Chr(6)
            AllMessage = ""
        Case Chr(4) 'EOT
            RaiseLogReceived mIndex, mess
            AllMessage = AllMessage & mess
            ProcessMessage mIndex, AllMessage
        Case Chr(6) 'ACK
            RaiseLogReceived mIndex, mess
            If WaitAck Then
                If Len(AllMessage) > 0 Then
                    If AllMessage = Chr(4) Then
                        RaiseSendMessage mIndex, AllMessage
                        AllMessage = ""
                        WaitAck = False
                    Else
                        RaiseSendMessage mIndex, AllMessage
                        AllMessage = Chr(4)
                        WaitAck = True
                    End If
                End If
            End If
        Case Chr(13) 'CR
            
        Case Else 'OTHERS
            RaiseLogReceived mIndex, mess
            PartMessage = PartMessage & mess
            AllMessage = AllMessage & mess
        End Select
End If
HandleInput = ""
End Function

Private Function IsMessageOk(mess As String) As Boolean
Dim MsgVal As String
Dim MsgCS As String
Dim cMsgVal As String
Dim cMsgCS As String
Dim tempOK As Boolean
tempOK = False
If GetFormat = "HL7" Then
ElseIf GetFormat = "ASTM" Then
    If InStr(1, mess, Chr(23)) > 0 Then
        MsgCS = Trim(Left(Mid(mess, InStr(1, mess, Chr(23)) + 1), 2))
        MsgVal = Mid(mess, 1, InStr(1, mess, Chr(23)))
        MsgVal = Mid(MsgVal, InStr(1, MsgVal, Chr(2)) + 1)
        cMsgCS = ASTMChecksum(MsgVal)
        If MsgCS = cMsgCS Then
            tempOK = True
        End If
    ElseIf InStr(1, mess, Chr(3)) > 0 Then
        MsgCS = Trim(Left(Mid(mess, InStr(1, mess, Chr(3)) + 1), 2))
        MsgVal = Mid(mess, 1, InStr(1, mess, Chr(3)))
        MsgVal = Mid(MsgVal, InStr(1, MsgVal, Chr(2)) + 1)
        cMsgCS = ASTMChecksum(MsgVal)
        If MsgCS = cMsgCS Then
            tempOK = True
        End If
    End If
'    MsgLen = mess
End If
IsMessageOk = tempOK
End Function

Public Property Get Receiver() As Object
    Set Receiver = Obj_Receiver
End Property

Public Property Set Receiver(ByVal vNewValue As Object)
    Set Obj_Receiver = vNewValue
End Property

Public Property Get ObjName() As String
    ObjName = Obj_Name
End Property

Public Property Let ObjName(ByVal vNewValue As String)
    Obj_Name = vNewValue
End Property

Friend Sub RaiseSendMessage(Index As Integer, ByVal MyMessage As String)
On Error Resume Next
    If Receiver Is Nothing Then
        RaiseEvent SendMessage(MyMessage)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "SendMessage", VbMethod, Index, MyMessage
    End If
Err.Clear
End Sub

Friend Function RaiseGetRequest(Index As Integer, ByVal MySampleNumber As String) As String
On Error Resume Next
    If Receiver Is Nothing Then
        RaiseEvent GetRequest(MySampleNumber)
    Else
        RaiseGetRequest = CallByName(Obj_Receiver, Obj_Name & "_" & "GetRequest", VbMethod, Index, MySampleNumber)
    End If
Err.Clear
End Function

Friend Sub RaiseProcResult(Index As Integer, ByVal MySampleNumber As String)
On Error Resume Next
    If Receiver Is Nothing Then
        RaiseEvent ProcResult(MySampleNumber)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "ProcResult", VbMethod, Index, MySampleNumber
    End If
Err.Clear
End Sub

Friend Sub RaiseLogReceived(Index As Integer, ByVal MyMessage As String)
On Error Resume Next
    If Receiver Is Nothing Then
        RaiseEvent LogReceived(MyMessage)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "LogReceived", VbMethod, Index, MyMessage
    End If
Err.Clear
End Sub

Friend Sub RaiseDisplayText(ByVal MyMessage As String)
On Error Resume Next
If Len(Trim(MyMessage)) > 0 Then
    If Receiver Is Nothing Then
        RaiseEvent DisplayText(MyMessage)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "DisplayText", VbMethod, MyMessage
    End If
End If
Err.Clear
End Sub

Friend Sub RaiseUpdateRequestStatus(Index As Integer, ByVal SampleID As String, Optional Rack As String = "", Optional CasPos As String = "", Optional PeriodRun As String = "0")
On Error Resume Next
    If Receiver Is Nothing Then
        RaiseEvent UpdateRequestStatus(SampleID, Rack, CasPos, PeriodRun)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "UpdateRequestStatus", VbMethod, Index, SampleID, Rack, CasPos, PeriodRun
    End If
Err.Clear
End Sub

Public Property Get QueryMode() As Boolean
    QueryMode = mQuerymode
End Property

Public Property Get StopCodes() As String
    StopCodes = Chr(3) & Chr(4) & Chr(5) & Chr(6) & Chr(10) & Chr(21) & Chr(23)
End Property
