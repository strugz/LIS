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
Dim ConvertedMess As String

Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim StrDate As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp As Variant
Dim tmpResult() As String, FinalResult As String
Dim tmpArg As Integer

On Error GoTo errFound
    
tmpArg = GetSetting("Lab-I", "Host_SELECTRA", "ResultPattern", "0")
    
ConvertedMess = ConvertMess(mess)

    ctr2 = 0
    
    If InStr(1, ConvertedMess, "ADT=") > 0 Then
        StrDate = Mid(ConvertedMess, InStr(1, ConvertedMess, "ADT=") + 5, 19) '& " " & Mid(ConvertedMess, InStr(1, ConvertedMess, "ADT=") + 8, 8)
        If Not IsDate(StrDate) Then StrDate = CStr(Now)
    Else
        StrDate = CStr(Now)
    End If
    StrDate = Format(StrDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCrLf
    strTemp = ""
    arrTemp = Split(Exams, ",")
    For ctr = 0 To UBound(arrTemp) - 1
        If InStr(1, ConvertedMess, arrTemp(ctr)) > 0 Then
            ctr2 = ctr2 + 1
           
                      
                If Val(GetSetting("Lab-I", "Host_SELECTRA", "NoneValueSet", "0")) = "1" Then
                        If Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultValueSet", "0")) = "1" Then 'Conventional
                        
                            tmpResult = Split(getStrResult(1, ConvertedMess, arrTemp(ctr)), " ")
                            
                            If tmpArg = 0 Then
                                FinalResult = getStrResult(1, ConvertedMess, arrTemp(ctr))
                            ElseIf tmpArg = 1 Then
                                FinalResult = tmpResult(0)
                            ElseIf tmpArg = 2 Then
                                FinalResult = tmpResult(2)
                            ElseIf tmpArg = 3 Then
                                If UBound(tmpResult) = 2 Then
                                    FinalResult = tmpResult(2)
                                Else
                                    FinalResult = tmpResult(0)
                                End If
                            End If
                            
                            ' FinalResult  tmpResult(0)
                            
                            If UBound(tmpResult) > 0 Then
                                If FinalResult = "VERY RARE" Then
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & strEndString
                                Else
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & tmpResult(1) & strEndString
                                End If
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                           
                        Else                                                                        'SI
                            tmpResult = Split(getStrResult(2, ConvertedMess, arrTemp(ctr)), " ")
                            
                            If tmpArg = 0 Then
                                FinalResult = getStrResult(2, ConvertedMess, arrTemp(ctr))
                            ElseIf tmpArg = 1 Then
                                FinalResult = tmpResult(0)
                            ElseIf tmpArg = 2 Then
                                FinalResult = tmpResult(2)
                            ElseIf tmpArg = 3 Then
                                If UBound(tmpResult) = 2 Then
                                    FinalResult = tmpResult(2)
                                Else
                                    FinalResult = tmpResult(0)
                                End If
                            End If
                    
                            If UBound(tmpResult) > 0 Then
                                If FinalResult = "VERY RARE" Then
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & strEndString
                                Else
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & tmpResult(1) & strEndString
                                End If
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                                                    
                        End If
                Else
                    If (getStrResult(1, ConvertedMess, arrTemp(ctr)) <> "NONE") And (getStrResult(1, ConvertedMess, arrTemp(ctr)) <> "") Then
                        If Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultValueSet", "0")) = "1" Then 'Conventional
                            tmpResult = Split(getStrResult(1, ConvertedMess, arrTemp(ctr)), " ")
                            
                            If tmpArg = 0 Then
                                FinalResult = getStrResult(1, ConvertedMess, arrTemp(ctr))
                            ElseIf tmpArg = 1 Then
                                FinalResult = tmpResult(0)
                            ElseIf tmpArg = 2 Then
                                FinalResult = tmpResult(2)
                            ElseIf tmpArg = 3 Then
                                If UBound(tmpResult) = 2 Then
                                    FinalResult = tmpResult(2)
                                Else
                                    FinalResult = tmpResult(0)
                                End If
                            End If
                            
                            If UBound(tmpResult) > 0 Then
                                If FinalResult = "VERY RARE" Then
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & strEndString
                                Else
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & tmpResult(1) & strEndString
                                End If
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                        Else                                                                        'SI
                            tmpResult = Split(getStrResult(2, ConvertedMess, arrTemp(ctr)), " ")
                            
                            If tmpArg = 0 Then
                                FinalResult = getStrResult(2, ConvertedMess, arrTemp(ctr))
                            ElseIf tmpArg = 1 Then
                                FinalResult = tmpResult(0)
                            ElseIf tmpArg = 2 Then
                                FinalResult = tmpResult(2)
                            ElseIf tmpArg = 3 Then
                                If UBound(tmpResult) = 2 Then
                                    FinalResult = tmpResult(2)
                                Else
                                    FinalResult = tmpResult(0)
                                End If
                            End If
                            
                            If UBound(tmpResult) > 0 Then
                                If FinalResult = "VERY RARE" Then
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & strEndString
                                Else
                                    strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & tmpResult(1) & strEndString
                                End If
                            ElseIf UBound(tmpResult) = 0 Then
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & FinalResult & "|" & "" & "||" & "" & strEndString
                            Else
                                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & "" & "|" & "" & "||" & "" & strEndString
                            End If
                        End If
                    End If
                End If
        End If
    Next ctr
    If Len(Trim(strTemp)) > 0 Then segment_OBX = strTemp Else segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
Dim strTemp As String

ConvertedMess = ConvertMess(mess)

On Error GoTo errFound
strTemp = ""
strTemp = "ORI|" & InstrumentID & "|" 'Instrument ID
strTemp = strTemp & getStrResult(3, ConvertedMess, "ID=") & "|" 'Name / Patient ID
strTemp = strTemp & getStrResult(4, ConvertedMess, "ID=") & "|" 'Sample ID Number
strTemp = strTemp & "" & "|" 'Rack Number
strTemp = strTemp & "" & "|" 'Tube Position
strTemp = strTemp & "" & "|" 'Sequence Number
strTemp = strTemp & "" & "|" 'Patient ID
strTemp = strTemp & "" & "|" 'Birthdate
strTemp = strTemp & "" & "|" 'Room
strTemp = strTemp & "" & "|" 'Age
strTemp = strTemp & "" & "|" 'Sex
strTemp = strTemp & "" & "|" 'Specimen
strTemp = strTemp & "" & "|" 'Reserve 6 - definitive
strTemp = strTemp & "" & "|" 'Doctor
strTemp = strTemp & "" & "|" 'Civil Status
strTemp = strTemp & "" & "|" 'Reserve 9
strTemp = strTemp & "|" 'Reserve 10
strTemp = strTemp & "" 'Reserve 11
segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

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

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
End Property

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

Public Property Get QueryMode() As Boolean
    QueryMode = mQuerymode
End Property

Public Function ConvertMess(mess As String) As String
Dim strTemp As String
Dim i As Integer, i2 As Integer
Dim aMess() As String, bMess As String
Dim cMess() As String
i = 1
mess = mess '& "    "
    aMess = Split(mess, Chr(2))
    For i = 1 To UBound(aMess)
        If InStr(1, aMess(i), Chr(23)) Then
            cMess = Split(aMess(i), Chr(23))
            strTemp = strTemp & Mid$(cMess(0), 2, Len(cMess(0)))
        ElseIf InStr(1, aMess(i), Chr(3)) Then
            cMess = Split(aMess(i), Chr(3))
            strTemp = strTemp & Mid$(cMess(0), 2, Len(cMess(0)))
        End If
    Next
    
    i2 = 1
    Do While i2 < Len(strTemp)
        If Mid$(strTemp, i2, 2) <> "00" Then
            bMess = bMess & Chr$(Val("&H" & Mid$(strTemp, i2, 2)))
        End If
    i2 = i2 + 2
    
    Loop
ConvertMess = bMess
End Function

Public Function InvertMess(mess As String) As String
Dim x As Integer, y As Integer, fn As Integer
Dim fnx() As String, fnDev As Variant, fnSum As Variant

Dim iMess As String, fMess As String
x = 1

Do While x <= Len(Trim(mess))
    If Mid$(mess, x, 1) = Chr(13) Then
        iMess = iMess & "0" & Hex$(13) & "00"
    ElseIf Mid$(mess, x, 1) = Chr(10) Then
        iMess = iMess & "0" & Hex$(10) & "00"
    Else
        iMess = iMess & Hex$(Asc(Mid$(mess, x, 1))) & "00"
    End If

x = x + 1

Loop

y = 1
fn = 1

fnDev = Len(iMess) / 239
fnx = Split(fnDev, ".")

If fnDev > 1 Then
fnSum = fnx(0) + 1
End If


If Len(iMess) > 239 Then
    Do While y < Len(iMess)
        If fnSum > fn Then
        fMess = fMess & Chr(2) & fn & Mid$(iMess, y, 239) & Chr(23) & ASTMChecksum(y & Mid$(iMess, y, 239)) & vbCrLf
        Else
        fMess = fMess & Chr(2) & fn & Mid$(iMess, y, 239) & Chr(3) & ASTMChecksum(y & Mid$(iMess, y, 239)) & vbCrLf
        End If
    y = y + 239
    fn = fn + 1
    Loop

Else
    fMess = Chr(2) & y & iMess & Chr(23) & ASTMChecksum(y & iMess) & vbCrLf
End If

InvertMess = fMess

End Function

Private Sub Class_Initialize()
    mInstrumentID = GetSetting("Lab-I", "Host_SELECTRA", "InstrumentID", "IQ200")
    mQuerymode = IIf(GetSetting("Lab-I", "Host_SELECTRA", "Mode", "Q") = "Q", True, False)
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

Public Sub showSettings()
    frmSettings.Show 1
End Sub

'---------------------------------------------------------------Add-----------------------------------------------------------------------------
Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempstr As String
Dim tempstr2 As String
Dim ctr As Integer
Dim hexMsg As String
Dim msgArr() As String
Dim myArr() As String
Dim msgtoret As String
Dim frmNum As Integer
Dim msgtoproc As String

msgtoret = ""
If Len(Trim(myMessage)) > 0 Then
        msgArr = Split(myMessage, vbCrLf)
        
       
        For ctr = 0 To UBound(msgArr)
            If Len(msgArr(ctr)) > 0 Then
                myArr = Split(msgArr(ctr), "|")
                    tempstr = "<?xml version=" & Chr(34) & "1.0" & Chr(34) & "?>" & vbCrLf
                    tempstr = tempstr & "<SI BF=" & Chr(34) & "URN" & Chr(34) & " WO=" & Chr(34) & "run" & Chr(34) & ">" & myArr(1) & "<" & "DEMOG LName=" & Chr(34) & myArr(26) & Chr(34)
                    tempstr = tempstr & " FName=" & Chr(34) & myArr(27) & Chr(34) & " MName=" & Chr(34) & myArr(28) & Chr(34) & " Loc=" & Chr(34) & Chr(34) & " RecNum=" & Chr(34) & Chr(34) & " Gender=" & Chr(34)
                    tempstr = tempstr & Left$(myArr(24), 1) & Chr(34) & " DOB=" & Chr(34) & Format(myArr(25), "yyyy-mm-dd") & Chr(34) & "/></SI>"
                    
'                    tempstr = "<?xml version=""1.0"" encoding=""UTF-16""?>" & Chr(13) & Chr(10)
'                    tempstr = tempstr & "<SI BF=""URN"" WO=""run"">" & myArr(1) & _
'                        "<DEMOG LName=""" & myArr(26) & """ FName=""" & myArr(27) & """ MName=""" & Chr(34) & """ Loc="""" RecNum=""""" & _
'                        " Gender=""" & Left$(myArr(24), 1) & """ DOB=""" & Chr(34) & """/></SI>"
            End If
        Next
        hexMsg = ""
        For ctr = 1 To Len(tempstr)
            If Mid(tempstr, ctr, 1) = Chr(13) Then
                hexMsg = hexMsg & "0" & Hex$(13) & "00"
            ElseIf Mid(tempstr, ctr, 1) = Chr(10) Then
                hexMsg = hexMsg & "0" & Hex$(10) & "00"
            Else
                hexMsg = hexMsg & Hex(Asc(Mid(tempstr, ctr, 1))) & "00"
            End If
        Next

        If Len(hexMsg) > 240 Then
            Do Until Len(hexMsg) = 0
                frmNum = IIf(frmNum + 1 = 7, 0, frmNum + 1)
                If Len(hexMsg) > 239 Then
                    msgtoproc = Mid(hexMsg, 1, 239)
                    msgtoret = msgtoret & Chr(2) & frmNum & msgtoproc & Chr(23) & ASTMChecksum(frmNum & msgtoproc) & Chr(13) & Chr(10)
                    hexMsg = Mid(hexMsg, 240)
                Else
                    msgtoproc = Mid(hexMsg, 1)
                    msgtoret = msgtoret & Chr(2) & frmNum & msgtoproc & Chr(3) & ASTMChecksum(frmNum & msgtoproc) & Chr(13) & Chr(10)
                    hexMsg = ""
                End If
            Loop
        End If
End If
ProcessRequest = msgtoret

End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArryQ() As String
Dim ctr As Integer

rtrnSampleID = ""
tempAllMessage = AllMessage

myArr = Split(ConvertMess(tempAllMessage), vbLf)

    If InStr(1, myArr(ctr), "<SIQ>") = 1 Then
        ArryQ = Split(myArr(ctr), "|")
        If Len(rtrnSampleID) > 0 Then
            rtrnSampleID = rtrnSampleID & "|" & Mid$(myArr(ctr), 5, 11)
        Else
            rtrnSampleID = Mid$(myArr(ctr), 6, 11)
        End If
    End If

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

Public Function Flags(mTrans As Integer, mMsg As String) As String
Dim mString As String
mString = Left$(ConvertMess(mMsg), 5)
If mTrans = 1 Then
ElseIf mTrans = 2 Then
    Select Case mString
        Case "<IRIS"
            Flags = "P"
        Case "<SIQ>": Flags = "Q"
        Case "<?xml": Flags = "R"
    End Select
End If
End Function

Public Function HandleInput(mess As String) As String
Dim Reply As String
Reply = ""
Select Case Right(mess, "1")
    Case Chr(4) 'EOT
        If PingMode Then
            Reply = Chr(5)
        End If
        If Me.HasQuery Then
            Reply = Chr(5)
            SendMode = True
            RequestBlock = 1
            SampleIDOnprocess = SampleID
        End If
    Case Chr(5) 'ENQ
        Reply = Chr(6) 'Send Ack
    Case Chr(6) 'ACK
        If PingMode Then
            If Len(MessageSave) > 0 Then
                Reply = MessageSave
                MessageSave = ""
            Else
                Reply = Chr(4)
                PingMode = False
            End If
        End If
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
        If InStr(1, MessageSave, Chr(3)) > 0 Then
            Select Case Flags(2, MessageSave)
                Case "P"
                    Reply = Chr(6)
                    PingMode = True
                Case "R"
                    Reply = Chr(6)
                    ResultRaw = MessageSave
                    MessageSave = ""
                    HasResultToProcess = True
                Case "Q"
                    Reply = Chr(6)
                    If Len(Trim(SampleID)) = 0 Then
                        SampleID = ProcessHostQuery(MessageSave)
                    Else
                        SampleID = SampleID & "|" & ProcessHostQuery(MessageSave)
                    End If
                    MessageSave = ""
                Case Else
                    Reply = Chr(21)
                    MessageSave = ""
            End Select
        ElseIf InStr(1, MessageSave, Chr(23)) > 0 Then
            MessageSave = MessageSave & mess
            Reply = Chr(6)
        End If
    Case Else
        MessageSave = MessageSave & mess
End Select
HandleInput = Reply
End Function

Public Function RawData(Optional Clear As Boolean = True) As String
    RawData = ResultRaw
    If Clear Then
        ResultRaw = ""
        HasResultToProcess = False
    End If
End Function

Public Property Get HasQuery() As Boolean
    If Len(Trim(SampleID)) > 0 Then HasQuery = True Else HasQuery = False
End Property

Public Property Get HasResult() As Boolean
    HasResult = HasResultToProcess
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

Public Function QuerySend() As String

End Function

Public Property Get ProcessedSampleID() As String
    ProcessedSampleID = ""
End Property

Public Property Get ClearToSend() As Boolean
    ClearToSend = True
End Property
