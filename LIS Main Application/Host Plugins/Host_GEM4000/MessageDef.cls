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
                ExamName = Left(Format(arrtemp3(3), ">"), 13)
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
                    'strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & Left(arrTemp2(2), 20) & "|"
                    strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & "" & "|"
                Else
                    If Len(Trim(arrTemp2(2))) > 0 Then
                        'strTemp = strTemp & Left(arrTemp2(2), 20) & "|" & Left(arrTemp2(2), 20) & "|"
                        strTemp = strTemp & Left(arrTemp2(2), 20) & "|" & "" & "|"
                    Else
                        'strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Left(arrTemp2(2), 20) & "|"
                        strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & "" & "|"
                    End If
                End If
            Else
                strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
            End If
            'strTemp = strTemp & "||" & Left(arrTemp2(2), 20) & "|" & arrTemp2(3)
            strTemp = strTemp & "||" & "" & "|" & arrTemp2(3)
            If UBound(arrTemp2) >= 7 Then
                strTemp = strTemp & "|" & Format(formatDT(arrTemp2(7), 1), "mm/dd/yyyy") & "|||" & arrTemp2(8) & "||||||~?|?~" & vbCrLf
            Else
                strTemp = strTemp & "||||||||||~?|?~" & vbCrLf
            End If
        End If
    ElseIf Mid(arrTemp(ctr), 1, 1) = "C" Then
'        arrTempC = Split(arrTemp(ctr), "|")
'        myComment = arrTempC(3)
'        strTemp = Replace(strTemp, "?~", myComment)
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
    SectionCode = mSectionCode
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
Reply = ""
Select Case Right(mess, "1")
    Case Chr(4) 'EOT
        Reply = Chr(6)
    Case Chr(5) 'ENQ
        Reply = Chr(6)
        MessageProcess = ""
        MessageSave = ""
        HasResultToProcess = False
    Case Chr(3) 'ETX
        Reply = Chr(6)
        MessageSave = MessageSave & mess
    Case Chr(21) 'NAK
        Reply = Chr(6)
    Case Chr(23) 'ETB
        Reply = Chr(6)
        MessageSave = MessageSave & mess
    Case Chr(10) 'CR
        Reply = Chr(6)
        MessageSave = MessageSave & mess
        If InStr(1, MessageSave, Chr(2)) > 0 And InStr(1, MessageSave, Chr(23)) > 0 Then
            'MessageProcess = MessageProcess & Mid(MessageSave, InStr(1, MessageSave, Chr(2)) + 1, InStr(1, MessageSave, Chr(23)))
            If InStr(1, MessageSave, Chr(2)) < InStr(1, MessageSave, Chr(23)) Then
                MessageProcess = MessageProcess & Mid(MessageSave, InStr(1, MessageSave, Chr(2)) + 2, (InStr(1, MessageSave, Chr(23)) - InStr(1, MessageSave, Chr(2))) - 2)
            End If
            MessageSave = ""
        ElseIf InStr(1, MessageSave, Chr(2)) > 0 And InStr(1, MessageSave, Chr(3)) > 0 Then
            MessageProcess = MessageProcess & Mid(MessageSave, InStr(1, MessageSave, Chr(2)) + 2, (InStr(1, MessageSave, Chr(3)) - InStr(1, MessageSave, Chr(2))) - 2)
            ResultRaw = MessageProcess
            HasResultToProcess = True
            MessageSave = ""
            MessageProcess = ""
        End If

    Case Chr(13) 'LF
'        Reply = Chr(6)
        MessageSave = MessageSave & mess
    Case Else
        MessageSave = MessageSave & mess
End Select
HandleInput = Reply
End Function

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

Public Property Let HasResult(mNewValues As Boolean)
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
Dim mString As String
mString = mMsg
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

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArryQ() As String
Dim ctr As Integer

rtrnSampleID = ""
tempAllMessage = AllMessage

myArr = Split(tempAllMessage, vbLf)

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

Public Property Get QueryMode() As Boolean
    QueryMode = mQuerymode
End Property
