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
Dim StrDate As String
Dim ctr, i As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp As String
Dim thismess As String
Dim Dcount As String
Dim DTestCode As Integer
Dim DTestResult As Integer
Dim DFlags As Integer
Dim allCount As Integer

'''''''''''''''''''''''''''''''''''''
'Field(00)=ORX
'Field(01)=Record No.
'Field(02)=Label
'Field(03)=Test
'Field(04)=
'Field(05)=Test Result
'Field(06)=Unit
'Field(07)=
'Field(08)=Result Flag
'Field(09)=
'Field(10)=
'Field(11)=
'Field(12)=
'Field(13)=
'Field(14)=Result Date
'Field(15)=Instrument ID
''''''''''''''''''''''''''''''''''''
    arrTemp = Replace(mess, Chr(3), "")
    
On Error GoTo errFound
    If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
        If Len(arrTemp) = 150 Then
            Dcount = Mid(arrTemp, 74, 250)
            i = Len(Dcount) / 11
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        ElseIf Len(arrTemp) = 170 Then
            Dcount = Mid(arrTemp, 94, 250)
            i = Len(Dcount) / 11
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        ElseIf Len(arrTemp) = 190 Then
            Dcount = Mid(arrTemp, 114, 250)
            i = Len(Dcount) / 11
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        ElseIf Len(arrTemp) = 210 Then
            Dcount = Mid(arrTemp, 134, 250)
            i = Len(Dcount) / 11
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        ElseIf Len(arrTemp) = 230 Then
            Dcount = Mid(arrTemp, 154, 250)
            i = Len(Dcount) / 11
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        ElseIf Len(arrTemp) = 250 Then
            Dcount = Mid(arrTemp, 174, 250)
            i = Len(Dcount) / 11
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        Else
            Dcount = Mid(arrTemp, 9, 250)
            i = Len(Dcount) / 63
            ctr2 = 1
            DTestCode = 1
            Do While ctr2 <= i
            DTestCode = DTestCode
            DTestResult = DTestCode + 3
            DFlags = DTestResult + 6
            StrDate = CStr(Now)
            StrDate = Format(StrDate, "yyyyMMddHHmmss")
            strEndString = "|||||" & StrDate & "|" & InstrumentID & vbCrLf
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & Trim(Mid(Dcount, DTestCode, 3)) & "||" & Trim(Mid(Dcount, DTestResult, 6)) & "|||" & Trim(Mid(Dcount, DFlags, 2)) & "|" & strEndString
            DTestCode = DTestCode + 11
            ctr2 = ctr2 + 1
            Loop
        End If
If Len(Trim(strTemp)) > 0 Then segment_OBX = strTemp Else segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
    '''''''''''''''''''''''''''''''''''''
    'Field(00)="ORI"
    'Field(01)=InstrumentID
    'Field(02)=Name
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
    Dim arrTemp() As String
    Dim arrTemp2() As String
    Dim ctr As Integer
    Dim ctr2 As Integer
    Dim strTemp As String
    Dim DPatientNameArr() As String
    Dim DPatientName As String
    Dim DSampleID As String
    Dim DRackNo As String
    Dim DSeq As String
    Dim DAge As Integer
    Dim DSex As Integer
    Dim DSpecimen As Integer
    Dim Dcount, i As Integer
    Dim DPatientReplace As String
       arrTemp = Split(mess, Chr(3))
On Error GoTo errFound
    For ctr = 0 To UBound(arrTemp)
        If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & vbCrLf
        If UBound(arrTemp) <> 0 Then
            Dcount = Mid(arrTemp(ctr), 1, 94)
            i = Len(Dcount)
        DSampleID = Trim(Mid(Dcount, 17, 26))
        DPatientReplace = Replace(Trim(Mid(Dcount, 54, 20)), "", ",")
        DPatientReplace = Trim(Mid(Dcount, 74, 20)) & "," & DPatientReplace
        
        If Len(arrTemp(ctr)) = 150 Or Len(arrTemp(ctr)) = 170 Then
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & Mid(DPatientReplace, 1, Len(DPatientReplace)) & "|" & Mid(DSampleID, 1, 10) & "|" & Trim(Mid(Dcount, 6, 4)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 10, 2)) & "|" & Trim(Mid(Dcount, 13, 4)) & "||||" & Trim(Mid(Dcount, 49, 3)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 47, 1)) & "|||||||"
        ElseIf Len(arrTemp(ctr)) = 190 Or Len(arrTemp(ctr)) = 210 Then
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & Mid(DPatientReplace, 1, Len(DPatientReplace)) & "|" & Mid(DSampleID, 1, 10) & "|" & Trim(Mid(Dcount, 6, 4)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 10, 2)) & "|" & Trim(Mid(Dcount, 13, 4)) & "||" & Trim(Mid(Dcount, 114, 20)) & "|" & Trim(Mid(Dcount, 94, 20)) & "|" & Trim(Mid(Dcount, 49, 3)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 47, 1)) & "|||||||"
        ElseIf Len(arrTemp(ctr)) = 230 Or Len(arrTemp(ctr)) = 250 Then
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & Mid(DPatientReplace, 1, Len(DPatientReplace)) & "|" & Mid(DSampleID, 1, 10) & "|" & Trim(Mid(Dcount, 6, 4)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 10, 2)) & "|" & Trim(Mid(Dcount, 13, 4)) & "||||" & Trim(Mid(Dcount, 49, 3)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 47, 1)) & "||||" & Trim(Mid(Dcount, 134, 20)) & "|" & Trim(Mid(Dcount, 154, 20)) & "||"
        Else
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & Mid(DPatientReplace, 1, Len(DPatientReplace)) & "|" & Mid(DSampleID, 1, 10) & "|" & Trim(Mid(Dcount, 6, 4)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 10, 2)) & "|" & Trim(Mid(Dcount, 13, 4)) & "||||" & Trim(Mid(Dcount, 49, 3)) & "|"
            strTemp = strTemp & Trim(Mid(Dcount, 47, 1)) & "|||||||"
        End If
        End If
    Next ctr
    segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Property Get InstrumentID() As String
    InstrumentID = mInstrumentID
End Property

Public Property Get QueryMode() As Boolean
    QueryMode = mQueryMode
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
    'Field(UpperBound)-ConcatinatedTestReq
    ''''''''''''''''''''''''''''''''''''''''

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
Dim TestReq As String
Dim RackNo As String
Dim CupPos As String
Dim SNo As String
Dim SaveFile As String
ctr2 = 1
tempstr = ""
    If Len(Trim(myMessage)) > 0 Then
        msgArr = Split(myMessage, "|")
        SaveFile = GetForLater(msgArr(1))
        RackNo = Trim(Mid(SaveFile, 4, 4))
        CupPos = Trim(Mid(SaveFile, 8, 2))
        SNo = Trim(Mid(SaveFile, 11, 4))
        
        If UCase(Mid(SaveFile, 2, 2)) = "R " Then
            tempstr = "S 00" + RackNo + CupPos + SpecimenDefining(msgArr(29)) + SNo + String(26 - Len(msgArr(1)), " ") + msgArr(1)
            tempstr = tempstr + String(4 - Len(" "), " ") + " " + "E" + Mid(msgArr(24), 1, 1) + "000" + Format(msgArr(6), "MM") + " "
            'Patient Info
            tempstr = tempstr + msgArr(26) + String(20 - Len(msgArr(26)), " ") + msgArr(27) + String(20 - Len(msgArr(27)), " ")
            If UBound(Split(myMessage, "<SP>")) > 0 Then
                myArr = Split(myMessage, "|")
                For ctr3 = 0 To UBound(Split(myMessage, "<SP>"))
                    tempstr2 = tempstr2 + myArr(4)
                Next
                tempstr2 = tempstr2 + tempstr2
            Else
                tempstr2 = msgArr(4)
            End If
            
        End If
        tempstr = Chr(2) + tempstr + tempstr2 + Chr(3)
    End If
    ToSendQuery = tempstr
Debug.Print tempstr
ProcessRequest = tempstr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim rtrnSampleID As String
Dim tempSampleID As String
Dim ArryQ() As String
Dim ArryQ2() As String
Dim ctr As Integer
    rtrnSampleID = Trim(Mid(AllMessage, 15, 26))
    SaveForLater (AllMessage)
ProcessHostQuery = rtrnSampleID
End Function

Public Function SpecimenDefining(Specimen As String)
    Select Case (UCase(Specimen))
    Case "SERUM"
        SpecimenDefining = " "
    Case "URINE"
        SpecimenDefining = "U"
    Case "Whole Blood"
        SpecimenDefining = "W"
    Case Else
        SpecimenDefining = "N"
    End Select
End Function

Public Function SaveForLater(Msg As String)
    Msg = Replace(Msg, Chr(3), "")
    Msg = Replace(Msg, Chr(2), "")
     Open GetSetting(App.Title, "PathSettings", "FileSave", "") + Trim(Mid(Msg, 15, 25)) + ".txt" For Append As #1
        Write #1, Msg
    Close #1
End Function

Public Function GetForLater(SampleID As String)
    Dim tmp As String
    Open GetSetting(App.Title, "PathSettings", "FileSave", "") + SampleID + ".txt" For Input As #1
    Line Input #1, tmp
    Close #1
    GetForLater = tmp
End Function

Private Function ASTMChecksum(myStr As String) As String
Dim CheckSum As Long
Dim lenCtr As Integer
CheckSum = 0
lenCtr = 1
Do While lenCtr <= Len(myStr)
    CheckSum = CheckSum + Asc(Mid(myStr, lenCtr, 1)) And 255
    lenCtr = lenCtr + 1
Loop
ASTMChecksum = Right(Hex$(Val(CheckSum) + 16), 2)
End Function

Public Function Flags(mTrans As Integer, mString As String) As String
Dim tempstr As String
Dim tempArrStr() As String
If mTrans = 1 Then 'Receipt Flaggings
ElseIf mTrans = 2 Then 'Message Type

    tempstr = Replace(mString, Chr(2), "")
    
    If Mid(tempstr, 1, 2) = "RB" Then
        Flags = "P"
    ElseIf Mid(tempstr, 1, 2) = "DB" Then
        Flags = "P"
    ElseIf Mid(tempstr, 1, 2) = "R " Then
        Flags = "Q"
    ElseIf Mid(tempstr, 1, 2) = "D " Then
        Flags = "R"
    Else
        Flags = "U"
    End If
End If
mString = ""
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
'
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
Public Function HandleInput(mess As String) As String
Dim Reply As String
Reply = ""
If Mid(mess, 2, 2) <> "R " Then
    SampleID = Trim(Mid(mess, 15, 26))
    If Me.HasQuery = True Then
    SaveForLater (mess)
    Me.ProcessHostQuery (mess)
    End If
Else
    HandleInput = Chr(6)
End If
End Function

Public Property Get ACK(Optional Incoming As String = "") As String
If ToSendQuery = "" Then
    ACK = Chr(6)
Else
    ACK = ToSendQuery
    ToSendQuery = ""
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
Public Sub showSettings()
    frmSettings.Show 1
End Sub

