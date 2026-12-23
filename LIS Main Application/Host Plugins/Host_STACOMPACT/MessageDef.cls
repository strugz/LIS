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
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim TempResult As String
Dim tempFlag As String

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

On Error GoTo errFound
mess = Replace(mess, Chr(5), "")
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
strTemp = ""
arrTemp = Split(mess, vbLf)

For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "H" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        StrDate = Mid(arrTemp2(13), 1, 14)
        strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
    ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
        ctr2 = ctr2 + 1
        arrTemp2 = Split(arrTemp(ctr), "|")
        arrtemp3 = Split(arrTemp2(2), "^")
        ExamName = arrtemp3(3)
        TempResult = arrTemp2(3)
        strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & TempResult & "|" & arrTemp2(4) & "||" & strEndString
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
Dim strTemp As String
Dim strHeader As String
Dim ctr As Integer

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
    
On Error GoTo errFound
arrTemp = Split(mess, vbCrLf)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""

For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "P" Then
        strTemp = ""
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        arrtemp3 = Split(arrTemp2(4), "^")
        strTemp = strTemp & arrtemp3(1) & "|"
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        strTemp = strTemp & arrTemp2(2) & "|||" & arrTemp2(2) & "||||||||||||"
    End If
Next ctr

If Len(Trim(strTemp)) > 0 Then
    segment_OBI = strTemp
Else
    segment_OBI = "ERRCONV"
End If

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
ctr2 = 1

If Len(Trim(myMessage)) > 0 Then
    If InStr(1, myMessage, "<SP>") > 0 Then
        SPArr() = Split(myMessage, "<SP>")
        If GetSetting(App.Title, "Settings", "CheckProcReq", "1") = "1" Then
            tempstr2 = ctr2 & "H|\!~"
            tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
            For SPCtr = 0 To UBound(SPArr)
                msgArr = Split(SPArr(SPCtr), vbCrLf)
                For ctr3 = 0 To UBound(msgArr) - 1
                    If Len(msgArr(ctr3)) > 0 Then
                        myArr = Split(msgArr(ctr3), "|")
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID <> myArr(22) Then
                            PSeqNumCtr = PSeqNumCtr + 1
                            tempstr2 = ctr2 & "P|" & PSeqNumCtr & "||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID = myArr(22) Then OSeqNumCtr = OSeqNumCtr + 1 Else OSeqNumCtr = 1
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "!" & "||!!!" & myArr(4) & "|||||||||||Whole blood"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        PrevPID = myArr(22)
                    End If
                Next
            Next
            If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
            tempstr2 = ctr2 & "L|1|N"
            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        Else
            For SPCtr = 0 To UBound(SPArr)
                ctr2 = 1
                OSeqNumCtr = 0
                msgArr = Split(SPArr(SPCtr), vbCrLf)
                For ctr3 = 0 To UBound(msgArr) - 1
                    If Len(msgArr(ctr3)) > 0 Then
                        myArr = Split(msgArr(ctr3), "|")
                        tempstr2 = ctr2 & "H|\!~"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID <> myArr(22) Then
                            tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        OSeqNumCtr = OSeqNumCtr + 1
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "!" & "||!!!" & myArr(4) & "|||||||||||Whole blood"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        tempstr2 = ctr2 & "L|1|N"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
                        PrevPID = myArr(22)
                    End If
                Next
                PrevPID = ""
            Next
        End If
    Else
        msgArr = Split(myMessage, vbCrLf)
        tempstr2 = ctr2 & "H|\^&|||99^2.00|||||||P|1.00|"
        tempstr = Chr(mSTX) & tempstr2 & vbCr & Chr(mETX) & ASTMChecksum(tempstr2) & vbCr & vbLf
        For ctr3 = 0 To UBound(msgArr) - 1
            myArr = Split(msgArr(ctr3), "|")
            If Len(PrevPID) = 0 Then
                If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                tempstr2 = ctr2 & "P|1|||" & myArr(22) & "^" & Mid(myArr(26), 1, 12) & "^" & Mid(myArr(27), 1, 6) & "^" & Mid(myArr(28), 1, 1)
                tempstr = tempstr & Chr(mSTX) & tempstr2 & vbCr & Chr(mETX) & ASTMChecksum(tempstr2) & vbCr & vbLf
                TestReq = "^^^" & myArr(4)
            Else
                TestReq = TestReq & "\^^^" & myArr(4)
            End If
            PrevPID = myArr(22)
        Next
        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
        OSeqNumCtr = OSeqNumCtr + 1
        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||" & TestReq & "|R"
        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
        tempstr2 = ctr2 & "L|1|N"
        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
    End If
End If
Debug.Print tempstr
ProcessRequest = tempstr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim rtrnSampleID As String
Dim tempSampleID As String
Dim ArryQ() As String
Dim ArryQ2() As String
Dim ctr As Integer

ArryQ = Split(AllMessage, vbLf)

For ctr = 0 To UBound(ArryQ)
    If Mid(ArryQ(ctr), 3, 1) = "Q" Then
        ArryQ2 = Split(ArryQ(ctr), "|")
        tempSampleID = Mid(ArryQ2(2), 2)
        tempSampleID = Mid(tempSampleID, 1, InStr(1, tempSampleID, vbCr) - 1)
        rtrnSampleID = IIf(Len(rtrnSampleID) = 0, tempSampleID, rtrnSampleID & "|" & tempSampleID)
    End If
Next ctr

ProcessHostQuery = rtrnSampleID
    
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
    tempstr = mString
    tempstr = Mid(tempstr, InStr(1, tempstr, Chr(2)) + 2, 1)
    tempstr = Format(tempstr, ">")
    If InStr(1, "HPORLQ", tempstr) > 0 Then
        Flags = tempstr
    Else
        Flags = "U"
    End If
End If
End Function

Public Sub showSettings()
    frmSettings.Show 1
End Sub

