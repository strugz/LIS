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
Dim arrtemp4() As String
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
'On Error GoTo errFound
mess = Replace(mess, Chr(5), "")
getDateResult = True
mess = Replace(mess, Chr(4), "")
mess = Replace(mess, Chr(3), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
        ElseIf Mid(arrTemp(ctr), 3, 1) = "P" Then
            If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
            getDateResult = True
        ElseIf Mid(arrTemp(ctr), 3, 1) = "C" Then
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & "COMMENT" & "||" & "" & "|" & "" & "||" & arrTemp2(3) & strEndString
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                If Len(StrDate) = 0 Then StrDate = Left(arrTemp2(13), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            Else
                If Len(StrDate) = 0 Then StrDate = Left(arrTemp2(13), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(StrDate)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & "" & vbCr
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "!") Then
                arrtemp3 = Split(arrTemp2(2), "!")
                ExamName = Format(arrtemp3(3), ">")
            End If
            If InStr(1, arrTemp2(3), "!") Then
                arrtemp4 = Split(arrTemp2(3), "!")
                TempResult = arrtemp4(0)
                tempFlag = arrtemp4(1)
            Else
                TempResult = arrTemp2(3)
            End If
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & TempResult & "|" & arrTemp2(4) & "||" & tempFlag & strEndString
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

'Public Function segment_OBI(mess As String) As String
'Dim arrTemp() As String
'Dim arrTemp2() As String
'Dim arrtemp3() As String
'Dim arrtemp4() As String
'Dim strTemp As String
'Dim strTemp2 As String
'Dim useOrder As Boolean
'Dim strHeader As String
'Dim ctr As Integer
'
'    '''''''''''''''''''''''''''''''''''''
'    'Field(00)="ORI"
'    'Field(01)=InstrumentID
'    'Field(02)=Name / Patient ID
'    'Field(03)=Sample ID Number
'    'Field(04)=Rack Number
'    'Field(05)=Tube Position
'    'Field(06)=Sequence Number
'    'Field(07)=Patient ID
'    'Field(08)=Birthdate
'    'Field(09)=Room
'    'Field(10)=Age
'    'Field(11)=Sex
'    'Field(12)=Specimen
'    'Field(13)=Reserve 6 - definitive
'    'Field(14)=Doctor
'    'Field(15)=Reserve 8
'    'Field(16)=Reserve 9
'    'Field(17)=Operator
'    'Field(18)=Comments
'    '''''''''''''''''''''''''''''''''''''
'
'On Error GoTo errFound
'arrTemp = Split(mess, vbCrLf)
'strHeader = "ORI|" & InstrumentID & "|"
'strTemp = ""
'strTemp2 = ""
'useOrder = False
'For ctr = 0 To UBound(arrTemp)
'    If Mid(arrTemp(ctr), 3, 1) = "P" Then
'        strTemp = ""
'        strTemp = strTemp & strHeader
'        arrTemp2 = Split(arrTemp(ctr), "|")
'        If UBound(arrTemp2) >= 5 Then
'            If InStr(1, arrTemp2(5), "!") Then
'                arrtemp3 = Split(arrTemp2(5), "!")
'                If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
'                    If InStr(1, arrTemp2(3), "-") > 0 Then
'                        strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & Mid(arrTemp2(3), InStr(1, arrTemp2(3), "-") + 1) & "|"
'                    Else
'                        strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & "<replacemyresult>" & "|"
'                        useOrder = True
'                    End If
'                Else
'                    If Len(Trim(arrTemp2(2))) > 0 Then
'                        strTemp = strTemp & arrTemp2(2) & "|" & arrTemp2(2) & "|"
'                        useOrder = False
'                    Else
'                        strTemp = strTemp & "<replacemyresult>" & "|" & arrTemp2(2) & "|"
'                        useOrder = True
'                    End If
'                End If
'            Else
'                strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
'            End If
'            If InStr(1, arrTemp2(3), "-") > 0 Then
'                strTemp = strTemp & "||" & Mid(arrTemp2(3), InStr(1, arrTemp2(3), "-") + 1) & "|"
'            Else
'                strTemp = strTemp & "||" & "<replacemyresult>" & "|"
'                useOrder = True
'            End If
'            strTemp = strTemp & "|||||||||||" & vbCrLf
'        Else
'            If UBound(arrTemp2) = 3 Then
'                strTemp = strHeader & "|" & arrTemp2(3) & "|||||||||||||||"
'            Else
'                strTemp = strHeader & "||||||||||||||||"
'                strTemp2 = strTemp
'            End If
'        End If
'    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
'        arrTemp2 = Split(arrTemp(ctr), "|")
'        If UBound(arrTemp2) > 1 Then
'            If useOrder Then
'                strTemp = Replace(strTemp, "<replacemyresult>", Trim(arrTemp2(2)))
'                useOrder = False
'            End If
'        End If
'    ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
'        If Len(Trim(strTemp)) > 0 Then
'            strTemp2 = strTemp2 & strTemp
'            strTemp = ""
'        End If
'    End If
'Next ctr
'strTemp2 = Mid(strTemp2, 1, Len(strTemp2) - 1)
'segment_OBI = strTemp2
'errFound:
'    If Err.Number <> 0 Then
'        segment_OBI = "ERRCONV"
'    End If
'End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim strTemp As String
Dim PName As String
Dim PID As String
Dim PDob As String
Dim PAge As String
Dim PSex As String
Dim PRoom As String
Dim RComments As String
Dim ctr As Integer
Dim myMess As String
Dim PSampleID As String
    
    '''''''''''''''''''''''''''''''''''''
    'Field(00)=ORI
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
myMess = mess
myMess = Replace(myMess, Chr(5), "")
myMess = Replace(myMess, Chr(4), "")
myMess = Replace(myMess, Chr(13), "|")
PSampleID = ""
arrTemp = Split(myMess, vbLf)
strTemp = ""
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "P" Then
        If Len(strTemp) > 0 Then
            strTemp = Replace(strTemp, "<RCOMMMENTS>", Mid(RComments, 1, 254))
            RComments = ""
            strTemp = strTemp & vbCrLf
        End If
        arrTemp2 = Split(arrTemp(ctr), "|")
        If UBound(arrTemp2) >= 5 Then
            If InStr(1, arrTemp2(5), "!") > 0 Then
                arrtemp3 = Split(arrTemp2(5), "!")
                If UBound(arrtemp3) = 2 Then
                    If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
                        PName = arrtemp3(0) & "," & arrtemp3(1) & " " & arrtemp3(2)
                    End If
                Else
                    If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
                        PName = arrtemp3(0) & "," & arrtemp3(1)
                    End If
                End If
            End If
            PID = arrTemp2(3)
            If UBound(arrTemp2) > 6 Then
                If InStr(1, arrTemp2(7), "!") > 0 Then
                    arrtemp3 = Split(arrTemp2(7), "!")
                    If Len(arrtemp3(0)) = 8 Then
                        PDob = Mid(arrtemp3(0), 5, 2) & "/" & Mid(arrtemp3(0), 7, 2) & "/" & Mid(arrtemp3(0), 1, 4)
                    End If
                    PAge = arrtemp3(1)
                End If
            End If
            PSex = arrTemp2(8)
            If PSex = "M" Then
                PSex = "MALE"
            ElseIf PSex = "F" Then
                PSex = "FEMALE"
            Else
                PSex = "MALE"
            End If
        End If
        
        If UBound(arrTemp2) >= 25 Then
            PRoom = arrTemp2(25)
        End If

    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If InStr(1, arrTemp2(2), "!") > 0 Then
            PSampleID = Mid(arrTemp2(2), 1, InStr(1, arrTemp2(2), "!") - 1)
        Else
            PSampleID = arrTemp2(2)
        End If
        If PID = "!" Then PID = ""
        If Val(GetSetting(App.Title, "Settings", "DXH500", "0")) = 0 Then
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & IIf(Len(PName) > 0, PName, arrTemp2(2)) & "|" & arrTemp2(2) & _
                      "||" & arrTemp2(3) & "|" & arrTemp2(2) & "|" & PID & "|" & PDob & "|" & PRoom & "|" & PAge & "|" & PSex & _
                      "|" & arrTemp2(15) & "||||||<RCOMMMENTS>"
        Else
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & IIf(Len(PName) > 0, PName, PSampleID) & "|" & PSampleID & _
                      "||" & "|" & PSampleID & "|" & PID & "|" & PDob & "|" & PRoom & "|" & PAge & "|" & PSex & _
                      "|" & arrTemp2(15) & "||||||<RCOMMMENTS>"
        End If
    ElseIf Mid(arrTemp(ctr), 3, 1) = "C" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Len(RComments) > 0 Then
            RComments = RComments & "," & arrTemp2(3)
        Else
            RComments = arrTemp2(3)
        End If
    ElseIf Mid(arrTemp(ctr), 3, 1) = "L" Then
        strTemp = Replace(strTemp, "<RCOMMMENTS>", Mid(RComments, 1, 254))
    End If
Next ctr

If Len(strTemp) = 0 And Len(RComments) > 0 Then
    strTemp = strTemp & "ORI|" & InstrumentID & "|||||||||||||||||" & Mid(RComments, 1, 254)
ElseIf Len(strTemp) = 0 And Len(RComments) = 0 Then
    strTemp = "ERRCONV"
Else
    strTemp = Replace(strTemp, "<RCOMMMENTS>", "")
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
                            If Val(GetSetting(App.Title, "Settings", "EnableMiddleName", "1")) = 1 Then
                                tempstr2 = ctr2 & "P|" & PSeqNumCtr & "||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            Else
                                tempstr2 = ctr2 & "P|" & PSeqNumCtr & "||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            End If
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID = myArr(22) Then OSeqNumCtr = OSeqNumCtr + 1 Else OSeqNumCtr = 1
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||!!!" & myArr(4) & "|||||||||||" & GetSetting(App.Title, "Settings", "WholeBlood", "Whole blood")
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
                            If Val(GetSetting(App.Title, "Settings", "EnableMiddleName", "1")) = 1 Then
                                tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            Else
                                tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            End If
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        OSeqNumCtr = OSeqNumCtr + 1
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||!!!" & myArr(4) & "|||||||||||" & GetSetting(App.Title, "Settings", "WholeBlood", "Whole blood")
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
        tempstr2 = ctr2 & "H|\!~"
        tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        OSeqNumCtr = 0
        For ctr3 = 0 To UBound(msgArr) - 1
            If Len(msgArr(ctr3)) > 0 Then
                myArr = Split(msgArr(ctr3), "|")
                If PrevPID <> myArr(22) Then
                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                    If Val(GetSetting(App.Title, "Settings", "EnableMiddleName", "1")) = 1 Then
                        tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                    Else
                        tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                    End If
                    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                End If
                If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                OSeqNumCtr = OSeqNumCtr + 1
                tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||!!!" & myArr(4) & "|||||||||||" & GetSetting(App.Title, "Settings", "WholeBlood", "Whole blood")
                tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                PrevPID = myArr(22)
            End If
        Next
        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
        tempstr2 = ctr2 & "L|1|N"
        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
    End If
End If
ProcessRequest = tempstr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArryQ() As String
Dim ctr As Integer

rtrnSampleID = ""
tempAllMessage = AllMessage

tempAllMessage = Replace(tempAllMessage, Chr(5), "")
tempAllMessage = Replace(tempAllMessage, Chr(4), "")

myArr = Split(tempAllMessage, vbLf)

For ctr = 0 To UBound(myArr)
    If Mid(myArr(ctr), 3, 1) = "Q" Then
        ArryQ = Split(myArr(ctr), "|")
        If Len(rtrnSampleID) > 0 Then
            rtrnSampleID = rtrnSampleID & "|" & Mid(ArryQ(2), InStr(1, ArryQ(2), "!") + 1)
        Else
            rtrnSampleID = Trim(Mid(ArryQ(2), InStr(1, ArryQ(2), "!") + 1))
        End If
    End If
Next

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

Public Property Get StopCodes() As String
    StopCodes = Chr(5) & Chr(10) & Chr(4) & Chr(6) & Chr(21)
End Property

Public Function HandleInput(mess As String) As String
'If InStr(1, mess, Chr(2)) > 0 And InStr(1, mess, Chr(3)) > 0 Then
'    Select Case Me.Flags(2, mess)
'        Case "R"
'            mReply = Chr(6)
'            ResultRaw = mess
'            HasResultToProcess = True
'        Case "Q"
'            mReply = Chr(6)
'            ProcessHostQuery mess 'Retrieve SampleID
'    End Select
'Else
'    Select Case Right(mess, 1)
'        Case Chr(5)
'            mReply = Chr(6)
'            TransMode = ReceiveMode
'        Case Chr(4)
'            If Len(Trim(SampleID)) > 0 Then
'                mReply = Chr(5)
'                TransMode = SendMode
'            Else
'                TransMode = StandbyMode
'            End If
'    End Select
'End If
End Function
