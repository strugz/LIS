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

Public Function segment_OBX(mess As Variant) As String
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
Dim HasResult As Boolean
Dim newDate As String

On Error GoTo errFound
getDateResult = False
HasResult = False
newDate = ""
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbCrLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCrLf
        ElseIf Mid(arrTemp(ctr), 3, 1) = "P" Then
            If HasResult Then
                If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
                getDateResult = False
                HasResult = False
                newDate = ""
            End If
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            HasResult = True
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCrLf
            End If
            If Len(Trim(strEndString)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & vbCrLf
            End If
            If Len(Trim(newDate)) = 0 Then
                newDate = arrTemp2(12)
                strEndString = "||||||" & newDate & "|" & InstrumentID & vbCrLf
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrtemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrtemp3(3), ">")
                If ExamName = "$$$$$$$$$$$" Then
                    If Trim(arrTemp2(4)) = "%" Then
                        ExamName = ExamName & "%"
                    ElseIf Trim(arrTemp2(4)) = "R" Then
                        ExamName = ExamName & "R"
                    End If
                ElseIf ExamName = "$$$$$$$$$$$$$" Then
                    If Trim(arrTemp2(4)) = "R" Then
                        ExamName = ExamName & "R"
                    End If
                Else
                    ExamName = ExamName & Format(Trim(arrTemp2(4)), ">")
                End If
            End If
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & arrTemp2(3) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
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
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrtemp3 As Variant
Dim strTemp As String
Dim strTemp2 As String
Dim useOrder As Boolean
Dim strHeader As String
Dim ctr As Integer
On Error GoTo errFound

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

arrTemp = Split(mess, vbCrLf)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
strTemp2 = ""
useOrder = False
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "P" Then
        strTemp = ""
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        If InStr(1, arrTemp2(5), "^") Then
            arrtemp3 = Split(arrTemp2(5), "^")
            If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
                strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & arrTemp2(2) & "|"
                useOrder = False
            Else
                If Len(Trim(arrTemp2(2))) > 0 Then
                    strTemp = strTemp & arrTemp2(2) & "|" & arrTemp2(2) & "|"
                    useOrder = False
                Else
                    strTemp = strTemp & "<replacemyresult>" & "|" & arrTemp2(2) & "|"
                    useOrder = True
                End If
            End If
        Else
'            If Len(Trim(arrTemp2(5))) > 0 Then
'                strTemp = strTemp & Trim(arrTemp2(5)) & "|" & Trim(arrTemp2(5)) & "|"
'            Else
'                strTemp = strTemp & "<replacemypid>" & "|" & "<replacemypid>" & "|"
'            End If
            strTemp = strTemp & "<replacemypid>" & "|" & "<replacemypid>" & "|"
        End If
        strTemp = strTemp & "||" & "<replacemyspecimenumber>" & "|"
        strTemp = strTemp & "|||||||||||" & vbCrLf
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If useOrder Then
            strTemp = Replace(strTemp, "<replacemyresult>", Trim(arrTemp2(2)))
            useOrder = False
        End If
        strTemp = Replace(strTemp, "<replacemyspecimenumber>", Trim(arrTemp2(2)))
        strTemp = Replace(strTemp, "<replacemypid>", Trim(arrTemp2(2)))
    ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
        If Len(Trim(strTemp)) > 0 Then
            strTemp2 = strTemp2 & strTemp
            strTemp = ""
        End If
    End If
Next ctr
strTemp2 = Mid(strTemp2, 1, Len(strTemp2) - 1)
segment_OBI = strTemp2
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
    Else
    End If
    TextDisplay = tempstr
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

tempAllMessage = Replace(tempAllMessage, Chr(5), "")
tempAllMessage = Replace(tempAllMessage, Chr(4), "")

myArr = Split(tempAllMessage, vbLf)

For ctr = 0 To UBound(myArr)
    If Mid(myArr(ctr), 3, 1) = "Q" Then
        ArryQ = Split(myArr(ctr), "|")
        If Len(rtrnSampleID) > 0 Then
            rtrnSampleID = rtrnSampleID & "|" & Replace(ArryQ(2), "^", "")
        Else
            rtrnSampleID = Trim(Replace(ArryQ(2), "^", ""))
        End If
    End If
Next

ProcessHostQuery = rtrnSampleID
    
End Function


Public Property Get QueryMode() As Boolean
    QueryMode = mQueryMode
End Property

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
    Dim msgArr() As String
    Dim arrReqDet() As String
    Dim arrLongMsgDet() As String
    Dim ctrTestReq As Integer
    Dim ctr As Integer
    Dim ctrMsg As Integer
    Dim TempMsg As String
    Dim strLongData As String
    Dim ReturnMsg As String
    Dim PSeqNumCtr As Integer
    Dim OSeqNumCtr As Integer
    Dim PrevPID As String
    
    If Len(myMessage) > 0 Then
        msgArr = Split(myMessage, vbCrLf)
        arrReqDet = Split(msgArr(0), "|")
        ctrMsg = 1
        TempMsg = ctrMsg & "H|\^&||||||||ACL9000||P|1|" & Format(Now, "YYYYddmmHHmmss")
        ReturnMsg = Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        ctrMsg = 2
        TempMsg = ctrMsg & "P|1||" & arrReqDet(22) & "||" & Replace(Replace(arrReqDet(26), "Ñ", "N"), "ñ", "n") & "^" & Replace(Replace(arrReqDet(27), "Ñ", "N"), "ñ", "n") & "^^^||" & _
                    Format(arrReqDet(25), "YYYYmmdd") & "|" & Left(arrReqDet(24), 1) & "|||||||||||||||||||||||||||"
        ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        For ctr = 0 To UBound(msgArr) - 1
            arrReqDet = Split(msgArr(ctr), "|")
            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
            OSeqNumCtr = OSeqNumCtr + 1
            TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "||^^^" & arrReqDet(4) & "|||||||||||^|||||||||||O||||||"
            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        Next
        If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
        TempMsg = ctrMsg & "L|1|N"
        ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
    End If
    ProcessRequest = ReturnMsg
End Function
