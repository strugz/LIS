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
Dim CTR As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim getDateResult As Boolean
Dim HasResult As Boolean
Dim newDate As String

    '''''''''''''''''''''''''''''''''''''
    'Field(00)=OBX
    'Field(01)=Record No.
    'Field(02)=Label
    'Field(03)=Test
    'Field(04)=Reserve
    'Field(05)=Test Result
    'Field(06)=Unit
    'Field(07)=Reserve
    'Field(08)=Result Flag
    'Field(09)=Reserve
    'Field(10)=Reserve
    'Field(11)=Reserve
    'Field(12)=Reserve
    'Field(13)=Reserve
    'Field(14)=Result Date
    'Field(15)=Instrument ID
    '''''''''''''''''''''''''''''''''''''

On Error GoTo errFound
getDateResult = False
HasResult = False
newDate = ""
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbCrLf)
    For CTR = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(CTR), "|")
        If Mid(arrTemp(CTR), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCrLf
'        ElseIf Mid(arrTemp(CTR), 3, 1) = "P" Then
'            If HasResult Then
'                If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
'                getDateResult = False
'                HasResult = False
'                newDate = ""
'            End If
        ElseIf Mid(arrTemp(CTR), 3, 1) = "R" Then
            strTemp = strTemp & "OBX|" & arrTemp2(1) & "|ST|"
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
            strTemp = strTemp & ExamName & "||" & arrTemp2(3) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
        End If
    Next CTR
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
Dim CTR As Integer
Dim msgComment As String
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
For CTR = 0 To UBound(arrTemp)
    If Mid(arrTemp(CTR), 3, 1) = "P" Then
        strTemp = ""
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(CTR), "|")
        If arrTemp2(5) = "^" Then
            strTemp = strTemp & "<replacemyresult>" & "|"
        Else
            If Len(InStr(1, arrTemp2(5), "^")) > 0 Then
                strTemp = strTemp & Replace(arrTemp2(5), "^", ", ") & "|"
            Else
                strTemp = strTemp & "<replacemyresult>" & "|"
            End If
        End If
        strTemp = strTemp & "<replacemyresult>|<racknumber>|<tubepos>|" & arrTemp2(1) & "|" & arrTemp2(3) & "|" & arrTemp2(7) & _
                "|||" & arrTemp2(8) & "|<specimen>||||||<comments>"
    ElseIf Mid(arrTemp(CTR), 3, 1) = "O" Then
        arrTemp2 = Split(arrTemp(CTR), "|")
        strTemp = Replace(strTemp, "<replacemyresult>", arrTemp2(2))
        strTemp = Replace(strTemp, "<racknumber>", "")
        strTemp = Replace(strTemp, "<tubepos>", "")
        strTemp = Replace(strTemp, "<specimen>", "PLASMA")
    ElseIf Mid(arrTemp(CTR), 3, 1) = "C" Then
        arrTemp2 = Split(arrTemp(CTR), "|")
        If Len(arrTemp2(3)) > 0 Then
            If InStr(1, msgComment, arrTemp2(3)) = 0 Then
                msgComment = msgComment & Replace(arrTemp2(3), "^", ":")
            End If
        End If
    End If
Next CTR
msgComment = Mid(msgComment, 1, 254)
strTemp = Replace(strTemp, "<comments>", msgComment)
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
If GetSetting(App.Title, "Settings", "MsgMode", "FUTURA") = "FUTURA" Then
    MessageFormat = "ASTM"
Else
    MessageFormat = "STXETX"
End If
End Property

Public Property Get SectionCode() As String
    'SectionCode = mSectionCode
    If GetSetting(App.Title, "Settings", "Section", "COAGULATION") = "COAGULATION" Then
        SectionCode = "COAG"
    Else
        SectionCode = "HEMA"
    End If
End Property

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo As Variant
Dim CTR As Integer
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
            For CTR = 0 To ctrOBX
                msgHL7format = arrOBX(CTR)
                OtherInfo = Split(arrOBI(CTR), "|")
                tempstr = tempstr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next CTR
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
Dim ArryMultiSID() As String
Dim ArryMultiSID2() As String
Dim CTR As Integer
Dim CTRMultiSID As Integer
Dim MACSID

rtrnSampleID = ""
tempAllMessage = AllMessage

tempAllMessage = Replace(tempAllMessage, Chr(5), "")
tempAllMessage = Replace(tempAllMessage, Chr(4), "")

myArr = Split(tempAllMessage, vbLf)

For CTR = 0 To UBound(myArr)
    If Mid(myArr(CTR), 3, 1) = "Q" Then
        ArryQ = Split(myArr(CTR), "|")
        If InStr(1, ArryQ(2), "@") > 0 Then
            ArryMultiSID = Split(ArryQ(2), "@")
            For CTRMultiSID = 0 To UBound(ArryMultiSID)
                If Len(ArryMultiSID(CTRMultiSID)) > 0 Then
                    ArryMultiSID2 = Split(ArryMultiSID(CTRMultiSID), "^")
                    If UBound(ArryMultiSID2) = 2 Then
                        If ReturnMACSID = "1" Then
                            Set MACSID = fso.OpenTextFile(App.Path & "\Host_ACLTOPQuery\" & ArryMultiSID2(1) & ".txt", 2, True)
                            MACSID.Write ArryMultiSID2(2)
                            MACSID.Close
                        End If
                        If Len(rtrnSampleID) > 0 Then
                            rtrnSampleID = rtrnSampleID & "|" & ArryMultiSID2(1)
                        Else
                            rtrnSampleID = ArryMultiSID2(1)
                        End If
                    Else
                        If Len(rtrnSampleID) > 0 Then
                            rtrnSampleID = rtrnSampleID & "|" & ArryMultiSID2(1)
                        Else
                            rtrnSampleID = ArryMultiSID2(1)
                        End If
                    End If
                End If
            Next
        ElseIf InStr(1, ArryQ(2), "^") > 0 Then
            ArryMultiSID2 = Split(ArryQ(2), "^")
            If UBound(ArryMultiSID2) = 2 Then
                If ReturnMACSID = "1" Then
                    Set MACSID = fso.OpenTextFile(App.Path & "\Host_ACLTOPQuery\" & ArryMultiSID2(1) & ".txt", 2, True)
                    MACSID.Write ArryMultiSID2(2)
                    MACSID.Close
                End If
                If Len(rtrnSampleID) > 0 Then
                    rtrnSampleID = rtrnSampleID & "|" & ArryMultiSID2(1)
                Else
                    rtrnSampleID = ArryMultiSID2(1)
                End If
            Else
                If Len(rtrnSampleID) > 0 Then
                    rtrnSampleID = rtrnSampleID & "|" & ArryMultiSID2(1)
                Else
                    rtrnSampleID = ArryMultiSID2(1)
                End If
            End If
        Else
            If Len(rtrnSampleID) > 0 Then
                rtrnSampleID = rtrnSampleID & "|" & ArryQ(2)
            Else
                rtrnSampleID = ArryQ(2)
            End If
        End If
    End If
Next

ProcessHostQuery = rtrnSampleID
    
End Function

Public Property Get QueryMode() As Boolean
'    If MessageMode = "FUTURA" Then
'        QueryMode = False
'    Else
'        QueryMode = True
'    End If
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
    Dim msgArrSP() As String
    Dim msgArr() As String
    Dim arrReqDet() As String
    Dim arrLongMsgDet() As String
    Dim ctrSP As Integer
    Dim ctrTestReq As Integer
    Dim CTR As Integer
    Dim ctrMsg As Integer
    Dim TempMsg As String
    Dim strLongData As String
    Dim ReturnMsg As String
    Dim LastPID As String
    Dim PSeqNumCtr As Integer
    Dim OSeqNumCtr As Integer
    Dim PrevPID As String
    Dim PName As String
    Dim GetReturn
    Dim rMACSID As String

    Dim MACSID
'
'    Set MACSID = fso.OpenTextFile(App.Path & "\Host_ACLTOPQuery\" & "MSG.txt", 2, True)
'    MACSID.Write myMessage
'    MACSID.Close

    If MessageMode = "FUTURA" Then
        If Len(myMessage) > 0 Then
            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
            TempMsg = ctrMsg & "H|@^\|||01|||||01|||1|" & Format(Now, "YYYYddmmHHmmss")
            ReturnMsg = Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
            PSeqNumCtr = 0
            If InStr(1, myMessage, "<SP>") Then
                msgArrSP = Split(myMessage, "<SP>")
                For ctrSP = 0 To UBound(msgArrSP)
                    msgArr = Split(msgArrSP(ctrSP), vbCrLf)
                    rMACSID = ""
                    For CTR = 0 To UBound(msgArr) - 1
                        arrReqDet = Split(msgArr(CTR), "|")
                        If CTR = 0 Then
                            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                            PName = Trim(Mid(arrReqDet(26), 1, 20)) & "^" & Trim(Mid(arrReqDet(27), 1, 20))
                            PName = Replace(PName, Chr(209), "N")
                            PName = Replace(PName, Chr(46), " ")
                            PName = Replace(PName, Chr(44), " ")
                            PName = Replace(PName, Chr(45), " ")
                            PSeqNumCtr = PSeqNumCtr + 1
                            OSeqNumCtr = 0
                            TempMsg = ctrMsg & "P|" & PSeqNumCtr & "||" & arrReqDet(22) & "||" & PName & "||" & _
                                    Format(arrReqDet(25), "YYYYmmdd") & "|" & Left(arrReqDet(24), 1) & "|||||"
                            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                            OSeqNumCtr = OSeqNumCtr + 1
                            If ReturnMACSID = "1" Then
                                If Len(Dir(App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt")) > 0 Then
                                    Set GetReturn = fso.OpenTextFile(App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt", 1, True)
                                    rMACSID = GetReturn.ReadAll
                                    Set GetReturn = Nothing
                                    Kill App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt"
                                End If
                            End If
                            TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                        Else
                            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                            OSeqNumCtr = OSeqNumCtr + 1
                            TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                        End If
                    Next CTR
                Next ctrSP
            Else
                msgArr = Split(myMessage, vbCrLf)
                For CTR = 0 To UBound(msgArr) - 1
                    arrReqDet = Split(msgArr(CTR), "|")
                    If PrevPID <> arrReqDet(22) Then
                        If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                        PName = Trim(Mid(arrReqDet(26), 1, 20)) & "^" & Trim(Mid(arrReqDet(27), 1, 20))
                        PName = Replace(PName, Chr(209), "N")
                        PName = Replace(PName, Chr(46), " ")
                        PName = Replace(PName, Chr(44), " ")
                        PName = Replace(PName, Chr(45), " ")
                        PrevPID = arrReqDet(22)
                        PSeqNumCtr = PSeqNumCtr + 1
                        OSeqNumCtr = 0
                        TempMsg = ctrMsg & "P|" & PSeqNumCtr & "||" & arrReqDet(22) & "||" & PName & "||" & _
                                Format(arrReqDet(25), "YYYYmmdd") & "|" & Left(arrReqDet(24), 1) & "|||||"
                        ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                    End If
                    OSeqNumCtr = OSeqNumCtr + 1
                    If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                    TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                    ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                Next CTR
            End If
            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
            TempMsg = ctrMsg & "L|1|N"
            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        Else
            TempMsg = "1H|@^\|||01|||||01|||1|" & Format(Now, "YYYYddmmHHmmss")
            ReturnMsg = Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
            TempMsg = "2L|1|I"
            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        End If
    Else
        If Len(myMessage) > 0 Then
            TempMsg = "1H|@^\|||01|||||01|||1|" & Format(Now, "YYYYddmmHHmmss")
            ReturnMsg = Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
            PSeqNumCtr = 0
            If InStr(1, myMessage, "<SP>") Then
                msgArrSP = Split(myMessage, "<SP>")
                For ctrSP = 0 To UBound(msgArrSP)
                    msgArr = Split(msgArrSP(ctrSP), vbCrLf)
                    rMACSID = ""
                    For CTR = 0 To UBound(msgArr) - 1
                        arrReqDet = Split(msgArr(CTR), "|")
                        If CTR = 0 Then
                            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                            PName = Trim(Mid(arrReqDet(26), 1, 20)) & "^" & Trim(Mid(arrReqDet(27), 1, 20))
                            PName = Replace(PName, Chr(209), "N")
                            PName = Replace(PName, Chr(46), " ")
                            PName = Replace(PName, Chr(44), " ")
                            PName = Replace(PName, Chr(45), " ")
                            PSeqNumCtr = PSeqNumCtr + 1
                            OSeqNumCtr = 0
                            TempMsg = ctrMsg & "P|" & PSeqNumCtr & "||" & arrReqDet(22) & "||" & PName & "||" & _
                                    Format(arrReqDet(25), "YYYYmmdd") & "|" & Left(arrReqDet(24), 1) & "|||||"
                            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                            OSeqNumCtr = OSeqNumCtr + 1
                            If ReturnMACSID = "1" Then
                                If Len(Dir(App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt")) > 0 Then
                                    Set GetReturn = fso.OpenTextFile(App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt", 1, True)
                                    rMACSID = GetReturn.ReadAll
                                    Set GetReturn = Nothing
                                    Kill App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt"
                                End If
                            End If
                            TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                        Else
                            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                            OSeqNumCtr = OSeqNumCtr + 1
                            TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                        End If
                    Next CTR
                Next ctrSP
            Else
                msgArr = Split(myMessage, vbCrLf)
                For CTR = 0 To UBound(msgArr) - 1
                    arrReqDet = Split(msgArr(CTR), "|")
                    If CTR = 0 Then
                        If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                        PName = Trim(Mid(arrReqDet(26), 1, 20)) & "^" & Trim(Mid(arrReqDet(27), 1, 20))
                        PName = Replace(PName, Chr(209), "N")
                        PName = Replace(PName, Chr(46), " ")
                        PName = Replace(PName, Chr(44), " ")
                        PName = Replace(PName, Chr(45), " ")
                        PSeqNumCtr = PSeqNumCtr + 1
                        OSeqNumCtr = 0
                        TempMsg = ctrMsg & "P|" & PSeqNumCtr & "||" & arrReqDet(22) & "||" & PName & "||" & _
                                Format(arrReqDet(25), "YYYYmmdd") & "|" & Left(arrReqDet(24), 1) & "|||||"
                        ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                        If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                        OSeqNumCtr = OSeqNumCtr + 1
                        If ReturnMACSID = "1" Then
                            If Len(Dir(App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt")) > 0 Then
                                Set GetReturn = fso.OpenTextFile(App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt", 1, True)
                                rMACSID = GetReturn.ReadAll
                                Set GetReturn = Nothing
                                Kill App.Path & "\Host_ACLTOPQuery\" & arrReqDet(1) & ".txt"
                            End If
                        End If
                        TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                        ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                    Else
                        If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
                        OSeqNumCtr = OSeqNumCtr + 1
                        TempMsg = ctrMsg & "O|" & OSeqNumCtr & "|" & arrReqDet(1) & "|" & rMACSID & "|^^^" & arrReqDet(4) & "|R||||||P||||P||||||||||O@I"
                        ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
                    End If
                Next CTR
            End If
            If ctrMsg = 7 Then ctrMsg = 0 Else ctrMsg = ctrMsg + 1
            TempMsg = ctrMsg & "L|1|N"
            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        Else
            TempMsg = "1H|@^\|||01|||||01|||1|" & Format(Now, "YYYYddmmHHmmss")
            ReturnMsg = Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
            TempMsg = "2L|1|I"
            ReturnMsg = ReturnMsg & Chr(mSTX) & TempMsg & vbCr & Chr(mETX) & ASTMChecksum(TempMsg) & vbCr & vbLf
        End If
    End If

    ProcessRequest = ReturnMsg

End Function

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Private Sub Class_Initialize()
    Set fso = CreateObject("Scripting.FileSystemObject")
    ReturnMACSID = GetSetting(App.Title, "Settings", "ReturnMACSID", "0")
    MessageMode = GetSetting(App.Title, "Settings", "MsgMode", "FUTURA")
    If ReturnMACSID = "1" Then
        If Len(Dir(App.Path & "\Host_ACLTOPQuery", vbDirectory)) = 0 Then
            MkDir App.Path & "\Host_ACLTOPQuery"
        End If
    End If
End Sub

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
