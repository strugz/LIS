Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID = "LXSYS"
Public Const mMessageFormat = "LXSYS"
Public Const mSectionCode = "CHEM"
Public MessageSave As String
Public MessageProcess As String
Public HasResultToProcess As Boolean
Public ResultRaw As String
Public SampleID As String
Public MessageReceived As String
Public MessageCollected As String
Public MessageLastChar As String
Public MessageReply As String
Public SampleRequests As String
Public mAck As String
Public LineBidMac As Boolean
Public LineBidHost As Boolean
Public mHasQuery As Boolean
Public RequestBlock As Integer
Public SampleIdValues As String
Public NewQrySampleID As String
Public mProcessedSampleID As String
Public mProcessedCassNum As String
Public mProcessedCassPos As String

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
Temp(1) = Mid(DTstr, 3, 2)
Temp(2) = Mid(DTstr, 1, 2)
Temp(3) = Mid(DTstr, 5, 4)
Temp(4) = Mid(DTstr, 9, 2)
Temp(5) = Mid(DTstr, 11, 2)
Temp(6) = Mid(DTstr, 13, 2)
If Len(Trim(Temp(5) & Temp(4) & Temp(6))) > 0 Then
    tempDate = Temp(1) & "/" & Temp(2) & "/" & Temp(3)
    tempTime = Temp(4) & ":" & Temp(5) & ":" & Temp(6)
Else
    tempDate = ""
    tempTime = ""
End If
If Len(tempDate) > 0 And Len(tempTime) > 0 Then
    Select Case myDTdef
        Case 1
            formatDT = Format$(Mid(DTstr, 5, 2) & "/" & Mid(DTstr, 7, 2) & "/" & Mid(DTstr, 1, 4), "mmmm dd, yyyy")
        Case 2
            formatDT = Format(tempTime, "h:mm:ss AMPM")
        Case 3
            formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
        Case 4
            formatDT = Format(tempDate, "yyyymmdd") & Format(tempTime, "HHnnss")
    End Select
End If
End Function

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults() As String
Dim myResults2() As String
Dim tempStr As String
Dim strSql As String
On Error GoTo errFound
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    DisplayResult2Text = DisplayResult2Text _
            & getTest(myResults2(3)) & String(14 - Len(getTest(myResults2(3))), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & getUnit(myResults2(6)) & String(14 - Len(getUnit(myResults2(6))), " ") & vbCrLf
Next ctr1
tempStr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
            "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 9
                DisplayResult2Text = Err.Number & ": " & Err.Description
            Case Else
                DisplayResult2Text = Err.Number & ": " & Err.Description
        End Select
    End If
End Function

Public Function getSampleTypeCodes(myCode As String) As String
Select Case myCode
    Case "SE": getSampleTypeCodes = "SERUM"
    Case "SF": getSampleTypeCodes = "CSF"
    Case "UR": getSampleTypeCodes = "URINE"
    Case "TU": getSampleTypeCodes = "TIMED URINE"
    Case "PL": getSampleTypeCodes = "PLASMA"
End Select
End Function

Public Function GetSex(myCode As String) As String
Select Case myCode
    Case "M", "m", "Male", "MALE": GetSex = "MALE"
    Case "F", "f", "Female", "FEMALE": GetSex = "FEMALE"
    Case Else: GetSex = ""
End Select
End Function

Public Function CXCheckSum(myStr As String) As String
Dim Sum As Long
Dim X1 As Long
    Sum = 0
    For X1 = 1 To Len(myStr)
        Sum = Sum + Asc(Mid$(myStr, X1, 1))
    Next X1
    If Sum > 0 Then
        CXCheckSum = IIf((Sum Mod 256) = 0, Right(Hex(Sum), 2), IIf(Len(Hex(256 - (Sum Mod 256))) = 1, "0" & Hex(256 - (Sum Mod 256)), Hex(256 - (Sum Mod 256))))
    Else
        CXCheckSum = "00"
    End If
End Function

Public Function CheckSum8(myMessage As String) As String
    CheckSum8 = Hex$(bin2dec(dec2bin(sumChr(myMessage))))
    If Len(CheckSum8) = 1 Then CheckSum8 = "0" & CheckSum8
End Function

Public Function sumChr(myMess As String) As Integer
Dim ctr As Integer
sumChr = 0
For ctr = 1 To Len(myMess)
    sumChr = sumChr + Asc(Mid(myMess, ctr, 1))
Next ctr
End Function

Public Function bin2dec(myBinString As String) As Long
Dim ctr As Long
Dim myArray As Long
Dim myDump As Long
bin2dec = 0
For ctr = Len(myBinString) To 1 Step -1
    myDump = Mid(myBinString, ctr, 1)
    If myDump = "1" Then myArray = 2 ^ (Len(myBinString) - ctr) Else myArray = 0
    bin2dec = bin2dec + myArray
Next ctr
End Function

Public Function dec2bin(mynum As Long) As String
Dim myDump As Long
Dim myCtr1 As Long
myCtr1 = mynum
dec2bin = ""
Do While myCtr1 > 0
     myDump = myCtr1 Mod 2
      If myDump = 1 Then
        myCtr1 = (myCtr1 - 1) / 2
    Else
        myCtr1 = myCtr1 / 2
     End If
    dec2bin = Trim(Str(myDump)) & Trim(dec2bin)
Loop
If Len(dec2bin) Mod 4 <> 0 Then
    dec2bin = String(4 - Len(dec2bin) Mod 4, "0") & dec2bin
End If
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
ASTMChecksum = Right(Hex$(Val(CheckSum) + 16), 2)
End Function

Public Function getUnit(UnitCode As String) As String
Select Case Val(UnitCode)
    Case 0: getUnit = "mg/dL"
    Case 1: getUnit = "mg/L"
    Case 2: getUnit = "g/dL"
    Case 3: getUnit = "g/L"
    Case 4: getUnit = "mmol/L"
    Case 5: getUnit = "umol/L"
    Case 6: getUnit = "mEq/L"
    Case 7: getUnit = "nKat/L"
    Case 8: getUnit = "uKat/L"
    Case 9: getUnit = "IU/L"
    Case 10: getUnit = "ug/mL"
    Case 11: getUnit = "ng/mL"
    Case 12: getUnit = "ug/dL"
    Case 13: getUnit = "ug/L"
    Case 14: getUnit = "nmol/L"
    Case 15: getUnit = "Ku.u"
    Case 16: getUnit = "U/L"
    Case 17: getUnit = "Other"
    Case 18: getUnit = "%"
    Case 19: getUnit = "mA"
    Case 20: getUnit = "mA/min"
    Case 21: getUnit = "IU/mL"
    Case 22: getUnit = "U/mL"
    Case 23: getUnit = "Rate"
    Case 24: getUnit = "ng/dL"
    Case 25: getUnit = "uIU/mL"
    Case 26: getUnit = "mIU/L"
    Case 27: getUnit = "KU/L"
    Case 28: getUnit = "nIU/dL"
    Case 29: getUnit = "mIU/L"
    Case 30: getUnit = "Positive"
    Case 31: getUnit = "Negative"
    Case 32: getUnit = "pg/mL"
    Case 33: getUnit = "pg/dL"
End Select
End Function

Public Function getTest(testCode As String)
Dim tempStr As String
tempStr = ""
Select Case testCode
    Case "01A": tempStr = "NA"
    Case "01B": tempStr = "K"
    Case "02A": tempStr = "CO2"
    Case "03E": tempStr = "CREm"
    Case "04A": tempStr = "CL"
    Case "05A": tempStr = "BUN"
    Case "05D": tempStr = "BUNm"
    Case "06A": tempStr = "GLU"
    Case "06D": tempStr = "GLUCm"
    Case "07B": tempStr = "M-TP"
    Case "07D": tempStr = "TPm"
    Case "08D": tempStr = "ALBm"
    Case "08E": tempStr = "PAB"
    Case "08M": tempStr = "MA"
    Case "09D": tempStr = "CALC"
    Case "10A": tempStr = "AMY"
    Case "11A": tempStr = "TBIL"
    Case "12A": tempStr = "DBIL"
    Case "14A": tempStr = "Hb"
    Case "14B": tempStr = "A1c"
    Case "24B": tempStr = "ApoB"
    
    Case "24C": tempStr = "ApoA"
    Case "30A": tempStr = "AST"
    Case "30B": tempStr = "ASD-"
    Case "31A": tempStr = "ALT"
    Case "31B": tempStr = "ALT-"
    Case "32A": tempStr = "CK"
    Case "32B": tempStr = "CK-"
    Case "33A": tempStr = "LD"
    Case "34A": tempStr = "LD-P"
    Case "35A": tempStr = "ALP"
    Case "36A": tempStr = "GGT"
    Case "40A": tempStr = "CKMB"
    Case "41A": tempStr = "URIC"
    Case "42B": tempStr = "TG"
    Case "42C": tempStr = "TG-B"
    Case "43D": tempStr = "PHOSm"
    Case "43E": tempStr = "PHS"
    Case "44A": tempStr = "CHOL"
    Case "46B": tempStr = "FE"
    Case "48A": tempStr = "MG"
    Case "50A": tempStr = "LIPA"
    Case "50B": tempStr = "LIWA"
    Case "51B": tempStr = "Ig-G"
    Case "52B": tempStr = "Ig-A"
    Case "53B": tempStr = "Ig-M"
    Case "54A": tempStr = "AMM"
    Case "55A": tempStr = "LAC"
    Case "56A": tempStr = "ETOH"
    Case "56B": tempStr = "ALC"
    Case "59A": tempStr = "CHE"
    Case "60A": tempStr = "LIP"
    Case "62A": tempStr = "DIG"
    Case "62B": tempStr = "DIGN"
    Case "63A": tempStr = "METQ"
    Case "64A": tempStr = "METD"
    Case "65A": tempStr = "PROX"
    Case "66A": tempStr = "PCP"
    Case "67C": tempStr = "PHE"
    Case "68C": tempStr = "PHY"
    Case "69C": tempStr = "THE"
    Case "70C": tempStr = "TOB"
    Case "71B": tempStr = "TRFN"
    Case "72C": tempStr = "GEN"
    Case "73A": tempStr = "UREA"
    Case "73D": tempStr = "UREAm"
    Case "79B": tempStr = "IBCT"
    Case "83A": tempStr = "HDLC"
    Case "83D": tempStr = "HDLD"
    Case "84A": tempStr = "AMPH"
    Case "85A": tempStr = "BARB"
    Case "86A": tempStr = "BENZ"
    Case "87A": tempStr = "COCM"
    Case "88A": tempStr = "THC"
    Case "88B": tempStr = "THC2"
    Case "88C": tempStr = "THC5"
    Case "98A": tempStr = "CRP"
    Case "90A": tempStr = "TU"
    Case "91A": tempStr = "T4"
    Case "92A": tempStr = "OP"
    Case "92B": tempStr = "OP2"
    Case "93B": tempStr = "ASO-"
    Case "93C": tempStr = "RF"
    Case "94A": tempStr = "SAL"
    Case "94M": tempStr = "ACTM"
    Case "95A": tempStr = "VPA"
    Case "98A": tempStr = "CAR"
    Case "99B": tempStr = "ICTER"
    Case "99C": tempStr = "LIPEM"
    Case "99D": tempStr = "HEMOL"
    Case "99E": tempStr = "CCWA"
    Case Else: tempStr = ""
End Select
If tempStr = "" Then
    getTest = testCode
Else
    tempStr = tempStr & "(" & testCode & ")"
    getTest = tempStr
End If
End Function

Public Function ProcLXSYS(mMessage As String) As String
Dim arrMsg() As String
Dim tempStr As String
If InStr(1, mMessage, "[") > 0 Then
    If Right(mMessage, 1) = Chr(10) Then
        Select Case mFlags(2, mMessage)
            Case "H"
'                AllMessage(portIndex) = ""
'                TMessage(portIndex) = Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2)
'                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
'                mMessage = ""
'                HasHeader(portIndex) = True
'                StrHostQuery(portIndex) = ""
            Case "R"
'                TMessage(portIndex) = Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2)
'                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
'                mMessage = ""
'                StrHostQuery(portIndex) = ""
            Case "RS"
'                TMessage(portIndex) = Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2)
'                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
'                mMessage = ""
'                StrHostQuery(portIndex) = ""
            Case "TU"
'                TMessage(portIndex) = Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2)
'                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
'                mMessage = ""
'                StrHostQuery(portIndex) = ""
            Case "T"
'                TMessage(portIndex) = Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2)
'                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
'                If HasHeader(portIndex) Then
'                    processData AllMessage(portIndex), portIndex
'                    If blnLogTrans Then
'                      LogComTrans "<DMS> " & AllMessage(portIndex), portIndex
'                    End If
'                End If
'                AllMessage(portIndex) = ""
'                TMessage(portIndex) = ""
'                mMessage = ""
'                HasHeader(portIndex) = False
'                StrHostQuery(portIndex) = ""
'                lblStatus.Caption = "Ready to receive data..."
            Case "HQ"
                If Len(Trim(SampleRequests)) = 0 And Len(mProcessHostQuery(MessageCollected)) > 0 Then
                    SampleRequests = mProcessHostQuery(MessageCollected)
                    mHasQuery = True
                Else
                    SampleRequests = SampleRequests & "|" & mProcessHostQuery(MessageCollected)
                    mHasQuery = True
                End If
                NewQrySampleID = mProcessHostQuery(MessageCollected)
'                StrHostQuery(portIndex) = MessageDef(portIndex).ProcessHostQuery(Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2))
'                If blnLogTrans Then
'                  LogComTrans "<DMS> " & mMessage, portIndex
'                End If
'                If Len(Trim(StrHostQuery(portIndex))) > 0 Then
'                    'myQueryRequests = myQueryRequests & GetAvailableRequests(StrHostQuery)
'                    If Len(myQueryRequests(portIndex)) = 0 Then
'                        myQueryRequests(portIndex) = GetAvailableRequests(StrHostQuery(portIndex), portIndex)
'                    Else
'                        myQueryRequests(portIndex) = myQueryRequests(portIndex) & "|" & GetAvailableRequests(StrHostQuery(portIndex), portIndex)
'                    End If
'                    myQueryRequests(portIndex) = Trim(Replace(myQueryRequests(portIndex), "||", "|"))
'                End If
'                AllMessage(portIndex) = ""
'                TMessage(portIndex) = ""
'                mMessage = ""
'                StrHostQuery(portIndex) = ""
'                HasHeader(portIndex) = False
            Case "HQS"
                tempStr = mGetProcessedRequestID(Mid(MessageCollected, InStr(1, MessageCollected, "["), InStr(1, MessageCollected, "]") + 2))
                If Len(tempStr) > 0 And InStr(1, tempStr, "|") > 0 Then
                    arrMsg = Split(tempStr, "|")
                    If UBound(arrMsg) > 3 Then
                        mProcessedSampleID = arrMsg(0)
                        mProcessedCassNum = arrMsg(2)
                        mProcessedCassPos = arrMsg(3)
                    End If
                End If
'                If Len(Trim(ArrayMessage_Idx(portIndex, 0))) > 0 Then
'                    If Len(MessageDef(portIndex).Flags(1, mMessage)) > 0 Then
'                        displayresults Trim(ArrayMessage_Idx(portIndex, 0)) & ": " & MessageDef(portIndex).Flags(1, mMessage)
'                    Else
'                        myConnection.Execute ("sp_RequestValues_Update '" & SetSampleNumber("1", Trim(ArrayMessage_Idx(portIndex, 0))) & "','2','" & UserID & "','" & HostIDArr(portIndex) & "',''")
'                        myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(portIndex) & "','" & SetSampleNumber("1", Trim(ArrayMessage_Idx(portIndex, 0))) & "','" & Trim(ArrayMessage_Idx(portIndex, 2)) & "','" & Trim(ArrayMessage_Idx(portIndex, 3)) & "','2','" & SetSampleNumber("2", Trim(ArrayMessage_Idx(portIndex, 0))) & "'"
'                    End If
'                    If Len(myQueryRequests(portIndex)) = 0 Then
'                    Else
'                    End If
'                    myQueryRequests(portIndex) = myQueryRequests(portIndex) & "|"
'                    myQueryRequests(portIndex) = Replace(myQueryRequests(portIndex), Trim(ArrayMessage_Idx(portIndex, 0) & "|"), "")
'                    If Left(myQueryRequests(portIndex), 1) = "|" Then myQueryRequests(portIndex) = Mid(myQueryRequests(portIndex), 2)
'                    If Right(myQueryRequests(portIndex), 1) = "|" Then myQueryRequests(portIndex) = Mid(myQueryRequests(portIndex), 1, Len(myQueryRequests(portIndex)) - 1)
'                    myQueryRequests(portIndex) = Trim(Replace(myQueryRequests(portIndex), "||", "|"))
'                    'If frmSearchResult2.Visible Then frmSearchResult2.RefreshSearchResult Blowfish.EncryptString(getSampleDetails(Trim(arrMsg(0)), getSectionID(SectionCode)), myKey, True)
'                    If isResultVisible Then RefreshSearchResultMain Trim(ArrayMessage_Idx(portIndex, 0))
'                    SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstID(portIndex) & "||" & Trim(ArrayMessage_Idx(portIndex, 0))
'                ElseIf Len(Trim(ArrayMessage_Idx(portIndex, 1))) > 0 And Len(Trim(ArrayMessage_Idx(portIndex, 0))) > 0 Then
'                    If CurrBatchCounter(portIndex) >= BatchCounter(portIndex) Then
'                        ReceiveMode(portIndex) = True
'                        SendMode(portIndex) = False
'                        waitEot(portIndex) = True
'                    Else
'                        waitEot(portIndex) = True
'                    End If
'                End If
'                AllMessage(portIndex) = ""
'                TMessage(portIndex) = ""
'                mMessage = ""
            Case "SPC"
'                TMessage(portIndex) = ""
'                mMessage = ""
'                HasHeader(portIndex) = False
'                StrHostQuery(portIndex) = ""
'                lblStatus.Caption = "Ready to receive data..."
            Case Else
'                TMessage(portIndex) = Mid(mMessage, InStr(1, mMessage, "["), InStr(1, mMessage, "]") + 2)
'                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
'                mMessage = ""
'                StrHostQuery(portIndex) = ""
        End Select
    End If
End If

End Function

Public Function mFlags(mTrans As Integer, mString As String) As String
Dim tempStr As String
Dim tempArrStr() As String
If mTrans = 1 Then 'Receipt Flaggings
    tempStr = mString
    tempStr = Replace(tempStr, "[", ",")
    tempStr = Replace(tempStr, "]", ",")
    tempArrStr = Split(mString, ",")
    Select Case Val(Trim(tempArrStr(3)))
        Case 0: mFlags = ""
        Case 1: mFlags = "Bad Message"
        Case 2: mFlags = "Busy"
        Case 3: mFlags = "Not Configured"
        Case 4: mFlags = "Non ORDAC"
        Case 5: mFlags = "Dilution Error"
        Case 6: mFlags = "Control not Configured"
        Case 7: mFlags = "Calibrator Rack Only"
        Case 8: mFlags = "Not Used"
        Case 9: mFlags = "LX20 Error"
        Case 10: mFlags = "Completed Sample"
        Case 11: mFlags = "Incompatible Fluid Type"
        Case 12: mFlags = "Incompatible Test Type"
        Case 13: mFlags = "Incompatible Patient Name"
        Case 14: mFlags = "Sample ID same as Control ID"
        Case 15: mFlags = "Rack Number too Large"
        Case Else: mFlags = "Unknown Sample Error"
    End Select
ElseIf mTrans = 2 Then 'Message Type
    tempStr = mString
    tempStr = Replace(tempStr, "[", ",")
    tempStr = Replace(tempStr, "]", ",")
    tempArrStr = Split(mString, ",")
    Select Case Trim(tempArrStr(1)) & Trim(tempArrStr(2))
        Case "80201": mFlags = "H"
        Case "80203": mFlags = "R"
        Case "80205": mFlags = "T"
        Case "80207": mFlags = "LCAL"
        Case "80209": mFlags = "MCAL"
        Case "80211": mFlags = "RS"
        Case "80213": mFlags = "TU"
        Case "80221": mFlags = "Reagent Pack Header"
        Case "80223": mFlags = "Result for calibration"
        Case "80225": mFlags = "Expanded result for Calibration"
        Case "80227": mFlags = "End of reagent pack"
        Case "80281": mFlags = "Expanded result"
        Case "80283": mFlags = "Expanded multipoint calibration result"
        Case "80106": mFlags = "HQ"
        Case "80102": mFlags = "HQS"
        Case Else: mFlags = "SPC"
    End Select
End If
End Function

Public Function mProcessHostQuery(myStr As String) As String
Dim arrTemp() As String
Dim tempStr As String
Dim ctr As Integer
Dim myStrNew As String
myStrNew = Replace(myStr, "[", "")
myStrNew = Replace(myStr, "]", ",")
tempStr = ""
If Len(Trim(myStrNew)) > 0 And InStr(1, myStrNew, ",") Then
    arrTemp = Split(myStrNew, ",")
    For ctr = 1 To 4
        If ctr = 1 Then
            If Len(Trim(Replace(arrTemp(ctr + 2), Chr(160), ""))) > 0 Then
                tempStr = tempStr & Trim(arrTemp(ctr + 2))
            End If
        Else
            If Len(Trim(Replace(arrTemp(ctr + 2), Chr(160), ""))) > 0 Then
                tempStr = tempStr & "|" & Trim(arrTemp(ctr + 2))
            End If
        End If
    Next ctr
End If
mProcessHostQuery = tempStr
End Function

Public Function mGetProcessedRequestID(myMessage As String) As String
Dim arrTemp() As String
Dim tempStr As String
Dim tempMsg As String
tempMsg = Replace(myMessage, "[", "")
tempMsg = Replace(tempMsg, "]", ",")
tempStr = "|"
If Len(tempMsg) > 0 And InStr(1, tempMsg, ",") Then
    arrTemp = Split(tempMsg, ",")
    tempStr = Trim(arrTemp(7)) & "|" & Trim(arrTemp(3)) & "|" & Trim(arrTemp(5)) & "|" & Trim(arrTemp(6)) & "|" & Trim(arrTemp(4))
End If
mGetProcessedRequestID = tempStr
End Function
