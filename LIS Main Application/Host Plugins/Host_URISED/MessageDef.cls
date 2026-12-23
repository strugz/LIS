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

Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim ctr3 As Integer
Dim StrDate As String
Dim blnAutoTransResult As Boolean
Dim blnSRUseAllRes As Boolean
Dim blnSRResult1 As Boolean
Dim blnSRResult2 As Boolean
Dim blnSRResult3 As Boolean
Dim blnSRResult4 As Boolean
Dim blnCRUseAllRes As Boolean
Dim blnCRResult1 As Boolean
Dim blnCRResult2 As Boolean
Dim blnCRResult3 As Boolean
    '''''''''''''''''''''''''''''''''''''
    'Field(00)=ORX
    'Field(01)=Record No.
    'Field(02)=Label
    'Field(03)=Test
    'Field(04)=
    'Field(05)=Test Result
    'Field(06)=
    'Field(07)=
    'Field(08)=
    'Field(09)=
    'Field(10)=
    'Field(11)=
    'Field(12)=
    'Field(13)=
    'Field(14)=Result Date
    'Field(15)=Instrument ID
    '''''''''''''''''''''''''''''''''''''
On Error GoTo errFound

blnAutoTransResult = GetSetting(App.Title, "Settings", "AutoTransResult", "1")
arrTemp = Split(mess, vbLf)
ctr3 = 0
blnSRUseAllRes = GetSetting(App.Title, "Settings", "SRAllResult", "1")
If Not blnSRUseAllRes Then
    blnSRResult1 = GetSetting(App.Title, "Settings", "SRResult1", "0")
    blnSRResult2 = GetSetting(App.Title, "Settings", "SRResult2", "1")
    blnSRResult3 = GetSetting(App.Title, "Settings", "SRResult3", "1")
    blnSRResult4 = GetSetting(App.Title, "Settings", "SRResult4", "0")
End If

blnCRUseAllRes = GetSetting(App.Title, "Settings", "CRAllResult", "1")
If Not blnCRUseAllRes Then
    blnCRResult1 = GetSetting(App.Title, "Settings", "CRResult1", "1")
    blnCRResult2 = GetSetting(App.Title, "Settings", "CRResult2", "1")
    blnCRResult3 = GetSetting(App.Title, "Settings", "CRResult3", "1")
End If


For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 2, 2) = "S2" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Len(Trim(arrTemp2(9))) > 0 Then StrDate = Format(arrTemp2(9), "YYYYMMdd")
        If Len(Trim(arrTemp2(10))) > 0 Then StrDate = StrDate & Format(arrTemp2(10), "HHmmss")
        For ctr2 = 25 To UBound(arrTemp2)
            If Len(Trim(arrTemp2(ctr2))) > 0 Then
                ctr3 = ctr3 + 1
                arrtemp3 = Split(arrTemp2(ctr2), "^")
                If UBound(arrtemp3) > 0 Then
                    If Not UnusedTest(arrtemp3(0)) Then
                        If blnSRUseAllRes Then
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "1||" & arrtemp3(1) & "|" & arrtemp3(2) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "2||" & arrtemp3(3) & "|" & arrtemp3(4) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "3||" & arrtemp3(5) & "|" & arrtemp3(6) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "4||" & arrtemp3(7) & "|" & arrtemp3(8) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                        Else
                            If blnSRResult1 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "1||" & arrtemp3(1) & "|" & arrtemp3(2) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnSRResult2 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "2||" & arrtemp3(3) & "|" & arrtemp3(4) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnSRResult3 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "3||" & arrtemp3(5) & "|" & arrtemp3(6) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnSRResult4 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "4||" & arrtemp3(7) & "|" & arrtemp3(8) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                        End If
                    End If
                End If
            End If
        Next ctr2
    ElseIf Mid(arrTemp(ctr), 2, 2) = "CH" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Len(Trim(arrTemp2(8))) > 0 Then StrDate = Format(arrTemp2(8), "YYYYMMdd")
        If Len(Trim(arrTemp2(9))) > 0 Then StrDate = StrDate & Format(arrTemp2(9), "HHmmss")
        For ctr2 = 20 To UBound(arrTemp2)
            If Len(Trim(arrTemp2(ctr2))) > 0 Then
                ctr3 = ctr3 + 1
                arrtemp3 = Split(arrTemp2(ctr2), "^")
                If UBound(arrtemp3) > 0 Then
                    If blnCRUseAllRes Then
                        If blnAutoTransResult Then
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "1||" & TranslateResult(arrtemp3(1)) & "|" & arrtemp3(2) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "2||" & TranslateResult(arrtemp3(3)) & "|" & arrtemp3(4) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "3||" & TranslateResult(arrtemp3(5)) & "|" & arrtemp3(6) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                        Else
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "1||" & arrtemp3(1) & "|" & arrtemp3(2) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "2||" & arrtemp3(3) & "|" & arrtemp3(4) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "3||" & arrtemp3(5) & "|" & arrtemp3(6) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                        End If
                    Else
                        If blnAutoTransResult Then
                            If blnCRResult1 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "1||" & TranslateResult(arrtemp3(1)) & "|" & arrtemp3(2) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnCRResult2 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "2||" & TranslateResult(arrtemp3(3)) & "|" & arrtemp3(4) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnCRResult3 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "3||" & TranslateResult(arrtemp3(5)) & "|" & arrtemp3(6) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                        Else
                            If blnCRResult1 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "1||" & arrtemp3(1) & "|" & arrtemp3(2) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnCRResult2 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "2||" & arrtemp3(3) & "|" & arrtemp3(4) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                            If blnCRResult3 Then strTemp = strTemp & "OBX|" & ctr3 & "|ST|" & arrtemp3(0) & "3||" & arrtemp3(5) & "|" & arrtemp3(6) & "||||||||" & StrDate & "|" & InstrumentID & vbCr & vbLf
                        End If
                    End If
                End If
            End If
        Next ctr2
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
Dim strTemp As String
Dim strHeader As String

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
arrTemp = Split(Mid(mess, 1, InStr(1, mess, vbLf)), "|")
strHeader = "ORI|" & InstrumentID & "|"

If Mid(mess, 2, 2) = "S2" Then
    strTemp = strTemp & strHeader
    strTemp = strTemp & Trim(arrTemp(5)) & "|"
    strTemp = strTemp & Trim(arrTemp(3)) & "|"
    strTemp = strTemp & Trim(arrTemp(6)) & "|"
    strTemp = strTemp & Trim(arrTemp(7)) & "|||||||||||||"
ElseIf Mid(mess, 2, 2) = "CH" Then
    strTemp = strTemp & strHeader
    strTemp = strTemp & Replace(Trim(arrTemp(14)), "^", "") & "|"
    strTemp = strTemp & Trim(arrTemp(3)) & "|"
    strTemp = strTemp & Trim(arrTemp(5)) & "|"
    strTemp = strTemp & Trim(arrTemp(6)) & "|||||||||||||"
End If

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
Dim msgArr() As String
Dim TestRequested As String
Dim AnalyzerID As String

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
'Field(25)-PDOB|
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
AnalyzerID = GetSetting(App.Title, "Settings", "AnalyzerID", "URS")
If Len(Trim(myMessage)) > 0 Then
    msgArr = Split(myMessage, "|")
    If GetSetting(App.Title, "Settings", "SendENQ", "0") = "1" Then
        tempstr = "E|" & AnalyzerID
        tempstr2 = Chr(2) & tempstr & Chr(3) & ASTMChecksum(tempstr) & vbCr & vbLf
    End If
    TestRequested = Left(msgArr(4), 1) & "^" & Right(msgArr(4), 1)
    tempstr = "W|" & AnalyzerID & "|" & msgArr(1) & "^" & Mid(msgArr(23), 1, 30) & "^^" & TestRequested
    tempstr2 = tempstr2 & Chr(2) & tempstr & Chr(3) & ASTMChecksum(tempstr) & vbCr & vbLf
    If GetSetting(App.Title, "Settings", "SendCL", "0") = "1" Then
        tempstr = "CL|" & AnalyzerID
        tempstr2 = tempstr2 & Chr(2) & tempstr & Chr(3) & ASTMChecksum(tempstr) & vbCr & vbLf
    End If
End If
ProcessRequest = tempstr2
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim ArryQ() As String
rtrnSampleID = ""
tempAllMessage = AllMessage

Do While Len(tempAllMessage) > 0
    If Mid(tempAllMessage, InStr(1, tempAllMessage, Chr(2)) + 2, 1) = "Q" Then
        ArryQ = Split(Mid(tempAllMessage, 1, InStr(1, tempAllMessage, Chr(10))), "|")
        rtrnSampleID = IIf(Len(Trim(rtrnSampleID)) = 0, Mid(ArryQ(2), InStr(1, ArryQ(2), "!") + 1), rtrnSampleID & "|" & Mid(ArryQ(2), InStr(1, ArryQ(2), "!") + 1))
        tempAllMessage = Mid(tempAllMessage, InStr(1, tempAllMessage, Chr(10)) + 1)
        'Debug.Print tempAllMessage
    ElseIf Mid(tempAllMessage, InStr(1, tempAllMessage, Chr(2)) + 2, 1) = "L" Then
        tempAllMessage = ""
        'Debug.Print tempAllMessage
    Else
        tempAllMessage = Mid(tempAllMessage, InStr(1, tempAllMessage, Chr(10)) + 1)
        'Debug.Print tempAllMessage
    End If
Loop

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
ASTMChecksum = Right(Hex$(Val(CheckSum) + 3), 2)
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

Public Function CompaireBarcode(message1 As String, message2 As String) As String
    Dim myArry() As String
    Dim Barcode1 As String
    Dim Barcode2 As String
    Dim rCompaire As String
    
    myArry = Split(message1, "|")
    Barcode1 = myArry(3)
    myArry = Split(message2, "|")
    Barcode2 = myArry(3)
    
    If Trim(Barcode1) = Trim(Barcode2) Then
        rCompaire = "1"
    Else
        rCompaire = "2"
    End If
    
    CompaireBarcode = rCompaire
End Function

Public Sub showSettings()
    frmSettings.Show 1
End Sub

