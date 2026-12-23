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

Public Enum mMode
    StandbyRcvMode = 0
    ReceiveMode = 1
    StandbySndMode = 2
    SendMode = 3
End Enum

Private Obj_Receiver As Object
Private Obj_Name As String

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

Private Sub Class_Initialize()
    TransMode = StandbyRcvMode
    SampleID = ""
    HasResultToProcess = False
    ResultRaw = ""
    SampleIdValues = ""
    QueryToSend = ""
    InstMessage = ""
    MTSCounter = 0
    MessageToSend = ""
End Sub

Public Function Segment_OBX(mess As String) As String
Dim OBX_msg As String
Dim strTemp As String
Dim StrDate As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrTemp3() As String
OBX_msg = ""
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

OBX_msg = Replace(mess, Chr(2), "")
OBX_msg = Replace(OBX_msg, Chr(3), "")
OBX_msg = Replace(OBX_msg, Chr(4), "")
OBX_msg = Replace(OBX_msg, Chr(5), "")
OBX_msg = Replace(OBX_msg, Chr(6), "")
OBX_msg = Replace(OBX_msg, Chr(10), "")

arrTemp = Split(Mid(OBX_msg, 2), Chr(13))
ctr2 = 1
For ctr = 0 To UBound(arrTemp)
    If Left(arrTemp(ctr), 1) = "R" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        arrTemp3 = Split(arrTemp2(2), "^")
        
        strTemp = strTemp & "OBX|"                                  'OBX
        strTemp = strTemp & ctr2 & "|"                            'Record No.
        strTemp = strTemp & "ST" & "|"                              'Label
        strTemp = strTemp & arrTemp3(3) & "|"                       'Test
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & arrTemp2(3) & "|"                       'Test Result
        strTemp = strTemp & arrTemp2(4) & "|"                       'Unit
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & arrTemp2(6) & "|"                       'Result Flag
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & "|"                                     'Reserve
        strTemp = strTemp & IIf(Len(arrTemp2(12)) = 12, arrTemp2(12) & "00", arrTemp2(12)) & "|"                     'Result Date
        strTemp = strTemp & InstrumentID & "|"                       'Instrument ID
        strTemp = strTemp & vbCr
        ctr2 = ctr2 + 1
    End If
Next

On Error GoTo errFound

    If Len(Trim(strTemp)) > 0 Then Segment_OBX = strTemp Else Segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        Segment_OBX = "ERRCONV"
    End If
End Function

Public Function Segment_OBI(mess As String) As String
Dim OBI_msg As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
Dim strTemp As String
Dim strDOB As String
Dim strSex As String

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
    
OBI_msg = Replace(mess, Chr(2), "")
OBI_msg = Replace(OBI_msg, Chr(3), "")
OBI_msg = Replace(OBI_msg, Chr(4), "")
OBI_msg = Replace(OBI_msg, Chr(5), "")
OBI_msg = Replace(OBI_msg, Chr(6), "")
OBI_msg = Replace(OBI_msg, Chr(10), "")

arrTemp = Split(Mid(OBI_msg, 2), Chr(13))

On Error GoTo errFound
strTemp = ""

For ctr = 0 To UBound(arrTemp)
    arrTemp2 = Split(arrTemp(ctr), "|")
    
    If Left(arrTemp(ctr), 1) = "H" Then
        strTemp = "ORI|"                                             'ORI
        strTemp = strTemp & InstrumentID & "|"                       'Instrument ID
    ElseIf Left(arrTemp(ctr), 1) = "P" Then
        
        'Name / Patient ID''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        If Len(arrTemp2(5)) = 0 Then
            strTemp = strTemp & "<REPLACESAMPLEID>|"
        Else
            strTemp = strTemp & arrTemp2(5) & "|"
        End If
        ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        strDOB = arrTemp2(7)
        strSex = arrTemp2(8)
    ElseIf Left(arrTemp(ctr), 1) = "O" Then
        strTemp = Replace(strTemp, "<REPLACESAMPLEID>", arrTemp2(2))
        strTemp = strTemp & arrTemp2(2) & "|"                       'Sample ID Number
        strTemp = strTemp & "" & "|"                                'Rack Number
        strTemp = strTemp & "" & "|"                                'Tube Position
        strTemp = strTemp & "" & "|"                                'Sequence Number
        strTemp = strTemp & "" & "|"                                'Patient ID
        strTemp = strTemp & "" & strDOB & "|"                       'Birthdate
        strTemp = strTemp & "" & "|"                                'Room
        strTemp = strTemp & "" & "|"                                'Age
        strTemp = strTemp & "" & strSex & "|"                       'Sex
        strTemp = strTemp & "" & arrTemp2(15) & "|"                 'Specimen
        strTemp = strTemp & "" & "|"                                'Reserve 6 - definitive
        strTemp = strTemp & "" & arrTemp2(16) & "|"                 'Doctor
        strTemp = strTemp & "" & "|"                                'Civil Status
        strTemp = strTemp & "" & "|"                                'Reserve 9
        strTemp = strTemp & "|"                                     'Reserve 10
        strTemp = strTemp & ""                                      'Reserve 11
    End If
Next

Segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        Segment_OBI = "ERRCONV"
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
Dim tempStr As String
If Segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempStr = ""
    arrOBX = Split(Segment_OBX(message), "<SP>")
    arrOBI = Split(Segment_OBI(message), vbCrLf)
    ctrOBX = UBound(arrOBX)
    ctrOBI = UBound(arrOBI)
    If ctrOBX = ctrOBI Then
        If ctrOBX > 0 Then
            For ctr = 0 To ctrOBX
                msgHL7format = arrOBX(ctr)
                OtherInfo = Split(arrOBI(ctr), "|")
                tempStr = tempStr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next ctr
        Else
            msgHL7format = Segment_OBX(message)
            OtherInfo = Split(Segment_OBI(message), "|")
            tempStr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempStr
End If
End Function

Public Sub ShowSettings()
    frmSettings.Show 1
End Sub

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempStr As String
Dim arrValues() As String
Dim arrValues2() As String
Dim arrPatient() As String
Dim ctr As Integer
Dim ctrPat As Integer
Dim mdate As String
Dim mName As String
Dim mDOB As String
Dim mSex As String
Dim mExam As String
Dim mSampleID As String
Dim mReqDR As String
Dim msgCounter As Integer
arrPatient = Split(myMessage, "<SP>")
tempStr = ""
msgCounter = 1
mdate = Format(Now, "yyyyMMddHHmmss")
For ctrPat = 0 To UBound(arrPatient)
    If Left(arrPatient(ctrPat), 8) = "NORECORD" Then
        If Len(tempStr) = 0 Then
            'HEADER + STX
            tempStr = Chr(2) & msgCounter & "H|\^&" & vbCr
        Else
            'HEADER + STX
            tempStr = tempStr & Chr(2) & msgCounter & "H|\^&" & vbCr
        End If
        'TERMINATOR/TRAILER + ETX
        tempStr = tempStr & "L|1|I" & vbCr & Chr(3)
        'ADD CHECKSUM and <CR><LF>
        tempStr = tempStr & CheckSumSignificant(tempStr) & vbCrLf
        If msgCounter >= 7 Then
            msgCounter = 0
        Else
            msgCounter = msgCounter + 1
        End If
    Else
        arrValues = Split(arrPatient(ctrPat), vbCrLf)
        mExam = ""
        If Len(Trim(arrPatient(ctrPat))) > 0 Then
            For ctr = 0 To UBound(arrValues)
                If Len(Trim(arrValues(ctr))) > 0 Then
                    arrValues2 = Split(arrValues(ctr), "|")
                    If ctr = 0 Then
                        mName = arrValues2(27) & " " & arrValues2(26)
                        mName = Left(mName, 20)
                        mSex = Left(arrValues2(24), 1)
                        mSampleID = arrValues2(1)
                        If Len(Trim(arrValues2(25))) > 0 And IsDate(arrValues2(25)) Then
                            mDOB = Format(arrValues2(25), "yyyyMMdd")
                        End If
                    End If
                    If Trim(arrValues2(5) & "") = "0" Or Trim(arrValues2(5) & "") = "1" Then
                        If Len(Trim(mExam)) = 0 Then
                            mExam = "^^^" & arrValues2(4)
                        Else
                            mExam = mExam & "\^^^" & arrValues2(4)
                        End If
                    End If
                End If
            Next ctr
            If Len(mExam) > 0 Then
                'HEADER + STX
                tempStr = tempStr & Chr(2) & msgCounter & "H|\^&|||LMS|||||||P|LIS2-A|" & mdate & vbCr
                'PATIENT
                tempStr = tempStr & "P|1||||" & mName & "||" & mDOB & "|" & mSex & vbCr
                'ORDER
                tempStr = tempStr & "O|1|" & mSampleID & "||" & mExam & "|R||||||||||||||||||||O" & vbCr
                'TERMINATOR/TRAILER + ETX
                tempStr = tempStr & "L|1" & vbCr + Chr(3)
                'ADD CHECKSUM and <CR><LF>
                tempStr = tempStr & CheckSumSignificant(tempStr) & vbCrLf
            Else
                 If Len(tempStr) = 0 Then
                    'HEADER + STX
                    tempStr = Chr(2) & msgCounter & "H|\^&" & vbCr
                Else
                    'HEADER + STX
                    tempStr = tempStr & Chr(2) & msgCounter & "H|\^&" & vbCr
                End If
                'TERMINATOR/TRAILER + ETX
                tempStr = tempStr & "L|1|I" & vbCr & Chr(3)
                'ADD CHECKSUM and <CR><LF>
                tempStr = tempStr & CheckSumSignificant(tempStr) & vbCrLf
            End If
            If msgCounter >= 7 Then
                msgCounter = 0
            Else
                msgCounter = msgCounter + 1
            End If
        Else
            'HEADER
            tempStr = "1H|\^&" & vbCr
            'TERMINATOR/TRAILER
            tempStr = tempStr & "L|1|I" & vbCr
            'ADD STX and ETX
            tempStr = Chr(2) & tempStr & Chr(3)
            'ADD CHECKSUM and <CR><LF>
            tempStr = tempStr & CheckSumSignificant(tempStr) & vbCrLf
        End If
    End If
Next ctrPat
If Len(tempStr) > 0 Then
    'Format <Sample ID>|<Rack Number>|<Tube Position>
    mProcessedSampleID = mSampleID & "|0|0"
End If
ProcessRequest = tempStr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim arrStr() As String
Dim arrStr2() As String
Dim arrStr3() As String
Dim tempStr As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim tempSampleID As String
Dim HasDuplicate As Boolean
tempStr = Mid(AllMessage, 1, InStr(1, AllMessage, Chr(3)) - 1)
tempStr = Mid(tempStr, InStr(1, tempStr, Chr(2)) + 1)
arrStr = Split(AllMessage, vbCr)
For ctr = 0 To UBound(arrStr)
    If Left(arrStr(ctr), 1) = "Q" Then
        arrStr2 = Split(arrStr(ctr), "|")
        If InStr(1, arrStr2(2), "^") > 0 Then
            arrStr3 = Split(arrStr2(2), "^")
            If Len(Trim(SampleID)) = 0 Then
                SampleID = arrStr3(1)
            Else
                SampleID = SampleID & "|" & arrStr3(1)
            End If
        End If
    End If
Next ctr
'Cleanup for Duplicate SampleID
tempSampleID = ""
HasDuplicate = False
arrStr = Split(SampleID, "|")
For ctr = 0 To UBound(arrStr)
    For ctr2 = ctr To UBound(arrStr)
        If ctr <> ctr2 Then
            If arrStr(ctr) = arrStr(ctr2) Then
                HasDuplicate = True
            End If
        End If
    Next ctr2
    If Not HasDuplicate Then
        If Len(Trim(tempSampleID)) = 0 Then
            tempSampleID = arrStr(ctr)
        Else
            tempSampleID = tempSampleID & "|" & arrStr(ctr)
        End If
    Else
        HasDuplicate = False
    End If
Next ctr
SampleID = tempSampleID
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
Dim tempVal As String
Dim arrMess() As String
Dim ctr  As Integer
tempVal = "U"
mString = Mid(mMsg, 1, InStr(1, mMsg, Chr(3)) - 1)
mString = Mid(mString, InStr(1, mString, Chr(2)) + 1)
If mTrans = 1 Then
ElseIf mTrans = 2 Then
    mString = Mid(mString, 2)
    arrMess = Split(mString, vbCr)
    ctr = 0
    For ctr = 0 To UBound(arrMess)
        Select Case Left(arrMess(ctr), 1)
            Case "R"
                tempVal = "R"
                Exit For
            Case "Q"
                tempVal = "Q"
                Exit For
        End Select
    Next ctr
End If
Flags = tempVal
End Function

Public Function HandleInput(mess As String) As String
InstMessage = InstMessage + mess
If InStr(1, InstMessage, Chr(5)) > 0 And InStr(1, InstMessage, Chr(4)) > 0 Then
    Select Case Me.Flags(2, InstMessage)
        Case "R"
            mReply = Chr(6)
            ResultRaw = InstMessage
            InstMessage = ""
            HasResultToProcess = True
            TransMode = ReceiveMode
        Case "Q"
'            mReply = Chr(6)
            ProcessHostQuery InstMessage 'Retrieve SampleID
            InstMessage = ""
            TransMode = StandbyRcvMode
    End Select
Else
    If TransMode = ReceiveMode Then
        Select Case Right(mess, 1)
            Case Chr(5)
                mReply = Chr(6)
'                TransMode = ReceiveMode
            Case Chr(4)
'                If Len(Trim(SampleID)) > 0 Then
'                    mReply = Chr(5)
'                End If
                TransMode = StandbyRcvMode
            Case Chr(10)
                mReply = Chr(6)
'                TransMode = ReceiveMode
        End Select
    ElseIf TransMode = SendMode Then
        Select Case Right(mess, 1)
            Case Chr(6)
                If Len(Trim(SampleID)) > 0 Then
                    MTSCounter = 1
                    MessageToSend = Me.ProcessRequest(SampleIdValues)
                    SampleIdValues = ""
                    SampleID = ""
                End If
                If MTSCounter >= 1 And InStr(MTSCounter, MessageToSend, vbLf) > 0 Then
                    mReply = Mid(MessageToSend, MTSCounter, InStr(MTSCounter, MessageToSend, vbLf))
                    MTSCounter = InStr(MTSCounter, MessageToSend, vbLf) + 1
'                    If InStr(MTSCounter, MessageToSend, vbLf) = 0 Then
'                        MTSCounter = 0
'                    End If
                Else
                    mReply = Chr(4)
                    TransMode = StandbySndMode
                End If
'                If Len(Trim(SampleID)) > 0 Then
'                    mReply = Me.ProcessRequest(SampleIdValues)
'                    SampleIdValues = ""
'                    SampleID = ""
'                Else
'                    mReply = Chr(4)
'                    TransMode = StandbySndMode
'                End If
            Case Chr(21)
                TransMode = StandbySndMode
            Case Chr(5)
                mReply = Chr(6)
                TransMode = ReceiveMode
            Case Chr(4)
'                Debug.Print ""
        End Select
    ElseIf TransMode = StandbyRcvMode Then
        Select Case Right(mess, 1)
            Case Chr(5)
                mReply = Chr(6)
                TransMode = ReceiveMode
            Case Chr(6)
                Debug.Print ""
        End Select
    ElseIf TransMode = StandbySndMode Then
        Select Case Right(mess, 1)
            Case Chr(5)
                mReply = Chr(6)
                TransMode = ReceiveMode
            Case Chr(6)
                Debug.Print ""
        End Select
    End If
End If
End Function

Public Function RawData(Optional Clear As Boolean = True) As String
    RawData = ResultRaw
    If Clear Then
        ResultRaw = ""
        HasResultToProcess = False
    End If
End Function

Public Property Get HasQuery() As Boolean
    If Len(Trim(SampleID)) > 0 Then
        HasQuery = True
    Else
        HasQuery = False
    End If
End Property

Public Property Get HasResult() As Boolean
    HasResult = HasResultToProcess
End Property

Public Property Let SetSampleIDValues(mNewValues As String)
    SampleIdValues = mNewValues
End Property

Public Property Get ProcessedSampleID() As String
    ProcessedSampleID = mProcessedSampleID
    mProcessedSampleID = ""
End Property

Public Property Get HasReply() As Boolean
    If Len(Trim(mReply)) > 0 Then
        HasReply = True
    Else
        HasReply = False
    End If
End Property

Public Property Get Reply() As String
    Reply = mReply
    mReply = ""
End Property

Public Property Get Mode() As mMode
    Mode = TransMode
End Property

Public Property Get InitSend() As String
    If Len(Trim(SampleID)) > 0 Then
        InitSend = Chr(5)
        TransMode = SendMode
    Else
        InitSend = ""
        TransMode = StandbySndMode
    End If
End Property

Public Property Get StopCodes() As String
    StopCodes = Chr(3) & Chr(4) & Chr(5) & Chr(6) & Chr(10) & Chr(21) & Chr(23)
End Property

Public Property Get SampleIDToProcess() As String
    SampleIDToProcess = SampleID
End Property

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

Public Property Let ToUpload(ByVal vNewValue As String)
Dim ToSend As String
    ToSend = vNewValue
    If Len(SampleID) > 0 Then
        SampleID = SampleID & "|" & GetSampleID(ToSend)
    Else
        SampleID = GetSampleID(ToSend)
    End If
End Property

Private Function GetSampleID(mess As String) As String
Dim tempStr As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim tempSampleID As String
Dim ctr As Integer
tempStr = ""
If Left(mess, 1) = Chr(2) Then
    tempStr = Mid(mess, 3)
Else
    tempStr = mess
End If
tempStr = Replace(tempStr, Chr(2), "")
tempStr = Replace(tempStr, Chr(3), "")
If InStr(1, tempStr, vbCr) > 0 Then
    arrTemp = Split(tempStr, vbCr)
    For ctr = 0 To UBound(arrTemp)
        If InStr(1, arrTemp(ctr), "|") > 0 Then
            arrTemp2 = Split(arrTemp(ctr), "|")
            Select Case arrTemp2(0)
                Case "O"
                    If Len(Trim(arrTemp2(2))) > 0 Then
                        If Len(tempSampleID) > 0 Then
                            tempSampleID = tempSampleID & "|" & arrTemp2(2)
                        Else
                            tempSampleID = arrTemp2(2)
                        End If
                    End If
            End Select
        End If
    Next ctr
End If
GetSampleID = tempSampleID
End Function
