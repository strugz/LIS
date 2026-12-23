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
Dim xsample As String
Dim tmpxMsg As String
Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim StrDate As String
Dim ctr As Integer
Dim strEndString As String
Dim arrTemp As Variant
Dim ResPos As Integer
Dim ExamName As String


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

If Val(GetSetting("Lab-I", "Host_Cap2Flex", "ResultValueSet", 0)) = 0 Then
    ResPos = 368
Else
    ResPos = 388
End If


    If InStr(1, mess, Chr(2)) > 0 Then
        StrDate = Mid$(mess, InStr(1, mess, Chr(2)) + 258, 8)
        If Not IsDate(StrDate) Then StrDate = CStr(Now)
    Else
        StrDate = CStr(Now)
    End If
    StrDate = Format(StrDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCrLf
    strTemp = ""
    arrTemp = Split(Exams, ",")
'    For ctr = 0 To UBound(arrTemp) - 1
'        If Mid$(mess, 2, 1) = arrTemp(ctr) Then
'            'strTemp = strTemp & "OBX|" & ctr & "|ST|" & Replace(arrTemp(ctr), "@", "Hba1c") & "||" & Trim(Mid$(mess, ResPos, 5)) & "|" & Trim(Mid$(mess, 97, 8)) & "||" & Trim(Mid$(mess, 554, 230)) & strEndString
'            strTemp = strTemp & "OBX|" & ctr & "|ST|" & Replace(arrTemp(ctr), "@", "Hba1c") & "||" & Trim(Mid$(mess, ResPos, 5)) & "|" & "%" & "||" & Trim(Mid$(mess, 554, 230)) & strEndString
'
'        End If
'    Next ctr
    Dim iExam As Integer, iResult As Integer
    iExam = 267 + InStr(1, mess, Chr(2))
    iResult = 367 + InStr(1, mess, Chr(2))
    Do While iExam < 368
        If Trim(Mid$(mess, iExam, 10)) <> "" Then
            strTemp = strTemp & "OBX|" & ctr & "|ST|" & Trim(UCase(Replace(Mid$(mess, iExam, 10), " ", ""))) & "||" & Trim(Mid$(mess, iResult, 5)) & "|" & "%" & "||" & Trim(Mid$(mess, 554, 230)) & strEndString
        End If
        iExam = iExam + 10
        iResult = iResult + 5
    Loop
    If Len(Trim(strTemp)) > 0 Then segment_OBX = strTemp Else segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim ctr As Integer
Dim strTemp As String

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
On Error GoTo errFound
strTemp = ""
strTemp = "ORI|" & InstrumentID & "|" 'Instrument ID
strTemp = strTemp & Trim(Mid$(mess, 22, 30)) & "|" 'Name / Patient ID
strTemp = strTemp & Trim(Mid$(mess, 7, 15)) & "|" 'Sample ID Number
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
    QueryMode = mQueryMode
End Property

Public Property Get ACK(Optional Incoming As String = "") As String
If Incoming = "" Or Incoming = Chr(3) Then
    ACK = Chr(2) & Chr(6) & Chr(3)
Else
    ACK = ""
End If
End Property

Public Property Get EOT()
    EOT = Chr(2) & Chr(4) & Chr(3)
End Property

Public Property Get NACK()
    NACK = Chr(2) & Chr(4) & Chr(3)
End Property


Private Sub Class_Initialize()
    mInstrumentID = GetSetting("Lab-I", "Host_Cap2Flex", "InstrumentID", "CAP2FLEX")
End Sub

Public Sub showSettings()
    frmSettings.Show 1
End Sub

'---------------------------------------------------------------Add-----------------------------------------------------------------------------


Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempstr As String
Dim tempstr2 As String
Dim ctr As Integer

Dim msgArr() As String
Dim myArr() As String
'myMessage = tmpxMsg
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

If Len(Trim(myMessage)) > 0 Then
        msgArr = Split(myMessage, vbCrLf)
        
        For ctr = 0 To UBound(msgArr)
            If Len(msgArr(ctr)) > 0 Then
                myArr = Split(msgArr(ctr), "|")
                    tempstr = Chr(2) & Chr(6) & Chr(3) 'STXACKETX
                    tempstr = tempstr & Chr(2) & Filler(myArr(4), 1) & Filler(Mid$(myArr(1), 7), 4) & Filler(myArr(1), 15)  'STX|CODE|SN
                    tempstr = tempstr & Filler(myArr(23), 30) & Filler(Format(myArr(25), "ddmmyyyy"), 8) & Filler(myArr(24), 1) 'PID|PN|SEX
                    tempstr = tempstr & Filler(myArr(11), 3, "R") & Filler("", 20) & Filler(Format("09/15/2015", "ddmmyyyy"), 8) 'AGE|DEP|SD
                    tempstr = tempstr & Filler("", 5) & Filler("", 30) & Filler("", 30) 'CON|F1|F2
                    tempstr = tempstr & Filler("", 30) & Filler("", 30) & Filler("", 30) & Chr(3) 'F3|F4|F5|ETX
            End If
        Next
Else
         tempstr = Chr(2) & Chr(4) & Chr(3)
End If
ProcessRequest = tempstr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim rtrnSampleID As String
rtrnSampleID = ""
rtrnSampleID = Mid$(AllMessage, InStr(1, AllMessage, Chr(2)) + 2, 11)
rtrnSampleID = Replace(rtrnSampleID, vbCr, "")
rtrnSampleID = Replace(rtrnSampleID, vbLf, "")
ProcessHostQuery = Trim(rtrnSampleID)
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

Public Function Flags(mTrans As Integer, mMsg As String) As String
Dim mCntString As Integer
Dim mString As String


mCntString = Len(mMsg)

If mTrans = 1 Then
ElseIf mTrans = 2 Then
    Select Case mCntString
        Case 18: Flags = "Q"
        Case Is > 700: Flags = "R"
        Case Else: Flags = ""
    End Select
'Debug.Print Flags
End If
End Function

Public Function Filler(strMsg As String, ChrLen As Integer, Optional Align As String)
Dim rtnStrMsg As String
rtnStrMsg = Trim(Left(strMsg, ChrLen))
If Align = "" Then
    rtnStrMsg = rtnStrMsg & String(ChrLen - Len(rtnStrMsg), " ")
ElseIf Align = "R" Then
    rtnStrMsg = String(ChrLen - Len(rtnStrMsg), "0") & rtnStrMsg
End If
Filler = rtnStrMsg
End Function

Public Function Check(SampleId)

Dim strEmpFileName As String
Dim strdata As String
tmpxMsg = ""
strEmpFileName = App.Path & "\" & SampleId & ".DAT"

Open strEmpFileName For Input As #1
strdata = Input(LOF(1), #1) & "|"
  Close #1
  tmpxMsg = strdata
End Function
