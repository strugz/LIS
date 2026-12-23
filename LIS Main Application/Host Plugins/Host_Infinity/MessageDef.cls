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
Dim ArrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim arrtemp4() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim TempResult As String
Dim tempFlag As String
Dim myMessage As String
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
myMessage = mess
myMessage = Replace(myMessage, vbLf, "")
ctr2 = 0
strTemp = ""
ArrTemp = Split(myMessage, vbCr)
    For ctr = 0 To UBound(ArrTemp)
        arrTemp2 = Split(ArrTemp(ctr), "|")
        If Mid(ArrTemp(ctr), 1, 3) = "ORC" Then
            StrDate = Mid(arrTemp2(9), 1, 14)
        ElseIf Mid(ArrTemp(ctr), 1, 3) = "OBX" Then
            ctr2 = ctr2 + 1
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp2(3) & "||" & arrTemp2(5) & "|" & _
                IIf(Left(arrTemp2(6), 1) = "^", Mid(arrTemp2(6), 2), arrTemp2(6)) & "||||||||" & StrDate & "|" & InstrumentID & "" & vbCr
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
    Dim ArrTemp() As String
    Dim arrTemp2() As String
    Dim arrtemp3() As String
    Dim strTemp As String
    Dim PName As String
    Dim PID As String
    Dim PDob As String
    Dim PAge As String
    Dim PSex As String
    Dim RComments As String
    Dim ctr As Integer
    Dim myMess As String
        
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
    
    myMess = Replace(myMess, vbLf, "")

    ArrTemp = Split(myMess, vbCr)
    strTemp = ""
    For ctr = 0 To UBound(ArrTemp)
        If Mid(ArrTemp(ctr), 1, 3) = "MSH" Then

        ElseIf Mid(ArrTemp(ctr), 1, 3) = "PID" Then
            arrTemp2 = Split(ArrTemp(ctr), "|")
            arrtemp3 = Split(arrTemp2(5), "^")
            PName = arrtemp3(0) & ", " & arrtemp3(1)
            strTemp = strTemp & "ORI|" & InstrumentID & "|" & IIf(Len(PName) > 0, PName, arrTemp2(3)) & "|<RSN>" & _
                      "|||<RSN>|" & arrTemp2(3) & "|" & arrTemp2(7) & "|||" & arrTemp2(8) & "|||||||"
        ElseIf Mid(ArrTemp(ctr), 1, 3) = "ORC" Then
            arrTemp2 = Split(ArrTemp(ctr), "|")
            strTemp = Replace(strTemp, "<RSN>", arrTemp2(2))
        End If
    Next ctr
    segment_OBI = strTemp
    
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Property Get InstrumentID() As String
    Dim Instrmnt As String
    Instrmnt = GetSetting(App.Title, "Settings", "Section", "")
    
    Select Case Instrmnt
        Case ""
            InstrumentID = "INFINITY-HE"
        Case "HEMATOLOGY"
            InstrumentID = "INFINITY-HE"
        Case "CHEMISTRY"
            InstrumentID = "INFINITY-CH"
        Case "IMMUNOLOGY"
            InstrumentID = "INFINITY-IM"
        Case "MICROSCOPY"
            InstrumentID = "INFINITY-MI"
    End Select
    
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
    Dim sec As String
    sec = GetSetting(App.Title, "Settings", "Section", "")
    
    Select Case sec
        Case ""
            SectionCode = "HEMA"
        Case "HEMATOLOGY"
            SectionCode = "HEMA"
        Case "CHEMISTRY"
            SectionCode = "CHEM"
        Case "IMMUNOLOGY"
            SectionCode = "IMMU"
        Case "MICROSCOPY"
            SectionCode = "MCRO"
    End Select
    
End Property

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo As String
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX() As String
Dim arrOBI() As String
Dim tempstr As String
If segment_OBI(message) = "ERRCONV" Or (segment_OBX(message) = "ERRCONV" And segment_OBI(message) = "ERRCONV") Then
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
                tempstr = tempstr & DisplayResult2Text(msgHL7format, arrOBI(ctr))
            Next ctr
        Else
            msgHL7format = segment_OBX(message)
            OtherInfo = segment_OBI(message)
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
    Dim myArr2() As String
    Dim SPArr() As String
    Dim SPCtr As Integer
    Dim PSeqNumCtr As Integer
    Dim OSeqNumCtr As Integer
    Dim PrevPID As String
    
    Dim LastName As String
    Dim GivenName As String
    Dim MiddleName As String
    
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
        msgArr = Split(myMessage, "|")
        tempstr = "MSH|^~\&|LMS|MMC|IT5000|MMC|||ORM^O01|" & msgArr(1) & "|P|2.3|||ER|ER|8859/1|EVN|O01" & vbCr & vbLf
        tempstr = tempstr & "PID|1||" & msgArr(22) & "||" & msgArr(26) & "^" & msgArr(27) & "^" & msgArr(28) & _
            "||" & Format(msgArr(25), "yyyymmdd") & "|" & Left(msgArr(24), 1) & "|||^^^^" & vbCr & vbLf
        tempstr = tempstr & "PV1||O|24^^^PSM||||^^|||||||||||||" & vbCr & vbLf
        tempstr = tempstr & "ORC|NW|" & msgArr(1) & "|||||^^^^^R||" & Format(msgArr(6), "yyyymmddHHmm") & vbCr & vbLf

        myArr = Split(myMessage, vbCrLf)
        For ctr3 = 0 To UBound(myArr)
            If Len(myArr(ctr3)) > 0 Then
                myArr2 = Split(myArr(ctr3), "|")
                tempstr = tempstr & "OBR|" & ctr3 + 1 & "|" & msgArr(1) & "||" & myArr2(4) & "|||" & Format(msgArr(6), "yyyymmddHHmm") & "||||A||||||||||||||||||" & vbCr & vbLf
            End If
        Next

'        myArr = Split(msgArr(UBound(msgArr)), ",")
'        For ctr3 = 0 To UBound(myArr)
'            If Len(myArr(ctr3)) > 0 Then
'                tempstr = tempstr & "OBR||" & msgArr(1) & "||" & myArr(ctr3) & "|||" & Format(msgArr(6), "yyyymmddHHmm") & "||||A||||||||||||||||||" & vbCr & vbLf
'            End If
'        Next
    Else
        MsgBox "I Cant find A Data", vbOKOnly
    End If
    
'    Clipboard.SetText myMessage & vbCr & vbCr & vbCr & vbCr & tempstr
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

Public Property Get InstrumentID_Array() As Variant
InstrumentID_Array = Split("INFINITY-CH|INFINITY-HE|INFINITY-MI|INFINITY-IM", "|")
End Property

Public Property Get SectionCode_Array() As Variant
SectionCode_Array = Split("CHEM|HEMA|MCRO|IMMU", "|")
End Property

