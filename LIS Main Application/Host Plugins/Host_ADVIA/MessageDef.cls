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

Public Sub saveMsgToFile(msg As String)
    Dim mFile
    Dim Fieldir As String
    Dim FileName As String
    Dim errFound

    If GetSetting(App.Title, "Settings", "MsgSaveToFile", "0") = "1" Then
        Fieldir = GetSetting(App.Title, "Settings", "MsgFileDir", "")
        If Len(Fieldir) > 0 Then
            On Error GoTo errFound
            Fieldir = IIf(Right(Fieldir, 1) = "\", Fieldir, Fieldir & "\")
            If Mid(msg, 3, 1) = "R" Then
                FileName = Trim(Mid(msg, 5, 14)) & "R"
            ElseIf Mid(msg, 3, 1) = "Q" Then
                FileName = Trim(Mid(msg, 5, 14)) & "Q"
            End If
            If InStr(1, FileName, ".txt") = 0 Then
                FileName = FileName & ".txt"
            End If
            Set mFile = fsoFiles.CreateTExtFile(Fieldir & FileName, True)
            mFile.write msg
            mFile.Close
        End If
    End If
    
errFound:
    If Err.Number > 0 Then
        Resume Next
    End If
End Sub

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Public Function AdviaMessage(mTrans As Integer, Optional MT As String = "", Optional WorkOrder As String = "") As String
    Dim tempMessage As String
    Dim ReturnMessage As String
    Select Case mTrans
        Case "1" 'Initialization
            tempMessage = "0I " & vbCr & vbLf
            tempMessage = Chr(Hex$(mSTX)) & tempMessage & LRC(tempMessage) & Chr(Hex$(mETX))
        Case "2" 'Token Transfer
            tempMessage = NextMT(MT) & "S" & String(10, " ") & vbCr & vbLf
            tempMessage = Chr(Hex$(mSTX)) & tempMessage & LRC(tempMessage) & Chr(Hex$(mETX))
        Case "3" 'Message Toggle
            tempMessage = Mid(MT, 2, 1)
        Case "4" 'Result Validataion
            tempMessage = NextMT(MT) & "Z" & String(17, " ") & " 0" & vbCr & vbLf
            tempMessage = Chr(Hex$(mSTX)) & tempMessage & LRC(tempMessage) & Chr(Hex$(mETX))
        Case "5" 'Workorder
            tempMessage = NextMT(MT) & "Y" & " " & WorkOrder
            tempMessage = Chr(Hex$(mSTX)) & tempMessage & LRC(tempMessage) & Chr(Hex$(mETX))
        Case "6" 'No Workorder
            tempMessage = NextMT(Mid(MT, 2, 1)) & "N" & Chr(32) & "W" & Chr(32) & Mid(MT, 5, 14) & vbCr & vbLf
            tempMessage = Chr(Hex$(mSTX)) & tempMessage & LRC(tempMessage) & Chr(Hex$(mETX))
    End Select

    ReturnMessage = tempMessage
    AdviaMessage = ReturnMessage
End Function

Public Function msgINI(Optional msg As String) As String
    Dim rINI As String
    
    If GetSetting(App.Title, "Settings", "WithImmage", "0") = 0 Then
        rINI = "0I " & vbCr & vbLf
        rINI = Chr(mSTX) & rINI & LRC(rINI) & Chr(mETX)
    Else
    
    End If
    
    msgINI = rINI
End Function

Public Function msgMT(Optional msg As String) As String
    Dim rMT As String
    If Len(msg) > 1 Then
        rMT = Mid(msg, 2, 1)
    Else
        rMT = msg
    End If
    
    msgMT = rMT
End Function

Public Function msgToken(msg As String) As String
    Dim MT As String
    Dim rToken As String
    
    If Len(msg) > 1 Then
        MT = Mid(msg, 2, 1)
    Else
        MT = msg
    End If
    
    rToken = NextMT(MT) & "S" & String(10, " ") & vbCr & vbLf
    rToken = Chr(mSTX) & rToken & LRC(rToken) & Chr(mETX)
End Function

Public Function msgResultValidate(msg As String) As String
    Dim MT As String
    Dim rResValidate As String
    Dim MsgLRC As String
    Dim TempMsg As String

    TempMsg = Mid(msg, 2)
    TempMsg = Mid(TempMsg, 1, Len(TempMsg) - 1)

    MsgLRC = Mid(TempMsg, InStr(1, TempMsg, vbLf) + 1)
    MT = Mid(TempMsg, 1, 1)
    Debug.Print LRC(TempMsg)
    If LRC(TempMsg) = MsgLRC Then
        rResValidate = NextMT(MT) & "Z" & String(17, " ") & " 0" & vbCr & vbLf
        rResValidate = Chr(mSTX) & rResValidate & LRC(rResValidate) & Chr(mETX)
    Else
        rResValidate = Chr(mNAK)
    End If
    
    msgResultValidate = rResValidate
    
End Function

Public Function msgWokrOrder(msg As String, WorkOrder As String) As String
    Dim rWorkOrder As String
    Dim MT As String
    
    If Len(msg) > 1 Then
        MT = Mid(MT, 2, 1)
    Else
        MT = msg
    End If
    
    rWorkOrder = NextMT(MT) & "Y" & " " & WorkOrder
    rWorkOrder = Chr(mSTX) & rWorkOrder & LRC(rWorkOrder) & Chr(mETX)
    
    msgWokrOrder = rWorkOrder
End Function

Public Function msgNoWorkOrder(msg As String) As String
    Dim rNoWorkOrder As String
    Dim SampleNumber As String
    Dim MT As String
    
    MT = Mid(msg, 2, 1)
    SampleNumber = Mid(msg, 5, 14)
    
    rNoWorkOrder = NextMT(MT) & "N" & Chr(32) & "W" & Chr(32) & SampleNumber & vbCr & vbLf
    rNoWorkOrder = Chr(mSTX) & rNoWorkOrder & LRC(rNoWorkOrder) & Chr(mETX)
    
    msgNoWorkOrder = rNoWorkOrder
    
End Function


Public Function segment_OBI(mess As String) As String
Dim messTemp As String
Dim strTemp As String
Dim strTemp2 As String
Dim Ctr As Integer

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
messTemp = Mid(mess, 1, InStr(1, mess, vbLf) - 1)
messTemp = Replace(messTemp, Chr(2), "")
messTemp = Replace(messTemp, vbCr, "")
If Len(Trim(messTemp)) > 0 Then
    strTemp = "ORI|" & InstrumentID & "|"
    strTemp = strTemp & "|"
    strTemp = strTemp & Val(Trim(Mid(messTemp, 5, 14))) & "|"
    strTemp = strTemp & Val(Trim(Mid(messTemp, 20, 3))) & "|"
    strTemp = strTemp & Val(Trim(Mid(messTemp, 24, 2))) & "|"
    strTemp = strTemp & Val(Trim(Mid(messTemp, 5, 14))) & "||||||||||||"
End If

segment_OBI = strTemp
If Len(Trim(strTemp)) = 0 Then
    segment_OBI = "ERRCONV"
End If
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Function segment_OBX(mess As String) As String
Dim strTemp As String
Dim strTemp2 As String
Dim messTemp As String
Dim Ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim TempResult As String
Dim tempFlag As String
Dim getDateResult As Boolean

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
    '''''''''''''''''''''''''''''''''''''
    
On Error GoTo errFound
messTemp = Mid(mess, 1, InStr(1, mess, vbLf) - 1)
messTemp = Replace(messTemp, Chr(2), "")
messTemp = Replace(messTemp, vbCr, "")
If Len(Trim(messTemp)) > 0 Then
    StrDate = Trim(Mid(messTemp, 36, 17))
    StrDate = Format(StrDate, "YYYYMMDDHHMMSS")
    messTemp = ""
    messTemp = Mid(mess, InStr(1, mess, vbLf) + 1)
    messTemp = Mid(messTemp, 1, InStr(1, messTemp, vbLf) - 1)
    messTemp = Replace(messTemp, vbCr, "")
    If Len(Trim(messTemp)) > 0 Then
        Do While Len(Trim(messTemp)) > 0
            Ctr = Ctr + 1
            strTemp2 = ""
            strTemp2 = Mid(messTemp, 1, 9)
            ExamName = Trim(Mid(strTemp2, 1, 3))
            TempResult = Trim(Mid(strTemp2, 4, 5))
            tempFlag = Trim(Mid(strTemp2, 9, 1))
            strTemp = strTemp & "OBX|" & Ctr & "|ST|" & ExamName & "||" & TempResult & "|||" & tempFlag & "||||||" & StrDate & "|" & InstrumentID & "" & vbCr & vbLf
            messTemp = IIf(Len(messTemp) = 9, "", Mid(messTemp, 10))
        Loop
    End If
End If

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

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo() As String
Dim Ctr As Integer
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
            For Ctr = 0 To ctrOBX
                msgHL7format = arrOBX(Ctr)
                OtherInfo = Split(arrOBI(Ctr), "|")
                tempstr = tempstr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next Ctr
        Else
            msgHL7format = segment_OBX(message)
            OtherInfo = Split(segment_OBI(message), "|")
            tempstr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempstr
End If
End Function

Public Function ProcessHostQuery(myMessage As String) As String
    Dim tempSampleNum As String
    Dim rSampleNum As String
    tempSampleNum = Val(Mid(myMessage, 5, 14))
    rSampleNum = tempSampleNum
    ProcessHostQuery = rSampleNum
End Function

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String

Dim arrReq() As String
Dim arrReqDet() As String
Dim ctrReq As Integer
Dim TempMsg As String
Dim RWokrlist As String
Dim TestReq As String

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

arrReq = Split(myMessage, vbCrLf)

For ctrReq = 0 To UBound(arrReq)
    If Len(arrReq(ctrReq)) > 0 Then
        arrReqDet = Split(arrReq(ctrReq), "|")
        TestReq = TestReq & GetSetting(App.Title, "Tests", arrReqDet(4), "")
    End If
Next

If InStr(1, myMessage, vbCrLf) > 0 Then
    TempMsg = Mid(myMessage, 1, InStr(1, myMessage, vbCrLf) - 1)
Else
    TempMsg = myMessage
End If

If Len(Trim(myMessage)) > 0 Then
    arrReqDet = Split(myMessage, "|")
    RWokrlist = "SP  000" & arrReqDet(1) & String(25, " ") & arrReqDet(22) & String(9, " ")
    If Len(arrReqDet(23)) >= 30 Then
        RWokrlist = RWokrlist & Mid(arrReqDet(23), 1, 30) & " "
    Else
        RWokrlist = RWokrlist & arrReqDet(23) & String(30 - Len(arrReqDet(23)), " ") & " "
    End If
    RWokrlist = RWokrlist & Format(arrReqDet(25), "MM/dd/yyyy") & " " & Left(arrReqDet(24), 1) & " "
    RWokrlist = RWokrlist & Format(Now, "MM/dd/yy HHmm") & "               " & vbCr & vbLf
    RWokrlist = RWokrlist & TestReq & vbCr & vbLf
End If

ProcessRequest = RWokrlist

End Function

Public Function QueryMode() As String
    QueryMode = GetSetting(App.Title, "Settings", "QueryMode", "1")
End Function

Private Sub Class_Initialize()
    Set fsoFiles = CreateObject("Scripting.FileSystemObject")
End Sub
