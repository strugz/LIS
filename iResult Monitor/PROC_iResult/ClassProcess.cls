VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClassProcess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private myConnection As New ADODB.Connection

Private Obj_Receiver As Object
Private Obj_Name As String

Public Event OnProcess(MyMessage As String)
Public Event OnFinish(Done As Boolean)
Public Event SendRefMsg(message As String, mInstrumentID As String)
Private Const myKey = "3BlindMice"
Private Blowfish As New clsBlowfish

Private Processing As Boolean

Private Function SaveResult2(mOBX As String, mOBI As String, mHostID As String, InstrumentID As String, SectionCode As String, Optional SaveAutoPrint As Boolean = False) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults() As String
Dim myResults2() As String
Dim strSql As String
Dim rstTemp As ADODB.Recordset
Dim SampleNum As String
Dim rstSearch As New ADODB.Recordset
Dim temps As String
Dim tempReq As String
Dim tempResultNum As String
Dim myResultValue As String
Dim SaveHeader As Boolean
Dim myTempTime As String
Dim tPatientName, tSpecimenID, tDate As String
Dim tempResultID As String
Dim mTransLevel As Long
Dim rstExam2 As ADODB.Recordset
Dim ResultOtherInfo() As String
Dim ProcessDateOnly As Integer
Dim DefaultProfileID  As String
DefaultProfileID = GetSetting("LMS", "Settings", "ProfileID", "1")
ProcessDateOnly = Val(GetSetting("LMS", "Settings", "DateOnly", "0"))
ResultOtherInfo = Split(mOBI, "|")
mTransLevel = 0
SaveHeader = False
tPatientName = ""
tSpecimenID = ""
tDate = ""
tempResultID = ""
On Error GoTo errFound
If Len(Trim(mHostID)) = 0 Then mHostID = InstrumentID
myTempTime = Format(Now, "HH:mm:ss")
myResults = Split(mOBX, vbCr)
counter = UBound(myResults)
Set rstExam2 = myConnection.Execute("select * from tbcolabexam where Active = 1 and InstrumentID = '" & InstrumentID & "' and HisExamCode <> '0' and HisResultCode <> '0'")
If rstExam2.RecordCount > 0 Then
rstExam2.MoveFirst
mTransLevel = myConnection.BeginTrans
For ctr1 = 0 To counter - 1
    myResults2 = Split(myResults(ctr1), "|")
    If Len(ResultOtherInfo(3)) > 3 Then SampleNum = ResultOtherInfo(3) Else SampleNum = String(3 - Len(ResultOtherInfo(3)), "0") & ResultOtherInfo(3)
        If ProcessDateOnly = 1 Then
            temps = "Select * from tbLabInstrumentResults where InstrumentID = '" & _
                myResults2(15) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                ResultOtherInfo(6) & "' and format(Resultdate,'mm/dd/yyyy') = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "' and ExamName = '" & myResults2(3) & "'"
            SaveResult2 = formatDT(myResults2(14), 3)
        Else
            If Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0")) = 1 Then
                temps = "sp_Check_InstrumentResultExam2 '1','" & myResults2(15) & "','" & mHostID & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & " " & Format(Now, "HH:mm") & "','" & Replace(myResults2(3), "'", "''") & "','" & SetSampleNumber("2", ResultOtherInfo(3)) & "'"
                SaveResult2 = formatDT(myResults2(14), 3)
            Else
                temps = "sp_Check_InstrumentResultExam2 '1','" & myResults2(15) & "','" & mHostID & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "','" & Replace(myResults2(3), "'", "''") & "','" & SetSampleNumber("2", ResultOtherInfo(3)) & "'"
                SaveResult2 = formatDT(myResults2(14), 3)
            End If
        End If
    Set rstSearch = myConnection.Execute(temps)
    myResultValue = "'" & IIf(Len(Trim(myResults2(5))) = 0, "0", myResults2(5)) & "'"
    If rstSearch.RecordCount > 0 Then
        If ProcessDateOnly = 1 Then
            temps = "sp_InstrumentResultExam_Update2 '" & myResults2(15) & "','" & mHostID & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "','" & myResults2(3) & "'," & myResultValue & ",'" & SetSampleNumber("2", ResultOtherInfo(3)) & "'"
            SaveResult2 = formatDT(myResults2(14), 3)
        Else
            temps = "sp_InstrumentResultExam_Update2 '" & myResults2(15) & "','" & mHostID & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "','" & myResults2(3) & "'," & myResultValue & ",'" & SetSampleNumber("2", ResultOtherInfo(3)) & "'"
            SaveResult2 = formatDT(myResults2(14), 3)
        End If
        If SaveAutoPrint Then myConnection.Execute "sp_InstrumentAutoPrint_Insert '1','" & myResults2(15) & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & ResultOtherInfo(2) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "'"
    Else
        If ProcessDateOnly = 1 Then
            temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, ExamName, Result, Unit, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, SortNum, Room, Age, Sex, Specimen, Doctor)" & vbCrLf & _
            "Select '" & myResults2(15) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "#,'" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
            ResultOtherInfo(8) & "'," & myResults2(1) & ",'" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "';"
            SaveResult2 = formatDT(myResults2(14), 3)
        Else
            If Not SaveHeader Then
                tempResultID = GenerateResultID(myResults2(14) & ResultOtherInfo(3) & mHostID)
                If Len(Trim(ResultOtherInfo(2))) = 0 Then
                    tPatientName = ResultOtherInfo(6)
                Else
                    tPatientName = ResultOtherInfo(2)
                End If
                If Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0")) = 1 Then
                    temps = "Insert into tbLabInstrumentResults2 (InstrumentID, Resultdate, Accessionnum, PatientName, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, Room, Age, Sex, Specimen, Doctor, ResultID,Operator,Comments)" & vbCrLf & _
                    "Select '" & myResults2(15) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime & "#,'" & ResultOtherInfo(6) & "','" & tPatientName & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
                    ResultOtherInfo(8) & "','" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "','" & tempResultID & "','" & ResultOtherInfo(17) & "','" & Replace(Replace(ResultOtherInfo(18), "^", vbCrLf), "~", vbCrLf & vbCrLf) & "';"
                    tPatientName = ResultOtherInfo(2)
                    tSpecimenID = ResultOtherInfo(6)
                    tDate = Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime
                Else
                    temps = "Insert into tbLabInstrumentResults2 (InstrumentID, HostID ,Resultdate, SampleNumber, PatientName, Status, IdNum, BirthDate, Room, Age, Sex, Specimen, Doctor, ResultID,Operator, Comments, RackNum, CassNum)" & vbCrLf & _
                    "Select '" & myResults2(15) & "','" & mHostID & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss") & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & tPatientName & "','0','" & "" & "','" & _
                    ResultOtherInfo(8) & "','" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "','" & tempResultID & "','" & ResultOtherInfo(17) & "','" & Replace(Replace(ResultOtherInfo(18), "^", vbCrLf), "~", vbCrLf & vbCrLf) & "','" & ResultOtherInfo(4) & "','" & ResultOtherInfo(5) & "';"

'                    myConnection.Execute "sp_SetInstRequestInfo4 '" & mHostID & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & ResultOtherInfo(4) & "','" & ResultOtherInfo(5) & "','3','" & SetSampleNumber("2", ResultOtherInfo(3)) & "'"

                    tPatientName = ResultOtherInfo(2)
                    tSpecimenID = ResultOtherInfo(3)
                    tDate = Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss")
                End If
                myConnection.Execute temps
                myConnection.Execute "sp_RequestValuesInst_Update '" & GetSingleSampleNum(SetSampleNumber("1", ResultOtherInfo(3)), myResults2(15)) & "'"
                RaiseSendRefMsgEvent ResultOtherInfo(3), InstrumentID
                SaveHeader = True
            End If
            If SaveAutoPrint Then myConnection.Execute "sp_InstrumentAutoPrint_Insert '1','" & myResults2(15) & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & ResultOtherInfo(2) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "'"
            If Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0")) = 1 Then
                temps = "Insert into tbLabInstrumentRValues (ExamName, Result, Unit, SortNum, ResultID)" & vbCrLf & _
                "Select '" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "'," & myResults2(1) & ",'" & GenerateResultID(myResults2(15) & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime & ResultOtherInfo(6) & ResultOtherInfo(2)) & "';"

                SaveResult2 = formatDT(myResults2(14), 3)
            Else
                temps = "Insert into tbLabInstrumentRValues2 (ExamName, Result, Unit, SortNum, ResultID, SampleNumber, ResultDate, Used, PeriodRun)" & vbCrLf & _
                "Select '" & Replace(myResults2(3), "'", "''") & "'," & myResultValue & ",'" & myResults2(6) & "'," & myResults2(1) & ",'" & tempResultID & "','" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss") & "','0','" & SetSampleNumber("2", ResultOtherInfo(3)) & "';"

                SaveResult2 = formatDT(myResults2(14), 3)
            End If
            tempReq = "sp_InstrumentRequestStatus_Update3 '" & SetSampleNumber("1", ResultOtherInfo(3)) & "','" & myResults2(15) & "','" & mHostID & "','" & Replace(myResults2(3), "'", "''") & "','3','" & SetSampleNumber("2", ResultOtherInfo(3)) & "','" & Replace(myResults2(3), "'", "''") & "'"
        End If
    End If
    If Val(GetSetting("HostForms2_SA", "Settings", "SaveStringResult", "0")) = 1 Then
        myConnection.Execute temps
    Else
        If Len(Trim(myResults2(5))) > 0 And IsNumeric(myResults2(5)) And (Len(Trim(ResultOtherInfo(2))) > 0 Or Len(Trim(ResultOtherInfo(3))) > 0) Then myConnection.Execute temps
    End If
    If Len(Trim(tempReq)) > 0 Then myConnection.Execute tempReq
Set rstSearch = Nothing
Next ctr1
If mTransLevel > 0 Then
    myConnection.CommitTrans
    mTransLevel = 0
End If
End If
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 9: RaiseProcessEvent Err.Number & ": " & Err.Description
            Case -2147168237: RaiseProcessEvent Err.Number & ": " & Err.Description
            Case Else: RaiseProcessEvent Err.Number & ": " & Err.Description
        End Select
        If mTransLevel > 0 Then
            myConnection.RollbackTrans
            RaiseProcessEvent "Rollback Transaction..."
            mTransLevel = 0
        End If
        SaveResult2 = "ErrSave"
        Err.Clear
        Exit Function
    ElseIf Err.Number = -2147467259 Then
        If mTransLevel > 0 Then
            myConnection.RollbackTrans
            mTransLevel = 0
        End If
        RaiseProcessEvent "Deadlock..."
        SaveResult2 = "ErrDeadlock"
        Err.Clear
        Exit Function
    End If
End Function

Private Function DisplayResult2Text(mOBX As String, mOBI As String, Optional mInstrumentID As String = "", Optional mHostID As String = "") As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults() As String
Dim myResults2() As String
Dim OtherInfo() As String
Dim tempStr As String
Dim strSql As String
On Error GoTo errFound
myResults = Split(mOBX, vbCr)
OtherInfo = Split(mOBI, "|")
counter = UBound(myResults) - 1
If Len(Trim(mInstrumentID)) > 0 Then DisplayResult2Text = DisplayResult2Text & "INSTRUMENT: " & mInstrumentID & vbCrLf
If Len(Trim(mHostID)) > 0 Then DisplayResult2Text = DisplayResult2Text & "HOST: " & mHostID & vbCrLf
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(Left(myResults2(3), 14)), " ") _
            & myResults2(5) & String(14 - Len(Left(myResults2(5), 14)), " ") _
            & myResults2(6) & String(14 - Len(Left(myResults2(6), 14)), " ") & vbCrLf
            If Len(myResults2(3)) > 14 Then DisplayResult2Text = DisplayResult2Text & "(" & myResults2(3) & ")" & vbCrLf
            If Len(myResults2(5)) > 14 Then DisplayResult2Text = DisplayResult2Text & "(" & myResults2(5) & ")" & vbCrLf
            If Len(myResults2(6)) > 14 Then DisplayResult2Text = DisplayResult2Text & "(" & myResults2(6) & ")" & vbCrLf
            '& myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
Next ctr1
tempStr = "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 3) & vbCrLf
DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
errFound:
    If Err.Number <> 0 Then DisplayResult2Text = "Conversion Error..."
End Function

Private Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
Temp(1) = Mid(DTstr, 13, 2)
Temp(2) = Mid(DTstr, 11, 2)
Temp(3) = Mid(DTstr, 9, 2)
Temp(4) = Mid(DTstr, 7, 2)
Temp(5) = Mid(DTstr, 5, 2)
Temp(6) = Mid(DTstr, 1, 4)
tempDate = Temp(5) & "/" & Temp(4) & "/" & Temp(6)
tempTime = Temp(3) & ":" & Temp(2) & ":" & Temp(1)
Select Case myDTdef
    Case 1
        formatDT = Format$(tempDate, "mmmm dd, yyyy")
    Case 2
        formatDT = Format(tempTime, "h:mm:ss AMPM")
    Case 3
        formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
End Select
End Function

Public Property Let SetConnection(ByVal vNewValue As ADODB.Connection)
    Set myConnection = vNewValue
End Property

Public Property Get Receiver() As Object
    Set Receiver = Obj_Receiver
End Property

Public Property Set Receiver(ByVal vNewValue As Object)
    Set Obj_Receiver = vNewValue
End Property

Public Sub StartProcess(Optional AutoPrint As Boolean = False)
Dim rstTemp As ADODB.Recordset
Dim arrTemp() As String
Dim MyStatus As String
Dim arrOBI() As String
Dim arrOBX() As String
Dim ctrOBI As Integer
Dim ctrOBX As Integer
Dim ctr As Integer
On Error GoTo errFound
If Not Processing Then
    If myConnection.State = 1 Then
        myConnection.Close
        myConnection.Open
    End If
    Processing = True
    MyStatus = ""
    Set rstTemp = myConnection.Execute("sp_LabBuffer_Select")
    Do While rstTemp.RecordCount > 0
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If Len(Trim(rstTemp.Fields("OBX"))) > 0 And Len(Trim(rstTemp.Fields("OBI"))) > 0 Then
                arrOBX = Split(rstTemp.Fields("OBX"), "<SP>")
                arrOBI = Split(rstTemp.Fields("OBI"), vbCrLf)
                ctrOBX = UBound(arrOBX)
                ctrOBI = UBound(arrOBI)
                For ctr = 0 To ctrOBI
                    RaiseProcessEvent DisplayResult2Text(arrOBX(ctr), arrOBI(ctr), rstTemp.Fields("INSTRUMENTID") & "", rstTemp.Fields("HOSTID") & "")
                    MyStatus = SaveResult2(arrOBX(ctr), arrOBI(ctr), rstTemp.Fields("HOSTID"), rstTemp.Fields("INSTRUMENTID"), rstTemp.Fields("SECTIONCODE"))
                    If MyStatus = "ErrSave" Then
                        myConnection.Execute "sp_LabBuffer_Delete '" & rstTemp.Fields("SECTIONCODE") & "','" & rstTemp.Fields("TransID") & "','Error Saving Data'"
                    Else
                        myConnection.Execute "sp_LabBuffer_Delete '" & rstTemp.Fields("SECTIONCODE") & "','" & rstTemp.Fields("TransID") & "'"
                    End If
                Next ctr
            Else
                myConnection.Execute "sp_LabBuffer_Delete '" & rstTemp.Fields("SECTIONCODE") & "','" & rstTemp.Fields("TransID") & "'"
            End If
            rstTemp.MoveNext
'            Debug.Print rstTemp.AbsolutePosition & " / "; rstTemp.RecordCount
        Loop
        Set rstTemp = myConnection.Execute("sp_LabBuffer_Select")
    Loop
    Processing = False
End If
errFound:
    If Err.Number <> 0 Then
        RaiseProcessEvent Err.Number & ": " & Err.Description
        Processing = False
        Err.Clear
    End If
    RaiseFinishEvent True
End Sub

Private Sub RaiseProcessEvent(mess As String)
    If Receiver Is Nothing Then
        RaiseEvent OnProcess(mess)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "OnProcess", VbMethod, mess
    End If
End Sub

Private Sub RaiseSendRefMsgEvent(mess As String, mInstrumentID As String)
    If Receiver Is Nothing Then
        RaiseEvent SendRefMsg(mess, mInstrumentID)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "SendRefMsg", VbMethod, mess, mInstrumentID
    End If
End Sub

'OnFinish
Private Sub RaiseFinishEvent(Done As Boolean)
    If Receiver Is Nothing Then
        RaiseEvent OnFinish(Done)
    Else
        CallByName Obj_Receiver, Obj_Name & "_" & "OnFinish", VbMethod, Done
    End If
End Sub

Public Property Get ObjName() As String
    ObjName = Obj_Name
End Property

Public Property Let ObjName(ByVal vNewValue As String)
    Obj_Name = vNewValue
End Property

Private Function SetSampleNumber(mTrans As String, mSampleNum As String) As String
Dim tempStr As String
Dim arrTemp() As String
tempStr = ""
If InStr(1, mSampleNum, "-") > 0 Then
    arrTemp = Split(mSampleNum, "-")
    If mTrans = "1" Then
        If Len(arrTemp(1)) <= 3 Then
            tempStr = arrTemp(0)
        Else
            tempStr = mSampleNum
        End If
    ElseIf mTrans = "2" Then
        If Len(arrTemp(1)) <= 3 Then
            tempStr = arrTemp(1)
        Else
            tempStr = "0"
        End If
    End If
Else
    If mTrans = "1" Then
        tempStr = mSampleNum
    ElseIf mTrans = "2" Then
        tempStr = "0"
    End If
End If
SetSampleNumber = tempStr
End Function

Private Function GenerateResultID(myStringValue As String) As String
Dim strTemp As String
Dim rstNewID As ADODB.Recordset
strTemp = ""
Set rstNewID = myConnection.Execute("select newid() as NewResultID")
If rstNewID.RecordCount > 0 Then
    rstNewID.MoveFirst
    strTemp = rstNewID.Fields("NewResultID").Value
'    MsgBox Len(strTemp)
'Else
'    strTemp = Blowfish.EncryptString(myStringValue, myKey, True)
'    strTemp = Left(strTemp, 50)
End If
GenerateResultID = strTemp
End Function

Private Function GetSingleSampleNum(mSID2 As String, mInstrumentID As String) As String
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select distinct top 1 SampleNumber from tbLabInstrumentRequest2 where SID2 = '" & mSID2 & "' and InstrumentID = '" & mInstrumentID & "'")
If rstTemp.RecordCount > 0 Then
    GetSingleSampleNum = rstTemp.Fields("SampleNumber").Value
Else
    GetSingleSampleNum = mSID2
End If
End Function

Private Function getSectionID(mSectionCode As String) As String
Dim rstTemp As ADODB.Recordset
    Set rstTemp = myConnection.Execute("Select SectionID from tbLabSection where sectioncode = '" & mSectionCode & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        getSectionID = rstTemp.Fields("SectionID").Value & ""
    Else
        getSectionID = ""
    End If
    Set rstTemp = Nothing
End Function

Private Function getSampleDetails(mSampleID As String, mSectionID As String) As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
Set rstTemp = myConnection.Execute("sp_getSampleDetails '" & mSampleID & "','" & mSectionID & "'")
If rstTemp.RecordCount > 0 Then
    tempStr = rstTemp.Fields("RVREQUESTID").Value & "^" & rstTemp.Fields("RVSTATUS").Value & "^" & rstTemp.Fields("SPECIMEN").Value & "^" & rstTemp.Fields("RVSAMPLEID").Value & "^0"
Else
    tempStr = ""
End If
getSampleDetails = tempStr
End Function

Private Sub Class_Initialize()
    Processing = False
End Sub


