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
Dim arrTemp3 As Variant
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim getDateResult As Boolean
Dim mResult As String
Dim arrResult() As String
On Error GoTo errFound
getDateResult = True
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(strEndString)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & vbCr
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrTemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrTemp3(3), ">")
            End If
            If InStr(1, ExamName, "HISTO") = 0 Then
                If InStr(arrTemp2(3), "!") > 0 Then
                    arrResult = Split(arrTemp2(3), "!")
                    mResult = arrResult(0)
                Else
                    mResult = arrTemp2(3)
                End If
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & Trim(mResult) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
            End If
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
Dim arrTemp3 As Variant
Dim strTemp As String
Dim strTemp2 As String
Dim useOrder As Boolean
Dim strHeader As String
Dim ctr As Integer
On Error GoTo errFound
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
            arrTemp3 = Split(arrTemp2(5), "^")
            If Len(Trim(arrTemp3(0)) & Trim(arrTemp3(1))) > 0 Then
                strTemp = strTemp & arrTemp3(0) & "," & arrTemp3(1) & "|" & arrTemp2(2) & "|"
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
            strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
        End If
        strTemp = strTemp & "||" & "<replacemyspecimenumber>" & "|"
        strTemp = strTemp & "|||||||||||" & vbCrLf
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If useOrder Then
            strTemp = Replace(strTemp, "<replacemyresult>", Trim(arrTemp2(2)))
            useOrder = False
        End If
        If InStr(1, arrTemp2(2), "^") = 0 Then
            strTemp = Replace(strTemp, "<replacemyspecimenumber>", Trim(arrTemp2(2)))
        Else
            strTemp = Replace(strTemp, "<replacemyspecimenumber>", Left(arrTemp2(2), InStr(1, arrTemp2(2), "^") - 1))
        End If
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
Dim tempStr As String
If segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempStr = ""
    arrOBX = Split(segment_OBX(message), "<SP>")
    arrOBI = Split(segment_OBI(message), vbCrLf)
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
            msgHL7format = segment_OBX(message)
            OtherInfo = Split(segment_OBI(message), "|")
            tempStr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempStr
End If
End Function

Public Function HL7_MSH(mess As String) As String
Dim strTemp As String
Dim StrDate As String
If InStr(1, mess, "DATE") > 0 Then
    StrDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
    If Not IsDate(StrDate) Then StrDate = CStr(Now)
Else
    StrDate = CStr(Now)
End If
StrDate = (DateDiff("d", Format(StrDate, "mm/dd/yyyy"), "1/1/" & Format(StrDate, "yyyy")) * -1) + 1 & "-" & Format(StrDate, "YYHHNNss")
strTemp = ""
strTemp = "MSH" & "|" & GetSetting("LAB-i", "HL7 Settings", "Encoding Characters", "^~\&") & "|" & GetSetting("LAB-i", "HL7 Settings", "Receiving Application", "MDMPI") & _
    "||" & GetSetting("LAB-i", "HL7 Settings", "Sending Application", "LAB-Iv" & App.Major) & "||" & Format(Now, "YYYYMMDDHHnnss") & "||ORU^R01|" & StrDate & "|P|" & GetSetting("LAB-i", "HL7 Settings", "HL7 Version", "2.5.1")
    HL7_MSH = strTemp
End Function

Public Function HL7_PID(mess As String, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim tempPatientName, LastName, FirstName, bDate As String
Dim Temp() As String
Dim tMess As String
Dim arrMess() As String
Dim arrMess2() As String
Dim arrMess3() As String
Dim ctr As Integer
Dim FName As String
Dim LName As String
Dim DOB As String
Dim Sex As String
Dim Pin As String
strTemp = ""
arrMess = Split(mess, vbCrLf)
For ctr = 0 To UBound(arrMess)
    If getASTMmsgType(arrMess(ctr)) = "P" Then
        arrMess2 = Split(arrMess(ctr), "|")
        If InStr(1, arrMess2(5), "^") > 0 Then
            arrMess3 = Split(arrMess2(5), "^")
            FName = arrMess3(1)
            LName = arrMess3(0)
        Else
            FName = ""
            LName = ""
        End If
        Pin = Trim(Format(arrMess2(3), ">"))
        Sex = Left(arrMess2(8), 1)
        If InStr(1, arrMess2(7), "^") > 0 Then
            arrMess3 = Split(arrMess2(7), "^")
            DOB = arrMess3(0)
        Else
            DOB = ""
        End If
        strTemp = "PID|||" & Pin & "^^^^PIN||" & LName & "^" & FName & "^^^^^^^^^^^" & _
        "||" & DOB & "|" & Trim(Format(Sex, ">"))
    End If
Next ctr
If Len(Trim(HL7Request)) = 0 Then HL7_PID = strTemp Else HL7_PID = HL7Request
End Function

Public Function HL7_ORC(mess As String, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrTemp3() As String
Dim ctr As Integer
Dim SampleID As String
If Len(Trim(HL7Request)) > 0 Then
    If InStr(1, HL7Request, vbCrLf) > 0 Then
        arrTemp2 = Split(HL7Request, vbCrLf)
        strTemp = ""
        For ctr = 0 To UBound(arrTemp2)
            arrTemp = Split(arrTemp2(ctr), "|")
            If ctr = 0 Then
                strTemp = "ORC|RE||" & arrTemp(3) & "|" & arrTemp(4) & "|" & "CM" & "||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||" & arrTemp(15)
            ElseIf ctr > 0 Then
                strTemp = strTemp & vbCrLf & "ORC|RE||" & arrTemp(3) & "|" & arrTemp(4) & "|" & "CM" & "||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||" & arrTemp(15)
            End If
        Next ctr
    Else
        arrTemp = Split(HL7Request, "|")
        strTemp = ""
        strTemp = "ORC|RE||" & arrTemp(3) & "|" & arrTemp(4) & "|" & "CM" & "||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||" & arrTemp(15)
    End If
Else
    arrTemp = Split(mess, vbCrLf)
    For ctr = 0 To UBound(arrTemp)
        If getASTMmsgType(arrTemp(ctr)) = "O" Then
            arrTemp2 = Split(arrTemp(ctr), "|")
            If InStr(1, arrTemp2(2), "^") > 0 Then
                arrTemp3 = Split(arrTemp2(2), "^")
                SampleID = arrTemp3(0)
            Else
                SampleID = ""
            End If
        End If
    Next ctr
    strTemp = ""
    strTemp = "ORC|RE||" & Trim(Format(SampleID, ">")) & "||CM||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||"
End If
HL7_ORC = strTemp
End Function

Public Function HL7_OBR(mess As String, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim StartDate, EndDate As String
Dim StrDate As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
Dim rstExam As ADODB.Recordset
arrTemp = Split(mess, vbCrLf)
For ctr = 0 To UBound(arrTemp)
    If getASTMmsgType(arrTemp(ctr)) = "O" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        StartDate = arrTemp2(7)
    ElseIf getASTMmsgType(arrTemp(ctr)) = "R" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
        If UBound(arrTemp) >= 12 Then EndDate = Left(arrTemp2(12), 14) Else EndDate = ""
    End If
Next ctr
If Len(Trim(HL7Request)) > 0 Then
    If InStr(1, HL7Request, vbCrLf) > 0 Then
        arrTemp2 = Split(HL7Request, vbCrLf)
        strTemp = ""
        For ctr = 0 To UBound(arrTemp2)
            arrTemp = Split(arrTemp2(ctr), "|")
            If ctr = 0 Then
                strTemp = "OBR|1|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|||" & StartDate & "|" & EndDate & "||||||" & arrTemp(14) & "|||||||||||||" & arrTemp(27)
            Else
                strTemp = strTemp & vbCrLf & "OBR|" & ctr + 1 & "|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|||" & StartDate & "|" & EndDate & "||||||" & arrTemp(14) & "|||||||||||||" & arrTemp(27)
            End If
        Next ctr
    Else
        arrTemp = Split(HL7Request, "|")
        strTemp = ""
        strTemp = "OBR|1|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|||" & StartDate & "|" & EndDate & "||||||" & arrTemp(14) & "|||||||||||||" & arrTemp(27)
    End If
Else
    strTemp = ""
    strTemp = "OBR|1||" & StrDate & "||||" & StartDate & "|" & EndDate & "||||||" & StartDate & "|||||||||||||^^^^^R"
End If
HL7_OBR = strTemp
End Function


Public Function HL7_OBX(mess As String, Optional myOBX As String = "", Optional myCon As ADODB.Connection) As String
Dim strTemp As String
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrTemp3 As Variant
Dim arrOBR() As String
Dim arrOBR2() As String
Dim arrOBR3() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim ctr3 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim getDateResult As Boolean
Dim mResult As String
Dim arrResult() As String
Dim rstExam As ADODB.Recordset
Dim rstTemp As ADODB.Recordset
On Error GoTo errFound
getDateResult = True
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbLf)
If InStr(1, myOBX, vbCrLf) > 0 Then
    arrOBR = Split(myOBX, vbCrLf)
    For ctr3 = 0 To UBound(arrOBR)
        arrOBR2 = Split(arrOBR(ctr3), "|")
        arrOBR3 = Split(arrOBR2(4), "^")
        Set rstTemp = myCon.Execute("select a.InstrumentID, a.ProfileName, b.ExamID, b.SortNum, c.InstExamName, c.DisplayName, c.Unit, c.HisExamCode from tbLabProfiles a , tbLabProfileExams b, tbCoLabExam c where a.ProfileID = b.ProfileID " & _
                        "and a.InstrumentID = '" & InstrumentID & "' and a.InstrumentID = b.InstrumentID and c.InstrumentID = a.InstrumentID and c.ExamID = b.ExamID and a.ProfileName = '" & arrOBR3(0) & "' order by b.SortNum")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            For ctr = 0 To rstTemp.RecordCount - 1
                strTemp = strTemp & "OBX|" & ctr + 1 & "|ST|" & rstTemp.Fields("HisExamCode").Value & "^" & rstTemp.Fields("DisplayName").Value & "||" & getStrResult(1, mess, rstTemp.Fields("InstExamName").Value) & "|" & getStrResult(2, mess, rstTemp.Fields("InstExamName").Value) & "|" & getStrResult(3, mess, rstTemp.Fields("InstExamName").Value) & "|" & getStrResult(4, mess, rstTemp.Fields("InstExamName").Value) & "|||F"
                If Not rstTemp.EOF Then rstTemp.MoveNext
            Next ctr
            strTemp = strTemp & "<SP>"
        End If
    Next ctr3
    HL7_OBX = strTemp
Else
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "|||F" & vbCrLf
            End If
            If Len(Trim(strEndString)) = 0 Then
                strEndString = "|||F" & vbCrLf
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrTemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrTemp3(3), ">")
            End If
            If InStr(arrTemp2(3), "!") > 0 Then
                arrResult = Split(arrTemp2(3), "!")
                mResult = arrResult(0)
            Else
                mResult = arrTemp2(3)
            End If
            Set rstExam = myCon.Execute("select * from tbCoLabExam where InstrumentID = '" & "IMMAGE" & "' and InstExamName = '" & ExamName & "'")
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & rstExam.Fields("HisExamCode") & "^" & ExamName & "||" & Trim(mResult) & "|" & arrTemp2(4) & "|" & arrTemp2(5) & "|" & arrTemp2(6) & strEndString
        End If
    Next ctr
    If Len(Trim(strTemp)) > 0 Then
        HL7_OBX = strTemp
    Else
        HL7_OBX = ""
    End If
End If
errFound:
    If Err.Number <> 0 Then
        HL7_OBX = ""
    End If
End Function

Private Function getStrResult(mArg As Integer, mess As String, searchString As String) As String
Dim arrMess() As String
Dim arrMess2() As String
Dim arrMess3() As String
Dim ctr As Integer
Dim myResult As String
Dim ExamName As String
myResult = ""
arrMess = Split(mess, vbLf)
    For ctr = 0 To UBound(arrMess)
        arrMess2 = Split(arrMess(ctr), "|")
        If Mid(arrMess(ctr), 3, 1) = "R" Then
            If InStr(1, arrMess2(2), "^") Then
                arrMess3 = Split(arrMess2(2), "^")
                ExamName = Format(arrMess3(3), ">")
                If Trim(ExamName) = Trim(searchString) Then
                    If mArg = 1 Then
                        myResult = arrMess2(3)
                    ElseIf mArg = 2 Then
                        myResult = arrMess2(4)
                    ElseIf mArg = 3 Then
                        myResult = arrMess2(5)
                    ElseIf mArg = 4 Then
                        myResult = arrMess2(6)
                    End If
                    Exit For
                End If
            End If
        End If
    Next ctr
    getStrResult = myResult
End Function
