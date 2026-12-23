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
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim arrtemp4() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim TempResult As String
Dim tempFlag As String
Dim getDateResult As Boolean
On Error GoTo errFound
mess = Replace(mess, Chr(5), "")
getDateResult = True
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr & vbLf
        ElseIf Mid(arrTemp(ctr), 3, 1) = "P" Then
            If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
            getDateResult = True
        ElseIf Mid(arrTemp(ctr), 3, 1) = "C" Then
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & "COMMENT" & "||" & "" & "|" & "" & "||" & arrTemp2(3) & strEndString
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr & vbLf
            Else
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr & vbLf
            End If
            If Len(Trim(StrDate)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & "" & vbCr & vbLf
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrtemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrtemp3(3), ">") & Format(arrtemp3(4), ">")
            End If
            If InStr(1, arrTemp2(3), "^") Then
                arrtemp4 = Split(arrTemp2(3), "^")
                TempResult = arrtemp4(0)
                tempFlag = arrtemp4(1)
            Else
                TempResult = arrTemp2(3)
            End If
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & TempResult & "|" & arrTemp2(4) & "||" & tempFlag & strEndString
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
Dim arrTemp2() As String
Dim arrtemp3() As String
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
'        strTemp = ""
'        strTemp = strTemp & strHeader
'        arrTemp2 = Split(arrTemp(ctr), "|")
'        If UBound(arrTemp2) >= 5 Then
'            If InStr(1, arrTemp2(5), "!") Then
'                arrtemp3 = Split(arrTemp2(5), "!")
'                If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
'                    If InStr(1, arrTemp2(3), "-") > 0 Then
'                        strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & Mid(arrTemp2(3), InStr(1, arrTemp2(3), "-") + 1) & "|"
'                    Else
'                        strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & arrTemp2(3) & "|"
'                    End If
'                    useOrder = False
'                Else
'                    If Len(Trim(arrTemp2(2))) > 0 Then
'                        strTemp = strTemp & arrTemp2(2) & "|" & arrTemp2(2) & "|"
'                        useOrder = False
'                    Else
'                        strTemp = strTemp & "<replacemyresult>" & "|" & arrTemp2(2) & "|"
'                        useOrder = True
'                    End If
'                End If
'            Else
'                strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
'            End If
'            If InStr(1, arrTemp2(3), "-") > 0 Then
'                strTemp = strTemp & "||" & Mid(arrTemp2(3), InStr(1, arrTemp2(3), "-") + 1) & "|"
'            Else
'                strTemp = strTemp & "||" & arrTemp2(3) & "|"
'            End If
'            strTemp = strTemp & "|||||||||||" & vbCrLf
'        Else
'            strTemp = strTemp & Mid(arrTemp2(3), 1, InStr(1, arrTemp2(3), Chr(13)) - 1)
'        End If
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        strTemp = ""
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
'        If useOrder Then
'            strTemp = Replace(strTemp, "<replacemyresult>", Trim(arrTemp2(2)))
'            useOrder = False
'        End If
'       strTemp = Replace(strTemp, "<replacemyspecimenumber>", Trim(arrTemp2(2)))
        strTemp = strTemp & Trim(arrTemp2(2)) & "|" 'Name/PatientID/SampleID
        strTemp = strTemp & Trim(arrTemp2(2)) & "|"  'Sample ID
        If InStr(1, arrTemp2(3), "-") > 0 Then
            arrtemp3 = Split(arrTemp2(3), "-")
            If UBound(arrtemp3) >= 4 Then
                strTemp = strTemp & "|" 'Rack Number
                strTemp = strTemp & Val(arrtemp3(1)) & "|" 'Tube Position
                strTemp = strTemp & "|||||||||||||" & vbCrLf
            End If
        End If
    ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
        If Len(Trim(strTemp)) > 0 Then
            strTemp2 = strTemp2 & strTemp
            strTemp = ""
        End If
'    ElseIf Mid(arrTemp(ctr), 3, 1) = "C" Then
'        arrTemp2 = Split(arrTemp(ctr), "|")
'        'strTemp = strTemp & Trim(arrTemp2(16)) & "," & Trim(arrTemp2(17)) & "," & Trim(arrTemp2(18)) & "|" 'Name / Patient ID
'        strTemp = strTemp & "|" 'Sample ID Number
'        strTemp = strTemp & "|" 'Rack Number
'        strTemp = strTemp & "" & "|" 'Tube Position
'        strTemp = strTemp & "|" 'Sequence Number
'        strTemp = strTemp & "|"  'Patient ID
'        strTemp = strTemp & "|" 'Birthdate
'        strTemp = strTemp & "|"  'Room
'        strTemp = strTemp & "|"  'Age
'        strTemp = strTemp & "|"  'Sex
'        strTemp = strTemp & "|"  'Specimen
'        strTemp = strTemp & "|" 'Reserve 6 - definitive
'        strTemp = strTemp & "|"  'Doctor
'        strTemp = strTemp & "|" 'Reserve 8
'        strTemp = strTemp & "|" 'Reserve 9
'        strTemp = strTemp & "|" 'Operator
'        strTemp = strTemp & "|" & arrTemp2(3)   'Comments
'        strTemp2 = strTemp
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
Dim ctr2 As Integer
Dim ctr3 As Integer
Dim msgArr() As String
Dim myArr() As String
Dim SPArr() As String
Dim SPCtr As Integer
Dim PSeqNumCtr As Integer
Dim OSeqNumCtr As Integer
Dim PrevPID As String
ctr2 = 1

If Len(Trim(myMessage)) > 0 Then
    If InStr(1, myMessage, "<SP>") > 0 Then
        SPArr() = Split(myMessage, "<SP>")
        If GetSetting(App.Title, "Settings", "CheckProcReq", "1") = "1" Then
            tempstr2 = ctr2 & "H|\!~"
            tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
            For SPCtr = 0 To UBound(SPArr)
                msgArr = Split(SPArr(SPCtr), vbCrLf)
                For ctr3 = 0 To UBound(msgArr) - 1
                    If Len(msgArr(ctr3)) > 0 Then
                        myArr = Split(msgArr(ctr3), "|")
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID <> myArr(22) Then
                            PSeqNumCtr = PSeqNumCtr + 1
                            tempstr2 = ctr2 & "P|" & PSeqNumCtr & "||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID = myArr(22) Then OSeqNumCtr = OSeqNumCtr + 1 Else OSeqNumCtr = 1
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "!" & "||!!!" & myArr(4) & "|||||||||||Whole blood"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        PrevPID = myArr(22)
                    End If
                Next
            Next
            If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
            tempstr2 = ctr2 & "L|1|N"
            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        Else
            For SPCtr = 0 To UBound(SPArr)
                ctr2 = 1
                OSeqNumCtr = 0
                msgArr = Split(SPArr(SPCtr), vbCrLf)
                For ctr3 = 0 To UBound(msgArr) - 1
                    If Len(msgArr(ctr3)) > 0 Then
                        myArr = Split(msgArr(ctr3), "|")
                        tempstr2 = ctr2 & "H|\!~"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID <> myArr(22) Then
                            tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        OSeqNumCtr = OSeqNumCtr + 1
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "!" & "||!!!" & myArr(4) & "|||||||||||Whole blood"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        tempstr2 = ctr2 & "L|1|N"
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
                        PrevPID = myArr(22)
                    End If
                Next
                PrevPID = ""
            Next
        End If
    Else
        msgArr = Split(myMessage, vbCrLf)
        tempstr2 = ctr2 & "H|\!~|||LIS^01^3.1|||||||||" & Format(Now, "yyyymmddHhmmss")
        tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        OSeqNumCtr = 0
        For ctr3 = 0 To UBound(msgArr) - 1
            If Len(msgArr(ctr3)) > 0 Then
                myArr = Split(msgArr(ctr3), "|")
                If PrevPID <> myArr(22) Then
                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                    tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
                    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                End If
                If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                OSeqNumCtr = OSeqNumCtr + 1
                tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "!" & "||!!!" & myArr(4) & "|||||||||||Whole blood"
                tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                PrevPID = myArr(22)
            End If
        Next
        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
        tempstr2 = ctr2 & "L|1|N"
        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
    End If
End If
ProcessRequest = tempstr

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
        rtrnSampleID = IIf(Len(Trim(rtrnSampleID)) = 0, Mid(ArryQ(2), InStr(1, ArryQ(2), "^") + 1), rtrnSampleID & "|" & Mid(ArryQ(2), InStr(1, ArryQ(2), "^") + 1))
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

