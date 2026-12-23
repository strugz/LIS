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
            strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
        ElseIf Mid(arrTemp(ctr), 3, 1) = "P" Then
            If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
            getDateResult = True
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(StrDate)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & "" & vbCr
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrtemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrtemp3(3), ">")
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
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrtemp3 As Variant
Dim strTemp As String
Dim strHeader As String
Dim ctr As Integer
Dim getOrderInfo As Boolean
Dim arrOrder() As String
Dim NameReplace As String
Dim OrgValue As String
Dim tPatientID As String
NameReplace = ""
OrgValue = ""
getOrderInfo = False
On Error GoTo errFound
arrTemp = Split(mess, vbLf)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "P" Then
        getOrderInfo = True
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Len(Trim(Mid(arrTemp2(2), 1, Len(arrTemp2(2)) - 5))) > 0 Then
            arrtemp3 = Trim(Mid(arrTemp2(2), 1, Len(arrTemp2(2)) - 5))
            If Len(Trim(arrtemp3)) > 0 Then
                NameReplace = "~!" & Format(arrtemp3, ">") & "!~"
                OrgValue = Format(arrtemp3, ">")
                strTemp = strTemp & NameReplace & "|" & "<SPECIMENID>" & "|"
            Else
                If Len(Trim(arrTemp2(2))) > 0 Then
                    strTemp = strTemp & arrTemp2(2) & "|" & "" & "|"
                Else
                    strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
                End If
            End If
        Else
            strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
        End If
        tPatientID = arrtemp3
        strTemp = strTemp & "||" & "<SPECIMENID>" & "|"
        strTemp = strTemp & "|||||||||||" & vbCrLf
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        getOrderInfo = False
        arrOrder = Split(arrTemp(ctr), "|")
        If Len(Trim(arrOrder(2))) > 0 Then
            If hasNumeric(arrOrder(2)) Then
                strTemp = Replace(strTemp, NameReplace, OrgValue)
                strTemp = Replace(strTemp, "<SPECIMENID>", Format(arrOrder(2), ">"))
            Else
                strTemp = Replace(strTemp, NameReplace, Format(arrOrder(2), ">") & "," & OrgValue)
                strTemp = Replace(strTemp, "<SPECIMENID>", "")
            End If
        Else
            strTemp = Replace(strTemp, NameReplace, OrgValue)
        End If
        NameReplace = ""
        OrgValue = ""
    End If
Next ctr
strTemp = Mid(strTemp, 1, Len(strTemp) - 1)
segment_OBI = strTemp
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

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempstr As String
Dim tempstr2 As String
Dim ctr2 As Integer
Dim myArr() As String
ctr2 = 1
If Len(Trim(myMessage)) > 0 Then
    myArr = Split(myMessage, "|")
    tempstr2 = ctr2 & "H|\!~"
    ctr2 = ctr2 + 1
    tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
    tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "!" & myArr(27) & "!" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "!!|" & Left(myArr(24), 1) & "|||||||||||||||||"
    ctr2 = ctr2 + 1
    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
    tempstr2 = ctr2 & "O|" & "1" & "|" & myArr(1) & "||!!!" & myArr(4) & "|||||||||||Whole blood"
    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
    ctr2 = ctr2 + 1
    tempstr2 = ctr2 & "L|1|N"
    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf & Chr(4)
End If
ProcessRequest = tempstr


'ElseIf MessageFormat = "ASTM" Then
'    tempstr2 = ctr2 & "H|\^&"
'    ctr2 = ctr2 + 1
'    tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
'    tempstr2 = ctr2 & "P|1||" & myPIN & "||" & myLName & "^" & myFname & "^" & myMName & "||" & myDOB & "^^|" & mySex & "|||||||||||||||||"
'    ctr2 = ctr2 + 1
'    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
''    If InStr(1, myTests, vbCrLf) Then
'        arrTests = Split(myTests, vbCrLf)
'        ctr3 = 1
'        For ctr = 0 To UBound(arrTests)
'            arrTests2 = Split(arrTests(ctr), "^")
'            Set rstTemp = myConnection.Execute("select a.profilename, b.examid, b.group, c.InstExamName from " & _
'                "tblabprofiles a, tblabprofileexams b, tbcolabexam c where " & _
'                "a.Instrumentid = '" & InstrumentID & "' and a.instrumentid = b.Instrumentid " & _
'                "and a.Instrumentid = c.InstrumentID and a.profileid= b.profileid and b.ExamID = c.ExamID " & _
'                "and a.ProfileName ='" & arrTests2(0) & "'")
'            If rstTemp.RecordCount > 1 Then
'                rstTemp.MoveFirst
'                Do While Not rstTemp.EOF
'                    If Len(Trim(multiTest)) = 0 Then
'                        multiTest = "^^^" & rstTemp("InstExamName").Value & "^^N"
'                    Else
'                        multiTest = multiTest & "\" & "^^^" & rstTemp("InstExamName").Value & "^^N"
'                    End If
'
''                    tempStr2 = ctr2 & "O|" & ctr3 & "|" & Right(mySampleID, Len(mySampleID) - 2) & "^^^^||^^^" & rstTemp("InstExamName").Value & "^^N|R||" & myDate & "||||N||||S|||1^1.00"
''                    tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
''                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
''                    ctr3 = ctr3 + 1
'                    rstTemp.MoveNext
'                Loop
''                tempStr2 = ctr2 & "O|" & ctr3 & "|" & Right(mySampleID, Len(mySampleID) - 2) & "^^^^||" & multiTest & "|R||" & myDate & "||||N||||S|||1^1.00"
''                tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
''                If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
''                ctr3 = ctr3 + 1
'            ElseIf rstTemp.RecordCount = 1 Then
'                    If Len(Trim(multiTest)) = 0 Then
'                        multiTest = "^^^" & rstTemp("InstExamName").Value & "^^N"
'                    Else
'                        multiTest = multiTest & "\" & "^^^" & rstTemp("InstExamName").Value & "^^N"
'                    End If
''                    tempStr2 = ctr2 & "O|" & ctr3 & "|" & Right(mySampleID, Len(mySampleID) - 2) & "^^^^||^^^" & rstTemp("InstExamName").Value & "^^N|R||" & myDate & "||||N||||S|||1^1.00"
''                    tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
''                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
''                    ctr3 = ctr3 + 1
'            End If
'        Next ctr
'        tempstr2 = ctr2 & "O|" & ctr3 & "|" & mySampleID & "^" & myRack & "^" & myCass & "^^||" & multiTest & "|R||" & myDate & "||||" & myTrans & "||||S|||1^1.00"
'        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
'        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
'        ctr3 = ctr3 + 1
'
'        ' rstTemp.Close
'    tempstr2 = ctr2 & "L|1|N"
'    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf & Chr(4)
''    Debug.Print tempStr
'End If
'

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


