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
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrtemp3 As Variant
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim getDateResult As Boolean
Dim myResult As String
On Error GoTo errFound
mess = PartMess(mess)
getDateResult = True
mess = Replace(mess, Chr(2), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
myResult = ""
arrTemp = Split(mess, vbCr)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 2, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "| & instrumentid & vbCr"
        ElseIf Mid(arrTemp(ctr), 1, 1) = "P" Then
            If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
            getDateResult = True
        ElseIf Mid(arrTemp(ctr), 1, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(strEndString)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & vbCr
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") > 0 Then
                arrtemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrtemp3(3), ">")
            End If
            'strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & arrTemp2(3) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
            myResult = arrTemp2(3)
            If Trim(myResult) = "" And UBound(arrTemp2) >= 6 Then myResult = arrTemp2(6)
            If UBound(arrTemp2) = 3 Then
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & myResult & "|" & "" & "||" & strEndString
            Else
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & myResult & "|" & arrTemp2(4) & "||" & strEndString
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
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrtemp3() As String
Dim arrTempC() As String
Dim arrTempO() As String
Dim arrPtCal() As String
Dim arrOrder() As String
Dim myComment As String
Dim strTemp As String
Dim strHeader As String
Dim ctr As Integer
On Error GoTo errFound
myComment = ""
mess = PartMess(mess)
mess = Replace(mess, Chr(2), "")
arrTemp = Split(mess, vbCr)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 1, 1) = "P" Then
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        If UBound(arrTemp2) = 1 Then
            strTemp = strTemp & "<name>" & "|" & "" & "|"
            strTemp = strTemp & "||" & "" & "|" & ""
            strTemp = strTemp & "|" & "" & "|||" & "" & "||||||~?|?~" & vbCrLf
        Else
            If InStr(1, arrTemp2(5), "^") Then
                arrtemp3 = Split(arrTemp2(5), "^")
                If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
                    strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & arrTemp2(2) & "|"
                Else
                    If Len(Trim(arrTemp2(2))) > 0 Then
                        strTemp = strTemp & arrTemp2(2) & "|" & arrTemp2(2) & "|"
                    Else
                        strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & arrTemp2(2) & "|"
                    End If
                End If
            Else
                
                strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
            End If
            strTemp = strTemp & "||" & arrTemp2(2) & "|" & arrTemp2(3)
            strTemp = strTemp & "|" & Format(formatDT(arrTemp2(7), 1), "mm/dd/yyyy") & "|||" & arrTemp2(8) & "||||||~?|?~" & vbCrLf
        End If
    ElseIf Mid(arrTemp(ctr), 1, 1) = "C" Then
        arrTempC = Split(arrTemp(ctr), "|")
        myComment = arrTempC(3)
        strTemp = Replace(strTemp, "?~", myComment)
    ElseIf Mid(arrTemp(ctr), 1, 1) = "R" Then
        If Mid(arrTemp(ctr), 3, 2) = "1|" Then
            arrTempO = Split(arrTemp(ctr), "|")
            strTemp = Replace(strTemp, "~?", arrTempO(10))
        End If
    ElseIf Mid(arrTemp(ctr), 1, 1) = "O" Then
        If InStr(1, strTemp, "<name>") > 0 Then
            arrOrder = Split(arrTemp(ctr), "|")
            strTemp = Replace(strTemp, "<name>", arrOrder(15))
        End If
    End If
Next ctr
strTemp = Replace(strTemp, "~?", "")
strTemp = Replace(strTemp, "?~", "")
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

Private Function PartMess(mess As String) As String
Dim tempstr As String
Dim tempStrAll As String
Dim start As Integer
Dim done As Boolean
done = False
tempStrAll = ""
tempstr = mess
Do While done = False
    start = InStr(1, tempstr, Chr(23))
    If start = 0 Then
        done = True
        tempStrAll = tempStrAll & tempstr
    Else
        tempStrAll = tempStrAll & Mid(tempstr, 1, start - 1)
        tempstr = Mid(tempstr, start + 7)
    End If
Loop
PartMess = tempStrAll
End Function
