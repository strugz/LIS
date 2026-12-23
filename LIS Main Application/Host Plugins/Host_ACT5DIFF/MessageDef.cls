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
Dim arrResult() As String
Dim arrExams() As String
Dim strEndString As String
Dim strDate As String
Dim dateTemp As String
On Error GoTo errFound
If GetSetting("Lab-I", "Host_ACT5DIFF", "Format", "OV") = "OV" Then
    strTemp = ""
    arrResult = Split(mess, vbCr)
    arrExams = Split(Exams, ",")
    strDate = Format(ConvDate(arrResult(3)), "YYYYMMddHHmmss")
    dateTemp = Format(Now, "YYYYMMddHHmmss")
    If Len(Trim(strDate)) > 0 Then
        strEndString = "||||||" & strDate & "|" & InstrumentID & "" & vbCrLf
    Else
        strEndString = "||||||" & dateTemp & "|" & InstrumentID & "" & vbCrLf
    End If
    strTemp = strTemp & "OBX|1|ST|" & arrExams(0) & "||" & Left(arrResult(4), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|2|ST|" & arrExams(1) & "||" & Left(arrResult(5), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|3|ST|" & arrExams(2) & "||" & Left(arrResult(6), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|4|ST|" & arrExams(3) & "||" & Left(arrResult(7), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|5|ST|" & arrExams(4) & "||" & Left(arrResult(8), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|6|ST|" & arrExams(5) & "||" & Left(arrResult(11), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|7|ST|" & arrExams(6) & "||" & Left(arrResult(12), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|8|ST|" & arrExams(7) & "||" & Left(arrResult(13), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|9|ST|" & arrExams(8) & "||" & Left(arrResult(14), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|10|ST|" & arrExams(9) & "||" & Left(arrResult(15), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|11|ST|" & arrExams(10) & "||" & Left(arrResult(16), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|12|ST|" & arrExams(11) & "||" & Left(arrResult(17), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|13|ST|" & arrExams(12) & "||" & Left(arrResult(18), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|14|ST|" & arrExams(13) & "||" & Left(arrResult(19), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|15|ST|" & arrExams(14) & "||" & Left(arrResult(20), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|16|ST|" & arrExams(15) & "||" & Left(arrResult(25), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|17|ST|" & arrExams(16) & "||" & Left(arrResult(26), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|18|ST|" & arrExams(17) & "||" & Left(arrResult(27), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|19|ST|" & arrExams(18) & "||" & Left(arrResult(28), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|20|ST|" & arrExams(19) & "||" & Left(arrResult(29), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|21|ST|" & arrExams(20) & "||" & Left(arrResult(30), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|22|ST|" & arrExams(21) & "||" & Left(arrResult(31), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|23|ST|" & arrExams(22) & "||" & Left(arrResult(33), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|24|ST|" & arrExams(23) & "||" & Left(arrResult(34), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|25|ST|" & arrExams(24) & "||" & Left(arrResult(35), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|26|ST|" & arrExams(25) & "||" & Left(arrResult(36), 5) & "|" & "" & "||" & "" & strEndString
    If Len(Trim(strTemp)) > 0 Then
        segment_OBX = strTemp
    Else
        segment_OBX = "ERRCONV"
    End If
ElseIf GetSetting("Lab-I", "Host_ACT5DIFF", "Format", "OV") = "CP" Then
    strTemp = ""
    arrResult = Split(mess, vbCr)
    arrExams = Split(Exams, ",")
    strDate = Format(ConvDate(arrResult(5)), "YYYYMMddHHmmss")
    dateTemp = Format(Now, "YYYYMMddHHmmss")
    If Len(Trim(strDate)) > 0 Then
        strEndString = "||||||" & strDate & "|" & InstrumentID & "" & vbCrLf
    Else
        strEndString = "||||||" & dateTemp & "|" & InstrumentID & "" & vbCrLf
    End If
    strTemp = strTemp & "OBX|1|ST|" & arrExams(0) & "||" & Left(arrResult(6), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|2|ST|" & arrExams(1) & "||" & Left(arrResult(7), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|3|ST|" & arrExams(2) & "||" & Left(arrResult(8), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|4|ST|" & arrExams(3) & "||" & Left(arrResult(9), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|5|ST|" & arrExams(4) & "||" & Left(arrResult(10), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|6|ST|" & arrExams(5) & "||" & Left(arrResult(13), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|7|ST|" & arrExams(6) & "||" & Left(arrResult(14), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|8|ST|" & arrExams(7) & "||" & Left(arrResult(15), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|9|ST|" & arrExams(8) & "||" & Left(arrResult(16), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|10|ST|" & arrExams(9) & "||" & Left(arrResult(17), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|11|ST|" & arrExams(10) & "||" & Left(arrResult(18), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|12|ST|" & arrExams(11) & "||" & "" & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|13|ST|" & arrExams(12) & "||" & "" & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|14|ST|" & arrExams(13) & "||" & "" & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|15|ST|" & arrExams(14) & "||" & "" & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|16|ST|" & arrExams(15) & "||" & Left(arrResult(27), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|17|ST|" & arrExams(16) & "||" & Left(arrResult(28), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|18|ST|" & arrExams(17) & "||" & Left(arrResult(29), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|19|ST|" & arrExams(18) & "||" & Left(arrResult(30), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|20|ST|" & arrExams(19) & "||" & Left(arrResult(31), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|21|ST|" & arrExams(20) & "||" & Left(arrResult(32), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|22|ST|" & arrExams(21) & "||" & Left(arrResult(33), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|23|ST|" & arrExams(22) & "||" & Left(arrResult(35), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|24|ST|" & arrExams(23) & "||" & Left(arrResult(36), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|25|ST|" & arrExams(24) & "||" & Left(arrResult(37), 5) & "|" & "" & "||" & "" & strEndString
    strTemp = strTemp & "OBX|26|ST|" & arrExams(25) & "||" & Left(arrResult(38), 5) & "|" & "" & "||" & "" & strEndString
    If Len(Trim(strTemp)) > 0 Then
        segment_OBX = strTemp
    Else
        segment_OBX = "ERRCONV"
    End If
End If
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim strTemp As String
Dim strHeader As String
Dim arrTemp() As String
On Error GoTo errFound
If GetSetting("Lab-I", "Host_ACT5DIFF", "Format", "OV") = "OV" Then
    strTemp = ""
    strHeader = "ORI|" & InstrumentID & "|"
    arrTemp = Split(mess, vbCr)
    strTemp = strHeader & Trim(arrTemp(2)) & "|" & Trim(arrTemp(2)) & "|" & "||" & Trim(arrTemp(2)) & "|" & "|||||||||||"
    segment_OBI = strTemp
ElseIf GetSetting("Lab-I", "Host_ACT5DIFF", "Format", "OV") = "CP" Then
    strTemp = ""
    strHeader = "ORI|" & InstrumentID & "|"
    arrTemp = Split(mess, vbCr)
    strTemp = strHeader & Trim(arrTemp(3)) & "|" & Trim(arrTemp(2)) & "|" & "||" & Trim(arrTemp(2)) & "|" & "|||||||||||"
    segment_OBI = strTemp
End If
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Property Get QueryMode() As Boolean
    QueryMode = mQueryMode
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
    ProcessRequest = ""
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
    ProcessHostQuery = ""
End Function

Public Function Flags(mTrans As Integer, mString As String) As String
Dim tempstr As String
Dim tempArrStr() As String
If mTrans = 1 Then 'Receipt Flaggings
ElseIf mTrans = 2 Then 'Message Type
    tempstr = mString
    tempstr = Mid(tempstr, InStr(1, tempstr, Chr(2)) + 1, 1)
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
