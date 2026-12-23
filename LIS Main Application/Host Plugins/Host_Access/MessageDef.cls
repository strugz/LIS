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
                NameReplace = "~!" & arrtemp3 & "!~"
                OrgValue = arrtemp3
                strTemp = strTemp & NameReplace & "|" & "" & "|"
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
        strTemp = strTemp & "||" & "" & "|"
        strTemp = strTemp & "|||||||||||" & vbCrLf
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        getOrderInfo = False
        arrOrder = Split(arrTemp(ctr), "|")
        If Len(Trim(arrOrder(2))) > 0 Then
            strTemp = Replace(strTemp, NameReplace, Format(arrOrder(2) & "," & OrgValue, ">"))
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
tempstr = ""
If segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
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
