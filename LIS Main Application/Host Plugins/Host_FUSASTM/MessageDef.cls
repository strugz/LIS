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
Dim getDateResult As Boolean
Dim HasResult As Boolean
Dim newDate As String
On Error GoTo errFound
getDateResult = False
HasResult = False
newDate = ""
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbCrLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCrLf
        ElseIf Mid(arrTemp(ctr), 3, 1) = "P" Then
            If HasResult Then
                If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
                getDateResult = False
                HasResult = False
                newDate = ""
            End If
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(strEndString)) = 0 Then
                strEndString = "||||||" & dateTemp & "|FUS2000" & vbCr
            End If
            ctr2 = ctr2 + 1
            If Len(Trim(arrTemp2(2))) > 0 Then
                
                ExamName = Format(Trim(arrTemp2(2)), ">")
            End If
            If InStr(1, arrTemp2(3), "^") > 0 Then
                arrtemp4 = Split(arrTemp2(3), "^")
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & arrtemp4(2) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
            ElseIf Trim(arrTemp2(3)) = "0" Then
            Else
                strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & arrTemp2(3) & "|" & arrTemp2(4) & "||" & arrTemp2(6) & strEndString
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
Dim arrtemp3 As Variant
Dim arrAgeSex() As String
Dim strTemp As String
Dim strTemp2 As String
Dim useOrder As Boolean
Dim strHeader As String
Dim mAge, mSex As String
Dim ctr As Integer
On Error GoTo errFound
arrTemp = Split(mess, vbCrLf)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
strTemp2 = ""
mAge = ""
mSex = ""
useOrder = False
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "P" Then
        strTemp = ""
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        If InStr(1, arrTemp2(5), "^") Then
            arrtemp3 = Split(arrTemp2(5), "^")
            If Len(Trim(arrtemp3(0)) & Trim(arrtemp3(1))) > 0 Then
                strTemp = strTemp & arrtemp3(0) & "," & arrtemp3(1) & "|" & arrTemp2(2) & "|"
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
            If Len(Trim(arrTemp2(5))) > 0 Then
                 If InStr(1, Trim(arrTemp2(7)), "^") > 0 Then
                 Else
                 End If
                strTemp = strTemp & Trim(arrTemp2(5)) & "||||" & Trim(arrTemp2(2)) & "|" & Trim(arrTemp2(3)) & "|||" & Trim(arrTemp2(7)) & "|" & Mid(Trim(arrTemp2(8)), 1, 1) & "|"
'                mAge = Trim(arrTemp2(10))
'                mSex = Trim(arrTemp2())
            Else
                strTemp = strTemp & Trim(arrTemp2(5)) & "||||" & Trim(arrTemp2(2)) & "|" & Trim(arrTemp2(3)) & "|||" & Trim(arrTemp2(7)) & "|" & Mid(Trim(arrTemp2(8)), 1, 1) & "|"
            End If
            strTemp = strTemp & Format(Date, "yyyyMMddHHmm") & "|" & Format(Date, "yyyyMMddHHmm") & "|"
        End If
        strTemp = strTemp & "||" & "<replacemyspecimenumber>" & "|"
        strTemp = strTemp & "|||||||||||"
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        arrTemp2 = Split(arrTemp(ctr), "|")
'        If useOrder Then
'            strTemp = Replace(strTemp, "<replacemyresult>", Trim(arrTemp2(2)))
'            useOrder = False
'        End If
        strTemp = Replace(strTemp, "<replacemyspecimenumber>", Trim(arrTemp2(2)))
        strTemp = strTemp & arrTemp2(15) & "|" & arrTemp2(16) & "|"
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
    Else
    End If
    TextDisplay = tempstr
End If
End Function

