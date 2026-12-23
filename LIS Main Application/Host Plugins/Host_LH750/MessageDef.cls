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
Dim StrDate As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp As Variant
On Error GoTo errFound
    ctr2 = 0
    If InStr(1, mess, "DATE") > 0 Then
        StrDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
        If Not IsDate(StrDate) Then StrDate = CStr(Now)
    Else
        StrDate = CStr(Now)
    End If
    If Year(StrDate) = "1899" Then StrDate = Format(Now, "mm/dd/yyyy") & " " & Format(StrDate, "HH:mm:ss")
    StrDate = Format(StrDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCr
    strTemp = ""
    arrTemp = Split(Exams, ",")
    For ctr = 0 To UBound(arrTemp) - 1
        If InStr(1, mess, arrTemp(ctr) & " ") > 0 Then
            ctr2 = ctr2 + 1
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & getStrResult(1, mess, arrTemp(ctr)) & "|" & "" & "||" & getStrResult(2, mess, arrTemp(ctr)) & strEndString
        End If
    Next ctr
    If Len(Trim(strTemp)) > 0 Then segment_OBX = strTemp Else segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
End Property

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim mName As String
Dim SampleID As String
Dim ctr As Integer
Dim strTemp As String
On Error GoTo errFound
If Len(getStrResult(0, mess, "PLN") & getStrResult(0, mess, "PFN")) > 0 Then
   mName = getStrResult(0, mess, "PLN") & ", " & getStrResult(0, mess, "PFN")
Else
    If Len(getStrResult(1, mess, "ID1")) > 0 Then
        mName = getStrResult(0, mess, "ID1")
    Else
        If Len(getStrResult(1, mess, "PID ")) > 0 Then
            mName = getStrResult(0, mess, "PID ")
        Else
            mName = getStrResult(0, mess, "CASSPOS")
        End If
    End If
End If

If Len(getStrResult(1, mess, "ID1")) > 0 Then
    If getStrResult(1, mess, "ID1") = "-----------" Then
        If Len(getStrResult(1, mess, "PID1 ")) > 0 Then
            SampleID = getStrResult(0, mess, "PID1 ")
        Else
            SampleID = getStrResult(0, mess, "CASSPOS")
        End If
    Else
        SampleID = getStrResult(0, mess, "ID1")
    End If
Else
    If Len(getStrResult(1, mess, "PID ")) > 0 Then
        SampleID = getStrResult(0, mess, "PID ")
    ElseIf Len(getStrResult(1, mess, "PID1 ")) > 0 Then
        SampleID = getStrResult(0, mess, "PID1 ")
    Else
        SampleID = getStrResult(0, mess, "CASSPOS")
    End If
End If


strTemp = ""
strTemp = "ORI|" & InstrumentID & "|" 'Instrument ID
strTemp = strTemp & mName & "|" 'Name / Patient ID
strTemp = strTemp & SampleID & "|" 'Sample ID Number
strTemp = strTemp & getStrResult(1, mess, "CASSPOS") & "|" 'Rack Number
strTemp = strTemp & getStrResult(1, mess, "CASSPOS") & "|" 'Tube Position
strTemp = strTemp & getStrResult(1, mess, "SEQUENCE") & "|" 'Sequence Number
strTemp = strTemp & getStrResult(1, mess, "PID") & "|" 'Patient ID
strTemp = strTemp & getStrResult(1, mess, "BIRTH") & "|" 'Birthdate
strTemp = strTemp & "" & "|" 'Room
strTemp = strTemp & "" & "|" 'Age
strTemp = strTemp & getStrResult(1, mess, "SEX") & "|" 'Sex
strTemp = strTemp & "" & "|" 'Specimen
strTemp = strTemp & "" & "|" 'Reserve 6 - definitive
strTemp = strTemp & getStrResult(1, mess, "PHYSICIAN") & "|" 'Doctor
strTemp = strTemp & "" & "|" 'Civil Status
strTemp = strTemp & "" & "|" 'Reserve 9
strTemp = strTemp & "|" 'Reserve 10
strTemp = strTemp & "" 'Reserve 11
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

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Private Sub Class_Initialize()
    mInstrumentID = GetSetting("Lab-I", "Host_LH750", "InstrumentID", "LH750")
End Sub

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

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim myArr() As String
Dim tempStr As String
Dim tempStr2 As String
If Len(Trim(myMessage)) > 0 Then
    myArr = Split(myMessage, "|")
    tempStr = Chr(1) & "07" & vbCrLf _
              & "WLAD" & vbCrLf _
              & "ID " & Left(myArr(22), 16) & vbCrLf _
              & "PL " & Replace(Left(myArr(26), 16), Chr(209), "N") & vbCrLf _
              & "PF " & Replace(Left(myArr(27), 16), Chr(209), "N") & vbCrLf
    If Len(Trim(myArr(25))) > 0 And IsDate(myArr(25)) Then
        tempStr2 = Format(myArr(25), "mm/dd/yyyy")
        If DateDiff("yyyy", tempStr2, Now) <= 120 Then
            tempStr = tempStr & "BD " & Mid(tempStr2, 1, 2) & "/" & Mid(tempStr2, 4, 2) & "/" & Mid(tempStr2, 7, 4) & vbCrLf
        End If
    End If
    Select Case Trim(myArr(24))
        Case "MALE"
            tempStr = tempStr & "SX M" & vbCrLf
        Case "FEMALE"
            tempStr = tempStr & "SX F" & vbCrLf
        Case Else
            tempStr = tempStr & "SX U" & vbCrLf
    End Select
    tempStr = tempStr & "TS " & myArr(4) & "," & myArr(1) & "," & vbCrLf & vbCrLf _
              & "-------------" & vbCrLf
    tempStr = tempStr & String(256 - Len(tempStr), " ")
    tempStr = "01" & Chr(2) & "01" & tempStr & CRC16_CCITT_M(tempStr) & Chr(3)
End If
ProcessRequest = tempStr
End Function

