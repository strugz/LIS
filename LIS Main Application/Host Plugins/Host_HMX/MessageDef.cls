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
    If getStrResult(1, mess, "ID1") = "----------------" Then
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
strTemp = strTemp & GetComments(mess) 'Comment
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
    TextDisplay = tempstr & vbCrLf & Replace(Replace(GetComments(message), "^", vbCrLf), "~", vbCrLf & vbCrLf)
End If
End Function

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim myArr() As String
Dim tempstr As String
Dim tempStr2 As String
If Len(Trim(myMessage)) > 0 Then
    myArr = Split(myMessage, "|")
    '& "I2 " & Left(myArr(22), 16) & vbCrLf
    tempstr = Chr(1) & "05" & vbCrLf _
              & "WLAD" & vbCrLf _
              & "I2 " & Left(Replace(myArr(26), Chr(209), "N") & "," & Replace(myArr(27), Chr(209), "N"), 16) & vbCrLf
'              & "U1 " & Replace(Left(myArr(26), 16), Chr(209), "N") & vbCrLf _
'              & "U2 " & Replace(Left(myArr(27), 16), Chr(209), "N") & vbCrLf
    If Len(Trim(myArr(25))) > 0 And IsDate(myArr(25)) Then
        tempStr2 = Format(myArr(25), "mm/dd/yyyy")
        If DateDiff("yyyy", tempStr2, Now) <= 120 Then
            tempstr = tempstr & "BD " & Mid(tempStr2, 1, 2) & "/" & Mid(tempStr2, 4, 2) & "/" & Mid(tempStr2, 7, 4) & vbCrLf
        End If
    End If
    Select Case Trim(myArr(24))
        Case "MALE"
            tempstr = tempstr & "SX M" & vbCrLf
        Case "FEMALE"
            tempstr = tempstr & "SX F" & vbCrLf
        Case Else
            tempstr = tempstr & "SX U" & vbCrLf
    End Select
    tempstr = tempstr & "TS " & myArr(4) & "," & myArr(1) & "," & vbCrLf & vbCrLf _
              & "-------------" & vbCrLf
    tempstr = tempstr & String(256 - Len(tempstr), " ")
    tempstr = "01" & Chr(2) & "01" & tempstr & CRC16_CCITT_M(tempstr) & Chr(3)
End If
ProcessRequest = tempstr
End Function

Private Function GetComments(myMessage As String) As String
Dim GetDef As Boolean
Dim GetSus As Boolean
Dim GetCon As Boolean
Dim tempDef As String
Dim tempSus As String
Dim tempCon As String
Dim arrTemp() As String
Dim ctr As Long
Dim tempstr As String
tempstr = ""
tempDef = ""
tempSus = ""
tempCon = ""
GetDef = Val(GetSetting("Lab-I", "Host_HMX", "GetDefinitive", "0"))
GetSus = Val(GetSetting("Lab-I", "Host_HMX", "GetSuspect", "0"))
GetCon = Val(GetSetting("Lab-I", "Host_HMX", "GetCondition", "0"))
If GetDef Or GetSus Or GetCon Then
    If Len(Trim(myMessage)) > 0 Then
        arrTemp = Split(Replace(myMessage, Chr$(13), ""), Chr(10))
        For ctr = 0 To UBound(arrTemp)
            If GetDef Then
                If Left(arrTemp(ctr), 8) = "DEFINIT " Then
                    If Len(tempDef) = 0 Then
                        tempDef = "DEFINITIVE FLAGS" & "^" & Mid(arrTemp(ctr), 9)
                    Else
                        tempDef = tempDef & "^" & Mid(arrTemp(ctr), 9)
                    End If
                End If
            End If
            If GetSus Then
                If Left(arrTemp(ctr), 8) = "SUSPECT " Then
                    If Len(tempSus) = 0 Then
                        tempSus = "SUSPECT FLAGS" & "^" & Mid(arrTemp(ctr), 9)
                    Else
                        tempSus = tempSus & "^" & Mid(arrTemp(ctr), 9)
                    End If
                End If
            End If
            If GetCon Then
                If Left(arrTemp(ctr), 10) = "CONDITION " Then
                    If Len(tempCon) = 0 Then
                        tempCon = "CONDITIONAL FLAGS" & "^" & Mid(arrTemp(ctr), 11)
                    Else
                        tempCon = tempCon & "^" & Mid(arrTemp(ctr), 11)
                    End If
                End If
            End If
        Next ctr
        tempstr = tempDef
        If Len(Trim(tempstr)) = 0 Then
            tempstr = tempSus
        Else
            If Len(Trim(tempSus)) > 0 Then
                tempstr = tempstr & "~" & tempSus
            End If
        End If
        If Len(Trim(tempstr)) = 0 Then
            tempstr = tempCon
        Else
            If Len(Trim(tempCon)) > 0 Then
                tempstr = tempstr & "~" & tempCon
            End If
        End If
        GetComments = tempstr
    Else
        GetComments = ""
    End If
Else
    GetComments = ""
End If
End Function
