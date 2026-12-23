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
Dim strtemp As String
Dim StrDate As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp As Variant
On Error GoTo errFound
    ctr2 = 0
    If InStr(1, mess, "DATE ,") > 0 Then
        StrDate = Mid(mess, InStr(1, mess, "DATE ,") + 7, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
        If Not IsDate(StrDate) Then StrDate = CStr(Now)
    Else
        StrDate = CStr(Now)
    End If
    StrDate = Format(StrDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCr
    strtemp = ""
    arrTemp = Split(Exams, ",")
    For ctr = 0 To UBound(arrTemp) - 1
        If InStr(1, mess, arrTemp(ctr) & " ") > 0 Then
            ctr2 = ctr2 + 1
            strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & arrTemp(ctr) & "||" & getStrResult(1, mess, arrTemp(ctr)) & "|" & "" & "||" & getStrResult(2, mess, arrTemp(ctr)) & strEndString
        End If
    Next ctr
    If Len(Trim(strtemp)) > 0 Then segment_OBX = strtemp Else segment_OBX = "ERRCONV"
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
Dim strtemp As String
On Error GoTo errFound
strtemp = ""
strtemp = "ORI|" & InstrumentID & "|" 'Instrument ID
strtemp = strtemp & getStrResult(1, mess, "TEST") & "|" 'Name / Patient ID
strtemp = strtemp & getStrResult(1, mess, "TEST") & "|" 'Sample ID Number
strtemp = strtemp & "" & "|" 'Rack Number
strtemp = strtemp & "" & "|" 'Tube Position
strtemp = strtemp & "" & "|" 'Sequence Number
strtemp = strtemp & "" & "|" 'Patient ID
strtemp = strtemp & "" & "|" 'Birthdate
strtemp = strtemp & "" & "|" 'Room
strtemp = strtemp & "" & "|" 'Age
strtemp = strtemp & "" & "|" 'Sex
strtemp = strtemp & "" & "|" 'Specimen
strtemp = strtemp & "" & "|" 'Reserve 6 - definitive
strtemp = strtemp & "" & "|" 'Doctor
strtemp = strtemp & "" & "|" 'Civil Status
strtemp = strtemp & "" & "|" 'Reserve 9
strtemp = strtemp & "|" 'Reserve 10
strtemp = strtemp & "" 'Reserve 11
segment_OBI = strtemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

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

Public Function Flags(mTrans As Integer, mString As String) As String
Dim tempStr As String
Dim tempArrStr() As String
tempStr = ""
If mTrans = 1 Then 'Receipt Flaggings
ElseIf mTrans = 2 Then 'Message Type
    Select Case Mid(mString, InStr(1, mString, Chr(2)) + 1, 2)
    'Select Case Mid(mString, 1, 2)
        Case "DB"
            tempStr = "DTS"
        Case "DE"
            tempStr = "DTE"
        Case "D "
            tempStr = "RS"
        Case "DQ"
            tempStr = "QC"
    End Select
End If
Flags = tempStr
End Function

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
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
