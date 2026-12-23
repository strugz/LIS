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
Dim strtemp As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim StrDate As String
On Error GoTo errFound
arrTemp = Split(mess, vbCrLf)
ctr2 = 0
For ctr = 0 To UBound(arrTemp)
    arrTemp2 = Split(Replace(arrTemp(ctr), " ", ""), ",")
    Select Case arrTemp2(2)
        Case "01"
            StrDate = arrTemp2(3) & arrTemp2(4)
            strEndString = "||||||" & formatDT(StrDate, 4) & "|" & mInstrumentID & "" & vbCrLf
        Case "03"
            strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & Trim(arrTemp2(10)) & "||" & Trim(arrTemp2(15)) & "|" & Trim(arrTemp2(19)) & "||" & Trim(arrTemp2(20)) & strEndString
            ctr2 = ctr2 + 1
        Case "11"
            strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & Trim(arrTemp2(10)) & "||" & Trim(arrTemp2(12)) & "|" & Trim(Left(arrTemp2(13), Len(arrTemp2(13)) - 1)) & "||" & Trim(arrTemp2(2)) & strEndString
            ctr2 = ctr2 + 1
        Case "05"
    End Select
Next ctr
    segment_OBX = strtemp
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
strtemp = "ORI|" & InstrumentID & "|" 'Instrument ID
arrTemp = Split(mess, vbCrLf)
    For ctr = 0 To UBound(arrTemp)
    arrTemp2 = Split(Replace(arrTemp(ctr), Chr(160), ""), ",")
        Select Case arrTemp2(2)
            Case "01"
                strtemp = strtemp & Trim(arrTemp2(16)) & "," & Trim(arrTemp2(17)) & "," & Trim(arrTemp2(18)) & "|" 'Name / Patient ID
                strtemp = strtemp & Trim(arrTemp2(19)) & "|" 'Sample ID Number
                strtemp = strtemp & "" & "|" 'Rack Number
                strtemp = strtemp & "" & "|" 'Tube Position
                strtemp = strtemp & Trim(arrTemp2(7)) & "|" 'Sequence Number
                strtemp = strtemp & Trim(arrTemp2(19)) & "|" 'Patient ID
                strtemp = strtemp & formatDT(Trim(arrTemp2(26)), 1) & "|" 'Birthdate
                strtemp = strtemp & Trim(arrTemp2(23)) & "|" 'Room
                strtemp = strtemp & Trim(arrTemp2(24)) & "|" 'Age
                strtemp = strtemp & GetSex(Trim(arrTemp2(27))) & "|" 'Sex
                strtemp = strtemp & getSampleTypeCodes(Trim(arrTemp2(11))) & "|" 'Specimen
                strtemp = strtemp & "" & "|" 'Reserve 6 - definitive
                strtemp = strtemp & Trim(arrTemp2(20)) & "|" 'Doctor
                strtemp = strtemp & "" & "|" 'Reserve 8
                strtemp = strtemp & "" & "|" 'Reserve 9
                strtemp = strtemp & "|" 'Operator
                strtemp = strtemp & "" 'Comments
            Case Else
                Exit For
        End Select
    Next ctr
segment_OBI = strtemp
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

