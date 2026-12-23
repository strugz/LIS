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
Dim arrBlock() As String
Dim arrData() As String
Dim strEndString As String
Dim StrDate As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim counter As Integer
counter = 0
arrBlock = Split(mess, Chr(2))
strTemp = ""
For ctr = 1 To UBound(arrBlock)
    arrData = Split(arrBlock(ctr), ",")
    If arrData(0) = "05" Then
        StrDate = Format(arrData(7) & " " & arrData(8), "YYYYMMddHHmmss")
        strEndString = "||||||" & StrDate & "|" & InstrumentID & vbCr
        For ctr2 = 1 To Val(arrData(11)) - 1
            counter = counter + 1
            strTemp = strTemp & "OBX|" & counter & "|ST|" & Trim(arrData(12 + (4 * ctr2))) & "||" & Trim(arrData(14 + (4 * ctr2))) & "|" & getUnit(arrData(15 + (4 * ctr2))) & "||" & arrData(13 + (4 * ctr2)) & strEndString
        Next ctr2
    End If
Next ctr
On Error GoTo errFound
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
Dim strTemp As String
Dim strHeader As String
On Error GoTo errFound
arrTemp = Split(mess, ",")
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
If Replace(arrTemp(0), Chr(2), "") = "05" Then
    strTemp = strTemp & strHeader
    strTemp = strTemp & arrTemp(3) & "|" & arrTemp(3) & "|"
    strTemp = strTemp & "||" & arrTemp(3) & "|"
    strTemp = strTemp & "|||||||||||" & vbCrLf
End If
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
