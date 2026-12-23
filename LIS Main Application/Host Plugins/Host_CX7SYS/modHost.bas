Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID = "CXSYS"
Public Const mMessageFormat = "CXSYS"
Public Const mSectionCode = "CHEM"

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
Temp(1) = Mid(DTstr, 11, 2)
Temp(2) = Mid(DTstr, 9, 2)
Temp(3) = Mid(DTstr, 7, 2)
Temp(4) = Mid(DTstr, 1, 2)
Temp(5) = Mid(DTstr, 3, 2)
Temp(6) = Mid(DTstr, 5, 2)
tempDate = Temp(5) & "/" & Temp(4) & "/" & Temp(6)
tempTime = Temp(3) & ":" & Temp(2) & ":" & Temp(1)
Select Case myDTdef
    Case 1
        formatDT = Format$(tempDate, "mmmm dd, yyyy")
    Case 2
        formatDT = Format(tempTime, "h:mm:ss AMPM")
    Case 3
        formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
    Case 4
        formatDT = Format(tempDate, "yyyymmdd") & Format(tempTime, "hhnnss")
End Select
End Function

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim tempStr As String
Dim strSql As String
On Error GoTo errFound
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
Next ctr1
tempStr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
            "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 9
                DisplayResult2Text = Err.Number & ": " & Err.Description
            Case Else
                DisplayResult2Text = Err.Number & ": " & Err.Description
        End Select
    End If
End Function

Public Function getSampleTypeCodes(myCode As String) As String
Select Case myCode
    Case "SE": getSampleTypeCodes = "SERUM"
    Case "SF": getSampleTypeCodes = "SPINAL FLUID"
    Case "UR": getSampleTypeCodes = "URINE"
    Case "TU": getSampleTypeCodes = "TIMED URINE"
    Case "PL": getSampleTypeCodes = "PLASMA"
End Select
End Function

Public Function GetSex(myCode As String) As String
Select Case myCode
    Case "M", "m", "Male", "MALE": GetSex = "MALE"
    Case "F", "f", "Female", "FEMALE": GetSex = "FEMALE"
    Case Else: GetSex = ""
End Select
End Function
