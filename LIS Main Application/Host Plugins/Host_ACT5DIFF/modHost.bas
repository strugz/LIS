Attribute VB_Name = "modHost"
Option Explicit
Public Const Exams As String = "WBC,LY#,LY%,MO#,MO%,NE#,NE%,EO#,EO%,BA#,BA%,ATL#,ATL%,IMM#,IMM%,RBC,HGB,HCT,MCV,MCH,MCHC,RDW,PLT,MPV,PCT,PDW"
Public Const mInstrumentID = "ACT5DIFF"
Public Const mMessageFormat = "STXETX"
Public Const mSectionCode = "HEMA"
Public Const mQueryMode = False

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempstr As String
Temp(1) = Mid(DTstr, 13, 2)
Temp(2) = Mid(DTstr, 11, 2)
Temp(3) = Mid(DTstr, 9, 2)
Temp(4) = Mid(DTstr, 7, 2)
Temp(5) = Mid(DTstr, 5, 2)
Temp(6) = Mid(DTstr, 1, 4)
tempDate = Temp(5) & "/" & Temp(4) & "/" & Temp(6)
tempTime = Temp(3) & ":" & Temp(2) & ":" & Temp(1)
Select Case myDTdef
    Case 1
        formatDT = Format$(tempDate, "mmmm dd, yyyy")
    Case 2
        formatDT = Format(tempTime, "h:mm:ss AMPM")
    Case 3
        formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
End Select
End Function

Public Function ConvDate(myDate As String) As String
Dim tDate As String
tDate = Mid(myDate, 1, 2) & "/" & Mid(myDate, 4, 2) & "/" & Mid(myDate, 7, 2) & " " & Mid(myDate, 10, 2) & ":" & Mid(myDate, 13, 2) & ":" & Mid(myDate, 17, 2)
ConvDate = tDate
End Function

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim tempstr As String
Dim strSql As String
On Error Resume Next
If msgHL7format > "ERRCONV" Then
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
            & Left(myResults2(5), 11) & String(14 - Len(Left(myResults2(5), 11)), " ") _
            & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
            '& myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
Next ctr1
tempstr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
            "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
Else
DisplayResult2Text = ""
End If
End Function





