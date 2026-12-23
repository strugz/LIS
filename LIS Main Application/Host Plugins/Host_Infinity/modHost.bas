Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID  As String = "INFINITY"
Public Const mMessageFormat As String = "FTP"
Public Const mSectionCode As String = "MULTIPLE"
Public Const mQueryMode As Boolean = True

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

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As String) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults() As String
Dim myOtherInfo() As String
Dim msgRComments() As String
Dim myResults2() As String
Dim tempstr As String
Dim strSql As String

'msgHL7format = OBX(TEST RESULTS)
'OtherInfo = OBI(DEMOGRAPHICS)

If msgHL7format = "ERRCONV" Then
    myOtherInfo = Split(OtherInfo, "|")
    msgRComments = Split(myOtherInfo(18), ",")
    For ctr1 = 0 To UBound(msgRComments)
        If InStr(1, DisplayResult2Text, "Comment:") = 0 Then
            DisplayResult2Text = DisplayResult2Text & "Comment:" & msgRComments(ctr1) & vbCrLf
        Else
            DisplayResult2Text = DisplayResult2Text & "       :" & msgRComments(ctr1) & vbCrLf
        End If
    Next
    DisplayResult2Text = DisplayResult2Text & "-----------------------------------------" & vbCrLf
Else
    myResults = Split(msgHL7format, vbCr)
    myOtherInfo = Split(OtherInfo, "|")
    counter = UBound(myResults) - 1
    DisplayResult2Text = "-----------------------------------------" & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
    For ctr1 = 0 To counter
        myResults2 = Split(myResults(ctr1), "|")
        DisplayResult2Text = DisplayResult2Text _
                & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
                & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
                & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
        
    Next ctr1
    
    If Len(myOtherInfo(2)) > 0 Then
        tempstr = "Patient Name:" & myOtherInfo(2) & vbCrLf & _
                "Sample Number: " & myOtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    Else
        tempstr = "Sample Number: " & myOtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    End If
    
    If Len(myOtherInfo(18)) > 0 Then
        msgRComments = Split(myOtherInfo(18), ",")
        For ctr1 = 0 To UBound(msgRComments)
            If InStr(1, tempstr, "Comment:") = 0 Then
                tempstr = tempstr & "Comment:" & msgRComments(ctr1) & vbCrLf
            Else
                tempstr = tempstr & "       :" & msgRComments(ctr1) & vbCrLf
            End If
        Next
    End If
        
    DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
End If

End Function

Public Function hasNumeric(myStr As String) As Boolean
Dim ctr As Integer
For ctr = 1 To Len(Trim(myStr))
    If IsNumeric(Mid(myStr, ctr, 1)) Then
        hasNumeric = True
        Exit For
    End If
Next ctr
End Function

