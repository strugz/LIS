Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID  As String = "DXH"
Public Const mMessageFormat As String = "ASTM"
Public Const mSectionCode As String = "HEMA"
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

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim tempstr As String
Dim strSql As String
Dim CommentMSG As Boolean
Dim CommentStr As String
CommentStr = ""
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    If myResults2(3) = "COMMENT" Then
        CommentMSG = True
        If Len(CommentStr) = 0 Then
            CommentStr = "-----------------------------------------" & vbCrLf
            CommentStr = CommentStr & "ORDER FLAGS:" & vbCrLf & myResults2(8) & vbCrLf
        Else
            CommentStr = CommentStr & myResults2(8) & vbCrLf
        End If
    Else
        DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
    End If
            '& myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
Next ctr1

'If Not CommentMSG Then
    tempstr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
                "Sample Number: " & OtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    DisplayResult2Text = tempstr & DisplayResult2Text & CommentStr & String(41, "-") & vbCrLf
'End If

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

