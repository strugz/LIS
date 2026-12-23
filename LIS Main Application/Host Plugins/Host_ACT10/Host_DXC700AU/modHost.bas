Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID  As String = "AU480"
Public Const mMessageFormat As String = "STXETX"
Public Const mSectionCode As String = "CHEM"
Public Const mQueryMode As Boolean = True

Public PingMode As Boolean
Public SendMode As Boolean
Public MessageSave As String
Public WaitAck As Boolean
Public SampleID As String
Public HasResultToProcess As Boolean
Public ResultRaw As String
Public RequestBlock As Integer
Public SampleIDOnprocess As String
Public SampleIdValues As String
Public QueryToSend As String
Public mAck As String
Public ToSendQuery As String

Public Const mSOH  As String = "1"
Public Const mSTX  As String = "2"
Public Const mETX  As String = "3"
Public Const mEOT  As String = "4"
Public Const mENQ  As String = "5"
'Public Const mAck  As String = "6"
Public Const mNAK  As String = "21"
Public Const mSYN  As String = "22"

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
myResults = Split(msgHL7format, vbCrLf)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    If myResults2(3) = "COMMENT" Then
        DisplayResult2Text = DisplayResult2Text & String(41, "-") & vbCrLf & "ORDER ERROR:" & vbCrLf & myResults2(8) & vbCrLf & String(41, "-") & vbCrLf
    Else
    DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
    End If
Next ctr1
tempstr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
            "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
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

