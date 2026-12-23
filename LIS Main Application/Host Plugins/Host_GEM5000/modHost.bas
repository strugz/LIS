Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID = "GEM5000"
Public Const mMessageFormat = "STXETX"
Public Const mSectionCode = "PLMO"
Public Const mQuerymode = True
Public mAck As String
Public PingMode As Boolean
Public SendMode As Boolean
Public MessageSave As String
Public MessageProcess As String
Public WaitAck As Boolean
Public SampleID As String
Public HasResultToProcess As Boolean
Public ResultRaw As String
Public RequestBlock As Integer
Public SampleIDOnprocess As String
Public SampleIdValues As String
Public QueryToSend As String
Public AllMessage As String
Public SegmentMsg As String
Public PartMessage As String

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
If OtherInfo(0) <> "ERRCONV" Then
    myResults = Split(msgHL7format, vbCr)
    counter = UBound(myResults) - 1
    DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
    For ctr1 = 0 To counter
        myResults2 = Split(myResults(ctr1), "|")
        DisplayResult2Text = DisplayResult2Text _
                & Left(myResults2(3), 14) & String(14 - Len(Left(myResults2(3), 14)), " ") _
                & myResults2(5) & String(14 - Len(Left(myResults2(5), 14)), " ") _
                & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
    Next ctr1
    tempstr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
                "Sample Number: " & OtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
End If
End Function

Public Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
Dim Match As Boolean
Match = False
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = texttofind Then
            Match = True
            findCboIndex = ctr
            Exit For
        End If
    Next ctr
    If Not Match Then
        findCboIndex = -1
    End If
End With
End Function

Public Function GetFormat() As String
If GetSetting(App.Title, "Settings", "Protocol", "ASTM(LIS2-A-GEM4000)") = "ASTM(LIS2-A-GEM4000)" Then
    GetFormat = "ASTM"
Else
    GetFormat = "HL7"
End If
End Function
