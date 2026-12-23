Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID As String = "SELECTRA"
Public Const mMessageFormat As String = "STXETX"
Public Const mSectionCode As String = "CHEM"
Public Const mQuerymode As Boolean = True

Public HasResultToProcess As Boolean
Public ResultRaw As String
Public SampleIdValues As String
Public QueryToSend As String

Public mProcessedSampleID As String

Public SampleID As String
Public mReply As String
Public TransMode As mMode
Public GetSIDValues As Boolean
Public InstMessage As String
Public MessageToSend As String
Public MTSCounter As Integer

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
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
Dim tempStr As String
Dim strSql As String
If msgHL7format = "ERRCONV" Then
    Exit Function
End If
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
If Len(Trim(msgHL7format)) > 0 Then
    DisplayResult2Text = DisplayResult2Text & "Exam          Result           Unit         " & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "------------- ---------------- ----------  " & vbCrLf
    For ctr1 = 0 To counter
        myResults2 = Split(myResults(ctr1), "|")
   
        DisplayResult2Text = DisplayResult2Text _
                & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
                & myResults2(5) & String(17 - Len(myResults2(5)), " ") _
                & myResults2(8) & String(11 - Len(myResults2(8)), " ") & vbCrLf
    Next ctr1
    tempStr = "Patient Name: " & IIf(Len(OtherInfo(2)) = 0, OtherInfo(3), OtherInfo(2)) & vbCrLf & _
                "Sample Number: " & OtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 3) & vbCrLf
    DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
Else
    tempStr = ""
    
End If
End Function

Public Function CheckSumSignificant(myStr As String) As String
Dim Sum As Long
Dim X1 As Long
Dim tempVal As String
    Sum = 0
    For X1 = 1 To Len(Trim(myStr))
        If X1 = 1 Then
            If Asc(Mid$(myStr, X1, 1)) <> 2 Then Sum = Sum + Asc(Mid$(myStr, X1, 1))
        Else
            Sum = Sum + Asc(Mid$(myStr, X1, 1))
        End If
    Next X1
    If Sum > 0 Then
        tempVal = (Sum) And &HFF
    Else
        tempVal = "00"
    End If
tempVal = Hex$(tempVal)
tempVal = String(2 - Len(Trim(tempVal)), "0") & tempVal
CheckSumSignificant = tempVal
End Function
