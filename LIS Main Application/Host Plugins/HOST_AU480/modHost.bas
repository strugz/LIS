Attribute VB_Name = "modHost"
Option Explicit
Public Const Exams As String = "HGB,HCT,RBC,WBC,MCV,MCH,MCHC,PLT,RDW,LY %,MO %,NE %,EO %,BA %,LY #,MO #,NE #,EO #,BA #"
Public Const mInstrumentID = "AU480"
Public Const mMessageFormat = "STXETX"
Public Const mSectionCode = "CHEM"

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

Public Function getStrResult(mArg As Byte, mess As String, searchString As Variant)
Dim myValues(1 To 2) As String
Dim partString As String
Dim startpoint As Integer
Dim ctr As Integer
myValues(1) = ""
myValues(2) = ""
partString = ""
ctr = 0
startpoint = InStr(1, mess, searchString & String(6 - Len(searchString) - 1, " ") & ",")
    If startpoint > 0 Then
        Do While (Mid(mess, startpoint + ctr, 1) <> Chr(13) And startpoint + ctr <= Len(mess))
            partString = partString + Mid(mess, startpoint + ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Trim(Replace(partString, searchString & String(6 - Len(searchString) - 1, " ") & ",", ""))
        ctr = 1
        Do While Mid(partString, ctr, 1) <> " " And ctr <= Len(partString)
            If InStr(1, "1234567890.", Mid(partString, ctr, 1)) > 0 Then
                myValues(1) = myValues(1) & Mid(partString, ctr, 1)
            End If
            ctr = ctr + 1
        Loop
        partString = Trim(Replace(partString, myValues(1), ""))
        ctr = 1
        If Mid(partString, ctr, 1) <> " " And ctr <= Len(partString) Then
            Do While Mid(partString, ctr + 1, 1) <> " " And ctr <= Len(partString)
                myValues(2) = myValues(2) & Mid(partString, ctr, 1)
                ctr = ctr + 1
            Loop
        End If
    End If
    getStrResult = myValues(mArg)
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
    DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
    For ctr1 = 0 To counter
        myResults2 = Split(myResults(ctr1), "|")
        DisplayResult2Text = DisplayResult2Text _
                & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
                & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
                & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
    Next ctr1
    tempStr = "Sample Number: " & OtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
Else
    tempStr = ""
    
    
End If
End Function


