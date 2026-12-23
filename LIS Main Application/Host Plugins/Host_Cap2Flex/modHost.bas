Attribute VB_Name = "modHost"
Option Explicit
Public Const Exams As String = "#,$,@,0,1,2,3,4,5,6,7,8,9,A,B,C,D,E,F,G,H,I,J,K,L,M,N,O,P,Q,R,S,T,U,V,W,X,Y,Z,"
'Public Const mInstrumentID = ""
Public Const mMessageFormat = "STXETX"
Public Const mSectionCode = "CHEM"
Public mInstrumentID As String
Public Const mQueryMode = True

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
If msgHL7format = "ERRCONV" Then
    Exit Function
End If
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
If Len(Trim(msgHL7format)) > 0 Then
    DisplayResult2Text = DisplayResult2Text & "Exam       Result           Unit         " & vbCrLf
    DisplayResult2Text = DisplayResult2Text & "---------- ---------------- -------------" & vbCrLf
    For ctr1 = 0 To counter
        myResults2 = Split(myResults(ctr1), "|")
   
        DisplayResult2Text = DisplayResult2Text _
                & myResults2(3) & String(11 - Len(myResults2(3)), " ") _
                & myResults2(5) & String(17 - Len(myResults2(5)), " ") _
                & myResults2(6) & String(11 - Len(myResults2(6)), " ") & vbCrLf
    Next ctr1
    tempstr = "Sample Number: " & OtherInfo(3) & vbCrLf & _
                "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
    DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
Else
    tempstr = ""
    
    
End If
End Function


