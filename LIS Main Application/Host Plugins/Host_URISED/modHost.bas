Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID  As String = "URISED"
Public Const mMessageFormat As String = "URISED"
Public Const mSectionCode As String = "MCRO"
Public Const mQueryMode As Boolean = False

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
myResults = Split(msgHL7format, vbCr)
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
            '& myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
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

Public Function TranslateResult(ResultValue As String) As String
    Dim rResult As String
    Dim ctrInsOfChr As Integer
    
    If UCase(ResultValue) = "NEG" Then
        rResult = "NEGATIVE"
    ElseIf UCase(ResultValue) = "POS" Then
        rResult = "POSITIVE"
    ElseIf UCase(ResultValue) = "NORM" Then
        rResult = "NORMAL"
    ElseIf Left(ResultValue, 1) = "+" And Right(ResultValue, 1) = "+" Then
        For ctrInsOfChr = 1 To Len(ResultValue)
            rResult = "+" & ctrInsOfChr
        Next
    Else
        rResult = ResultValue
    End If
    TranslateResult = rResult
    
End Function

Public Function UnusedTest(TestCode As String) As Boolean
    Dim rUnusedTest As Boolean
    If IsNumeric(Right(TestCode, 1)) Then
        TestCode = Mid(TestCode, 1, Len(TestCode) - 1)
    End If
    
    Select Case TestCode
        Case "CRY"
            rUnusedTest = True
        Case ".CRY"
            rUnusedTest = True
        Case ".CaOx"
            rUnusedTest = True
        Case ".CaOxm"
            rUnusedTest = True
        Case ".CaOxd"
            rUnusedTest = True
        Case ".TRI"
            rUnusedTest = True
        Case ".URI"
            rUnusedTest = True
        Case ".CaPh"
            rUnusedTest = True
        Case ".CYS"
            rUnusedTest = True
        Case ".LEU"
            rUnusedTest = True
        Case ".TYR"
            rUnusedTest = True
        Case ".U-AMO"
            rUnusedTest = True
        Case ".P-AMO"
            rUnusedTest = True
        Case ".PAT"
            rUnusedTest = True
        Case ".C-HGR"
            rUnusedTest = True
        Case ".C-GRA"
            rUnusedTest = True
        Case ".C-NEC"
            rUnusedTest = True
        Case ".C-RBC"
            rUnusedTest = True
        Case ".C-WBC"
            rUnusedTest = True
        Case ".C-CRY"
            rUnusedTest = True
        Case ".C-MIC"
            rUnusedTest = True
        Case ".C-FAT"
            rUnusedTest = True
        Case ".C-WAX"
            rUnusedTest = True
        Case ".C-MIX"
            rUnusedTest = True
    End Select
    UnusedTest = rUnusedTest
End Function

