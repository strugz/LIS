Attribute VB_Name = "modHost"
Option Explicit

Public Const mInstrumentID = "VITROS350"
Public Const mMessageFormat = "KERMIT"
Public Const mSectionCode = "CHEM"
Public Const mQueryMode As Boolean = False

Public fsoFiles As Object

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
            & getExamName(Str(myResults2(3))) & "(" & Trim(Str(myResults2(3))) & ")" & _
                String(14 - Len(getExamName(Str(myResults2(3))) & "(" & Trim(Str(myResults2(3))) & ")"), " ") _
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

Public Function sumChr(myMess As String) As Integer
Dim ctr As Integer
sumChr = 0
For ctr = 1 To Len(myMess)
    sumChr = sumChr + Asc(Mid(myMess, ctr, 1))
Next ctr
End Function

Public Function OneCharCheckSumDec(myStr As String) As String
    Dim sum As Integer
    Dim Check As String
    
    sum = sumChr(myStr)
    Check = ((sum + ((sum And 192) / 64)) And 63)
    Check = Check + 32
    
    OneCharCheckSumDec = Chr(Check)
End Function

Public Function YearOccur(mYear As String) As Boolean
    Dim blnReturn As Boolean
    Dim TempYear As String
    If Val(mYear) > 0 Then
        TempYear = Year("01/01/" & mYear)
        If Val(TempYear) > Year(Now) Then
            blnReturn = False
        Else
            blnReturn = True
        End If
    Else
        blnReturn = False
    End If
    YearOccur = blnReturn
End Function


Public Function getExamName(strExamCode As String) As String
    Dim retExamName As String
    Select Case Asc(Chr(strExamCode))
        Case 32
            retExamName = "GLU"
        Case 33
            retExamName = "TP"
        Case 34
            retExamName = "URIC"
        Case 35
            retExamName = "ALB"
        Case 36
            retExamName = "TRIG"
        Case 37
            retExamName = "CHOL"
        Case 38
            retExamName = "AMYL"
        Case 39
            retExamName = "C1"
        Case 40
            retExamName = "K+"
        Case 41
            retExamName = "NA+"
        Case 42
            retExamName = "ECO2"
        Case 43
            retExamName = "PHOS"
        Case 44
            retExamName = "LAC"
        Case 45
            retExamName = "NH3"
        Case 46
            retExamName = "CREA"
        Case 47
            retExamName = "BUN"
        Case 48
            retExamName = "HDLC"
        Case 49
            retExamName = "BU"
        Case 50
            retExamName = "CA"
        Case 51
            retExamName = "TBIL"
        Case 52
            retExamName = "AST"
        Case 53
            retExamName = "ALKP"
        Case 54
            retExamName = "ALT"
        Case 55
            retExamName = "LDH"
        Case 56
            retExamName = "CK"
        Case 57
            retExamName = "LIPA"
        Case 58
            retExamName = "GGT"
        Case 59
            retExamName = "BC"
        Case 60
            retExamName = "THEO"
        Case 61
            retExamName = "CKMB"
        Case 62
            retExamName = "MG"
        Case 63
            retExamName = "FE"
        Case 64
            retExamName = "TIBC"
        Case 65
            retExamName = "PROT"
        Case 66
            retExamName = "SALI"
        Case 67
            retExamName = "ALC"
        Case 68
            retExamName = "AMON"
        Case 69
            retExamName = "CHE"
        Case 70
            retExamName = "ACP"
        Case 71
            retExamName = "ACPB"
        Case 72
            retExamName = "LI"
        Case 73
            retExamName = "DGXN"
        Case 74
            retExamName = "PHBR"
        Case 75
            retExamName = "PHYT"
        Case 76
            retExamName = "CRP"
        Case 77
            retExamName = "CRBM"
        Case 79
            retExamName = "ACET"
        Case 80
            retExamName = "UPRO"
        Case 86
            retExamName = "CRPJ"
        Case 87
            retExamName = "ALTJ"
        Case 88
            retExamName = "ASTJ"
        Case Else
            retExamName = "UNKNOWN"
    End Select
    getExamName = retExamName
End Function
