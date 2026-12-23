Attribute VB_Name = "modHost"
Option Explicit

Public Const mInstrumentID = "ADVIA"
Public Const mMessageFormat = "ADVIA"
Public Const mSectionCode = "HEMA"
Public Const mQueryMode As Boolean = True


Public Const mSOH  As String = "1"
Public Const mSTX  As String = "2"
Public Const mETX  As String = "3"
Public Const mEOT  As String = "4"
Public Const mENQ  As String = "5"
Public Const mACK  As String = "6"
Public Const mNAK  As String = "21"
Public Const mSYN  As String = "22"

Public fsoFiles As Object

Public Function LRC(myStr As String) As String
    Dim ReturnLRC As String
    Dim myStrCtr As Integer
    ReturnLRC = 0
    For myStrCtr = 1 To Len(myStr)
        ReturnLRC = ReturnLRC Xor Asc(Mid(myStr, myStrCtr, 1))
    Next
'    If ReturnLRC >= 0 And ReturnLRC <= 31 Then
    If ReturnLRC = 3 Then
        ReturnLRC = 127
    End If
    LRC = Chr(ReturnLRC)
End Function

Public Function NextMT(MessageToggle As String) As String
    Dim rMT As Integer
    rMT = Asc(MessageToggle) + 1
    If rMT >= 91 Then
        rMT = 48
    End If
    NextMT = Chr(rMT)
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
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Flag         " & vbCrLf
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
            & myResults2(8) & String(14 - Len(myResults2(8)), " ") & vbCrLf
    End If
            '& myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
Next ctr1
tempstr = "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 3) & vbCrLf
DisplayResult2Text = tempstr & DisplayResult2Text & String(41, "-") & vbCrLf
End Function

Public Function getExamName(strExamCode As String) As String
    Dim retExamName As String
    Select Case Val(strExamCode)
        Case 1
            retExamName = "WBC"
        Case 2
            retExamName = "RBC"
        Case 3
            retExamName = "HGB"
        Case 4
            retExamName = "HCT"
        Case 5
            retExamName = "MCV"
        Case 6
            retExamName = "MCH"
        Case 7
            retExamName = "MCHC"
        Case 8
            retExamName = "RDW"
        Case 9
            retExamName = "HDW"
        Case 10
            retExamName = "PLT"
        Case 11
            retExamName = "MPV"
        Case 12
            retExamName = "PDW"
        Case 13
            retExamName = "PCT"
        Case 14
            retExamName = "#NEUT"
        Case 15
            retExamName = "#LYMPH"
        Case 16
            retExamName = "#MONO"
        Case 17
            retExamName = "#EOS"
        Case 18
            retExamName = "#BASO"
        Case 19
            retExamName = "#LUC"
        Case 20
            retExamName = "%NEUT"
        Case 21
            retExamName = "%LYMPH"
        Case 22
            retExamName = "%MONO"
        Case 23
            retExamName = "%EOS"
        Case 24
            retExamName = "%BASO"
        Case 25
            retExamName = "%LUC"
        Case 26
            retExamName = "Lob"
        Case 27
            retExamName = "MPXI"
        Case 36
            retExamName = "ANISO"
        Case 37
            retExamName = "MICRO"
        Case 38
            retExamName = "MACRO"
        Case 39
            retExamName = "VAR"
        Case 40
            retExamName = "HYPO"
        Case 41
            retExamName = "HYPER"
        Case 42
            retExamName = "LShift"
        Case 43
            retExamName = "ATYP"
        Case 44
            retExamName = "BLFlag"
        Case 47
            retExamName = "%PeroxN1"
        Case 48
            retExamName = "N/LValley"
        Case 49
            retExamName = "MNy"
        Case 50
            retExamName = "WBCP"
        Case 51
            retExamName = "CHCM"
        Case 52
            retExamName = "WBCB"
        Case Else
            retExamName = "UNKNOWN"
    End Select
    getExamName = retExamName
End Function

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


