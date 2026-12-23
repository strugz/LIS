Attribute VB_Name = "modEGFR"
Option Explicit

' CKD-EPI 2021 creatinine equation (race-free), adults 18 and older.
' Exam formula syntax: EGFR2021<creatinine ExamID>. Creatinine must be in mg/dL.
' Optional cutoff: EGFR2021<creatinine ExamID> > 1.20 computes only when creatinine is above 1.20.
Private Const EGFR2021_PREFIX As String = "EGFR2021<"
Public Const EGFR2021_NAME As String = "eGFR (CKD-EPI 2021)"
Public Const EGFR2021_EQUATION As String = "142 x min(Scr/k, 1)^a x max(Scr/k, 1)^-1.200 x 0.9938^Age (x 1.012 if female). Female: k 0.7, a -0.241. Male: k 0.9, a -0.302. Scr = creatinine in mg/dL."
Public Const EGFR2021_PLAIN As String = "Think of the kidneys as a water filter that cleans the blood. eGFR estimates how well the filter works: around 100 is working well, and a low number means it is cleaning slowly." & vbCrLf & _
    "Creatinine is the waste the filter should remove. More waste left in the blood means a lower eGFR." & vbCrLf & _
    "Age and sex are included because the usual amount of waste differs between men and women, and the filter slows down with age." & vbCrLf & _
    "The result is blank if the patient is under 18, or if creatinine, age or sex is missing."
Private Const MIN_AGE As Integer = 18
Private Const MAX_AGE As Integer = 120

Public Function IsEGFRFormula(ByVal mFormula As String) As Boolean
Dim tempStr As String
Dim cutoff As String
    tempStr = UCase(Replace(mFormula, " ", ""))
    If Not tempStr Like EGFR2021_PREFIX & "[!>]*>*" Then Exit Function
    cutoff = Mid(tempStr, InStr(1, tempStr, ">") + 1)
    IsEGFRFormula = (Len(cutoff) = 0) Or (Left(cutoff, 1) = ">" And IsNumeric(Mid(cutoff, 2)))
End Function

Public Function EGFRFormulaText(ByVal mCreatinineID As String, ByVal mCutoff As String) As String
    EGFRFormulaText = EGFR2021_PREFIX & mCreatinineID & ">"
    If Len(Trim(mCutoff)) > 0 Then EGFRFormulaText = EGFRFormulaText & " > " & Trim(mCutoff)
End Function

Public Function EGFRCreatinineID(ByVal mFormula As String) As String
Dim tempStr As String
    tempStr = Replace(mFormula, " ", "")
    EGFRCreatinineID = Mid(tempStr, Len(EGFR2021_PREFIX) + 1, InStr(1, tempStr, ">") - Len(EGFR2021_PREFIX) - 1)
End Function

' Returns 0 when the formula has no cutoff.
Public Function EGFRCutoff(ByVal mFormula As String) As Double
Dim tempStr As String
    tempStr = Replace(mFormula, " ", "")
    EGFRCutoff = Val(Mid(tempStr, InStr(1, tempStr, ">") + 2))
End Function

' Uses the age on the request date, so reopening an old result does not change its eGFR.
' Falls back to the request age when there is no birth date. Returns -1 when age is unknown
' or not in years, for example "20 DAYS".
Public Function EGFRAge(ByVal mBirthDate As String, ByVal mRequestDate As Date, ByVal mAge As String) As Integer
Dim birth As Date
On Error GoTo errFound
    EGFRAge = -1
    If IsDate(mBirthDate) Then
        birth = CDate(mBirthDate)
        EGFRAge = Year(mRequestDate) - Year(birth)
        If DateSerial(Year(mRequestDate), Month(birth), Day(birth)) > mRequestDate Then EGFRAge = EGFRAge - 1
    ElseIf IsNumeric(mAge) Then
        EGFRAge = Int(CDbl(mAge))
    End If
    Exit Function
errFound:
    EGFRAge = -1
End Function

' Returns a whole number in mL/min/1.73 m2, or "" when any input is missing or out of scope.
Public Function EGFR2021(ByVal mCreatinine As String, ByVal mUnit As String, ByVal mAge As Integer, ByVal mSex As String, Optional ByVal mCutoff As Double = 0) As String
Dim scr As Double
Dim kappa As Double
Dim alpha As Double
Dim sexFactor As Double
Dim ratio As Double
Dim result As Double
On Error GoTo errFound
    EGFR2021 = ""
    If mAge < MIN_AGE Or mAge > MAX_AGE Then Exit Function
    If Not IsNumeric(mCreatinine) Then Exit Function
    scr = CDbl(mCreatinine)
    If scr <= 0 Or scr <= mCutoff Then Exit Function
    If InStr(1, mUnit, "mol", vbTextCompare) > 0 Then Exit Function

    Select Case UCase(Trim(mSex))
        Case "F", "FEMALE"
            kappa = 0.7
            alpha = -0.241
            sexFactor = 1.012
        Case "M", "MALE"
            kappa = 0.9
            alpha = -0.302
            sexFactor = 1
        Case Else
            Exit Function
    End Select

    ratio = scr / kappa
    If ratio <= 1 Then
        result = 142 * ratio ^ alpha
    Else
        result = 142 * ratio ^ -1.2
    End If
    result = result * 0.9938 ^ mAge * sexFactor
    EGFR2021 = CStr(Int(result + 0.5))
    Exit Function
errFound:
    EGFR2021 = ""
End Function
