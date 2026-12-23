VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Calc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum Formula
    EGFR_CE2009 = 0
    EGFR_C_CE2012 = 1
    EGFR_CCE2012 = 2
    EGFR_MDRD = 3
    LDLFACTOR = 4
    LDLCHOLVALUE = 5
    EGFR_CKDEPI2021 = 6
End Enum

Public Function Compute(ParamArray tParameters()) As String
On Error GoTo errFound
Dim ReturnValue As String
Dim TempVal1 As Double
Dim TempVal2 As Double
Dim TempVal3 As Double
Dim TempVal4 As Double
Dim TempVal5 As Double
Dim TempVal6 As Double
Dim mParameters() As Variant
If UBound(tParameters(0)) >= 0 Then
mParameters = tParameters(0)
Select Case mParameters(0)
    Case EGFR_CE2009, EGFR_C_CE2012, EGFR_CCE2012, EGFR_MDRD, EGFR_CKDEPI2021
        Dim OverCrea As Double
        Dim AlphaGender As Double
        Dim mAge As Integer
        Dim mCrea As Double
        Dim mCysCrea As Double
        Dim mRace As Double
        Dim MinVal As Double
        Dim MaxVal As Double
        Dim CysMinVal As Double
        Dim CysMaxVal As Double
        Dim FinalFactor As Double
        '2021 needs only sex, age and creatinine; the other parameters may be left out
        If mParameters(0) = EGFR_CKDEPI2021 And UBound(mParameters) < 7 Then ReDim Preserve mParameters(7)
        mAge = CInt(mParameters(2))
        mCrea = mParameters(3)
        If mParameters(7) = 1 Then
            If mParameters(0) = EGFR_CKDEPI2021 Then
                mCrea = mCrea * 0.0113
            Else
                mCrea = CLng(mCrea) * 0.0113
            End If
        End If
        If UCase(Left(mParameters(1), 1)) = "M" Then
            OverCrea = 0.9
            FinalFactor = 1
            If mParameters(0) = EGFR_CKDEPI2021 Then
                AlphaGender = -0.302
            Else
                AlphaGender = -0.411
            End If
        ElseIf UCase(Left(mParameters(1), 1)) = "F" Then
            OverCrea = 0.7
            AlphaGender = -0.329
            If mParameters(0) = EGFR_CE2009 Then
                FinalFactor = 1.018
            ElseIf mParameters(0) = EGFR_C_CE2012 Then
                FinalFactor = 0.969
            ElseIf mParameters(0) = EGFR_CCE2012 Then
                FinalFactor = 0.932
            ElseIf mParameters(0) = EGFR_MDRD Then
                FinalFactor = 0.742
            ElseIf mParameters(0) = EGFR_CKDEPI2021 Then
                AlphaGender = -0.241
                FinalFactor = 1.012
            End If
        End If
        If IsMissing(mParameters(4)) Then mParameters(4) = 0
        If mParameters(4) = 0 Then
            mRace = 1
        Else
            If mParameters(0) = EGFR_CE2009 Then
                mRace = 1.159
            ElseIf mParameters(0) = EGFR_C_CE2012 Then
                mRace = 1.08
            ElseIf mParameters(0) = EGFR_MDRD Then
                mRace = 1.212
            End If
        End If
        TempVal1 = mCrea / OverCrea
        If TempVal1 < 1 Then
            MinVal = TempVal1
            MaxVal = 1
        Else
            MinVal = 1
            MaxVal = TempVal1
        End If
        TempVal1 = MinVal ^ AlphaGender
        TempVal2 = MaxVal ^ -1.209
        If mParameters(0) = EGFR_CKDEPI2021 Then
            TempVal2 = MaxVal ^ -1.2
            TempVal3 = ((0.9938 ^ mAge) * FinalFactor)
        Else
            TempVal3 = ((0.993 ^ mAge) * FinalFactor) * mRace
        End If
        If mAge > 19 Or (mParameters(0) = EGFR_CKDEPI2021 And mAge >= 18) Then
            If mParameters(0) = EGFR_CE2009 Then
                ReturnValue = 141 * TempVal1 * TempVal2 * TempVal3
            ElseIf mParameters(0) = EGFR_C_CE2012 Then
                mCysCrea = mParameters(4)
                TempVal4 = mCysCrea / 0.8
                If TempVal4 < 1 Then
                    CysMinVal = TempVal4
                    CysMaxVal = 1
                Else
                    CysMinVal = 1
                    CysMaxVal = TempVal4
                End If
                ReturnValue = 135 * TempVal1 * (MaxVal ^ -0.601) * (CysMinVal ^ -0.375) * (CysMaxVal ^ -0.711) * (0.995 ^ mAge) * FinalFactor * mRace
            ElseIf mParameters(0) = EGFR_CCE2012 Then
                mCysCrea = mParameters(4)
                TempVal4 = mCysCrea / 0.8
                If TempVal4 < 1 Then
                    CysMinVal = TempVal4
                    CysMaxVal = 1
                Else
                    CysMinVal = 1
                    CysMaxVal = TempVal4
                End If
                ReturnValue = 133 * (CysMinVal ^ -0.499) * (CysMaxVal ^ -1.328) * (0.996 ^ mAge) * FinalFactor
            ElseIf mParameters(0) = EGFR_MDRD Then
                ReturnValue = 175 * (mCrea ^ -1.154) * (mAge ^ -0.203) * FinalFactor * mRace
            ElseIf mParameters(0) = EGFR_CKDEPI2021 Then
                ReturnValue = 142 * TempVal1 * TempVal2 * TempVal3
            End If
        Else
            ReturnValue = ""
        End If
    Case LDLFACTOR, LDLCHOLVALUE
        Dim mFactor As Double
        Dim mTG As Double
        Dim mNonHDL As Double
        mTG = Val(mParameters(1))
        mNonHDL = Val(mParameters(2))
        mFactor = 0
        If (mTG >= 84 And mTG < 88) And mNonHDL < 100 Then
            mFactor = 5.1
        ElseIf (mTG >= 84 And mTG < 88) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 4.8
        ElseIf (mTG >= 84 And mTG < 88) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 4.6
        ElseIf (mTG >= 84 And mTG < 88) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.5
        ElseIf (mTG >= 84 And mTG < 88) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.4
        ElseIf (mTG >= 84 And mTG < 88) And (mNonHDL >= 220) Then
            mFactor = 4.3

        ElseIf (mTG >= 88 And mTG < 93) And mNonHDL < 100 Then
            mFactor = 5.2
        ElseIf (mTG >= 88 And mTG < 93) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 4.9
        ElseIf (mTG >= 88 And mTG < 93) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 4.7
        ElseIf (mTG >= 88 And mTG < 93) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.6
        ElseIf (mTG >= 88 And mTG < 93) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.4
        ElseIf (mTG >= 88 And mTG < 93) And (mNonHDL >= 220) Then
            mFactor = 4.3
        
        ElseIf (mTG >= 93 And mTG < 97) And mNonHDL < 100 Then
            mFactor = 5.3
        ElseIf (mTG >= 93 And mTG < 97) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 5
        ElseIf (mTG >= 93 And mTG < 97) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 4.8
        ElseIf (mTG >= 93 And mTG < 97) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.7
        ElseIf (mTG >= 93 And mTG < 97) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.5
        ElseIf (mTG >= 93 And mTG < 97) And (mNonHDL >= 220) Then
            mFactor = 4.4
        
        ElseIf (mTG >= 97 And mTG < 101) And mNonHDL < 100 Then
            mFactor = 5.4
        ElseIf (mTG >= 97 And mTG < 101) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 5.1
        ElseIf (mTG >= 97 And mTG < 101) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 4.8
        ElseIf (mTG >= 97 And mTG < 101) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.7
        ElseIf (mTG >= 97 And mTG < 101) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.5
        ElseIf (mTG >= 97 And mTG < 101) And (mNonHDL >= 220) Then
            mFactor = 4.3

        ElseIf (mTG >= 101 And mTG < 106) And mNonHDL < 100 Then
            mFactor = 5.5
        ElseIf (mTG >= 101 And mTG < 106) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 5.2
        ElseIf (mTG >= 101 And mTG < 106) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 5
        ElseIf (mTG >= 101 And mTG < 106) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.7
        ElseIf (mTG >= 101 And mTG < 106) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.6
        ElseIf (mTG >= 101 And mTG < 106) And (mNonHDL >= 220) Then
            mFactor = 4.5
        
        ElseIf (mTG >= 106 And mTG < 111) And mNonHDL < 100 Then
            mFactor = 5.6
        ElseIf (mTG >= 106 And mTG < 111) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 5.3
        ElseIf (mTG >= 106 And mTG < 111) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 5
        ElseIf (mTG >= 106 And mTG < 111) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.8
        ElseIf (mTG >= 106 And mTG < 111) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.6
        ElseIf (mTG >= 106 And mTG < 111) And (mNonHDL >= 220) Then
            mFactor = 4.5
        
        ElseIf (mTG >= 111 And mTG < 116) And mNonHDL < 100 Then
            mFactor = 5.7
        ElseIf (mTG >= 111 And mTG < 116) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 5.4
        ElseIf (mTG >= 111 And mTG < 116) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 5.1
        ElseIf (mTG >= 111 And mTG < 116) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 4.9
        ElseIf (mTG >= 111 And mTG < 116) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.7
        ElseIf (mTG >= 111 And mTG < 116) And (mNonHDL >= 220) Then
            mFactor = 4.5
        
        ElseIf (mTG >= 116 And mTG < 121) And mNonHDL < 100 Then
            mFactor = 5.8
        ElseIf (mTG >= 116 And mTG < 121) And (mNonHDL >= 100 And mNonHDL < 130) Then
            mFactor = 5.5
        ElseIf (mTG >= 116 And mTG < 121) And (mNonHDL >= 130 And mNonHDL < 160) Then
            mFactor = 5.2
        ElseIf (mTG >= 116 And mTG < 121) And (mNonHDL >= 160 And mNonHDL < 190) Then
            mFactor = 5
        ElseIf (mTG >= 116 And mTG < 121) And (mNonHDL >= 190 And mNonHDL < 220) Then
            mFactor = 4.8
        ElseIf (mTG >= 116 And mTG < 121) And (mNonHDL >= 220) Then
            mFactor = 4.6
        End If
        
        If mParameters(0) = LDLFACTOR Then
            ReturnValue = mFactor
        ElseIf mParameters(0) = LDLCHOLVALUE Then
            ReturnValue = mParameters(3) - mParameters(2) - (mParameters(1) / mFactor)
        End If
End Select
End If
errFound:
    If Err.Number <> 0 Then
        ReturnValue = Err.Description
    End If
Compute = ReturnValue
End Function
