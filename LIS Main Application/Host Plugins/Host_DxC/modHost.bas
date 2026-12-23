Attribute VB_Name = "modHost"
Option Explicit
Public Const mInstrumentID = "DXCSYS"
Public Const mMessageFormat = "LXSYS"
Public Const mSectionCode = "CHEM"

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
Temp(1) = Mid(DTstr, 3, 2)
Temp(2) = Mid(DTstr, 1, 2)
Temp(3) = Mid(DTstr, 5, 4)
Temp(4) = Mid(DTstr, 9, 2)
Temp(5) = Mid(DTstr, 11, 2)
Temp(6) = Mid(DTstr, 13, 2)
If Len(Trim(Temp(5) & Temp(4) & Temp(6))) > 0 Then
    tempDate = Temp(1) & "/" & Temp(2) & "/" & Temp(3)
    tempTime = Temp(4) & ":" & Temp(5) & ":" & Temp(6)
Else
    tempDate = ""
    tempTime = ""
End If
If Len(tempDate) > 0 And Len(tempTime) > 0 Then
    Select Case myDTdef
        Case 1
            formatDT = Format$(Mid(DTstr, 5, 2) & "/" & Mid(DTstr, 7, 2) & "/" & Mid(DTstr, 1, 4), "mmmm dd, yyyy")
        Case 2
            formatDT = Format(tempTime, "h:mm:ss AMPM")
        Case 3
            formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
        Case 4
            formatDT = Format(tempDate, "yyyymmdd") & Format(tempTime, "HHnnss")
    End Select
End If
End Function


Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults() As String
Dim myResults2() As String
Dim tempStr As String
Dim strSql As String
'On Error GoTo errFound
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    DisplayResult2Text = DisplayResult2Text _
            & getTest(myResults2(3)) & String(14 - Len(getTest(myResults2(3))), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & getUnit(myResults2(6)) & String(14 - Len(getUnit(myResults2(6))), " ") & vbCrLf
Next ctr1
tempStr = "Patient Name:" & OtherInfo(2) & vbCrLf & _
            "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 9
                DisplayResult2Text = Err.Number & ": " & Err.Description
            Case Else
                DisplayResult2Text = Err.Number & ": " & Err.Description
        End Select
    End If
End Function

Public Function getSampleTypeCodes(myCode As String) As String
Select Case myCode
    Case "SE": getSampleTypeCodes = "SERUM"
    Case "SF": getSampleTypeCodes = "CSF"
    Case "UR": getSampleTypeCodes = "URINE"
    Case "TU": getSampleTypeCodes = "TIMED URINE"
    Case "PL": getSampleTypeCodes = "PLASMA"
End Select
End Function

Public Function GetSex(myCode As String) As String
Select Case myCode
    Case "M", "m", "Male", "MALE": GetSex = "MALE"
    Case "F", "f", "Female", "FEMALE": GetSex = "FEMALE"
    Case Else: GetSex = ""
End Select
End Function

Public Function CXCheckSum(myStr As String) As String
Dim Sum As Long
Dim X1 As Long
    Sum = 0
    For X1 = 1 To Len(myStr)
        Sum = Sum + Asc(Mid$(myStr, X1, 1))
    Next X1
    If Sum > 0 Then
        CXCheckSum = IIf((Sum Mod 256) = 0, Right(Hex(Sum), 2), IIf(Len(Hex(256 - (Sum Mod 256))) = 1, "0" & Hex(256 - (Sum Mod 256)), Hex(256 - (Sum Mod 256))))
    Else
        CXCheckSum = "00"
    End If
End Function

Public Function CheckSum8(myMessage As String) As String
    CheckSum8 = Hex$(bin2dec(dec2bin(sumChr(myMessage))))
    If Len(CheckSum8) = 1 Then CheckSum8 = "0" & CheckSum8
End Function

Public Function sumChr(myMess As String) As Integer
Dim ctr As Integer
sumChr = 0
For ctr = 1 To Len(myMess)
    sumChr = sumChr + Asc(Mid(myMess, ctr, 1))
Next ctr
End Function

Public Function bin2dec(myBinString As String) As Long
Dim ctr As Long
Dim myArray As Long
Dim myDump As Long
bin2dec = 0
For ctr = Len(myBinString) To 1 Step -1
    myDump = Mid(myBinString, ctr, 1)
    If myDump = "1" Then myArray = 2 ^ (Len(myBinString) - ctr) Else myArray = 0
    bin2dec = bin2dec + myArray
Next ctr
End Function

Public Function dec2bin(mynum As Long) As String
Dim myDump As Long
Dim myCtr1 As Long
myCtr1 = mynum
dec2bin = ""
Do While myCtr1 > 0
     myDump = myCtr1 Mod 2
      If myDump = 1 Then
        myCtr1 = (myCtr1 - 1) / 2
    Else
        myCtr1 = myCtr1 / 2
     End If
    dec2bin = Trim(Str(myDump)) & Trim(dec2bin)
Loop
If Len(dec2bin) Mod 4 <> 0 Then
    dec2bin = String(4 - Len(dec2bin) Mod 4, "0") & dec2bin
End If
End Function

Public Function ASTMChecksum(myStr As String) As String
Dim CheckSum As Long
Dim lenCtr As Integer
CheckSum = 0
lenCtr = 1
Do While lenCtr <= Len(myStr)
    CheckSum = CheckSum + Asc(Mid(myStr, lenCtr, 1)) And 255
    lenCtr = lenCtr + 1
Loop
ASTMChecksum = Right(Hex$(Val(CheckSum) + 16), 2)
End Function

Public Function getUnit(UnitCode As String) As String
Select Case Val(UnitCode)
    Case 0: getUnit = "mg/dL"
    Case 1: getUnit = "mg/L"
    Case 2: getUnit = "g/dL"
    Case 3: getUnit = "g/L"
    Case 4: getUnit = "mmol/L"
    Case 5: getUnit = "umol/L"
    Case 6: getUnit = "mEq/L"
    Case 7: getUnit = "nKat/L"
    Case 8: getUnit = "uKat/L"
    Case 9: getUnit = "IU/L"
    Case 10: getUnit = "ug/mL"
    Case 11: getUnit = "ng/mL"
    Case 12: getUnit = "ug/dL"
    Case 13: getUnit = "ug/L"
    Case 14: getUnit = "nmol/L"
    Case 15: getUnit = "Ku.u"
    Case 16: getUnit = "U/L"
    Case 17: getUnit = "Other"
    Case 18: getUnit = "%"
    Case 19: getUnit = "mA"
    Case 20: getUnit = "mA/min"
    Case 21: getUnit = "IU/mL"
    Case 22: getUnit = "U/mL"
    Case 23: getUnit = "Rate"
    Case 24: getUnit = "ng/dL"
    Case 25: getUnit = "uIU/mL"
    Case 26: getUnit = "mIU/L"
    Case 27: getUnit = "KU/L"
    Case 28: getUnit = "nIU/dL"
    Case 29: getUnit = "mIU/L"
    Case 30: getUnit = "Positive"
    Case 31: getUnit = "Negative"
    Case 32: getUnit = "pg/mL"
    Case 33: getUnit = "pg/dL"
End Select
End Function

Public Function getTest(testCode As String) As String
Dim tempStr As String
tempStr = ""
Select Case testCode
    Case "01A": tempStr = "NA"
    Case "01B": tempStr = "K"
    Case "02A": tempStr = "CO2"
    Case "03E": tempStr = "CREm"
    Case "04A": tempStr = "CL"
    Case "05A": tempStr = "BUN"
    Case "05D": tempStr = "BUNm"
    Case "06A": tempStr = "GLU"
    Case "06D": tempStr = "GLUCm"
    Case "07A": tempStr = "TP"
    Case "07B": tempStr = "M-TP"
    Case "07D": tempStr = "TPm"
    Case "08D": tempStr = "ALBm"
    Case "08E": tempStr = "PAB"
    Case "08M": tempStr = "MA"
    Case "09D": tempStr = "CALC"
    Case "10A": tempStr = "AMY"
    Case "11A": tempStr = "TBIL"
    Case "12A": tempStr = "DBIL"
    Case "14A": tempStr = "Hb"
    Case "14B": tempStr = "A1c"
    Case "24B": tempStr = "ApoB"
    
    Case "24C": tempStr = "ApoA"
    Case "30A": tempStr = "AST"
    Case "30B": tempStr = "ASD-"
    Case "31A": tempStr = "ALT"
    Case "31B": tempStr = "ALT-"
    Case "32A": tempStr = "CK"
    Case "32B": tempStr = "CK-"
    Case "33A": tempStr = "LD"
    Case "34A": tempStr = "LD-P"
    Case "35A": tempStr = "ALP"
    Case "36A": tempStr = "GGT"
    Case "40A": tempStr = "CKMB"
    Case "41A": tempStr = "URIC"
    Case "42B": tempStr = "TG"
    Case "42C": tempStr = "TG-B"
    Case "43D": tempStr = "PHOSm"
    Case "44A": tempStr = "CHOL"
    Case "46B": tempStr = "FE"
    Case "48A": tempStr = "MG"
    Case "50A": tempStr = "LIPA"
    Case "50B": tempStr = "LIWA"
    Case "51B": tempStr = "Ig-G"
    Case "52B": tempStr = "Ig-A"
    Case "53B": tempStr = "Ig-M"
    Case "54A": tempStr = "AMM"
    Case "55A": tempStr = "LAC"
    Case "56A": tempStr = "ETOH"
    Case "56B": tempStr = "ALC"
    Case "59A": tempStr = "CHE"
    Case "60A": tempStr = "LIP"
    Case "62A": tempStr = "DIG"
    Case "62B": tempStr = "DIGN"
    Case "63A": tempStr = "METQ"
    Case "64A": tempStr = "METD"
    Case "65A": tempStr = "PROX"
    Case "66A": tempStr = "PCP"
    Case "67C": tempStr = "PHE"
    Case "68C": tempStr = "PHY"
    Case "69C": tempStr = "THE"
    Case "70C": tempStr = "TOB"
    Case "71B": tempStr = "TRFN"
    Case "72C": tempStr = "GEN"
    Case "73A": tempStr = "UREA"
    Case "73D": tempStr = "UREAm"
    Case "79B": tempStr = "IBCT"
    Case "83A": tempStr = "HDLC"
    Case "83D": tempStr = "HDLD"
    Case "84A": tempStr = "AMPH"
    Case "85A": tempStr = "BARB"
    Case "86A": tempStr = "BENZ"
    Case "87A": tempStr = "COCM"
    Case "88A": tempStr = "THC"
    Case "88B": tempStr = "THC2"
    Case "88C": tempStr = "THC5"
    Case "98A": tempStr = "CRP"
    Case "90A": tempStr = "TU"
    Case "91A": tempStr = "T4"
    Case "92A": tempStr = "OP"
    Case "92B": tempStr = "OP2"
    Case "93B": tempStr = "ASO-"
    Case "93C": tempStr = "RF"
    Case "94A": tempStr = "SAL"
    Case "94M": tempStr = "ACTM"
    Case "95A": tempStr = "VPA"
    Case "98A": tempStr = "CAR"
    Case "99B": tempStr = "ICTER"
    Case "99C": tempStr = "LIPEM"
    Case "99D": tempStr = "HEMOL"
    Case "99E": tempStr = "CCWA"
    Case Else: tempStr = ""
End Select
If tempStr = "" Then
    getTest = Format(testCode, ">")
Else
    tempStr = tempStr & "(" & testCode & ")"
    getTest = tempStr
End If
End Function

Public Function AssayCode(mTest As String) As String
Dim tempStr As String
tempStr = ""
Select Case mTest
    Case "A01": tempStr = "ABHBSII"
    Case "A02": tempStr = "AFP"
    Case "A03": tempStr = "OV125AG"
    Case "A04": tempStr = "BR15-3AG"
    Case "A05": tempStr = "GI19-9AG"
    Case "A06": tempStr = "CEA"
    Case "A07": tempStr = "CHLAG"
    Case "A08": tempStr = "CHLBK"
    Case "A09": tempStr = ""
    Case "A10": tempStr = "CORTISOL"
    Case "A11": tempStr = "DIG"
    Case "A12": tempStr = "OTASE"
    Case "A13": tempStr = "IGM-TOXO"
    Case "A14": tempStr = "ESTRDL"
    Case "A15": tempStr = "UE3"
    Case "A16": tempStr = "TESTO"
    Case "A17": tempStr = "TBHCG2"
    Case "A18": tempStr = "DIL-HCG2"
    Case "A19": tempStr = "FERRITIN"
    Case "A20": tempStr = "FLTE"
    Case "A21": tempStr = "FT3"
    Case "A22": tempStr = "HGH"
    Case "A23": tempStr = "TG"
    Case "A24": tempStr = "FTINDEX"
    Case "A25": tempStr = "HAV-IGM"
    Case "A26": tempStr = "HAVAB"
    Case "A27": tempStr = "HBC-AB"
    Case "A28": tempStr = "HBC-IGM"
    Case "A29": tempStr = ""
    Case "A30": tempStr = "MYO"
    Case "A31": tempStr = "HBSAG"
    Case "A32": tempStr = "HBSAGBLK"
    Case "A33": tempStr = "HBSAGCTL"
    Case "A34": tempStr = "HCVPLUS"
    Case "A35": tempStr = ""
    Case "A36": tempStr = "HFSH"
    Case "A37": tempStr = "HIVABNEW"
    Case "A38": tempStr = ""
    Case "A39": tempStr = "HLH"
    Case "A40": tempStr = "INSULIN"
    Case "A41": tempStr = ""
    Case "A42": tempStr = "PRL"
    Case "A43": tempStr = "PROG"
    Case "A44": tempStr = ""
    Case "A45": tempStr = ""
    Case "A46": tempStr = "RUB-IGG"
    Case "A47": tempStr = "RUB-IGM"
    Case "A48": tempStr = "THEO"
    Case "A49": tempStr = "CK-MB"
    Case "A50": tempStr = "TOTT3"
    Case "A51": tempStr = "TOTIGE"
    Case "A52": tempStr = "TOTT4"
    Case "A53": tempStr = "IGG-TOXO"
    Case "A54": tempStr = ""
    Case "A55": tempStr = ""
    Case "A56": tempStr = ""
    Case "A57": tempStr = "TSH"
    Case "A58": tempStr = ""
    Case "A59": tempStr = "TU"
    Case "A60": tempStr = "VITB12"
    Case "A61": tempStr = "FT4"
    Case "A62": tempStr = "PSA-HYB"
    Case "A63": tempStr = "FREEPSA"
    Case "A64": tempStr = "AGHBS"
    Case "A65": tempStr = "AGHBSBLK"
    Case "A66": tempStr = "AGHBSCTL"
    Case "A67": tempStr = "CTNL"
    Case "A68": tempStr = "TGAB"
    Case "A69": tempStr = ""
    Case "A70": tempStr = ""
    Case "A71": tempStr = ""
    Case "A72": tempStr = "IFAB"
    Case "A73": tempStr = "DHEAS"
    Case "A74": tempStr = "BNP"
    Case "A75": tempStr = "FOL2"
    Case "A76": tempStr = "RBC2"
    Case "A77": tempStr = "DIL-AFP"
    Case "A78": tempStr = "FTSH"
    Case "A79": tempStr = "TPOAB"
    Case "A80": tempStr = "FT3"
    Case "A81": tempStr = "EPO"
    Case "A82": tempStr = ""
    Case "A83": tempStr = "DIL-FER"
    Case "A84": tempStr = "ATNI"
    Case "A85": tempStr = "PTH"
    Case "A86": tempStr = "PTHIO"
    Case "A87": tempStr = "IL-6"
    Case "A88": tempStr = "IL6RU"
    Case "A89": tempStr = "FPSA-WHO"
    Case "A90": tempStr = "PSA-WHO"
    Case "A91": tempStr = "FRT4"
    Case "A92": tempStr = "HGH2"
    Case "A93": tempStr = "THGAB"
    Case "A94": tempStr = "DHE-S"
    Case "A95": tempStr = "STFR"
    Case "A96": tempStr = "INHIBINA"
    Case "A97": tempStr = "HBSAB"
    Case "A98": tempStr = "HBSAGV3"
    Case "A99": tempStr = "HBSBKV3"
    Case "A100": tempStr = "HBSCTV3"
    Case "A102": tempStr = "MRUB"
    Case "A103": tempStr = "GTOXO"
    Case "A104": tempStr = "CEA2"
    Case "A105": tempStr = "FTSH2"
    Case "A107": tempStr = "HBAB3"
    Case "A110": tempStr = "CMV-G"
    Case Else: tempStr = ""
End Select
If tempStr = "" Then
    AssayCode = mTest
Else
    AssayCode = tempStr
End If
End Function
