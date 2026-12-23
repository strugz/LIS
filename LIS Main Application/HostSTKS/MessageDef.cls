VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MessageDef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
 Option Explicit
Private transmissionMode As transMode

Public Enum transMode
    transSend = 1
    transReceive = 2
    transInquiry = 3
End Enum

Public Enum MessageType
    mtResult = 1
    mtQControl = 2
    mtInquiry = 3
    mtOrder = 4
    mtPoll = 5
    mtCalibration = 6
End Enum

Public Function HasMultipleParts() As Boolean
    HasMultipleParts = True
End Function

Public Function FlagType() As Integer
    FlagType = 2
End Function

Public Function SuspectField() As Boolean
     SuspectField = True
End Function

Public Function get_MessageType(mess As String) As MessageType
    get_MessageType = mtResult
End Function

Public Function get_AbnormalFlags(myInt As String) As String
Select Case Trim(myInt)
    Case "": get_AbnormalFlags = "" 'Normal
    Case "*R": get_AbnormalFlags = "Parameter affected by other parameter"
    Case "R": get_AbnormalFlags = "Review parameter"
    Case "H": get_AbnormalFlags = "Exceeds high laboratory set patient high action limit"
    Case "L": get_AbnormalFlags = "Exceeds low laboratory set patient low action limit"
    Case "E": get_AbnormalFlags = "Edited result"
    Case Else: get_AbnormalFlags = ""
End Select
End Function

Public Function get_OtherResultInfo(mess As String) As Variant
Dim sampleNum As String
Dim tmpVar As String
Dim tmpName As String
Dim ID1 As String
Dim ID2 As String
Dim tmpVar2(1 To 4) As String
Dim varSuspect(1 To 11) As String
Dim ctr As Integer
Dim startpoint As Integer
Dim strtemp As String
    sampleNum = Trim(Str(Val(Mid(mess, 22, 12))))
    If Len(sampleNum) < 3 Then sampleNum = String(3 - Len(sampleNum), "0") & sampleNum
    strtemp = "ORI|STKS|" 'Instrument ID
    ctr = 1
    tmpVar = ""
    ID1 = getMessageValues(mess, "ID1")
    ID2 = getMessageValues(mess, "ID2")
    If Len(ID2) > 0 Then tmpVar = ID2 Else tmpVar = ID1
    strtemp = strtemp & Trim(tmpVar) & "|" 'Patient Name / ID
    'tmpName = Trim(tmpVar)
    If IsNumeric(ID1) Then tmpVar = ID1 Else tmpVar = ID2
    
    '~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ by willie
    If Len(Trim(tmpVar)) = 0 Then
        If Len(ID2) > 0 Then tmpVar = ID2 Else tmpVar = ID1
    End If
    '~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ end
    
    strtemp = strtemp & Trim(tmpVar) & "|" 'Sample ID Number
    strtemp = strtemp & "" & "|" 'Rack Number
    strtemp = strtemp & "" & "|" 'Tube Position
    strtemp = strtemp & "" & "|" 'Sequence Number
    strtemp = strtemp & "" & "|" 'ID Information
    strtemp = strtemp & "" & "|" 'Reserve 1
    strtemp = strtemp & "" & "|" 'Reserve 2
    strtemp = strtemp & "" & "|" 'Reserve 3
    strtemp = strtemp & "" & "|" 'Reserve 4
    strtemp = strtemp & "" & "|" 'Reserve 5
    strtemp = strtemp & getDefinitive(mess) & "|" 'Reserve 6 - definitive
    strtemp = strtemp & "" & "|" 'Reserve 7
    strtemp = strtemp & "" & "|" 'Reserve 8
    If InStr(1, mess, "CONDITION") > 0 Then
        startpoint = InStr(1, mess, "CONDITION")
        tmpVar2(1) = 0: tmpVar2(2) = 0: tmpVar2(3) = 0: tmpVar2(4) = 0
        Do While startpoint > 0
            tmpVar = ""
            ctr = 1
            Do While Mid(mess, InStr(startpoint, mess, "CONDITION") + 9 + ctr, 1) <> Chr(13) And ctr <= Len(mess)
                tmpVar = tmpVar + Mid(mess, InStr(startpoint, mess, "CONDITION") + 9 + ctr, 1)
                ctr = ctr + 1
            Loop
            Select Case Trim(Format(tmpVar, ">"))
                Case "ABNORMAL WBC POP": tmpVar2(1) = "0"
                Case "ABNORMAL RBC POP": tmpVar2(2) = "0"
                Case "ABNORMAL PLT POP": tmpVar2(3) = "0"
                Case "VERIFY RETIC": tmpVar2(4) = "0"
            End Select
            startpoint = InStr(startpoint + 1, mess, "CONDITION")
        Loop
    End If
    tmpVar = tmpVar2(1) & tmpVar2(2) & tmpVar2(3) & tmpVar2(4)
    strtemp = strtemp & tmpVar & "|" 'Reserve 9
    strtemp = strtemp & "|" 'Reserve 10

    If InStr(1, mess, "SUSPECT") > 0 Then
        startpoint = InStr(1, mess, "SUSPECT")
        For ctr = 1 To 11
        varSuspect(ctr) = 0
    Next ctr
        Do While startpoint > 0
            tmpVar = ""
            ctr = 1
            Do While Mid(mess, InStr(startpoint, mess, "SUSPECT") + 7 + ctr, 1) <> Chr(13)
                tmpVar = tmpVar + Mid(mess, InStr(startpoint, mess, "SUSPECT") + 7 + ctr, 1)
                ctr = ctr + 1
            Loop
            Select Case Trim(Format(tmpVar, ">"))
                Case "BLASTS": varSuspect(1) = "1"
                Case "IMM GRANS/BANDS (1 OR 2)": varSuspect(2) = "1"
                Case "VARIANT LYMPHS": varSuspect(3) = "1"
                Case "REVIEW SLIDE": varSuspect(4) = "1"
                Case "NRBCS": varSuspect(5) = "1"
                Case "DIMORPHIC RBC POP": varSuspect(6) = "1"
                Case "MICRO RBCS/": varSuspect(7) = "1"
                Case "RBC FRAGMENTS": varSuspect(8) = "1"
                Case "RBC AGGLUTINATION": varSuspect(9) = "1"
                Case "PLATELET CLUMPS": varSuspect(10) = "1"
                Case "GIANT PLATELETS": varSuspect(11) = "1"
            End Select
            startpoint = InStr(startpoint + 1, mess, "SUSPECT")
        Loop
        tmpVar = ""
        For ctr = 1 To 11
            tmpVar = tmpVar & varSuspect(ctr)
        Next ctr
    End If
    strtemp = strtemp & tmpVar 'Reserve 11
    get_OtherResultInfo = Split(strtemp, "|")
End Function

Public Function segment_OBX(mess As String) As String
Dim strtemp As String
Dim StrDate As String
Dim strEndString As String
    If InStr(1, mess, "DATE") > 0 Then
        StrDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
    Else
        StrDate = CStr(Now)
    End If
    StrDate = Format(StrDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & StrDate & "|STKS" & vbCr
    strtemp = "OBX|1|ST|WBC||" & getStrResult(1, mess, "WBC") & "|x 10^3/uL||" & getStrResult(2, mess, "WBC") & strEndString
    strtemp = strtemp & "OBX|7|ST|RBC||" & getStrResult(1, mess, "RBC") & "|x 10^6/uL||" & getStrResult(2, mess, "RBC") & strEndString
    strtemp = strtemp & "OBX|8|ST|HGB||" & getStrResult(1, mess, "HGB") & "|g/dL||" & getStrResult(2, mess, "HGB") & strEndString
    strtemp = strtemp & "OBX|9|ST|HCT||" & getStrResult(1, mess, "HCT") & "|%||" & getStrResult(2, mess, "HCT") & strEndString
    strtemp = strtemp & "OBX|10|ST|MCV||" & getStrResult(1, mess, "MCV") & "|fL||" & getStrResult(2, mess, "MCV") & strEndString
    strtemp = strtemp & "OBX|11|ST|MCH||" & getStrResult(1, mess, "MCH") & "|pg||" & getStrResult(2, mess, "MCH") & strEndString
    strtemp = strtemp & "OBX|12|ST|MCHC||" & getStrResult(1, mess, "MCHC") & "|g/dL||" & getStrResult(2, mess, "MCHC") & strEndString
    strtemp = strtemp & "OBX|14|ST|PLT||" & getStrResult(1, mess, "PLT") & "|x 10^3uL||" & getStrResult(2, mess, "PLT") & strEndString
    
    strtemp = strtemp & "OBX|3|ST|LYMPH%||" & getStrResult(1, mess, "LY%") & "|%||" & getStrResult(2, mess, "LY%") & strEndString
    strtemp = strtemp & "OBX|4|ST|MONO%||" & getStrResult(1, mess, "MO%") & "|%||" & getStrResult(2, mess, "MO%") & strEndString
    strtemp = strtemp & "OBX|2|ST|NEUT%||" & getStrResult(1, mess, "NE%") & "|%||" & getStrResult(2, mess, "NE%") & strEndString
    strtemp = strtemp & "OBX|5|ST|EO%||" & getStrResult(1, mess, "EO%") & "|%||" & getStrResult(2, mess, "EO%") & strEndString
    strtemp = strtemp & "OBX|6|ST|BASO%||" & getStrResult(1, mess, "BA%") & "|%||" & getStrResult(2, mess, "BA%") & strEndString
    
    strtemp = strtemp & "OBX|13|ST|RDW-CV(%)||" & getStrResult(1, mess, "RDW") & "|%||" & getStrResult(2, mess, "RDW") & strEndString
    strtemp = strtemp & "OBX|15|ST|MPV(fL)||" & getStrResult(1, mess, "MPV") & "|fL||" & getStrResult(2, mess, "MPV") & strEndString
    '~*~*~*~*~*~* OTHERS ~*~*~*~*~*~*~*~*
    'strtemp = strtemp & "OBX|16|ST|LYMPH#||" & getStrResult(1, mess, "LY#") & "|x 10^3/uL||" & getStrResult(2, mess, "LY#") & strEndString
    'strtemp = strtemp & "OBX|17|ST|MONO#||" & getStrResult(1, mess, "MO#") & "|x 10^3/uL||" & getStrResult(2, mess, "MO#") & strEndString
    'strtemp = strtemp & "OBX|18|ST|NEUT#||" & getStrResult(1, mess, "NE#") & "|x 10^3/uL||" & getStrResult(2, mess, "NE#") & strEndString
    'strtemp = strtemp & "OBX|19|ST|EO#||" & getStrResult(1, mess, "EO#") & "|x 10^3/uL||" & getStrResult(2, mess, "EO#") & strEndString
    'strtemp = strtemp & "OBX|20|ST|BASO#||" & getStrResult(1, mess, "BA#") & "|x 10^3/uL||" & getStrResult(2, mess, "BA#") & strEndString
    
    'strtemp = strtemp & "OBX|21|ST|RDW-SD(fL)||" & Val(Mid(mess, InStr(1, mess, "WBC") + 4, 5)) & "|fL||" & Mid() & strEndString
    'strtemp = strtemp & "OBX|21|ST|PDW(fL)||" & getStrResult(1, mess, "PDW") & "|fL||" & getStrResult(2, mess, "PDW") & strEndString
    'strtemp = strtemp & "OBX|22|ST|P-LCR(%)||" & Val() & "|%||" & Mid() & strEndString
    segment_OBX = strtemp
End Function

Private Function getStrResult(mArg As Byte, mess As String, searchString As String)
Dim myValues(1 To 2) As String
Dim partString As String
Dim startpoint As Integer
Dim ctr As Integer
myValues(1) = ""
myValues(2) = ""
partString = ""
ctr = 0
startpoint = InStr(1, mess, searchString)
    If startpoint > 0 Then
        Do While (Mid(mess, startpoint + ctr, 1) <> Chr(13) And startpoint + ctr <= Len(mess))
            partString = partString + Mid(mess, startpoint + ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Trim(Replace(partString, searchString, ""))
        ctr = 1
        Do While Mid(partString, ctr, 1) <> " " And ctr <= Len(partString)
            myValues(1) = myValues(1) & Mid(partString, ctr, 1)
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

Public Function hasSTX(mess As String) As Boolean
    If InStr(1, mess, Chr(2)) > 0 Then hasSTX = True Else hasSTX = False
End Function

Public Function hasETX(mess As String) As Boolean
    If InStr(1, mess, Chr(3)) > 0 Then hasETX = True Else hasETX = False
End Function

Public Sub showSettings()
    MsgBox "Not Supported"
End Sub

Public Sub showDLResult(mInstrumentId As String)
    With frmResultViewer
        .wInstrumentID = mInstrumentId
        .show 1
    End With
End Sub

Public Sub showUnprocessed(mDate As Date)
    With frmProcessRaw
        .wPassDate = mDate
        .show 1
    End With
End Sub

Public Function setSuspectFlags(mNum As Integer, mValue As String) As String
If Mid(mValue, mNum, 1) = 1 Then
    Select Case mNum
        Case 1: setSuspectFlags = "BLASTS"
        Case 2: setSuspectFlags = "IMM GRANS/BANDS (1 OR 2)"
        Case 3: setSuspectFlags = "VARIANT LYMPHS"
        Case 4: setSuspectFlags = "REVIEW SLIDE"
        Case 5: setSuspectFlags = "NRBCS"
        Case 6: setSuspectFlags = "DIMORPHIC RBC POP"
        Case 7: setSuspectFlags = "MICRO RBCS/"
        Case 8: setSuspectFlags = "RBC FRAGMENTS"
        Case 9: setSuspectFlags = "RBC AGGLUTINATION"
        Case 10: setSuspectFlags = "PLATELET CLUMPS"
        Case 11: setSuspectFlags = "GIANT PLATELETS"
    End Select
End If
End Function

Public Function setCBCFlags(mNum As Integer, mValue As String) As String
If Mid(mValue, mNum, 1) = 1 Then
    Select Case mNum
        Case 1: setCBCFlags = "LEUKOPENIA"
        Case 2: setCBCFlags = "LEUKOCYTOSIS"
        Case 3: setCBCFlags = "NEUTROPENIA %"
        Case 4: setCBCFlags = "NEUTROPENIA #"
        Case 5: setCBCFlags = "NEUTROPHILIA %"
        Case 6: setCBCFlags = "NEUTROPHILIA #"
        Case 7: setCBCFlags = "LYMPHOPENIA %"
        Case 8: setCBCFlags = "LYMPHOPENIA #"
        Case 9: setCBCFlags = "LYMPHOCYTOSIS %"
        Case 10: setCBCFlags = "LYMPHOCYTOSIS #"
        Case 11: setCBCFlags = "MONOCYTOSIS %"
        Case 12: setCBCFlags = "MONOCYTOSIS #"
        Case 13: setCBCFlags = "EOSINOPHILIA %"
        Case 14: setCBCFlags = "EOSINOPHILIA #"
        Case 15: setCBCFlags = "BASOPHILIA %"
        Case 16: setCBCFlags = "BASOPHILIA #"
        Case 17: setCBCFlags = "ANEMIA"
        Case 18: setCBCFlags = "1+ ANISOCYTOSIS"
        Case 19: setCBCFlags = "2+ ANISOCYTOSIS "
        Case 20: setCBCFlags = "3+ ANISOCYTOSIS"
        Case 21: setCBCFlags = "1+ MICROCYTOSIS"
        Case 22: setCBCFlags = "2+ MICROCYTOSIS"
        Case 23: setCBCFlags = "3+ MICROCYTOSIS"
        Case 24: setCBCFlags = "1+ MACROCYTOSIS"
        Case 25: setCBCFlags = "2+ MACROCYTOSIS"
        Case 26: setCBCFlags = "3+ MACROCYTOSIS"
        Case 27: setCBCFlags = "1+ HYPOCHROMIA"
        Case 28: setCBCFlags = "2+ HYPOCHROMIA"
        Case 29: setCBCFlags = "3+ HYPOCHROMIA"
        Case 30: setCBCFlags = "1+ POIKILOCYTOSIS"
        Case 31: setCBCFlags = "2+ POIKILOCYTOSIS"
        Case 32: setCBCFlags = "3+ POIKILOCYTOSIS"
        Case 33: setCBCFlags = "ERYTHROCYTOSIS"
        Case 34: setCBCFlags = "PANCYTOPENIA"
        Case 35: setCBCFlags = "THROMBOCYTOPENIA"
        Case 36: setCBCFlags = "THROMBOCYTOSIS"
        Case 37: setCBCFlags = "SMALL PLATELETS"
        Case 38: setCBCFlags = "LARGE PLATELETS"
        Case Else:  setCBCFlags = "UNKNOWN"
    End Select
End If
End Function

Public Function setIPmessage(message As String) As String
Dim myStr As String
    If Mid(message, 1, 1) = "1" Then myStr = "WBC SUSPECT|" Else myStr = "|"
    If Mid(message, 2, 1) = "1" Then myStr = myStr & "RBC SUSPECT|" Else myStr = myStr & "|"
    If Mid(message, 3, 1) = "1" Then myStr = myStr & "PLT SUSPECT" Else myStr = myStr & ""
    setIPmessage = myStr
End Function

Public Function MsgNumber(message As String) As Integer
Dim tempNum As String
    tempNum = Mid(message, InStr(1, message, Chr(2)) + 1, 2)
    If IsNumeric(tempNum) Then MsgNumber = Val(tempNum) Else MsgNumber = 0
End Function

Public Function MsgCount(message As String) As Integer
Dim tempStr As String
    tempStr = Mid(message, 1, InStr(1, message, Chr(2)) - 1)
    If IsNumeric(tempStr) Then MsgCount = Val(tempStr) Else MsgCount = 0
End Function

Public Function PartMessage(message As String) As String
Dim ctr As Double
Dim tempStr As String
Dim start As Boolean
Dim strEnd As Boolean
start = False
strEnd = False
tempStr = ""
For ctr = 1 To Len(message)
    If Mid(message, ctr, 1) = Chr(2) Then start = True
    If start Then
        tempStr = tempStr + Mid(message, ctr, 1)
        If Mid(message, ctr, 1) = Chr(3) Then
            strEnd = True
            Exit For
        End If
    End If
Next ctr
If strEnd Then
    tempStr = Mid(tempStr, 4, Len(tempStr) - 8)
    PartMessage = tempStr
Else
    PartMessage = ""
End If
End Function

Public Function PartMessageEnd(message As String) As String
Dim tempStr As String
    tempStr = Mid(message, InStr(1, message, Chr(3)) + 1)
    PartMessageEnd = tempStr
End Function

Private Function getDefinitive(myMess As String) As String
Dim mFlags(1 To 38) As String
Dim tempStr As String
Dim ctr As Integer
Dim startpoint As Integer
For ctr = 1 To 38
    mFlags(ctr) = 0
Next ctr
    If InStr(1, myMess, "DEFINIT") > 0 Then
        startpoint = InStr(1, myMess, "DEFINIT")
        Do While startpoint > 0
            tempStr = ""
            ctr = 1
            Do While Mid(myMess, InStr(startpoint, myMess, "DEFINIT") + 7 + ctr, 1) <> Chr(13)
                tempStr = tempStr + Mid(myMess, InStr(startpoint, myMess, "DEFINIT") + 7 + ctr, 1)
                ctr = ctr + 1
            Loop
            Select Case Trim(Format(tempStr, ">"))
                Case "LEUKOPENIA": mFlags(1) = "1"
                Case "LEUKOCYTOSIS": mFlags(2) = "1"
                Case "NEUTROPENIA %": mFlags(3) = "1"
                Case "NEUTROPENIA #": mFlags(4) = "1"
                Case "NEUTROPHILIA %": mFlags(5) = "1"
                Case "NEUTROPHILIA #": mFlags(6) = "1"
                Case "LYMPHOPENIA %": mFlags(7) = "1"
                Case "LYMPHOPENIA #": mFlags(8) = "1"
                Case "LYMPHOCYTOSIS %": mFlags(9) = "1"
                Case "LYMPHOCYTOSIS #": mFlags(10) = "1"
                Case "MONOCYTOSIS %": mFlags(11) = "1"
                Case "MONOCYTOSIS #": mFlags(12) = "1"
                Case "EOSINOPHILIA %": mFlags(13) = "1"
                Case "EOSINOPHILIA #": mFlags(14) = "1"
                Case "BASOPHILIA %": mFlags(15) = "1"
                Case "BASOPHILIA #": mFlags(16) = "1"
                Case "ANEMIA": mFlags(17) = "1"
                Case "1+ ANISOCYTOSIS": mFlags(18) = "1"
                Case "2+ ANISOCYTOSIS ": mFlags(19) = "1"
                Case "3+ ANISOCYTOSIS": mFlags(20) = "1"
                Case "1+ MICROCYTOSIS": mFlags(21) = "1"
                Case "2+ MICROCYTOSIS": mFlags(22) = "1"
                Case "3+ MICROCYTOSIS": mFlags(23) = "1"
                Case "1+ MACROCYTOSIS": mFlags(24) = "1"
                Case "2+ MACROCYTOSIS": mFlags(25) = "1"
                Case "3+ MACROCYTOSIS": mFlags(26) = "1"
                Case "1+ HYPOCHROMIA": mFlags(27) = "1"
                Case "2+ HYPOCHROMIA": mFlags(28) = "1"
                Case "3+ HYPOCHROMIA": mFlags(29) = "1"
                Case "1+ POIKILOCYTOSIS": mFlags(30) = "1"
                Case "2+ POIKILOCYTOSIS": mFlags(31) = "1"
                Case "3+ POIKILOCYTOSIS": mFlags(32) = "1"
                Case "ERYTHROCYTOSIS": mFlags(33) = "1"
                Case "PANCYTOPENIA": mFlags(34) = "1"
                Case "THROMBOCYTOPENIA": mFlags(35) = "1"
                Case "THROMBOCYTOSIS": mFlags(36) = "1"
                Case "SMALL PLATELETS": mFlags(37) = "1"
                Case "LARGE PLATELETS": mFlags(38) = "1"
            End Select
            startpoint = InStr(startpoint + 1, myMess, "DEFINIT")
        Loop
        tempStr = ""
    End If
    For ctr = 1 To 38
        tempStr = tempStr & mFlags(ctr)
    Next ctr
    getDefinitive = tempStr
End Function

Public Function getMessageValues(mess As String, searchString As String) As String
Dim partString As String
Dim startpoint As Integer
Dim ctr As Integer
partString = ""
ctr = 0
startpoint = InStr(1, mess, searchString)
    If startpoint > 0 Then
        Do While Mid(mess, startpoint + ctr, 1) <> Chr(13)
            partString = partString + Mid(mess, startpoint + ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Replace(partString, searchString, "")
        partString = Trim$(Replace(partString, Chr(13), ""))
    End If
    getMessageValues = partString
End Function

Public Function passRequestOrder(mess As String, Optional ArgValue As String = "0") As String
Dim tempArray As Variant
Dim tempStr As String
Dim tempstr2 As String
tempArray = Split(mess, "|")
tempstr2 = Right(Left(tempArray(6), Len(tempArray(6)) - 1), Len(Left(tempArray(6), Len(tempArray(6)) - 1)) - 1)
tempstr2 = String(13 - Len(tempstr2), "0") & tempstr2
tempStr = Chr(2) & "S" & ArgValue & Format(tempArray(8), "yyyymmdd") & String(12 - Len(tempArray(3)), "0") & tempArray(3) & _
         String(4 - Len(tempArray(1)), "0") & tempArray(1) & String(2 - Len(tempArray(2)), "0") & tempArray(2) & "1" & _
         tempstr2 & String(25 - Len(Mid(tempArray(4), 1, 25)), " ") & Mid(tempArray(4), 1, 25) & String(1 - Len(tempArray(10)), "U") & tempArray(10) & _
         Format(tempArray(11), "yyyymmdd") & _
         tempstr2 & String(15 - Len(Mid(tempArray(12), 1, 15)), " ") & Mid(tempArray(12), 1, 15) & _
         String(8 - Len(tempArray(13)), " ") & tempArray(13) & String(40 - Len(tempArray(14)), " ") & tempArray(14) & _
         "1111111111111111111111110000000" & Chr(3)
passRequestOrder = tempStr
End Function

