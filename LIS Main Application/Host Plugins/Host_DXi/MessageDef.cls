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

Public Function segment_OBX(mess As Variant) As String
Dim strTemp As String
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrtemp3 As Variant
Dim arrtemp4() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim sampleresult As String
Dim strEndString As String
Dim StrDate As String
Dim dateTemp As String
Dim ExamName As String
Dim TempResult As String
Dim tempFlag As String
Dim getDateResult As Boolean
On Error GoTo errFound
getDateResult = True
mess = Replace(mess, Chr(4), "")
dateTemp = Format(Now, "YYYYMMddHHmmss")
ctr2 = 0
strTemp = ""
arrTemp = Split(mess, vbLf)
    For ctr = 0 To UBound(arrTemp)
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Mid(arrTemp(ctr), 3, 1) = "H" Then
            StrDate = Mid(arrTemp2(13), 1, 14)
            strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
        ElseIf Mid(arrTemp(ctr), 3, 1) = "P" Then
            If Len(Trim(strTemp)) > 0 Then strTemp = strTemp & "<SP>"
            getDateResult = True
        ElseIf Mid(arrTemp(ctr), 3, 1) = "R" Then
            If getDateResult Then
                getDateResult = False
                StrDate = Left(arrTemp2(12), 14)
                strEndString = "||||||" & StrDate & "|" & InstrumentID & "" & vbCr
            End If
            If Len(Trim(StrDate)) = 0 Then
                strEndString = "||||||" & dateTemp & "|" & InstrumentID & "" & vbCr
            End If
            ctr2 = ctr2 + 1
            If InStr(1, arrTemp2(2), "^") Then
                arrtemp3 = Split(arrTemp2(2), "^")
                ExamName = Format(arrtemp3(3), ">")
            End If
            If InStr(1, arrTemp2(3), "^") Then
                arrtemp4 = Split(arrTemp2(3), "^")
                TempResult = arrtemp4(0)
                tempFlag = arrtemp4(1)
            Else
                TempResult = arrTemp2(3)
            End If
            strTemp = strTemp & "OBX|" & ctr2 & "|ST|" & ExamName & "||" & TempResult & "|" & arrTemp2(4) & "||" & tempFlag & strEndString
        End If
    Next ctr
    If Len(Trim(strTemp)) > 0 Then
        segment_OBX = strTemp
    Else
        segment_OBX = "ERRCONV"
    End If
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp As Variant
Dim arrTemp2 As Variant
Dim arrtemp3 As Variant
Dim strTemp As String
Dim strHeader As String
Dim ctr As Integer
Dim getOrderInfo As Boolean
Dim arrOrder() As String
Dim NameReplace As String
Dim OrgValue As String
Dim tPatientID As String
NameReplace = ""
OrgValue = ""
getOrderInfo = False
On Error GoTo errFound
arrTemp = Split(mess, vbLf)
strHeader = "ORI|" & InstrumentID & "|"
strTemp = ""
For ctr = 0 To UBound(arrTemp)
    If Mid(arrTemp(ctr), 3, 1) = "P" Then
        getOrderInfo = True
        strTemp = strTemp & strHeader
        arrTemp2 = Split(arrTemp(ctr), "|")
        If Len(Trim(Mid(arrTemp2(2), 1, Len(arrTemp2(2)) - 5))) > 0 Then
            arrtemp3 = Trim(Mid(arrTemp2(2), 1, Len(arrTemp2(2)) - 5))
            If Len(Trim(arrtemp3)) > 0 Then
                NameReplace = "~!" & Format(arrtemp3, ">") & "!~"
                OrgValue = Format(arrtemp3, ">")
                strTemp = strTemp & NameReplace & "|" & "<SPECIMENID>" & "|"
            Else
                If Len(Trim(arrTemp2(2))) > 0 Then
                    strTemp = strTemp & arrTemp2(2) & "|" & "" & "|"
                Else
                    strTemp = strTemp & "<SPECIMENID>|<SPECIMENID>|"
                End If
            End If
        Else
            strTemp = strTemp & "<SPECIMENID>|<SPECIMENID>|"
        End If
        tPatientID = arrtemp3
        strTemp = strTemp & "||" & "<SPECIMENID>" & "|"
        strTemp = strTemp & "|||||||||||" & vbCrLf
    ElseIf Mid(arrTemp(ctr), 3, 1) = "O" Then
        getOrderInfo = False
        arrOrder = Split(arrTemp(ctr), "|")
        If Len(Trim(arrOrder(2))) > 0 Then
            If hasNumeric(arrOrder(2)) Then
                strTemp = Replace(strTemp, NameReplace, OrgValue)
                strTemp = Replace(strTemp, "<SPECIMENID>", Format(arrOrder(2), ">"))
            Else
                strTemp = Replace(strTemp, NameReplace, Format(arrOrder(2), ">") & "," & OrgValue)
                strTemp = Replace(strTemp, "<SPECIMENID>", "")
            End If
        Else
            strTemp = Replace(strTemp, NameReplace, OrgValue)
        End If
        NameReplace = ""
        OrgValue = ""
    End If
Next ctr
strTemp = Mid(strTemp, 1, Len(strTemp) - 1)
segment_OBI = strTemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Property Get InstrumentID() As String
    InstrumentID = mInstrumentID
End Property

Public Property Get Version() As String
    Version = App.Major & "." & App.Minor & "." & App.Revision
End Property

Public Property Get Comments() As String
    Comments = App.Comments
End Property

Public Property Get CompanyName() As String
    CompanyName = App.CompanyName
End Property

Public Property Get MessageFormat() As String
    MessageFormat = mMessageFormat
End Property

Public Property Get SectionCode() As String
    SectionCode = mSectionCode
End Property

Public Property Get QueryMode() As Boolean
    QueryMode = mQueryMode
End Property

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo As Variant
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX() As String
Dim arrOBI() As String
Dim tempstr As String
If segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempstr = ""
    arrOBX = Split(segment_OBX(message), "<SP>")
    arrOBI = Split(segment_OBI(message), vbCrLf)
    ctrOBX = UBound(arrOBX)
    ctrOBI = UBound(arrOBI)
    If ctrOBX = ctrOBI Then
        If ctrOBX > 0 Then
            For ctr = 0 To ctrOBX
                msgHL7format = arrOBX(ctr)
                OtherInfo = Split(arrOBI(ctr), "|")
                tempstr = tempstr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next ctr
        Else
            msgHL7format = segment_OBX(message)
            OtherInfo = Split(segment_OBI(message), "|")
            tempstr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempstr
End If
End Function

Public Function ProcessRequest(myMessage As String, Optional OpTrans1 As String = "", Optional OpTrans2 As String = "") As String
Dim tempstr As String
Dim tempstr2 As String
Dim ctr2 As Integer
Dim ctr3 As Integer
Dim msgArr() As String
Dim myArr() As String
Dim SPArr() As String
Dim SPCtr As Integer
Dim PSeqNumCtr As Integer
Dim OSeqNumCtr As Integer
Dim PrevPID As String
Dim mySpecimen As String
ctr2 = 1

If Len(Trim(myMessage)) > 0 Then
    If InStr(1, myMessage, "<SP>") > 0 Then
        SPArr() = Split(myMessage, "<SP>")
        If GetSetting(App.Title, "Settings", "CheckProcReq", "1") = "1" Then
            tempstr2 = ctr2 & "H|\^&|||LIS|||||||P|1|" & Format(Now, "YYYYMMddHHmmss")
            tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
            tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
            For SPCtr = 0 To UBound(SPArr)
                msgArr = Split(SPArr(SPCtr), vbCrLf)
                For ctr3 = 0 To UBound(msgArr) - 1
                    If Len(msgArr(ctr3)) > 0 Then
                        myArr = Split(msgArr(ctr3), "|")
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID <> myArr(22) Then
                            PSeqNumCtr = PSeqNumCtr + 1
                            tempstr2 = ctr2 & "P|" & PSeqNumCtr & "||" & myArr(22) & "||" & myArr(26) & "^" & myArr(27) & "^" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID = myArr(22) Then OSeqNumCtr = OSeqNumCtr + 1 Else OSeqNumCtr = 1
                        If InStr(1, UCase(myArr(29)), "SERUM") > 0 Then
                            mySpecimen = "Serum"
                        Else
                            mySpecimen = myArr(29)
                        End If
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||^^^" & myArr(4) & "|||||||||||" & mySpecimen & ""
                        tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        PrevPID = myArr(22)
                    End If
                Next
            Next
            If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
            tempstr2 = ctr2 & "L|1|N"
            tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        Else
            For SPCtr = 0 To UBound(SPArr)
                ctr2 = 1
                OSeqNumCtr = 0
                msgArr = Split(SPArr(SPCtr), vbCrLf)
                For ctr3 = 0 To UBound(msgArr) - 1
                    If Len(msgArr(ctr3)) > 0 Then
                        myArr = Split(msgArr(ctr3), "|")
                        tempstr2 = ctr2 & "H|\^&"
                        tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        If PrevPID <> myArr(22) Then
                            tempstr2 = ctr2 & "P|1||" & myArr(22) & "||" & myArr(26) & "^" & myArr(27) & "^" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "|" & Left(myArr(24), 1) & "|||||||||||||||||"
                            tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                            tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        End If
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        OSeqNumCtr = OSeqNumCtr + 1
                        If InStr(1, UCase(myArr(29)), "SERUM") > 0 Then
                            mySpecimen = "Serum"
                        Else
                            mySpecimen = myArr(29)
                        End If
                        tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||^^^" & myArr(4) & "|||||||||||" & mySpecimen & ""
                        tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                        tempstr2 = ctr2 & "L|1|N"
                        tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCrLf
                        PrevPID = myArr(22)
                    End If
                Next
                PrevPID = ""
            Next
        End If
    Else
        msgArr = Split(myMessage, vbCrLf)
        tempstr2 = ctr2 & "H|\^&|||LIS|||||||P|1|" & Format(Now, "YYYYMMddHHmmss")
        tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
        tempstr = Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
        OSeqNumCtr = 0
        For ctr3 = 0 To UBound(msgArr) - 1
            If Len(msgArr(ctr3)) > 0 Then
                myArr = Split(msgArr(ctr3), "|")
                If PrevPID <> myArr(22) Then
                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                    tempstr2 = ctr2 & "P|1|" & myArr(22) & "|||" & myArr(26) & "^" & myArr(27) & "^" & myArr(28) & "||" & Format(myArr(25), "yyyyMMdd") & "|" & Left(myArr(24), 1) & "|||||||||||||||||"
                    tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                    tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                End If
                If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
                OSeqNumCtr = OSeqNumCtr + 1
                If InStr(1, UCase(myArr(29)), "SERUM") > 0 Then
                    mySpecimen = "Serum"
                Else
                    mySpecimen = myArr(29)
                End If
                tempstr2 = ctr2 & "O|" & OSeqNumCtr & "|" & myArr(1) & "||^^^" & myArr(4) & "|||||||||||" & mySpecimen & ""
                tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
                tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
                PrevPID = myArr(22)
            End If
        Next
        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
        tempstr2 = ctr2 & "L|1|N"
        tempstr2 = Replace(Replace(tempstr2, "Ñ", "N"), "ñ", "n")
        tempstr = tempstr & Chr(2) & tempstr2 & vbCr & Chr(3) & ASTMChecksum(tempstr2) & vbCr & vbLf
    End If
End If
ProcessRequest = tempstr
End Function

Public Function ProcessHostQuery(AllMessage As String) As String
Dim tempAllMessage As String
Dim rtrnSampleID As String
Dim myArr() As String
Dim ArryQ() As String
Dim ctr As Integer

rtrnSampleID = ""
tempAllMessage = AllMessage

tempAllMessage = Replace(tempAllMessage, Chr(5), "")
tempAllMessage = Replace(tempAllMessage, Chr(4), "")

myArr = Split(tempAllMessage, vbLf)

For ctr = 0 To UBound(myArr)
    If Mid(myArr(ctr), 3, 1) = "Q" Then
        ArryQ = Split(myArr(ctr), "|")
        If Len(rtrnSampleID) > 0 Then
            rtrnSampleID = rtrnSampleID & "|" & Mid(ArryQ(2), InStr(1, ArryQ(2), "^") + 1)
        Else
            rtrnSampleID = Trim(Mid(ArryQ(2), InStr(1, ArryQ(2), "^") + 1))
        End If
    End If
Next

ProcessHostQuery = rtrnSampleID
    
End Function


Private Function ASTMChecksum(myStr As String) As String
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

Public Function Flags(mTrans As Integer, mString As String) As String
Dim tempstr As String
Dim tempArrStr() As String
If mTrans = 1 Then 'Receipt Flaggings
ElseIf mTrans = 2 Then 'Message Type
    tempstr = mString
    tempstr = Mid(tempstr, InStr(1, tempstr, Chr(2)) + 2, 1)
    tempstr = Format(tempstr, ">")
    If InStr(1, "HPORLQ", tempstr) > 0 Then
        Flags = tempstr
    Else
        Flags = "U"
    End If
End If
End Function


Public Sub showSettings()
    frmSettings.Show 1
End Sub

Private Sub Class_Initialize()
mInstrumentID = GetSetting("Host_DXi", "Settings", "InstrumentID", "DXi")
End Sub
