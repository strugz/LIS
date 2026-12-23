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

Public Function segment_OBX(mess As String) As String
Dim strtemp As String
Dim arrTemp() As String
Dim arrtemp2() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim strEndString2 As String
Dim StrDate As String
On Error GoTo errFound
mess = Replace(mess, "]", ",")
mess = Replace(mess, "[", "")
arrTemp = Split(mess, vbCrLf)
ctr2 = 0
For ctr = 0 To UBound(arrTemp)
    arrtemp2 = Split(Replace(arrTemp(ctr), " ", ""), ",")
    Select Case arrtemp2(2)
        Case "01"
            StrDate = arrtemp2(3) & arrtemp2(4)
            strEndString = "||||||" & formatDT(StrDate, 4) & "|" & mInstrumentID & "" & vbCrLf
            strEndString2 = "||||||" & formatDT(StrDate, 4) & "|" & "ACCESS" & "" & vbCrLf
        Case "03"
            If IsNumeric(Trim(arrtemp2(15))) Then
                If Left(Trim(arrtemp2(10)), 1) = "A" Then
                    strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & AssayCode(Trim(arrtemp2(10))) & "||" & Trim(arrtemp2(15)) & "|" & Trim(arrtemp2(19)) & "||" & Trim(arrtemp2(20)) & strEndString2
                Else
                    strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & Trim(arrtemp2(10)) & "||" & Trim(arrtemp2(15)) & "|" & Trim(arrtemp2(19)) & "||" & Trim(arrtemp2(20)) & strEndString
                End If
                ctr2 = ctr2 + 1
            Else
                If Trim(arrtemp2(18)) = "1" Then
                    If Left(Trim(arrtemp2(10)), 1) = "A" Then
                        strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & AssayCode(Trim(arrtemp2(10))) & "||" & "SUPRESSED" & "|" & Trim(arrtemp2(19)) & "||" & Trim(arrtemp2(20)) & strEndString2
                    Else
                        strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & Trim(arrtemp2(10)) & "||" & "SUPRESSED" & "|" & Trim(arrtemp2(19)) & "||" & Trim(arrtemp2(20)) & strEndString
                    End If
                    ctr2 = ctr2 + 1
                Else
                    If Left(Trim(arrtemp2(10)), 1) = "A" Then
                        strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & AssayCode(Trim(arrtemp2(10))) & "||" & Trim(arrtemp2(15)) & "|" & Trim(arrtemp2(19)) & "||" & Trim(arrtemp2(20)) & strEndString2
                    Else
                        strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & Trim(arrtemp2(10)) & "||" & Trim(Replace(arrtemp2(15), " ", "")) & "|" & Trim(arrtemp2(19)) & "||" & Trim(arrtemp2(20)) & strEndString
                    End If
                    ctr2 = ctr2 + 1
                End If
            End If
        Case "11"
            If Left(Trim(arrtemp2(10)), 1) = "A" Then
                strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & AssayCode(Trim(arrtemp2(10))) & "||" & Trim(arrtemp2(12)) & "|" & Trim(Left(arrtemp2(13), Len(arrtemp2(13)) - 1)) & "||" & Trim(arrtemp2(2)) & strEndString2
            Else
                strtemp = strtemp & "OBX|" & ctr2 & "|ST|" & Trim(arrtemp2(10)) & "||" & Trim(arrtemp2(12)) & "|" & Trim(Left(arrtemp2(13), Len(arrtemp2(13)) - 1)) & "||" & Trim(arrtemp2(2)) & strEndString
            End If
            ctr2 = ctr2 + 1
        Case "05"
    End Select
Next ctr
    segment_OBX = strtemp
errFound:
    If Err.Number <> 0 Then
        segment_OBX = "ERRCONV"
    End If
End Function

Public Function segment_OBI(mess As String) As String
Dim arrTemp() As String
Dim arrtemp2() As String
Dim ctr As Integer
Dim strtemp As String
Dim tempDate As String
On Error GoTo errFound
tempDate = ""
strtemp = "ORI|" & InstrumentID & "|" 'Instrument ID
arrTemp = Split(mess, vbCrLf)
    For ctr = 0 To UBound(arrTemp)
    arrtemp2 = Split(Replace(arrTemp(ctr), Chr(160), ""), ",")
        Select Case arrtemp2(2)
            Case "01"
                strtemp = strtemp & Replace(Trim(arrtemp2(15)), "'", "") & "," & Replace(Trim(arrtemp2(16)), "'", "") & " " & Replace(Trim(arrtemp2(17)), "'", "") & "|" 'Name / Patient ID
                strtemp = strtemp & Trim(arrtemp2(12)) & "|" 'Sample ID Number
                strtemp = strtemp & arrtemp2(7) & "|" 'Rack Number
                strtemp = strtemp & arrtemp2(8) & "|" 'Tube Position
                strtemp = strtemp & Trim(arrtemp2(12)) & "|" 'Sequence Number
                strtemp = strtemp & Trim(arrtemp2(18)) & "|" 'Patient ID
                If Len(Trim(arrtemp2(25))) > 0 Then
                    strtemp = strtemp & formatDT(Trim(arrtemp2(25)), 1) & "|" 'Birthdate
                Else
                    strtemp = strtemp & "" & "|" 'Birthdate
                End If
                strtemp = strtemp & Trim(arrtemp2(22)) & "|" 'Room
                strtemp = strtemp & Trim(arrtemp2(23)) & "|" 'Age
                strtemp = strtemp & GetSex(Trim(arrtemp2(26))) & "|" 'Sex
                strtemp = strtemp & getSampleTypeCodes(Trim(arrtemp2(11))) & "|" 'Specimen
                strtemp = strtemp & "" & "|" 'Reserve 6 - definitive
                strtemp = strtemp & Trim(arrtemp2(19)) & "|" 'Doctor
                strtemp = strtemp & "" & "|" 'Reserve 8
                strtemp = strtemp & "" & "|" 'Reserve 9
                strtemp = strtemp & "|" 'Operator
                strtemp = strtemp & "" 'Comments
            Case Else
                Exit For
        End Select
    Next ctr
segment_OBI = strtemp
errFound:
    If Err.Number <> 0 Then
        segment_OBI = "ERRCONV"
    End If
End Function

Public Property Get InstrumentID() As String
    InstrumentID = GetSetting(App.Title, "Settings", "InstrumentID", "DXCSYS")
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

Public Function TextDisplay(message As String) As String
Dim msgHL7format As String
Dim OtherInfo As Variant
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX() As String
Dim arrOBI() As String
Dim tempStr As String
If segment_OBX(message) = "ERRCONV" Then
    TextDisplay = "Error in conversion..."
Else
    tempStr = ""
    arrOBX = Split(segment_OBX(message), "<SP>")
    arrOBI = Split(segment_OBI(message), vbCrLf)
    ctrOBX = UBound(arrOBX)
    ctrOBI = UBound(arrOBI)
    If ctrOBX = ctrOBI Then
        If ctrOBX > 0 Then
            For ctr = 0 To ctrOBX
                msgHL7format = arrOBX(ctr)
                OtherInfo = Split(arrOBI(ctr), "|")
                tempStr = tempStr & DisplayResult2Text(msgHL7format, OtherInfo)
            Next ctr
        Else
            msgHL7format = segment_OBX(message)
            OtherInfo = Split(segment_OBI(message), "|")
            tempStr = DisplayResult2Text(msgHL7format, OtherInfo)
        End If
    End If
    TextDisplay = tempStr
End If
End Function

Public Function ProcessRequest(myMessage As String, Optional Trans As String = "ADD", Optional OpRack As String = "", Optional OpCassPos As String = "", Optional RequestedSampleID As String = "") As String
Dim arrTemp() As String
Dim arrtemp2() As String
Dim tempStr As String
Dim tempStr2 As String
Dim tempExams As String
Dim ctr As Integer
Dim numExm As Integer
Dim mAge As String
Dim mAgeUnit As String
Dim mTrans As String
Dim mName As String
Dim fName As String
Dim lName As String
Dim hasReRun As Boolean

tempStr = ""
tempStr2 = ""
tempExams = ""
mName = ""
lName = ""
fName = ""
numExm = 0
hasReRun = False
Select Case Trans
    Case "ADD"
        mTrans = 1
    Case "UPDATE"
        mTrans = 1
    Case Else
        mTrans = 1
End Select
If Len(myMessage) > 0 And InStr(1, myMessage, vbCrLf) > 0 Then
    arrTemp = Split(myMessage, vbCrLf)
    For ctr = 0 To UBound(arrTemp)
        If Len(arrTemp(ctr)) > 0 And InStr(1, arrTemp(ctr), "|") > 0 Then
            arrtemp2 = Split(arrTemp(ctr), "|")
            
            If ctr = 0 Then
                mAge = Trim(CStr(Val(arrtemp2(11))))
                mAge = String(3 - Len(Mid(mAge, 1, 3)), " ") & Mid(mAge, 1, 3)
                If InStr(1, arrtemp2(11), " ") > 0 Then
                    Select Case Format(Trim(Mid(Trim(arrtemp2(11)), InStr(1, arrtemp2(11), " "))), ">")
                        Case "MONTH", "MONTHS"
                            mAgeUnit = "4"
                        Case "DAY", "DAYS"
                            mAgeUnit = "2"
                        Case Else
                            mAgeUnit = "5"
                    End Select
                Else
                    mAgeUnit = "5"
                End If
                lName = arrtemp2(26)
                lName = Replace(lName, Chr(209), "N")
                lName = Replace(lName, ".", " ")
                lName = Replace(lName, ",", " ")
                lName = Replace(lName, "  ", " ")
                lName = Replace(lName, "'", "")
                lName = Trim(Mid(lName, 1, 18))
                lName = lName & String(18 - Len(lName), " ")
                

                fName = arrtemp2(27)
                fName = Replace(fName, Chr(209), "N")
                fName = Replace(fName, ".", " ")
                fName = Replace(fName, ",", " ")
                fName = Replace(fName, "  ", " ")
                fName = Replace(fName, "'", "")
                fName = Trim(Mid(fName, 1, 15))
                fName = fName & String(15 - Len(fName), " ")
                
                mName = arrtemp2(28)
                mName = Replace(mName, Chr(209), "N")
                mName = Replace(mName, ".", " ")
                mName = Replace(mName, ",", " ")
                mName = Replace(mName, "  ", " ")
                mName = Replace(mName, "'", "")
                mName = Mid(mName, 1, 1)
                mName = mName & String(1 - Len(mName), " ")

                tempStr = "[ 0,801,01,   0, 0," & "<myTrans>" & ",RO," & getSpecimen(arrtemp2(29)) & "," & Mid(arrtemp2(1), 1, 15) & String(15 - Len(Mid(arrtemp2(1), 1, 15)), " ") & _
                    "," & String(20, " ") & "," & String(12, " ") & "," & String(25, " ") & "," & lName & _
                    "," & fName & "," & mName & _
                    "," & Mid(arrtemp2(22), 1, 15) & String(15 - Len(Mid(arrtemp2(22), 1, 15)), " ") & "," & String(18, " ") & "," & String(8, " ") & "," & String(4, " ") & _
                    "," & String(20, " ") & "," & mAge & "," & mAgeUnit & "," & Mid(Format(arrtemp2(25), "ddMMyyyy"), 1, 8) & String(8 - Len(Mid(Format(arrtemp2(25), "ddMMyyyy"), 1, 8)), " ") & _
                    "," & Mid(arrtemp2(24), 1, 1) & String(1 - Len(Mid(arrtemp2(24), 1, 1)), " ") & "," & String(45, " ") & "," & String(7, " ") & "," & String(4, " ") & _
                    "," & String(4, " ") & "," & String(2, " ") & "," & String(6, " ") & ","
            Else
                Exit For
            End If
        End If
    Next ctr
    For ctr = 0 To UBound(arrTemp)
        If Len(arrTemp(ctr)) > 0 And InStr(1, arrTemp(ctr), "|") > 0 Then
            arrtemp2 = Split(arrTemp(ctr), "|")
            If Not hasReRun Then
                If Trim(arrtemp2(5)) = "4" Then hasReRun = True
            End If
            If numExm = 0 And InStr(1, "024", Trim(arrtemp2(5))) > 0 Then
                tempExams = Mid(arrtemp2(4), 1, 4) & String(4 - Len(Mid(arrtemp2(4), 1, 4)), " ") & ",0"
                numExm = numExm + 1
            ElseIf numExm > 0 And InStr(1, "024", (arrtemp2(5))) > 0 Then
                tempExams = tempExams & "," & Mid(arrtemp2(4), 1, 4) & String(4 - Len(Mid(arrtemp2(4), 1, 4)), " ") & ",0"
                numExm = numExm + 1
            End If
        End If
    Next ctr
    
    If numExm > 0 Then
        tempStr2 = tempStr & String(3 - Len(Trim(CStr(numExm))), "0") & Trim(CStr(numExm)) & "," & tempExams & "]"
        If hasReRun = False And Len(Trim(tempStr2)) > 0 Then
            tempStr2 = Replace(tempStr2, "<myTrans>", "0")
            tempStr2 = tempStr2 & CXCheckSum(tempStr2)
            ProcessRequest = tempStr2 & vbCrLf
        ElseIf hasReRun = True And Len(Trim(tempStr2)) > 0 Then
            tempStr2 = Replace(tempStr2, "<myTrans>", "0")
            tempStr2 = tempStr2 & CXCheckSum(tempStr2)
            ProcessRequest = tempStr2 & vbCrLf
        Else
            ProcessRequest = ""
        End If
    Else
        ProcessRequest = ""
    End If
Else
    ProcessRequest = ""
End If
End Function

Public Function ProcessHostQuery(myStr As String) As String
Dim arrTemp() As String
Dim tempStr As String
Dim ctr As Integer
Dim myStrNew As String
myStrNew = Replace(myStr, "[", "")
myStrNew = Replace(myStr, "]", ",")
'myStrNew = Replace(myStrNew, "o", "0")
tempStr = ""
If Len(Trim(myStrNew)) > 0 And InStr(1, myStrNew, ",") Then
    arrTemp = Split(myStrNew, ",")
    For ctr = 1 To 4
        If ctr = 1 Then
            If Len(Trim(Replace(arrTemp(ctr + 2), Chr(160), ""))) > 0 Then
                tempStr = tempStr & Trim(arrTemp(ctr + 2))
            End If
        Else
            If Len(Trim(Replace(arrTemp(ctr + 2), Chr(160), ""))) > 0 Then
                tempStr = tempStr & "|" & Trim(arrTemp(ctr + 2))
            End If
        End If
    Next ctr
End If
'ProcessHostQuery = Replace(tempStr, "°", "0")
ProcessHostQuery = tempStr
End Function

Public Function GetProcessedRequestID(myMessage As String) As String
Dim arrTemp() As String
Dim tempStr As String
Dim tempMsg As String
tempMsg = Replace(myMessage, "[", "")
tempMsg = Replace(tempMsg, "]", ",")
'tempMsg = Replace(tempMsg, "o", "0")
tempStr = "|"
If Len(tempMsg) > 0 And InStr(1, tempMsg, ",") Then
    arrTemp = Split(tempMsg, ",")
    tempStr = Trim(arrTemp(7)) & "|" & Trim(arrTemp(3)) & "|" & Trim(arrTemp(5)) & "|" & Trim(arrTemp(6)) & "|" & Trim(arrTemp(4))
    '<Sample Number>|<Error/Return Code>|<Rack>|<CassPoss>|<AccessionNum>
End If
GetProcessedRequestID = tempStr
End Function

Private Function getSpecimen(mySpecimen As String, Optional SpecimenRun As String = "") As String
Dim tempSpecimen As String
If Len(Trim(SpecimenRun)) > 0 Then
    tempSpecimen = SpecimenRun
Else
    tempSpecimen = mySpecimen
End If
Select Case tempSpecimen
    Case "SERUM"
        getSpecimen = "SE"
    Case "PLASMA"
        getSpecimen = "PL"
    Case "URINE"
        getSpecimen = "UR"
    Case "TIMED URINE"
        getSpecimen = "TU"
    Case "SPINAL FLUID", "CSF", "OTHER FLUIDS"
        getSpecimen = "SF"
    Case "OTHER"
        getSpecimen = "OT"
    Case "NO"
        getSpecimen = "OT"
    Case Else
        getSpecimen = "OT"
End Select
End Function

Private Function SampleStatus(mStatus As String) As String
Select Case Val(mStatus)
    Case 0: SampleStatus = ""
    Case 1: SampleStatus = "Bad Message"
    Case 2: SampleStatus = "Busy"
    Case 3: SampleStatus = "Not Configured"
    Case 4: SampleStatus = "Non ORDAC"
    Case 5: SampleStatus = "Dilution Error"
    Case 6: SampleStatus = "Control not Configured"
    Case 7: SampleStatus = "Calibrator Rack Only"
    Case 8: SampleStatus = "Not Used"
    Case 9: SampleStatus = "LX20 Error"
    Case 10: SampleStatus = "Completed Sample"
    Case 11: SampleStatus = "Incompatible Fluid Type"
    Case 12: SampleStatus = "Incompatible Test Type"
    Case 13: SampleStatus = "Incompatible Patient Name"
    Case 14: SampleStatus = "Sample ID same as Control ID"
    Case 15: SampleStatus = "Rack Number too Large"
    Case Else: SampleStatus = "Unknown Sample Error"
End Select
End Function


Public Function Flags(mTrans As Integer, mString As String) As String
Dim tempStr As String
Dim tempArrStr() As String
If mTrans = 1 Then 'Receipt Flaggings
    tempStr = mString
    tempStr = Replace(tempStr, "[", ",")
    tempStr = Replace(tempStr, "]", ",")
    tempArrStr = Split(mString, ",")
    Select Case Val(Trim(tempArrStr(3)))
        Case 0: Flags = ""
        Case 1: Flags = "Bad Message"
        Case 2: Flags = "Busy"
        Case 3: Flags = "Not Configured"
        Case 4: Flags = "Non ORDAC"
        Case 5: Flags = "Dilution Error"
        Case 6: Flags = "Control not Configured"
        Case 7: Flags = "Calibrator Rack Only"
        Case 8: Flags = "Not Used"
        Case 9: Flags = "LX20 Error"
        Case 10: Flags = "Completed Sample"
        Case 11: Flags = "Incompatible Fluid Type"
        Case 12: Flags = "Incompatible Test Type"
        Case 13: Flags = "Incompatible Patient Name"
        Case 14: Flags = "Sample ID same as Control ID"
        Case 15: Flags = "Rack Number too Large"
        Case Else: Flags = "Unknown Sample Error"
    End Select
ElseIf mTrans = 2 Then 'Message Type
    tempStr = mString
    tempStr = Replace(tempStr, "[", ",")
    tempStr = Replace(tempStr, "]", ",")
    tempArrStr = Split(mString, ",")
    Select Case Trim(tempArrStr(1)) & Trim(tempArrStr(2))
        Case "80201": Flags = "H"
        Case "80203": Flags = "R"
        Case "80205": Flags = "T"
        Case "80207": Flags = "LCAL"
        Case "80209": Flags = "MCAL"
        Case "80211": Flags = "RS"
        Case "80213": Flags = "TU"
        Case "80221": Flags = "Reagent Pack Header"
        Case "80223": Flags = "Result for calibration"
        Case "80225": Flags = "Expanded result for Calibration"
        Case "80227": Flags = "End of reagent pack"
        Case "80281": Flags = "Expanded result"
        Case "80283": Flags = "Expanded multipoint calibration result"
        Case "80106": Flags = "HQ"
        Case "80102": Flags = "HQS"
        Case Else: Flags = "SPC"
    End Select
End If
End Function

Public Function Specimen() As String
    Specimen = "SERUM|CSF|URINE|TIMED URINE|PLASMA|OTHER"
End Function

Public Function InitComm() As String
    InitComm = Chr(4) & Chr(1)
End Function

Public Sub showSettings()
    frmSettings.Show 1
End Sub

Public Property Get InstrumentImage() As IPictureDisp
    Set InstrumentImage = LoadResPicture("INSTRUMENTIMAGE", vbResBitmap)
End Property

