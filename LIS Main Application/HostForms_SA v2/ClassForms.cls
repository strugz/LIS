VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClassForms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private rstData As ADODB.Recordset

Public LastsearchID As String
Public LastSearchName As String
Public WithEvents cReportSection As CRAXDRT.section
Attribute cReportSection.VB_VarHelpID = -1
Public WithEvents cReportSection2 As CRAXDRT.section
Attribute cReportSection2.VB_VarHelpID = -1
Private InitError As String

Public Function showResultEntry2(mInstrumentID As String, mSectionID As String, mUserID As String, mUserName As String, mUserrights As String, mSampleDetails As String, Optional mTop As Integer, Optional mLeft As Integer = 0, _
    Optional mHeight As Integer = 9405, Optional mWidth As Integer = 11460) As String
    With frmResultEntry2
        .wUserID = mUserID
        .wUSERNAME = mUserName
        .wUserRights = mUserrights
        .wSAMPLEDETAILS = mSampleDetails
        .wInstrumentID = mInstrumentID
        .wSECTIONID = mSectionID
        .Show 1
        Unload frmResultEntry2
        showResultEntry2 = GblSampleDetails
    End With
End Function

Public Property Let wConnection(ByVal vNewValue As ADODB.Connection)
    Set myConnection = vNewValue
    Set rstPhysician = myConnection.Execute("select * from tbPhysician")
    Set rstMedtech = myConnection.Execute("select * from tbmedtech")
    Set rstHospital = myConnection.Execute("select * from tbHospitalInfo where hospitalid = '1'")
End Property

Public Sub showLabExams(Optional mUserID As String = "")
With frmLabExam
    .wUserID = mUserID
    .Show 1
End With
End Sub

Public Function showOtherReports(struserid As String, strworkstation As String, Optional strTrans As String = "1", Optional strReportID As String = "", Optional strCaption As String = "LMS Report", Optional strRights As String = "4") As String
With frmOtherReports
    .varuserid = struserid
    .varworkstationid = strworkstation
    .varTrans = strTrans
    .varReportID = strReportID
    .varCaption = strCaption
    .varrights = strRights
    On Error Resume Next
    .Show 1
    showOtherReports = ReturnValueStr
    ReturnValueStr = ""
End With
End Function

Public Sub showFormSettings()
With frmFormSettings
    .Show 1
End With
End Sub

Public Sub showSelectionLists(Optional CategoryName As String = "")
With frmSelectionLists
    .wCategoryName = CategoryName
    .Show 1
End With
End Sub

Public Property Let wHostRE(ByVal vNewValue As Object)
    Set HostRE = vNewValue
End Property

Public Property Let wDBServerType(ByVal vNewValue As String)
    DBServerType = vNewValue
End Property

Public Property Let wDBUserName(ByVal vNewValue As String)
    DBUserName = vNewValue
End Property

Public Property Let wRPTName(ByVal vNewValue As String)
    yRPTName = vNewValue
End Property

Public Property Let wDBPassword(ByVal vNewValue As String)
    DBPassword = vNewValue
End Property

Public Property Let wDBDatabase(ByVal vNewValue As String)
    DBDatabase = vNewValue
End Property

Public Property Let wDBSchema(ByVal vNewValue As String)
    DBSchema = vNewValue
End Property

Public Property Let wDBServer(ByVal vNewValue As String)
    DBServer = vNewValue
End Property

Public Property Let wDBSSPI(ByVal vNewValue As String)
    DBSSPI = vNewValue
End Property

Public Property Let wDBProvider(ByVal vNewValue As String)
    DBProvider = vNewValue
End Property

Public Property Let wDBConnectionString(ByVal vNewValue As String)
    DBConnectionString = vNewValue
End Property

Public Property Let wInstrumentID(ByVal vNewValue As String)
    InstrumentID = vNewValue
End Property

Public Property Let wSectionCode(ByVal vNewValue As String)
    sectionCode = vNewValue
End Property

Public Function showSearchCode(mTrans As String, mSearchValue As String, Optional AutoTab As Boolean = True, Optional mTitle As String = "Search Code", Optional showAllRec As Boolean = False, Optional ShowFilterBox As Boolean = False, Optional mInstrumentID As String = "") As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
If IsNumeric(mSearchValue) Then
    If showAllRec Then
        Set rstTemp = GetSearchRecordSet(mTrans, mSearchValue, mInstrumentID)
        With frmSearchCode
            .wShowFilter = ShowFilterBox
            .wRecordSet = rstTemp
            .wSearchValue = mSearchValue
            .lblTitle.Caption = mTitle
            .Show 1
            tempStr = ReturnValueStr2
            LastsearchID = ReturnValueStr
            If Len(Trim(tempStr)) > 0 Then
                If AutoTab Then keybd_event VK_TAB, 0, 0, 0
            End If
        End With
    Else
        tempStr = SearchCode(mTrans, mSearchValue, mInstrumentID)
        If Len(Trim(tempStr)) = 0 Then
            MsgBox "No Record Found...", vbInformation + vbOKOnly, "Lab-I Search Code"
            tempStr = ""
            highLight
        Else
            If AutoTab Then keybd_event VK_TAB, 0, 0, 0
                    End If
        LastsearchID = mSearchValue
    End If
Else
    Set rstTemp = GetSearchRecordSet(mTrans, mSearchValue, mInstrumentID)
    If rstTemp.RecordCount > 1 Then
        With frmSearchCode
            .wShowFilter = ShowFilterBox
            .wRecordSet = rstTemp
            .wSearchValue = mSearchValue
            .lblTitle.Caption = mTitle
            .Show 1
            tempStr = ReturnValueStr2
            LastsearchID = ReturnValueStr
            If Len(Trim(tempStr)) > 0 Then
                If AutoTab Then keybd_event VK_TAB, 0, 0, 0
            End If
        End With
    ElseIf rstTemp.RecordCount = 1 Then
        If showAllRec Then
            With frmSearchCode
                .wShowFilter = ShowFilterBox
                .wRecordSet = rstTemp
                .wSearchValue = mSearchValue
                .lblTitle.Caption = mTitle
                .Show 1
                tempStr = ReturnValueStr2
                LastsearchID = ReturnValueStr
                If Len(Trim(tempStr)) > 0 Then
                    If AutoTab Then keybd_event VK_TAB, 0, 0, 0
                End If
            End With
        Else
            tempStr = rstTemp.Fields(1).Value
            LastsearchID = rstTemp.Fields(0).Value & ""
            If AutoTab Then keybd_event VK_TAB, 0, 0, 0
        End If
    Else
        MsgBox "No Record Found...", vbInformation + vbOKOnly, "Lab-I Search Code"
        tempStr = ""
        LastsearchID = mSearchValue
        highLight
    End If
End If
showSearchCode = tempStr
LastSearchName = tempStr
End Function

Private Function SearchCode(mTrans As String, mSearchID As String, Optional mInstrumentID As String = "") As String
Dim xInstrumentID As String
If Len(Trim(mInstrumentID)) > 0 Then
    xInstrumentID = mInstrumentID
Else
    xInstrumentID = InstrumentID
End If
If DBServerType = "LOCAL DATABASE" Then
    Select Case mTrans
        Case "1"
            If mSearchID = "0" Then
                Set rstData = myConnection.Execute("Select 'Others' as SearchName")
            Else
                Set rstData = myConnection.Execute("Select profilename as SearchName from tbLabProfiles where profileid = '" & mSearchID & "' and InstrumentID = '" & xInstrumentID & "'")
            End If
        Case "2"
            Set rstData = myConnection.Execute("Select classname as SearchName from tbLabclassifications where classid = '" & mSearchID & "' and InstrumentID = '" & xInstrumentID & "'")
        Case "3"
            Set rstData = myConnection.Execute("Select DisplayName as SearchName from tbcolabexam where examID = '" & mSearchID & "' and Active = true and InstrumentID = '" & xInstrumentID & "'")
        Case "4"
            Set rstData = myConnection.Execute("Select rptName as SearchName from tbLabReportNames where rptID = " & mSearchID)
        Case "5"
            Set rstData = myConnection.Execute("Select mtName as SearchName from tbMedTech where mtName = '" & mSearchID & "'")
        Case "6"
            Set rstData = myConnection.Execute("Select drName as SearchName from tbPhysician where drName = '" & mSearchID & "'")
        Case "7"
            Set rstData = myConnection.Execute("Select Pathologist as SearchName from tbLabReportNames where PathologistID = " & mSearchID)
        Case "8"
            Set rstData = myConnection.Execute("Select classname as SearchName from tbLabclassifications where classid = '" & mSearchID & "' and Active = true and InstrumentID = '" & xInstrumentID & "'")
        Case "9"
            Set rstData = myConnection.Execute("Select Templates as SearchName from tbLabRemTemplate where Templates = '" & mSearchID & "'")
        Case "10"
            Set rstData = myConnection.Execute("Select PatientID as SearchName from tbPatientMaster where PatientID = '" & mSearchID & "'")
        Case "11"
            Set rstData = myConnection.Execute("Select SelType as SearchName from tbSelectionValues where PatientID = '" & mSearchID & "'")
    End Select
Else
Select Case mTrans
        Case "1"
            If mSearchID = "0" Then
                Set rstData = myConnection.Execute("Select 'Others' as SearchName")
            Else
                Set rstData = myConnection.Execute("Select profilename as SearchName from tbLabProfiles where profileid = '" & mSearchID & "' and InstrumentID = '" & xInstrumentID & "'")
            End If
        Case "2"
            Set rstData = myConnection.Execute("Select classname as SearchName from tbLabclassifications where classid = '" & mSearchID & "' and InstrumentID = '" & xInstrumentID & "'")
        Case "3"
            Set rstData = myConnection.Execute("Select DisplayName as SearchName from tbcolabexam where examID = '" & mSearchID & "' and Active = 1 and InstrumentID = '" & xInstrumentID & "'")
        Case "4"
            Set rstData = myConnection.Execute("Select rptName as SearchName from tbLabReportNames where rptID = " & mSearchID)
        Case "5"
            Set rstData = myConnection.Execute("Select mtName as SearchName from tbMedTech where mtName = '" & mSearchID & "'")
        Case "6"
            Set rstData = myConnection.Execute("Select drName as SearchName from tbPhysician where drName = '" & mSearchID & "'")
        Case "7"
            Set rstData = myConnection.Execute("Select Pathologist as SearchName from tbLabReportNames where PathologistID = " & mSearchID)
        Case "8"
            Set rstData = myConnection.Execute("Select classname as SearchName from tbLabclassifications where classid = '" & mSearchID & "' and Active = 1 and InstrumentID = '" & xInstrumentID & "'")
        Case "9"
            Set rstData = myConnection.Execute("Select Templates as SearchName from tbLabRemTemplate where Templates = '" & mSearchID & "'")
        Case "10"
            Set rstData = myConnection.Execute("Select PatientID as SearchName from tbPatientMaster where PatientID = '" & mSearchID & "'")
        Case "11"
            Set rstData = myConnection.Execute("Select SelType as SearchName from tbSelectionValues where PatientID = '" & mSearchID & "'")
End Select
End If
If rstData.RecordCount = 1 Then
    SearchCode = rstData.Fields("SearchName").Value
Else
    SearchCode = ""
End If

End Function

Private Function GetSearchRecordSet(mTrans As String, mSearchID As String, Optional mInstrumentID As String = "") As ADODB.Recordset
Dim tempSearchID As String
Dim xInstrumentID As String
If Len(Trim(mInstrumentID)) > 0 Then
    xInstrumentID = mInstrumentID
Else
    xInstrumentID = InstrumentID
End If
tempSearchID = Replace(mSearchID, "'", "''")
Select Case mTrans
    Case "1"
        Set GetSearchRecordSet = myConnection.Execute("Select profileid ""Profile ID"", profilename ""Profile Name"" from tbLabProfiles where profilename like '" & tempSearchID & "%' and InstrumentID = '" & xInstrumentID & "' and Status = '1'")
    Case "2"
        Set GetSearchRecordSet = myConnection.Execute("Select classid ""Class ID"", classname as ""Class Name"" from tbLabClassifications where classname like '" & tempSearchID & "%' and InstrumentID = '" & xInstrumentID & "'")
    Case "3"
        Set GetSearchRecordSet = myConnection.Execute("Select ExamID ""Exam ID"", DisplayName ""Exam Name"" from tbcoLabexam where (displayname like '" & tempSearchID & "%' or InstExamName like '" & tempSearchID & "%') and InstrumentID = '" & xInstrumentID & "' and Active = 1")
    Case "4"
        Set GetSearchRecordSet = myConnection.Execute("Select rptID ""RPT ID"", rptName ""RPT Name"" from tbLabReportNames where rptName like '" & tempSearchID & "%'")
    Case "5"
        Set GetSearchRecordSet = myConnection.Execute("Select '----' ""ID"", mtName ""Medical Technologist Name"" from tbMedTech where mtName like '" & tempSearchID & "%'")
    Case "6"
        Set GetSearchRecordSet = myConnection.Execute("Select '----' ""ID"", drName ""Physician Name"" from tbPhysician where drName like '" & tempSearchID & "%'")
    Case "7"
        Set GetSearchRecordSet = myConnection.Execute("Select PathologistID ""ID"", Pathologist ""Pathologist Name"" from tbLabPathologists where Pathologist like '" & tempSearchID & "%'")
    Case "8"
        Set GetSearchRecordSet = myConnection.Execute("Select classid ""Class ID"", classname ""Class Name"" from tbLabClassifications where classname like '" & tempSearchID & "%' and InstrumentID = '" & xInstrumentID & "' and Active = 1")
    Case "9"
        Set GetSearchRecordSet = myConnection.Execute("Select '----' ""ID"", Templates ""Template"" from tbLabRemTemplate where Templates like '" & tempSearchID & "%' and SectionID = '" & mInstrumentID & "'")
    Case "10"
        Set GetSearchRecordSet = myConnection.Execute("Select PatientID ""ID"", Lastname & ', ' & Firstname & ' ' & Middlename ""Patient Name"", Age from tbpatientmaster where PatientID like '" & tempSearchID & "%'")
    Case "11"
        Set GetSearchRecordSet = myConnection.Execute("Select '----' ""ID"",  Selvalues as ""Values"" from tbSelectionValues where seltype like '" & tempSearchID & "%'")
    Case "12"
        Set GetSearchRecordSet = myConnection.Execute("Select 'P' + profileid ""ID"", profilename ""Name"" from tbLabProfiles where profilename like '" & tempSearchID & "%' and InstrumentID = '" & xInstrumentID & "' and Status = '1'" & " Union All " & _
                                                      "Select 'E' + examid ""ID"", DisplayName ""Name"" from tbcolabexam where displayname like '" & tempSearchID & "%' and InstrumentID = '" & xInstrumentID & "'")
    Case "13"
        Set GetSearchRecordSet = myConnection.Execute("Select '----' ""ID"",  Selvalues as ""Values"" from tbSelectionValues where seltype = '" & mInstrumentID & "' and Selvalues like '" & tempSearchID & "%'")
End Select
End Function

Public Function showAddProfile(Optional mSelectedItems As String = "") As String
With frmAddProfiles
    .wSelectedItems = mSelectedItems
    .Show 1
    showAddProfile = ReturnValueStr
End With
End Function

Public Sub showNormalValues(mUserID As String)
With frmNormalValues
    .wUserID = mUserID
    .Show 1
End With
'With frmExamRanges
'    .Show 1
'End With
End Sub

Public Sub showHospitalInfo()
With frmHospital
    .Show 1
End With
End Sub

Public Sub showProfileExams()
With frmLabProfileExams
    .Show 1
End With
End Sub

Public Sub showResultAutoPrint(mProfileID As String, mInstrumentID As String, mAccessionnum As String, mPatientName As String, mResultDate As String)
'If DBServerType = "LOCAL DATABASE" Then
'    If OpenMainReport(App.Path & "\reports\AutoPrint_01.rpt", mProfileID & "", mInstrumentID, mAccessionnum, mPatientName, mResultDate, "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", False, ""
'    End If
'Else
'    If OpenMainReport(App.Path & "\reports\" & DBServerType & "\AutoPrint_01.rpt", mProfileID & "", mInstrumentID, mAccessionnum, mPatientName, mResultDate, "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", False, ""
'    End If
'End If
End Sub

Public Sub PrintBarCode(mIdNum As String)
'    If OpenMainReport(App.Path & "\reports\BarCode.rpt", mIdNum) <> "Error" Then
'        ShowReportViewer False, "Bar Code Printing", True
'    End If
End Sub


Public Sub ResultAutoPrint(mProfileID As String, mInstrumentID As String, mAccessionnum As String, mPatientName As String, mResultDate As String)
'If DBServerType = "LOCAL DATABASE" Then
'    If OpenMainReport(App.Path & "\reports\AutoPrint_01.rpt", mProfileID & "", mInstrumentID, mAccessionnum, mPatientName, mResultDate, "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", True, ""
'    End If
'Else
'    If OpenMainReport(App.Path & "\reports\" & DBServerType & "\AutoPrint_01.rpt", mProfileID & "", mInstrumentID, mAccessionnum, mPatientName, mResultDate, "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", True, ""
'    End If
'End If
End Sub

'Public Sub showLogbook()
'    frmLogbook.Show 1
'End Sub

'Public Sub showWorklistReport()
'    frmWorklistReport.Show 1
'End Sub

Public Sub FreeTextFormat(mExamID As String, mExamName As String)
    frmLabExamFTSet.wExamID = mExamID
    frmLabExamFTSet.wExamName = mExamName
    frmLabExamFTSet.Show 1
End Sub

Private Function GetReportID(CurrentReportID As String, SavedReportID As String) As String
If Len(Trim(SavedReportID)) > 0 Then
    GetReportID = SavedReportID
Else
    GetReportID = CurrentReportID
End If
End Function

Private Function SetFormSupplementary(mReport As String, Optional mSupplementary As String = "0") As String
Dim tempStr As String
If mSupplementary <> "0" Then
    tempStr = Format(mReport, ">")
    If InStr(1, tempStr, ".RPT") > 0 Then
        tempStr = Replace(tempStr, ".RPT", "_" & Trim(mSupplementary) & ".RPT")
    Else
        tempStr = tempStr & "_" & Trim(mSupplementary)
    End If
Else
    tempStr = mReport
End If
SetFormSupplementary = tempStr
End Function

Public Sub ResultPrint(mRefNum As String, Optional Supplementary As String = "0", Optional mStatus As String = "5", Optional SelectReport As Boolean = False, Optional mUserID As String = "", _
                            Optional mFolder As String = "", Optional mFileName As String = "", Optional OnHold As Boolean = False, Optional ByPassPrinter As Boolean = False)
Dim myReport() As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim mFileStream As New ADODB.Stream
Dim ctr As Integer
Dim tempFilePath As String
Dim OpenReport As String
Dim arrTemp1() As String
Dim arrTemp2() As String
tempStr = ""
If SelectReport Then
    tempStr = SelectResultForm(mRefNum)
Else
    If mStatus = "7" Then
        Set rstTemp = myConnection.Execute("sp_ReportFormSection_MiscReport '" & sectionCode & "_CANCELLED_REPORT" & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            tempStr = Trim(rstTemp.Fields("ReportID").Value & "")
        End If
    Else
        Set rstTemp = myConnection.Execute("sp_GetDefaultResultForm '" & mRefNum & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            ctr = 1
            Do While Not rstTemp.EOF
                If ctr = 1 Then
                    tempStr = GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
                Else
                    tempStr = tempStr & "|" & GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
                End If
                ctr = ctr + 1
                rstTemp.MoveNext
            Loop
        End If
    End If
End If
If Len(Trim(tempStr)) > 0 Then
    myReport = Split(tempStr, "|")
    tempStr = ""
    tempFilePath = ""
    For ctr = 0 To UBound(myReport)
        Set rstTemp = myConnection.Execute("sp_ReportFormSection_SelectID '" & myReport(ctr) & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            If Len(rstTemp.Fields("ReportFile").Value) > 0 Then
                If mFileStream.State = adStateOpen Then mFileStream.Close
                With mFileStream
                    .Type = adTypeBinary
                    .Open
                    If Supplementary = "0" Then
                        .Write rstTemp.Fields("ReportFile").Value
                        tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & rstTemp.Fields("ReportName").Value & ""
                        .SaveToFile tempFilePath, adSaveCreateOverWrite
                    Else
                        If rstTemp.Fields("Report2Type").Value = "File" Then
                            If Len(Trim(rstTemp.Fields("Report2Type1").Value & "")) > 0 Then
                                .Write rstTemp.Fields("Report2Type1").Value
                                tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & rstTemp.Fields("ReportName").Value & ""
                                .SaveToFile tempFilePath, adSaveCreateOverWrite
                            Else
                                OpenReport = "No Record"
                            End If
                        Else
                            If Len(Trim(rstTemp.Fields("Report2Type2").Value & "")) > 0 Then
                                ResultPrintCommand rstTemp.Fields("Report2Type2").Value & "", mRefNum, Supplementary, mUserID
                            Else
                                MsgBox "Initial Report Form not set.", vbInformation + vbOKOnly, "Initial Report"
                            End If
                        End If
                    End If
                    If ctr = 0 Then
                        tempStr = rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                      rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                      rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                      rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                    Else
                        tempStr = tempStr & vbCr & rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                      rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                      rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                      rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                    End If
                End With
            End If
        End If
    Next ctr
End If


If Supplementary = "0" Then
    If mStatus = "7" Then
        OpenReport = OpenReportResult(tempStr, mRefNum, mUserID)
    Else
        OpenReport = OpenReportResult(tempStr, mRefNum, mUserID)
    End If
Else
    If rstTemp.Fields("Report2Type").Value = "File" Then
        OpenReport = OpenReportResult(tempStr, mRefNum, Supplementary, mUserID)
    Else
        OpenReport = "Done"
    End If
End If
If OpenReport <> "Error" Then
    If OpenReport = "No Record" Then
        MsgBox "Report not set or no data to display.", vbInformation + vbOKOnly, "Report Error"
    ElseIf OpenReport <> "Done" Then
        ShowReportResultViewer False, "Result Print Preview", True, mRefNum, , , , , mFolder, mFileName, , , tempStr, , ByPassPrinter
        If Supplementary = "0" Then
            If OnHold Then
                myConnection.Execute "sp_SpecimenCheckIn_Insert '" & mRefNum & "','INITPRINT','" & _
                        getWSLocation(WorkStationID) & "','" & mUserID & "','0'"
            Else
                myConnection.Execute "sp_SpecimenCheckIn_Insert '" & mRefNum & "','FINALPRINT','" & _
                        getWSLocation(WorkStationID) & "','" & mUserID & "','0'"
            End If
        ElseIf Supplementary = "1" Then
            myConnection.Execute "sp_SpecimenCheckIn_Insert '" & mRefNum & "','SUPLPRINT','" & _
                    getWSLocation(WorkStationID) & "','" & mUserID & "','0'"
        End If
    End If
End If
End Sub

Private Sub cReportSection_Format(ByVal pFormattingInfo As Object)
Dim bmp As StdPicture
On Error Resume Next
With cReportSection.ReportObjects
    If SaveSignatureID(.Item(ReportSectionSignature1(ReportCurrentIndex)).Value, True) Then
        If ReportSectionSignature1(ReportCurrentIndex) > 0 Then
            Set bmp = LoadPicture(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & .Item(ReportSectionSignature1(ReportCurrentIndex)).Value & ".gif")
            Set .Item(ReportSectionObjIndex1(ReportCurrentIndex)).FormattedPicture = bmp
        End If
    End If
    SaveSignatureID
End With
End Sub

Private Sub cReportSection2_Format(ByVal pFormattingInfo As Object)
Dim bmp As StdPicture
On Error Resume Next
With cReportSection2.ReportObjects
    If SaveSignatureID(.Item(ReportSectionSignature2(ReportCurrentIndex)).Value, False) Then
        If ReportSectionSignature2(ReportCurrentIndex) > 0 Then
            Set bmp = LoadPicture(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & .Item(ReportSectionSignature2(ReportCurrentIndex)).Value & ".gif")
            Set .Item(ReportSectionObjIndex2(ReportCurrentIndex)).FormattedPicture = bmp
        End If
    End If
    SaveSignatureID
End With
End Sub

Public Sub ResultPrintCommand(mReportID As String, mSampleID As String, mSupplementary As String, mPrintUserID As String)
Dim rstData As ADODB.Recordset
Dim rstPrinter As ADODB.Recordset
Dim ctr1 As Integer
Dim ctr2 As Integer
Dim tempDataStr As String
tempDataStr = ""
Set rstPrinter = myConnection.Execute("Select * from tblabprinters where printerID = '" & mReportID & "'")
Set rstData = myConnection.Execute("sp_rptGetResultItemsSupplementary_Select '" & mSampleID & "','" & mSupplementary & "','" & mPrintUserID & "'")
If rstPrinter.RecordCount > 0 And rstData.RecordCount > 0 Then
    rstData.MoveFirst
    Do While Not rstData.EOF
        For ctr1 = 0 To rstData.Fields.Count - 1
            If ctr1 = 0 Then
                tempDataStr = tempDataStr & rstData.Fields(ctr1).Value & ""
            Else
                tempDataStr = tempDataStr & "|" & rstData.Fields(ctr1).Value & ""
            End If
        Next ctr1
        tempDataStr = tempDataStr & vbCrLf
        rstData.MoveNext
    Loop
    CommandPrint rstPrinter.Fields("PrinterCommand").Value & "", rstPrinter.Fields("PrinterShareName").Value & "", tempDataStr, 1
'    Debug.Print tempDataStr
End If
End Sub


Private Sub CommandPrint(mCommandTemplate As String, mPrinter As String, mValues As String, mCopies As Integer)
Dim tempStr As String
Dim ArrFields() As String
Dim tempDetails As String
Dim mDetailsAll As String
Dim mDetailsPart As String
Dim arrDetails1() As String
Dim arrDetails2() As String
Dim ctr As Integer
Dim ctr2 As Integer
On Error GoTo errFound
DoEvents
tempDetails = ""
mDetailsAll = ""
mDetailsPart = ""
tempStr = mCommandTemplate
If InStr(1, mValues, "|") > 0 Then
    If InStr(1, tempStr, "<DET>") > 0 And InStr(1, tempStr, "</DET>") > 0 And InStr(1, tempStr, "<\DET>") < InStr(1, tempStr, "<DET>") Then
        If Len(Trim(mValues)) > 0 And InStr(1, mValues, "|") > 0 Then
            tempDetails = Mid(tempStr, InStr(1, tempStr, "<DET>") + 5, InStr(1, tempStr, "</DET>") - InStr(1, tempStr, "<DET>") - 5)
            arrDetails1 = Split(mValues, vbCr)
            For ctr = 0 To UBound(arrDetails1) - 1
                If InStr(1, arrDetails1(ctr), "|") > 0 Then
                    arrDetails2 = Split(arrDetails1(ctr), "|")
                    mDetailsPart = tempDetails
                    For ctr2 = 0 To UBound(arrDetails2) - 1
                        mDetailsPart = Replace(mDetailsPart, "<DF" & Trim(CStr(ctr2)) & ">", arrDetails2(ctr2))
                        If InStr(1, mDetailsPart, "<DF" & Trim(CStr(ctr2)) & "_") > 0 Then
                            mDetailsPart = SetStringReplace(mDetailsPart, "<DF" & Trim(CStr(ctr2)) & ">", arrDetails2(ctr2))
                        End If
                    Next ctr2
                    mDetailsAll = mDetailsAll & mDetailsPart & vbCrLf
                    mDetailsPart = ""
                End If
            Next ctr
        End If
    End If
    If Len(Trim(mDetailsAll)) > 0 Then
        tempStr = Replace(tempStr, "<DET>" & tempDetails & "</DET>", mDetailsAll)
    End If
    ArrFields = Split(mValues, "|")
    For ctr = 0 To 255
        tempStr = Replace(tempStr, "<CHR" & Trim(CStr(ctr)) & ">", Chr(ctr))
    Next ctr
    For ctr = 0 To UBound(ArrFields) - 1
        tempStr = Replace(tempStr, "<FLD" & Trim(CStr(ctr)) & ">", ArrFields(ctr))
        If InStr(1, tempStr, "<FLD" & Trim(CStr(ctr)) & "_") > 0 Then
            tempStr = SetStringReplace(tempStr, "<FLD" & Trim(CStr(ctr)) & ">", ArrFields(ctr))
        End If
    Next ctr
    tempStr = Replace(tempStr, "<COPY>", mCopies)
    Open mPrinter For Output As #1
    Print #1, tempStr
    Close #1
End If
errFound:
    If Err.Number <> 0 Then
'        RaisePrintEvent Err.Number & ": " & Err.Description
        Err.Clear
        Resume Next
    Else
'        RaisePrintEvent "OK"
    End If
End Sub

Private Function SetStringReplace(mStringData As String, mStringToFind As String, mStringToReplace As String) As String
Dim newStringData As String
Dim spCount As Integer
Dim startCtr As Integer
spCount = 0
newStringData = mStringData
startCtr = InStr(1, newStringData, Left(mStringToFind, Len(mStringToFind) - 1))
If startCtr > 0 Then
    Do While Mid(newStringData, startCtr + Len(mStringToFind) - 1, 1) = "_"
        spCount = spCount + 1
        startCtr = startCtr + 1
    Loop
    If spCount > 0 Then
        newStringData = Replace(newStringData, Left(mStringToFind, Len(mStringToFind) - 1) & String(spCount, "_") & ">", Mid(mStringToReplace, 1, spCount) & String(spCount - Len(Mid(mStringToReplace, 1, spCount)), " "))
    End If
End If
SetStringReplace = newStringData
End Function


Public Function showResultPrintPreview(mRefNum As String, Optional mShowPrintButton As Boolean = True, Optional mSavedReport As String = "", Optional Supplementary As String = "0", Optional ShowApprove As Boolean = False, Optional mUserID As String = "", Optional RequestStatus As String = "5", Optional ShowRelease As Boolean = False) As Boolean
Dim myReport() As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim mFileStream As New ADODB.Stream
Dim ctr As Integer
Dim tempFilePath As String
Dim OpenReport As String
Dim Approved As Boolean
Dim CanView As Boolean
SaveSignature True
CanView = False
Approved = False
tempStr = ""
Set rstTemp = myConnection.Execute("sp_GetDefaultResultForm '" & mRefNum & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    ctr = 1
    Do While Not rstTemp.EOF
        If IsNull(rstTemp.Fields("restrictview").Value) Or rstTemp.Fields("restrictview").Value = False Then
            CanView = True
        Else
            Select Case GetUserRights(mUserID)
                Case "1", "2"
                    CanView = True
                Case "3", "4", "5"
                    CanView = False
                Case Else
                    CanView = False
            End Select
        End If
        If CanView Then
            If ctr = 1 Or Len(Trim(tempStr)) = 0 Then
                tempStr = GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
            Else
                tempStr = tempStr & "|" & GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
            End If
            ctr = ctr + 1
        End If
        rstTemp.MoveNext
    Loop
End If

If Len(Trim(tempStr)) > 0 Then
    myReport = Split(tempStr, "|")
    tempStr = ""
    tempFilePath = ""
    For ctr = 0 To UBound(myReport)
        Set rstTemp = myConnection.Execute("sp_ReportFormSection_SelectID '" & myReport(ctr) & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            If Len(rstTemp.Fields("ReportFile").Value) > 0 Then
                If mFileStream.State = adStateOpen Then mFileStream.Close
                With mFileStream
                    .Type = adTypeBinary
                    .Open
                    If Supplementary = "0" Then
                        .Write rstTemp.Fields("ReportFile").Value
                        tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & SetFormSupplementary(Trim(rstTemp.Fields("ReportName").Value) & "", Supplementary)
                        .SaveToFile tempFilePath, adSaveCreateOverWrite
                        If ctr = 0 Then
                            tempStr = rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                      rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                      rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                      rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                        Else
                            tempStr = tempStr & vbCr & rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                      rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                      rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                      rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                        End If
                    Else
                        If Len(Trim(rstTemp.Fields("Report2Type").Value & "")) = 0 Or rstTemp.Fields("Report2Type").Value & "" = "File" Then
                            If Len(rstTemp.Fields("Report2Type1").Value) > 0 Then
                                .Write rstTemp.Fields("Report2Type1").Value
                                tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & rstTemp.Fields("ReportName").Value
                                .SaveToFile tempFilePath, adSaveCreateOverWrite
'                                If ctr = 0 Then
'                                    tempStr = rsttemp.Fields("ReportDescription").Value & " (INITIAL RESULT)" & "^" & tempFilePath
'                                Else
'                                    tempStr = tempStr & vbCr & rsttemp.Fields("ReportDescription").Value & " (INITIAL RESULT)" & "^" & tempFilePath
'                                End If

                                If ctr = 0 Then
                                    tempStr = rstTemp.Fields("ReportDescription").Value & " (INITIAL RESULT)" & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                              "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                              rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                              rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                              rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                              rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                              rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                                Else
                                    tempStr = tempStr & vbCr & rstTemp.Fields("ReportDescription").Value & " (INITIAL RESULT)" & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                              "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                              rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                              rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                              rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                              rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                              rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                                End If

                            End If
                        ElseIf rstTemp.Fields("Report2Type").Value & "" = "Command" Then
                            tempStr = "COMMAND"
                        End If
                    End If
                End With
            End If
        End If
    Next ctr
End If
If Supplementary = "0" Then
    OpenReport = OpenReportResult(tempStr, mRefNum, mUserID)
Else
    OpenReport = OpenReportResult(tempStr, mRefNum, Supplementary, mUserID)
End If
If OpenReport <> "Error" Then
    If OpenReport = "No Record" Then
        If CanView Then
            MsgBox "Report not set or no data to display", vbInformation + vbOKOnly, "Report Error"
        Else
            MsgBox "Sorry, unable to view result.", vbInformation + vbOKOnly, "Restricted Viewing"
        End If
    ElseIf OpenReport = "COMMAND" Then
        MsgBox "Sorry, unable to preview command type report.", vbInformation + vbOKOnly, "Command Type"
    Else
        Approved = ShowReportResultViewer(False, tempStr, False, mRefNum, 1, RequestStatus, mShowPrintButton, ShowApprove, , , mUserID, Supplementary, , ShowRelease)
    End If
End If
showResultPrintPreview = Approved
SaveSignature False
'
'
'If Len(Trim(mSavedReport)) = 0 Then
'    If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms2_SA", "Settings", "ReportForm", ""), mRefNum & "", "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", False, mRefNum, 1, , mShowPrintButton
'    End If
'Else
'    If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & mSavedReport, mRefNum & "", "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", False, mRefNum, 1, , mShowPrintButton
'    End If
'End If
End Function

'Public Sub showReportFormats()
'With frmReportFormats
'    .Show 1
'End With
'End Sub

Public Sub showLabProfiles(Optional mUserID As String = "")
With frmLabExamRequest
    .wUserID = mUserID
    .Show 1
End With
End Sub

Public Sub showClassifications(Optional mInstrumentID As String = "", Optional mUserID As String = "")
With frmClassifications
    .wUserID = mUserID
    .wInstrumentID = mInstrumentID
    .Show 1
End With
End Sub

Public Sub showPathologist()
With frmPathologist
    .Show 1
End With
End Sub

Public Sub showMedTech()
With frmMedtech
    .Show 1
End With
End Sub

Public Sub showRemarksTemplate()
With frmRemTemplate
    .Show 1
End With
End Sub

Public Function showInstrumentResults(mInstrumentID As String, mSampleNumber As String, mRequestID As String, mSpecimen As String, Optional mUsedResult As String = "", Optional mShowForm As Boolean = True, Optional mUserID As String = "") As String
With frmInstrumentResult
    .wSampleNumber = mSampleNumber
    .wSpecimen = mSpecimen
    .wRequestID = mRequestID
    .wUsedResult = mUsedResult
    .wShowForm = mShowForm
    .wInstrumentID = mInstrumentID
    .wUserID = mUserID
    On Error Resume Next
    .Show 1
    showInstrumentResults = ReturnValueStr
End With
End Function

Public Sub showIresultViewer(mSampleNumber As String, mRequestID As String, mInstrumentID As String, mSpecimen As String)
With frmInstrumentResult2
    .wSampleNumber = mSampleNumber
    .wRequestID = mRequestID
    .wInstrumentID = mInstrumentID
    .wSpecimen = mSpecimen
    .Show 1
End With
End Sub


Public Function showPIDsearch(myID As String, Optional exDatabase As Boolean = False) As String
 On Error Resume Next
With frmPIDsearch
    .wSearchString = myID
    .wExDataBase = exDatabase
    .Show 1
    showPIDsearch = .wReturnValue
End With
End Function

Public Sub showPhysician()
With frmPhysician
    .Show 1
End With
End Sub

Public Function showSearchExamReq(mInstrumentID As String, Optional mSearchID As String = "", Optional mSearchType As String = "") As String
    With frmSearchExam
        .wInstrumentID = mInstrumentID
        .wSearchID = mSearchID
        .wSearchType = mSearchType
        .Show 1
        showSearchExamReq = ReturnValueStr
    End With
End Function

Public Function ShowPanel()
    frmPanel.Show 1
End Function

Private Sub Class_Initialize()
Dim pluginVSP As String
Dim mPlugins As String
On Error GoTo errFound
    TotalDiff = GetSetting("LMS", "Settings", "DiffCount", "1")
    EnableSearchID = Val(GetSetting("HostForms2_SA", "Settings", "SearchID", "0"))
    EnableVSP = Val(GetSetting("LMS", "Versa", "EnablePlugin", "0"))
    If EnableVSP Then
        pluginVSP = Format(GetSetting("LMS", "VerSa", "PlugIN", ""), ">")
        mPlugins = "VS Plugins"
        Set ObjVSP = CreateObject(Replace(pluginVSP, ".DLL", ".mFunctions"))
    End If
    mPlugins = "OBI Forms"
    If Val(GetSetting("LMS", "OBISettings", "UseExDatabase", "0")) = 1 Then
        If myCon.State = 0 Then
            If GetSetting("LMS", "OBISettings", "ServerType", "") = "Informix-CLI 2.5" Then
                myCon.ConnectionString = "Driver={Informix-CLI 2.5 (32 Bit)};Server=" & GetSetting("LMS", "OBISettings", "ServerName", "") & ";Database=" & GetSetting("LMS", "OBISettings", "Database", "") & ";Uid=" & GetSetting("LMS", "OBISettings", "UserName", "") & ";Pwd=" & GetSetting("LMS", "OBISettings", "Password", "") & ";"
            ElseIf GetSetting("LMS", "OBISettings", "ServerType", "") = "MySQL" Then
                myCon.ConnectionString = "Driver={MySQL ODBC 3.51 Driver};Port=3306;Server=" & GetSetting("LMS", "OBISettings", "ServerName", "") & ";Database=" & GetSetting("LMS", "OBISettings", "Database", "") & ";User=" & GetSetting("LMS", "OBISettings", "UserName", "") & ";Password=" & GetSetting("LMS", "OBISettings", "Password", "") & ";Option=3;"
            ElseIf GetSetting("LMS", "OBISettings", "ServerType", "") = "MS SQL Server 2000" Then
                myCon.ConnectionString = "Provider=sqloledb;Data Source=" & GetSetting("LMS", "OBISettings", "ServerName", "") & ";Initial Catalog=" & GetSetting("LMS", "OBISettings", "Database", "") & ";Integrated Security=SSPI;User Id=" & GetSetting("LMS", "OBISettings", "UserName", "") & ";Password=" & GetSetting("LMS", "OBISettings", "Password", "")
            End If
            myCon.ConnectionTimeout = 30
            myCon.CursorLocation = adUseClient
            myCon.Open
        End If
    End If
    mPlugins = ""
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                InitError = mPlugins & ": " & "Unable to connect to server" & vbCrLf & vbCrLf & "Please check database settings."
            Case Else
                InitError = mPlugins & ": " & Err.Description & vbCrLf & "Please Contact your Systems Administrator."
        End Select
    Else
'        frmLogin.Show 1
    End If
End Sub

Public Function showInputBox(mTitle As String, Optional mTop As Integer, Optional mLeft As Integer, Optional mValue As String = "", Optional mMaxLength As Integer = 0, Optional mUpCase As Boolean = False, Optional Mask As Boolean = False, Optional MultiLine As Boolean = False, Optional mShowOK As Boolean = False) As String
With frmInputBox
    If mTop <> 0 Then .wTop = mTop
    If mLeft <> 0 Then .wLeft = mLeft
    .wTitle = mTitle
    .wValue = mValue
    .wMaxLength = mMaxLength
    .wUpcase = mUpCase
    .wMask = Mask
    .wMultiLine = MultiLine
    .wShowOk = mShowOK
    .Show 1
    showInputBox = frmSearchVal
    frmSearchVal = ""
End With
End Function

Public Function showPrintCopies() As String
With frmPrintCopies
    .Show 1
    showPrintCopies = ReturnValueStr
End With
End Function

Public Function showLogin(Optional showCancel As Boolean = True, Optional mCaption As String = "USER LOGIN", Optional CloseApps As Boolean = True, Optional InitLoad As Boolean = False, Optional ChangeDisplay As Boolean = True, Optional DefaultUserName As String = "", Optional CheckUserCanRelease As Boolean = False) As String
ReturnValueStr = ""
'frmDashBoard.Show 1
With frmLogin
    .wCloseApps = CloseApps
    .wInitLoad = InitLoad
    .wChangeDisplay = ChangeDisplay
    .wDefaultUserName = DefaultUserName
    .wUserCanRelease = CheckUserCanRelease
    .Caption = mCaption
    .cmdCancel.Visible = showCancel
    If Not .Visible Then
        .Show 1
    End If
End With
showLogin = ReturnValueStr
End Function

Public Sub showAddUsers(Optional mUserrights As String = "5", Optional mUserName As String = "")
With frmAddUsers
    .wUserRights = mUserrights
    .wCurrentUser = mUserName
    On Error Resume Next
    .Show 1
End With
End Sub

Public Function SelectResultForm(myRefNum As String) As String
On Error Resume Next
ReturnValueStr = ""
With frmSelectReport
    .wRefNum = myRefNum
    .Show 1
End With
SelectResultForm = ReturnValueStr
End Function

Public Function version() As String
    version = App.major & "." & App.minor & "." & App.Revision
End Function

Public Property Let wWorkStationID(ByVal vNewValue As String)
    WorkStationID = vNewValue
End Property

Public Function SelectInstrument(Optional showBlank As Boolean = False, Optional TemplateOnly As Boolean = False) As String
ReturnValueStr = ""
frmSelectInstrument2.wShowBlank = showBlank
frmSelectInstrument2.wTemplateOnly = TemplateOnly
frmSelectInstrument2.Show 1
If Len(Trim(ReturnValueStr)) = 0 Then
    SelectInstrument = ""
Else
    SelectInstrument = ReturnValueStr
End If
End Function

Public Function ShowReportTemplate(mySectionCode As String) As String
ReturnValueStr = ""
With frmTemplate
    .wSectionCode = mySectionCode
    .Show 1
End With
ShowReportTemplate = ReturnValueStr
End Function

Public Function ShowReportComTemplate() As String
ReturnValueStr = ""
With frmTemplateComPrint
    .Show 1
End With
ShowReportComTemplate = ReturnValueStr
End Function

Public Sub ShowReportManager()
    frmReportsManager.Show 1
End Sub

Public Sub ShowResultReport()
    frmResultReportManager.Show 1
End Sub

Public Function ShowSelectSampleID(mSampleID As String, sUserID As String, sLocation As String) As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim arrSampleID() As String
tempStr = ""
Set rstTemp = myConnection.Execute("sp_CheckSampleNumber2 '" & mSampleID & "'")
If rstTemp.RecordCount = 1 Then
    rstTemp.MoveFirst
    If rstTemp.Fields("PeriodRun").Value = "0" Then
        tempStr = Trim(rstTemp.Fields("SampleNumber").Value)
    Else
        tempStr = Trim(rstTemp.Fields("SampleNumber").Value) & "-" & Trim(rstTemp.Fields("PeriodRun").Value)
    End If
ElseIf rstTemp.RecordCount > 1 Then
    With frmSelectSampleID
        ReturnValueStr = mSampleID
        .wSampleNum = mSampleID
        .Show 1
        tempStr = ReturnValueStr
    End With
Else
    tempStr = mSampleID
End If
If Len(tempStr) > 0 Then
    If InStr(1, tempStr, "-") > 0 Then
        arrSampleID = Split(tempStr, "-")
        myConnection.Execute "sp_CheckINSampleLocation 'BARCODE','" & arrSampleID(0) & "','" & arrSampleID(1) & "','" & sLocation & "','" & sUserID & "'"
    Else
        myConnection.Execute "sp_CheckINSampleLocation 'BARCODE','" & tempStr & "','0','" & sLocation & "','" & sUserID & "'"
    End If
End If
ShowSelectSampleID = tempStr
End Function

Public Function PrintCancelledReport(reportName As String, directPrint As Boolean, ShowPrintButton As Boolean, ParamArray mParameters()) As Boolean
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim mFileStream As New ADODB.Stream
Dim ctr As Integer
Dim tempFilePath As String
Dim OpenReport As String
Dim Approved As Boolean
Approved = False
tempStr = ""
Set rstTemp = myConnection.Execute("sp_GetReportFormSection_Name '" & reportName & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    If mFileStream.State = adStateOpen Then mFileStream.Close
    With mFileStream
        .Type = adTypeBinary
        .Open
        If Len(Trim(rstTemp.Fields("ReportFile").Value & "")) > 0 Then
            .Write rstTemp.Fields("ReportFile").Value
            tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & rstTemp.Fields("ReportName").Value
            .SaveToFile tempFilePath, adSaveCreateOverWrite
            tempStr = rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2")
'            tempStr = rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^"
        End If
    End With

    If Len(Trim(tempStr)) > 0 Then
        Select Case UBound(mParameters)
            Case 0: OpenReport = OpenReportResult(tempStr, mParameters(0))
            Case 1: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1))
            Case 2: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2))
            Case 3: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3))
            Case 4: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4))
            Case 5: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4), mParameters(5))
            Case 6: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4), mParameters(5), mParameters(6))
            Case 7: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4), mParameters(5), mParameters(6), mParameters(7))
            Case 8: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4), mParameters(5), mParameters(6), mParameters(7), mParameters(8))
            Case 9: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4), mParameters(5), mParameters(6), mParameters(7), mParameters(8), mParameters(9))
            Case 10: OpenReport = OpenReportResult(tempStr, mParameters(0), mParameters(1), mParameters(2), mParameters(3), mParameters(4), mParameters(5), mParameters(6), mParameters(7), mParameters(8), mParameters(9), mParameters(10))
        End Select
    End If
Else
    OpenReport = "No Record"
End If

If OpenReport <> "Error" Then
    If OpenReport = "No Record" Then
        MsgBox "Report not set or no data to display", vbInformation + vbOKOnly, "Report Error"
    Else
        ShowReportResultViewer False, tempStr, directPrint, , 1, , ShowPrintButton, False
    End If
End If
End Function

Public Property Get wInitError() As String
    wInitError = InitError
End Property

Public Sub ShowMiscReportSettings(mFormName As String, mControlName As String, mUserID As String, Optional mLocalVariables As String = "")
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tblabusers where UserID = '" & mUserID & "' and UserRights = '1'")
If rstTemp.RecordCount > 0 Then
    With frmReportMiscSettings
        .wFormName = mFormName
        .wControlName = mControlName
        .wLocalVariables = mLocalVariables
        .Show 1
    End With
Else
    MsgBox "You are not allowed to modify the report settings.", vbOKOnly + vbInformation, "Access Denied"
End If
End Sub

Public Sub ShowMiscReport(mFormName As String, mControlName As String, Optional mLocalVariables As String = "", Optional mLocalValues As String = "")
Dim rstTemp As ADODB.Recordset
On Error GoTo errFound
Set rstTemp = myConnection.Execute("Select * from  tbLabReportMiscSettings where FormName = '" & mFormName & "' and ControlName = '" & mControlName & "'")
If rstTemp.RecordCount > 0 Then
    If Len(Trim(rstTemp.Fields("ReportID").Value & "")) > 0 Then
        With frmMiscReportViewer
            .wLocalVariables = mLocalVariables
            .wLocalValues = mLocalValues
            .wFormName = mFormName
            .wControlName = mControlName
            .Show 1
        End With
    Else
        MsgBox "Report not set.", vbInformation + vbOKOnly, "Miscellaneous Forms"
    End If
Else
    MsgBox "Report not set.", vbInformation + vbOKOnly, "Miscellaneous Forms"
End If
errFound:
Set rstTemp = Nothing
    If Err.Number <> 0 Then
        If Err.Number = 364 Then
        Else
            MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbInformation, "Error"
        End If
    End If
End Sub

Public Function GetReportVersion() As String
Dim mReport As New CRAXDRT.Application
GetReportVersion = mReport.GetVersion
Set mReport = Nothing
End Function

Public Sub showComputationSettings(Optional mUserID As String = "")
Dim selectedID As String
    selectedID = SelectInstrument
    If Len(Trim(selectedID)) = 0 Then Exit Sub
    With frmComputation
        .wUserID = mUserID
        .wInstrumentID = selectedID
        .Show 1
    End With
End Sub

' Set by an Interface.exe that has the Computation Settings item. Formulas are then
' read-only in Laboratory Exams; with an older Interface.exe they stay editable there.
Public Property Let wComputationSettings(ByVal vNewValue As Boolean)
    HasComputationSettings = vNewValue
End Property
