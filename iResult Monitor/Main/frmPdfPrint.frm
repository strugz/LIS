VERSION 5.00
Begin VB.Form frmPdfPrint 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "PDF PRINT"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4830
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   4830
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstToProcess 
      Height          =   2205
      Left            =   30
      TabIndex        =   3
      Top             =   480
      Width           =   4725
   End
   Begin VB.TextBox txtSampleNumber 
      Height          =   465
      Left            =   0
      TabIndex        =   1
      Top             =   630
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export"
      Height          =   405
      Left            =   2580
      TabIndex        =   0
      Top             =   690
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.Label lblStatus 
      BackStyle       =   0  'Transparent
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   60
      TabIndex        =   2
      Top             =   90
      Width           =   5475
   End
End
Attribute VB_Name = "frmPdfPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ySampleNumber As String
Public Event SampleIDReceive()
Public ReportForms As New ClassForms

Public Property Let wSampleNumber(ByVal vNewValue As String)
    lstToProcess.AddItem vNewValue
'    ySampleNumber = vNewValue
End Property

Private Sub ExportResult(mSampleNum As String)
'HostSA.ResultPrint mSampleNum, , , , , "EXPORT", mSampleNum, , True
ResultPrint mSampleNum, , , , , "EXPORT", mSampleNum, , True
'ResultPrint mRefNum As String, Optional Supplementary As String = "0", Optional mStatus As String = "5", Optional SelectReport As Boolean = False, Optional mUserID As String = "", _
                            Optional mFolder As String = "", Optional mFileName As String = "", Optional OnHold As Boolean = False

End Sub

Private Sub cmdExport_Click()
ExportResult Trim(txtSampleNumber.Text)
txtSampleNumber.Text = ""
End Sub

Public Sub ProcessReport(mSampleID As String)
'lstToProcess.AddItem mSampleID
txtSampleNumber.Text = mSampleID
cmdExport_Click
End Sub

Private Sub Form_Load()
    lblStatus.Caption = "Waiting for command..."
    
End Sub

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
'    tempStr = SelectResultForm(mRefNum)
Else
    If mStatus = "7" Then
'        Set rstTemp = myConnection.Execute("sp_ReportFormSection_MiscReport '" & sectionCode & "_CANCELLED_REPORT" & "'")
'        If rstTemp.RecordCount > 0 Then
'            rstTemp.MoveFirst
'            tempStr = Trim(rstTemp.Fields("ReportID").Value & "")
'        End If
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
                                'ResultPrintCommand rstTemp.Fields("Report2Type2").Value & "", mRefNum, Supplementary, mUserID
                            Else
                                MsgBox "Initial Report Form not set.", vbInformation + vbOKOnly, "Initial Report"
                            End If
                        End If
                    End If
                    If ctr = 0 Then
                        tempStr = rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2")
                    Else
                        tempStr = tempStr & vbCr & rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                      "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                      rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                      rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2")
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
'            If OnHold Then
'                myConnection.Execute "sp_SpecimenCheckIn_Insert '" & mRefNum & "','INITPRINT','" & _
'                        getWSLocation(WorkStationID) & "','" & mUserID & "','0'"
'            Else
'                myConnection.Execute "sp_SpecimenCheckIn_Insert '" & mRefNum & "','FINALPRINT','" & _
'                        getWSLocation(WorkStationID) & "','" & mUserID & "','0'"
'            End If
        ElseIf Supplementary = "1" Then
'            myConnection.Execute "sp_SpecimenCheckIn_Insert '" & mRefNum & "','SUPLPRINT','" & _
'                    getWSLocation(WorkStationID) & "','" & mUserID & "','0'"
        End If
    End If
End If
End Sub

Private Function GetReportID(CurrentReportID As String, SavedReportID As String) As String
If Len(Trim(SavedReportID)) > 0 Then
    GetReportID = SavedReportID
Else
    GetReportID = CurrentReportID
End If
End Function
