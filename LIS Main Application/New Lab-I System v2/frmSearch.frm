VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmSearch 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "SEARCH"
   ClientHeight    =   6000
   ClientLeft      =   4320
   ClientTop       =   810
   ClientWidth     =   4770
   FillColor       =   &H00FFFFFF&
   FillStyle       =   0  'Solid
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   4770
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.CommandButton cmdDisplaySettings 
      Caption         =   "@"
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   12
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   30
      TabIndex        =   22
      Top             =   2730
      Visible         =   0   'False
      Width           =   405
   End
   Begin VB.PictureBox picSearchDate 
      Appearance      =   0  'Flat
      BackColor       =   &H80000002&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   315
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   4755
      TabIndex        =   18
      Top             =   0
      Width           =   4755
      Begin VB.CommandButton cmdResultBack 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   9.75
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   0
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   0
         Width           =   345
      End
      Begin VB.CommandButton cmdResultForward 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   9.75
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4410
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   0
         Width           =   345
      End
      Begin VB.Label lblSearchDate 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "REQUEST DATE"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   21
         Top             =   60
         Width           =   4575
      End
   End
   Begin VB.TextBox txtPatientName 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   1140
      MaxLength       =   50
      TabIndex        =   3
      Top             =   1530
      Width           =   3225
   End
   Begin VB.ComboBox cboStatus 
      Appearance      =   0  'Flat
      Height          =   330
      ItemData        =   "frmSearch.frx":0000
      Left            =   1110
      List            =   "frmSearch.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   2310
      Width           =   3285
   End
   Begin VB.CommandButton cmdClear 
      Cancel          =   -1  'True
      Caption         =   "Reset"
      Height          =   375
      Left            =   2130
      TabIndex        =   8
      Top             =   2730
      Width           =   1155
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "&Search"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3270
      TabIndex        =   6
      Top             =   2730
      Width           =   1125
   End
   Begin VB.TextBox txtSequenceNum 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   1140
      MaxLength       =   15
      TabIndex        =   4
      Top             =   1950
      Width           =   3225
   End
   Begin VB.CheckBox chkResultDate 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Results Date:"
      ForeColor       =   &H80000008&
      Height          =   210
      Left            =   30
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   0
      Top             =   540
      Width           =   195
   End
   Begin VB.ListBox lstPatientName 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Height          =   240
      Left            =   5130
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   5160
      Visible         =   0   'False
      Width           =   3315
   End
   Begin VB.CommandButton cmdNew 
      Caption         =   "&New..."
      Height          =   375
      Left            =   1110
      TabIndex        =   7
      Top             =   2730
      Width           =   1035
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   5220
      TabIndex        =   9
      Top             =   4410
      Width           =   1155
      Begin VB.Label lblTitle 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Search"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   90
         TabIndex        =   11
         Top             =   150
         Width           =   675
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   585
      Index           =   0
      Left            =   5370
      TabIndex        =   10
      Top             =   1920
      Width           =   2565
   End
   Begin MSComCtl2.DTPicker dtEnd 
      Height          =   345
      Left            =   720
      TabIndex        =   2
      Top             =   870
      Width           =   3705
      _ExtentX        =   6535
      _ExtentY        =   609
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "MM/dd/yyyy HH:mm"
      Format          =   120586243
      CurrentDate     =   38040
   End
   Begin MSComCtl2.DTPicker dtstart 
      Height          =   315
      Left            =   720
      TabIndex        =   1
      Top             =   510
      Width           =   3705
      _ExtentX        =   6535
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "MM/dd/yyyy HH:mm"
      Format          =   120586243
      CurrentDate     =   38040
   End
   Begin VB.Shape Color2 
      FillColor       =   &H00C0C0C0&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   540
      Top             =   5430
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Color1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      FillColor       =   &H00808080&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   120
      Top             =   5430
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape2 
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFC0C0&
      Height          =   375
      Left            =   1110
      Shape           =   4  'Rounded Rectangle
      Top             =   1890
      Width           =   3285
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFC0C0&
      Height          =   375
      Left            =   1110
      Shape           =   4  'Rounded Rectangle
      Top             =   1470
      Width           =   3285
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "From"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   4
      Left            =   240
      TabIndex        =   17
      Top             =   540
      Width           =   360
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To:"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   0
      Left            =   390
      TabIndex        =   16
      Top             =   930
      Width           =   225
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   4320
      X2              =   120
      Y1              =   1395
      Y2              =   1395
   End
   Begin VB.Line Line1 
      X1              =   4320
      X2              =   120
      Y1              =   1380
      Y2              =   1380
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Patient Name:"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   1
      Left            =   120
      TabIndex        =   15
      Top             =   1530
      Width           =   975
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sample #:"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   2
      Left            =   360
      TabIndex        =   14
      Top             =   1980
      Width           =   705
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Status Filter:"
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   3
      Left            =   150
      TabIndex        =   13
      Top             =   2370
      Width           =   900
   End
End
Attribute VB_Name = "frmSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboStatus_Click()
If cboStatus.Visible And SearchReset = False Then
    cmdSearch_Click
End If
End Sub

Private Sub cboStatus_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub chkResultDate_Click()
If chkResultDate.Value = 1 Then
    dtstart.Enabled = True
    dtEnd.Enabled = True
Else
    dtstart.Enabled = False
    dtEnd.Enabled = False
End If
End Sub

Private Sub chkResultDate_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub cmdClear_Click()
On Error GoTo errFound
    Set rstResult = Nothing
    txtPatientName.Text = ""
    txtSequenceNum.Text = ""
    lblSearchDate.Caption = "REQUEST DATE"
    SearchRequest = ""
    If ProcessDateOnly = 1 Then
        dtstart.Value = CDate(Format(Now, "mm/dd/yyyy 00:00"))
        dtEnd.Value = Now
    Else
        dtstart.Value = CDate(Format(Now, "mm/dd/yyyy 00:00"))
        dtEnd.Value = CDate(Format(Now, "mm/dd/yyyy 23:59"))
    End If
    dtstart.Enabled = True
    dtEnd.Enabled = True
    chkResultDate.Value = 1
    If chkResultDate.Visible Then chkResultDate.SetFocus
    Unload frmSearchResult2
    isResultVisible = False
    SearchReset = True
    cboStatus.ListIndex = 0
    SearchReset = False
errFound:
    If Err.Number <> 0 Then
        Err.Clear
        Resume Next
    End If
End Sub

Private Sub cmdNew_Click()
Dim ReturnValue As String
Dim arrValue() As String
Dim rstTemp As ADODB.Recordset
Dim tRequestID As String
Dim tKeyword As String
Dim cForms As New ClassForms
tRequestID = ""
tKeyword = ""
On Error GoTo errFound
ReturnValue = HostRE.showSearchForm(UserID, getUserDisplayName, getSectionID(SectionCode), txtPatientName.Text)
If Len(Trim(ReturnValue)) > 1 And InStr(ReturnValue, "|") Then
    Unload frmSearchResult2
'    If lblTitle.Caption = "Search" Then frmSearchResult.wTrans = "QC" Else frmSearchResult.wTrans = "Result"
    chkResultDate.SetFocus
    SearchRequest = ReturnValue
    If Len(Trim(WorkStationLocation)) > 0 And Len(Trim(SearchRequest)) > 0 Then
        If InStr(1, SearchRequest, "|") > 0 Then
            tRequestID = Mid(SearchRequest, InStr(1, SearchRequest, "|") + 1)
        Else
            tRequestID = SearchRequest
        End If
        If HostRE.getDispTestReqSum = 0 Then
            If Len(Trim(tRequestID)) > 0 Then
                cForms.ShowSpecimenReqCheckin tRequestID
            End If
        End If
    End If
    frmSearchResult2.wSearchQuery = getSearchString
    frmSearchResult2.Show
    isResultVisible = True
    SendWSRequest "NEWREQ|" & WorkStationName & "|ALL"
    SaveRequestToSpooler
    If Val(GetSetting("LMS", "QLab", "EnablePlugin", "0")) = 1 And Len(GetSetting("LMS", "QLab", "PlugIN", "")) Then
        If Len(Trim(SearchRequest)) > 0 Then
            If InStr(1, SearchRequest, "|") > 0 Then
                tRequestID = Mid(SearchRequest, InStr(1, SearchRequest, "|") + 1)
            Else
                tRequestID = SearchRequest
            End If
        End If
        If Len(Trim(tRequestID)) Then
            Set rstTemp = myConnection.Execute("sp_GetRequestKeyword '" & tRequestID & "'")
            If rstTemp.RecordCount > 0 Then
                tKeyword = rstTemp.Fields("Keyword").Value
            End If
        End If
        QueueDone tRequestID, tKeyword
    End If
End If
errFound:
If Err.Number = -2147418105 Then
    Set HostRE = Nothing
    Set BarCode = Nothing
'    Err.Clear
'    setHostFormsRE
'    Resume
End If
End Sub

Private Sub cmdResultBack_Click()
Unload frmSearchResult2
Select Case lblSearchDate
    Case "REQUEST DATE"
        lblSearchDate.Caption = "CHECK-IN DATE"
    Case "VERIFY DATE"
        lblSearchDate.Caption = "REQUEST DATE"
    Case "CHECK-IN DATE"
        lblSearchDate.Caption = "VERIFY DATE"
End Select
SaveSetting "LMS", "SEARCH", "SEARCH DATE", lblSearchDate.Caption
End Sub

Private Sub cmdResultForward_Click()
Unload frmSearchResult2
Select Case lblSearchDate
    Case "REQUEST DATE"
        lblSearchDate.Caption = "VERIFY DATE"
    Case "VERIFY DATE"
        lblSearchDate.Caption = "CHECK-IN DATE"
    Case "CHECK-IN DATE"
        lblSearchDate.Caption = "REQUEST DATE"
End Select
SaveSetting "LMS", "SEARCH", "SEARCH DATE", lblSearchDate.Caption
End Sub

Public Sub cmdSearch_Click()
Dim rstTemp As ADODB.Recordset
Dim ReturnValue As String
Dim arrValue() As String
Me.MousePointer = 11
cmdResultBack.Enabled = False
cmdResultForward.Enabled = False
cmdSearch.Enabled = False
cmdClear.Enabled = False
cmdNew.Enabled = False
If Val(GetSetting("LMS", "Others", "ENABLEWARNING", "0")) = 1 Then
    Set rstTemp = myConnection.Execute("Select Distinct Resultdate as [Result Date], PatientName as [Patient Name], samplenumber as [Sequence #],samplenumber,  patientname, Status from tbLabInstrumentResults2 where InstrumentID = '" & InstrumentID & "' and ResultDate between '" & Format(Now, "mm/dd/yyyy") & " 00:00' and '" & Format(Now, "mm/dd/yyyy") & " 23:59'")
    If rstTemp.RecordCount >= Val(GetSetting("LMS", "Others", "WARNINGCOUNT", "0")) Then frmWarning.Show 1
End If
If isDBconnected = True Then
    If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
        frmProcess.Show 1
    End If
    Unload frmSearchResult2
    frmSearchResult2.wSearchQuery = getSearchString(, , lblSearchDate.Caption)
    frmSearchResult2.Show
Else
    MsgBox "No Server Connection. Please Check Database Settings.", vbInformation + vbOKOnly, App.ProductName
    chkResultDate.SetFocus
End If
'cmdSearch.Enabled = True
cmdResultBack.Enabled = True
cmdResultForward.Enabled = True
'Unload frmLoading
Me.MousePointer = 0
End Sub

Private Sub dtEnd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub dtstart_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub Form_Activate()
SearchReset = False
Form_Resize
lblText(1).Caption = "Patient Name"
Me.Refresh
End Sub

Private Sub Form_Deactivate()
Form_Resize
End Sub

Public Sub FillFilter()
Dim rstSection As ADODB.Recordset
SearchReset = True
Select Case UserRights
    Case "4"
        Set rstSection = myConnection.Execute("sp_Getsection")
        cboStatus.Clear
        cboStatus.AddItem "All"
        cboStatus.AddItem "New Requests"
        cboStatus.AddItem "Checked-In"
        If Len(Trim(WorkStationLocation)) > 0 Then cboStatus.AddItem "Checked-In @ " & WorkStationLocation
        cboStatus.AddItem "On-Going"
        cboStatus.AddItem "Instrument Results"
        cboStatus.AddItem "Verified"
        cboStatus.AddItem "Cancelled Specimen"
        cboStatus.AddItem "STAT"
        cboStatus.AddItem "ROUTINE"
        If rstSection.RecordCount > 0 Then
            With rstSection
                .MoveFirst
                Do While Not .EOF
                    cboStatus.AddItem "SECTION - " & .Fields("SectionName").Value
                    .MoveNext
                Loop
            End With
        End If
        cboStatus.ListIndex = 0
        frmSearch.cmdNew.Enabled = True
'        cmdClear_Click
'        chkResultDate.Value = 1
    Case "5"
        Set rstSection = myConnection.Execute("sp_Getsection")
        cboStatus.Clear
        cboStatus.AddItem "All"
        If rstSection.RecordCount > 0 Then
            With rstSection
                .MoveFirst
                Do While Not .EOF
                    cboStatus.AddItem "SECTION - " & .Fields("SectionName").Value
                    .MoveNext
                Loop
            End With
        End If
        cboStatus.ListIndex = 0
        frmSearch.cmdNew.Enabled = False
    Case Else
        cboStatus.Clear
        cboStatus.AddItem "All"
        cboStatus.AddItem "For Validation"
        cboStatus.AddItem "New Requests"
        cboStatus.AddItem "Checked-In"
        If Len(Trim(WorkStationLocation)) > 0 Then cboStatus.AddItem "Checked-In @ " & WorkStationLocation
        cboStatus.AddItem "On-Going"
        cboStatus.AddItem "Instrument Results"
        cboStatus.AddItem "w/ Initial Results"
        cboStatus.AddItem "Saved / Review"
        cboStatus.AddItem "Verified"
        cboStatus.AddItem "Verified by Current User"
        cboStatus.AddItem "Cancelled Specimen"
        cboStatus.AddItem "STAT"
        cboStatus.AddItem "ROUTINE"
        cboStatus.ListIndex = 0
        cmdClear_Click
        chkResultDate.Value = 1
        frmSearch.cmdNew.Enabled = True
    End Select
SearchReset = False
End Sub

Private Sub Form_Load()
setFormColors Me
'picSearchDate.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &H80000008)
'picSearchDate.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
lblSearchDate.Caption = GetSetting("LMS", "SEARCH", "SEARCH DATE", "REQUEST DATE")
chkResultDate.BackColor = Me.BackColor
chkResultDate.ForeColor = Me.ForeColor
Color2.FillColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
Color1.FillColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
FillFilter
End Sub

Public Function getSearchString(Optional sortOrder As Integer = 1, Optional sortAsc As Boolean = False, Optional mSearchDate As String = "REQUEST DATE") As String
Dim ctr As Integer
Dim tempstr As String
Dim strOrderby As String
Dim tempStatus As String
Dim arrName() As String
Dim arrValue() As String
Dim tempTop As String
Dim tempSearchDate As String
AutoRedraw = True
tempstr = ""
tempStatus = ""
tempSearchDate = ""
If Val(GetSetting("LMS", "Settings", "SearchCount", "300")) > 0 Then
    tempTop = "TOP " & Val(GetSetting("LMS", "Settings", "SearchCount", "300")) & " "
Else
    tempTop = ""
End If
Select Case mSearchDate
    Case "REQUEST DATE"
        tempSearchDate = "HDR.REQUESTDATE"
    Case "VERIFY DATE"
        tempSearchDate = "REQLOG.VERIFYDATE"
    Case "CHECK-IN DATE"
        tempSearchDate = "REQLOG.CHECKINDATE"
End Select

Select Case sortOrder
    Case 0: strOrderby = " order by dtl.rvstatus " & IIf(sortAsc, " asc", "desc")
    Case 1
        If DBServerType = "LOCAL DATABASE" Then
            strOrderby = " order by ResultDate " & IIf(sortAsc, " asc", "desc")
        ElseIf DBServerType = "MSSQL SERVER" Then
            strOrderby = " order by [Datesort] " & IIf(sortAsc, " asc", "desc")
        End If
    Case 2
        If DBServerType = "MSSQL SERVER" Then
            strOrderby = " order by Hdr.RequestPID " & IIf(sortAsc, " asc", "desc")
        End If
    Case 3
        If DBServerType = "LOCAL DATABASE" Then
            If lblTitle.Caption = "Search - Control" Then
                strOrderby = " order by val(lotnum) " & IIf(sortAsc, " asc", "desc")
            Else
                strOrderby = " order by val(accessionnum) " & IIf(sortAsc, " asc", "desc")
            End If
        ElseIf DBServerType = "ORACLE" Then
            strOrderby = " order by trunc(Accessionnum) " & IIf(sortAsc, " asc", "desc")
        Else
            strOrderby = " order by Pat.PDISPLAYNAME " & IIf(sortAsc, " asc", "desc")
        End If
    Case 4
        If DBServerType = "MSSQL SERVER" Then
            strOrderby = " order by Dtl.RVSampleID " & IIf(sortAsc, " asc", "desc")
        End If
End Select
strOrderby = " group by " & tempSearchDate & ",hdr.RequestPID, pat.PDISPLAYNAME, dtl.RVSampleID , dtl.RVStatus, hdr.RequestID, exm.Specimen,exm.SectionID,sec.SECTIONNAME,supp.Supplementary,speclog.Location,hdr.RequestHospReqID ,dtl.RVReleaseStatus " & strOrderby
If chkResultDate.Value = 1 Then
    tempstr = "CONVERT(VARCHAR(10), " & tempSearchDate & ", 112) + '' '' + CONVERT(VARCHAR(5), " & tempSearchDate & ", 108) between ''" & Format(dtstart.Value, "yyyyMMdd HH:mm") & "'' and ''" & Format(dtEnd.Value, "yyyyMMdd HH:mm''")
End If

If lblTitle.Caption = "Search - Control" Then
    If Len(Trim(txtPatientName.Text)) > 0 Then tempstr = tempstr & " and UCNAME like '" & Replace(txtPatientName.Text, "'", "''") & "%'"
    If Len(Trim(txtSequenceNum.Text)) > 0 Then tempstr = tempstr & " and LOTNUM = '" & Replace(txtSequenceNum.Text, "'", "''") & "'"
Else
    If Len(Trim(txtPatientName.Text)) > 0 Then
        If HasNumeric(txtPatientName.Text) Then
            tempstr = tempstr & " and (Hdr.RequestPID = ''" & Trim(txtPatientName.Text) & "'' or Pat.PHOSTPID = ''" & Trim(txtPatientName.Text) & "'')"
        Else
            If InStr(1, txtPatientName.Text, ",") > 0 Then
                arrName = Split(txtPatientName.Text, ",")
                tempstr = tempstr & " and Pat.PLNAME like ''%" & Replace(Trim(arrName(0)), "'", "''''") & "%'' and Pat.PFNAME like ''%" & Replace(Trim(arrName(1)), "'", "''''") & "%''"
            Else
                tempstr = tempstr & " and Pat.PDISPLAYNAME like ''%" & Replace(txtPatientName.Text, "'", "''''") & "%''"
            End If
        End If
    End If
    
    If Len(Trim(txtSequenceNum.Text)) > 0 Then tempstr = tempstr & " and (Dtl.RVSampleID like ''%" & Replace(txtSequenceNum.Text, "'", "''''") & "%''" & " or HDR.RequestHospReqID = ''" & txtSequenceNum.Text & "'')"
    Select Case cboStatus.Text
        Case "New Requests"
            If DBServerType = "MSSQL SERVER" Then
                 tempstr = tempstr & " and dtl.rvstatus = ''0''"
            End If
        Case "Checked-In"
            If DBServerType = "LOCAL DATABASE" Then
                tempstr = tempstr & " and Printed = True"
            ElseIf DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and dtl.rvstatus = ''1''"
            End If
        Case "Checked-In @ " & WorkStationLocation
            If DBServerType = "LOCAL DATABASE" Then
                tempstr = tempstr & " and Printed = True"
            ElseIf DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and dtl.rvstatus = ''1'' and SpecLog.Location = ''" & WorkStationLocation & "''"
            End If
        Case "On-Going"
            If DBServerType = "LOCAL DATABASE" Then
                tempstr = tempstr & " and printed = FALSE and len(refnum) > 0"
            ElseIf DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and dtl.rvstatus = ''2''"
            End If
        Case "Instrument Results"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and iResult.[Status] in (1,0) and dtl.RVStatus in (3,4)"
            End If
        Case "w/ Initial Results"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and Supp.Supplementary <> ''0''"
            End If
        Case "Cancelled Specimen"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and dtl.rvstatus = ''7''"
            End If
        Case "Verified"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and dtl.rvstatus = ''5''"
            End If
        Case "Saved / Review"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and dtl.rvstatus = ''4''"
            End If
        Case "Verified by Current User"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and ReqLog.VerifyUser = ''" & UserID & "''"
            End If
        Case "For Validation"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and Dtl.RVReleaseStatus = ''" & 1 & "''" & " and dtl.rvstatus = ''5''"
            End If
        Case "STAT"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and isnull(Dtl.RVPriority,''0'') = ''1''"
                'tempStr = tempStr & " and Priority = ''STAT''"
            End If
        Case "ROUTINE"
            If DBServerType = "MSSQL SERVER" Then
                tempstr = tempstr & " and isnull(Dtl.RVPriority,''0'') = ''0''"
                'tempStr = tempStr & " and Priority = ''ROUTINE''"
            End If
        Case Else
            If UserRights = "4" Then
                If Mid(cboStatus.Text, 1, 7) = "SECTION" Then
                    tempstr = tempstr & " and SEC.SECTIONNAME = ''" & Trim(Mid(cboStatus.Text, 11)) & "''"
                ElseIf Mid(cboStatus.Text, 1, 3) = "All" Then
'                    tempStr = tempStr & " " 'and SEC.SECTIONNAME = ''" & Trim(Mid(cboStatus.Text, 11)) & "''"
                End If
            ElseIf UserRights = "5" Then
                If Mid(cboStatus.Text, 1, 7) = "SECTION" Then
                    tempstr = tempstr & " and SEC.SECTIONNAME = ''" & Trim(Mid(cboStatus.Text, 11)) & "''" '& "'' and dtl.rvstatus = ''5''"
                Else
                    tempstr = tempstr '& " and dtl.rvstatus = ''5''"
                End If
            End If
    End Select
End If

If Mid(tempstr, 1, 5) = " and " Then tempstr = Mid(tempstr, 5)
If Len(Trim(tempstr)) > 0 Then tempstr = " and " & tempstr

If DBServerType = "LOCAL DATABASE" Then
    If lblTitle.Caption = "Search - Control" Then
        getSearchString = "Select Distinct Resultdate as [Result Date], UCNAME as [UC NAME], LOTNUM as [LOT #], val(LOTNUM) from tbLabInstrumentQC where InstrumentID = '" & InstrumentID & "'" & tempstr & strOrderby
    Else
        'getSearchString = "Select Distinct Resultdate as [Result Date], PatientName as [Patient Name], Accessionnum as [Sequence #], val(accessionnum), refnum, patientname, newpatientname from tbLabInstrumentResults where InstrumentID = '" & InstrumentID & "'" & tempStr & strOrderby
        If Val(GetSetting("LMS", "Settings", "SearchCount", "300")) > 0 Then
            getSearchString = "Select Distinct top " & Val(GetSetting("LMS", "Settings", "SearchCount", "300")) & " Resultdate as [Result Date], PatientName as [Patient Name], Accessionnum as [Sequence #],val(Accessionnum), refnum, patientname, newpatientname,Printed, Status, ResultID from tbLabInstrumentResults where InstrumentID = '" & InstrumentID & "'" & tempstr & strOrderby
        Else
            getSearchString = "Select Distinct Resultdate as [Result Date], PatientName as [Patient Name], Accessionnum as [Sequence #],val(Accessionnum), refnum, patientname, newpatientname,Printed, Status, ResultID from tbLabInstrumentResults where InstrumentID = '" & InstrumentID & "'" & tempstr & strOrderby
        End If
    End If
ElseIf DBServerType = "ORACLE" Then
    getSearchString = "Select Distinct to_char(Resultdate,'yyyy-mm-dd HH24:mi:ss') ""Result Date"", PatientName ""Patient Name"", Accessionnum ""Sequence #"", resultdate from <schema>tbLabInstrumentResults where InstrumentID = '" & InstrumentID & "'" & tempstr & strOrderby
    getSearchString = Replace(getSearchString, "<schema>", DBSchema)
ElseIf DBServerType = "MSSQL SERVER" Then
    If Len(Trim(SearchRequest)) > 0 And InStr(SearchRequest, "|") Then
        arrValue = Split(SearchRequest, "|")
        If UserRights = "4" Then
            tempstr = " where Hdr.RequestID =''" & arrValue(1) & "''"
        Else
            tempstr = " and Hdr.RequestID =''" & arrValue(1) & "''"
        End If
    End If
    tempstr = tempstr & GetCriteria
    If UserRights = "4" Then
        If Len(Trim(tempstr)) = 0 Then tempstr = strOrderby
        If Len(Trim(tempstr)) > 0 And Left(Trim(tempstr), 3) = "and" Then tempstr = "where " & Mid(Trim(tempstr), 4) & strOrderby
        getSearchString = "sp_Searchlist2 '" & tempTop & "','" & tempstr & "',' ,Sec.SECTIONNAME ','" & tempSearchDate & "','[" & mSearchDate & "]'"
    ElseIf UserRights = "5" Then
        If Len(Trim(tempstr)) = 0 Then tempstr = strOrderby
        If Len(Trim(tempstr)) > 0 And Left(Trim(tempstr), 3) = "and" Then tempstr = "where " & Mid(Trim(tempstr), 4) & strOrderby
        getSearchString = "sp_Searchlist2 '" & tempTop & "','" & tempstr & "',' ,Sec.SECTIONNAME ','" & tempSearchDate & "','[" & mSearchDate & "]'"
    Else
        If Len(Trim(tempstr)) = 0 Then tempstr = strOrderby
        If Len(Trim(tempstr)) > 0 And Left(Trim(tempstr), 3) = "and" Then tempstr = tempstr & strOrderby
        getSearchString = "sp_Searchlist2 '" & tempTop & "','" & "where exm.SECTIONID =''" & "<SECTIONID>" & "''" & tempstr & "',' ,Sec.SECTIONNAME ','" & tempSearchDate & "','[" & mSearchDate & "]'"
    End If
ElseIf DBServerType = "MYSQL SERVER" Then
    getSearchString = "Select Distinct Resultdate ""Result Date"", PatientName ""Patient Name"", Accessionnum ""Sequence #"",Accessionnum, refnum, patientname, newpatientname,Printed, Status, ResultID from tbLabInstrumentResults where InstrumentID = '" & InstrumentID & "'" & tempstr & strOrderby
End If
End Function

Private Sub Form_Resize()
On Error Resume Next
    Me.Left = 1
    If isConnected Then
        If Not isFormVisible("frmReceiveData") Then
            Me.Top = 1
            Me.Height = mdiMain.ScaleHeight
        Else
            Me.Height = (mdiMain.ScaleHeight / 2)
            frmReceiveData.Height = mdiMain.ScaleHeight - Me.Height
            Me.Top = 1 'frmReceiveData.Height
        End If
    Else
        Me.Top = 1
        Me.Height = mdiMain.ScaleHeight
    End If
'    frmSearch.fraBody(0).Height = frmSearch.Height - 300
'    DrawGradient Me, Color2.FillColor, Color1.FillColor, 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If mdiMain.tbrMain.Buttons("Search").Value = tbrPressed Then
        mdiMain.tbrMain.Buttons("Search").Value = tbrUnpressed
        mdiMain.mnuSearch.Checked = False
    End If
    'If isResultVisible Then frmSearchResult2.Hide
    Unload frmSearchResult2
    If isConnected Then
        frmReceiveData.Height = mdiMain.ScaleHeight
    End If
End Sub

Private Sub lblText_Click(Index As Integer)
If Index = 4 Then
    If chkResultDate.Value = 1 Then chkResultDate.Value = 0 Else chkResultDate.Value = 1
End If
End Sub

Private Sub txtPatientName_Change()
'  Dim Location As Long
'  If lstPatientName.ListIndex <> -1 Then
'    Location = txtPatientName.SelStart
'    txtPatientName.Text = lstPatientName.Text
'    txtPatientName.SelStart = Location
'    txtPatientName.SelLength = Len(txtPatientName) - Location
'  End If
    If HasNumeric(txtPatientName.Text) Then
        lblText(1).Caption = "Patient ID"
    Else
        lblText(1).Caption = "Patient Name"
    End If
End Sub

Private Sub txtPatientName_GotFocus()
    Highlight
End Sub

Private Sub txtPatientName_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyReturn
            'SendKeys "{TAB}", True
            If lblText(1).Caption = "Patient ID" Then
                cmdSearch_Click
            Else
                keybd_event VK_TAB, 0, 0, 0
            End If
        Case 8
            If txtPatientName.SelLength <> 0 Then    ' ...and we have a string...
'              txtPatientName.Text = Mid$(txtPatientName.Text, 1, txtPatientName.SelStart - 1)
              KeyCode = 0
            End If
        Case vbKeyF6
            If HasNumeric(txtPatientName.Text) Then
                If lblText(1).Caption = "Patient Name" Then
                    lblText(1).Caption = "Patient ID"
                Else
                    lblText(1).Caption = "Patient Name"
                End If
            End If
        Case vbKeyDelete
            If txtPatientName.SelLength <> 0 And _
               txtPatientName.SelStart <> 0 Then     ' Then clear all of it
               txtPatientName.Text = ""
               KeyCode = 0
            End If
    End Select
End Sub

Private Sub txtPatientName_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtSequenceNum_GotFocus()
    Highlight
End Sub

Private Sub txtSequenceNum_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        keybd_event VK_TAB, 0, 0, 0
        cmdSearch_Click
    End If
End Sub

Public Sub clearSearchResult()
    cmdClear_Click
End Sub

Private Function HasNumeric(mStr As String) As Boolean
Dim ctr As Integer
Dim tempBool As Boolean
tempBool = False
If Len(mStr) > 0 Then
    For ctr = 1 To Len(mStr)
        If IsNumeric(Mid(mStr, ctr, 1)) Then
            tempBool = True
            Exit For
        End If
    Next ctr
End If
HasNumeric = tempBool
End Function

Private Sub txtSequenceNum_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
If KeyAscii = 13 Then KeyAscii = 0
If KeyAscii = 39 Then KeyAscii = 0
End Sub

Private Function GetCriteria() As String
Dim arr1() As String
Dim arr2() As String
Dim tempstr As String
Dim ctr As Integer
tempstr = ""
If Len(Trim(WorkStationSearchCriteria)) > 0 Then
    arr1 = Split(WorkStationSearchCriteria, "|")
    For ctr = 0 To UBound(arr1)
        arr2 = Split(arr1(ctr), "^")
        If ctr = 0 Then
            tempstr = " and (HDR." & arr2(0) & " " & arr2(1) & " '" & arr2(2) & "' " & arr2(3)
        Else
            tempstr = tempstr & " HDR." & arr2(0) & " " & arr2(1) & " '" & arr2(2) & "' " & arr2(3)
        End If
        If ctr = UBound(arr1) Then tempstr = tempstr & ")"
    Next ctr
End If
GetCriteria = Replace(tempstr, "'", "''")
End Function


