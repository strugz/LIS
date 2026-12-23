VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRptViewer2 
   BorderStyle     =   0  'None
   ClientHeight    =   5670
   ClientLeft      =   4335
   ClientTop       =   2760
   ClientWidth     =   12195
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmRptViewer2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5670
   ScaleWidth      =   12195
   ShowInTaskbar   =   0   'False
   WindowState     =   2  'Maximized
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   3825
      Left            =   0
      TabIndex        =   10
      Top             =   1140
      Width           =   12195
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   0   'False
      EnablePrintButton=   0   'False
      EnableZoomControl=   -1  'True
      EnableCloseButton=   0   'False
      EnableProgressControl=   0   'False
      EnableSearchControl=   0   'False
      EnableRefreshButton=   0   'False
      EnableDrillDown =   0   'False
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   0   'False
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
   Begin MSComctlLib.Toolbar tbrCommands 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   7
      Top             =   525
      Width           =   12195
      _ExtentX        =   21511
      _ExtentY        =   1058
      ButtonWidth     =   2434
      ButtonHeight    =   1005
      ToolTips        =   0   'False
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imgList"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          Print          "
            Key             =   "print"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Approve"
            Key             =   "approve"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Release"
            Key             =   "release"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "close"
            ImageIndex      =   2
         EndProperty
      EndProperty
      Begin VB.PictureBox picStatus 
         BorderStyle     =   0  'None
         Height          =   555
         Left            =   4320
         ScaleHeight     =   555
         ScaleWidth      =   4515
         TabIndex        =   8
         Top             =   0
         Width           =   4515
         Begin VB.Label lblStatus 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Status:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1200
            TabIndex        =   9
            Top             =   90
            Width           =   1080
         End
      End
   End
   Begin MSComctlLib.ImageList imgList 
      Left            =   180
      Top             =   1650
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16777215
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":070E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":0AD6
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":0EA3
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":123A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":15D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":199D
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmRptViewer2.frx":1CEF
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picCommand 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   705
      Left            =   0
      ScaleHeight     =   705
      ScaleWidth      =   12195
      TabIndex        =   4
      Top             =   4965
      Width           =   12195
      Begin VB.CommandButton cmdApprove 
         Appearance      =   0  'Flat
         Caption         =   "Approve Result"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   3210
         TabIndex        =   6
         Top             =   60
         Visible         =   0   'False
         Width           =   2355
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   750
         TabIndex        =   5
         Top             =   30
         Visible         =   0   'False
         Width           =   2355
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000002&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   525
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   12195
      TabIndex        =   0
      Top             =   0
      Width           =   12195
      Begin VB.CommandButton cmdPrev 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   21.75
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   525
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   21.75
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   6420
         TabIndex        =   3
         Top             =   0
         Width           =   525
      End
      Begin VB.Label lblReportName 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Report"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   930
         TabIndex        =   2
         Top             =   120
         Width           =   5685
      End
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Visible         =   0   'False
      Begin VB.Menu mnuPrint 
         Caption         =   "&Print"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnusep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
         Shortcut        =   ^X
      End
   End
End
Attribute VB_Name = "frmRptViewer2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private yRefNum As String
Private yTag As String
Private yShowPrintButton As Boolean
Private yShowApprove As Boolean
Private yShowRelease As Boolean
Private yCaption As String
Private yUserID As String
Private ySupplementary As String
Private mReportName() As String
Private mCurrIndex As Integer
Dim blnDirectPrint As Boolean
Private mForms As New ClassForms
Private WithEvents ReportSection As CRAXDRT.section
Attribute ReportSection.VB_VarHelpID = -1
Private WithEvents ReportSection2 As CRAXDRT.section
Attribute ReportSection2.VB_VarHelpID = -1
Private rstSettings As ADODB.Recordset

Private Sub cmdApprove_Click()
    ApproveSent = True
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdNext_Click()
If UBound(ReportResult) < (mCurrIndex + 1) Then
    mCurrIndex = 0
Else
    mCurrIndex = mCurrIndex + 1
End If
LoadReport mCurrIndex
End Sub

Private Sub cmdPrev_Click()
If (mCurrIndex - 1) < 0 Then
    mCurrIndex = UBound(ReportResult)
Else
    mCurrIndex = mCurrIndex - 1
End If
LoadReport mCurrIndex
End Sub

Private Sub CRViewer1_CloseButtonClicked(useDefault As Boolean)
    Unload Me
End Sub

Private Sub CRViewer1_PrintButtonClicked(useDefault As Boolean)
'    CRViewer1.PrintReport
'    If Me.Caption = "Result Print Preview" Then
'        myConnection.Execute "Update tbLabInstrumentResults set Printed = 1, Status = '2' where refnum ='" & yRefNum & "'"
'        myConnection.Execute "Update tbPatientMaster set Printed = 1, PrintDate = '" & Format(Now, "mm/dd/yyyy HH:mm") & "' where refnum ='" & yRefNum & "'"
'    End If
    Unload Me
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
    Unload Me
End If
End Sub

Private Sub Form_Load()
    Picture1.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    lblReportName.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    picCommand.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    mCurrIndex = 0
    mReportName = Split(yCaption, vbCr)
    LoadReport mCurrIndex
End Sub

Private Sub LoadReport(mIndex As Integer)
Dim arrTemp() As String
Dim arrTemp0() As String
Dim rptSectionID As String
Dim rptSectionID2 As String
If InStr(1, yCaption, vbCr) > 0 Then
    arrTemp0 = Split(yCaption, vbCr)
    If InStr(1, arrTemp0(mIndex), "^") > 0 Then
        arrTemp = Split(arrTemp0(mIndex), "^")
        If UBound(arrTemp) >= 7 Then
            rptSectionID = SigSectionName(ReportResult(mIndex), arrTemp, 9, 3)
            rptSectionID2 = SigSectionName(ReportResult(mIndex), arrTemp, 10, 4)
        End If
    End If
Else
    If InStr(1, yCaption, "^") > 0 Then
        arrTemp = Split(yCaption, "^")
        If UBound(arrTemp) >= 7 Then
            rptSectionID = SigSectionName(ReportResult(mIndex), arrTemp, 9, 3)
            rptSectionID2 = SigSectionName(ReportResult(mIndex), arrTemp, 10, 4)
        End If
    End If
End If
If UBound(ReportResult) >= 0 Then
    If ReportResult(mIndex).Application.GetVersion <> 2304 Then ReportResult(mIndex).Database.Verify
    Set ReportSection = Nothing
    Set ReportSection2 = Nothing
    If Len(Trim(rptSectionID)) > 0 Then Set ReportSection = ReportResult(mIndex).Sections(rptSectionID)
    If Len(Trim(rptSectionID2)) > 0 Then Set ReportSection2 = ReportResult(mIndex).Sections(rptSectionID2)
    CRViewer1.ReportSource = ReportResult(mIndex)
    
    If blnDirectPrint Then
       CRViewer1.PrintReport
    Else
'        CRViewer1.EnablePrintButton = yShowPrintButton
'        CRViewer1.EnableExportButton = yShowPrintButton
       mnuFile.enabled = yShowPrintButton
       tbrCommands.Buttons("print").Visible = yShowPrintButton
       tbrCommands.Buttons("release").Visible = yShowRelease
       If yShowApprove Then
        tbrCommands.Buttons("approve").Visible = True
        tbrCommands.Buttons("print").Visible = False
        tbrCommands.Buttons("release").Visible = False
        mnuFile.enabled = False
       End If
       If yShowRelease Then
        tbrCommands.Buttons("approve").Visible = False
        tbrCommands.Buttons("print").Visible = False
        tbrCommands.Buttons("release").Visible = True
        mnuFile.enabled = False
       End If
       CRViewer1.ViewReport
       lblReportName.Caption = Mid(mReportName(mIndex), 1, InStr(1, mReportName(mIndex), "^") - 1)
       If UBound(ReportResult) > 0 Then
        lblReportName.Caption = "[" & mIndex + 1 & "/" & UBound(ReportResult) + 1 & "] - " & lblReportName.Caption
       End If
    End If
    If UBound(ReportResult) = 0 Then
        cmdNext.Visible = False
        cmdPrev.Visible = False
    Else
        cmdNext.Visible = True
        cmdPrev.Visible = True
    End If
Else
End If
End Sub

Private Sub Form_Resize()
    CRViewer1.Left = 0
    CRViewer1.height = ScaleHeight - (tbrCommands.height + Picture1.height)
    picStatus.Width = ScaleWidth / 2
    picStatus.Left = ScaleWidth / 2
    lblStatus.Width = picStatus.Width
    lblStatus.Left = 0
    Set rstSettings = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    If Val(GetSetting("HostForms2_SA", "ResultEntry", "AutoPrintApprove", "1")) = 0 Then
        tbrCommands.Buttons("approve").Caption = "Approve"
        tbrCommands.Buttons("release").Caption = "Release"
    Else
        tbrCommands.Buttons("approve").Caption = "Approve && Print"
        tbrCommands.Buttons("release").Caption = "Release && Print"
            If Val(FindSettings("ALL", "RESFRM", "ENABLEPRINTINITIAL", "0")) = 1 And _
                Val(FindSettings("ALL", "RESFRM", "PRINTINITIAL", "0")) = 0 And _
                FindSettings("ALL", "RESFRM", "AUTORELEASE", "ALL") <> "ALL" Then
                tbrCommands.Buttons("approve").Caption = "Approve"
            End If
    End If
    If yShowApprove Then
        CRViewer1.Width = ScaleWidth
        tbrCommands.Buttons("approve").Visible = True
        tbrCommands.Buttons("print").Visible = False
        cmdCancel.Visible = True
        cmdApprove.Visible = True
        picCommand.Visible = False
        cmdCancel.Width = (ScaleWidth / 2) * 0.8
        cmdApprove.Width = (ScaleWidth / 2) * 0.8
        cmdApprove.Left = (ScaleWidth / 4) - (cmdCancel.Width / 2)
        cmdCancel.Left = ((ScaleWidth / 4) * 3) - (cmdApprove.Width / 2)
        cmdCancel.Top = (picCommand.height / 2) - (cmdApprove.height / 2)
        cmdApprove.Top = (picCommand.height / 2) - (cmdCancel.height / 2)
    Else
        tbrCommands.Buttons("approve").Visible = False
        CRViewer1.Width = ScaleWidth
        cmdApprove.Visible = False
        cmdCancel = False
        picCommand.Visible = False
    End If
    lblReportName.Left = 50
    lblReportName.Top = 50
    lblReportName.Width = ScaleWidth
    cmdNext.Left = ScaleWidth - 555
    DoEvents
    Do While CRViewer1.IsBusy
    Me.MousePointer = 11
    Loop
    Me.MousePointer = 0
    CRViewer1.Zoom 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim ctr As Integer
Set ReportSection = Nothing
Set ReportSection2 = Nothing
If UBound(ReportResult) >= 0 Then
    For ctr = 0 To UBound(ReportResult)
        Set ReportResult(ctr) = Nothing
    Next ctr
End If
End Sub

Public Property Let directPrint(ByVal blnNewValue As Boolean)
   blnDirectPrint = blnNewValue
End Property

Public Property Let wRefNum(ByVal strNewValue As String)
   yRefNum = strNewValue
End Property

Public Property Let wCaption(ByVal strNewValue As String)
   yCaption = strNewValue
End Property

Public Property Let wShowApprove(ByVal strNewValue As Boolean)
   yShowApprove = strNewValue
End Property

Public Property Let wShowRelease(ByVal strNewValue As Boolean)
   yShowRelease = strNewValue
End Property

Public Property Let wUserID(ByVal strNewValue As String)
   yUserID = strNewValue
End Property

Public Property Let wSupplementary(ByVal strNewValue As String)
   ySupplementary = strNewValue
End Property

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuPrint_Click()
    CRViewer1.PrintReport
    Unload Me
End Sub

Public Property Let wTag(ByVal vNewValue As String)
    yTag = vNewValue
    If yTag = "" Then
        lblStatus.Caption = ""
        picStatus.Visible = False
    ElseIf yTag = "5" Then
        If yShowRelease Then
            lblStatus.Caption = "FOR VALIDATION"
        Else
            lblStatus.Caption = "APPROVED"
        End If
        picStatus.Visible = True
        picStatus.BackColor = &H80FF80
    ElseIf yTag = "4" Or yTag = "6" Or yTag = "3" Or yTag = "1" Then
        lblStatus.Caption = "RESULT NOT YET APPROVED"
        picStatus.Visible = True
        picStatus.BackColor = &H80FFFF
    Else
        picStatus.Visible = False
    End If
End Property

Public Property Let wShowPrintButton(ByVal vNewValue As Boolean)
    yShowPrintButton = vNewValue
    mnuFile.enabled = yShowPrintButton
'    CRViewer1.EnablePrintButton = yShowPrintButton
    tbrCommands.Buttons("approve").Visible = yShowPrintButton
End Property

Private Sub tbrCommands_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim tempReport As String
On Error GoTo errFound
Select Case Button.Key
    Case "close"
        Unload Me
    Case "approve"
        ApproveSent = True
        Unload Me
    Case "release"
        ApproveSent = True
        Unload Me
    Case "print"
        If UBound(ReportResult) > 0 Then
            'tempReport = mForms.SelectResultForm(yRefNum)
            mForms.ResultPrint yRefNum, ySupplementary, , True, yUserID
        Else
            If yRefNum = "" And yUserID = "" Then
                CRViewer1.PrintReport
            Else
                mForms.ResultPrint yRefNum, ySupplementary, , False, yUserID
            End If
            PrintSent = True
            If ySupplementary = "0" Then
                myConnection.Execute "sp_SpecimenCheckIn_Insert '" & yRefNum & "','FINALPRINT','" & _
                        getWSLocation(WorkStationID) & "','" & yUserID & "','0'"
            End If
        End If
        Unload Me
End Select
errFound:
    If Err.Number = 365 Then
    End If
End Sub

Private Sub ReportSection_Format(ByVal pFormattingInfo As Object)
Dim bmp As StdPicture
On Error Resume Next
With ReportSection.ReportObjects
    If SaveSignatureID(.Item(ReportSectionSignature1(mCurrIndex)).Value, True) Then
        If ReportSectionSignature1(mCurrIndex) > 0 Then
            Set bmp = LoadPicture(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & .Item(ReportSectionSignature1(mCurrIndex)).Value & ".gif")
            Set .Item(ReportSectionObjIndex1(mCurrIndex)).FormattedPicture = bmp
        End If
    End If
    SaveSignatureID
End With
End Sub

Private Sub ReportSection2_Format(ByVal pFormattingInfo As Object)
Dim bmp As StdPicture
On Error Resume Next
With ReportSection2.ReportObjects
    If SaveSignatureID(.Item(ReportSectionSignature2(mCurrIndex)).Value, False) Then
        If ReportSectionSignature2(mCurrIndex) > 0 Then
            Set bmp = LoadPicture(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & .Item(ReportSectionSignature2(mCurrIndex)).Value & ".gif")
            Set .Item(ReportSectionObjIndex2(mCurrIndex)).FormattedPicture = bmp
        End If
    End If
    SaveSignatureID
End With
End Sub

Private Function FindSettings(mSectionCode As String, mSetCategory As String, mSetName As String, mDefault As String) As String
On Error GoTo errFound
    If rstSettings.RecordCount > 0 Then
        rstSettings.Filter = "SetName = '" & mSetName & "'"
        If rstSettings.RecordCount > 0 Then
            FindSettings = rstSettings.Fields("SetValues").Value
        Else
            FindSettings = mDefault
        End If
        rstSettings.Filter = ""
    Else
        FindSettings = mDefault
    End If
errFound:
    If Err.Number = 3021 Then
        FindSettings = mDefault
    ElseIf Err.Number <> 0 Then
        FindSettings = mDefault
    End If
End Function

