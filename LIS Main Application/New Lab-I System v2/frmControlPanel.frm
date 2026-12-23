VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmControlPanel 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Program Setup"
   ClientHeight    =   7050
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   5955
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   5955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   11760
      TabIndex        =   0
      Top             =   6930
      Width           =   585
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   5850
         MouseIcon       =   "frmControlPanel.frx":0000
         MousePointer    =   99  'Custom
         TabIndex        =   3
         Top             =   210
         Width           =   135
      End
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Program Setup"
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
         Left            =   120
         TabIndex        =   1
         Top             =   150
         Width           =   1455
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H8000000F&
         BackStyle       =   1  'Opaque
         Height          =   255
         Left            =   5760
         Top             =   180
         Width           =   285
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   795
      Index           =   0
      Left            =   11130
      TabIndex        =   2
      Top             =   6450
      Width           =   525
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   300
      Top             =   360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   48
      ImageHeight     =   48
      MaskColor       =   16777215
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   26
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":030A
            Key             =   "formsettings"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":11E4
            Key             =   "medtech"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":20BE
            Key             =   "nvclass"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":2758
            Key             =   "nvitems"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":2DF2
            Key             =   "database"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":3CCC
            Key             =   "pathologist"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":4BA6
            Key             =   "physician"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":5A80
            Key             =   "profiles"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":611A
            Key             =   "profileexams"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":67B4
            Key             =   "programsettings"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":6E4E
            Key             =   "reportformat"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":7D28
            Key             =   "selectionlists"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":8C02
            Key             =   "labexams"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":9ADC
            Key             =   "flaglists"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":A9B6
            Key             =   "dbtools"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":B890
            Key             =   "comset"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":C76A
            Key             =   "hospital"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":D644
            Key             =   "users"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":227B6
            Key             =   "labels"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":5FEF2
            Key             =   "re_settings"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":61174
            Key             =   "fieldbuilder"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":61A4E
            Key             =   "barcode"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":61EA0
            Key             =   "eventlogs"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":622F2
            Key             =   "panels"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":62478
            Key             =   "mactest"
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmControlPanel.frx":6285D
            Key             =   "resultforms"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvwItems 
      Height          =   6915
      Left            =   60
      TabIndex        =   4
      Top             =   60
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   12197
      Arrange         =   2
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      OLEDragMode     =   1
      GridLines       =   -1  'True
      _Version        =   393217
      Icons           =   "ImageList1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      OLEDragMode     =   1
      NumItems        =   2
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Object.Width           =   2540
      EndProperty
   End
End
Attribute VB_Name = "frmControlPanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
setFormColors Me
ImageList1.ListImages.Add , "computation", LoadResPicture("COMPUTATION", vbResBitmap)
With lvwItems
    .BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    .ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    If WorkstationStatus = 2 Then
        .ListItems.Add 1, "computation", "Computation Settings", "computation"
        .ListItems.Add 1, "labexam", "Laboratory Exams", "labexams"
        .ListItems.Add 1, "comset", "Communication Settings", "comset"
        .ListItems.Add 1, "programsettings", "Program Settings", "programsettings"
        If isConnected Then
            .ListItems("comset").Ghosted = True
            .ListItems("labexam").Ghosted = True
            .ListItems("computation").Ghosted = True
        Else
            .ListItems("comset").Ghosted = False
            .ListItems("labexam").Ghosted = False
            .ListItems("computation").Ghosted = False
        End If
    Else
        .ListItems.Add 1, "eventlogs", "Event Logs", "eventlogs"
        .ListItems.Add 1, "barcode", "Barcode Printers", "barcode"
        .ListItems.Add 1, "reportformats", "Custom Reports", "reportformat"
        .ListItems.Add 1, "resultforms", "Result Forms Manager", "resultforms"
        .ListItems.Add 1, "user", "User Accounts", "users"
        .ListItems.Add 1, "nvitems", "Normal Values Items", "nvitems"
        .ListItems.Add 1, "panels", "Panels", "panels"
        .ListItems.Add 1, "profileexams", "Profile Exams", "profileexams"
        .ListItems.Add 1, "profiles", "Exam Request Items", "profiles"
        .ListItems.Add 1, "computation", "Computation Settings", "computation"
        .ListItems.Add 1, "labexam", "Laboratory Exams", "labexams"
        .ListItems.Add 1, "physician", "Physicians", "physician"
        If SectionCode = "PULMO" Then
            .ListItems.Add 1, "pathologist", "Pulmonologist", "pathologist"
        Else
            .ListItems.Add 1, "pathologist", "Pathologists", "pathologist"
        End If
        .ListItems.Add 1, "hospitalprofile", " Hospital Profile", "hospital"
        .ListItems.Add 1, "flaglists", "Flag Lists", "flaglists"
        .ListItems.Add 1, "selectionlists", "Field Builder", "fieldbuilder"
        .ListItems.Add 1, "mactest", "Instrument Exams", "mactest"
        .ListItems.Add 1, "comset", "Communication Settings", "comset"
        .ListItems.Add 1, "re_settings", "Request Form Settings", "re_settings"
        .ListItems.Add 1, "formsettings", "Result Form Settings", "formsettings"
        .ListItems.Add 1, "programsettings", "Program Settings", "programsettings"
        Select Case UserRights
            Case 1
                If isConnected Then
                    .ListItems("comset").Ghosted = True
                    .ListItems("labexam").Ghosted = True
                    .ListItems("computation").Ghosted = True
                Else
                    .ListItems("comset").Ghosted = False
                    .ListItems("labexam").Ghosted = False
                    .ListItems("computation").Ghosted = False
                End If
            Case 2
                .ListItems("comset").Ghosted = True
                .ListItems("labexam").Ghosted = True
                .ListItems("computation").Ghosted = True
                .ListItems("barcode").Ghosted = True
                .ListItems("formsettings").Ghosted = True
                .ListItems("selectionlists").Ghosted = True
                .ListItems("flaglists").Ghosted = True
                .ListItems("hospitalprofile").Ghosted = True
                .ListItems("resultforms").Ghosted = True
                .ListItems("profiles").Ghosted = True
                .ListItems("profileexams").Ghosted = True
'                .ListItems("nvclass").Ghosted = True
                .ListItems("nvitems").Ghosted = True
                .ListItems("reportformats").Ghosted = True
                .ListItems("barcode").Ghosted = True
                .ListItems("re_settings").Ghosted = True
                .ListItems("panels").Ghosted = True
            Case 3, 4, 5
                .ListItems("programsettings").Ghosted = True
                .ListItems("user").Ghosted = True
                .ListItems("comset").Ghosted = True
                .ListItems("labexam").Ghosted = True
                .ListItems("computation").Ghosted = True
                .ListItems("barcode").Ghosted = True
                .ListItems("formsettings").Ghosted = True
                .ListItems("selectionlists").Ghosted = True
                .ListItems("flaglists").Ghosted = True
                .ListItems("hospitalprofile").Ghosted = True
                .ListItems("physician").Ghosted = True
                .ListItems("profiles").Ghosted = True
                .ListItems("profileexams").Ghosted = True
                .ListItems("nvitems").Ghosted = True
                .ListItems("reportformats").Ghosted = True
                .ListItems("barcode").Ghosted = True
                .ListItems("re_settings").Ghosted = True
                .ListItems("mactest").Ghosted = True
                .ListItems("panels").Ghosted = True
        End Select
    End If
    .ListItems(1).Selected = True
End With
End Sub

Private Sub Label2_Click()
    Unload Me
End Sub

Private Sub showComputation()
Dim cForms As New ClassForms
On Error GoTo errFound
    frmSearchVal = ""
    If cForms.showInputBox("Password", , , , , , True) = "standard" Then HostSA.showComputationSettings UserID
    Exit Sub
errFound:
    If Err.Number = 438 Then
        MsgBox "Please update HostForms2_SA.dll to use Computation Settings.", vbOKOnly + vbInformation, "Computation Settings"
    Else
        MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbExclamation, "Computation Settings"
    End If
End Sub

Private Sub lvwItems_DblClick()
Dim EnablePlugin As Integer
Dim PluginName As String
If Not lvwItems.SelectedItem.Ghosted Then
    Select Case lvwItems.SelectedItem.Key
        Case "programsettings"
            frmSettings.Show 1
            If GetSetting("ComSet", "Control 1", "TransMode", "DISABLED") = "DISABLED" Then
                EnablePlugin = False
            Else
                EnablePlugin = True
            End If
            If EnablePlugin = 1 Then
                PluginName = Format(GetSetting("LMS", "Settings", "PlugIN", ""), ">")
                Set MsgDef = CreateObject(Replace(PluginName, ".DLL", ".MessageDef"))
                InstrumentID = MsgDef.InstrumentID
                MessageFormat = MsgDef.MessageFormat
            Else
                InstrumentID = "HMX"
                MessageFormat = "STKS"
            End If
        Case "formsettings"
            HostSA.showformsettings
        Case "hospitalprofile"
            HostSA.showHospitalInfo
        Case "labexam"
            HostSA.showLabExams UserID
        Case "computation"
            showComputation
        Case "labprofile"
            HostSA.showLabProfiles
        Case "medtech"
            HostSA.showmedTech
        Case "nvitems"
            HostSA.showNormalValues UserID
        Case "pathologist"
            HostSA.showPathologist
        Case "nvclass"
            HostSA.showClassifications
        Case "profiles"
            HostSA.showLabProfiles UserID
        Case "profileexams"
            HostSA.showProfileExams
        Case "physician"
            HostSA.showphysician
        Case "flaglists"
            HostSA.showRemarksTemplate
'        Case "labexam"
'            HostSA.showLabExams
        Case "database"
'            If isResultVisible Then frmSearchResult.Visible = False
'            frmDbMan.Show 1
        Case "comset"
            mComSet.showsettings
            UpdateHostID
        Case "selectionlists"
            HostSA.showSelectionLists
        Case "reportformats"
            HostSA.ShowReportManager
'            setResultReport
'            HostSA.wRPTname = RPTName
        Case "resultforms"
            HostSA.ShowResultReport
        Case "user"
            HostSA.showAddUsers UserRights, getUserDisplayName(True)
        Case "barcode"
            BarCode.showsettings
        Case "re_settings"
            HostRE.showRequestSettings
'        Case "eventlogs"
'            frmEventLogs.Show 1
        Case "mactest"
            frmInstrumentExams.Show 1
        Case "panels"
            HostSA.ShowPanel
    End Select
End If
Unload frmSplash
End Sub
    
Private Sub lvwItems_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
    Unload Me
ElseIf KeyCode = vbKeyReturn Then
    lvwItems_DblClick
End If
End Sub

Private Sub UpdateHostID()
Dim ctr As Integer
Dim ctr2 As Integer
Dim tempControl As String, tempStr As String
Dim tPlugins As String
Dim mDef As Object
Dim arrInstID() As String
Dim arrSectionCode() As String
On Error GoTo errFound
tempStr = ""
myConnection.Execute "Delete from tbLabInstrumentsHosts where WorkStationName = '" & WorkStationName & "'"
For ctr = 1 To 4
    tempControl = "Control " & ctr
    If GetSetting("ComSet", tempControl, "TransMode", "DISABLED") <> "DISABLED" And GetSetting("ComSet", tempControl, "TransMode", "0") <> "DISABLED" Then
        If Len(Trim(tempStr)) = 0 Then
            tempStr = GetSetting("ComSet", tempControl, "HostID", "")
        Else
            tempStr = tempStr & "," & GetSetting("ComSet", tempControl, "HostID", "")
        End If
        tPlugins = GetSetting("ComSet", tempControl, "Plug-Ins", "")
        If Len(Trim(tPlugins)) > 0 Then
            tPlugins = Format(tPlugins, ">")
            tPlugins = Replace(tPlugins, ".DLL", "")
            Set mDef = CreateObject(tPlugins & ".MessageDef")
            If HasMultipleID(mDef) Then
                arrInstID = mDef.InstrumentID_Array
                arrSectionCode = mDef.SectionCode_Array
                For ctr2 = 0 To UBound(arrInstID)
                    UpdateInstrumentTable arrInstID(ctr2), arrSectionCode(ctr2), GetSetting("ComSet", tempControl, "InstrumentName", ""), GetSetting("ComSet", tempControl, "HostID", "")
                Next ctr2
            Else
                UpdateInstrumentTable mDef.InstrumentID, mDef.SectionCode, GetSetting("ComSet", tempControl, "InstrumentName", ""), GetSetting("ComSet", tempControl, "HostID", "")
            End If
            Set mDef = Nothing
        End If
    End If
Next ctr
If Len(Trim(tempStr)) > 0 Then
    myConnection.Execute "Update tbWorkStations set WSMACID = '" & Replace(tempStr, "'", "''") & "' where WSID = '" & WorkStationID & "'"
End If
errFound:
    If Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description, vbInformation + vbOKOnly, "Module: Control Panel/UpdateHostID"
    End If
End Sub

Private Sub UpdateInstrumentTable(mInstrumentId As String, mSectionCode As String, mInstrumentName As String, mHostId As String)
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select * from tbLabInstruments where InstrumentID = '" & mInstrumentId & "' and SectionCode = '" & mSectionCode & "'")
If rstTemp.RecordCount = 0 Then
    If MsgBox("Do you want to add the Instrument " & mInstrumentId & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Instrument Table Update") = vbYes Then
        myConnection.Execute "sp_UpdateInstrumentTable '" & mInstrumentId & "','" & mSectionCode & "'"
        MsgBox "Instrument Table has been updated.", vbInformation + vbOKOnly, "Instrument Table Update"
    End If
End If
myConnection.Execute "Insert Into tbLabInstrumentsHosts(InstrumentID,HostID,HostName,WorkStationName,SectionCode) values('" & mInstrumentId & "','" & mHostId & "','" & mInstrumentName & "','" & WorkStationName & "','" & mSectionCode & "')"
End Sub
