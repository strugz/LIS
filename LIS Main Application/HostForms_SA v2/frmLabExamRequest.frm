VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLabExamRequest 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Lab Exam Request Definition"
   ClientHeight    =   8295
   ClientLeft      =   -15
   ClientTop       =   315
   ClientWidth     =   14580
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   14580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   810
      TabIndex        =   26
      Top             =   9330
      Width           =   2685
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Title Bar"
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
         TabIndex        =   27
         Top             =   150
         Width           =   795
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   8355
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   14565
      Begin VB.CommandButton cmdMiscPrint 
         Caption         =   "Ê"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   15.75
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   9360
         TabIndex        =   48
         Top             =   7800
         Width           =   540
      End
      Begin VB.CommandButton cmdChangeInstrumentID 
         Caption         =   "..."
         Height          =   285
         Left            =   4500
         TabIndex        =   47
         Top             =   240
         Width           =   315
      End
      Begin VB.CheckBox chkCompat 
         Caption         =   "Backward Compatibility Mode"
         Height          =   255
         Left            =   2100
         TabIndex        =   46
         Top             =   7470
         Visible         =   0   'False
         Width           =   2715
      End
      Begin VB.ComboBox cboFilterSpecimen 
         Height          =   330
         Left            =   11250
         Style           =   2  'Dropdown List
         TabIndex        =   45
         Top             =   270
         Width           =   3255
      End
      Begin VB.CommandButton cmdGenerateSortOrder 
         Caption         =   "Save Sort Order"
         Height          =   405
         Left            =   5850
         TabIndex        =   43
         Top             =   7800
         Width           =   3465
      End
      Begin VB.CommandButton cmdDown 
         Height          =   405
         Left            =   5400
         Picture         =   "frmLabExamRequest.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   7800
         Width           =   435
      End
      Begin VB.CommandButton cmdUp 
         Height          =   405
         Left            =   4950
         Picture         =   "frmLabExamRequest.frx":0A02
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   7800
         Width           =   435
      End
      Begin VB.ComboBox cboRestrictView 
         Height          =   330
         Left            =   2130
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   4650
         Width           =   2655
      End
      Begin VB.ComboBox cboActive 
         Height          =   330
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   4260
         Width           =   2625
      End
      Begin VB.TextBox txtFilter 
         Height          =   315
         Left            =   5400
         TabIndex        =   37
         Top             =   270
         Width           =   4905
      End
      Begin VB.TextBox txtTemplate 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   33
         Top             =   3870
         Width           =   2325
      End
      Begin VB.CommandButton cmdTemplate 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4500
         TabIndex        =   32
         Top             =   3900
         Width           =   285
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   375
         Left            =   2100
         TabIndex        =   28
         Top             =   7800
         Visible         =   0   'False
         Width           =   885
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         Height          =   375
         Left            =   3000
         TabIndex        =   25
         Top             =   7800
         Visible         =   0   'False
         Width           =   885
      End
      Begin VB.TextBox txtLabexamName 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   375
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   2010
         Width           =   2625
      End
      Begin VB.TextBox txtLabexamType 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   375
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   2400
         Width           =   2625
      End
      Begin VB.CommandButton cmdLabExamCode 
         Caption         =   "..."
         Height          =   285
         Left            =   4500
         TabIndex        =   19
         Top             =   1680
         Width           =   285
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Height          =   375
         Left            =   3900
         TabIndex        =   18
         Top             =   7800
         Width           =   885
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   405
         Left            =   13140
         TabIndex        =   17
         Top             =   7800
         Width           =   1335
      End
      Begin VB.TextBox txtAmount 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2160
         TabIndex        =   16
         Top             =   3510
         Width           =   2625
      End
      Begin VB.TextBox txtReqID 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2160
         TabIndex        =   15
         Top             =   3150
         Width           =   2625
      End
      Begin VB.TextBox txtLabExamCode 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   345
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   1650
         Width           =   2325
      End
      Begin VB.TextBox txtInstExamCode 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2160
         TabIndex        =   13
         Top             =   2790
         Width           =   2625
      End
      Begin VB.TextBox txtExamReqName 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2160
         TabIndex        =   10
         Top             =   930
         Width           =   2655
      End
      Begin VB.TextBox txtExamReqID 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   345
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   570
         Width           =   2655
      End
      Begin VB.TextBox txtInstrumentID 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   345
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   210
         Width           =   2325
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   7035
         Left            =   4920
         TabIndex        =   1
         Top             =   690
         Width           =   9585
         _ExtentX        =   16907
         _ExtentY        =   12409
         _Version        =   393216
         BackColor       =   16777215
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         BackColorBkg    =   12632256
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
         AllowUserResizing=   1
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin MSComctlLib.ListView lvwMacID 
         Height          =   2325
         Left            =   2100
         TabIndex        =   29
         Top             =   5100
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   4101
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Host ID"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Workstation"
            Object.Width           =   3960
         EndProperty
      End
      Begin VB.ComboBox cboSpecimen 
         Height          =   330
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1290
         Width           =   2625
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Specimen:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   16
         Left            =   10440
         TabIndex        =   44
         Top             =   300
         Width           =   750
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Active:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   15
         Left            =   1590
         TabIndex        =   38
         Top             =   4290
         Width           =   510
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Filter:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   14
         Left            =   4950
         TabIndex        =   36
         Top             =   300
         Width           =   390
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Restricted Viewing:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   13
         Left            =   660
         TabIndex        =   35
         Top             =   4710
         Width           =   1425
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Report Template:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   12
         Left            =   930
         TabIndex        =   34
         Top             =   3960
         Width           =   1215
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Hosts:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   10
         Left            =   1590
         TabIndex        =   30
         Top             =   5070
         Width           =   465
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Lab Exam/Profile Name:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   9
         Left            =   450
         TabIndex        =   24
         Top             =   2100
         Width           =   1695
      End
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "No Record Found..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   8
         Left            =   5460
         TabIndex        =   22
         Top             =   3870
         Width           =   7395
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Lab Exam/Profile Type:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   7
         Left            =   480
         TabIndex        =   20
         Top             =   2490
         Width           =   1650
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Amount:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   6
         Left            =   1560
         TabIndex        =   12
         Top             =   3570
         Width           =   600
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Lab Exam/Profile Code:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   5
         Left            =   480
         TabIndex        =   7
         Top             =   1710
         Width           =   1665
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument Request Code:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   4
         Left            =   300
         TabIndex        =   6
         Top             =   2880
         Width           =   1860
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Exam Request Name:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   600
         TabIndex        =   5
         Top             =   990
         Width           =   1530
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Exam Request ID:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   870
         TabIndex        =   4
         Top             =   630
         Width           =   1260
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "HIS Request ID:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   1020
         TabIndex        =   3
         Top             =   3210
         Width           =   1110
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument ID:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   1140
         TabIndex        =   2
         Top             =   270
         Width           =   975
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Specimen:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   11
         Left            =   1380
         TabIndex        =   31
         Top             =   1350
         Width           =   750
      End
   End
End
Attribute VB_Name = "frmLabExamRequest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private yClassForms As New ClassForms
Private rstExams As ADODB.Recordset
Private rstInstExams As ADODB.Recordset
Private rstExamID As ADODB.Recordset
Dim mySectionID As String
Dim NewExam As Boolean
Dim mInstrumentID As String
Dim mForms As New ClassForms
Dim xSectionCode As String
Dim FilterCount As Integer
Private InitialSetup As Boolean
Private yUserID As String
Private cRow As Integer
Const FormParam As String = "<SECTIONID>|<INSTRUMENTID>|<USERID>|"
Dim FormValue As String

Private Sub SetFormValue()
Dim tempStr As String
tempStr = FormParam
tempStr = Replace(tempStr, "<SECTIONID>", mySectionID)
tempStr = Replace(tempStr, "<INSTRUMENTID>", mInstrumentID)
tempStr = Replace(tempStr, "<USERID>", yUserID)
FormValue = tempStr
End Sub

Private Sub cboFilterSpecimen_Change()
    txtFilter_Change
End Sub

Private Sub cboFilterSpecimen_Click()
    txtFilter_Change
End Sub

Private Sub chkCompat_Click()
If chkCompat.Value = 1 Then
    If cmdAdd.Visible And cmdAdd.Caption = "Add" And Len(Trim(txtLabExamCode.text)) > 0 Then
        cmdAdd.enabled = True
        cboSpecimen.enabled = True
    End If
    If cmdAdd.Visible And cmdAdd.Caption = "Add" Then
        cmdLabExamCode.enabled = True
        cmdTemplate.enabled = True
    End If
Else
    If xSectionCode = mInstrumentID Then
        cmdLabExamCode.enabled = True
        cmdTemplate.enabled = True
    Else
        cmdLabExamCode.enabled = False
        cmdTemplate.enabled = False
    End If
    cmdAdd.enabled = False
    cboSpecimen.enabled = False
End If
End Sub

Private Sub cmdAdd_Click()
If cmdAdd.Caption = "Add" Then
    If Len(Trim(txtLabExamCode.text)) > 0 Then
        myConnection.Execute "sp_ReqExam_Insert '" & txtInstrumentID.text & "','" & txtExamReqID.text & "','" & txtExamReqName.text & "','" _
                            & txtInstExamCode.text & "','" & txtLabExamCode.text & "','" & txtLabexamType.text & "','" & txtReqID.text & "','" _
                            & txtAmount.text & "','" & getlvwItems & "','" & cboSpecimen.text & "','" & mySectionID & "','" & txtTemplate.text & "'," _
                            & IIf(cboActive.text = "True", "1", "0") & "," & IIf(cboRestrictView.text = "True", "1", "0") & ",0,'" & yUserID & "'"
        myConnection.Execute "sp_SaveLog 'REQUESTEXAM','" & mInstrumentID & "-" & txtExamReqID.text & "','" & "New Exam Request for " & mInstrumentID & "','" & yUserID & "'"
        ClearItems
        rstExams.Requery
        If rstExams.RecordCount > 0 Then
            msfgResult.Visible = True
            If InitialSetup Then
                Set rstExams = myConnection.Execute("sp_CoLabReqSID_Select '" & mySectionID & "'")
                If rstExams.RecordCount > 0 Then
                    msfgResult.Visible = True
                    Set msfgResult.Recordset = rstExams
                End If
                Set rstInstExams = myConnection.Execute("sp_CoLabReqiID_Select '" & mInstrumentID & "'")
                'msfgResult.TextMatrix(1, 2) = rstInstExams.Fields("ExamRequestID").Value
                AssignValues
                Set rstExamID = myConnection.Execute("Select  max(cast(ExamRequestID as int)) as ReqID from tbCoLabRequestExam where sectionid = '" & mySectionID & "'")
                txtExamReqID.text = CInt(rstExamID.Fields("ReqID").Value) + 1
                GenerateSortOrder
                InitialSetup = False
            Else
                rstExams.Requery
                Set msfgResult.DataSource = rstExams
                rstInstExams.Requery
                AssignValues
            End If
        End If
'        Set msfgResult.DataSource = rstExams
        SetGrid
    End If
ElseIf cmdAdd.Caption = "Update" Then
    If Len(Trim(txtLabExamCode.text)) > 0 Then
        If NewExam Then
            myConnection.Execute "sp_ReqExam_Insert '" & txtInstrumentID.text & "','" & txtExamReqID.text & "','" & txtExamReqName.text & "','" _
                                & txtInstExamCode.text & "','" & txtLabExamCode.text & "','" & txtLabexamType.text & "','" & txtReqID.text & "','" _
                                & txtAmount.text & "','" & getlvwItems & "','" & cboSpecimen.text & "','" & mySectionID & "','" & txtTemplate.text & "'," _
                                & IIf(cboActive.text = "True", "1", "0") & "," & IIf(cboRestrictView.text = "True", "1", "0") & "," & Trim(msfgResult.TextMatrix(cRow, 16) & ",'" & yUserID & "'")
            NewExam = False
            myConnection.Execute "sp_SaveLog 'REQUESTEXAM','" & mInstrumentID & "-" & txtExamReqID.text & "','" & "New Exam Request for " & mInstrumentID & "','" & yUserID & "'"
        Else
            myConnection.Execute "sp_ReqExam_Update '" & txtInstrumentID.text & "','" & txtExamReqID.text & "','" & txtExamReqName.text & "','" _
                                & txtInstExamCode.text & "','" & txtLabExamCode.text & "','" & txtLabexamType.text & "','" & txtReqID.text & "','" _
                                & txtAmount.text & "','" & getlvwItems & "','" & cboSpecimen.text & "','" & mySectionID & "','" & txtTemplate.text & "'," _
                                & IIf(cboActive.text = "True", "1", "0") & "," & IIf(cboRestrictView.text = "True", "1", "0") & "," & Trim(msfgResult.TextMatrix(cRow, 16) & ",'" & yUserID & "'")
            myConnection.Execute "sp_SaveLog 'REQUESTEXAM','" & mInstrumentID & "-" & txtExamReqID.text & "','" & "Updated Exam Request for " & mInstrumentID & "','" & yUserID & "'"
        End If
        ClearItems
        rstExams.Requery
        Set msfgResult.DataSource = rstExams
        SetGrid
        rstInstExams.Requery
        AssignValues
    End If
    cmdCancel.Visible = False
    cmdDelete.Visible = False
    cmdAdd.Caption = "Add"
    msfgResult.enabled = True
    txtFilter.Locked = False
    cmdClose.Cancel = True
    cboActive.ListIndex = 0
    cboRestrictView.ListIndex = 1
End If
msfgResult_EnterCell
txtLabExamCode_Change
SetGridColorAll
End Sub

Private Sub ClearItems()
    Set rstExamID = myConnection.Execute("Select  max(cast(ExamRequestID as int)) as ReqID from tbCoLabRequestExam where sectionid = '" & mySectionID & "'")
    txtExamReqID.text = CInt(rstExamID.Fields("ReqID").Value) + 1
    txtLabexamType.text = ""
    txtLabExamCode.text = ""
    txtLabexamName.text = ""
    txtInstExamCode.text = ""
    txtExamReqName.text = ""
    txtReqID.text = ""
    txtAmount.text = ""
    txtTemplate.text = ""
    clrlvwItems
    cboSpecimen.ListIndex = 0
End Sub

Private Sub cmdCancel_Click()
    ClearItems
    cmdCancel.Visible = False
    cmdDelete.Visible = False
    cmdAdd.Caption = "Add"
    msfgResult.enabled = True
    txtFilter.Locked = False
    cmdClose.Cancel = True
    cboActive.ListIndex = 0
    cboRestrictView.ListIndex = 1
    msfgResult_EnterCell
    txtLabExamCode_Change
End Sub

Private Sub cmdChangeInstrumentID_Click()
mInstrumentID = mForms.SelectInstrument
LoadInstrumentID
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
If MsgBox("Are you sure you want to remove Exam Assignment for " & txtExamReqName.text & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Remove Exam Assignment") = vbYes Then
    myConnection.Execute "Delete from tbCoLabRequestExam where InstrumentID = '" & mInstrumentID & "' and ExamRequestID = '" & txtExamReqID.text & "'"
    myConnection.Execute "sp_SaveLog 'REQUESTEXAM','" & mInstrumentID & "-" & txtExamReqID.text & "','" & "Deleted Exam Request for " & mInstrumentID & "','" & yUserID & "'"
    ClearItems
    cmdCancel.Visible = False
    cmdDelete.Visible = False
    cmdClose.Cancel = True
    cmdAdd.Caption = "Add"
    msfgResult.enabled = True
    txtFilter.Locked = False
    rstExams.Requery
    Set msfgResult.DataSource = rstExams
    SetGrid
    rstInstExams.Requery
    AssignValues
    cboActive.ListIndex = 0
    cboRestrictView.ListIndex = 1
    msfgResult_EnterCell
    SetGridColorAll
End If
End Sub

Private Sub cmdDown_Click()
Dim ctr As Integer
Dim tempStr(14) As String
With msfgResult
    For ctr = 0 To 13
        tempStr(ctr) = .TextMatrix(.row, ctr)
    Next ctr
    For ctr = 0 To 13
        .TextMatrix(.row, ctr) = .TextMatrix(.row + 1, ctr)
    Next ctr
    For ctr = 0 To 13
        .TextMatrix(.row + 1, ctr) = tempStr(ctr)
    Next ctr
    .row = .row + 1
    .ColSel = 15
End With
msfgResult_EnterCell
End Sub

Private Sub cmdGenerateSortOrder_Click()
Dim ctr As Integer
With msfgResult
    For ctr = 1 To .Rows - 1
        myConnection.Execute "sp_UpdateLabRequestExams '" & txtInstrumentID.text & "','" & .TextMatrix(ctr, 2) & "'," & .TextMatrix(ctr, 15)
    Next ctr
End With
MsgBox "Sort Order has been saved successfully."
End Sub

Private Sub GenerateSortOrder()
Dim ctr As Integer
Dim myCtr As Integer
On Error Resume Next
myCtr = 1
With msfgResult
    For ctr = 1 To .Rows - 1
        If .RowHeight(ctr) > 0 Then
            .TextMatrix(ctr, 15) = myCtr
            myCtr = myCtr + 1
        End If
    Next ctr
End With
End Sub

Private Sub cmdLabExamCode_Click()
Dim myArr() As String
Dim tempStr As String
    tempStr = yClassForms.showSearchExamReq(txtInstrumentID.text)
    If Len(Trim(tempStr)) > 0 And InStr(tempStr, "|") > 0 Then
        myArr = Split(tempStr, "|")
        txtLabexamType.text = myArr(0)
        txtLabExamCode.text = myArr(1)
        txtLabexamName.text = myArr(2)
        If Len(Trim(txtExamReqName.text)) = 0 Then txtExamReqName.text = myArr(2)
        If xSectionCode = mInstrumentID Then
            txtInstExamCode.text = ""
            cmdLabExamCode.enabled = True
        Else
            If txtLabexamType.text = "P" Then
                txtInstExamCode.text = "<PROFILE>"
            Else
                txtInstExamCode.text = myArr(3)
            End If
        End If
    End If
End Sub

Private Sub cmdMiscPrint_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Shift = 3 Then
        yClassForms.ShowMiscReportSettings Me.name, Me.cmdMiscPrint.name, yUserID, FormParam
    ElseIf Shift = 0 Then
        yClassForms.ShowMiscReport Me.name, Me.cmdMiscPrint.name, FormParam, FormValue
    End If
End Sub

Private Sub cmdTemplate_Click()
    yClassForms.ShowReportTemplate xSectionCode
    txtTemplate.text = TemplateValue
End Sub

Private Sub cmdUp_Click()
Dim ctr As Integer
Dim tempStr(14) As String
Dim cRow As Integer
With msfgResult
    cRow = .row
    For ctr = 0 To 13
        tempStr(ctr) = .TextMatrix(.row, ctr)
    Next ctr
    .row = .row - 1
    Do While .RowHeight(.row) = 0 And .row > 1
            .row = .row - 1
    Loop
    For ctr = 0 To 13
        .TextMatrix(cRow, ctr) = .TextMatrix(.row, ctr)
    Next ctr
    For ctr = 0 To 13
        .TextMatrix(.row, ctr) = tempStr(ctr)
    Next ctr
    .row = .row
    .ColSel = 15
End With
msfgResult_EnterCell
End Sub

Private Sub Form_Activate()
SetGridColorAll
If Len(Trim(mInstrumentID)) = 0 Then
    Unload Me
End If
End Sub

Private Sub Form_Load()
mInstrumentID = mForms.SelectInstrument
LoadInstrumentID
SetFormValue
End Sub

Private Sub LoadInstrumentID()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select SectionCode from tbLabInstruments where InstrumentID = '" & mInstrumentID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    xSectionCode = rstTemp.Fields("SectionCode").Value
Else
    xSectionCode = sectionCode
End If
Set rstTemp = myConnection.Execute("Select SectionCode from tbLabSection where Sectioncode = '" & mInstrumentID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    xSectionCode = rstTemp.Fields("SectionCode").Value
End If
If xSectionCode = mInstrumentID Then
    chkCompat.Visible = False
    Me.Caption = "Lab Exam Request Definition" & "-[TEMPLATE]"
    chkCompat.Value = 1
    lvwMacID.enabled = False
    txtInstExamCode.Locked = True
    txtInstExamCode.BackColor = txtLabexamType.BackColor
    cboSpecimen.enabled = True
    txtExamReqName.Locked = False
    txtExamReqName.BackColor = txtReqID.BackColor
    cmdLabExamCode.enabled = True
    cboActive.enabled = True
    cboRestrictView.enabled = True
    txtTemplate.enabled = True
    cmdTemplate.enabled = True
    txtReqID.Locked = False
    txtReqID.BackColor = vbWhite
Else
    chkCompat.Visible = False
    chkCompat.Value = 0
    Me.Caption = "Lab Exam Request Definition" & "-[INSTRUMENT]"
    lvwMacID.enabled = True
    txtInstExamCode.Locked = False
    txtInstExamCode.BackColor = txtReqID.BackColor
    cboSpecimen.enabled = False
    txtExamReqName.Locked = True
    txtExamReqName.BackColor = txtLabexamType.BackColor
    cmdLabExamCode.enabled = False
    cboActive.enabled = False
    cboRestrictView.enabled = False
    txtTemplate.enabled = False
    cmdTemplate.enabled = False
    txtReqID.Locked = True
    txtReqID.BackColor = txtLabexamType.BackColor
End If
setFormColors Me
    chkCompat.BackColor = fraBody(0).BackColor
    chkCompat.ForeColor = lblText(0).ForeColor
    NewExam = False
    getSectionID
    txtInstrumentID.text = mInstrumentID
    Set rstExams = myConnection.Execute("sp_CoLabReqSID_Select '" & mySectionID & "'")
    InitialSetup = False
    If rstExams.RecordCount > 0 Then
        msfgResult.Visible = True
        Set msfgResult.Recordset = rstExams
        Set rstInstExams = myConnection.Execute("sp_CoLabReqiID_Select '" & mInstrumentID & "'")
        AssignValues
        Set rstExamID = myConnection.Execute("Select  max(cast(ExamRequestID as int)) as ReqID from tbCoLabRequestExam where sectionid = '" & mySectionID & "'")
        txtExamReqID.text = CInt(rstExamID.Fields("ReqID").Value) + 1
        GenerateSortOrder
    Else
        msfgResult.Visible = False
        txtExamReqID.text = "1"
        InitialSetup = True
    End If
    cmdAdd.enabled = False
    cmdCancel.Visible = False
    SetGrid
    SetGridColorAll
    FillListMacID
    fillCboSpecimen
    FillCboActive
    SetGridColorAll

    cmdCancel.Cancel = False
    cmdCancel.Visible = False
    cmdDelete.Visible = False
    msfgResult.enabled = True
    txtFilter.Locked = False
    cmdAdd.Visible = True
    cmdAdd.Caption = "Add"
    If cboFilterSpecimen.text <> "ALL" And Len(txtFilter) = 0 Then
        cmdUp.enabled = True
        cmdDown.enabled = True
        cmdGenerateSortOrder.enabled = True
    Else
        cmdUp.enabled = False
        cmdDown.enabled = False
        cmdGenerateSortOrder.enabled = False
    End If
    txtLabexamType.text = ""
    txtLabExamCode.text = ""
    txtLabexamName.text = ""
    txtInstExamCode.text = ""
    txtExamReqName.text = ""
    txtReqID.text = ""
    txtTemplate.text = ""
End Sub

Private Sub AssignValues()
Dim ctr As Integer
If rstInstExams.RecordCount > 0 Then
    With msfgResult
        For ctr = 1 To .Rows - 1
            rstInstExams.MoveFirst
            Do While Not rstInstExams.EOF
                If .TextMatrix(ctr, 2) = rstInstExams.Fields("ExamRequestID").Value Then
                    .TextMatrix(ctr, 4) = rstInstExams.Fields("InstrumentRequestCode").Value
                    .TextMatrix(ctr, 5) = rstInstExams.Fields("LabExamCode").Value
                    .TextMatrix(ctr, 6) = rstInstExams.Fields("LabExamType").Value
                    .TextMatrix(ctr, 7) = rstInstExams.Fields("hisexamid").Value
                    .TextMatrix(ctr, 8) = rstInstExams.Fields("amount").Value
                    .TextMatrix(ctr, 10) = rstInstExams.Fields("hosts").Value
                    .TextMatrix(ctr, 11) = rstInstExams.Fields("specimen").Value
                    .TextMatrix(ctr, 12) = rstInstExams.Fields("rpttemplate").Value
                    Exit Do
                End If
                rstInstExams.MoveNext
            Loop
        Next ctr
    End With
End If
SetGridColorAll
End Sub


Private Sub msfgResult_Click()
Dim numSort As Integer

If msfgResult.MouseRow = 0 Then
    msfgResult.Col = msfgResult.MouseCol
    
    If numSort Then
        msfgResult.Sort = flexSortGenericDescending
    Else
        msfgResult.Sort = flexSortGenericAscending
    End If
End If
End Sub

Private Sub msfgResult_DblClick()
Dim myArr() As String
Dim tempStr As String
Dim rstSpecimen As ADODB.Recordset
Dim rstTemp As ADODB.Recordset
msfgResult.enabled = False
cmdCancel.Cancel = True
cmdCancel.Visible = True
cmdDelete.Visible = False
txtFilter.Locked = True
cmdAdd.Visible = True
cmdAdd.Caption = "Update"
cmdUp.enabled = False
cmdDown.enabled = False
cmdGenerateSortOrder.enabled = False
With msfgResult
    cRow = .row
    txtExamReqID.text = .TextMatrix(.row, 2)
    txtLabexamType.text = .TextMatrix(.row, 6)
    txtLabExamCode.text = .TextMatrix(.row, 5)
    txtInstExamCode.text = .TextMatrix(.row, 4)
    txtExamReqName.text = .TextMatrix(.row, 3)
    txtReqID.text = .TextMatrix(.row, 7)
    txtAmount.text = .TextMatrix(.row, 8)
    txtTemplate.text = .TextMatrix(.row, 12)
    setlvwItems .TextMatrix(.row, 10)
    findCboIndex cboSpecimen, .TextMatrix(.row, 11)
    findCboIndex cboActive, .TextMatrix(.row, 13)
    findCboIndex cboRestrictView, .TextMatrix(.row, 14)
End With
If Len(Trim(txtLabExamCode.text)) > 0 Then
    Set rstTemp = myConnection.Execute("sp_SearchExam '" & txtInstrumentID.text & "'")
    rstTemp.Filter = "[" & rstTemp.Fields(1).name & "] = '" & Trim(txtLabExamCode.text) & "' and [" & rstTemp.Fields(0).name & "] = '" & Trim(txtLabexamType.text) & "'"
    If rstTemp.RecordCount = 1 Then
        tempStr = rstTemp.Fields(0).Value & "|" & rstTemp.Fields(1).Value & "|" & rstTemp.Fields(2).Value & "|" & rstTemp.Fields(3).Value
        NewExam = False
    End If
'    tempStr = yClassForms.showSearchExamReq(txtInstrumentID.Text, txtLabExamCode.Text, txtLabexamType.Text)
Else
    Set rstSpecimen = myConnection.Execute("select distinct Specimen from tbCoLabRequestExam where sectionid = '" & mySectionID & "' and examrequestid='" & msfgResult.TextMatrix(msfgResult.row, 2) & "'")
    If rstSpecimen.RecordCount > 0 Then
        findCboIndex cboSpecimen, rstSpecimen.Fields("specimen").Value
    End If
    NewExam = True
End If
If Len(Trim(tempStr)) > 0 Then
    myArr = Split(tempStr, "|")
    txtLabexamName.text = myArr(2)
End If
If xSectionCode <> mInstrumentID Then
    If cmdAdd.Caption = "Update" Then
        cmdAdd.enabled = True
        cmdLabExamCode.enabled = True
    End If
    With msfgResult
        If Len(Trim(.TextMatrix(.row, 5))) > 0 Then
            cmdDelete.Visible = True
        Else
            cmdDelete.Visible = False
        End If
    End With
Else
    cmdLabExamCode.enabled = True
End If
If txtExamReqName.Visible And txtExamReqName.enabled Then txtExamReqName.SetFocus
End Sub

Private Sub msfgResult_EnterCell()
If msfgResult.row = 1 Or msfgResult.TextMatrix(msfgResult.row, 15) = "1" Then
    cmdUp.enabled = False
    cmdDown.enabled = True
ElseIf msfgResult.row = msfgResult.Rows - 1 Then
    cmdUp.enabled = True
    cmdDown.enabled = False
Else
    If cmdGenerateSortOrder.enabled Then
        cmdUp.enabled = True
        cmdDown.enabled = True
    Else
        cmdUp.enabled = False
        cmdDown.enabled = False
    End If
End If
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then msfgResult_DblClick
End Sub

Private Sub txtFilter_Change()
Dim ctr As Long
With msfgResult
For ctr = 1 To .Rows - 1
    If Trim(cboFilterSpecimen.text) = "ALL" Then
        cmdGenerateSortOrder.enabled = False
        cmdUp.enabled = False
        cmdDown.enabled = False
        If .Visible Then
            If InStr(1, Format(.TextMatrix(ctr, 3), ">"), Trim(txtFilter.text)) > 0 Then
                If .RowHeight(ctr) = 0 Then .RowHeight(ctr) = 255
            Else
                If .RowHeight(ctr) > 0 Then .RowHeight(ctr) = 0
            End If
        End If
    Else
        GenerateSortOrder
        cmdGenerateSortOrder.enabled = True
        cmdUp.enabled = True
        cmdDown.enabled = True
        If InStr(1, Format(.TextMatrix(ctr, 3), ">"), Trim(txtFilter.text)) > 0 And InStr(1, Format(.TextMatrix(ctr, 11), ">"), Trim(cboFilterSpecimen.text)) > 0 Then
            If .RowHeight(ctr) = 0 Then .RowHeight(ctr) = 255
        Else
            If .RowHeight(ctr) > 0 Then .RowHeight(ctr) = 0
        End If
    End If
Next ctr
If .Visible Then .ColSel = 15
End With
End Sub

Private Sub txtFilter_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
    Select Case KeyCode
        Case vbKeyDown
            If .Visible Then
                If .row + 1 <> .Rows Then
                    .row = getNextVisible(1, .row)
                    .ColSel = 15
                End If
            End If
        Case vbKeyUp
            If .Visible Then
                If .row <> 1 Then
                    .row = getNextVisible(2, .row)
                    .ColSel = 15
                End If
            End If
    End Select
End With
End Sub

Private Function getNextVisible(mDirection As Integer, CurrentRow As Long) As Long
Dim mycount As Long
Dim foundNextRow As Boolean
foundNextRow = False
With msfgResult
    Select Case mDirection
        Case 1
            mycount = CurrentRow + 1
            Do While mycount < .Rows
                If .RowHeight(mycount) > 0 Then
                    foundNextRow = True
                    Exit Do
                End If
                mycount = mycount + 1
            Loop
            If foundNextRow Then getNextVisible = mycount Else getNextVisible = CurrentRow
        Case 2
            mycount = CurrentRow - 1
            Do While mycount <> 0
                If .RowHeight(mycount) > 0 Then
                    foundNextRow = True
                    Exit Do
                End If
                mycount = mycount - 1
            Loop
            If foundNextRow Then getNextVisible = mycount Else getNextVisible = CurrentRow
    End Select
End With
End Function


Private Sub txtFilter_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtLabExamCode_Change()
If Len(Trim(txtLabExamCode.text)) > 0 And chkCompat.Value = 1 Then
    cmdAdd.enabled = True
    cboSpecimen.enabled = True
    cmdLabExamCode.enabled = True
Else
    If cmdAdd.Caption = "Update" Then
        cmdAdd.enabled = True
        cmdLabExamCode.enabled = True
        If Len(Trim(msfgResult.TextMatrix(msfgResult.row, 5))) > 0 Then
            cmdDelete.Visible = True
        Else
            cmdDelete.Visible = False
        End If
    Else
        cmdAdd.enabled = False
        If xSectionCode = mInstrumentID Then
            cmdLabExamCode.enabled = True
        Else
            cmdLabExamCode.enabled = False
        End If
        cmdDelete.Visible = False
    End If
    cboSpecimen.enabled = False
End If
End Sub

Private Sub txtLabExamCode_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete Then
    txtLabexamType.text = ""
    txtLabExamCode.text = ""
    txtLabexamName.text = ""
    txtInstExamCode.text = ""
    txtExamReqName.text = ""
    txtReqID.text = ""
End If
End Sub

Private Sub SetGridColorAll()
Dim ctr  As Integer
With msfgResult
    If .Visible Then
        .Redraw = False
        For ctr = 1 To .Rows - 1
            If Len(Trim(.TextMatrix(ctr, 5))) > 0 Then
                setGridColor ctr, True
            Else
                setGridColor ctr, False
            End If
        Next ctr
        .Redraw = True
    End If
End With
End Sub

Private Sub SetGrid()
With msfgResult
    .ColWidth(0) = 0   'InstrumentID
    .ColWidth(1) = 0   '
    .ColWidth(2) = 1000 'Request ID
    .ColWidth(3) = 3000 'Request Name
    .ColWidth(4) = 1000 'I.Code
    .ColWidth(5) = 0
    .ColWidth(6) = 1000 'Type
    .ColWidth(7) = 0
    .ColWidth(8) = 0
    .ColWidth(9) = 0
    .ColWidth(10) = 0
    .ColWidth(11) = 1500 'Specimen
    .ColWidth(12) = 0
    .ColWidth(13) = 600 'Active
    .ColWidth(14) = 600 'Restrict View
    .ColWidth(15) = 500 'Sort
    .ColWidth(16) = 2000
End With
End Sub

Private Sub FillListMacID()
Dim rstTemp As ADODB.Recordset
Dim ctr2 As Integer, ctr3 As Integer
Dim arrTemp() As String
Dim cInst As String
On Error GoTo errFound
ctr3 = 1
cInst = ""
Set rstTemp = myConnection.Execute("select distinct WSMACID, WSNAME from tbWorkStations where len(WSMACID)>0")
With lvwMacID
    .Sorted = False
    If rstTemp.RecordCount > 0 Then
        .ListItems.Clear
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If InStr(1, rstTemp.Fields("WSMACID").Value & "", ",") > 0 Then
                arrTemp = Split(rstTemp.Fields("WSMACID").Value, ",")
                For ctr2 = 0 To UBound(arrTemp)
                    cInst = rstTemp.Fields("WSMACID").Value & ""
                    .ListItems.Add ctr3, Trim(arrTemp(ctr2)), Trim(arrTemp(ctr2))
                    .ListItems(ctr3).SubItems(1) = UCase(rstTemp.Fields("WSNAME").Value & "")
                    ctr3 = ctr3 + 1
                Next ctr2
            Else
                cInst = rstTemp.Fields("WSMACID").Value & ""
                .ListItems.Add ctr3, rstTemp.Fields("WSMACID").Value & "", rstTemp.Fields("WSMACID").Value & ""
                .ListItems(ctr3).SubItems(1) = UCase(rstTemp.Fields("WSNAME").Value) & ""
                ctr3 = ctr3 + 1
            End If
            rstTemp.MoveNext
        Loop
    End If
    .Sorted = True
End With
errFound:
    If Err.Number <> 0 Then
        If Err.Number = 35602 Then
            MsgBox "Duplicate HOST ID detected." & vbCrLf & "HOSTID: " & cInst, vbOKOnly + vbInformation, "Error"
            Err.Clear
            Resume Next
        Else
            MsgBox Err.Number & ": " & Err.Description & vbCrLf & "MODULE:FrmLabExamRequest(FillListMacID)", vbOKOnly + vbInformation, "Error"
        End If
    End If
End Sub

Private Sub clrlvwItems()
Dim ctr  As Integer
With lvwMacID
    For ctr = 1 To .ListItems.Count
        .ListItems.Item(ctr).Checked = False
    Next ctr
End With
End Sub

Private Sub setlvwItems(mItem As String)
Dim ctr, ctr1 As Integer
Dim tempStr() As String
If Len(mItem) > 0 Then
    tempStr = Split(mItem, "|")
    For ctr1 = 0 To UBound(tempStr)
        With lvwMacID
            For ctr = 1 To .ListItems.Count
                If .ListItems.Item(ctr).text = tempStr(ctr1) Then .ListItems.Item(ctr).Checked = True
            Next ctr
        End With
    Next ctr1
End If
End Sub

Private Function getlvwItems() As String
Dim ctr  As Integer
Dim tempStr As String
tempStr = ""
With lvwMacID
    For ctr = 1 To .ListItems.Count
        If .ListItems.Item(ctr).Checked Then tempStr = tempStr & "|" & .ListItems.Item(ctr).text
    Next ctr
    'If Len(tempStr) > 0 Then tempStr = Left(tempStr, Len(tempStr) - 1)
End With
getlvwItems = tempStr
End Function

Private Sub fillCboSpecimen()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
cboSpecimen.Clear
cboFilterSpecimen.Clear
cboSpecimen.AddItem ""
cboFilterSpecimen.AddItem "ALL"
Set rstTemp = myConnection.Execute("Select * from tbSelectionValues where SelType = 'EXM_SPECIMEN' order by Selvalues,SelSortOrder")
With rstTemp
If .RecordCount > 0 Then
    .MoveFirst
    For ctr = 1 To .RecordCount
        cboSpecimen.AddItem .Fields("SELVALUES").Value
        cboFilterSpecimen.AddItem .Fields("SELVALUES").Value
        .MoveNext
    Next ctr
    cboSpecimen.ListIndex = 0
    cboFilterSpecimen.ListIndex = 0
End If
End With
End Sub

Private Sub FillCboActive()
With cboActive
    .Clear
    .AddItem "True"
    .AddItem "False"
    .ListIndex = 0
End With
With cboRestrictView
    .Clear
    .AddItem "True"
    .AddItem "False"
    .ListIndex = 1
End With
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Private Sub getSectionID()
Dim rstTemp As ADODB.Recordset
mySectionID = ""
Set rstTemp = myConnection.Execute("Select SectionID from tbLabSection  where sectioncode = '" & xSectionCode & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    mySectionID = rstTemp.Fields("SectionID").Value & ""
End If
End Sub

Private Sub setGridColor(mRow As Integer, mEnabled As Boolean)
Dim ctr As Integer
With msfgResult
    .row = mRow
    For ctr = 0 To .Cols - 1
        .Col = ctr
        If mEnabled Then
            .CellBackColor = &HFFFFFF
        Else
            .CellBackColor = &HC0C0C0
        End If
    Next ctr
End With
End Sub

Public Property Let wUserID(ByVal vNewValue As String)
    yUserID = vNewValue
End Property
