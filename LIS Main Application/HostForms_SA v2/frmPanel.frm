VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frmPanel 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Laboratory Panel"
   ClientHeight    =   7635
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11355
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   11355
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   7125
      Index           =   1
      Left            =   5340
      TabIndex        =   10
      Top             =   510
      Width           =   5985
      Begin VB.CommandButton cmdAddExam 
         Caption         =   "Add Exam Request"
         Height          =   435
         Left            =   90
         TabIndex        =   11
         Top             =   150
         Width           =   5835
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgPanelValues 
         Height          =   6345
         Left            =   120
         TabIndex        =   12
         Top             =   660
         Width           =   5805
         _ExtentX        =   10239
         _ExtentY        =   11192
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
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
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Please Select Panel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   825
         Index           =   8
         Left            =   30
         TabIndex        =   16
         Top             =   3450
         Width           =   5925
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   7125
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   510
      Width           =   5295
      Begin VB.CommandButton cmdReset 
         Caption         =   "Reset"
         Height          =   345
         Left            =   60
         TabIndex        =   9
         Top             =   1320
         Width           =   2535
      End
      Begin VB.CommandButton cmdAddPanel 
         Caption         =   "Add Panel"
         Height          =   345
         Left            =   2670
         TabIndex        =   8
         Top             =   1320
         Width           =   2535
      End
      Begin VB.TextBox txtLinkID 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         MaxLength       =   15
         TabIndex        =   7
         Top             =   930
         Width           =   4125
      End
      Begin VB.TextBox txtPanelName 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         MaxLength       =   50
         TabIndex        =   6
         Top             =   570
         Width           =   4125
      End
      Begin VB.TextBox txtPanelCode 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         MaxLength       =   10
         TabIndex        =   5
         Top             =   210
         Width           =   4125
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgPanelMaster 
         Height          =   5265
         Left            =   150
         TabIndex        =   1
         Top             =   1770
         Width           =   5085
         _ExtentX        =   8969
         _ExtentY        =   9287
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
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
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "No Panels Defined"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   825
         Index           =   7
         Left            =   90
         TabIndex        =   15
         Top             =   3450
         Width           =   5115
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Panel Code:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Link ID:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   570
         TabIndex        =   3
         Top             =   960
         Width           =   510
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Panel Name:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   210
         TabIndex        =   2
         Top             =   600
         Width           =   885
      End
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "PANEL EXAMS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   6
      Left            =   5340
      TabIndex        =   14
      Top             =   120
      Width           =   1965
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "PANEL"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   5
      Left            =   60
      TabIndex        =   13
      Top             =   120
      Width           =   1965
   End
End
Attribute VB_Name = "frmPanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdAddExam_Click()
Dim mForms As New ClassForms
Dim tempStr As String
Dim arrTemp() As String
Dim rstTemp As ADODB.Recordset
Dim mPanelCode As String
tempStr = mForms.showSearchExamReq("ALL", "", "")
If InStr(1, tempStr, "|") Then
    arrTemp = Split(tempStr, "|")
    mPanelCode = msfgPanelMaster.TextMatrix(msfgPanelMaster.row, 0)
    If MsgBox("Are you sure you want to add Exam " & arrTemp(1) & "-" & arrTemp(2) & "?", vbYesNo + vbQuestion + vbDefaultButton2, "Add Exam") = vbYes Then
        Set rstTemp = myConnection.Execute("Select * from tbLabPanelValues where PNLCODE = '" & mPanelCode & _
                    "' and PNLSECTIONCODE = '" & arrTemp(3) & "' and PNLREQUESTID = '" & arrTemp(1) & "'")
        If rstTemp.RecordCount = 0 Then
            myConnection.Execute "Insert Into tbLabPanelValues(PNLCODE, PNLSECTIONCODE,PNLREQUESTID) " & _
                            "VALUES('" & mPanelCode & "','" & arrTemp(3) & "','" & arrTemp(1) & "')"
            msfgPanelMaster_Click
        Else
            MsgBox "Exam Already Exist.", vbInformation + vbOKOnly, "Exam Request"
        End If
    End If
End If
Set rstTemp = Nothing
End Sub

Private Sub cmdAddPanel_Click()
If cmdAddPanel.Caption = "Add Panel" Then
    AddPanel txtPanelCode.text, txtPanelName.text, txtLinkID.text
Else
    UpdatePanel txtPanelCode, txtLinkID
End If
LoadPanels
cmdReset_Click
End Sub

Private Sub cmdReset_Click()
If cmdReset.Caption = "Reset" Then
    txtPanelCode.text = ""
    txtPanelName.text = ""
    txtLinkID.text = ""
    If txtPanelCode.Visible Then txtPanelCode.SetFocus
Else
    txtPanelCode.enabled = True
    txtPanelName.enabled = True
    txtPanelCode.text = ""
    txtPanelName.text = ""
    txtLinkID.text = ""
    cmdReset.Caption = "Reset"
    fraBody(1).enabled = True
    If txtPanelCode.Visible Then txtPanelCode.SetFocus
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    setFormColors Me
    msfgPanelMaster.BackColorFixed = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    msfgPanelMaster.ForeColorFixed = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    msfgPanelValues.BackColorFixed = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    msfgPanelValues.ForeColorFixed = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    LoadPanels
End Sub

Private Sub LoadPanels()
Dim rstTemp As ADODB.Recordset
cmdAddPanel.enabled = False
Set rstTemp = myConnection.Execute("Select * from tbLabPanelMaster")
If rstTemp.RecordCount > 0 Then
    msfgPanelMaster.Visible = True
    Set msfgPanelMaster.DataSource = rstTemp
    SetGrid
    msfgPanelMaster.row = 1
    msfgPanelMaster.Col = 0
    msfgPanelMaster.ColSel = 2
    msfgPanelMaster_Click
Else
    msfgPanelMaster.Visible = False
    msfgPanelValues.Visible = False
End If
End Sub

Private Sub LoadPanelExams(mPanelCode As String)
Dim rstTemp As ADODB.Recordset
'Set rstTemp = myConnection.Execute("Select a.*,b.ExamRequestName from tbLabPanelValues a left outer join tbCoLabRequestExam b " & _
'                                    "on a.PNLSECTIONCODE = b.InstrumentID  and a.PNLREQUESTID = b.ExamRequestID  where PNLCode = '" & mPanelCode & "'")
Set rstTemp = myConnection.Execute("sp_PanelExamSelect '" & mPanelCode & "'")
If rstTemp.RecordCount > 0 Then
    msfgPanelValues.Visible = True
    Set msfgPanelValues.DataSource = rstTemp
    SetGridValues
Else
    msfgPanelValues.Visible = False
End If
Set rstTemp = Nothing
End Sub

Private Sub SetGrid()
With msfgPanelMaster
    .ColWidth(0) = .Width * 0.2
    .ColWidth(1) = (.Width * 0.5) - 350
    .ColWidth(2) = .Width * 0.3
    .TextMatrix(0, 0) = "CODE"
    .TextMatrix(0, 1) = "NAME"
    .TextMatrix(0, 2) = "LINK ID"
End With
End Sub

Private Sub SetGridValues()
With msfgPanelValues
    .ColWidth(0) = .Width * 0.2
    .ColWidth(1) = .Width * 0.2
    .ColWidth(2) = .Width * 0.2
    .ColWidth(2) = (.Width * 0.4) - 350
    .TextMatrix(0, 0) = "CODE"
    .TextMatrix(0, 1) = "SECTION"
    .TextMatrix(0, 2) = "TESTCODE"
    .TextMatrix(0, 3) = "TESTNAME"
End With
End Sub

Private Function ValidatePanelInput() As Boolean
If Len(Trim(txtPanelCode.text)) = 0 Or Len(Trim(txtPanelName.text)) = 0 Or Len(Trim(txtLinkID.text)) = 0 Then
    ValidatePanelInput = False
Else
    ValidatePanelInput = True
End If
End Function

Private Sub msfgPanelMaster_Click()
    msfgPanelMaster_EnterCell
End Sub

Private Sub msfgPanelMaster_DblClick()
    fraBody(0).enabled = True
    fraBody(1).enabled = False
    cmdAddPanel.Caption = "Update Panel"
    txtPanelCode.enabled = False
    txtPanelName.enabled = False
    cmdReset.Caption = "Cancel"
    With msfgPanelMaster
        txtPanelCode.text = .TextMatrix(.row, 0)
        txtPanelName.text = .TextMatrix(.row, 1)
        txtLinkID.text = .TextMatrix(.row, 2)
    End With
End Sub

Private Sub msfgPanelMaster_EnterCell()
With msfgPanelMaster
    If Len(Trim(.TextMatrix(.row, 0))) > 0 Then
        LoadPanelExams .TextMatrix(.row, 0)
    End If
End With
End Sub

Private Sub msfgPanelValues_KeyDown(KeyCode As Integer, Shift As Integer)
Dim mExamName As String
Dim mExamCode As String
Dim mPanelCode As String
Dim mSectionCode As String
mPanelCode = msfgPanelValues.TextMatrix(msfgPanelValues.row, 0)
mSectionCode = msfgPanelValues.TextMatrix(msfgPanelValues.row, 1)
mExamCode = msfgPanelValues.TextMatrix(msfgPanelValues.row, 2)
mExamName = msfgPanelValues.TextMatrix(msfgPanelValues.row, 3)
If Shift = 1 And KeyCode = vbKeyDelete Then
    If Len(Trim(msfgPanelValues.TextMatrix(msfgPanelValues.row, 0))) > 0 Then
        If MsgBox("Are you sure you want to delete Exam " & mExamName & "?", vbYesNo + vbQuestion + vbDefaultButton2, "Exam Request") = vbYes Then
            myConnection.Execute "Delete FROM tbLabPanelValues where PNLCODE = '" & mPanelCode & _
                        "' and PNLSECTIONCODE = '" & mSectionCode & "' and PNLREQUESTID = '" & mExamCode & "'"
            LoadPanelExams msfgPanelValues.TextMatrix(msfgPanelValues.row, 0)
        End If
    End If
End If
End Sub

Private Sub txtLinkID_Change()
    cmdAddPanel.enabled = ValidatePanelInput
End Sub

Private Sub txtPanelCode_Change()
    cmdAddPanel.enabled = ValidatePanelInput
End Sub

Private Sub txtPanelName_Change()
    cmdAddPanel.enabled = ValidatePanelInput
End Sub

Private Sub AddPanel(mCode As String, mName As String, mLinkID As String)
Dim rstTemp As ADODB.Recordset
Dim LinkIDExists As Boolean
Set rstTemp = myConnection.Execute("Select PNLCode from tbLabPanelMaster where PNLLINKID = '" & mLinkID & "'")
If rstTemp.RecordCount Then LinkIDExists = True
Set rstTemp = myConnection.Execute("Select PNLCode from tbLabPanelMaster where PNLCODE = '" & mCode & "'")
If rstTemp.RecordCount = 0 And Not LinkIDExists Then
    myConnection.Execute "Insert Into tbLabPanelMaster(PNLCODE, PNLDISPLAY, PNLLINKID) VALUES('" & mCode & "','" & mName & "','" & mLinkID & "')"
Else
    If LinkIDExists Then
        MsgBox "Link ID already Exist.", vbOKOnly + vbInformation, "PANEL"
    Else
        MsgBox "Exam Code already Exist.", vbOKOnly + vbInformation, "PANEL"
    End If
End If
Set rstTemp = Nothing
End Sub

Private Sub UpdatePanel(mCode As String, mLinkID As String)
    myConnection.Execute "Update tbLabPanelMaster Set PNLLINKID = '" & mLinkID & "' where PNLCODE = '" & mCode & "'"
End Sub
