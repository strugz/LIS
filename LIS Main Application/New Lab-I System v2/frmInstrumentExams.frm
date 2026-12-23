VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmInstrumentExams 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Instrument Exams"
   ClientHeight    =   6630
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10290
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   10290
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboInstrumentRun 
      Height          =   330
      ItemData        =   "frmInstrumentExams.frx":0000
      Left            =   8670
      List            =   "frmInstrumentExams.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Frame fraTitle 
      BackColor       =   &H00808000&
      Height          =   675
      Left            =   0
      TabIndex        =   3
      Top             =   -90
      Width           =   10275
      Begin VB.ComboBox cboHostID 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   7050
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   180
         Width           =   3165
      End
      Begin VB.ComboBox cboInstrumentID 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   1410
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   180
         Width           =   4785
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H0000C000&
         BackStyle       =   0  'Transparent
         Caption         =   "Host:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   6390
         TabIndex        =   6
         Top             =   240
         Width           =   630
      End
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackColor       =   &H0000C000&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   90
         TabIndex        =   4
         Top             =   210
         Width           =   1320
      End
   End
   Begin VB.TextBox txtFilter 
      Height          =   405
      Left            =   780
      TabIndex        =   2
      Top             =   570
      Width           =   9495
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   5985
      Left            =   0
      TabIndex        =   0
      Top             =   600
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   10557
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   16
      RowHeightMin    =   450
      BackColorFixed  =   10906411
      ForeColorFixed  =   16777215
      GridColor       =   -2147483648
      AllowBigSelection=   0   'False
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
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   16
      _Band(0).GridLinesBand=   0
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.Frame fraBody 
      Height          =   6105
      Index           =   0
      Left            =   0
      TabIndex        =   8
      Top             =   510
      Width           =   10275
      Begin VB.Label lblStatus 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   26.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2325
         Left            =   90
         TabIndex        =   9
         Top             =   2670
         Width           =   10065
      End
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "FILTER:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   60
      TabIndex        =   1
      Top             =   660
      Width           =   705
   End
End
Attribute VB_Name = "frmInstrumentExams"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private LoadInstrument As Boolean

Private Sub cboHostID_Change()
    cboHostID_Click
End Sub

Private Sub cboHostID_Click()
    SetMachineRun
    msfgResult_EnterCell
End Sub

Private Sub cboInstrumentID_Change()
    cboInstrumentID_Click
End Sub

Private Sub cboInstrumentID_Click()
Dim rstTemp As ADODB.Recordset
If Not LoadInstrument Then
    If Len(Trim(cboInstrumentID.Text)) > 0 Then
        Set rstTemp = myConnection.Execute("Select distinct HostID from tblabInstrumentshosts where InstrumentID = '" & cboInstrumentID.Text & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            cboHostID.Clear
            Do While Not rstTemp.EOF
                With cboHostID
                    .AddItem rstTemp.Fields("HostID").Value & ""
                End With
                rstTemp.MoveNext
            Loop
            cboHostID.ListIndex = findCboIndex(cboHostID, GetSetting("LMS", "InstrumentExams", cboInstrumentID.Text, ""))
            If cboHostID.ListIndex = -1 Then cboHostID.ListIndex = 0
            Set rstTemp = myConnection.Execute("SELECT ExamRequestID as [ID],ExamRequestName as [EXAM NAME],InstrumentRequestCode as [I.CODE],Specimen as [SPECIMEN], Hosts, '' as [MACHINE RUN] " & _
                                                        "FROM tbCoLabRequestExam where InstrumentID = '" & cboInstrumentID & "' and active =1 order by ExamRequestName, Specimen")
            If rstTemp.RecordCount > 0 Then
                Set msfgResult.DataSource = rstTemp
                SetGrid
                SetMachineRun
                DisplayControls True
                msfgResult_EnterCell
            Else
                DisplayControls False, "No Instrument Exam Defined."
            End If
        Else
            DisplayControls False, "No Host Defined."
        End If
    End If
End If
Set rstTemp = Nothing
End Sub

Private Sub cboInstrumentRun_Change()
    cboInstrumentRun_Click
End Sub

Private Sub cboInstrumentRun_Click()
With msfgResult
    If .TextMatrix(.Row, 6) <> cboInstrumentRun.Text Then
        If cboInstrumentRun.Text = "YES" Then
            If MsgBox("Are you sure you want to ENABLE the Test to Run on the Machine?", vbYesNo + vbQuestion + vbDefaultButton2, "Enable Test") = vbYes Then
                myConnection.Execute "sp_ReqInstExam_Update '" & cboInstrumentID.Text & "','" & .TextMatrix(.Row, 1) & "','" & cboHostID.Text & "','" & SetHosts("ENABLE", .TextMatrix(.Row, 5), cboHostID.Text) & "','ENABLE','" & UserID & "'"
                .TextMatrix(.Row, 6) = cboInstrumentRun.Text
                .TextMatrix(.Row, 5) = SetHosts("ENABLE", .TextMatrix(.Row, 5), cboHostID.Text)
                SetMachineRun
                UpdateRequestedExams "ENABLE", cboInstrumentID.Text, cboHostID.Text, .TextMatrix(.Row, 3)
            End If
        Else
            If MsgBox("Are you sure you want to DISABLE Running of the test on the Machine?", vbYesNo + vbQuestion + vbDefaultButton2, "Disable Test") = vbYes Then
                myConnection.Execute "sp_ReqInstExam_Update '" & cboInstrumentID.Text & "','" & .TextMatrix(.Row, 1) & "','" & cboHostID.Text & "','" & SetHosts("DISABLE", .TextMatrix(.Row, 5), cboHostID.Text) & "','DISABLE','" & UserID & "'"
                .TextMatrix(.Row, 6) = cboInstrumentRun.Text
                .TextMatrix(.Row, 5) = SetHosts("DISABLE", .TextMatrix(.Row, 5), cboHostID.Text)
                SetMachineRun
                UpdateRequestedExams "DISABLE", cboInstrumentID.Text, cboHostID.Text, .TextMatrix(.Row, 3)
            End If
        End If
        msfgResult_EnterCell
    End If
End With
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    setFormColors Me
    LoadInstrument = False
    FillInstrumentID
End Sub

Private Sub FillInstrumentID()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select Distinct InstrumentID from tblabInstrumentshosts")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboInstrumentID.Clear
    Do While Not rstTemp.EOF
        With cboInstrumentID
            .AddItem rstTemp.Fields("InstrumentID").Value & ""
        End With
        rstTemp.MoveNext
    Loop
    LoadInstrument = True
    cboInstrumentID.ListIndex = findCboIndex(cboInstrumentID, GetSetting("LMS", "InstrumentExams", "InstrumentID", ""))
    LoadInstrument = False
    If cboInstrumentID.ListIndex = -1 Then cboInstrumentID.ListIndex = 0
    cboInstrumentID_Click
    If msfgResult.Row >= 1 Then
        msfgResult_EnterCell
        msfgResult.ColSel = 6
    End If
Else
    DisplayControls False, "No Instrument Defined"
End If
Set rstTemp = Nothing
End Sub

Private Sub DisplayControls(mShowControls As Boolean, Optional mStatus As String = "")
If mShowControls Then
    lblText(0).Visible = False
    txtFilter.Visible = False
    msfgResult.Visible = True
    fraBody(0).Visible = False
    cboInstrumentRun.Visible = msfgResult.Visible
Else
    lblText(0).Visible = False
    txtFilter.Visible = False
    msfgResult.Visible = False
    cboInstrumentRun.Visible = msfgResult.Visible
    fraBody(0).Visible = True
End If
lblStatus.Caption = mStatus
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Len(Trim(cboInstrumentID.Text)) > 0 Then
        SaveSetting "LMS", "InstrumentExams", "InstrumentID", cboInstrumentID.Text
        SaveSetting "LMS", "InstrumentExams", cboInstrumentID.Text, cboHostID.Text
    End If
End Sub

Private Sub SetGrid()
With msfgResult
    .ColWidth(0) = 0
    .ColWidth(1) = .Width * 0.1
    .ColWidth(2) = .Width * 0.35
    .ColWidth(3) = .Width * 0.15
    .ColWidth(4) = .Width * 0.15
    .ColWidth(5) = 0
    .ColWidth(6) = (.Width * 0.25) - 400
    .RowHeightMin = cboInstrumentRun.Height
End With
End Sub

Private Sub SetMachineRun()
Dim tempStr As String
Dim arrTemp() As String
Dim ctr As Integer
Dim ctr2 As Integer
With msfgResult
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 5))) > 0 Then
            If InStr(1, .TextMatrix(ctr, 5), "|") Then
                arrTemp = Split(.TextMatrix(ctr, 5), "|")
                For ctr2 = 0 To UBound(arrTemp)
                    If cboHostID.Text = arrTemp(ctr2) Then
                        .TextMatrix(ctr, 6) = "YES"
                        Exit For
                    Else
                        .TextMatrix(ctr, 6) = ""
                    End If
                Next ctr2
                
            End If
        End If
    Next ctr
End With
End Sub

Private Sub msfgResult_EnterCell()
On Error GoTo errfound
With msfgResult
    If .RowIsVisible(.Row) Then
        cboInstrumentRun.Visible = .Visible
        cboInstrumentRun.Enabled = True
        .Col = 6
        cboInstrumentRun.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        If .TextMatrix(.Row, 6) = "YES" Then
            cboInstrumentRun.ListIndex = 1
        Else
            cboInstrumentRun.ListIndex = 0
        End If
        .Col = 0
        .ColSel = 6
        If Len(Trim(.TextMatrix(.Row, 3))) = 0 Then
            cboInstrumentRun.Enabled = False
        End If
    Else
        cboInstrumentRun.Visible = .Visible
    End If
End With
errfound:
    If Err.Number <> 0 Then
        cboInstrumentRun.Visible = msfgResult.Visible
    End If
End Sub

Private Sub msfgResult_Scroll()
msfgResult_EnterCell
If Not msfgResult.RowIsVisible(msfgResult.Row) Then cboInstrumentRun.Visible = False
End Sub

Private Function SetHosts(mTrans As String, mHostIDOrg As String, mHostIDVal) As String
Dim tempStr As String
Dim tHostID As String
Dim arrTemp() As String
Dim ctr As Integer
tempStr = ""
If mTrans = "ENABLE" Then
    tempStr = Trim(mHostIDOrg) & "|" & mHostIDVal
ElseIf mTrans = "DISABLE" Then
    If InStr(1, mHostIDOrg, "|") > 0 Then
        tHostID = mHostIDOrg
    Else
        tHostID = "|" & mHostIDOrg
    End If
    arrTemp = Split(tHostID, "|")
    For ctr = 0 To UBound(arrTemp)
        If ctr > 0 Then
            If arrTemp(ctr) = mHostIDVal Then
                arrTemp(ctr) = ""
            End If
        End If
    Next ctr
    tempStr = ""
    For ctr = 0 To UBound(arrTemp)
        If Len(Trim(arrTemp(ctr))) > 0 Then
            tempStr = tempStr & "|" & arrTemp(ctr)
        End If
    Next ctr
End If
SetHosts = tempStr
End Function

Private Sub UpdateRequestedExams(mTrans As String, mInstrumentId As String, mHostId As String, mExamID As String)
Dim rstTemp As ADODB.Recordset
Dim mStatus As String
Dim mNewStatus As String
Dim mMessage As String
    If mTrans = "DISABLE" Then
        mStatus = "2"
        mNewStatus = "5"
    ElseIf mTrans = "ENABLE" Then
        mStatus = "5"
        mNewStatus = "2"
    End If
    Set rstTemp = myConnection.Execute("Select * from tbLabInstrumentRequest2 " & _
                "Where InstrumentID = '" & mInstrumentId & "' and HostID = '" & mHostId & "' " & _
                "and TestReq = '" & mExamID & "' and [Status]='" & mStatus & "'")
    If rstTemp.RecordCount > 0 Then
        If mTrans = "DISABLE" Then
            mMessage = rstTemp.RecordCount & " pending instrument request(s) found." & vbCrLf & _
                        "Do you want to stop the test(s) from running on the Instrument?"
        ElseIf mTrans = "ENABLE" Then
            mMessage = rstTemp.RecordCount & " pending instrument request(s) found." & vbCrLf & _
                        "Do you want to make the test(s) available from running on the Instrument?"
        End If
        If MsgBox(mMessage, vbYesNo + vbQuestion + vbDefaultButton2, "Instrument Run") = vbYes Then
            myConnection.Execute ("Update tbLabInstrumentRequest2 Set [Status] = '" & mNewStatus & "' " & _
                            "Where InstrumentID = '" & mInstrumentId & "' and HostID = '" & mHostId & "' " & _
                            "and TestReq = '" & mExamID & "' and [Status]='" & mStatus & "'")
            MsgBox "Update Succesful", vbOKOnly + vbInformation, "Instrument Run"
        End If

    End If
End Sub


