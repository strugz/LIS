VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frmProcess 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Result Processing"
   ClientHeight    =   1110
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   6465
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1110
   ScaleWidth      =   6465
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgHosts 
      Height          =   3195
      Left            =   90
      TabIndex        =   7
      Top             =   2310
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   5636
      _Version        =   393216
      Rows            =   0
      FixedRows       =   0
      FixedCols       =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   90
      TabIndex        =   0
      Top             =   1740
      Width           =   6375
      Begin VB.Timer Timer1 
         Enabled         =   0   'False
         Interval        =   600
         Left            =   5790
         Top             =   120
      End
      Begin VB.Label lblHeader 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Result Processing"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   210
         Index           =   0
         Left            =   150
         TabIndex        =   1
         Top             =   180
         Width           =   1515
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   1005
      Index           =   0
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   6375
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   345
         Left            =   5130
         TabIndex        =   6
         Top             =   600
         Width           =   1125
      End
      Begin MSComctlLib.ProgressBar progress 
         Height          =   285
         Left            =   90
         TabIndex        =   3
         Top             =   210
         Width           =   6165
         _ExtentX        =   10874
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
      End
      Begin MSComctlLib.ProgressBar pbSub 
         Height          =   75
         Left            =   90
         TabIndex        =   5
         Top             =   480
         Visible         =   0   'False
         Width           =   6165
         _ExtentX        =   10874
         _ExtentY        =   132
         _Version        =   393216
         Appearance      =   0
         Scrolling       =   1
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Searching..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   210
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   885
      End
   End
End
Attribute VB_Name = "frmProcess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstExam2 As New adodb.Recordset
Private rstUnprocessed As New adodb.Recordset
Private ResultOtherInfo() As String
Private Cancelled As Boolean
Private ParentProc As Boolean
Private ProcData As Object

Private Sub processData()
Dim ctr As Integer
Dim ctrOBX As Integer
Dim ctrOBI As Integer
Dim arrOBX As Variant
Dim arrOBI As Variant
Dim tempStr As String
Dim mHL7format As String
Dim mySaveStatus As String
Dim rstTemp As adodb.Recordset
mySaveStatus = ""
Set rstExam2 = myConnection.Execute("select * from tbcolabexam where Active = 1 and InstrumentID = '" & InstrumentID & "' and HisExamCode <> '0' and HisResultCode <> '0'")
Set rstUnprocessed = myLocalConnection.Execute("select * from labunprocessed where instrumentID = '" & InstrumentID & "'")
If MessageFormat = "STKS" And Val(GetSetting("LMS", "Settings", "EnablePlugin", "0")) = 0 Then
    If rstUnprocessed.RecordCount > 0 Then
        progress.Value = 1
        progress.Min = 1
        progress.Max = rstUnprocessed.RecordCount + 1
        rstUnprocessed.MoveFirst
        Do While Not rstUnprocessed.EOF
            DoEvents
            lblStatus.Caption = "Processing " & progress.Value & " of " & progress.Max - 1 & " record(s)..."
            tempStr = Replace(rstUnprocessed.Fields("resultdata").Value, "'", "''")
            ResultOtherInfo = get_OtherResultInfo(tempStr)
            mHL7format = segment_OBX(tempStr, rstExam2)
'            mySaveStatus = SaveResult2(mHL7format, rstUnprocessed("HostID").Value & "")
            progress.Value = progress.Value + 1
            If EnableDTP = 1 And Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 0 Then
                ObjDTP.ProcessDTP segment_OBX2(tempStr, rstExam2), get_OtherResultInfo(tempStr, 1), tempStr
                If ObjDTP.ErrorNum <> 0 Then
'                        rtbRcvDisplay.Text = rtbRcvDisplay.Text & ObjDTP.ErrorDesc
                End If
            End If
            If mySaveStatus = "ErrSave" Then
                myConnection.Execute "Insert Into LabUnprocessed (ResultData, InstrumentID, HostID) select '" & Replace(rstUnprocessed.Fields("ResultData").Value, "'", "''") & "','" & InstrumentID & "','" & WorkstationHostID & "'"
            End If
            myLocalConnection.Execute "Delete from labunprocessed where ResultID = " & rstUnprocessed.Fields("ResultID").Value & " and InstrumentID = '" & InstrumentID & "'"
            rstUnprocessed.MoveNext
            If Cancelled Then Exit Do
        Loop
    End If
Else
    If rstUnprocessed.RecordCount > 0 Then
        progress.Value = 1
        progress.Min = 1
        progress.Max = rstUnprocessed.RecordCount + 1
        rstUnprocessed.MoveFirst
        Do While Not rstUnprocessed.EOF
            DoEvents
            lblStatus.Caption = "Processing " & progress.Value & " of " & progress.Max - 1 & " record(s)..."
            tempStr = Replace(rstUnprocessed.Fields("resultdata").Value, "'", "''")
            arrOBX = Split(MsgDef.segment_OBX(tempStr), "<SP>")
            arrOBI = Split(MsgDef.segment_oBI(tempStr), vbCrLf)
            ctrOBX = UBound(arrOBX)
            ctrOBI = UBound(arrOBI)
            If ctrOBX = ctrOBI Then
                If ctrOBX >= 1 Then
                    pbSub.Visible = True
                    pbSub.Max = ctrOBX
                    pbSub.Min = 0
                    For ctr = 0 To ctrOBX
                        ResultOtherInfo = Split(arrOBI(ctr), "|")
                        If MsgDef.segment_oBI(tempStr) <> "ERRCONV" Then
'                            mySaveStatus = SaveResult2(arrOBX(ctr), rstUnprocessed("HostID").Value & "")
                        End If
                        If ctr > 0 Then pbSub.Value = ctr
                        If EnableDTP = 1 And Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 0 Then
                            ObjDTP.ProcessDTP arrOBX(ctr), ResultOtherInfo
                            If ObjDTP.ErrorNum <> 0 Then
                                'rtbRcvDisplay.Text = rtbRcvDisplay.Text & ObjDTP.ErrorDesc
                            End If
                        End If
                    Next ctr
                    pbSub.Visible = False
                Else
                    pbSub.Visible = False
                    ResultOtherInfo = Split(MsgDef.segment_oBI(tempStr), "|")
                    If MsgDef.segment_oBI(tempStr) <> "ERRCONV" Then
'                        mySaveStatus = SaveResult2(MsgDef.segment_OBX(tempStr), rstUnprocessed("HostID").Value & "")
                        If EnableDTP = 1 And Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 0 Then
                            ObjDTP.ProcessDTP MsgDef.segment_OBX(tempStr), MsgDef.segment_oBI(tempStr), tempStr
                            If ObjDTP.ErrorNum <> 0 Then
                                'rtbRcvDisplay.Text = rtbRcvDisplay.Text & ObjDTP.ErrorDesc
                            End If
                        End If
                    End If
                End If
            End If
            progress.Value = progress.Value + 1
            If mySaveStatus = "ErrSave" Then
                myConnection.Execute "Insert Into LabUnprocessed (ResultData, InstrumentID, HostID) select '" & Replace(rstUnprocessed.Fields("ResultData").Value, "'", "''") & "','" & InstrumentID & "','" & WorkstationHostID & "'"
                mySaveStatus = ""
                myLocalConnection.Execute "Delete from labunprocessed where ResultID = " & rstUnprocessed.Fields("ResultID").Value & " and InstrumentID = '" & InstrumentID & "'"
            ElseIf mySaveStatus = "ErrDeadlock" Then
                mySaveStatus = ""
            Else
                myLocalConnection.Execute "Delete from labunprocessed where ResultID = " & rstUnprocessed.Fields("ResultID").Value & " and InstrumentID = '" & InstrumentID & "'"
                mySaveStatus = ""
            End If
            rstUnprocessed.MoveNext
            If Cancelled Then Exit Do
        Loop
    End If
End If
Unload Me
End Sub

Private Sub cmdCancel_Click()
    Cancelled = True
End Sub

Private Sub Form_Activate()
If Not ProcData Is Nothing Then
    ProcData.StartProcess
End If
End Sub

Private Sub Form_Load()
setFormColors Me
Cancelled = False
lblStatus.Caption = "Searching..."
If SetPlugin Then
    With ProcData
        Set .Receiver = Me
        .ObjName = "ProcData"
        .SetConnection = myConnection
    End With
End If
End Sub

Private Sub Timer1_Timer()
If frmProcess.Visible Then
    Timer1.Enabled = False
    Me.MousePointer = 11
    processData
    Me.MousePointer = 0
End If
lblStatus.Caption = "Searching..."
End Sub

Private Function getSampleDetails(mSampleID As String, mSectionID As String) As String
Dim rstTemp As adodb.Recordset
Dim tempStr As String
Set rstTemp = myConnection.Execute("sp_getSampleDetails '" & mSampleID & "','" & mSectionID & "'")
If rstTemp.RecordCount > 0 Then
    tempStr = rstTemp.Fields("RVREQUESTID").Value & "^" & rstTemp.Fields("RVSTATUS").Value & "^" & rstTemp.Fields("SPECIMEN").Value & "^" & rstTemp.Fields("RVSAMPLEID").Value
Else
    tempStr = ""
End If
getSampleDetails = tempStr
End Function

Public Sub StartProcess()
    SendWSRequest "PROCESS|" & WorkStationName & "|ALL|" & SectionCode & "|" & InstrumentID & "|SEARCH|" & WorkstationHostID
    Me.Show 1
End Sub

Public Sub AddHost(mHost As String)
    If Me.Visible Then
        With msfgHosts
            .AddItem mHost
        End With
    End If
End Sub

Private Function SetPlugin() As Boolean
On Error GoTo errFound
    Set ProcData = CreateObject("PROC_iResult.ClassProcess")
errFound:
    If Err.Number = 429 Then
        lblStatus.Caption = "Unable to Initialize PROC_iResult.dll..."
        SetPlugin = False
    Else
        lblStatus.Caption = "PROC_iResult.dll Initialization OK..."
        SetPlugin = True
    End If
End Function

Public Sub ProcData_OnProcess(myMessage As String)
    lblStatus.Caption = "Process Start: " & Format(Now, "MM/dd/yyyy HH:mm:ss AMPM")
    lblStatus.Caption = myMessage
    lblStatus.Caption = "Process End: " & Format(Now, "MM/dd/yyyy HH:mm:ss AMPM")
End Sub

Public Sub ProcData_SendRefMsg(myMessage As String, myInstrumentID As String)

End Sub

Public Sub ProcData_OnFinish(done As Boolean)
    If done Then Unload Me
End Sub

