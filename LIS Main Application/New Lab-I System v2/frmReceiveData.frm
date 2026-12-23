VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmReceiveData 
   Appearance      =   0  'Flat
   BackColor       =   &H00404040&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Received Result Display Window"
   ClientHeight    =   4215
   ClientLeft      =   2220
   ClientTop       =   3645
   ClientWidth     =   4770
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4215
   ScaleWidth      =   4770
   ShowInTaskbar   =   0   'False
   Begin VB.Timer tmrVersion3 
      Interval        =   1000
      Left            =   1350
      Top             =   1470
   End
   Begin VB.Timer tmrStatus 
      Interval        =   1000
      Left            =   930
      Top             =   240
   End
   Begin VB.Timer tmrWorklist 
      Interval        =   5000
      Left            =   2370
      Top             =   240
   End
   Begin MSWinsockLib.Winsock wskMain 
      Index           =   0
      Left            =   960
      Top             =   780
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSWinsockLib.Winsock wskMain 
      Index           =   3
      Left            =   2370
      Top             =   780
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSWinsockLib.Winsock wskMain 
      Index           =   2
      Left            =   1890
      Top             =   780
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSWinsockLib.Winsock wskMain 
      Index           =   1
      Left            =   1410
      Top             =   780
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Timer tmrFileReader 
      Enabled         =   0   'False
      Index           =   3
      Interval        =   1000
      Left            =   900
      Top             =   2820
   End
   Begin VB.Timer tmrFileReader 
      Enabled         =   0   'False
      Index           =   2
      Interval        =   1000
      Left            =   900
      Top             =   2370
   End
   Begin VB.Timer tmrFileReader 
      Enabled         =   0   'False
      Index           =   1
      Interval        =   1000
      Left            =   900
      Top             =   1920
   End
   Begin VB.Timer tmrFileReader 
      Enabled         =   0   'False
      Index           =   0
      Interval        =   1000
      Left            =   900
      Top             =   1470
   End
   Begin VB.Timer tmHL7 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   2790
      Top             =   240
   End
   Begin VB.TextBox txtCommand 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Terminal"
         Size            =   6
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1080
      TabIndex        =   12
      Top             =   3450
      Visible         =   0   'False
      Width           =   3645
   End
   Begin VB.Timer tmrAutoPrint 
      Enabled         =   0   'False
      Left            =   1410
      Top             =   240
   End
   Begin VB.Timer tmrAck 
      Enabled         =   0   'False
      Left            =   1890
      Top             =   240
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Command4"
      Height          =   345
      Left            =   9120
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Command3"
      Height          =   345
      Left            =   7740
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   345
      Left            =   6360
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   345
      Left            =   4980
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.TextBox Text4 
      Appearance      =   0  'Flat
      Height          =   3495
      Left            =   9120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":0000
      Top             =   240
      Width           =   1305
   End
   Begin VB.TextBox Text3 
      Appearance      =   0  'Flat
      Height          =   3495
      Left            =   7740
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   4
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":010D
      Top             =   240
      Width           =   1305
   End
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      Height          =   3495
      Left            =   6360
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   3
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":0112
      Top             =   240
      Width           =   1305
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      Height          =   3495
      Left            =   4980
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   2
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":0147
      Top             =   240
      Width           =   1305
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   6150
      TabIndex        =   1
      Top             =   60
      Width           =   1695
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Receive Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   10
         Top             =   210
         Width           =   1290
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H00C0C0C0&
      Height          =   4095
      Index           =   0
      Left            =   4920
      TabIndex        =   0
      Top             =   120
      Width           =   4815
   End
   Begin MSCommLib.MSComm mscMain 
      Index           =   3
      Left            =   90
      Top             =   1950
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm mscMain 
      Index           =   2
      Left            =   90
      Top             =   1380
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm mscMain 
      Index           =   1
      Left            =   90
      Top             =   810
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm mscMain 
      Index           =   0
      Left            =   90
      Top             =   240
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin RichTextLib.RichTextBox rtbRcvDisplay 
      Height          =   3195
      Left            =   30
      TabIndex        =   11
      Top             =   150
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   5636
      _Version        =   393217
      BackColor       =   16777215
      Enabled         =   -1  'True
      HideSelection   =   0   'False
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      Appearance      =   0
      TextRTF         =   $"frmReceiveData.frx":0159
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Height          =   3795
      Left            =   30
      ScaleHeight     =   3735
      ScaleWidth      =   4635
      TabIndex        =   15
      Top             =   30
      Visible         =   0   'False
      Width           =   4695
   End
   Begin VB.PictureBox picImage 
      Height          =   3135
      Left            =   120
      ScaleHeight     =   3075
      ScaleWidth      =   4395
      TabIndex        =   16
      Top             =   60
      Visible         =   0   'False
      Width           =   4455
      Begin VB.Image imgInstrument 
         Height          =   1065
         Index           =   3
         Left            =   3090
         Stretch         =   -1  'True
         Top             =   210
         Width           =   1095
      End
      Begin VB.Image imgInstrument 
         Height          =   1065
         Index           =   2
         Left            =   2100
         Stretch         =   -1  'True
         Top             =   1470
         Width           =   1095
      End
      Begin VB.Image imgInstrument 
         Height          =   1065
         Index           =   1
         Left            =   1590
         Stretch         =   -1  'True
         Top             =   30
         Width           =   1095
      End
      Begin VB.Image imgInstrument 
         Height          =   1815
         Index           =   0
         Left            =   60
         Stretch         =   -1  'True
         Top             =   90
         Width           =   1995
      End
   End
   Begin VB.Label lblConsole 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Command:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   225
      Left            =   30
      TabIndex        =   14
      Top             =   3450
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lblStatus 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00404040&
      BackStyle       =   0  'Transparent
      Caption         =   "Data Cable not Connected or DMS not Ready..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   210
      Left            =   30
      TabIndex        =   13
      Top             =   3900
      Width           =   3825
   End
End
Attribute VB_Name = "frmReceiveData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public AutoUnload As Boolean
Private Message(0 To 3) As String
Private TMessage(0 To 3) As String
Private AllMessage(0 To 3) As String
Private TotalMsgCount(0 To 3) As Integer
Private MsgCount(0 To 3) As Integer
Private ResultOtherInfo() As String
Private eConnection As New adodb.Connection
Private rstExam2(0 To 3) As New adodb.Recordset
Private lastError(0 To 3) As String
Private HasHeader(0 To 3) As Boolean
Private LastMessage(0 To 3) As String
Private WaitCheckSum(0 To 3) As Boolean
Private AckStr(0 To 3) As String
Private ProcessNow(0 To 3) As Boolean
Private PluginVersion(0 To 3) As String

Private waitEot(0 To 3) As Boolean
Private WaitAck(0 To 3) As Boolean
Private waitSoh(0 To 3) As Boolean
Private WaitEnq(0 To 3) As Boolean
Private Acked(0 To 3) As Boolean
Private ReceiveMode(0 To 3) As Boolean
Private SendMode(0 To 3) As Boolean
Private CurrBatchCounter(0 To 3) As Integer
Private BatchCounter(0 To 3) As Integer
Private RequestSent(0 To 3) As Boolean
Private WLTimer(0 To 3) As Integer
Private QueryMode(0 To 3) As Boolean
Private Nacked(0 To 3) As Boolean
Private Syned(0 To 3) As Boolean
Private ProcessRequest(0 To 3) As Boolean

Private mRequestData(0 To 3) As String
Private ProcessedResult(0 To 3) As Boolean
Private WaitBlockCount(0 To 3) As Boolean
Private ctrMsg(0 To 3) As Integer

Private arrMsg() As String

Private arrMsg0() As String
Private arrMsg1() As String
Private arrMsg2() As String
Private arrMsg3() As String


Private ArrBatchRequest() As String
Private StrHostQuery(0 To 3) As String
Private WaitReqStatus(0 To 3) As Boolean

Private InstID(0 To 3) As String
Private HostIDArr(0 To 3) As String

Private myQueryRequests(0 To 3) As String
Private DebugModeVal(0 To 3) As Boolean
Private msgIsQry(0 To 3) As Boolean
Private blnLogTrans As Boolean

Private Const mSOH  As Integer = 1
Private Const mSTX  As Integer = 2
Private Const mETX  As Integer = 3
Private Const mEOT  As Integer = 4
Private Const mENQ  As Integer = 5
Private Const mACK  As Integer = 6
Private Const mNAK  As Integer = 21
Private Const mSYN  As Integer = 22

Private cSOH(0 To 3)  As String
Private cSTX(0 To 3)  As String
Private cETX(0 To 3)  As String
Private cEOT(0 To 3)  As String
Private cENQ(0 To 3)  As String
Private cACK(0 To 3)  As String
Private cNAK(0 To 3)  As String
Private cSYN(0 To 3)  As String

Private MessageDef(0 To 3) As Object

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private SolicitedError As String
Private ReceiveLog(0 To 3) As String
Private blnConnected(0 To 3) As Boolean

Public Sub showConsole()
    If txtCommand.Visible = False Then
        rtbRcvDisplay.Height = Me.ScaleHeight - (Me.fraTitle.Height + 800)
        txtCommand.Top = rtbRcvDisplay.Height + 200
        lblConsole.Top = rtbRcvDisplay.Height + 200
        lblConsole.Visible = True
        txtCommand.Visible = True
        txtCommand.SetFocus
    Else
        rtbRcvDisplay.Height = Me.ScaleHeight - (Me.fraTitle.Height + 400)
        lblConsole.Visible = False
        txtCommand.Visible = False
        rtbRcvDisplay.SetFocus
    End If
    txtCommand.Text = ""
End Sub

Private Sub Command1_Click()
HandleInput Text1.Text, 0
End Sub

Private Sub Command2_Click()
HandleInput Text2.Text, 0
End Sub

Private Sub Command3_Click()
HandleInput Text3.Text, 0
End Sub

Private Sub Command4_Click()
HandleInput Text4.Text, 0
End Sub

Private Sub Form_Activate()
setFormColors Me
    If mdiMain.mnuSearch.Checked Then
        Me.Height = mdiMain.ScaleHeight - frmSearch.Height
        Me.Top = frmSearch.Height
        Me.Left = 1
    Else
        Me.Height = mdiMain.ScaleHeight
        Me.Top = 1
        Me.Left = 1
    End If
End Sub
'Private Sub Form_Load()
'    Dim ctr As Integer
'    Dim comCount As Integer
'
'    mdiMain.mnuConnect.Enabled = False
'    mdiMain.mnuDisconnect.Enabled = True
'    mdiMain.mnuLabExam.Enabled = False
'    AutoUnload = False
'    isConnected = True
'    lblStatus.Caption = "Data Cable not Connected or DMS not Ready..."
'    lblTitle.Caption = "Receive Data - [Disconnected]"
'    OpenLocalConnection
'    InitPlugins
'    lblStatus.Caption = ""
'
'    ' >>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'    ' INITIALIZE portResetNeeded() AND comSettings()
'    comCount = 4   ' because you have ctr = 0 to 3
'
'    ReDim portResetNeeded(comCount - 1)
'    ReDim comSettings(comCount - 1)
'
'    ' Load each port’s communication settings
'    For ctr = 0 To comCount - 1
'        comSettings(ctr) = GetSetting("ComSet", "Control " & (ctr + 1), "Settings", "9600,N,8,1")
'        portResetNeeded(ctr) = False
'    Next ctr
'    ' <<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
'
'    If isDBconnected Then
'        For ctr = 0 To 3
'            QueryMode(ctr) = False
'            If Not MessageDef(ctr) Is Nothing Then
'                InstID(ctr) = MessageDef(ctr).InstrumentID
'                QueryMode(ctr) = MessageDef(ctr).QueryMode
'            End If
'
'            If DBServerType = "LOCAL DATABASE" Then
'                Set rstExam2(ctr) = eConnection.Execute("select * from tbcolabexam where Active = True and InstrumentID = '" & InstID(ctr) & "' and HisExamCode <> '0' and HisResultCode <> '0'")
'            ElseIf DBServerType = "MYSQL SERVER" Then
'                Set rstExam2(ctr) = myConnection.Execute("select * from tbcolabexam where Active = '1' and InstrumentID = '" & InstID(ctr) & "' and HisExamCode <> '0' and HisResultCode <> '0'")
'            End If
'        Next ctr
'    End If
'
'    checkComStatus
'    SetComm
'    ProcessRerun 0
'
'    If Val(GetSetting("ComSet", "Settings", "LogTrans", "0")) = 1 Then blnLogTrans = True
'
'    For ctr = 0 To 3
'        If Not MessageDef(ctr) Is Nothing Then
'            SetConstant ctr
'            HasHeader(ctr) = False
'            ProcessNow(ctr) = False
'            WaitCheckSum(ctr) = False
'            waitEot(ctr) = False
'            WaitAck(ctr) = False
'            waitSoh(ctr) = False
'            WaitEnq(ctr) = False
'            Acked(ctr) = False
'            ReceiveMode(ctr) = False
'            SendMode(ctr) = False
'            ArrayMessage_Set ctr, "|||", "|"
'            CurrBatchCounter(ctr) = 0
'            BatchCounter(ctr) = 0
'            RequestSent(ctr) = False
'            WLTimer(ctr) = 0
'            Nacked(ctr) = False
'            Syned(ctr) = False
'            ProcessRequest(0) = False
'            AckStr(ctr) = ""
'            mRequestData(ctr) = ""
'            Message(ctr) = ""
'            MsgCount(ctr) = 0
'            TotalMsgCount(ctr) = 0
'            myQueryRequests(ctr) = ""
'            WaitReqStatus(ctr) = False
'            DebugModeVal(ctr) = False
'            HostIDArr(ctr) = GetSetting("ComSet", "Control " & ctr + 1, "HostID", WorkstationHostID)
'
'            If MessageDef(ctr).MessageFormat = "ADVIA" Then
'                If QueryMode(ctr) = "1" Then
'                    tmrWorklist.Enabled = False
'                End If
'                SendtoCom 2, MessageDef(ctr).AdviaMessage(1), ctr
'                WaitAck(ctr) = True
'                SendMode(ctr) = False
'                ReceiveMode(ctr) = False
'            End If
'
'            blnConnected(ctr) = False
'        End If
'    Next ctr
'
'    SolicitedError = ""
'    tmrVersion3.Enabled = True
'
'End Sub


Private Sub Form_Load()
Dim ctr As Integer
'On Error GoTo errFound
    mdiMain.mnuConnect.Enabled = False
    mdiMain.mnuDisconnect.Enabled = True
    mdiMain.mnuLabExam.Enabled = False
    AutoUnload = False
    isConnected = True
    lblStatus.Caption = "Data Cable not Connected or DMS not Ready..."
    lblTitle.Caption = "Receive Data - [Disconnected]"
    OpenLocalConnection
    InitPlugins
    lblStatus.Caption = ""
    If isDBconnected Then
        For ctr = 0 To 3
            QueryMode(ctr) = False
            If Not MessageDef(ctr) Is Nothing Then
                InstID(ctr) = MessageDef(ctr).InstrumentID
                QueryMode(ctr) = MessageDef(ctr).QueryMode
                If Val(Mid(PluginVersion(ctr), 1, InStr(1, PluginVersion(ctr), ".") - 1)) = 3 Then
'                    cSOH(ctr) = Chr(mSOH)
'                    cSTX(ctr) = Chr(mSTX)
'                    cETX(ctr) = Chr(mETX)
'                    cEOT(ctr) = Chr(mEOT)
'                    cENQ(ctr) = Chr(mENQ)
'                    cACK(ctr) = Chr(mACK)
'                    cNAK(ctr) = Chr(mNAK)
'                    cSYN(ctr) = Chr(mSYN)
                End If
'                imgInstrument(ctr).Picture = MessageDef(ctr).InstrumentImage
            End If
            If DBServerType = "LOCAL DATABASE" Then
                Set rstExam2(ctr) = eConnection.Execute("select * from tbcolabexam where Active = True and InstrumentID = '" & InstID(ctr) & "' and HisExamCode <> '0' and HisResultCode <> '0'")
            ElseIf DBServerType = "MYSQL SERVER" Then
                Set rstExam2(ctr) = myConnection.Execute("select * from tbcolabexam where Active = '1' and InstrumentID = '" & InstID(ctr) & "' and HisExamCode <> '0' and HisResultCode <> '0'")
            End If
        Next ctr
    End If
    checkComStatus
    SetComm
    ProcessRerun 0
    If Val(GetSetting("ComSet", "Settings", "LogTrans", "0")) = 1 Then blnLogTrans = True
    For ctr = 0 To 3
        If Not MessageDef(ctr) Is Nothing Then
            SetConstant ctr
            HasHeader(ctr) = False
            ProcessNow(ctr) = False
            WaitCheckSum(ctr) = False
            waitEot(ctr) = False
            WaitAck(ctr) = False
            waitSoh(ctr) = False
            WaitEnq(ctr) = False
            Acked(ctr) = False
            ReceiveMode(ctr) = False
            SendMode(ctr) = False
            ArrayMessage_Set ctr, "|||", "|"
            'arrMsg = Split("|||", "|")
            CurrBatchCounter(ctr) = 0
            BatchCounter(ctr) = 0
            RequestSent(ctr) = False
            WLTimer(ctr) = 0
            Nacked(ctr) = False
            Syned(ctr) = False
            ProcessRequest(0) = False
            AckStr(ctr) = ""
            mRequestData(ctr) = ""
            Message(ctr) = ""
            MsgCount(ctr) = 0
            TotalMsgCount(ctr) = 0
            myQueryRequests(ctr) = ""
            WaitReqStatus(ctr) = False
            DebugModeVal(ctr) = False
            HostIDArr(ctr) = GetSetting("ComSet", "Control " & ctr + 1, "HostID", WorkstationHostID)
            If MessageDef(ctr).MessageFormat = "ADVIA" Then
                If QueryMode(ctr) = "1" Then
                    tmrWorklist.Enabled = False
                End If
                SendtoCom 2, MessageDef(ctr).AdviaMessage(1), ctr
                WaitAck(ctr) = True
                SendMode(ctr) = False
                ReceiveMode(ctr) = False
'                If blnLogTrans Then
'                    LogComTrans "<LMS> " & MessageDef(ctr).AdviaMessage(1), ctr
'                End If
            End If
            blnConnected(ctr) = False
        End If
    Next ctr
    SolicitedError = ""
    tmrVersion3.Enabled = True
errFound:
    Select Case Err.Number
        Case 0
        Case 438
'            Err.Clear
'            Resume Next
    End Select
End Sub

Private Sub Form_Resize()
On Error Resume Next
    Me.Left = 1
    Me.fraBody(0).Height = Me.ScaleHeight - Me.fraTitle.Height + 160
    lblStatus.Top = fraBody(0).Height - 300
    If txtCommand.Visible = True Then
        rtbRcvDisplay.Height = Me.ScaleHeight - (Me.fraTitle.Height + 800)
        txtCommand.Top = rtbRcvDisplay.Height + 200
        lblConsole.Top = rtbRcvDisplay.Height + 200
    Else
        rtbRcvDisplay.Height = Me.ScaleHeight - (Me.fraTitle.Height + 400)
    End If
'    picImage.Visible = True
    picImage.Top = 0
    picImage.Left = 0
    picImage.Width = Me.ScaleWidth
    picImage.Height = Me.ScaleHeight
End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim ctr As Integer
If AutoUnload = False Then
    If mdiMain.mnuSearch.Checked Then
        Me.Height = mdiMain.ScaleHeight / 2
        Me.Top = mdiMain.ScaleHeight / 2
        Me.Left = 1
    Else
        Me.Height = mdiMain.ScaleHeight
        Me.Top = 0
        Me.Left = 1
    End If
    If MsgBox("Are you sure you want to disconnect the host computer?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
        If AutoUnload = False Then
            If Val(GetSetting("ComSet", "Control 1", "Enabled", "0")) = 1 And mscMain(0).PortOpen Then mscMain(0).PortOpen = False
            If Val(GetSetting("ComSet", "Control 2", "Enabled", "0")) = 1 And mscMain(1).PortOpen Then mscMain(1).PortOpen = False
            If Val(GetSetting("ComSet", "Control 3", "Enabled", "0")) = 1 And mscMain(2).PortOpen Then mscMain(2).PortOpen = False
            If Val(GetSetting("ComSet", "Control 4", "Enabled", "0")) = 1 And mscMain(3).PortOpen Then mscMain(3).PortOpen = False
        End If
        isConnected = False
        If mdiMain.mnuSearch.Checked Then
            frmSearch.Top = 1
            frmSearch.Height = mdiMain.ScaleHeight  'mdiMain.Height - 800
        End If
        Set eConnection = Nothing
        For ctr = 0 To 3
            Set rstExam2(ctr) = Nothing
        Next ctr
        
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        mdiMain.mnuLabExam.Enabled = True
        If isConnected = False Then setButtons 1, 0, 1, 1, 1
    Else
        If mdiMain.mnuSearch.Checked Then frmSearch.Show
'        If isResultVisible Then frmSearchResult.Show
        Cancel = 1
    End If
Else
    isConnected = False
End If
End Sub

Private Sub SetComm()
Dim ctr As Integer
Dim tempStr As String
Dim tempStr2 As String
On Error GoTo errFound
For ctr = 1 To 4
    Select Case GetSetting("ComSet", "Control " & ctr, "TransMode", "DISABLED")
        Case "SERIAL"
            tempStr2 = "Control " & ctr
            If Len(Trim(GetSetting("ComSet", tempStr2, "ComPort", "COM1"))) > 0 Then
                mscMain(ctr - 1).CommPort = Replace(GetSetting("ComSet", tempStr2, "ComPort", "COM1"), "COM", "")
                tempStr = Trim(GetSetting("ComSet", tempStr2, "BaudRate", "9600")) & "," & Trim(Mid(GetSetting("ComSet", tempStr2, "Parity", "NONE"), 1, 1)) & "," & Trim(GetSetting("ComSet", tempStr2, "DataBits", "8")) & "," & Trim(GetSetting("ComSet", tempStr2, "StopBits", "1"))
                mscMain(ctr - 1).Settings = tempStr
                mscMain(ctr - 1).Handshaking = Val(Mid(GetSetting("ComSet", tempStr2, "HandShake", "0-ComNone"), 1, 1))
                
            
                
                mscMain(ctr - 1).InBufferSize = Val(GetSetting("ComSet", tempStr2, "InbufferSize", "1024"))
                
                mscMain(ctr - 1).OutBufferSize = Val(GetSetting("ComSet", tempStr2, "OutbufferSize", "512"))
                
                mscMain(ctr - 1).RThreshold = Val(GetSetting("ComSet", tempStr2, "RTresHold", "1"))
                mscMain(ctr - 1).SThreshold = Val(GetSetting("ComSet", tempStr2, "STresHold", "1"))
                mscMain(ctr - 1).InputLen = Val(GetSetting("ComSet", tempStr2, "InputLen", "1"))
                mscMain(ctr - 1).ParityReplace = GetSetting("ComSet", tempStr2, "ParityReplace", "?")
                mscMain(ctr - 1).EOFEnable = Val(GetSetting("ComSet", tempStr2, "EOFEnable", "0"))
                mscMain(ctr - 1).NullDiscard = Val(GetSetting("ComSet", tempStr2, "NullDiscard", "1"))
                mscMain(ctr - 1).RTSEnable = Val(GetSetting("ComSet", tempStr2, "RTSEnable", "1"))
                mscMain(ctr - 1).DTREnable = Val(GetSetting("ComSet", tempStr2, "DTREnable", "1"))
                
                If Val(GetSetting("ComSet", tempStr2, "Enabled", "0")) = 1 Then
                    mscMain(ctr - 1).PortOpen = True
                End If
            End If
            tmrFileReader(ctr - 1).Enabled = False
        Case "FILE READER"
            tmrFileReader(ctr - 1).Enabled = True
            tmrFileReader(ctr - 1).Interval = 1000 * Val(GetSetting("ComSet", "Control " & ctr, "FileReaderInt", "30"))
        Case "TCP/IP"
            tempStr2 = "Control " & ctr
            If GetSetting("ComSet", tempStr2, "TCPIPMODE", "SERVER") = "SERVER" Then
                'wskMain(ctr - 1).Bind GetSetting("ComSet", cboControl.Text, "TCPPORT", "1008"), GetSetting("ComSet", cboControl.Text, "TCPSERVERIP", "127.0.0.1")
                'wskMain(ctr - 1).LocalIP = GetSetting("ComSet", tempStr2, "TCPSERVERIP", "127.0.0.1")
                wskMain(ctr - 1).Protocol = sckTCPProtocol
                wskMain(ctr - 1).LocalPort = GetSetting("ComSet", tempStr2, "TCPPORT", "1008")
                wskMain(ctr - 1).Listen
            Else
'                wskMain(ctr - 1).RemoteHostIP = GetSetting("ComSet", tempStr2, "TCPCLIENTIP", "")
                'wskMain(ctr - 1).RemotePort = GetSetting("ComSet", tempStr2, "TCPPORT", "")
                wskMain(ctr - 1).Connect GetSetting("ComSet", tempStr2, "TCPCLIENTIP", ""), GetSetting("ComSet", tempStr2, "TCPPORT", "")
            End If
        Case "DISABLED"
            tmrFileReader(ctr - 1).Enabled = False
    End Select
Next ctr
    If mdiMain.mnuSearch.Checked Then
        Me.Height = mdiMain.ScaleHeight / 2
        frmSearch.Top = Me.Height
        frmSearch.Height = mdiMain.ScaleHeight / 2 '- frmReceiveData.Height  'mdiMain.Height - 800 - frmReceiveData.Height
    End If
errFound:
    If Err.Number = 8005 Then
        'MsgBox "Another program is using the selected Telephony device." & vbCrLf & "Try again after the other program completes.", vbInformation + vbOKOnly, App.ProductName
        ReturnValue = "[" & tempStr2 & "]-" & GetSetting("ComSet", tempStr2, "ComPort", "COM1") & ": Another program is using the selected Telephony device." & vbCrLf & "Try again after the other program completes."
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        isConnected = False
        Unload Me
    ElseIf Err.Number = 8002 Then
        'MsgBox "Invalid Port Number." & vbCrLf & "Please Check the port number.", vbInformation + vbOKOnly, App.ProductName
        ReturnValue = "Invalid Port Number: [" & tempStr2 & "]-" & GetSetting("ComSet", tempStr2, "ComPort", "COM1") & vbCrLf & "Please Check the port number."
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        isConnected = False
        Resume Next
        Unload Me
    ElseIf Err.Number = 10048 Then
        ReturnValue = "Address in use"
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        isConnected = False
        Resume Next
        Err.Clear
        'Unload Me
    ElseIf Err.Number = 0 Then
        displayresults "~*~ Connected at " & Now & "~*~"
        isConnected = True
        'DisplayResults "COMMUNICATION CONNECTION: OK"
        If isDBconnected = False Then
            displayresults "DATABASE ERRROR: NO SERVER CONNECTION"
        End If
    Else
        'MsgBox Err.Number & ": " & Err.Description, vbExclamation + vbOKOnly, App.ProductName
        ReturnValue = Err.Number & ": " & Err.Description
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        isConnected = False
        Unload Me
    End If
End Sub

Private Sub InitPlugins()
Dim ctr As Integer
Dim tempStr As String, tempStr2 As String
For ctr = 1 To 4
    tempStr2 = "Control " & ctr
    If GetSetting("ComSet", "Control " & ctr, "TransMode", "SERIAL") <> "DISABLED" And Len(Trim(GetSetting("ComSet", tempStr2, "Plug-Ins", ""))) > 0 Then
        tempStr = Format(Trim(GetSetting("ComSet", tempStr2, "Plug-Ins", "")), ">")
        tempStr = Replace(tempStr, ".DLL", "")
        Set MessageDef(ctr - 1) = CreateObject(tempStr & ".MessageDef")
        PluginVersion(ctr - 1) = MessageDef(ctr - 1).Version
        If Left(PluginVersion(ctr - 1), 1) = 3 Then
            Set MessageDef(ctr - 1).Receiver = Me
            MessageDef(ctr - 1).ObjName = "MessageDef"
        End If
    Else
        PluginVersion(ctr - 1) = "0.0.0"
    End If
Next ctr
End Sub

Private Sub lblTitle_Change()
    Me.Caption = lblTitle.Caption
End Sub


Private Sub mscMain_OnComm(Index As Integer)
    Static InBuff(0 To 4) As String
    Dim tempData As String

    Select Case mscMain(Index).CommEvent
        Case comEvReceive
            InBuff(Index) = mscMain(Index).Input
            ReceiveData Index, InBuff(Index), False
        Case comEventRxOver
            ' Accumulate overflow data but do not cut it off
            tempData = mscMain(Index).Input
            InBuff(Index) = InBuff(Index) & tempData
'            lblStatus.Caption = "C" & Index + 1 & ": Receive buffer overflow. Data accumulated."
'            displayresults lblStatus.Caption

        Case comEvDSR, comEvCD, comEvCTS, comEventBreak
            checkComStatus

        Case comEventCDTO
            lblStatus.Caption = "CD (RLSD) Timeout."
            displayresults lblStatus.Caption

        Case comEventCTSTO
            lblStatus.Caption = "CTS Timeout."
            displayresults lblStatus.Caption

        Case comEventDSRTO
            lblStatus.Caption = "DSR Timeout."
            displayresults lblStatus.Caption

        Case comEventFrame
            If lastError(Index) <> "Framing Error." Then
                lblStatus.Caption = "C" & Index + 1 & ": Framing Error."
                lastError(Index) = lblStatus.Caption
            End If
            displayresults lblStatus.Caption

        Case comEventRxParity
            lblStatus.Caption = "Parity Error."
            displayresults lblStatus.Caption

        Case comEventTxFull
            lblStatus.Caption = "Transmit buffer full."
            displayresults lblStatus.Caption

        Case comEventDCB
            lblStatus.Caption = "Unexpected error retrieving DCB"
            displayresults lblStatus.Caption

        Case comEvSend
            lblStatus.Caption = "Acknowledged..."
        Case Else
            lblStatus.Caption = "Unknown Event: " & mscMain(Index).CommEvent
            displayresults lblStatus.Caption
    End Select
End Sub



'Private Sub mscMain_OnComm(Index As Integer)
'Dim InBuff(0 To 4) As String
'Dim rstTemp As adodb.Recordset
'Dim dateStart(0 To 4) As Date
'Dim tempStr As String
'Dim tempStr2 As String
'    Select Case mscMain(Index).CommEvent
'        Case comEvDSR, comEvCD, comEvCTS, comEventBreak
'            checkComStatus
'        Case comEventCDTO
'            lblStatus.Caption = "CD (RLSD) Timeout."
'            displayresults lblStatus.Caption
'        Case comEventCTSTO
'            lblStatus.Caption = "CTS Timeout."
'            displayresults lblStatus.Caption
'        Case comEventDSRTO
'            lblStatus.Caption = "DSR Timeout."
'            displayresults lblStatus.Caption
'        Case comEventFrame
'            If lastError(Index) <> "Framing Error." Then
'                lblStatus.Caption = "C" & Index + 1 & ": Framing Error."
'            End If
'            displayresults lblStatus.Caption
'        Case comEventOverrun
'            lblStatus.Caption = "Data Lost."
'            displayresults lblStatus.Caption
'        Case comEventRxOver
'            If lastError(Index) <> "Receive buffer overflow." Then
'                lblStatus.Caption = "C" & Index + 1 & ": Receive buffer overflow."
'            End If
'            lastError(Index) = lblStatus.Caption
'            InBuff(Index) = InBuff(Index) + mscMain(Index).Input
'            mscMain(Index).PortOpen = False
'            mscMain(Index).PortOpen = True
'            mscMain(Index).RTSEnable = True
'            mscMain(Index).DTREnable = True
'            displayresults lblStatus.Caption
'        Case comEventRxParity
'            lblStatus.Caption = "Parity Error."
'            displayresults lblStatus.Caption
'        Case comEventTxFull
'            lblStatus.Caption = "Transmit buffer full."
'            displayresults lblStatus.Caption
'        Case comEventDCB
'            lblStatus.Caption = "Unexpected error retrieving DCB"
'            displayresults lblStatus.Caption
'        Case comEvReceive
'            InBuff(Index) = mscMain(Index).Input
'            ReceiveData Index, InBuff(Index), False
'        Case comEvSend
'            lblStatus.Caption = "Acknowleged..."
'        Case Else
'            lblStatus.Caption = "Unknown Event: " & mscMain(Index).CommEvent
'            displayresults lblStatus.Caption
'    End Select
'End Sub



'Private Sub mscMain_OnComm(Index As Integer)
'    Static InBuff(0 To 4) As String
'    Dim tempData As String
'    Dim STX As String, ETX As String
'    Dim startPos As Long, endPos As Long
'    Dim patientData As String
'
'    STX = Chr(2)
'    ETX = Chr(3)
'
'    Select Case mscMain(Index).CommEvent
'        Case comEvReceive, comEventRxOver
'            ' Append received data
'            tempData = mscMain(Index).Input
'            InBuff(Index) = InBuff(Index) & tempData
'
'            ' Look for the first complete message
'            startPos = InStr(InBuff(Index), STX)
'            endPos = InStr(InBuff(Index), ETX)
'
'            If startPos > 0 And endPos > startPos Then
'                ' Extract only the first complete message
'                patientData = Mid(InBuff(Index), startPos + 1, endPos - startPos - 1)
'
'                ' Send to your processing routine
'                ReceiveData Index, patientData, True  ' True = complete patient
'
'                ' Remove only the first processed message from buffer
'                InBuff(Index) = Mid(InBuff(Index), endPos + 1)
'            End If
'    End Select
'End Sub

'Private Sub mscMain_OnComm(Index As Integer)
'    Dim rstTemp As adodb.Recordset
'    Static InBuff(0 To 4) As String   'Use Static to persist across events
'    Dim tempData As String
'
'    Select Case mscMain(Index).CommEvent
'        Case comEvDSR, comEvCD, comEvCTS, comEventBreak
'            checkComStatus
'        Case comEventCDTO
'            lblStatus.Caption = "CD (RLSD) Timeout."
'            displayresults lblStatus.Caption
'        Case comEventCTSTO
'            lblStatus.Caption = "CTS Timeout."
'            displayresults lblStatus.Caption
'        Case comEventDSRTO
'            lblStatus.Caption = "DSR Timeout."
'            displayresults lblStatus.Caption
'        Case comEventFrame
'            If lastError(Index) <> "Framing Error." Then
'                lblStatus.Caption = "C" & Index + 1 & ": Framing Error."
'                lastError(Index) = lblStatus.Caption
'            End If
'            displayresults lblStatus.Caption
'        Case comEventOverrun
'            lblStatus.Caption = "Data Lost."
'            displayresults lblStatus.Caption
'        Case comEventRxOver
'            ' Receive buffer overflow, accumulate what we can
'            tempData = mscMain(Index).Input
'            InBuff(Index) = InBuff(Index) & tempData
'            lblStatus.Caption = "C" & Index + 1 & ": Receive buffer overflow. Data accumulated."
'            displayresults lblStatus.Caption
'
'        Case comEventRxParity
'            lblStatus.Caption = "Parity Error."
'            displayresults lblStatus.Caption
'        Case comEventTxFull
'            lblStatus.Caption = "Transmit buffer full."
'            displayresults lblStatus.Caption
'        Case comEventDCB
'            lblStatus.Caption = "Unexpected error retrieving DCB"
'            displayresults lblStatus.Caption
'        Case comEvReceive
'            ' Append received data to buffer
'            tempData = mscMain(Index).Input
'            displayresults tempData
'            InBuff(Index) = InBuff(Index) & tempData
'
'            ' Call your processing routine with accumulated data
'            ReceiveData Index, InBuff(Index), False
'
'            ' Optionally clear buffer if processed
'            InBuff(Index) = ""
'
'        Case comEvSend
'            lblStatus.Caption = "Acknowledged..."
'        Case Else
'            lblStatus.Caption = "Unknown Event: " & mscMain(Index).CommEvent
'            displayresults lblStatus.Caption
'    End Select
'End Sub


Private Sub HandleInput(mess As String, portIndex As Integer, Optional isTCP As Boolean = False)
Dim numstart(0 To 3) As Integer
Dim numend(0 To 3) As Integer
Dim dateStart(0 To 3) As Date
Dim tempStr As String
Dim ctr As Integer
Dim ProcedureName As String
On Error GoTo errFound
ProcedureName = ""
Message(portIndex) = Message(portIndex) & mess

If InStr(1, Message(portIndex), Chr(2)) > 0 Then
    lblStatus.Caption = "Receiving Data..."
    If MessageDef(portIndex).MessageFormat = "ASTM1394" Then SendtoCom 2, cACK(portIndex), portIndex, isTCP 'sendAck portIndex
    If InStr(1, Message(portIndex), Chr(3)) > 0 Or InStr(1, Message(portIndex), Chr(23)) > 0 Then
        Select Case MessageDef(portIndex).MessageFormat
            Case "STKS"
                If InStr(1, Message(portIndex), Chr(2) & "01") > 0 Then
                    TMessage(portIndex) = PartMessage(Message(portIndex))
                    TotalMsgCount(portIndex) = Val(Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(2) & "01") - 2, 2))
                    MsgCount(portIndex) = 1
                    AllMessage(portIndex) = TMessage(portIndex)
                    Message(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(3)) + 1)
                    If blnLogTrans Then
                        LogComTrans "<DMS> " & Message(portIndex), portIndex
                    End If
                Else
                    If MsgCount(portIndex) > 0 Then
                        MsgCount(portIndex) = Val(Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(2)) + 1, 2))
                        TMessage(portIndex) = PartMessage(Message(portIndex))
                        rtbRcvDisplay.SelStart = Len(rtbRcvDisplay.Text)
                        AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                        If TotalMsgCount(portIndex) = MsgCount(portIndex) Then
                            processData AllMessage(portIndex), portIndex
                            AllMessage(portIndex) = ""
                            TMessage(portIndex) = ""
                            MsgCount(portIndex) = 1
                            TotalMsgCount(portIndex) = 1
                            lblStatus.Caption = "Ready to receive data..."
                            ProcessedResult(portIndex) = True
                        End If
                        Message(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(3)) + 1)
                        If blnLogTrans Then
                            LogComTrans "<DMS> " & Message(portIndex), portIndex
                        End If
                    End If
                End If
            Case "LH750"
                If InStr(1, Message(portIndex), Chr(2) & "01") > 0 Then
                    TMessage(portIndex) = PartMessage(Message(portIndex))
                    TotalMsgCount(portIndex) = Val(Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(2) & "01") - 2, 2))
                    MsgCount(portIndex) = 1
                    AllMessage(portIndex) = TMessage(portIndex)
                    Message(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(3)) + 1)
                Else
                    If MsgCount(portIndex) > 0 Then
                        MsgCount(portIndex) = Val(Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(2)) + 1, 2))
                        TMessage(portIndex) = PartMessage(Message(portIndex))
                        rtbRcvDisplay.SelStart = Len(rtbRcvDisplay.Text)
                        AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                        If TotalMsgCount(portIndex) = MsgCount(portIndex) Then
                            processData AllMessage(portIndex), portIndex
                            AllMessage(portIndex) = ""
                            TMessage(portIndex) = ""
                            MsgCount(portIndex) = 1
                            TotalMsgCount(portIndex) = 1
                            lblStatus.Caption = "Ready to receive data..."
                            ProcessedResult(portIndex) = True
                        End If
                        Message(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), Chr(3)) + 1)
                    End If
                End If
            Case "ASTM" 'HandleInput
                'UPDATE
                If QueryMode(portIndex) Then
                    If InStr(1, mess, Chr(10)) > 0 Then
                        TMessage(portIndex) = Message(portIndex)
                        AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                        If blnLogTrans Then
                            LogComTrans "<DMS> " & Message(portIndex), portIndex
                        End If
                        SendtoCom 2, cACK(portIndex), portIndex, isTCP
                        If getASTMmsgType(Message(portIndex)) = "Q" Then
                            msgIsQry(portIndex) = True
                        ElseIf getASTMmsgType(Message(portIndex)) = "L" Then
                            If Not msgIsQry(portIndex) Then
                                processData AllMessage(portIndex), portIndex
                                AllMessage(portIndex) = ""
                            End If
                        End If
                        TMessage(portIndex) = ""
                        Message(portIndex) = ""
                    End If
                Else
                    If InStr(Len(Message(portIndex)) - 1, Message(portIndex), vbLf) > 0 Then
                        If getASTMmsgType(Message(portIndex)) = "H" Then
                            If Len(Trim(AllMessage(portIndex))) = 0 Then
                                TMessage(portIndex) = ""
                                AllMessage(portIndex) = Message(portIndex)
                                Message(portIndex) = ""
                                SendtoCom 2, cACK(portIndex), portIndex, isTCP
                            Else
                                TMessage(portIndex) = Message(portIndex)
                                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                                processData AllMessage(portIndex), portIndex
                                AllMessage(portIndex) = ""
                                TMessage(portIndex) = ""
                                Message(portIndex) = ""
                                SendtoCom 2, cACK(portIndex), portIndex, isTCP
                            End If
                        ElseIf getASTMmsgType(Message(portIndex)) = "L" Then
                            TMessage(portIndex) = Message(portIndex)
                            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                            processData AllMessage(portIndex), portIndex
                            AllMessage(portIndex) = ""
                            TMessage(portIndex) = ""
                            Message(portIndex) = ""
                            SendtoCom 2, cACK(portIndex), portIndex, isTCP
                            ProcessedResult(portIndex) = True
                        Else
                            TMessage(portIndex) = Message(portIndex)
                            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                            Message(portIndex) = ""
                            SendtoCom 2, cACK(portIndex), portIndex, isTCP
                        End If
                    End If
                End If
            Case "ASTM2"
                If InStr(Len(Message(portIndex)) - 1, Message(portIndex), vbLf) > 0 Then
                    If getASTMmsgType(Message(portIndex)) = "H" Then
                        If Len(Trim(AllMessage(portIndex))) = 0 Then
                            TMessage(portIndex) = ""
                            AllMessage(portIndex) = Message(portIndex)
                            Message(portIndex) = ""
                            Do While DateDiff("s", dateStart(portIndex), Now) <= 2
                                'wait 3 sec.
                            Loop
                            SendtoCom 2, cACK(portIndex), portIndex, isTCP
                            'sendAck portIndex
                        Else
                            TMessage(portIndex) = Message(portIndex)
                            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                            processData AllMessage(portIndex), portIndex
                            AllMessage(portIndex) = ""
                            TMessage(portIndex) = ""
                            Message(portIndex) = ""
                            Do While DateDiff("s", dateStart(portIndex), Now) <= 2
                                'wait 3 sec.
                            Loop
                            SendtoCom 2, cACK(portIndex), portIndex, isTCP
                            'sendAck portIndex
                        End If
                    ElseIf getASTMmsgType(Message(portIndex)) = "L" Then
                        TMessage(portIndex) = Message(portIndex)
                        AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                        processData AllMessage(portIndex), portIndex
                        AllMessage(portIndex) = ""
                        TMessage(portIndex) = ""
                        Message(portIndex) = ""
                        Do While DateDiff("s", dateStart(portIndex), Now) <= 2
                            'wait 3 sec.
                        Loop
                        SendtoCom 2, cACK(portIndex), portIndex, isTCP
                        'sendAck portIndex
                    Else
                        TMessage(portIndex) = Message(portIndex)
                        AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                        Message(portIndex) = ""
                        Do While DateDiff("s", dateStart(portIndex), Now) <= 2
                            'wait 3 sec.
                        Loop
                        SendtoCom 2, cACK(portIndex), portIndex, isTCP
                        'sendAck portIndex
                    End If
                End If
            Case "ILABBG"
                TMessage(portIndex) = Message(portIndex)
                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                If InStr(1, AllMessage(portIndex), Chr(2) & "06") Then
                    processData AllMessage(portIndex), portIndex
                    AllMessage(portIndex) = ""
                End If
                TMessage(portIndex) = ""
                Message(portIndex) = ""
            Case "STXETX"
            
                lblStatus.Caption = "Receiving Data..."
                TMessage(portIndex) = Message(portIndex)
                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                If InStr(1, AllMessage(portIndex), cSTX(portIndex)) > 0 Then
                    If InStr(1, Message(portIndex), vbLf) > 0 Then
'                        If blnLogTrans Then
'                            LogComTrans "<DMS> " & Message(portIndex), portIndex
'                            LogComTrans "<LMS> " & cACK(portIndex), portIndex
'                        End If
                        SendtoCom 2, cACK(portIndex), portIndex, isTCP
                    End If
                    If InStr(1, AllMessage(portIndex), cETX(portIndex)) > 0 Then
                        Select Case MessageDef(portIndex).FLAGS(2, AllMessage(portIndex))
                            Case "P"
                                SendtoCom 2, cACK(portIndex), portIndex, isTCP
                                StrHostQuery(portIndex) = ""
                            Case "Q"
                                StrHostQuery(portIndex) = MessageDef(portIndex).ProcessHostQuery(Mid(Message(portIndex), InStr(1, Message(portIndex), cSTX(portIndex)), InStr(1, Message(portIndex), cETX(portIndex)) + 2))
                                If Len(Trim(StrHostQuery(portIndex))) > 0 Then
                                    myQueryRequests(portIndex) = StrHostQuery(portIndex)
                                    'myQueryRequests = Replace(myQueryRequests, "||", "|")
                                    SendMode(portIndex) = True
                                End If
                                StrHostQuery(portIndex) = ""
                                If Len(myQueryRequests(portIndex)) > 0 Then
                                    ProcedureName = "GetProcessedRequestID"
                                    ArrayMessage_Set portIndex, MessageDef(portIndex).GetProcessedRequestID(Message(portIndex)), "|"
                                    ArrBatchRequest = Split(myQueryRequests(portIndex) & "|", "|")
                                    tempStr = MessageDef(portIndex).ProcessRequest(GetSampleRequest(ArrBatchRequest(0), HostIDArr(portIndex), InstID(portIndex)))
                                    SendtoCom 2, tempStr, portIndex, isTCP
                                    
                                    myConnection.Execute "sp_RequestValues_Update '" & SetSampleNumber("1", ArrBatchRequest(0)) & "','2','" & UserID & "','" & HostIDArr(portIndex) & "',''"
                                    myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(portIndex) & "','" & SetSampleNumber("1", ArrBatchRequest(0)) & "','" & Trim(ArrayMessage_Idx(portIndex, 2)) & "','" & Trim(ArrayMessage_Idx(portIndex, 3)) & "','2','" & SetSampleNumber("2", Trim(ArrayMessage_Idx(portIndex, 0))) & "'"

                                    WaitAck(portIndex) = True
                                    RequestSent(portIndex) = True
                                    DebugMode "Single Request", portIndex
                                    myQueryRequests(portIndex) = ""
                                Else
                                    CurrBatchCounter(portIndex) = 0
                                    BatchCounter(portIndex) = 0
                                    myQueryRequests(portIndex) = ""
                                    ReceiveMode(portIndex) = False
                                    SendMode(portIndex) = True
                                    WaitAck(portIndex) = True
                                    DebugMode "No Request", portIndex
                                End If
                                Debug.Print tempStr
                            Case "R"
                                processData AllMessage(portIndex), portIndex
                                StrHostQuery(portIndex) = ""
                                AllMessage(portIndex) = ""
                                SendtoCom 2, cACK(portIndex), portIndex, isTCP
                            Case Else
                                ReceiveMode(portIndex) = True
                                SendMode(portIndex) = False
                                WaitAck(portIndex) = False
                                DebugMode "ACK", portIndex
                                AllMessage(portIndex) = ""
                        End Select
                        TMessage(portIndex) = ""
                        Message(portIndex) = ""
                    End If
                    TMessage(portIndex) = ""
                    Message(portIndex) = ""
                End If
            Case "ASTM1394"
                TMessage(portIndex) = Message(portIndex)
                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                processData AllMessage(portIndex), portIndex
                AllMessage(portIndex) = ""
                TMessage(portIndex) = ""
                Message(portIndex) = ""
                SendtoCom 2, cACK(portIndex), portIndex, isTCP
        End Select
    End If
ElseIf Message(portIndex) = cEOT(portIndex) Then
    Select Case MessageDef(portIndex).MessageFormat
        Case "ASTM"
            If blnLogTrans Then
                LogComTrans "<DMS> " & Message(portIndex), portIndex
            End If
            If QueryMode(portIndex) Then
                If msgIsQry(portIndex) Then
                    myQueryRequests(portIndex) = IIf(Len(myQueryRequests(portIndex)) > 0, myQueryRequests(portIndex) & "|" & _
                                        MessageDef(portIndex).ProcessHostQuery(AllMessage(portIndex)), _
                                        MessageDef(portIndex).ProcessHostQuery(AllMessage(portIndex)))
                    'myQueryRequests(portIndex) = "ALL"
                    mRequestData(portIndex) = ""
                    mRequestData(portIndex) = MessageDef(portIndex).ProcessRequest(GetSampleRequest(myQueryRequests(portIndex), HostIDArr(portIndex), InstID(portIndex)))
                    ArrayMessage_Set portIndex, mRequestData(portIndex), vbLf
                    AllMessage(portIndex) = ""
                    TMessage(portIndex) = ""
                    Message(portIndex) = ""
                    msgIsQry(portIndex) = False
                    If Len(mRequestData(portIndex)) > 0 Then
                        SendtoCom 2, cENQ(portIndex), portIndex, isTCP
                        WaitAck(portIndex) = True
                    End If
                End If
            End If
            Message(portIndex) = ""
    End Select
ElseIf Message(portIndex) = cENQ(portIndex) Then
    Select Case MessageDef(portIndex).MessageFormat
        Case "ASTM"
            If blnLogTrans Then
                LogComTrans "<DMS> " & Message(portIndex), portIndex
'                LogComTrans "<LMS> <ACK>", portIndex
            End If
            Message(portIndex) = ""
    End Select
ElseIf Message(portIndex) = cACK(portIndex) Then
    Select Case MessageDef(portIndex).MessageFormat
        Case "ASTM"
            If blnLogTrans Then
                LogComTrans "<DMS> " & Message(portIndex), portIndex
            End If
            Message(portIndex) = ""
    End Select
'END UPDATE
End If
If MessageDef(portIndex).MessageFormat = "ACTDIFF" Then
    lblStatus.Caption = "Receiving Data..."
    If InStr(1, Message(portIndex), vbCrLf) > 0 Then
        If getAcTmsgType(Message(portIndex)) = "H" Then
            If Len(Trim(AllMessage(portIndex))) = 0 Then
                TMessage(portIndex) = ""
                AllMessage(portIndex) = Message(portIndex)
                Message(portIndex) = ""
                SendtoCom 2, cACK(portIndex), portIndex, isTCP
            Else
                TMessage(portIndex) = Message(portIndex)
                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                processData AllMessage(portIndex), portIndex
                lblStatus.Caption = "Ready to receive data..."
                AllMessage(portIndex) = ""
                TMessage(portIndex) = ""
                Message(portIndex) = ""
                SendtoCom 2, cACK(portIndex), portIndex, isTCP
            End If
        ElseIf getAcTmsgType(Message(portIndex)) = "L" Then
            TMessage(portIndex) = Message(portIndex)
            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
            processData AllMessage(portIndex), portIndex
            lblStatus.Caption = "Ready to receive data..."
            AllMessage(portIndex) = ""
            TMessage(portIndex) = ""
            Message(portIndex) = ""
            SendtoCom 2, cACK(portIndex), portIndex, isTCP
            'sendAck portIndex
        Else
            TMessage(portIndex) = Message(portIndex)
            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
            Message(portIndex) = ""
            SendtoCom 2, cACK(portIndex), portIndex, isTCP
            'sendAck portIndex
        End If
    End If
End If
If MessageDef(portIndex).MessageFormat = "LXSYS" Or MessageDef(portIndex).MessageFormat = "CXSYS" Then 'HandleInput
    lblStatus.Caption = "Receiving Data..."
    If InStr(1, Message(portIndex), "[") > 0 Then
        If Right(Message(portIndex), 1) = Chr(13) Then
        'If InStr(1, Message(portIndex), Chr(13)) > 0 Then
            Select Case MessageDef(portIndex).FLAGS(2, Message(portIndex)) 'getLXSYSmsgType(Message(portIndex))
                Case "H"
                    AllMessage(portIndex) = ""
                    TMessage(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
                    Message(portIndex) = ""
                    HasHeader(portIndex) = True
                    StrHostQuery(portIndex) = ""
                Case "R"
                    TMessage(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
                    Message(portIndex) = ""
                    StrHostQuery(portIndex) = ""
                Case "RS"
                    TMessage(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
                    Message(portIndex) = ""
                    StrHostQuery(portIndex) = ""
                Case "TU"
                    TMessage(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
                    Message(portIndex) = ""
                    StrHostQuery(portIndex) = ""
                Case "T"
                    TMessage(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                    If HasHeader(portIndex) Then
                        processData AllMessage(portIndex), portIndex
                        If blnLogTrans Then
                          LogComTrans "<DMS> " & AllMessage(portIndex), portIndex
                        End If
                    End If
                    AllMessage(portIndex) = ""
                    TMessage(portIndex) = ""
                    Message(portIndex) = ""
                    HasHeader(portIndex) = False
                    StrHostQuery(portIndex) = ""
                    lblStatus.Caption = "Ready to receive data..."
                Case "HQ"
                    StrHostQuery(portIndex) = MessageDef(portIndex).ProcessHostQuery(Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2))
                    If blnLogTrans Then
                      LogComTrans "<DMS> " & Message(portIndex), portIndex
                    End If
                    If Len(Trim(StrHostQuery(portIndex))) > 0 Then
                        'myQueryRequests = myQueryRequests & GetAvailableRequests(StrHostQuery)
                        tempStr = GetAvailableRequests(StrHostQuery(portIndex), portIndex)
                        If Len(myQueryRequests(portIndex)) = 0 Then
                            myQueryRequests(portIndex) = tempStr
                        Else
                            If Len(Trim(tempStr)) > 0 Then
                                myQueryRequests(portIndex) = myQueryRequests(portIndex) & "|" & tempStr
                            End If
                        End If
                        tempStr = ""
                        myQueryRequests(portIndex) = Trim(Replace(myQueryRequests(portIndex), "||", "|"))
                        myQueryRequests(portIndex) = RemoveQueryDuplicate(myQueryRequests(portIndex))
                    End If
                    AllMessage(portIndex) = ""
                    TMessage(portIndex) = ""
                    Message(portIndex) = ""
                    StrHostQuery(portIndex) = ""
                    HasHeader(portIndex) = False
                Case "HQS"
                    'arrMsg = Split(MessageDef(portIndex).GetProcessedRequestID(Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)), "|")
                    ArrayMessage_Set portIndex, MessageDef(portIndex).GetProcessedRequestID(Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)), "|"
                    'If Len(Trim(arrMsg(portIndex))) > 0 Then
                    If blnLogTrans Then
                      LogComTrans "<DMS> " & Message(portIndex), portIndex
                    End If
                    If Len(Trim(ArrayMessage_Idx(portIndex, 0))) > 0 Then
                        If Len(MessageDef(portIndex).FLAGS(1, Message(portIndex))) > 0 Then
                            displayresults Trim(ArrayMessage_Idx(portIndex, 0)) & ": " & MessageDef(portIndex).FLAGS(1, Message(portIndex))
                        Else
                            myConnection.Execute ("sp_RequestValues_Update '" & SetSampleNumber("1", Trim(ArrayMessage_Idx(portIndex, 0))) & "','2','" & UserID & "','" & HostIDArr(portIndex) & "',''")
                            myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(portIndex) & "','" & SetSampleNumber("1", Trim(ArrayMessage_Idx(portIndex, 0))) & "','" & Trim(ArrayMessage_Idx(portIndex, 2)) & "','" & Trim(ArrayMessage_Idx(portIndex, 3)) & "','2','" & SetSampleNumber("2", Trim(ArrayMessage_Idx(portIndex, 0))) & "'"
                        End If
                        myQueryRequests(portIndex) = myQueryRequests(portIndex) & "|"
                        myQueryRequests(portIndex) = Replace(myQueryRequests(portIndex), Trim(ArrayMessage_Idx(portIndex, 0)), "")
                        If Left(myQueryRequests(portIndex), 1) = "|" Then myQueryRequests(portIndex) = Mid(myQueryRequests(portIndex), 2)
                        If Right(myQueryRequests(portIndex), 1) = "|" Then myQueryRequests(portIndex) = Left(myQueryRequests(portIndex), Len(myQueryRequests(portIndex)) - 1)
                        myQueryRequests(portIndex) = Trim(Replace(myQueryRequests(portIndex), "||", "|"))
                        If isResultVisible Then RefreshSearchResultMain Trim(ArrayMessage_Idx(portIndex, 0))
                        SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstID(portIndex) & "||" & Trim(ArrayMessage_Idx(portIndex, 0))
                    ElseIf Len(Trim(ArrayMessage_Idx(portIndex, 1))) > 0 And Len(Trim(ArrayMessage_Idx(portIndex, 0))) > 0 Then
                        If CurrBatchCounter(portIndex) >= BatchCounter(portIndex) Then
                            ReceiveMode(portIndex) = True
                            SendMode(portIndex) = False
                            waitEot(portIndex) = True
                        Else
                            waitEot(portIndex) = True
                        End If
                    End If
                    AllMessage(portIndex) = ""
                    TMessage(portIndex) = ""
                    Message(portIndex) = ""
                Case "SPC"
                    TMessage(portIndex) = ""
                    Message(portIndex) = ""
                    HasHeader(portIndex) = False
                    StrHostQuery(portIndex) = ""
                    lblStatus.Caption = "Ready to receive data..."
                Case Else
                    TMessage(portIndex) = Mid(Message(portIndex), InStr(1, Message(portIndex), "["), InStr(1, Message(portIndex), "]") + 2)
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex) & vbCrLf
                    Message(portIndex) = ""
                    StrHostQuery(portIndex) = ""
            End Select
        End If
    End If
End If
If MessageDef(portIndex).MessageFormat = "ILP" Then
    lblStatus.Caption = "Receiving Data..."
    If WaitCheckSum(portIndex) Then
        If Len(Message(portIndex)) = 2 Then
            TMessage(portIndex) = TMessage(portIndex) & Message(portIndex) & vbCrLf
            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
            dateStart(portIndex) = Now
            Do While DateDiff("s", dateStart(portIndex), Now) <= 5
                'wait 3 sec.
            Loop
            SendtoCom 2, AckStr(portIndex), portIndex, isTCP
            TMessage(portIndex) = ""
            Message(portIndex) = ""
            WaitCheckSum(portIndex) = False
            If ProcessNow(portIndex) Then
                processData AllMessage(portIndex), portIndex
                ProcessNow(portIndex) = False
            End If
        End If
    End If
    If InStr(1, Message(portIndex), vbCrLf) > 0 Then
        If Mid(Message(portIndex), 1, 1) = ":" Then
            WaitCheckSum(portIndex) = False
            TMessage(portIndex) = ""
            TMessage(portIndex) = TMessage(portIndex) & Message(portIndex)
            AckStr(portIndex) = "!" & Mid(Message(portIndex), 2, 4)
            Message(portIndex) = ""
            ProcessNow(portIndex) = False
        Else
            If LastMessage(portIndex) = "" Then
                LastMessage(portIndex) = String(4 - Len(Trim(Str(Val("&H" & Mid(Message(portIndex), 1, 2)) - 1))), "0") & Trim(Str(Val("&H" & Mid(Message(portIndex), 1, 2)) - 1))
            End If
            TMessage(portIndex) = TMessage(portIndex) & Message(portIndex)
            If Left(Right(Message(portIndex), 4), 2) = "21" Then ProcessNow(portIndex) = True
            Message(portIndex) = ""
            WaitCheckSum(portIndex) = True
        End If
    End If
End If
If MessageDef(portIndex).MessageFormat = "ILP2" Then
    lblStatus.Caption = "Receiving Data..."
    If InStr(1, Message(portIndex), vbCrLf) > 0 Then
        If getAcTmsgType(Message(portIndex)) = "H" Then
            If Len(Trim(AllMessage(portIndex))) = 0 Then
                TMessage(portIndex) = ""
                AllMessage(portIndex) = Message(portIndex)
                Message(portIndex) = ""
                SendtoCom 2, cACK(portIndex), portIndex, isTCP
                'sendAck portIndex
            Else
                TMessage(portIndex) = Message(portIndex)
                AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                processData AllMessage(portIndex), portIndex
                lblStatus.Caption = "Ready to receive data..."
                AllMessage(portIndex) = ""
                TMessage(portIndex) = ""
                Message(portIndex) = ""
                SendtoCom 2, cACK(portIndex), portIndex, isTCP
                'sendAck portIndex
            End If
        ElseIf getAcTmsgType(Message(portIndex)) = "L" Then
            TMessage(portIndex) = Message(portIndex)
            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
            processData AllMessage(portIndex), portIndex
            lblStatus.Caption = "Ready to receive data..."
            AllMessage(portIndex) = ""
            TMessage(portIndex) = ""
            Message(portIndex) = ""
            SendtoCom 2, cACK(portIndex), portIndex, isTCP
            'sendAck portIndex
        Else
            TMessage(portIndex) = Message(portIndex)
            AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
            Message(portIndex) = ""
            SendtoCom 2, cACK(portIndex), portIndex, isTCP
            'sendAck portIndex
        End If
    End If
End If
If MessageDef(portIndex).MessageFormat = "KERMIT" Then
    lblStatus.Caption = "Receiving Data..."
    TMessage(portIndex) = TMessage(portIndex) & Message(portIndex)
    If Message(portIndex) = Chr(13) Then
        If Mid(TMessage(portIndex), Len(TMessage(portIndex)) - 1, 1) <> OneCharCheckSumDec(Mid(TMessage(portIndex), 2, Len(Mid(TMessage(portIndex), 2)) - 2)) Then
            If blnLogTrans Then
                LogComTrans "<DMS> " & TMessage(portIndex), portIndex
'                LogComTrans "<LMS> " & MessageDef(portIndex).msgNAK(TMessage(portIndex)), portIndex
            End If
            SendtoCom 2, MessageDef(portIndex).msgNAK(TMessage(portIndex)), portIndex, isTCP
            AllMessage(portIndex) = ""
            TMessage(portIndex) = ""
        Else
            If Mid(TMessage(portIndex), 4, 1) = "Y" Then
                'Acknowledgement packet
                ReceiveMode(portIndex) = False
                SendMode(portIndex) = True
                WaitAck(portIndex) = False
                If blnLogTrans Then
                    LogComTrans "<DMS> " & TMessage(portIndex), portIndex
                End If
            ElseIf Mid(TMessage(portIndex), 4, 1) = "E" Then
                'Error packet
                ReceiveMode(portIndex) = False
                SendMode(portIndex) = False
                WaitAck(portIndex) = False
                waitEot(portIndex) = False
                dFilename = ""
                mRequestData(portIndex) = ""
                AllMessage(portIndex) = ""
                If blnLogTrans Then
                    LogComTrans "<DMS> ERROR:" & Mid(TMessage(portIndex), 4, Len(Mid(TMessage(portIndex), 4)) - 2) & " SESSION CANCELED", portIndex
                End If
            ElseIf Mid(TMessage(portIndex), 4, 1) = "N" Then
                'Negative Acknowledgement, Solicit NAK
                If MessageDef(portIndex).NAKZero = "1" Then
                    If blnLogTrans Then
                        LogComTrans "<DMS> " & TMessage(portIndex), portIndex
                    End If
                    If Len(Trim(mRequestData(portIndex))) > 0 Then
                        SendtoCom 2, Mid(mRequestData(portIndex), 1, InStr(1, mRequestData(portIndex), Chr(13))), portIndex, isTCP
                        WaitAck(portIndex) = True
                        SendMode(portIndex) = True
                        ReceiveMode(portIndex) = False
                    End If
                End If
            Else
                If blnLogTrans Then
                    LogComTrans "<DMS> " & TMessage(portIndex), portIndex
'                    LogComTrans "<LMS> " & MessageDef(portIndex).msgACK(TMessage(portIndex)), portIndex
                End If
                SendtoCom 2, MessageDef(portIndex).msgACK(TMessage(portIndex)), portIndex, isTCP
                If Mid(TMessage(portIndex), 4, 1) = "S" Then
                    'Send initiate packet
                    AllMessage(portIndex) = ""
                    ReceiveMode(portIndex) = True
                    SendMode(portIndex) = False
                    WaitAck(portIndex) = False
                    waitEot(portIndex) = True
                    AllMessage(portIndex) = TMessage(portIndex)
                ElseIf Mid(TMessage(portIndex), 4, 1) = "F" Then
                    'File header packet
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                ElseIf Mid(TMessage(portIndex), 4, 1) = "D" Then
                    'Data packet
                    AllMessage(portIndex) = AllMessage(portIndex) & TMessage(portIndex)
                ElseIf Mid(TMessage(portIndex), 4, 1) = "Z" Then
                    'End of file packet
                    processData AllMessage(portIndex), portIndex
                    AllMessage(portIndex) = ""
                ElseIf Mid(TMessage(portIndex), 4, 1) = "B" Then
                    'Break transmission packet, end session
                    ReceiveMode(portIndex) = False
                    waitEot(portIndex) = False
                End If
            End If
            TMessage(portIndex) = ""
        End If
    End If
    Message(portIndex) = ""
End If
If MessageDef(portIndex).MessageFormat = "URISED" Then
    lblStatus.Caption = "Receiving Data..."
    TMessage(portIndex) = TMessage(portIndex) & Message(portIndex)
    If Message(portIndex) = vbLf Then
        If blnLogTrans Then
            LogComTrans "<DMS> " & TMessage(portIndex), portIndex
        End If
        SendtoCom 2, cACK(portIndex), portIndex, isTCP
        WaitAck(portIndex) = False
        SendMode(portIndex) = False
        ctrMsg(portIndex) = 0
        If Mid(TMessage(portIndex), 2, 1) = "E" Then
            SendMode(portIndex) = False
            WaitAck(portIndex) = False
            If Len(Trim(mRequestData(portIndex))) = 0 Then
                dFilename = Dir(GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(portIndex) & "_*.txt")
                mRequestData(portIndex) = ReadTextFile(GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
            End If
            If Len(mRequestData(portIndex)) > 0 Then
                SendMode(portIndex) = True
            End If
        ElseIf Mid(TMessage(portIndex), 2, 2) = "S2" Then
            ReceiveMode(portIndex) = True
            WaitAck(portIndex) = False
            SendMode(portIndex) = False
            ctrMsg(portIndex) = 0
            processData TMessage(portIndex), portIndex
        ElseIf Mid(TMessage(portIndex), 2, 2) = "CH" Then
            ReceiveMode(portIndex) = True
            WaitAck(portIndex) = False
            SendMode(portIndex) = False
            ctrMsg(portIndex) = 0
            processData TMessage(portIndex), portIndex
        ElseIf Mid(TMessage(portIndex), 2, 2) = "QS" Then
            ReceiveMode(portIndex) = True
            WaitAck(portIndex) = False
            SendMode(portIndex) = False
            ctrMsg(portIndex) = 0
            tmrWorklist.Enabled = False
            If Len(AllMessage(portIndex)) > 0 Then
                processData AllMessage(portIndex), portIndex
                AllMessage(portIndex) = ""
            End If
            processData TMessage(portIndex), portIndex
        End If
        TMessage(portIndex) = ""
    ElseIf Message(portIndex) = cACK(portIndex) Then
        If blnLogTrans Then
            LogComTrans "<DMS> <ACK>", portIndex
        End If
        If WaitAck(portIndex) Then
            WaitAck(portIndex) = False
            If Len(Trim(mRequestData(portIndex))) = 0 Then
                dFilename = Dir(GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(portIndex) & "_*.txt")
                mRequestData(portIndex) = ReadTextFile(GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
            End If
            If Len(mRequestData(portIndex)) > 0 Then
                SendMode(portIndex) = True
            End If
        End If
        TMessage(portIndex) = ""
    ElseIf Message(portIndex) = Chr(21) Then
        SendMode(portIndex) = False
        WaitAck(portIndex) = False
        If blnLogTrans Then
            LogComTrans "<DMS> <NAK>", portIndex
        End If
        If Len(Trim(dFilename)) > 0 Then
            fsoFiles.DeleteFile GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
        End If
        mRequestData(portIndex) = ""
        dFilename = ""
    End If
    Message(portIndex) = ""
End If
If MessageDef(portIndex).MessageFormat = "ADVIA" Then
    lblStatus.Caption = "Receiving Data..."
    TMessage(portIndex) = TMessage(portIndex) & Message(portIndex)
    If Mid(TMessage(portIndex), 1, 1) = cSTX(portIndex) Then
        If Message(portIndex) = cETX(portIndex) Then
            If blnLogTrans Then
                LogComTrans "<DMS> " & TMessage(portIndex), portIndex
'                LogComTrans "<LMS> " & MessageDef(portIndex).AdviaMessage(3, TMessage(portIndex)), portIndex
            End If
            SendtoCom 2, MessageDef(portIndex).AdviaMessage(3, TMessage(portIndex)), portIndex, isTCP
            If Mid(TMessage(portIndex), 3, 1) = "S" Then
                If Len(Trim(mRequestData(portIndex))) = 0 Then
                    SendtoCom 2, MessageDef(portIndex).AdviaMessage(2, Mid(TMessage(portIndex), 2, 1)), portIndex, isTCP
'                    If blnLogTrans Then
'                        LogComTrans "<LMS> " & MessageDef(portIndex).AdviaMessage(2, Mid(TMessage(portIndex), 2, 1)), portIndex
'                    End If
                    SendMode(portIndex) = False
                    ReceiveMode(portIndex) = True
                    WaitAck(portIndex) = True
                Else
                    tmrWorklist.Enabled = False
                    SendtoCom 2, MessageDef(portIndex).AdviaMessage(5, Mid(TMessage(portIndex), 2, 1), mRequestData(portIndex)), portIndex, isTCP
'                    If blnLogTrans Then
'                        LogComTrans "<LMS> " & MessageDef(portIndex).AdviaMessage(5, Mid(TMessage(portIndex), 2, 1), mRequestData(portIndex)), portIndex
'                    End If
                    SendMode(portIndex) = True
                    ReceiveMode(portIndex) = False
                    WaitAck(portIndex) = True
                End If
            ElseIf Mid(TMessage(portIndex), 3, 1) = "R" Then
                processData TMessage(portIndex), portIndex
                SendtoCom 2, MessageDef(portIndex).AdviaMessage(4, Mid(TMessage(portIndex), 2, 1)), portIndex, isTCP
                WaitAck(portIndex) = True
            ElseIf Mid(TMessage(portIndex), 3, 1) = "Q" Then
                msgIsQry(portIndex) = True
                myQueryRequests(portIndex) = MessageDef(portIndex).ProcessHostQuery(TMessage(portIndex))
                mRequestData(portIndex) = MessageDef(portIndex).ProcessRequest(GetSampleRequest(myQueryRequests(portIndex), HostIDArr(portIndex), InstID(portIndex)))
                SendtoCom 2, MessageDef(portIndex).AdviaMessage(5, Mid(TMessage(portIndex), 2, 1), mRequestData(portIndex)), portIndex, isTCP
                WaitAck(portIndex) = True
            ElseIf Mid(TMessage(portIndex), 3, 1) = "E" Then
                If Mid(TMessage(portIndex), 13, 1) = "4" Then
                    rtbRcvDisplay.Text = rtbRcvDisplay.Text & "Invalid test number: " & Mid(mRequestData(portIndex), 5, 14) & vbLf
                End If
                mRequestData(portIndex) = ""
                If Not SendMode(portIndex) And ReceiveMode(portIndex) Then
                    'query mode
                    msgIsQry(portIndex) = False
                    myConnection.Execute "sp_RequestValues_Update '" & myQueryRequests(portIndex) & "','2','" & UserID & "','" & HostIDArr(portIndex) & "',''"
                    myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(portIndex) & "','" & SetSampleNumber("1", Trim(myQueryRequests(portIndex))) & "','','','2','" & SetSampleNumber("2", Trim(myQueryRequests(portIndex))) & "'"
                    myQueryRequests(portIndex) = ""
                    mRequestData(portIndex) = ""
                Else
                    'upload mode
                    If Len(Trim(dFilename)) > 0 Then
                        fsoFiles.DeleteFile GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                    End If
                    dFilename = ""
                    dFilename = Dir(GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(portIndex) & "_*.txt")
                    If Len(dFilename) > 0 Then
                        mRequestData(portIndex) = ReadTextFile(GetSetting("ComSet", "Control " & portIndex + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                        SendtoCom 2, MessageDef(portIndex).AdviaMessage(5, Mid(TMessage(portIndex), 2, 1), mRequestData(portIndex)), portIndex, isTCP
                        WaitAck(portIndex) = True
                    Else
                        SendtoCom 2, MessageDef(portIndex).AdviaMessage(2, Mid(TMessage(portIndex), 2, 1)), portIndex, isTCP
                        SendMode(portIndex) = False
                        ReceiveMode(portIndex) = True
                        WaitAck(portIndex) = True
                        tmrWorklist.Enabled = True
                    End If
                End If
            End If
            TMessage(portIndex) = ""
        End If
    ElseIf Asc(Mid(TMessage(portIndex), 1, 1)) >= 48 And Asc(Mid(TMessage(portIndex), 1, 1)) <= 90 Then
        'Acknowledge by DMS
        If blnLogTrans Then
            LogComTrans "<DMS> " & TMessage(portIndex), portIndex
        End If
        WaitAck(portIndex) = False
        If Not SendMode(portIndex) And Not ReceiveMode(portIndex) Then
            SendtoCom 2, MessageDef(portIndex).AdviaMessage(2, TMessage(portIndex)), portIndex, isTCP
            SendMode(portIndex) = False
            ReceiveMode(portIndex) = True
            WaitAck(portIndex) = True
        End If
        TMessage(portIndex) = ""
    ElseIf Mid(TMessage(portIndex), 1, 1) = cNAK(portIndex) Then
        If blnLogTrans Then
            LogComTrans "<DMS> " & TMessage(portIndex), portIndex
        End If
    End If
    Message(portIndex) = ""
End If
errFound:
    If Err.Number <> 0 Then
        If Err.Number = 438 Then
            If Len(ProcedureName) > 0 Then
                displayresults MessageDef(portIndex).InstrumentID & "-" & ProcedureName & " not supported."
                ProcedureName = ""
                Err.Clear
                Resume Next
            End If
        Else
            displayresults Err.Number & ": " & Err.Description
            Err.Clear
        End If
    End If
End Sub

Private Sub LogComTrans(LogMsg As String, mIndex As Integer)
On Error GoTo errFound
    Dim mComLogFile As Object
    Dim TempLogFile As String
'    TempLogFile = LogMsg
    TempLogFile = Replace(LogMsg, cSOH(mIndex), "<SOH>")
    TempLogFile = Replace(TempLogFile, cSTX(mIndex), "<STX>")
    TempLogFile = Replace(TempLogFile, cETX(mIndex), "<ETX>")
    TempLogFile = Replace(TempLogFile, cEOT(mIndex), "<EOT>")
    TempLogFile = Replace(TempLogFile, cENQ(mIndex), "<ENQ>")
    TempLogFile = Replace(TempLogFile, cACK(mIndex), "<ACK>")
    TempLogFile = Replace(TempLogFile, cNAK(mIndex), "<NAK>")
    TempLogFile = Replace(TempLogFile, cSYN(mIndex), "<SYN>")
    TempLogFile = Replace(TempLogFile, Chr(13), "<CR>")
    TempLogFile = Replace(TempLogFile, Chr(10), "<LF>")
    TempLogFile = Replace(TempLogFile, Chr(16), "<DLE>")
    TempLogFile = Replace(TempLogFile, Chr(11), "<VT>")
    TempLogFile = Replace(TempLogFile, Chr(28), "<FS>")
    TempLogFile = Replace(TempLogFile, Chr(23), "<ETB>")
    TempLogFile = Format(Now, "YYYYmmddHHmmss") & " " & TempLogFile & vbCrLf
    If Len(Dir(App.Path & "\ComTransLog", vbDirectory)) = 0 Then
        fsoFiles.Createfolder App.Path & "\ComTransLog"
    End If
    If GetSetting("ComSet", "Control " & mIndex + 1, "TransMode", "TCP/IP") = "TCP/IP" Then
        Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\ComTransLog\" & "[T" & mIndex + 1 & "]-" & InstID(mIndex) & Format(Now, "YYYYmmdd") & ".txt", 8, True)
    Else
        Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\ComTransLog\" & "[C" & mIndex + 1 & "]-" & InstID(mIndex) & Format(Now, "YYYYmmdd") & ".txt", 8, True)
    End If
    If Len(Trim(SolicitedError)) > 0 Then
        mComLogFile.Write SolicitedError
        SolicitedError = ""
    End If
    mComLogFile.Write TempLogFile
    mComLogFile.Close
errFound:
    If Err.Number <> 0 Then
        SolicitedError = TempLogFile
    End If
End Sub

Private Sub processData(tmess As String, mIndex As Integer)
Dim ctr As Integer
Dim myDate As String
Dim arrTemp() As String
Dim errProc As String
On Error GoTo errFound
If isDBconnected Then
    If myConnection.State = 1 Then
        myConnection.Close
        myConnection.Open
    End If
    If InStr(1, tmess, "LOT#") > 0 And InStr(1, tmess, "UCNAME") > 0 Then
    Else
        If MessageDef(mIndex).MessageFormat = "STKS" Then
            ResultOtherInfo = get_OtherResultInfo(tmess)
            If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
                myDate = SaveResult(segment_OBX2(tmess, rstExam2(mIndex)), mIndex)
                If Val(GetSetting("LMS", "Settings", "Autoprint", "0")) = 1 Then
                    If Len(ResultOtherInfo(2)) Then eConnection.Execute "Insert Into LabTempPrint (InstrumentID, SpecimenID, PatientName, Resultdate) select '" & InstID(mIndex) & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myDate & "'"
                End If
            Else
                eConnection.Execute "Insert Into LabUnprocessed (ResultData, InstrumentID, HostIDArr) select '" & Replace(tmess, "'", "''") & "','" & InstID(mIndex) & "','" & HostIDArr(mIndex) & "'"
            End If
            displayresults DisplayResult2Text(segment_OBX(tmess, rstExam2(mIndex)), ResultOtherInfo)
            If EnableDTP = 1 And Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
                ObjDTP.ProcessDTP segment_OBX2(tmess, rstExam2(mIndex)), get_OtherResultInfo(tmess, 1), tmess
                If ObjDTP.ErrorNum <> 0 Then
                    displayresults ObjDTP.ErrorDesc
                End If
            End If
            If Val(GetSetting("LMS", "HL7", "Enable", "0")) = 1 Then
                If Val(GetSetting("LMS", "HL7 Settings", "AutoWriteResult", 0)) = 1 Then
                    WriteToFile HL7_ORU(tmess, rstExam2(mIndex)), GetSetting("LMS", "HL7 Settings", "FWDIR", App.Path & "\HostSpooler")
                End If
            End If
        Else
            If Val(GetSetting("LMS", "Settings", "RemoteProcessing", "1")) = 1 Then
                errProc = "Saving raw data with remote processing enabled."
                myConnection.Execute "sp_LabBuffer_Insert '" & MessageDef(mIndex).SectionCode & "','" & InstID(mIndex) & "','" & _
                    HostIDArr(mIndex) & "','" & Replace(MessageDef(mIndex).segment_oBI(tmess), "'", "''''") & "','" & _
                    Replace(MessageDef(mIndex).segment_OBX(tmess), "'", "''''") & "'"
                errProc = ""
                displayresults MessageDef(mIndex).textDisplay(tmess)
                WriteToFile2 tmess, "iResult Logs", InstID(mIndex) & "_" & Format(Now, "HHmmss") & Right(Format(Timer, "#0.00"), 2) & ".log", Format(Now, "yyyyMMdd")
                SendWSRequest "NEWIRESULT|" & WorkStationName & "|SERVER"
            Else
                errProc = "Saving raw data with remote processing disabled. Buffer table not found."
                eConnection.Execute "Insert Into LabUnprocessed (ResultData, InstrumentID, HostIDArr) select '" & Replace(tmess, "'", "''") & "','" & InstID(mIndex) & "','" & HostIDArr(mIndex) & "'"
                errProc = ""
                displayresults MessageDef(mIndex).textDisplay(tmess)
            End If
            If EnableDTP = 1 And Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
                ObjDTP.ProcessDTP MessageDef(mIndex).segment_OBX(tmess), MessageDef(mIndex).segment_oBI(tmess), tmess
                If ObjDTP.ErrorNum <> 0 Then
                    displayresults ObjDTP.ErrorDesc
                End If
            End If
            If Val(GetSetting("LMS", "HL7", "Enable", "0")) = 1 Then
                If Val(GetSetting("LMS", "HL7 Settings", "AutoWriteResult", 0)) = 1 Then
                    WriteToFile HL7_ORU(tmess, rstExam2(mIndex)), GetSetting("LMS", "HL7 Settings", "FWDIR", App.Path & "\HostSpooler")
                End If
            End If
        End If
    End If
Else
    displayresults "No Connection to Database"
End If
errFound:
    If Err.Number <> 0 Then
        If Len(errProc) > 0 Then
            displayresults "Error Encountered: " & errProc
        End If
    End If
End Sub

Private Sub rtbRcvDisplay_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 192 Then
    showConsole
End If
End Sub

Private Sub consoleCmd(myCommand As String)
Dim mCommand As String
Dim ctr As Integer
Dim mParseCommand() As String
Dim tempStr As String
mCommand = Trim(UCase(myCommand))
Select Case mCommand
    Case "OPENDB"
        If isDBconnected Then
            displayresults "PROGRAM IS ALREADY CONNECTED."
            displayresults "DATABASE SERVER:" & DBServerType
        Else
            OpenConnection
            mdiMain.mnuConnServ.Visible = Not isDBconnected
            displayresults "CONNECTED TO SERVER."
        End If
    Case "CLS"
        displayresults "", True
    Case "DISCONNECT"
    Case "CLOSEDB"
        If isDBconnected Then
            isResultVisible = False
            CloseConnection
            mdiMain.mnuConnServ.Visible = Not isDBconnected
            displayresults "SERVER DISCONNECTED."
        Else
            displayresults "CONNECTION ALREADY CLOSED."
        End If
    Case "VER"
        displayresults App.Title
        displayresults "Standard Edition"
        displayresults "VERSION: " & App.Major & "." & App.Minor & "." & App.Revision
        displayresults "Marsman Drysdale Medical Products, Inc."
    Case "CLEARBUFFER"
        Me.MousePointer = 11
        fraBody(0).Enabled = False
        If MsgBox("Are you sure you want to clear the instrument database buffer?", vbCritical + vbYesNo + vbDefaultButton2, App.ProductName) = vbYes Then
            For ctr = 0 To 3
                myConnection.Execute "delete from LabUnprocessed where instrumentid = '" & InstID(ctr) & "'"
            Next ctr
            MsgBox "Instrument Database Buffer has been cleared.", vbOKOnly + vbInformation, App.ProductName
        End If
        fraBody(0).Enabled = True
        Me.MousePointer = 0
    Case "RESETRX"
    Case "HELP"
            displayresults "~*~COMMANDS~*~"
            displayresults "CLS"
            displayresults "DISCONNECT"
            displayresults "VER"
            displayresults "HELP"
            displayresults "CONFIG"
            displayresults "SETTINGS"
            displayresults "LOOPBACK"
            displayresults "SAVEAPPLOC"
            displayresults "DEBUG"
            displayresults "SETDIFF"
            displayresults "SAVELOG"
            displayresults "LOADLOG"
            displayresults ""
    Case "CONFIG"
        For ctr = 1 To 4
            displayresults "Control # " & ctr
            displayresults "SERIAL PORT NUMBER: " & mscMain(ctr - 1).CommPort
            displayresults "SETTINGS: " & mscMain(ctr - 1).Settings
            displayresults "HANDSHAKING: " & mscMain(ctr - 1).Handshaking
            displayresults "INBUFFERSIZE: " & mscMain(ctr - 1).InBufferSize
            displayresults "OUTBUFFERSIZE: " & mscMain(ctr - 1).OutBufferSize
            displayresults "RTHRESHOLD: " & mscMain(ctr - 1).RThreshold
            displayresults "STHRESHOLD: " & mscMain(ctr - 1).SThreshold
            displayresults "INPUTLEN: " & mscMain(ctr - 1).InputLen
            displayresults "PARITY REPLACE: " & mscMain(ctr - 1).ParityReplace
            displayresults "EOF ENABLE: " & mscMain(ctr - 1).EOFEnable
            displayresults "NULL DISCARD: " & mscMain(ctr - 1).NullDiscard
            displayresults "RTS ENABLE: " & mscMain(ctr - 1).RTSEnable
            displayresults "DTR ENABLE: " & mscMain(ctr - 1).DTREnable
            displayresults ""
        Next ctr
    Case "SETTINGS"
        displayresults "Diff Count Total: " & GetSetting("LMS", "Settings", "DiffCount", "1")
        displayresults "Database: " & DBDatabase
    Case "LOOPBACK"
        If LoopBack Then
            LoopBack = False
            displayresults "Loopback  Mode OFF"
        Else
            LoopBack = True
            displayresults "Loopback  Mode ON"
        End If
    Case "DEBUG"
        If Val(GetSetting("ComSet", "Settings", "DebugMode", "0")) = 1 Then
            SaveSetting "ComSet", "Settings", "DebugMode", "0"
            displayresults "Debug Mode Off"
        Else
            SaveSetting "ComSet", "Settings", "DebugMode", "1"
            displayresults "Debug Mode On"
        End If
    Case "SAVEAPPLOC"
        SaveProgramLocation
        displayresults "Application Location: " & App.Path & vbCrLf & "has been saved."
    Case "LOGTRANS"
        If Val(GetSetting("ComSet", "Settings", "LogTrans", "0")) = 1 Then
            SaveSetting "ComSet", "Settings", "LogTrans", "0"
            displayresults "Log Transmission off"
            blnLogTrans = False
        Else
            SaveSetting "ComSet", "Settings", "LogTrans", "1"
            displayresults "Log Transmission on"
            blnLogTrans = True
            If Len(Trim(Dir(App.Path & "\ComTransLog", vbDirectory))) = 0 Then
                If Len(Trim(Dir(App.Title & "\ComTransLog", vbDirectory))) = 0 Then
                    fsoFiles.Createfolder (App.Path & "\ComTransLog")
                End If
            End If
        End If
    Case "SENDACK"
        SendtoCom 2, cACK(0), 0
    Case "IPLIST"
        displayresults getIP
    Case "AUTOBIND"
        displayresults "Please use LMS Console."
        displayresults "Press CTRL+SHIFT+F1 to Open LMS Console"
    Case Else
        If Mid(mCommand, 1, 7) = "SAVELOG" Then
             SaveLog getStringData(mCommand, "SAVELOG", Format(Now, "mmddyy"))
        ElseIf Mid(mCommand, 1, 7) = "LOADLOG" Then
             LoadLog getStringData(mCommand, "LOADLOG", Format(Now, "mmddyy")) & ".LOG"
        ElseIf Mid(mCommand, 1, 7) = "SETDIFF" Then
            SaveSetting "LMS", "Settings", "DiffCount", getStringData(mCommand, "SETDIFF", "1")
            displayresults "Diff Count Total: " & GetSetting("LMS", "Settings", "DiffCount", "1")
        ElseIf Mid(mCommand, 1, 9) = "ADDREPORT" Then
            If Len(Trim(getStringData(mCommand, "ADDREPORT", ""))) > 0 Then
                eConnection.Execute "Insert Into tbLabReportNames (rptName, rptDefault) Select '" & Trim(getStringData(mCommand, "ADDREPORT", "")) & "',False"
                displayresults "Added " & Trim(getStringData(mCommand, "ADDREPORT", ""))
            End If
        ElseIf Mid(Trim(mCommand), 1, 4) = "SEND" Then
            If Len(getStringData(mCommand, "SEND", "", 1)) > 0 Then
                SendWSRequest "MESS|" & WorkStationName & "|ALL|" & UserID & "|" & getUserDisplayName(True) & "|" & Trim(getStringData(mCommand, "SEND", "", 1)) & "|" & GetStringMessage(myCommand)
            End If
        ElseIf Mid(Trim(mCommand), 1, 4) = "BIND" Then
            displayresults "Please use LMS Console."
            displayresults "Press CTRL+SHIFT+F1 to Open LMS Console"
'            tempStr = Trim(mCommand)
'            tempStr = Replace(tempStr, "    ", " ")
'            tempStr = Replace(tempStr, "   ", " ")
'            tempStr = Replace(tempStr, "  ", " ")
'            tempStr = Replace(tempStr, ",", "|")
'            tempStr = Replace(tempStr, " ", "|")
'            mParseCommand = Split(tempStr, "|")
'            If UBound(mParseCommand) = 1 Then
'                mdiMain.wsBroadcast.Close
'                mdiMain.wsBroadcast.Bind mParseCommand(1)
'                displayresults "BIND to " & mParseCommand(1) & " successful."
'                SaveSetting "LMS", "Communication", "LOCALPORT", mParseCommand(1)
'            ElseIf UBound(mParseCommand) > 1 Then
'                mdiMain.wsBroadcast.Close
'                mdiMain.wsBroadcast.Bind mParseCommand(1), mParseCommand(2)
'                displayresults "BIND to " & mParseCommand(1) & ", " & mParseCommand(2) & " successful."
'                SaveSetting "LMS", "Communication", "LOCALPORT", mParseCommand(1)
'                SaveSetting "LMS", "Communication", "LOCALIP", mParseCommand(2)
'            ElseIf UBound(mParseCommand) = 0 Or UBound(mParseCommand) = -1 Then
'                If GetSetting("LMS", "Communication", "LOCALPORT", "AUTOBIND") = "AUTOBIND" And _
'                    GetSetting("LMS", "Communication", "LOCALIP", "AUTOBIND") = "AUTOBIND" Then
'                        displayresults "AUTO BIND"
'                        displayresults "BIND to " & mdiMain.wsBroadcast.LocalPort & ", " & mdiMain.wsBroadcast.LocalIP & "."
'                Else
'                    displayresults "MANUAL BIND"
'                    displayresults "BIND to " & GetSetting("LMS", "Communication", "LOCALPORT", mdiMain.wsBroadcast.LocalPort) & ", " & GetSetting("LMS", "Communication", "LOCALIP", mdiMain.wsBroadcast.LocalIP) & "."
'                End If
'            End If
        Else
            If Len(Trim(mCommand)) > 0 Then displayresults "UNKNOWN COMMAND"
        End If
End Select
End Sub


Private Sub tmHL7_Timer()
Dim mFilename As String
Dim mDirectory As String
Dim mCount As Long
'mdirectory = GetSetting("LMS", "HL7 Settings", "FRDIR", App.Path & "\Received")
'If Val(GetSetting("ComSet", "Control 1", "FullHandshake", "0")) = 1 Then
'    '-------Delete Buffer
'    If Trim(GetSetting("LMS", "AutoArchive", "LastArchive", "NONE")) <> Trim(Format(Now, "yyyymm")) Then
'        displayresults "Auto Archive Started..."
''        myConnection.Execute "delete from LabUnprocessed where instrumentid = '" & InstrumentID & "'"
''        myConnection.Execute "delete from tblabRequest where val(left(messagedate,6))  < " & Format(DateAdd("m", -3, Now), "yyyymm")
''        displayresults "Closing Database..."
''        CloseConnection
''        displayresults "Compressing Database..."
''        DAO.DBEngine.CompactDatabase Replace(DBDatabase, "Laboratory.mdb", "") & "LabBuffer.mdb", Replace(DBDatabase, "Laboratory.mdb", "") & "tLabBuffer.mdb", dbLangGeneral, , ";pwd=" & DBPassword
''        DAO.DBEngine.CompactDatabase Replace(DBDatabase, "Laboratory.mdb", "") & "LabRequestBuffer.mdb", Replace(DBDatabase, "Laboratory.mdb", "") & "tLabRequestBuffer.mdb", dbLangGeneral, , ";pwd=" & DBPassword
''        fsoFiles.CopyFile Replace(DBDatabase, "Laboratory.mdb", "") & "tLabBuffer.mdb", Replace(DBDatabase, "Laboratory.mdb", "") & "LabBuffer.mdb", True
''        fsoFiles.CopyFile Replace(DBDatabase, "Laboratory.mdb", "") & "tLabRequestBuffer.mdb", Replace(DBDatabase, "Laboratory.mdb", "") & "LabRequestBuffer.mdb", True
''        fsoFiles.DeleteFile Replace(DBDatabase, "Laboratory.mdb", "") & "tLabBuffer.mdb", True
''        fsoFiles.DeleteFile Replace(DBDatabase, "Laboratory.mdb", "") & "tLabRequestBuffer.mdb", True
'        displayresults "Initializing Database..."
'        OpenConnection
'        SaveSetting "LMS", "AutoArchive", "LastArchive", Trim(Format(Now, "yyyymm"))
'        displayresults "Archive Complete."
'    End If
'
'    If Len(Trim(GetSetting("LMS", "HL7 Settings", "FREXT", "txt"))) = 0 Then
'        mFilename = Dir(GetSetting("LMS", "HL7 Settings", "FRDIR", App.Path & "\Received") & "\*")
'    Else
'        mFilename = Dir(GetSetting("LMS", "HL7 Settings", "FRDIR", App.Path & "\Received") & "\*." & GetSetting("LMS", "HL7 Settings", "FREXT", "txt"))
'    End If
'    mcount = fsoFiles.GetFolder(mdirectory & "\").Files.Count
'    If mcount > 10 Then tmHL7.Interval = 100 Else tmHL7.Interval = 6000
'    If mcount > 0 Then
'        displayresults "Processing Request Message:"
'        displayresults SaveHL7toDB(GetSetting("LMS", "HL7 Settings", "FRDIR", App.Path & "\Received"), GetSetting("LMS", "HL7 Settings", "FREXT", "txt"))
'    End If
'End If
End Sub

Private Sub tmrAutoPrint_Timer()
'On Error GoTo errFound
'Dim rstTemp As ADODB.Recordset
'Dim ctr As Integer
'If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
'    For ctr = 0 To 3
'        Set rstTemp = eConnection.Execute("Select * from LabTempPrint where InstrumentID = '" & InstID(ctr) & "'")
'        If rstTemp.RecordCount > 0 Then
'            rstTemp.MoveFirst
'            Do While Not rstTemp.EOF
'                If Not frmProcess.Visible Then
'                    HostSA.ResultAutoPrint GetSetting("LMS", "Settings", "ProfileID", "1"), InstID(ctr), rstTemp.Fields("SpecimenID").Value, rstTemp.Fields("PatientName").Value, rstTemp.Fields("ResultDate").Value
'                    eConnection.Execute "Delete from LabTempPrint where PrintID = " & rstTemp.Fields("PrintID").Value
'                    rstTemp.MoveNext
'                End If
'            Loop
'        End If
'    Next ctr
'End If
'errFound:
'    If Err.Number = -2147217865 Then
'        FixLink DBDatabase
'    ElseIf Err.Number = 0 Then
'    Else
'        MsgBox Err.Number & ": " & Err.Description, vbOKOnly, "Error"
'    End If
End Sub

Private Sub tmrFileReader_Timer(Index As Integer)
    ResultFileReader Index
End Sub

Private Sub tmrStatus_Timer()
DoEvents
    checkComStatus
    If Val(GetSetting("LMS", "Settings", "Autoprint", "0")) = 1 Then tmrAutoPrint.Interval = 1000 Else tmrAutoPrint.Interval = 1000
End Sub

Private Sub tmrVersion3_Timer()
Dim ctr As Integer
Dim mIsTcp As Boolean
Dim tempStr As String
Dim tempStr2 As String
Dim tempSIDvalues As String
On Error Resume Next
For ctr = 0 To 3
    If blnConnected(ctr) Then
        If Val(Mid(PluginVersion(ctr), 1, InStr(1, PluginVersion(ctr), ".") - 1)) = 3 Then
            If (MessageDef(ctr).Mode = 0 Or MessageDef(ctr).Mode = 2) And MessageDef(ctr).HasQuery = True Then
                If MessageDef(ctr).HasQuery Then
                    tempStr2 = MessageDef(ctr).SampleIDToProcess
                    tempSIDvalues = GetSampleRequest(tempStr2, HostIDArr(ctr), InstID(ctr), , True)
                    DisplayQueryDetails tempSIDvalues, ctr
                    MessageDef(ctr).SetSampleIDValues = tempSIDvalues
                End If
                tempStr = "Control " & ctr + 1
                Select Case GetSetting("ComSet", tempStr, "TransMode", "SERIAL")
                    Case "SERIAL"
                        mIsTcp = False
                    Case "TCP/IP"
                        mIsTcp = True
                    Case Else
                        mIsTcp = False
                End Select
                SendtoCom 2, MessageDef(ctr).InitSend, ctr, mIsTcp, False
            End If
        End If
    End If
Next ctr
End Sub

Private Sub tmrWorklist_Timer()

Dim ctr As Integer
Dim tempStr As String
Dim mIsTcp As Boolean
Dim mSampleNumber As String
DoEvents
For ctr = 0 To 3
    tempStr = "Control " & ctr + 1
    Select Case GetSetting("ComSet", tempStr, "TransMode", "SERIAL")
        Case "SERIAL", "TCP/IP"
            If GetSetting("ComSet", tempStr, "TransMode", "SERIAL") = "SERIAL" Then
                mIsTcp = False
            Else
                mIsTcp = True
            End If
            If Val(GetSetting("ComSet", tempStr, "FullHandshake", "0")) = 1 And GetSetting("ComSet", tempStr, "TransMode", "DISABLED") <> "DISABLED" And Val(Mid(PluginVersion(ctr), 1, InStr(1, PluginVersion(ctr), ".") - 1)) < 3 Then
                If Len(Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")) > 0 Then
                    If MessageDef(ctr).MessageFormat = "STKS" Then
                        If Not ReceiveMode(ctr) Then
                            If Not WaitEnq(ctr) Then
                                SendtoCom 2, cENQ(ctr), ctr, mIsTcp
                                WaitEnq(ctr) = True
                                WLTimer(ctr) = 0
                                SendMode(ctr) = True
                                dFilename = ""
                            Else
                                If Not WaitAck(ctr) Then
                                    WLTimer(ctr) = WLTimer(ctr) + 1
                                    If WLTimer(ctr) >= 4 Then WaitEnq(ctr) = False
                                    If Syned(ctr) = True Then WaitEnq(ctr) = False
                                    SendMode(ctr) = False
                                End If
                            End If
                        End If
                    ElseIf MessageDef(ctr).MessageFormat = "LH750" Or MessageDef(ctr).MessageFormat = "HMX" Or MessageDef(ctr).MessageFormat = "STKS" Then
                        If Not ReceiveMode(ctr) Then
                            If Not WaitEnq(ctr) Then
                                SendtoCom 2, cENQ(ctr), ctr, mIsTcp
                                WaitEnq(ctr) = True
                                WLTimer(ctr) = 0
                                SendMode(ctr) = True
                                dFilename = ""
                            Else
                                If Not WaitAck(ctr) Then
                                    WLTimer(ctr) = WLTimer(ctr) + 1
                                    If WLTimer(ctr) >= 4 Then WaitEnq(ctr) = False
                                    If Syned(ctr) Then WaitEnq(ctr) = False
                                    SendMode(ctr) = False
                                End If
                            End If
                        End If
                    ElseIf MessageDef(ctr).MessageFormat = "ASTM" Then
                        If Not WaitAck Then
                            dFilename = Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")
                            If Len(Trim(dFilename)) > 0 Then
                                WaitAck(ctr) = True
                                SendMode(ctr) = True
                                ReceiveMode(ctr) = False
                                QueryMode(ctr) = False
                                SendtoCom 2, cENQ(ctr), ctr, mIsTcp
                            End If
                        End If
                    ElseIf MessageDef(ctr).MessageFormat = "KERMIT" Then
                        If Not ReceiveMode(ctr) Then
                            If Len(Trim(mRequestData(ctr))) = 0 Then
                                dFilename = Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")
                                mRequestData(ctr) = ReadTextFile(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                                If MessageDef(ctr).NAKZero = "0" Then
                                    SendtoCom 2, Mid(mRequestData(ctr), 1, InStr(1, mRequestData(ctr), Chr(13))), ctr
'                                    If blnLogTrans Then
'                                        LogComTrans "<LMS> " & Mid(mRequestData(ctr), 1, InStr(1, mRequestData(ctr), Chr(13))), ctr
'                                    End If
                                    WaitAck(ctr) = True
                                End If
                            End If
                        End If
                    ElseIf MessageDef(ctr).MessageFormat = "STXETX" Then
                        If Not ReceiveMode(ctr) Then
                            If Len(Trim(mRequestData(ctr))) = 0 Then
                                dFilename = Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")
                                mRequestData(ctr) = ReadTextFile(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                                SendtoCom 2, mRequestData(ctr)
'                                If blnLogTrans Then
'                                    LogComTrans "<LMS> " & mRequestData(ctr), ctr
'                                End If
                                WaitAck(ctr) = False
                                mRequestData(ctr) = ""
                                If Len(Trim(dFilename)) > 0 Then
                                    fsoFiles.DeleteFile GetSetting("ComSet", "Control " & ctr + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                                    dFilename = ""
                                End If
                            End If
                        End If
                    ElseIf MessageDef(ctr).MessageFormat = "ADVIA" Then
                        If QueryMode(ctr) = "0" Then
                            If Len(Trim(mRequestData(ctr))) = 0 Then
                                dFilename = Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")
                                mRequestData(ctr) = ReadTextFile(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                            End If
                        End If
                    End If
                Else
                End If
            ElseIf Val(GetSetting("ComSet", tempStr, "FullHandshake", "0")) = 1 And GetSetting("ComSet", tempStr, "TransMode", "DISABLED") <> "DISABLED" And Val(Mid(PluginVersion(ctr), 1, InStr(1, PluginVersion(ctr), ".") - 1)) = 3 _
                And Len(Trim(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\"))) > 0 Then
                If Len(Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")) > 0 Then
                    dFilename = Dir(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(ctr) & "_*.txt")
                    If Len(Trim(dFilename)) > 0 Then
                        MessageDef(ctr).ToUpload = ReadTextFile(GetSetting("ComSet", tempStr, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                        If Len(Trim(dFilename)) > 0 Then
                            fsoFiles.DeleteFile GetSetting("ComSet", "Control " & ctr + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                            dFilename = ""
                        End If
                    End If
                End If
            End If
        Case "FILE READER"
        Case "DISABLED"
    End Select
Next ctr
End Sub

Private Sub txtCommand_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    consoleCmd txtCommand.Text
    txtCommand.Text = ""
End If
If KeyCode = 192 Then
    showConsole
End If
If KeyCode = vbKeyF2 Then
    frmCharmap.Show 1
    txtCommand.SelText = ReturnValue
End If
If Shift = 1 And KeyCode = vbKeyF12 Then
    If txtCommand.PasswordChar = "*" Then txtCommand.PasswordChar = "" Else txtCommand.PasswordChar = "*"
End If
End Sub

Private Sub displayresults(Optional displayText As String = "", Optional Clear As Boolean = False, Optional NoLF As Boolean = False)
On Error GoTo errFound
If Clear Then
    rtbRcvDisplay.Text = ""
Else
    If Len(Trim(displayText)) > 0 Then
        rtbRcvDisplay.Text = rtbRcvDisplay.Text & displayText & IIf(NoLF, "", vbCrLf)
    Else
        rtbRcvDisplay.Text = rtbRcvDisplay.Text & displayText & IIf(NoLF, "", vbCrLf)
    End If
End If
If Len(rtbRcvDisplay.Text) > 20000 Then
    rtbRcvDisplay.Text = Mid(rtbRcvDisplay.Text, 20000)
End If
rtbRcvDisplay.SelStart = Len(rtbRcvDisplay.Text)
errFound:
    If Err.Number <> 0 Then
        displayresults "", True
        Resume Next
    End If
End Sub

Private Sub SaveLog(FileName As String)
Dim notFound As Boolean
Dim ctr As Integer
Dim NewFileName
On Error GoTo errFound
ctr = 1
notFound = False
Do While notFound = False
    If Len(Trim(Dir(App.Path & "\" & FileName & "(" & ctr & ").log"))) > 0 Then
        notFound = False
    Else
        notFound = True
        NewFileName = App.Path & "\" & FileName & "(" & ctr & ").log"
    End If
    ctr = ctr + 1
Loop
rtbRcvDisplay.SaveFile NewFileName, rtfText
errFound:
If Err.Number > 0 Then
    displayresults "ERROR: " & Err.Description
End If
    displayresults "LOGFILENAME: " & NewFileName
End Sub

Private Sub LoadLog(FileName As String)
    If Len(Trim(Dir(App.Path & "\" & FileName))) > 0 Then
        rtbRcvDisplay.LoadFile App.Path & "\" & FileName, rtfText
    Else
        displayresults "LOG FILE NOT FOUND"
    End If
End Sub

Private Function PartMessage(Message As String) As String
Dim ctr As Double
Dim tempStr As String
Dim start As Boolean
Dim strEnd As Boolean
start = False
strEnd = False
tempStr = ""
For ctr = 1 To Len(Message)
    If Mid(Message, ctr, 1) = Chr(2) Then start = True
    If start Then
        tempStr = tempStr + Mid(Message, ctr, 1)
        If Mid(Message, ctr, 1) = Chr(3) Then
            strEnd = True
            Exit For
        End If
    End If
Next ctr
If strEnd Then
'invalid procedure call
    tempStr = Mid(tempStr, 4, Len(tempStr) - 8)
    PartMessage = tempStr
Else
    PartMessage = ""
End If
End Function

Private Sub checkComStatus()
Dim ctr As Integer
Dim tempStr As String
Dim tempStr2 As String
Dim tempStr3 As String
Dim hasConnected As Boolean

hasConnected = False
tempStr = ""
tempStr3 = ""
For ctr = 1 To 4
If DetectCon = 1 And GetSetting("ComSet", "Control " & ctr, "TransMode", "DISABLED") <> "DISABLED" Then
    Select Case GetSetting("ComSet", "Control " & ctr, "TransMode", "DISABLED")
        Case "SERIAL"
            If (mscMain(ctr - 1).DSRHolding = False And mscMain(ctr - 1).CTSHolding = False) Then
        '        tempStr = tempStr & "C" & ctr & " "
                If Len(Trim(tempStr3)) = 0 Then
                    tempStr3 = "C" & ctr & "=ND"
                Else
                    tempStr3 = tempStr3 & "," & "C" & ctr & "=ND"
                End If
                'If hasConnected = False Then lblStatus.Caption = "Data Cable not Connected or DMS not Ready..."
                lblTitle.Caption = tempStr '"Receive Data - [Disconnected]"
                blnConnected(ctr - 1) = False
            ElseIf (mscMain(ctr - 1).DSRHolding = False And mscMain(ctr - 1).CTSHolding = True) Then
        '        tempStr = tempStr & "UD" & ctr
                If Len(Trim(tempStr3)) = 0 Then
                    tempStr3 = "C" & ctr & "=ND"
                Else
                    tempStr3 = tempStr3 & "," & "C" & ctr & "=ND"
                End If
                'If hasConnected = False Then lblStatus.Caption = "Instrument or DMS not detected."
                lblTitle.Caption = tempStr '"Receive Data - [Disconnected]"
                blnConnected(ctr - 1) = False
            Else
                hasConnected = True
                If ctr <= 1 Then
                    tempStr = "C" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
                Else
                    tempStr = tempStr & ", C" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
                End If
                tempStr2 = tempStr2 & "C" & ctr & " "
                If Len(Trim(tempStr3)) = 0 Then
                    tempStr3 = "C" & ctr & "=OK"
                Else
                    tempStr3 = tempStr3 & "," & "C" & ctr & "=OK"
                End If
                blnConnected(ctr - 1) = True
'                lblStatus.Caption = tempStr3
                'lblTitle.Caption = tempStr '"Receive Data - [Connected]"
            End If
        Case "FILE READER"
            If ctr <= 1 Then
                tempStr = "R" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
            Else
                tempStr = tempStr & ", R" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
            End If
            tempStr2 = tempStr2 & "R" & ctr & " "
            If ctr <= 1 Then
                tempStr = "C" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
            Else
                tempStr = tempStr & ", C" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
            End If
            
            If Len(Trim(tempStr3)) = 0 Then
                tempStr3 = "F" & ctr & "=OK"
            Else
                tempStr3 = tempStr3 & "," & "F" & ctr & "=OK"
            End If
            'lblStatus.Caption = "Ready to receive data from - " & tempStr2
        Case "TCP/IP"
            Select Case wskMain(ctr - 1).State
                Case 7
                    If ctr <= 1 Then
                        tempStr = "T" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
                    Else
                        tempStr = tempStr & "T" & ctr & "-" & MessageDef(ctr - 1).InstrumentID
                    End If
                    If Len(Trim(tempStr3)) = 0 Then
                        tempStr3 = "T" & ctr & "=OK"
                    Else
                        tempStr3 = tempStr3 & "," & "T" & ctr & "=OK"
                    End If
                Case 8
                    If GetSetting("ComSet", "Control " & ctr, "TCPIPMODE", "SERVER") = "SERVER" Then
                        wskMain(ctr - 1).Close
                        wskMain(ctr - 1).LocalPort = 0
                        wskMain(ctr - 1).Protocol = sckTCPProtocol
                        wskMain(ctr - 1).LocalPort = GetSetting("ComSet", "Control " & ctr, "TCPPORT", "1008")
                        wskMain(ctr - 1).Listen
                    Else
                        wskMain(ctr - 1).Close
                        wskMain(ctr - 1).LocalPort = 0
                        wskMain(ctr - 1).Connect
                    End If
                    If Len(Trim(tempStr3)) = 0 Then
                        tempStr3 = "T" & ctr & "=CLOSING"
                    Else
                        tempStr3 = tempStr3 & "," & "T" & ctr & "=CLOSING"
                    End If
                
                Case 9
                    If GetSetting("ComSet", "Control " & ctr, "TCPIPMODE", "SERVER") = "SERVER" Then
                        wskMain(ctr - 1).Close
                        wskMain(ctr - 1).LocalPort = 0
                        wskMain(ctr - 1).Protocol = sckTCPProtocol
                        wskMain(ctr - 1).LocalPort = GetSetting("ComSet", "Control " & ctr, "TCPPORT", "1008")
                        wskMain(ctr - 1).Listen
                    Else
                        wskMain(ctr - 1).Close
                        wskMain(ctr - 1).LocalPort = 0
                        wskMain(ctr - 1).Connect
                    End If
                    If Len(Trim(tempStr3)) = 0 Then
                        tempStr3 = "T" & ctr & "=ERROR"
                    Else
                        tempStr3 = tempStr3 & "," & "T" & ctr & "=ERROR"
                    End If
                Case 2
                    If Len(Trim(tempStr3)) = 0 Then
                        tempStr3 = "T" & ctr & "=LISTENING"
                    Else
                        tempStr3 = tempStr3 & "," & "T" & ctr & "=LISTENING"
                    End If
                Case 0

            End Select
            tempStr2 = tempStr2 & "T" & ctr & " "
            'lblStatus.Caption = "Ready to receive data from - " & tempStr2
    End Select
Else
    If Len(Trim(tempStr)) = 0 Then tempStr = "*"
    If DetectCon = 0 And Val(GetSetting("ComSet", "Control " & ctr, "Enabled", "0")) = 1 Then
        blnConnected(ctr - 1) = True
    End If
    
    'lblStatus.Caption = "Ready to receive data..."
End If
Next ctr
lblStatus.Caption = tempStr3
If Len(Trim(tempStr)) = 0 Then tempStr = "!"
'If InstrumentID = "HMX" Then
'    lblTitle.Caption = "INSTRUMENT[" & tempStr & "]-[STKS/HMX/LH]"
'Else
    lblTitle.Caption = "Instrument Connect[" & tempStr & "]"
'End If
End Sub

Private Sub OpenLocalConnection()
    Set eConnection = myLocalConnection
End Sub

Private Function getConStr() As String
Dim tempStr As String
Dim mUserName As String
Dim mDatabase As String
Dim mPassword  As String
    tempStr = GetSetting("LMS", "LOCAL", "UserName", "")
    If Len(Trim(tempStr)) > 0 Then
        mUserName = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mUserName = ""
    End If
    tempStr = GetSetting("LMS", "LOCAL", "DATABASEPASSWORD", "")
    If Len(Trim(tempStr)) > 0 Then
        mPassword = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mPassword = ""
    End If
    tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
    If Len(Trim(tempStr)) > 0 Then
        mDatabase = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mDatabase = ""
    End If
    getConStr = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & mDatabase & ";User Id=" & mUserName & ";Password=;" & "Jet OLEDB:Database Password=" & mPassword & ";"
End Function

Private Sub saveUcontrol(tmess As String, mIndex As Integer)
Dim lotNum As String
Dim ucName As String
Dim expiration As String
Dim RunNum As String
Dim ctr As Integer
Dim tmpResult As Variant
Dim myResults2 As Variant
Dim temps As String
lotNum = getMessageValues(tmess, "LOT#")
ucName = getMessageValues(tmess, "UCNAME")
expiration = getMessageValues(tmess, "EXDATE")
RunNum = getMessageValues(tmess, "RUN#")

tmpResult = Split(segment_OBX(tmess, rstExam2(mIndex)), vbCrLf)
For ctr = 0 To UBound(tmpResult)
    myResults2 = Split(tmpResult, "|")
    temps = "Insert into (InstrumentID, resultDate, LOTNUM, UCNAME, ExamName, Result, Unit, Status, RunNum)" & vbCrLf & _
        "Select '" & InstID(ctr) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "#,'" & lotNum & "','" & ucName & "','" & myResults2(3) & "'," & myResults2(5) & ",'" & myResults2(6) & "','0','" & RunNum & "';"
Next ctr
End Sub

Private Sub clearPublicVar()
Dim ctr As Integer
For ctr = 0 To 3
    Message(ctr) = ""
    TMessage(ctr) = ""
    AllMessage(ctr) = ""
    TotalMsgCount(ctr) = 0
    MsgCount(ctr) = 0
Next ctr
End Sub

Private Function getILPmsgType(mStr As String) As String
Dim tempStr As String
tempStr = Format(Mid(mStr, 3, 1), ">")
If InStr(1, "HPORLQ", tempStr) > 0 Then
    getILPmsgType = tempStr
Else
    getILPmsgType = "U"
End If
End Function

Private Function getASTMmsgType(mStr As String) As String
Dim tempStr As String
tempStr = mStr
tempStr = Mid(tempStr, InStr(1, tempStr, Chr(2)) + 2, 1)
tempStr = Format(tempStr, ">")
If InStr(1, "HPORLQ", tempStr) > 0 Then
    getASTMmsgType = tempStr
Else
    getASTMmsgType = "U"
End If
End Function

Private Function getAcTmsgType(mStr As String) As String
Dim tempStr As String
tempStr = Format(Mid(mStr, 3, 1), ">")
If InStr(1, "HPORLQ", tempStr) > 0 Then
    getAcTmsgType = tempStr
Else
    getAcTmsgType = "U"
End If
End Function

Private Function getCXSYSmsgType(mStr As String) As String
Dim tempStr() As String
tempStr = Split(mStr, ",")
Select Case Trim(tempStr(1)) & Trim(tempStr(2))
    Case "70201": getCXSYSmsgType = "H"
    Case "70203": getCXSYSmsgType = "R"
    Case "70205": getCXSYSmsgType = "T"
    Case "70207": getCXSYSmsgType = "LCAL"
    Case "70209": getCXSYSmsgType = "MCAL"
    Case "70211": getCXSYSmsgType = "RS"
    Case "70213": getCXSYSmsgType = "TU"
    Case "70221": getCXSYSmsgType = "Reagent Pack Header"
    Case "70223": getCXSYSmsgType = "Result for calibration"
    Case "70225": getCXSYSmsgType = "Expanded result for Calibration"
    Case "70227": getCXSYSmsgType = "End of reagent pack"
    Case "70281": getCXSYSmsgType = "Expanded result"
    Case "70283": getCXSYSmsgType = "Expanded multipoint calibration result"
    Case "70106": getCXSYSmsgType = "HQ"
    Case "70102": getCXSYSmsgType = "HQS"
    Case Else
End Select
End Function

Private Sub SendtoCom(mTrans As Integer, mStr As String, Optional mIndex As Integer = 0, Optional isTCP As Boolean = False, Optional SaveLogs As Boolean = True)
Dim tempStr As String
Screen.MousePointer = 11
tempStr = ""
If SaveLogs Then LogReceived mIndex
Select Case mTrans
    Case 1
        If Not isTCP Then
            mscMain(mIndex).Output = Chr(CInt(mStr))
        Else
            If blnConnected(mIndex) Then wskMain(mIndex).SendData Chr(CInt(mStr))
        End If
        Select Case mStr
            Case "1": DebugMode "<HOST(" & mIndex & ")>" & "SOH", mIndex
            Case "2": DebugMode "<HOST(" & mIndex & ")>" & "STX", mIndex
            Case "3": DebugMode "<HOST(" & mIndex & ")>" & "ETX", mIndex
            Case "4": DebugMode "<HOST(" & mIndex & ")>" & "EOT", mIndex
            Case "5": DebugMode "<HOST(" & mIndex & ")>" & "ENQ", mIndex
            Case "6": DebugMode "<HOST(" & mIndex & ")>" & "ACK", mIndex
            Case "15": DebugMode "<HOST(" & mIndex & ")>" & "NAK", mIndex
            Case "16": DebugMode "<HOST(" & mIndex & ")>" & "SYN", mIndex
        End Select
    Case 2
        If Not isTCP Then
            mscMain(mIndex).Output = mStr
        Else
            If blnConnected(mIndex) Then wskMain(mIndex).SendData mStr
        End If
        If MessageDef(mIndex).MessageFormat = "LH750" Then
            If InStr(1, mStr, Chr(3)) > 0 And Len(mStr) > 4 Then
                mStr = Mid(mStr, 1, InStr(1, mStr, Chr(3)) - 5) & Chr(3)
            End If
        End If
        If blnLogTrans And Len(Trim(mStr)) > 0 Then
            LogComTrans "<LMS> " & mStr, mIndex
            If Val(Mid(PluginVersion(mIndex), 1, InStr(1, PluginVersion(mIndex), ".") - 1)) = 3 Then
                LogComTrans MessageDef(mIndex).Mode, mIndex
            End If
        End If
End Select

Screen.MousePointer = 0
End Sub

Private Function SaveResult(msgHL7format As Variant, mIndex As Integer) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim strSql As String
Dim rstTemp As adodb.Recordset
Dim SampleNum As String
Dim rstSearch As New adodb.Recordset
Dim temps As String
Dim tempResultNum As String
Dim myResultValue As String
Dim SaveHeader As Boolean
Dim myTempTime As String
Dim tPatientName, tSpecimenID, tDate As String
SaveHeader = False
tPatientName = ""
tSpecimenID = ""
tDate = ""
On Error GoTo errFound
myTempTime = Format(Now, "HH:mm:ss")
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
If rstExam2(mIndex).RecordCount > 0 Then
rstExam2(mIndex).MoveFirst
myConnection.BeginTrans
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    If Len(ResultOtherInfo(3)) > 3 Then SampleNum = ResultOtherInfo(3) Else SampleNum = String(3 - Len(ResultOtherInfo(3)), "0") & ResultOtherInfo(3)
        If ProcessDateOnly = 1 Then
            If DBServerType = "MYSQL SERVER" Then
                temps = "Select * from tbLabInstrumentResults where InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and format(Resultdate,'mm/dd/yyyy') = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "' and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            Else
                temps = "Select * from tbLabInstrumentResults where InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and format(Resultdate,'mm/dd/yyyy') = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "' and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            End If
        Else
            If DBServerType = "MYSQL SERVER" Then
                temps = "Select * from tbLabInstrumentResults where InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and Resultdate = '" & Format(formatDT(myResults2(14), 3), "yyyy-mm-dd HH:mm:ss") & "' and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            Else
                
                If Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0")) = 1 Then
                    temps = "Select a.*, b.* from tbLabInstrumentResults a, tbLabInstrumentRValues b where a.ResultID = b.ResultID and a.InstrumentID = '" & _
                        InstID(mIndex) & "' and a.PatientName = '" & ResultOtherInfo(2) & "' and a.AccessionNumOrg = '" & _
                        ResultOtherInfo(6) & "' and format(a.Resultdate,'mm/dd/yyyy HH:mm') = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime & "' and b.ExamName = '" & myResults2(3) & "'"
                    
                        SaveResult = formatDT(myResults2(14), 3)
                Else
                    temps = "Select a.*, b.* from tbLabInstrumentResults a, tbLabInstrumentRValues b where a.ResultID = b.ResultID and a.InstrumentID = '" & _
                        InstID(mIndex) & "' and a.PatientName = '" & ResultOtherInfo(2) & "' and a.AccessionNumOrg = '" & _
                        ResultOtherInfo(6) & "' and format(a.Resultdate,'mm/dd/yyyy HH:mm') = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "' and b.ExamName = '" & myResults2(3) & "'"
                    
                    SaveResult = formatDT(myResults2(14), 3)
                End If
            End If
        End If
    Set rstSearch = myConnection.Execute(temps)
    'If saveStringResult Then myResultValue = "'" & IIf(Len(Trim(myResults2(5))) = 0, "0", myResults2(5)) & "'" Else myResultValue = IIf(Len(Trim(myResults2(5))) = 0, "0", myResults2(5))
    myResultValue = "'" & IIf(Len(Trim(myResults2(5))) = 0, "0", myResults2(5)) & "'"
    If rstSearch.RecordCount > 0 Then
        If ProcessDateOnly = 1 Then
            If DBServerType = "MYSQL SERVER" Then
                temps = "Update tbLabInstrumentResults SET Result = " & myResultValue & " " & vbCrLf & _
                    "where Status = '0' and InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and format(Resultdate,'mm/dd/yyyy') = #" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "# and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            Else
                temps = "Update tbLabInstrumentResults SET Result = " & myResultValue & " " & vbCrLf & _
                    "where Status = '0' and InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and format(Resultdate,'mm/dd/yyyy') = #" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "# and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            End If
        Else
            If DBServerType = "MYSQL SERVER" Then
                temps = "Update tbLabInstrumentResults SET Result = " & myResultValue & " " & vbCrLf & _
                    "where Status = '0' and InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and Resultdate = '" & Format(formatDT(myResults2(14), 3), "yyyy-mm-dd HH:mm:ss") & "' and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            Else
                temps = "Update tbLabInstrumentResults SET Result = " & myResultValue & " " & vbCrLf & _
                    "where Status = '0' and InstrumentID = '" & _
                    InstID(mIndex) & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNumOrg = '" & _
                    ResultOtherInfo(6) & "' and Resultdate = #" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss") & "# and ExamName = '" & myResults2(3) & "'"
                SaveResult = formatDT(myResults2(14), 3)
            End If
        End If
    Else
        If ProcessDateOnly = 1 Then
            If DBServerType = "MYSQL SERVER" Then
                temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, ExamName, Result, Unit, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, SortNum, Room, Age, Sex, Specimen, Doctor)" & vbCrLf & _
                "Select '" & InstID(mIndex) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "#,'" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
                ResultOtherInfo(8) & "'," & myResults2(1) & ",'" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "';"
                
                SaveResult = formatDT(myResults2(14), 3)
            Else
                temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, ExamName, Result, Unit, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, SortNum, Room, Age, Sex, Specimen, Doctor)" & vbCrLf & _
                "Select '" & InstID(mIndex) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy") & "#,'" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
                ResultOtherInfo(8) & "'," & myResults2(1) & ",'" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "';"
                
                SaveResult = formatDT(myResults2(14), 3)
            End If
        Else
            If DBServerType = "MYSQL SERVER" Then
                temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, ExamName, Result, Unit, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, SortNum, Room, Age, Sex, Specimen, Doctor)" & vbCrLf & _
                "Select '" & InstID(mIndex) & "','" & Format(formatDT(myResults2(14), 3), "yyyy-mm-dd HH:mm:ss") & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
                ResultOtherInfo(8) & "'," & myResults2(1) & ",'" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "';"
                
                SaveResult = formatDT(myResults2(14), 3)
            Else
                If Not SaveHeader Then
                    If Len(Trim(ResultOtherInfo(2))) = 0 Then
                        tPatientName = ResultOtherInfo(6)
                    Else
                        tPatientName = ResultOtherInfo(2)
                    End If
                    If Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0")) = 1 Then
                        temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, Room, Age, Sex, Specimen, Doctor, ResultID,Operator,Comments)" & vbCrLf & _
                        "Select '" & InstID(mIndex) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime & "#,'" & ResultOtherInfo(6) & "','" & tPatientName & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
                        ResultOtherInfo(8) & "','" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "','" & GenerateResultID(InstID(mIndex) & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime & ResultOtherInfo(6) & ResultOtherInfo(2)) & "','" & ResultOtherInfo(17) & "','" & ResultOtherInfo(18) & "';"
                        tPatientName = ResultOtherInfo(2)
                        tSpecimenID = ResultOtherInfo(6)
                        tDate = Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime
                    Else
                        temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, Status, ProfileExam, AccessionnumOrg, IdNum, BirthDate, Room, Age, Sex, Specimen, Doctor, ResultID,Operator, Comments)" & vbCrLf & _
                        "Select '" & InstID(mIndex) & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss") & "#,'" & ResultOtherInfo(6) & "','" & tPatientName & "','0','" & DefaultProfileID & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(7) & "','" & _
                        ResultOtherInfo(8) & "','" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(14) & "','" & GenerateResultID(InstID(mIndex) & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss") & ResultOtherInfo(6) & ResultOtherInfo(2)) & "','" & ResultOtherInfo(17) & "','" & ResultOtherInfo(18) & "';"
                        tPatientName = ResultOtherInfo(2)
                        tSpecimenID = ResultOtherInfo(6)
                        tDate = Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss")
                    End If
                    myConnection.Execute temps
                    SaveHeader = True
                End If
                
                If Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0")) = 1 Then
                    temps = "Insert into tbLabInstrumentRValues (ExamName, Result, Unit, SortNum, ResultID)" & vbCrLf & _
                    "Select '" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "'," & myResults2(1) & ",'" & GenerateResultID(InstID(mIndex) & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy ") & myTempTime & ResultOtherInfo(6) & ResultOtherInfo(2)) & "';"
                    
                    SaveResult = formatDT(myResults2(14), 3)
                Else
                    temps = "Insert into tbLabInstrumentRValues (ExamName, Result, Unit, SortNum, ResultID)" & vbCrLf & _
                    "Select '" & myResults2(3) & "'," & myResultValue & ",'" & myResults2(6) & "'," & myResults2(1) & ",'" & GenerateResultID(InstID(mIndex) & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm:ss") & ResultOtherInfo(6) & ResultOtherInfo(2)) & "';"
                    
                    SaveResult = formatDT(myResults2(14), 3)
                End If
            End If
        End If
    End If
    If Val(GetSetting("HostForms2_SA", "Settings", "SaveStringResult", "0")) = 1 Then
        myConnection.Execute temps
    Else
        If Len(Trim(myResults2(5))) > 0 And IsNumeric(myResults2(5)) And (Len(Trim(ResultOtherInfo(2))) > 0 Or Len(Trim(ResultOtherInfo(3))) > 0) Then myConnection.Execute temps
    End If
Set rstSearch = Nothing
Next ctr1
If Autoprint Then If Len(tPatientName) Then myConnection.Execute "Insert Into LabTempPrint (InstrumentID, SpecimenID, PatientName, Resultdate) select '" & InstID(mIndex) & "','" & tSpecimenID & "','" & tPatientName & "','" & tDate & "'"
myConnection.CommitTrans
End If
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 9: MsgBox "Error in conversion. Unable to process data.", vbOKOnly + vbCritical, "Conversion Error"
            Case Else: MsgBox Err.Number & " " & Err.Description, vbCritical + vbOKOnly, "Error"
        End Select
    End If
End Function


Private Function ReadTextFile(strPath As String) As String
    Dim ResultStream As Object
    On Error GoTo ErrTrap
'    Dim intFileNumber As Integer
'
'    If Dir(strPath) = "" Then Exit Function
'    intFileNumber = FreeFile
'    Open strPath For Input As #intFileNumber
'
'    ReadTextFile = Input(LOF(intFileNumber), #intFileNumber)
    Set ResultStream = fsoFiles.OpenTextFile(strPath)
    ReadTextFile = ResultStream.ReadAll
    ResultStream.Close
ErrTrap:

End Function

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

Public Function GetAvailableRequests(mQuery As String, mIndex As Integer) As String
Dim tempStr As String
Dim tempStr2 As String
Dim ArrSID() As String
Dim mySID As String
Dim ctr As Integer
Dim rstTemp As adodb.Recordset
tempStr2 = ""
mySID = ""
tempStr = "'" & Replace(mQuery, "|", "','") & "'"
ArrSID = Split(mQuery, "|")
tempStr = ""
For ctr = 0 To UBound(ArrSID)
    If ctr = 0 Then
        tempStr = "'" & SetSampleNumber("1", ArrSID(ctr)) & "'"
    Else
        tempStr = tempStr & ",'" & SetSampleNumber("1", ArrSID(ctr)) & "'"
    End If
Next ctr
'Set rstTemp = myConnection.Execute("select distinct a.SampleNumber, a.SID2, b.PeriodRun from tbLabInstrumentRequest2 a left outer join tbcolabexam b on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID where " & _
        "a.InstrumentID = '" & InstID(mIndex) & "' and HostID = '" & HostIDArr(mIndex) & "' and [status] in (0,1,2,4)" & " and (SampleNumber in (" & tempStr & ") or SID2 in (" & tempStr & "))")
Set rstTemp = myConnection.Execute("sp_GetInstRequestValidate '''" & HostIDArr(mIndex) & "''','" & Replace(tempStr, "'", "''") & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        mySID = ""
        For ctr = 0 To UBound(ArrSID)
            If Trim(rstTemp.Fields("SampleNumber").Value & "") & "-" & Trim(rstTemp.Fields("PeriodRun").Value & "") = SetSampleNumber("1", Trim(ArrSID(ctr))) & "-" & SetSampleNumber("2", Trim(ArrSID(ctr))) Or _
                Trim(rstTemp.Fields("SampleNumber").Value & "") & "-" & Trim(rstTemp.Fields("PeriodRun").Value & "") = SetSampleNumber("1", Trim(ArrSID(ctr))) & "-" Then
                If IIf(Trim(rstTemp.Fields("PeriodRun").Value & "") = "", "0", Trim(rstTemp.Fields("PeriodRun").Value & "")) = "0" Then
                    mySID = rstTemp.Fields("SampleNumber").Value & ""
                Else
                    If Trim(rstTemp.Fields("PeriodRun").Value & "") = "" Then
                        mySID = rstTemp.Fields("SampleNumber").Value & "-0"
                    Else
                        mySID = rstTemp.Fields("SampleNumber").Value & "-" & Trim(rstTemp.Fields("PeriodRun").Value & "")
                    End If
                End If
                Exit For
            ElseIf Trim(rstTemp.Fields("SID2").Value & "") = Trim(ArrSID(ctr)) Then
                mySID = rstTemp.Fields("SID2").Value & ""
                Exit For
            End If
        Next ctr
        If Len(Trim(tempStr2)) = 0 Then
            tempStr2 = mySID
        Else
            If Len(Trim(mySID)) > 0 Then
                tempStr2 = tempStr2 & "|" & mySID
            End If
        End If
        rstTemp.MoveNext
    Loop
End If
If Left(tempStr2, 1) = "|" Then
    tempStr2 = Mid(tempStr2, 2)
End If
If Right(tempStr2, 1) = "|" Then
    tempStr2 = Mid(tempStr2, 1, Len(tempStr2) - 1)
End If
GetAvailableRequests = tempStr2
End Function

Public Sub ProcessRerun(mIndex As Integer)
'If Len(myQueryRequests) = 0 Then
'    myQueryRequests = GetRerun(HostIDArr(PortIndex))
'    myQueryRequests = Replace(myQueryRequests, "||", "|")
'    SendtoCom 1, mSOH, mIndex
'    WaitAck = True
'    SendMode = True
'    ReceiveMode = False
'    Requestsent =  False
'    DebugModeVal = True
'    DebugMode "Line Bid Send Rerun Start"
'    DebugModeVal = False
'End If
End Sub

Private Sub DebugMode(mReceived As String, mIndex As Integer)
If Val(GetSetting("ComSet", "Settings", "DebugMode", "0")) Then
    displayresults mReceived
    displayresults "QR: " & myQueryRequests(mIndex)
    displayresults "RM:" & Bool2Int(ReceiveMode(mIndex)) & " SM:" & Bool2Int(SendMode(mIndex)) & " AC:" & Bool2Int(Acked(mIndex)) & _
    " WA:" & Bool2Int(WaitAck(mIndex)) & " WE:" & Bool2Int(waitEot(mIndex)) & " RS:" & Bool2Int(RequestSent(mIndex))
    displayresults "-------------------------"
End If
End Sub

Private Function VariableValues(mReceived As String, mIndex As Integer) As String
Dim tempStr As String
    tempStr = "Received: " & mReceived & vbCrLf & _
    "QR: " & myQueryRequests(mIndex) & vbCrLf & _
    "RM:" & Bool2Int(ReceiveMode(mIndex)) & " SM:" & Bool2Int(SendMode(mIndex)) & " AC:" & Bool2Int(Acked(mIndex)) & _
    " WA:" & Bool2Int(WaitAck(mIndex)) & " WE:" & Bool2Int(waitEot(mIndex)) & " RS:" & Bool2Int(RequestSent(mIndex)) & _
    "-------------------------"
VariableValues = tempStr
End Function

Private Function Bool2Int(mBool As Boolean) As Integer
If mBool Then
    Bool2Int = 1
Else
    Bool2Int = 0
End If
End Function

Public Sub SendRequest(mSampleNumber As String)
Dim mIndex As Integer
Dim mIsTcp As Boolean
For mIndex = 0 To 3
    If GetSetting("ComSet", "Control " & mIndex + 1, "TransMode", "DISABLED") <> "DISABLED" And Val(Mid(PluginVersion(mIndex), 1, InStr(1, PluginVersion(mIndex), ".") - 1)) < 3 Then
        If Len(mSampleNumber) > 0 And Len(myQueryRequests(mIndex)) = 0 Then
            If GetSetting("ComSet", "Control " & mIndex + 1, "TransMode", "DISABLED") = "TCP/IP" Then
                mIsTcp = True
            Else
                mIsTcp = False
            End If
            If Not MessageDef(mIndex) Is Nothing Then
                If MessageDef(mIndex).MessageFormat = "LXSYS" Or MessageDef(mIndex).MessageFormat = "CXSYS" Then 'Send Mode
                    If Not RequestSent(mIndex) And Not WaitAck(mIndex) Then
                        SendMode(mIndex) = True
                        myQueryRequests(mIndex) = mSampleNumber
                        SendtoCom 2, cEOT(mIndex), mIndex, mIsTcp
                        SendtoCom 2, cSOH(mIndex), mIndex, mIsTcp
                        WaitAck(mIndex) = True
                        DebugMode "Line Bid Send", mIndex
                    End If
                ElseIf MessageDef(mIndex).MessageFormat = "ASTM" Then
                        SendMode(mIndex) = True
                        myQueryRequests(mIndex) = mSampleNumber
                        WaitAck(mIndex) = True
                        SendtoCom 2, cENQ(mIndex), mIndex, mIsTcp
                End If
            End If
        End If
    ElseIf GetSetting("ComSet", "Control " & mIndex + 1, "TransMode", "DISABLED") <> "DISABLED" And Val(Mid(PluginVersion(mIndex), 1, InStr(1, PluginVersion(mIndex), ".") - 1)) = 3 Then
    
    End If
Next mIndex
End Sub

Private Sub SetConstant(mIndex As Integer)
On Error GoTo errFound

cSOH(mIndex) = Chr(mSOH)
cSTX(mIndex) = Chr(mSTX)
cETX(mIndex) = Chr(mETX)
cEOT(mIndex) = Chr(mEOT)
cENQ(mIndex) = Chr(mENQ)
cACK(mIndex) = Chr(mACK)
cNAK(mIndex) = Chr(mNAK)
cSYN(mIndex) = Chr(mSYN)

cSOH(mIndex) = MessageDef(mIndex).SOH
cSTX(mIndex) = MessageDef(mIndex).STX
cETX(mIndex) = MessageDef(mIndex).ETX
cEOT(mIndex) = MessageDef(mIndex).eot
cENQ(mIndex) = MessageDef(mIndex).enq
cACK(mIndex) = MessageDef(mIndex).Ack
cNAK(mIndex) = MessageDef(mIndex).nak
cSYN(mIndex) = MessageDef(mIndex).SYN
errFound:
    If Err.Number <> 0 Then
        Err.Clear
        Resume Next
    End If
End Sub

Private Function ArrayMessage_Get(mIndex As Integer) As Variant
Dim tempStr() As String
Select Case mIndex
    Case 0
        tempStr = arrMsg0
    Case 1
        tempStr = arrMsg1
    Case 2
        tempStr = arrMsg2
    Case 3
        tempStr = arrMsg3
End Select
ArrayMessage_Get = tempStr
End Function

Private Function ArrayMessage_Idx(mIndex As Integer, ArrIndex As Integer) As String
Dim tempStr As String
Select Case mIndex
    Case 0
        tempStr = arrMsg0(ArrIndex)
    Case 1
        tempStr = arrMsg1(ArrIndex)
    Case 2
        tempStr = arrMsg2(ArrIndex)
    Case 3
        tempStr = arrMsg3(ArrIndex)
End Select
ArrayMessage_Idx = tempStr
End Function

Private Sub ArrayMessage_Set(mIndex As Integer, mValue As String, mDelimiter As String)
Select Case mIndex
    Case 0
        If Len(mValue) > 0 Then
            arrMsg0 = Split(mValue, mDelimiter)
        Else
            arrMsg0 = Split("|||", "|")
        End If
    Case 1
        If Len(mValue) > 0 Then
            arrMsg1 = Split(mValue, mDelimiter)
        Else
            arrMsg1 = Split("|||", "|")
        End If
    Case 2
        If Len(mValue) > 0 Then
            arrMsg2 = Split(mValue, mDelimiter)
        Else
            arrMsg2 = Split("|||", "|")
        End If
    Case 3
        If Len(mValue) > 0 Then
            arrMsg3 = Split(mValue, mDelimiter)
        Else
            arrMsg3 = Split("|||", "|")
        End If
End Select
End Sub

Public Sub ResultFileReader(mIndex As Integer)
Dim mFilename As String
Dim mFullPath As String
Dim ResultString  As String
Dim ResultStream  As Object
If GetSetting("ComSet", "Control " & mIndex + 1, "TransMode", "SERIAL") = "FILE READER" Then
    mFilename = Dir(GetSetting("ComSet", "Control " & mIndex + 1, "FileReaderPath", "") & "*" & GetSetting("ComSet", "Control " & mIndex + 1, "FileReaderExt", ".txt"), vbDirectory)
    If Len(mFilename) > 0 Then
        mFullPath = GetSetting("ComSet", "Control " & mIndex + 1, "FileReaderPath", "") & mFilename
        Set ResultStream = fsoFiles.OpenTextFile(mFullPath)
        ResultString = ResultStream.ReadAll
        ResultStream.Close
        processData ResultString, mIndex
        fsoFiles.DeleteFile mFullPath, True
    End If
End If
End Sub

Private Sub LogReceived(mIndex As Integer)
If blnLogTrans Then
    If Len(Trim(ReceiveLog(mIndex))) > 0 Then
        If MessageDef(mIndex).MessageFormat = "LH750" Then
            If InStr(1, ReceiveLog(mIndex), Chr(3)) > 0 And Len(ReceiveLog(mIndex)) > 4 Then
                ReceiveLog(mIndex) = Mid(ReceiveLog(mIndex), 1, InStr(1, ReceiveLog(mIndex), Chr(3)) - 5) & Chr(3)
            End If
        End If
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cSOH(mIndex), "<SOH>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cSTX(mIndex), "<STX>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cETX(mIndex), "<ETX>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cEOT(mIndex), "<EOT>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cENQ(mIndex), "<ENQ>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cACK(mIndex), "<ACK>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cNAK(mIndex), "<NAK>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), cSYN(mIndex), "<SYN>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), Chr(13), "<CR>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), Chr(10), "<LF>")
        ReceiveLog(mIndex) = Replace(ReceiveLog(mIndex), Chr(16), "<DLE>")
        LogComTrans "<DMS> " & ReceiveLog(mIndex), mIndex
        ReceiveLog(mIndex) = ""
    End If
End If
End Sub

Private Sub wskMain_Close(Index As Integer)
    blnConnected(Index) = False
End Sub

Private Sub wskMain_Connect(Index As Integer)
    blnConnected(Index) = True
End Sub

Private Sub wskMain_ConnectionRequest(Index As Integer, ByVal requestID As Long)
    wskMain(Index).Close
    wskMain(Index).Accept requestID
    blnConnected(Index) = True
End Sub

Private Sub wskMain_DataArrival(Index As Integer, ByVal bytesTotal As Long)
Dim InBuffx(0 To 4) As String
wskMain(Index).GetData InBuffx(Index), vbString, bytesTotal
ReceiveData Index, InBuffx(Index), True
End Sub

' Reformatted VB6 Subroutine: ReceiveData
' Original logic preserved; full formatting and indentation for readability.
Private Sub ReceiveData(Index As Integer, mess As String, Optional isTCPIP As Boolean = False)
    Dim InBuff(0 To 4) As String
    Dim rstTemp As adodb.Recordset
    Dim dateStart(0 To 4) As Date
    Dim tempStr As String
    Dim tempStr2 As String
    Dim startPos As Long, endPos As Long
    Dim patientData As String
    
    InBuff(Index) = mess
    
    
    
    If MessageDef(Index).InstrumentID = "LH9" Then
        
        Screen.MousePointer = 11
        lastError(Index) = ""
        
        ReceiveLog(Index) = ReceiveLog(Index) & InBuff(Index)
        
        HandleInput InBuff(Index), Index, isTCPIP
        
        InBuff(Index) = ""
        Screen.MousePointer = 0
        
    Else

        If Val(GetSetting("ComSet", "Control " & Index + 1, "FullHandshake", "0")) = 0 Then

            If LoopBack Then
                lastError(Index) = ""
                displayresults InBuff(Index)
                SendtoCom 2, InBuff(Index), Index, isTCPIP
                InBuff(Index) = ""
            Else
                Screen.MousePointer = 11
                lastError(Index) = ""
                ReceiveLog(Index) = ReceiveLog(Index) & InBuff(Index)

                If InBuff(Index) = Chr(5) Then
                    SendtoCom 2, cACK(Index), Index, isTCPIP
                Else
                    If InBuff(Index) = Chr(10) Then SendtoCom 2, cACK(Index), Index, isTCPIP
                    HandleInput InBuff(Index), Index, isTCPIP
                End If

                InBuff(Index) = ""
                Screen.MousePointer = 0
            End If
        Else
            If LoopBack Then
                lastError(Index) = ""
                displayresults InBuff(Index), , True
                SendtoCom 2, InBuff(Index), Index, isTCPIP
                InBuff(Index) = ""

            ElseIf Val(Mid(PluginVersion(Index), 1, InStr(1, PluginVersion(Index), ".") - 1)) = 2 And Not LoopBack Then

                ReceiveLog(Index) = ReceiveLog(Index) & InBuff(Index)
                AllMessage(Index) = MessageDef(Index).HandleInput(InBuff(Index))

                '-------------------------------------------------------------------------
                If Len(Trim(mRequestData(Index))) > 0 Then
                    If InStr(1, mRequestData(Index), Chr(244)) > 0 Then
                        SendtoCom 2, Mid(mRequestData(Index), 1, InStr(1, mRequestData(Index), Chr(244))), Index, isTCPIP
                        mRequestData(Index) = Mid(mRequestData(Index), InStr(1, mRequestData(Index), Chr(244)) + 1)
                    Else
                        SendtoCom 2, mRequestData(Index), Index, isTCPIP
                        mRequestData(Index) = ""
                    End If
                End If
                '-------------------------------------------------------------------------

                If Len(MessageDef(Index).ProcessedSampleID) > 0 Then
                    myConnection.Execute "sp_RequestValues_Update '" & SetSampleNumber("1", MessageDef(Index).ProcessedSampleID) & "','2','" & UserID & "','" & HostIDArr(Index) & "',''"
                    myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(Index) & "','" & SetSampleNumber("1", MessageDef(Index).ProcessedSampleID) & "','" & MessageDef(Index).ProcessedCassNum & "','" & MessageDef(Index).ProcessedCassPos & "','2','" & SetSampleNumber("2", MessageDef(Index).ProcessedSampleID) & "'"

                    If isResultVisible Then RefreshSearchResultMain MessageDef(Index).ProcessedSampleID
                    MessageDef(Index).ProcessedSampleID = ""
                End If
                '-------------------------------------------------------------------------

                If MessageDef(Index).HasQuery And MessageDef(Index).ClearToSend Then
                    If MessageDef(Index).CurrentSampleIDCount = 1 Then
                        tempStr2 = MessageDef(Index).CurrentQryRequest
                        MessageDef(Index).SetSampleIDValues = GetSampleRequest(tempStr2, HostIDArr(Index), InstID(Index))
                        mRequestData(Index) = MessageDef(Index).RequestToSend

                        If Len(Trim(mRequestData(Index))) > 0 Then
                            If InStr(1, mRequestData(Index), Chr(244)) > 0 Then
                                SendtoCom 2, Mid(mRequestData(Index), 1, InStr(1, mRequestData(Index), Chr(244))), Index, isTCPIP
                                mRequestData(Index) = Mid(mRequestData(Index), InStr(1, mRequestData(Index), Chr(244)) + 1)
                            Else
                                SendtoCom 2, mRequestData(Index), Index, isTCPIP
                                mRequestData(Index) = ""
                            End If
                        End If

                        MessageDef(Index).CurrentQryRequest = ""
                    Else
                        SendtoCom 2, AllMessage(Index), Index, isTCPIP
                    End If
                Else
                    SendtoCom 2, AllMessage(Index), Index, isTCPIP
                End If
                '-------------------------------------------------------------------------

                If MessageDef(Index).HasResult Then
                    processData MessageDef(Index).RawData, Index
                    MessageDef(Index).HasResult = False
                    ' NOTE: original had 'MessageDef(Index).RawData True' which looks incorrect; left unchanged here
                    AllMessage(Index) = ""
                End If
                '-------------------------------------------------------------------------

            ElseIf Val(Mid(PluginVersion(Index), 1, InStr(1, PluginVersion(Index), ".") - 1)) = 3 And Not LoopBack Then

                ReceiveLog(Index) = ReceiveLog(Index) & InBuff(Index)
                AllMessage(Index) = AllMessage(Index) + InBuff(Index)

                If InStr(1, MessageDef(Index).StopCodes, Right(ReceiveLog(Index), 1)) > 0 Then
                    LogReceived Index
                    MessageDef(Index).HandleInput AllMessage(Index)
                    AllMessage(Index) = ""
                End If

                Select Case MessageDef(Index).Mode
                Case 1 'Receive Mode
                    If MessageDef(Index).HasReply Then
                        SendtoCom 2, MessageDef(Index).Reply, Index, isTCPIP, False
                    End If
                    If MessageDef(Index).HasResult Then
                        processData MessageDef(Index).RawData, Index
                        ' NOTE: original had 'MessageDef(Index).RawData True' which looks incorrect; left unchanged
                        AllMessage(Index) = ""
                    End If
                    If MessageDef(Index).HasQuery Then
                        MessageDef(Index).SetSampleIDValues = GetSampleRequest(tempStr2, HostIDArr(Index), InstID(Index), , True)
                    End If
                Case 3 'Send Mode
                    If MessageDef(Index).HasReply Then
                        SendtoCom 2, MessageDef(Index).Reply, Index, isTCPIP, False
                    End If
                Case 2 'Standby Send Mode
                    If MessageDef(Index).HasReply Then
                        SendtoCom 2, MessageDef(Index).Reply, Index, isTCPIP, False
                    End If
                Case Else 'Else 0 / Standby Receive Mode
                    If MessageDef(Index).HasReply Then
                        SendtoCom 2, MessageDef(Index).Reply, Index, isTCPIP, False
                    End If
                End Select

            Else

                Screen.MousePointer = 11
                lastError(Index) = ""
                ReceiveLog(Index) = ReceiveLog(Index) & InBuff(Index)

                If MessageDef(Index).MessageFormat = "STKS" Then

                    If ProcessedResult(Index) And InBuff(Index) = Chr(22) Then
                        ProcessedResult(Index) = False
                        ReceiveMode(Index) = False
                        SendMode(Index) = False
                        InBuff(Index) = ""
                        SendtoCom 2, cACK(Index), Index, isTCPIP
                    End If

                    If InBuff(Index) = Chr(22) Then
                        SendtoCom 2, cSYN(Index), Index, isTCPIP
                        ReceiveMode(Index) = True
                        SendMode(Index) = False
                        ProcessedResult(Index) = False
                        WaitBlockCount(Index) = True
                    End If

                    If ReceiveMode(Index) Then
                        Screen.MousePointer = 11

                        If InBuff(Index) = Chr(5) Or InBuff(Index) = Chr(3) Then
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            HandleInput InBuff(Index), Index, isTCPIP
                        ElseIf InBuff(Index) = Chr(22) Then
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            HandleInput InBuff(Index), Index, isTCPIP
                        ElseIf WaitBlockCount(Index) Then
                            WaitBlockCount(Index) = False
                            HandleInput InBuff(Index), Index, isTCPIP
                        Else
                            HandleInput InBuff(Index), Index, isTCPIP
                        End If

                        InBuff(Index) = ""
                        Screen.MousePointer = 0
                    End If

                ElseIf MessageDef(Index).MessageFormat = "LH750" Then

                    If ProcessedResult(Index) And InBuff(Index) = Chr(22) Then
                        ProcessedResult(Index) = False
                        ReceiveMode(Index) = False
                        SendMode(Index) = False
                        InBuff(Index) = ""
                        LogReceived Index
                        SendtoCom 2, cACK(Index), Index, isTCPIP
                    End If

                    If InBuff(Index) = Chr(22) Then
                        LogReceived Index
                        SendtoCom 2, cSYN(Index), Index, isTCPIP
                        ReceiveMode(Index) = True
                        SendMode(Index) = False
                        ProcessedResult(Index) = False
                        WaitBlockCount(Index) = True
                    End If

                    If InBuff(Index) = Chr(6) Or InBuff(Index) = Chr(16) Then
                        LogReceived Index
                    End If

                    If ReceiveMode(Index) Then
                        Screen.MousePointer = 11

                        If InBuff(Index) = Chr(5) Or InBuff(Index) = Chr(3) Then
                            LogReceived Index
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            HandleInput InBuff(Index), Index, isTCPIP
                        ElseIf InBuff(Index) = Chr(22) Then
                            LogReceived Index
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            HandleInput InBuff(Index), Index, isTCPIP
                        ElseIf WaitBlockCount(Index) Then
                            WaitBlockCount(Index) = False
                            HandleInput InBuff(Index), Index, isTCPIP
                        Else
                            HandleInput InBuff(Index), Index, isTCPIP
                        End If

                        InBuff(Index) = ""
                        Screen.MousePointer = 0
                    End If

                Screen.MousePointer = 0

                ElseIf MessageDef(Index).MessageFormat = "ASTM" Then 'Receive

                    Screen.MousePointer = 11
                    lastError(Index) = ""

                    If InBuff(Index) = cENQ(Index) Then
                        If Not SendMode(Index) Then
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            HandleInput InBuff(Index), Index, isTCPIP

                            If Not WaitAck(Index) Then
                                SendMode(Index) = False
                                ReceiveMode(Index) = True
                                waitEot(Index) = True
                            Else
                                WaitAck(Index) = False
                                SendMode(Index) = False
                                ReceiveMode(Index) = True
                                waitEot(Index) = True
                            End If

                            DebugMode "<M>: ENQ", Index
                        End If

                    ElseIf InBuff(Index) = cNAK(Index) Then
                        If Not SendMode(Index) Then
                            SendMode(Index) = False
                            ReceiveMode(Index) = False
                            WaitAck(Index) = False
                            Syned(Index) = True
                            AllMessage(Index) = ""
                            TMessage(Index) = ""
                            DebugMode "<M>: NAK", Index
                        End If

                    ElseIf InBuff(Index) = cEOT(Index) Then
                        If Not SendMode(Index) Then
                            HandleInput InBuff(Index), Index, isTCPIP
                            If waitEot(Index) Then
                                waitEot(Index) = False
                                DebugMode "<M>: EOT", Index
                            End If
                        End If

                    ElseIf InBuff(Index) = cACK(Index) Then
                        If Not SendMode(Index) Then
                            HandleInput InBuff(Index), Index, isTCPIP
                            If WaitAck(Index) Then
                                WaitAck(Index) = False
                                SendMode(Index) = True
                                ReceiveMode(Index) = False
                                DebugMode "<M>: ACK", Index
                            End If
                        End If

                    Else
                        If ReceiveMode(Index) Then
                            HandleInput InBuff(Index), Index, isTCPIP
                        End If
                    End If

                    Screen.MousePointer = 0

                ElseIf MessageDef(Index).MessageFormat = "LXSYS" Or MessageDef(Index).MessageFormat = "CXSYS" Then 'Receive Mode

                    Screen.MousePointer = 11
                    lastError(Index) = ""

                    Select Case InBuff(Index)
                    Case Chr(1) 'SOH
                        If blnLogTrans Then
                            LogComTrans "<DMS> <SOH>", Index
                        End If

                        waitEot(Index) = False
                        WaitAck(Index) = True
                        waitSoh(Index) = False
                        Acked(Index) = True
                        ReceiveMode(Index) = True
                        SendMode(Index) = False
                        SendtoCom 2, cACK(Index), Index, isTCPIP

                        DebugMode "SOH", Index

                    Case Chr(4)  'EOT
                        DebugMode "EOT", Index
                        If blnLogTrans Then
                            LogComTrans "<DMS> <EOT>", Index
                        End If

                        If Len(myQueryRequests(Index)) > 0 And Not waitEot(Index) Then
                            SendMode(Index) = True
                            ReceiveMode(Index) = False
                            RequestSent(Index) = False

                        ElseIf Len(myQueryRequests(Index)) > 0 And WaitAck(Index) And waitEot(Index) Then
                            SendMode(Index) = True
                            ReceiveMode(Index) = False
                            RequestSent(Index) = False

                        ElseIf Len(myQueryRequests(Index)) = 0 Then
                            waitEot(Index) = False
                            WaitAck(Index) = False
                            waitSoh(Index) = False
                            Acked(Index) = False
                            ReceiveMode(Index) = False
                            SendMode(Index) = False
                            RequestSent(Index) = False
                            ProcessRerun Index
                        End If

                    Case Chr(6), Chr(3) 'ACK,ETX
                        DebugMode "ACK", Index
                        If blnLogTrans Then
                            LogComTrans "<DMS> " & InBuff(Index), Index
                        End If

                        If SendMode(Index) And WaitAck(Index) Then
                            Acked(Index) = True
                            WaitAck(Index) = False

                            If RequestSent(Index) Then
                                SendtoCom 2, cEOT(Index), Index, isTCPIP
                                SendMode(Index) = False
                                ReceiveMode(Index) = True
                                Acked(Index) = False
                                RequestSent(Index) = False
                                waitEot(Index) = True
                            End If
                        End If

                    Case Chr(21) 'NAK
                        If blnLogTrans Then
                            LogComTrans "<DMS> <NAK>", Index
                        End If
                        SendMode(Index) = False
                        ReceiveMode(Index) = True
                        WaitAck(Index) = False
                        Nacked(Index) = True
                        AllMessage(Index) = ""
                        TMessage(Index) = ""
                        SendtoCom 2, cEOT(Index), Index, isTCPIP

                        If Len(Trim(myQueryRequests(Index))) > 0 Then
                            myQueryRequests(Index) = Mid(myQueryRequests(Index), InStr(1, myQueryRequests(Index), "|") + 1)
                        End If

                        DebugMode "NAK", Index

                    Case Chr(5) 'ENQ
                        If blnLogTrans Then
                            LogComTrans "<DMS> <ENQ>", Index
                        End If
                        SendtoCom 2, cACK(Index), Index, isTCPIP
                        HandleInput InBuff(Index), Index, isTCPIP
                        DebugMode "ENQ", Index

                    Case Chr(13)
                        If ReceiveMode(Index) Then HandleInput InBuff(Index), Index, isTCPIP

                        If Acked(Index) Then
                            SendtoCom 2, cETX(Index), Index, isTCPIP
                            Acked(Index) = False
                        Else
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            Acked(Index) = True
                        End If

                        DebugMode AllMessage(Index), Index

                    Case Else
                        If ReceiveMode(Index) Then HandleInput InBuff(Index), Index, isTCPIP
                    End Select

                    Screen.MousePointer = 0

                ElseIf MessageDef(Index).MessageFormat = "KERMIT" Then
                    HandleInput InBuff(Index), Index, isTCPIP
                    Screen.MousePointer = 0

                ElseIf MessageDef(Index).MessageFormat = "URISED" Then
                    HandleInput InBuff(Index), Index, isTCPIP
                    Screen.MousePointer = 0

                ElseIf MessageDef(Index).MessageFormat = "ADVIA" Then
                    HandleInput InBuff(Index), Index, isTCPIP
                    Screen.MousePointer = 0

                ElseIf MessageDef(Index).MessageFormat = "STXETX" Then

                    If mscMain(Index).InputLen = 1 And isTCPIP = False Then
                        If InBuff(Index) = Chr(6) Or InBuff(Index) = Chr(5) Or InBuff(Index) = Chr(4) Or _
                           InBuff(Index) = Chr(29) Or InBuff(Index) = Chr(30) Or InBuff(Index) = Chr(23) Or InBuff(Index) = Chr(10) Then

                            cACK(Index) = MessageDef(Index).Ack(InBuff(Index))
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            cACK(Index) = MessageDef(Index).Ack
                        End If

                        HandleInput InBuff(Index), Index, isTCPIP

                        If Len(myQueryRequests(Index)) > 0 And WaitAck(Index) Then
                            cACK(Index) = MessageDef(Index).Ack
                            SendtoCom 2, cACK(Index), Index, isTCPIP
                            WaitAck(Index) = False
                            SendMode(Index) = True
                        Else
                            myQueryRequests(Index) = ""
                            WaitAck(Index) = False
                            SendMode(Index) = False
                        End If

                    Else
                        tempStr = MessageDef(Index).HandleInput(InBuff(Index))

                        If Len(tempStr) > 0 Then
                            If MessageDef(Index).HasQuery Then
                                If MessageDef(Index).CurrentSampleIDCount = 1 Then
                                    tempStr2 = MessageDef(Index).CurrentSampleID
                                    MessageDef(Index).SetSampleIDValues = GetSampleRequest(tempStr2, HostIDArr(Index), InstID(Index))
                                    SendtoCom 2, tempStr, Index, isTCPIP
                                    tempStr = ""
                                Else
                                    SendtoCom 2, tempStr, Index, isTCPIP
                                    tempStr = ""
                                End If
                            Else
                                SendtoCom 2, tempStr, Index, isTCPIP
                                tempStr = ""
                            End If
                        End If

                        If MessageDef(Index).HasResult Then
                            processData MessageDef(Index).RawData, Index
                            StrHostQuery(Index) = ""
                            AllMessage(Index) = ""
                        End If
                    End If

                    Screen.MousePointer = 0
                End If

                '-------------------------------------------------------------------------------------
                If SendMode(Index) Then

                    If MessageDef(Index).MessageFormat = "STKS" Then
                        If WaitEnq(Index) Then
                            If InBuff(Index) = Chr(5) Then
                                SendMode(Index) = True
                                dFilename = Dir(GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(Index) & "_*.txt")
                                mRequestData(Index) = ReadTextFile(GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                                mRequestData(Index) = Mid(mRequestData(Index), 1, 266)
                                SendtoCom 2, Left(mRequestData(Index), 2), Index, isTCPIP
                                WaitEnq(Index) = False
                                WaitAck(Index) = True
                            ElseIf InBuff(Index) = Chr(22) Then
                                Syned(Index) = True
                                WaitEnq(Index) = False
                                SendMode(Index) = False
                                dFilename = ""
                            End If

                        ElseIf WaitAck(Index) Then
                            If Not RequestSent(Index) Then
                                SendtoCom 2, Mid(mRequestData(Index), 3), Index, isTCPIP
                                RequestSent(Index) = True
                                WaitAck(Index) = True
                            Else
                                SendtoCom 2, cENQ(Index), Index, isTCPIP
                                If Len(Trim(dFilename)) > 0 Then
                                    fsoFiles.DeleteFile GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                                End If
                                dFilename = ""
                                RequestSent(Index) = False
                                WaitAck(Index) = False
                                WaitEnq(Index) = False
                                Syned(Index) = False
                                SendMode(Index) = False
                            End If
                        End If

                    ElseIf MessageDef(Index).MessageFormat = "LH750" Then
                        If WaitEnq(Index) Then
                            If InBuff(Index) = Chr(5) Then
                                LogReceived Index
                                SendMode(Index) = True
                                dFilename = Dir(GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(Index) & "_*.txt")
                                mRequestData(Index) = ReadTextFile(GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                                mRequestData(Index) = Mid(mRequestData(Index), 1, 266)
                                SendtoCom 2, Left(mRequestData(Index), 2), Index, isTCPIP
                                WaitEnq(Index) = False
                                WaitAck(Index) = True
                            ElseIf InBuff(Index) = Chr(22) Then
                                LogReceived Index
                                Syned(Index) = True
                                WaitEnq(Index) = False
                                SendMode(Index) = False
                                dFilename = ""
                            End If

                        ElseIf WaitAck(Index) Then
                            If Not RequestSent(Index) Then
                                LogReceived Index
                                SendtoCom 2, Mid(mRequestData(Index), 3), Index, isTCPIP
                                RequestSent(Index) = True
                                WaitAck(Index) = True
                            Else
                                LogReceived Index
                                SendtoCom 2, cENQ(Index), Index, isTCPIP
                                If Len(Trim(dFilename)) > 0 Then
                                    fsoFiles.DeleteFile GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                                End If
                                dFilename = ""
                                RequestSent(Index) = False
                                WaitAck(Index) = False
                                WaitEnq(Index) = False
                                Syned(Index) = False
                                SendMode(Index) = False
                            End If
                        End If

                    ElseIf MessageDef(Index).MessageFormat = "ASTM" Then
                        If QueryMode(Index) Then
                            If Not WaitAck(Index) Then
                                If ctrMsg(Index) = UBound(ArrayMessage_Get(Index)) Then
                                    SendtoCom 2, cEOT(Index), Index, isTCPIP

                                    Do While Len(myQueryRequests(Index)) > 0
                                        If InStr(1, myQueryRequests(Index), "|") > 0 Then
                                            myConnection.Execute ("sp_RequestValues_Update '" & _
                                                Mid(myQueryRequests(Index), 1, InStr(1, myQueryRequests(Index), "|") - 1) & "'" & _
                                                ", '2','" & UserID & "','" & HostIDArr(Index) & "',''")
                                            myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(Index) & "','" & _
                                                SetSampleNumber("1", Trim(Mid(myQueryRequests(Index), 1, InStr(1, myQueryRequests(Index), "|") - 1))) & "','','','2','" & SetSampleNumber("2", Trim(Mid(myQueryRequests(Index), 1, InStr(1, myQueryRequests(Index), "|") - 1))) & "'"
                                            If isResultVisible Then RefreshSearchResultMain Trim(Mid(myQueryRequests(Index), 1, InStr(1, myQueryRequests(Index), "|") - 1))
                                            SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstID(Index) & "||" & Trim(Mid(myQueryRequests(Index), 1, InStr(1, myQueryRequests(Index), "|") - 1))
                                            myQueryRequests(Index) = Mid(myQueryRequests(Index), InStr(1, myQueryRequests(Index), "|") + 1)
                                        Else
                                            myConnection.Execute ("sp_RequestValues_Update '" & myQueryRequests(Index) & "'" & _
                                                ", '2','" & UserID & "','" & HostIDArr(Index) & "',''")
                                            myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(Index) & "','" & _
                                                SetSampleNumber("1", Trim(myQueryRequests(Index))) & "','','','2','" & SetSampleNumber("2", Trim(myQueryRequests(Index))) & "'"
                                            If isResultVisible Then RefreshSearchResultMain Trim(myQueryRequests(Index))
                                            SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstID(Index) & "||" & Trim(myQueryRequests(Index))
                                            myQueryRequests(Index) = ""
                                        End If
                                    Loop

                                    mRequestData(Index) = ""
                                    ctrMsg(Index) = 0
                                    SendMode(Index) = False
                                    ReceiveMode(Index) = True
                                Else
                                    SendtoCom 2, ArrayMessage_Idx(Index, ctrMsg(Index)) & vbLf, Index, isTCPIP
                                    WaitAck(Index) = True
                                    ctrMsg(Index) = ctrMsg(Index) + 1
                                End If
                            End If

                        Else
                            If WaitAck(Index) Then
                                If InBuff(Index) = Chr(6) Then
                                    If Not ProcessRequest(Index) Then
                                        dFilename = Dir(GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & HostIDArr(Index) & "_*.txt")
                                        mRequestData(Index) = ReadTextFile(GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename)
                                        ArrayMessage_Set Index, mRequestData(Index), vbCrLf
                                        ctrMsg(Index) = 0
                                        ProcessRequest(Index) = True
                                        displayresults "PROCESSING REQUEST FILE:" & vbCrLf & dFilename
                                    End If

                                    If ctrMsg(Index) < UBound(ArrayMessage_Get(Index)) - 1 Then
                                        SendtoCom 2, ArrayMessage_Idx(Index, ctrMsg(Index)) & vbCrLf, Index, isTCPIP
                                        ctrMsg(Index) = ctrMsg(Index) + 1
                                    ElseIf ctrMsg(Index) = UBound(ArrayMessage_Get(Index)) - 1 Then
                                        SendtoCom 2, ArrayMessage_Idx(Index, ctrMsg(Index)) & vbCrLf, Index, isTCPIP
                                        ctrMsg(Index) = ctrMsg(Index) + 1
                                        If Len(Trim(dFilename)) > 0 Then
                                            fsoFiles.DeleteFile GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                                            displayresults "REQUEST FILE PROCESSED."
                                        End If
                                        ctrMsg(Index) = 0
                                        ProcessRequest(Index) = False
                                        SendMode(Index) = True
                                        ReceiveMode(Index) = False
                                        WaitAck(Index) = False
                                        waitEot(Index) = True
                                    Else
                                        ctrMsg(Index) = 0
                                        ProcessRequest(Index) = False
                                        SendMode(Index) = False
                                        ReceiveMode(Index) = False
                                        WaitAck(Index) = False
                                    End If
                                End If

                            ElseIf waitEot(Index) Then
                                If InBuff(Index) = Chr(6) Then
                                    SendMode(Index) = False
                                    waitEot(Index) = False
                                    SendtoCom 2, cEOT(Index), Index, isTCPIP
                                End If
                            End If
                        End If

                    ElseIf MessageDef(Index).MessageFormat = "LXSYS" Or MessageDef(Index).MessageFormat = "CXSYS" Then 'Send Mode

                        If Len(myQueryRequests(Index)) > 0 Then
                            If Not RequestSent(Index) And WaitAck(Index) Then
                                SendtoCom 2, cEOT(Index), Index, isTCPIP
                                dateStart(Index) = Now
                                SendtoCom 2, cSOH(Index), Index, isTCPIP
                                WaitAck(Index) = True
                                If blnLogTrans Then
                                    LogComTrans "<VAR> " & VariableValues("Multiple Request", Index), Index
                                End If
                                DebugMode "Line Bid Send", Index

                            ElseIf Not RequestSent(Index) And Not WaitAck(Index) Then
                                If InStr(1, myQueryRequests(Index), "|") > 0 Then
                                    If Left(myQueryRequests(Index), 1) = "|" Then myQueryRequests(Index) = Mid(myQueryRequests(Index), 2)
                                    ArrBatchRequest = Split(myQueryRequests(Index), "|")
                                    tempStr = MessageDef(Index).ProcessRequest(GetSampleRequest(ArrBatchRequest(0), HostIDArr(Index), InstID(Index)))
                                    If Len(Trim(tempStr)) = 0 Then
                                        SendtoCom 2, cEOT(Index), Index, isTCPIP
                                        If Left(myQueryRequests(Index), 1) = "|" Then myQueryRequests(Index) = Mid(myQueryRequests(Index), 2)
                                    Else
                                        SendtoCom 2, tempStr, Index, isTCPIP
                                    End If

                                    If blnLogTrans Then
                                        LogComTrans "<VAR> " & VariableValues("Multiple Request", Index), Index
                                    End If

                                    WaitAck(Index) = True
                                    RequestSent(Index) = True
                                    DebugMode "Multiple Request", Index

                                ElseIf Len(myQueryRequests(Index)) > 0 And InStr(1, myQueryRequests(Index), "|") = 0 Then
                                    ArrBatchRequest = Split(myQueryRequests(Index), "|")
                                    tempStr = MessageDef(Index).ProcessRequest(GetSampleRequest(ArrBatchRequest(0), HostIDArr(Index), InstID(Index)))
                                    If Len(Trim(tempStr)) = 0 Then
                                        SendtoCom 2, cEOT(Index), Index, isTCPIP
                                    Else
                                        SendtoCom 2, tempStr, Index, isTCPIP
                                    End If

                                    If blnLogTrans Then
                                        LogComTrans "<VAR> " & VariableValues("Single Request", Index), Index
                                    End If

                                    WaitAck(Index) = True
                                    RequestSent(Index) = True
                                    DebugMode "Single Request", Index

                                Else
                                    CurrBatchCounter(Index) = 0
                                    BatchCounter(Index) = 0
                                    myQueryRequests(Index) = ""
                                    ReceiveMode(Index) = False
                                    SendMode(Index) = True
                                    WaitAck(Index) = True
                                    DebugMode "No Request", Index
                                End If
                            End If
                        End If

                    ElseIf MessageDef(Index).MessageFormat = "KERMIT" Then
                        If Not WaitAck(Index) Then
                            tmrWorklist.Enabled = True
                            mRequestData(Index) = Mid(mRequestData(Index), InStr(1, mRequestData(Index), Chr(13)) + 1)
                            If Left(mRequestData(Index), 1) <> Chr(1) Then mRequestData(Index) = ""

                            If Len(mRequestData(Index)) = 0 Then
                                SendMode(Index) = False
                                If Len(Trim(dFilename)) > 0 Then
                                    fsoFiles.DeleteFile GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                                End If
                                dFilename = ""
                                tmrWorklist.Enabled = True
                            Else
                                SendtoCom 2, Mid(mRequestData(Index), 1, InStr(1, mRequestData(Index), Chr(13))), Index, isTCPIP
                                WaitAck(Index) = True
                            End If
                        End If

                    ElseIf MessageDef(Index).MessageFormat = "STXETX" Then
                        If Len(myQueryRequests(Index)) > 0 Then
                            ArrBatchRequest = Split(myQueryRequests(Index) & "|", "|")
                            tempStr = MessageDef(Index).ProcessRequest(GetSampleRequest(ArrBatchRequest(0), HostIDArr(Index), InstID(Index)))
                            SendtoCom 2, tempStr, Index, isTCPIP
                            WaitAck(Index) = True
                            RequestSent(Index) = True
                            myQueryRequests(Index) = myQueryRequests(Index) & "|"
                            myQueryRequests(Index) = Replace(myQueryRequests(Index), Trim(ArrayMessage_Idx(Index, 0) & "|"), "")
                            DebugMode "Single Request", Index

                        Else
                            CurrBatchCounter(Index) = 0
                            BatchCounter(Index) = 0
                            myQueryRequests(Index) = ""
                            ReceiveMode(Index) = False
                            SendMode(Index) = True
                            WaitAck(Index) = True
                            DebugMode "No Request", Index
                        End If

                    ElseIf MessageDef(Index).MessageFormat = "URISED" Then
                        If Not WaitAck(Index) Then
                            If Len(mRequestData(Index)) > 0 Then
                                SendtoCom 2, Mid(mRequestData(Index), 1, InStr(mRequestData(Index), Chr(10))), Index, isTCPIP
                                WaitAck(Index) = True
                                SendMode(Index) = False
                                If Len(Trim(dFilename)) > 0 Then
                                    fsoFiles.DeleteFile GetSetting("ComSet", "Control " & Index + 1, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & dFilename
                                End If
                                mRequestData(Index) = ""
                                dFilename = ""
                            End If
                        End If
                    End If

                    Screen.MousePointer = 0
                End If

            End If
        End If
    End If
End Sub


Private Function GetConType(mIndex As Integer) As String
Select Case GetSetting("ComSet", "Control " & mIndex + 1, "TransMode", "DISABLED")
    Case "SERIAL"
        GetConType = "C"
    Case "TCP/IP"
        GetConType = "T"
    Case Else
        GetConType = ""
End Select
End Function

Public Sub MessageDef_SendMessage(Index As Integer, myMessage As String)
Dim isTCP As Boolean
If GetConType(Index) = "T" Then isTCP = True Else isTCP = False
SendtoCom 2, myMessage, Index, isTCP
End Sub

Public Function MessageDef_GetRequest(Index As Integer, mySampleID As String) As String
Dim tempStr As String
tempStr = GetSampleRequest(mySampleID, HostIDArr(Index), InstID(Index))
MessageDef_GetRequest = tempStr
End Function

Public Sub MessageDef_ProcResult(Index As Integer, myMessage As String)
    processData myMessage, Index
End Sub

Public Sub MessageDef_LogReceived(Index As Integer, myMessage As String)
    If blnLogTrans Then
        LogComTrans "<DMS> " & myMessage, Index
    End If
End Sub

Public Sub MessageDef_DisplayText(myMessage As String)
    displayresults myMessage
End Sub

Public Sub MessageDef_UpdateRequestStatus(Index As Integer, SampleID As String, Optional mRack As String = "", Optional CPoss As String = "", Optional mPeriodRun As String = "0")
    myConnection.Execute "sp_RequestValues_Update '" & SampleID & "','2','" & UserID & "','" & HostIDArr(Index) & "',''"
    myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(Index) & "','" & SampleID & "','" & mRack & "','" & CPoss & "','2','" & mPeriodRun & "'"
    If isResultVisible Then RefreshSearchResultMain SampleID
End Sub

Private Sub DisplayQueryDetails(Message As String, mIndex As Integer)
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrTemp3() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim cTests As String
Dim mName As String
arrTemp = Split(Message, "<SP>")
For ctr = 0 To UBound(arrTemp)
    cTests = ""
    If Left(arrTemp(ctr), 8) = "NORECORD" Then
        arrTemp2 = Split(arrTemp(ctr), vbCrLf)
        arrTemp3 = Split(arrTemp2(0), "|")
        displayresults "SampleID: " & arrTemp3(1)
        displayresults "Tests: REQUEST NOT FOUND"
        displayresults "------------------------"
    Else
        arrTemp2 = Split(arrTemp(ctr), vbCrLf)
        For ctr2 = 0 To UBound(arrTemp2)
            If Len(Trim(arrTemp2(ctr2))) > 0 Then
                arrTemp3 = Split(arrTemp2(ctr2), "|")
                If ctr2 = 0 Then
                    mName = arrTemp3(23)
                End If
                If arrTemp3(5) = "0" Or arrTemp3(5) = "1" Then
                    If Len(cTests) = 0 Then
                        cTests = arrTemp3(4)
                    Else
                        cTests = cTests & "," & arrTemp3(4)
                    End If
                End If
            End If
        Next ctr2
        If cTests = "" Then
            cTests = "NO TEST SELECTED"
        End If
        displayresults "------------------------"
        displayresults "Name: " & Left(mName, 30)
        displayresults "SampleID: " & arrTemp3(1)
        displayresults "Tests: " & cTests
        displayresults ""
        myConnection.Execute "sp_RequestValues_Update '" & SetSampleNumber("1", arrTemp3(1)) & "','2','" & UserID & "','" & HostIDArr(mIndex) & "',''"
        myConnection.Execute "sp_SetInstRequestInfo4 '" & HostIDArr(mIndex) & "','" & SetSampleNumber("1", arrTemp3(1) & "','CASS0','POSS0','2','" & SetSampleNumber("2", arrTemp3(1))) & "'"
        If isResultVisible Then RefreshSearchResultMain arrTemp3(1)
    End If
Next ctr
End Sub
