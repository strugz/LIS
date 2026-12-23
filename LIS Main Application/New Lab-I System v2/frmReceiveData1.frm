VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form frmReceiveData 
   Appearance      =   0  'Flat
   BackColor       =   &H00404040&
   BorderStyle     =   0  'None
   Caption         =   "Received Result Display Window"
   ClientHeight    =   4875
   ClientLeft      =   105
   ClientTop       =   525
   ClientWidth     =   4830
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4875
   ScaleWidth      =   4830
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command4 
      Caption         =   "Command4"
      Height          =   345
      Left            =   9120
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Command3"
      Height          =   345
      Left            =   7740
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   345
      Left            =   6360
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   345
      Left            =   4980
      TabIndex        =   11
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
      TabIndex        =   10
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
      TabIndex        =   9
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":00D2
      Top             =   240
      Width           =   1305
   End
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      Height          =   3495
      Left            =   6360
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   8
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":01E8
      Top             =   240
      Width           =   1305
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      Height          =   3495
      Left            =   4980
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   7
      TabStop         =   0   'False
      Text            =   "frmReceiveData.frx":0307
      Top             =   240
      Width           =   1305
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      TabIndex        =   4
      Top             =   -90
      Width           =   4815
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Receive Data"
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
         TabIndex        =   5
         Top             =   150
         Width           =   1290
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H00C0C0C0&
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   300
      Width           =   4815
      Begin MSCommLib.MSComm mscMain 
         Left            =   180
         Top             =   300
         _ExtentX        =   1005
         _ExtentY        =   1005
         _Version        =   393216
         DTREnable       =   -1  'True
      End
      Begin RichTextLib.RichTextBox rtbRcvDisplay 
         Height          =   4095
         Left            =   90
         TabIndex        =   1
         Top             =   180
         Width           =   4635
         _ExtentX        =   8176
         _ExtentY        =   7223
         _Version        =   393217
         ReadOnly        =   -1  'True
         ScrollBars      =   2
         Appearance      =   0
         TextRTF         =   $"frmReceiveData.frx":042A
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
         Left            =   840
         TabIndex        =   3
         Top             =   3990
         Visible         =   0   'False
         Width           =   3885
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
         Left            =   90
         TabIndex        =   6
         Top             =   4290
         Width           =   3735
      End
      Begin VB.Label lblConsole 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Command:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   195
         Left            =   120
         TabIndex        =   2
         Top             =   4020
         Visible         =   0   'False
         Width           =   675
      End
   End
End
Attribute VB_Name = "frmReceiveData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private AutoUnload As Boolean
Private Message As String
Private TMessage As String
Private AllMessage As String
Private TotalMsgCount As Integer
Private MsgCount As Integer
Private Const Exams As String = "HGB,HCT,RBC,WBC,MCV,MCH,MCHC,PLT,RDW,LY%,MO%,NE%,EO%,BA%"
Private ResultOtherInfo As Variant
Private Const InstrumentID  As String = "HMX"
 
Public Sub showConsole()
    If txtCommand.Visible = False Then
        rtbRcvDisplay.Height = 4095 - 310
        lblConsole.Visible = True
        txtCommand.Visible = True
        txtCommand.SetFocus
    Else
        rtbRcvDisplay.Height = 4095
        lblConsole.Visible = False
        txtCommand.Visible = False
        rtbRcvDisplay.SetFocus
    End If
    txtCommand.Text = ""
End Sub

Private Sub Command1_Click()
HandleInput Text1.Text
End Sub

Private Sub Command2_Click()
HandleInput Text2.Text
End Sub

Private Sub Command3_Click()
HandleInput Text3.Text
End Sub

Private Sub Command4_Click()
HandleInput Text4.Text
End Sub

Private Sub Form_Load()
    Message = ""
    MsgCount = 0
    TotalMsgCount = 0
    mdiMain.mnuConnect.Enabled = False
    mdiMain.mnuDisconnect.Enabled = True
    AutoUnload = False
    Me.Top = 1
    Me.Left = 1
    isConnected = True
    lblStatus.Caption = "Data Cable not Connected or DMS not Ready..."
    lblTitle.Caption = "Receive Data - [Disconnected]"
    SetComm
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If AutoUnload = False Then mscMain.PortOpen = False
    isConnected = False
    If mdiMain.mnuSearch.Checked Then
        frmSearch.Top = 1
        frmSearch.Height = mdiMain.Height - 800
    End If
End Sub

Private Sub SetComm()
Dim tempStr As String
On Error GoTo errFound
    mscMain.CommPort = Replace(GetSetting("ComSet", "PortSettings", "ComPort", "COM1"), "COM", "")
    tempStr = Trim(GetSetting("ComSet", "PortSettings", "BaudRate", "9600")) & "," & Trim(Mid(GetSetting("ComSet", "PortSettings", "Parity", "NONE"), 1, 1)) & "," & Trim(GetSetting("ComSet", "PortSettings", "DataBits", "8")) & "," & Trim(GetSetting("ComSet", "PortSettings", "StopBits", "1"))
    mscMain.Settings = tempStr
    mscMain.Handshaking = Val(Mid(GetSetting("ComSet", "PortSettings", "HandShake", "0-ComNone"), 1, 1))
    mscMain.InBufferSize = Val(GetSetting("ComSet", "PortSettings", "InbufferSize", "1024"))
    mscMain.OutBufferSize = Val(GetSetting("ComSet", "PortSettings", "OutbufferSize", "512"))
    mscMain.RThreshold = Val(GetSetting("ComSet", "PortSettings", "RTresHold", "1"))
    mscMain.SThreshold = Val(GetSetting("ComSet", "PortSettings", "STresHold", "1"))
    mscMain.InputLen = Val(GetSetting("ComSet", "PortSettings", "InputLen", "0"))
    mscMain.ParityReplace = GetSetting("ComSet", "PortSettings", "ParityReplace", "?")
    mscMain.EOFEnable = Val(GetSetting("ComSet", "PortSettings", "EOFEnable", "0"))
    mscMain.NullDiscard = Val(GetSetting("ComSet", "PortSettings", "NullDiscard", "1"))
    mscMain.RTSEnable = Val(GetSetting("ComSet", "PortSettings", "RTSEnable", "1"))
    mscMain.DTREnable = Val(GetSetting("ComSet", "PortSettings", "DTREnable", "1"))
    mscMain.PortOpen = True
    If mdiMain.mnuSearch.Checked Then
        frmSearch.Top = Me.Height
        frmSearch.Height = mdiMain.Height - 800 - frmReceiveData.Height
    End If
errFound:
    If Err.Number = 8005 Then
        MsgBox "Another program is using the selected Telephony device." & vbCrLf & "Try again after the other program completes.", vbInformation + vbOKOnly
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        Unload Me
    ElseIf Err.Number = 8002 Then
        MsgBox "Invalid Port Number." & vbCrLf & "Please Check the port number.", vbInformation + vbOKOnly
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        Unload Me
    ElseIf Err.Number = 0 Then
        DisplayResults "~*~ Connected at " & Now & "~*~"
        'DisplayResults "COMMUNICATION CONNECTION: OK"
        If isDBconnected = False Then
            DisplayResults "DATABASE ERRROR: NO SERVER CONNECTION"
        End If
    Else
        MsgBox Err.Number & ": " & Err.Description, vbExclamation + vbOKOnly, "Error"
        AutoUnload = True
        mdiMain.mnuConnect.Enabled = True
        mdiMain.mnuDisconnect.Enabled = False
        Unload Me
    End If
End Sub

Private Sub mscMain_OnComm()
Dim InBuff As String
Select Case mscMain.CommEvent
    Case comEvDSR, comEvCD, comEvCTS, comEventBreak
        If (mscMain.DSRHolding = False And mscMain.CTSHolding = False) Then
            lblStatus.Caption = "Data Cable not Connected or DMS not Ready..."
            lblTitle.Caption = "Receive Data - [Disconnected]"
        ElseIf (mscMain.DSRHolding = False And mscMain.CTSHolding = True) Then
            lblStatus.Caption = "Instrument or DMS not detected."
            lblTitle.Caption = "Receive Data - [Disconnected]"
        Else
            lblStatus.Caption = "Ready to receive data..."
            lblTitle.Caption = "Receive Data - [Connected]"
        End If
    Case comEventCDTO
        lblStatus.Caption = "CD (RLSD) Timeout."
    Case comEventCTSTO
        lblStatus.Caption = "CTS Timeout."
    Case comEventDSRTO
        lblStatus.Caption = "DSR Timeout."
    Case comEventFrame
        lblStatus.Caption = "Framing Error. Please Check Communication Settings."
    Case comEventOverrun
        lblStatus.Caption = "Data Lost."
    Case comEventRxOver
        lblStatus.Caption = "Receive buffer overflow."
    Case comEventRxParity
        lblStatus.Caption = "Parity Error."
    Case comEventTxFull
        lblStatus.Caption = "Transmit buffer full."
    Case comEventDCB
        lblStatus.Caption = "Unexpected error retrieving DCB"
    Case comEvReceive
        Screen.MousePointer = 11
        InBuff = mscMain.Input
        HandleInput InBuff
        InBuff = ""
        Screen.MousePointer = 0
End Select
End Sub

Private Sub HandleInput(mess As String)
Dim tempMess As String
'Dim tempMsgCount As Integer
Message = Message & mess
If InStr(1, Message, Chr(2)) > 0 Then
    lblStatus.Caption = "Receiving Data..."
    If InStr(1, Message, Chr(3)) > 0 Then
        If InStr(1, Message, Chr(2) & "01") > 0 Then
            TMessage = Mid(Message, InStr(1, Message, Chr(2)) + 3, (InStr(1, Message, Chr(3)) - (InStr(1, Message, Chr(2)) + 3)) - 4)
            TotalMsgCount = Val(Mid(Message, InStr(1, Message, Chr(2) & "01") - 2, 2))
            MsgCount = 1
            AllMessage = TMessage
            Message = Mid(Message, InStr(1, Message, Chr(3)) + 1)
        Else
            If MsgCount <> 0 Then
'                tempMsgCount = MsgCount + 1
                MsgCount = Val(Mid(Message, InStr(1, Message, Chr(2)) + 1, 2))
                TMessage = TMessage & Mid(Message, InStr(1, Message, Chr(2)) + 3, (InStr(1, Message, Chr(3)) - (InStr(1, Message, Chr(2)) + 3)) - 4)
                AllMessage = AllMessage & TMessage
'                If tempMsgCount <> MsgCount Then
'                    MsgCount = tempMsgCount
'                End If
                If TotalMsgCount = MsgCount Then
                    ProcessData AllMessage
                    AllMessage = ""
                    TMessage = ""
                    MsgCount = 0
                    TotalMsgCount = 0
                    lblStatus.Caption = "Ready to receive data..."
                End If
                Message = Mid(Message, InStr(1, Message, Chr(3)) + 1)
            End If
        End If
    End If
End If
End Sub

Private Sub ProcessData(tMess As String)
Dim myArray As Variant
Dim ctr As Integer
myArray = Split(Exams, ",")
If isDBconnected Then
    ResultOtherInfo = get_OtherResultInfo(tMess)
    SaveResult segment_OBX(tMess)
    DisplayResults DisplayResult2Text(segment_OBX(tMess), ResultOtherInfo)
Else
    DisplayResults "No Connection to Database"
End If
End Sub

Private Sub SaveResult(msgHL7format As String)
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim strSql As String
Dim rstTemp As ADODB.Recordset
Dim SampleNum As String
Dim rstSearch As New ADODB.Recordset
Dim temps As String
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DoEvents
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    If Len(ResultOtherInfo(3)) > 3 Then SampleNum = ResultOtherInfo(3) Else SampleNum = String(3 - Len(ResultOtherInfo(3)), "0") & ResultOtherInfo(3)
    If DBServerType = "LOCAL DATABASE" Then
        temps = "Select * from tbLabInstrumentResults where Status = '0' and InstrumentID = '" & _
            InstrumentID & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNum = '" & _
            ResultOtherInfo(6) & "' and Resultdate = #" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "# and ExamName = '" & myResults2(3) & "'"
    Else
        temps = "Select * from tbLabInstrumentResults where Status = '0' and InstrumentID = '" & _
            InstrumentID & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNum = '" & _
            ResultOtherInfo(6) & "' and Resultdate = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "' and ExamName = '" & myResults2(3) & "'"
    End If
    Set rstSearch = myConnection.Execute(temps)
    If rstSearch.RecordCount > 0 Then
        If DBServerType = "LOCAL DATABASE" Then
            temps = "Update tbLabInstrumentResults SET Result = " & IIf(Len(Trim(myResults2(5))) = 0, "0", myResults2(5)) & " " & vbCrLf & _
                "where Status = '0' and InstrumentID = '" & _
                InstrumentID & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNum = '" & _
                ResultOtherInfo(6) & "' and Resultdate = #" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "# and ExamName = '" & myResults2(3) & "'"
        Else
            temps = "Update tbLabInstrumentResults SET Result = " & IIf(Len(Trim(myResults2(5))) = 0, "0", myResults2(5)) & " " & vbCrLf & _
                "where Status = '0' and InstrumentID = '" & _
                InstrumentID & "' and PatientName = '" & ResultOtherInfo(2) & "' and AccessionNum = '" & _
                ResultOtherInfo(6) & "' and Resultdate = '" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "' and ExamName = '" & myResults2(3) & "'"
        End If
    Else
        If DBServerType = "LOCAL DATABASE" Then
            temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, ExamName, Result, Unit, Status)" & vbCrLf & _
            "Select '" & InstrumentID & "',#" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "#,'" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myResults2(3) & "'," & myResults2(5) & ",'" & myResults2(6) & "','0';"
        Else
            temps = "Insert into tbLabInstrumentResults (InstrumentID, Resultdate, Accessionnum, PatientName, ExamName, Result, Unit, Status)" & vbCrLf & _
            "Values ('" & InstrumentID & "','" & Format(formatDT(myResults2(14), 3), "mm/dd/yyyy HH:mm") & "','" & ResultOtherInfo(6) & "','" & ResultOtherInfo(2) & "','" & myResults2(3) & "'," & myResults2(5) & ",'" & myResults2(6) & "','0');"
        End If
    End If
    If Len(Trim(myResults2(5))) > 0 And IsNumeric(myResults2(5)) Then myConnection.Execute temps
Next ctr1
End Sub

Private Sub rtbRcvDisplay_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 192 Then
    showConsole
End If
End Sub

Private Sub consoleCmd(myCommand As String)
Dim mCommand As String
mCommand = Trim(UCase(myCommand))
Select Case mCommand
    Case "OPENDB"
        If isDBconnected Then
            DisplayResults "PROGRAM IS ALREADY CONNECTED."
            DisplayResults "DATABASE SERVER:" & DBServerType
        Else
            OpenConnection
            mdiMain.mnuConnServ.Visible = Not isDBconnected
            DisplayResults "CONNECTED TO SERVER."
        End If
    Case "CLS"
        DisplayResults "", True
    Case "DISCONNECT"
    Case "CLOSEDB"
        If isDBconnected Then
            Unload frmSearchResult
            isResultVisible = False
            CloseConnection
            mdiMain.mnuConnServ.Visible = Not isDBconnected
            DisplayResults "SERVER DISCONNECTED."
        Else
            DisplayResults "CONNECTION ALREADY CLOSED."
        End If
    Case "VER"
        DisplayResults App.Title
        DisplayResults "VERSION: " & App.Major & "." & App.Minor & "." & App.Revision
    Case "CLEARBUFFER"
    Case "RESETRX"
    Case "HELP"
    Case "CONFIG"
        DisplayResults "SERIAL PORT NUMBER: " & mscMain.CommPort
        DisplayResults "SETTINGS: " & mscMain.Settings
        DisplayResults "HANDSHAKING: " & mscMain.Handshaking
        DisplayResults "INBUFFERSIZE: " & mscMain.InBufferSize
        DisplayResults "OUTBUFFERSIZE: " & mscMain.OutBufferSize
        DisplayResults "RTHRESHOLD: " & mscMain.RThreshold
        DisplayResults "STHRESHOLD: " & mscMain.SThreshold
        DisplayResults "INPUTLEN: " & mscMain.InputLen
        DisplayResults "PARITY REPLACE: " & mscMain.ParityReplace
        DisplayResults "EOF ENABLE: " & mscMain.EOFEnable
        DisplayResults "NULL DISCARD: " & mscMain.NullDiscard
        DisplayResults "RTS ENABLE: " & mscMain.RTSEnable
        DisplayResults "DTR ENABLE: " & mscMain.DTREnable
    Case Else
        If Mid(mCommand, 1, 7) = "SAVELOG" Then
             SaveLog getStringData(mCommand, "SAVELOG", Format(Now, "mmddyy"))
        ElseIf Mid(mCommand, 1, 7) = "LOADLOG" Then
             LoadLog getStringData(mCommand, "LOADLOG", Format(Now, "mmddyy")) & ".LOG"
        Else
            If Len(Trim(mCommand)) > 0 Then DisplayResults "UNKNOWN COMMAND"
        End If
End Select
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

Private Sub DisplayResults(Optional displayText As String = "", Optional Clear As Boolean = False)
If Clear Then
    rtbRcvDisplay.Text = ""
Else
    If Len(Trim(displayText)) > 0 Then
        rtbRcvDisplay.Text = rtbRcvDisplay.Text & displayText & vbCrLf
    Else
        rtbRcvDisplay.Text = rtbRcvDisplay.Text & displayText & vbCrLf
    End If
End If
rtbRcvDisplay.SelStart = Len(rtbRcvDisplay.Text)
End Sub

Private Sub SaveLog(filename As String)
Dim notFound As Boolean
Dim ctr As Integer
Dim NewFileName
On Error GoTo errFound
ctr = 1
notFound = False
Do While notFound = False
    If Len(Trim(Dir(App.Path & "\" & filename & "(" & ctr & ").log"))) > 0 Then
        notFound = False
    Else
        notFound = True
        NewFileName = App.Path & "\" & filename & "(" & ctr & ").log"
    End If
    ctr = ctr + 1
Loop
rtbRcvDisplay.SaveFile NewFileName, rtfText
errFound:
If Err.Number > 0 Then
    DisplayResults "ERROR: " & Err.Description
End If
    DisplayResults "LOGFILENAME: " & NewFileName
End Sub

Private Sub LoadLog(filename As String)
    If Len(Trim(Dir(App.Path & "\" & filename))) > 0 Then
        rtbRcvDisplay.LoadFile App.Path & "\" & filename, rtfText
    Else
        DisplayResults "LOG FILE NOT FOUND"
    End If
End Sub
