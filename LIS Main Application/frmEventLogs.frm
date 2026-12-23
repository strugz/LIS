VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmEventLogs 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LMS Event Logs"
   ClientHeight    =   6240
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   19620
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmEventLogs.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   19620
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar pbrLoad 
      Height          =   135
      Left            =   0
      TabIndex        =   7
      Top             =   510
      Width           =   5235
      _ExtentX        =   9234
      _ExtentY        =   238
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin RichTextLib.RichTextBox txtLog 
      Height          =   2325
      Left            =   0
      TabIndex        =   6
      Top             =   660
      Width           =   5235
      _ExtentX        =   9234
      _ExtentY        =   4101
      _Version        =   393217
      BackColor       =   12632256
      HideSelection   =   0   'False
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      TextRTF         =   $"frmEventLogs.frx":0442
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox txtFilter 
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
      Left            =   11730
      TabIndex        =   5
      Top             =   60
      Width           =   2895
   End
   Begin MSComCtl2.DTPicker dtpEventDate 
      Height          =   465
      Left            =   7620
      TabIndex        =   2
      Top             =   60
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   820
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   36241409
      CurrentDate     =   43028
   End
   Begin VB.ComboBox cboEventLogs 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   60
      Width           =   3285
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Find Text:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10440
      TabIndex        =   4
      Top             =   90
      Width           =   1260
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Select Event Date:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   5280
      TabIndex        =   3
      Top             =   90
      Width           =   2355
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Select Event:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   60
      TabIndex        =   0
      Top             =   90
      Width           =   1680
   End
End
Attribute VB_Name = "frmEventLogs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const EventCaption As String = "Patient Log, Request Log"
Private SearchText As String
Private NextStart As Long
Private mTestRequest As String
Private mRefnum As String
Private TestCount As Integer

Private Sub cboEventLogs_Change()
cboEventLogs_Click
End Sub

Private Sub cboEventLogs_Click()
    If Len(Trim(cboEventLogs.Text)) > 0 Then
        GenerateLog cboEventLogs
    End If
End Sub

Private Sub dtpEventDate_Change()
    cboEventLogs_Click
End Sub

Private Sub Form_Load()
Me.Width = Screen.Width
Me.Height = Screen.Height
txtLog.Height = Me.Height - txtLog.Top - 500
txtLog.Width = Me.Width
pbrLoad.Visible = False
pbrLoad.Width = txtLog.Width
AddEventsList "11"
dtpEventDate.Value = Now
End Sub

Private Sub AddEventsList(mParam As String)
Dim ctr As Integer
Dim arrTemp() As String
arrTemp = Split(EventCaption, ",")
With cboEventLogs
    For ctr = 0 To UBound(arrTemp)
        If Mid(mParam, ctr + 1, 1) = "1" Then
            .AddItem Trim(arrTemp(ctr))
        End If
    Next ctr
End With
End Sub

Private Sub GenerateLog(mTrans As String)
Dim rstLog As ADODB.Recordset
Dim tempStr As String
Dim ctr As Integer
Dim arrHolder As String
Dim arrParam() As String
Dim TMessage As String
Dim ProgressCtr As Long
Dim prevValue As String
DoEvents
TMessage = ""
Select Case mTrans
    Case "Patient Log"
        Set rstLog = myConnection.Execute("sp_EventLogs 'PatientLog','" & Format(dtpEventDate.Value, "mm/dd/yyyy") & "'")
    Case "Request Log"
        Set rstLog = myConnection.Execute("sp_EventLogs 'RequestLog','" & Format(dtpEventDate.Value, "mm/dd/yyyy") & "'")
End Select

If rstLog.RecordCount > 0 Then
    tempStr = ""
    ProgressCtr = 1
    pbrLoad.Visible = True
    pbrLoad.Max = rstLog.RecordCount
    rstLog.MoveFirst
    Do While Not rstLog.EOF
        pbrLoad.Value = ProgressCtr
        arrHolder = ""
        For ctr = 0 To rstLog.Fields.Count - 1
            If ctr = 0 Then
                arrHolder = rstLog.Fields(ctr).Value
            Else
                arrHolder = arrHolder & "|" & rstLog.Fields(ctr).Value
            End If
        Next ctr
        If Len(Trim(arrHolder)) > 0 Then
            arrParam = Split(arrHolder, "|")
        End If
        TMessage = GeneratePatientLog(rstLog.Fields("LOGTRANS").Value & "", arrParam)
        If Len(Trim(TMessage)) > 0 And prevValue <> TMessage Then
            tempStr = tempStr & TMessage & vbCrLf
        End If
        prevValue = TMessage
        rstLog.MoveNext
        ProgressCtr = ProgressCtr + 1
    Loop
    pbrLoad.Visible = False
End If

If Len(Trim(tempStr)) = 0 Then
    txtLog.Text = "No Data..."
Else
    txtLog.LoadFile SaveTextLog(tempStr)
End If


End Sub

Private Function GeneratePatientLog(mTrans As String, mValues() As String) As String
Dim tempStr As String
Dim tempStr2 As String
Dim arrTemp() As String
tempStr = ""
On Error GoTo errfound
Select Case UCase(mTrans)
    Case "NEWPATIENT"
        tempStr2 = Replace(mValues(4), "PID=", "")
        tempStr2 = Replace(tempStr2, ",PLNAME =", "-")
        tempStr2 = Replace(tempStr2, ",PFNAME=", ",")
        tempStr2 = Replace(tempStr2, ",PMNAME=", " ")
        tempStr2 = tempStr2 & " (" & mValues(9) & "-" & mValues(10) & "-" & mValues(11) & ") "
        tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] " & "Created New Patient Data " & tempStr2 & " by/from " & _
        mValues(6) & ", " & mValues(7) & " " & mValues(8)
    Case "UPDPATIENT"
        tempStr2 = "(" & mValues(9) & "-" & mValues(10) & "-" & mValues(11) & ")"
        tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] " & "Updated Patient " & mValues(3) & ": " & tempStr2 & " by/from " & _
            mValues(6) & ", " & mValues(7) & " " & mValues(8)
    Case "RESUPD"
        If mValues(4) = "On Going Test" Then
            tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] " & "Instrument Run: " & mValues(3) & "-" & mValues(14)
        Else
            tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] " & mValues(4) & ": " & mValues(3) & "-" & mValues(14) & " by " & mValues(6) & ", " & mValues(7) & " " & mValues(8) & "-" & mValues(15)
        End If
    Case "UPDREQUEST"
        If mRefnum = "" Then
            tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] Update Request" & ": " & mValues(3) & "-" & mValues(14) & ", Test: " & mValues(15) & " by " & mValues(6) & ", " & mValues(7) & " " & mValues(8)
            mRefnum = mValues(3)
            mTestRequest = mValues(15)
        ElseIf mRefnum <> mValues(3) Then
            tempStr = mTestRequest
            tempStr = tempStr & vbCrLf & "[" & Format(mValues(1), "yyyymmddHHnn") & "] Update Request" & ": " & mValues(3) & "-" & mValues(14) & " by " & mValues(6) & ", " & mValues(7) & " " & mValues(8) & "-" & mValues(15)
            mRefnum = mValues(3)
            mTestRequest = ""
        ElseIf mRefnum = mValues(3) Then
            mTestRequest = mTestRequest & vbCrLf & mValues(15)
        End If
        
        'mTestRequest
        'mRefnum
        'TestCount

    Case "SPCMN_CANCEL"
        tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] " & "Cancelled Sample " & mValues(3) & "-" & mValues(14) & ". " & mValues(12) & " by " & mValues(6) & ", " & mValues(7) & " " & mValues(8)
    Case "FINALPRINT"
        tempStr = "[" & Format(mValues(1), "yyyymmddHHnn") & "] " & "Result Printed: " & mValues(3) & "-" & mValues(14) & " at " & mValues(12) & " by " & mValues(6) & ", " & mValues(7) & " " & mValues(8)
End Select
GeneratePatientLog = tempStr
errfound:
End Function

Private Function SaveTextLog(LogMsg As String) As String
    Dim mComLogFile As Object
    Dim TempLogFileName As String
    On Error GoTo errfound
    TempLogFileName = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & Format(Now, "yyyymmdd") & "-EVENTS.LOG"
    Kill TempLogFileName
    Set mComLogFile = fsoFiles.OpenTextFile(TempLogFileName, 8, True)
    
    mComLogFile.Write LogMsg
    mComLogFile.Close
    SaveTextLog = TempLogFileName
    SearchText = LogMsg
errfound:
    If Err.Number <> 0 Then
        Err.Clear
        Resume Next
    End If
End Function

Private Sub txtFilter_Change()
Dim tSelStart As Long
DoEvents
tSelStart = InStr(1, SearchText, txtFilter.Text, vbTextCompare)
NextStart = tSelStart
If Len(txtFilter.Text) > 0 And tSelStart > 0 Then
    If tSelStart > 0 Then
        txtLog.SelStart = tSelStart - 1
        txtLog.SelLength = Len(txtFilter.Text)
    End If
Else
    txtLog.SelLength = 0
    txtLog.SelStart = 0
End If
End Sub

Private Sub txtFilter_KeyDown(KeyCode As Integer, Shift As Integer)
Dim tSelStart As Long
If KeyCode = vbKeyReturn Then
    If NextStart < Len(SearchText) Then
        tSelStart = InStr(NextStart + 1, SearchText, txtFilter.Text, vbTextCompare)
        If tSelStart > 0 Then
            txtLog.SelStart = tSelStart - 1
            txtLog.SelLength = Len(txtFilter.Text)
            NextStart = tSelStart
        End If
    End If
End If
End Sub
