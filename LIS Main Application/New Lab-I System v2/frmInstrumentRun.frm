VERSION 5.00
Begin VB.Form frmInstrumentRun 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Sample Run/Rerun"
   ClientHeight    =   8295
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   8535
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   8535
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdUpload 
      Caption         =   "Upload Request"
      Default         =   -1  'True
      Height          =   525
      Left            =   4620
      TabIndex        =   18
      Top             =   7710
      Width           =   1905
   End
   Begin VB.ListBox lstPeriodRun 
      Height          =   3630
      Left            =   12360
      TabIndex        =   17
      Top             =   870
      Width           =   945
   End
   Begin VB.CommandButton cmdReset 
      Caption         =   "Reset Request Status"
      Height          =   345
      Left            =   4050
      TabIndex        =   16
      Top             =   2130
      Width           =   1935
   End
   Begin VB.ComboBox cboSpecimen 
      Height          =   330
      Left            =   1590
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   2130
      Width           =   2415
   End
   Begin VB.Timer tmrAutoUnload 
      Interval        =   100
      Left            =   7950
      Top             =   510
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   585
      Index           =   0
      Left            =   10140
      TabIndex        =   11
      Top             =   4800
      Width           =   2565
   End
   Begin VB.ListBox lstStatus 
      Height          =   3630
      Left            =   10950
      TabIndex        =   10
      Top             =   900
      Width           =   1395
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   9090
      TabIndex        =   7
      Top             =   4770
      Width           =   1665
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sample Run"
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
         TabIndex        =   8
         Top             =   150
         Width           =   1125
      End
   End
   Begin VB.ListBox lstIrequest 
      Height          =   3630
      Left            =   8550
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   900
      Width           =   2385
   End
   Begin VB.TextBox txtDilution 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1560
      MaxLength       =   3
      TabIndex        =   4
      Top             =   1740
      Width           =   735
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Run / Rerun"
      Height          =   525
      Left            =   6570
      TabIndex        =   2
      Top             =   7710
      Width           =   1905
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   525
      Left            =   3210
      TabIndex        =   1
      Top             =   7710
      Width           =   1365
   End
   Begin VB.ListBox lstExams 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5100
      Left            =   30
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   2580
      Width           =   8475
   End
   Begin VB.Label lblReqStatus 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Request Status"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6030
      TabIndex        =   22
      Top             =   2190
      Visible         =   0   'False
      Width           =   1410
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Name:"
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
      Index           =   7
      Left            =   600
      TabIndex        =   21
      Top             =   480
      Width           =   960
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Specimen:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   6
      Left            =   510
      TabIndex        =   20
      Top             =   840
      Width           =   1020
   End
   Begin VB.Label lblInstrument 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Instrument"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   60
      TabIndex        =   19
      Top             =   60
      Width           =   8445
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Specimen Run:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   5
      Left            =   60
      TabIndex        =   14
      Top             =   2130
      Width           =   1455
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Position:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   4
      Left            =   690
      TabIndex        =   13
      Top             =   1440
      Width           =   825
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Rack:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   3
      Left            =   990
      TabIndex        =   12
      Top             =   1140
      Width           =   525
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Specimen"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   2
      Left            =   1560
      TabIndex        =   9
      Top             =   840
      Width           =   960
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Patient Name"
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
      Index           =   1
      Left            =   1650
      TabIndex        =   6
      Top             =   480
      Width           =   1995
   End
   Begin VB.Label lbltext 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dilution:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   720
      TabIndex        =   3
      Top             =   1770
      Width           =   795
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C00000&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   465
      Left            =   0
      Top             =   0
      Width           =   8565
   End
End
Attribute VB_Name = "frmInstrumentRun"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ySampleID As String
Private yInstrumentID As String
Private yHostID As String
Private ySpecimen As String
Private AutoUnload As Boolean

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Public Property Let wSampleID(ByVal vNewValue As String)
    ySampleID = vNewValue
End Property

Public Property Let wInstrumentID(ByVal vNewValue As String)
    yInstrumentID = vNewValue
End Property

Public Property Let wHostID(ByVal vNewValue As String)
    yHostID = vNewValue
End Property

Public Property Let wSpecimen(ByVal vNewValue As String)
    ySpecimen = vNewValue
End Property

Private Sub cmdReset_Click()
    myConnection.Execute "sp_SetInstRequestInfo_Reset '" & getInstID & "','" & getHostID & "','" & _
                                    ySampleID & "'"
    Form_Activate
End Sub

Private Sub cmdRun_Click()
Dim ctr As Integer
Dim mSampleNumber As String
Dim rstTemp As adodb.Recordset
If MsgBox("Are you sure you want to update run status of the selected test(s)?", vbYesNo + vbQuestion + vbDefaultButton2, "Run Status") = vbYes Then
    mSampleNumber = ""
    For ctr = 0 To lstExams.ListCount - 1
        lstIrequest.ListIndex = ctr
        lstStatus.ListIndex = ctr
        lstPeriodRun.ListIndex = ctr
        If lstExams.Selected(ctr) Then
            If InStr("234", lstStatus.Text) > 0 Then
                myConnection.Execute "sp_SetInstRequestInfo5 '" & getHostID & "','" & _
                                        SetSampleNumber("1", ySampleID) & "','" & lstIrequest.Text & "','4','" & lstPeriodRun.Text & "'"
            ElseIf lstStatus.Text = "1" Then
                myConnection.Execute "sp_SetInstRequestInfo5 '" & getHostID & "','" & _
                                        SetSampleNumber("1", ySampleID) & "','" & lstIrequest.Text & "','0','" & lstPeriodRun.Text & "'"
            End If
        Else
            If lstStatus.Text = "0" Then
                myConnection.Execute "sp_SetInstRequestInfo5 '" & getHostID & "','" & _
                                        SetSampleNumber("1", ySampleID) & "','" & lstIrequest.Text & "','1','" & lstPeriodRun.Text & "'"
            ElseIf lstStatus.Text = "4" Then
                myConnection.Execute "sp_SetInstRequestInfo5 '" & yHostID & "','" & _
                                        SetSampleNumber("1", ySampleID) & "','" & lstIrequest.Text & "','3','" & lstPeriodRun.Text & "'"
            End If
        End If
    Next ctr
    myConnection.Execute "sp_SetInstRequestInfo_Update '" & getInstID & "','" & getHostID & "','" & _
                                    ySampleID & "','" & Val(Trim(txtDilution)) & "','" & cboSpecimen.Text & "'"
                            
    Set rstTemp = myConnection.Execute("sp_GetInstrumentReRun '" & SetSampleNumber("1", ySampleID) & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If Len(mSampleNumber) = 0 Then
                If Trim(rstTemp.Fields("Periodrun") & "") = "0" Then
                    mSampleNumber = Trim(rstTemp.Fields("SampleNumber") & "")
                Else
                    mSampleNumber = Trim(rstTemp.Fields("SampleNumber") & "") & "-" & Trim(rstTemp.Fields("Periodrun"))
                End If
            Else
                If Trim(rstTemp.Fields("Periodrun")) & "" = 0 Then
                    mSampleNumber = mSampleNumber & "|" & Trim(rstTemp.Fields("SampleNumber") & "")
                Else
                    mSampleNumber = mSampleNumber & "|" & Trim(rstTemp.Fields("SampleNumber") & "") & "-" & Trim(rstTemp.Fields("Periodrun"))
                End If
            End If
            rstTemp.MoveNext
        Loop
    End If
    If isConnected And Len(Trim(mSampleNumber)) Then
        frmReceiveData.SendRequest Trim(mSampleNumber)
    End If
    Unload Me
End If
End Sub

Private Sub cmdUpload_Click()
If MsgBox("Are you sure you want to upload selected test(s)?", vbYesNo + vbQuestion + vbDefaultButton2, "Instrument Request Upload") = vbYes Then
    If isConnected And Len(Trim(ySampleID)) Then
        frmReceiveData.SendRequest Trim(ySampleID)
    End If
    Unload Me
End If
End Sub

Private Sub Form_Activate()
Dim rstTemp As adodb.Recordset
Dim ctr As Integer
AutoUnload = False
Me.Caption = "Sample Run/Rerun - " & yHostID
setFormColors Me
ctr = 0
lblInstrument.Caption = yInstrumentID & "(" & yHostID & ")"
Set rstTemp = myConnection.Execute(" Select * from tbLabRequestValues where RVSampleID = '" & ySampleID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    lblReqStatus.Caption = GetStatus(rstTemp.Fields("RVStatus").Value & "")
End If
Set rstTemp = myConnection.Execute("sp_GetInstRequestInfoAll '" & yHostID & "','" & ySampleID & "','" & yInstrumentID & "','" & ySpecimen & "'")
If rstTemp.RecordCount > 0 Then
    FillSpecimen
    rstTemp.MoveFirst
    lblText(1).Caption = rstTemp("PDISPLAYNAME").Value
    lblText(2).Caption = rstTemp("SampleNumber").Value & " (" & rstTemp("Specimen").Value & ")"
    lblText(3).Caption = "Rack: " & rstTemp("Rack").Value
    lblText(4).Caption = "Position: " & rstTemp("CassPos").Value
    If Len(Trim(rstTemp("Dilution").Value & "")) > 0 Then
        txtDilution.Text = Val(Trim(rstTemp("Dilution").Value))
    Else
        txtDilution.Text = "1"
    End If
    findCBOstr rstTemp("SpecimenRun").Value & "", cboSpecimen
    lstExams.Clear
    lstIrequest.Clear
    lstPeriodRun.Clear
    Do While Not rstTemp.EOF
        lstExams.AddItem rstTemp.Fields("DisplayName").Value & ""  '" (" & rstTemp.Fields("TestReq").Value & ")"
        lstIrequest.AddItem rstTemp.Fields("TestReq").Value & ""
        lstStatus.AddItem rstTemp.Fields("Status").Value & ""
        lstPeriodRun.AddItem rstTemp.Fields("PeriodRun").Value & ""
        If rstTemp.Fields("Status").Value = "1" Or rstTemp.Fields("Status").Value = "2" Then
            lstExams.Selected(ctr) = False
        ElseIf rstTemp.Fields("Status").Value = "0" Or rstTemp.Fields("Status").Value = "4" Then
            lstExams.Selected(ctr) = True
        End If
        rstTemp.MoveNext
        ctr = ctr + 1
    Loop
    rstTemp.MoveFirst
    If InStr(1, "2", Trim(rstTemp.Fields("Status").Value) & "") > 0 Then
        lstExams.Enabled = False
        cmdReset.Enabled = True
        cboSpecimen.Enabled = False
    Else
        lstExams.Enabled = True
        cmdReset.Enabled = False
        cboSpecimen.Enabled = True
    End If
Else
    lblText(1).Caption = "No Record"
    lblText(2).Caption = "No Record"
    MsgBox "No Test(s) to run.", vbOKOnly + vbInformation, "No Record"
    AutoUnload = True
End If

End Sub

Private Sub FillSpecimen()
Dim arrTemp() As String
Dim ctr As Integer
On Error GoTo errFound
arrTemp = Split(MsgDef.specimen, "|")
With cboSpecimen
.Clear
.AddItem ""
For ctr = 0 To UBound(arrTemp)
    .AddItem arrTemp(ctr)
Next ctr
End With
errFound:
    If Err.Number = 438 Then
        cboSpecimen.Enabled = False
    End If
End Sub

Private Sub tmrAutoUnload_Timer()
If Me.Visible Then
    If Not AutoUnload Then
        tmrAutoUnload.Enabled = False
    Else
        Unload Me
    End If
End If
End Sub

Private Sub findCBOstr(findStr As String, cboTemp As ComboBox)
Dim ctr As Integer
Dim mFound As Boolean
Dim tIndex As Integer
mFound = False
With cboTemp
    If .ListCount > 0 Then
        For ctr = 0 To .ListCount - 1
            .ListIndex = ctr
            If .Text = findStr Then
                mFound = True
                tIndex = .ListIndex
                Exit For
            End If
        Next ctr
    End If
If mFound Then
    .ListIndex = tIndex
Else
    .AddItem findStr
    .ListIndex = ctr
End If
End With
End Sub

Private Function getHostID() As String
Dim ctr As Integer
Dim tempStr As String
tempStr = ""
For ctr = 1 To 4
    tempStr = GetSetting("ComSet", "Control " & ctr, "HostID", "")
    If Len(Trim(tempStr)) > 0 Then Exit For
Next ctr
getHostID = tempStr
End Function

Private Function getInstID() As String
Dim tempObj As Object
Dim tempStr As String
Dim ctr As Integer
For ctr = 1 To 4
    If GetSetting("ComSet", "Control " & ctr, "TransMode", "DISABLED") <> "DISABLED" And Len(GetSetting("ComSet", "Control " & ctr, "Plug-Ins", "")) > 0 Then
        Set tempObj = CreateObject(Replace(Format(GetSetting("ComSet", "Control " & ctr, "Plug-Ins", ""), ">"), ".DLL", ".MessageDef"))
        tempStr = tempObj.InstrumentID
        Exit For
    End If
Next ctr
getInstID = tempStr
End Function

Public Function GetStatus(statusCode As String) As String
Dim tempStatus As String
Select Case statusCode
    Case "1"
        tempStatus = "New Request"
    Case "2"
        tempStatus = "On-Going"
    Case "3"
        tempStatus = "With "
End Select
GetStatus = tempStatus
End Function

