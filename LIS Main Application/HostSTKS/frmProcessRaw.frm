VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmProcessRaw 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " "
   ClientHeight    =   7710
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10905
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7710
   ScaleWidth      =   10905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraHeader 
      Appearance      =   0  'Flat
      BackColor       =   &H80000001&
      ForeColor       =   &H80000008&
      Height          =   825
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   10905
      Begin VB.Label lblHeader 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Process Result(s) from Instrument"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   720
         TabIndex        =   1
         Top             =   300
         Width           =   3900
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "frmProcessRaw.frx":0000
         Top             =   210
         Width           =   480
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      ForeColor       =   &H80000008&
      Height          =   6015
      Index           =   0
      Left            =   0
      TabIndex        =   2
      Top             =   660
      Width           =   10905
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "Refresh"
         Height          =   345
         Left            =   90
         TabIndex        =   15
         Top             =   5610
         Width           =   2835
      End
      Begin RichTextLib.RichTextBox rtbDisplay 
         Height          =   5415
         Left            =   2970
         TabIndex        =   7
         Top             =   540
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   9551
         _Version        =   393217
         BackColor       =   15121075
         ReadOnly        =   -1  'True
         ScrollBars      =   3
         Appearance      =   0
         TextRTF         =   $"frmProcessRaw.frx":08CA
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgSampleNum 
         Height          =   5025
         Left            =   90
         TabIndex        =   4
         Top             =   540
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   8864
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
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
      Begin MSComCtl2.DTPicker dtpResultdate 
         Height          =   315
         Left            =   990
         TabIndex        =   5
         Top             =   150
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   20316161
         CurrentDate     =   37814
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Result Date:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   90
         TabIndex        =   6
         Top             =   240
         Width           =   870
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      ForeColor       =   &H80000008&
      Height          =   645
      Index           =   1
      Left            =   0
      TabIndex        =   3
      Top             =   6600
      Width           =   10905
      Begin VB.CheckBox chkShowAll 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
         Caption         =   "Show Processed"
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   2100
         TabIndex        =   17
         Top             =   300
         Width           =   1905
      End
      Begin VB.CheckBox chkFormatted 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
         Caption         =   "Show Formatted Text"
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   60
         TabIndex        =   16
         Top             =   300
         Value           =   1  'Checked
         Width           =   1905
      End
      Begin VB.CommandButton cmdProcessAll 
         Caption         =   "Process All Items"
         Height          =   435
         Left            =   4050
         TabIndex        =   11
         Top             =   150
         Width           =   2025
      End
      Begin VB.CommandButton cmdProcess 
         Caption         =   "Process Item"
         Height          =   435
         Left            =   6120
         TabIndex        =   10
         Top             =   150
         Width           =   1545
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   435
         Left            =   7710
         TabIndex        =   9
         Top             =   150
         Width           =   1545
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   435
         Left            =   9300
         TabIndex        =   8
         Top             =   150
         Width           =   1545
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   525
      Index           =   2
      Left            =   0
      TabIndex        =   12
      Top             =   7170
      Width           =   10905
      Begin MSComctlLib.ProgressBar pbrStatus 
         Height          =   255
         Left            =   60
         TabIndex        =   13
         Top             =   180
         Width           =   5205
         _ExtentX        =   9181
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   0
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   1
         Left            =   5310
         TabIndex        =   14
         Top             =   210
         Width           =   465
      End
   End
End
Attribute VB_Name = "frmProcessRaw"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Qrydef As Object
Private rstData As ADODB.Recordset
Private yPassdate As Date
Private myMessDef As New MessageDef
Private ResultOtherInfo As Variant

Public Property Let wPassDate(ByVal vNewValue As Date)
    yPassdate = vNewValue
End Property

Private Sub chkFormatted_Click()
    msfgSampleNum_EnterCell
End Sub

Private Sub chkShowAll_Click()
    fillGrid
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
Dim rstTemp As ADODB.Recordset
If Len(Trim(msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0))) > 0 Then
    If MsgBox("Are you sure you want to delete item?", vbYesNo + vbQuestion, "Delete") = vbYes Then
        Me.MousePointer = 11
        DoEvents
        showStatus True, "Deleting...", 2, 1
        Qrydef.myQuery 36, rstTemp, "'2','" & InstrumentID & "','','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0) & "'"
        fillGrid
        showStatus False
        Me.MousePointer = 0
    End If
End If
End Sub

Private Sub cmdProcess_Click()
With msfgSampleNum
If Len(Trim(msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0))) > 0 Then
    If MsgBox("Are you sure you want to process item?", vbYesNo + vbQuestion, "Processing") = vbYes Then
        DoEvents
        Me.MousePointer = 11
        showStatus True, "Processing...", 2, 1
        ProcessItem .TextMatrix(.Row, 4), .TextMatrix(.Row, 0), .Row
        fillGrid
        showStatus False
        cmdRefresh_Click
        Me.MousePointer = 0
    End If
End If
End With
End Sub

Private Sub cmdProcessAll_Click()
Dim ctr As Integer
With msfgSampleNum
If Len(Trim(msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0))) > 0 Then
    If MsgBox("Are you sure you want to process all items?", vbYesNo + vbQuestion, "Processing") = vbYes Then
        Me.MousePointer = 11
        For ctr = 1 To .Rows - 1
            DoEvents
            showStatus True, "Processing " & .TextMatrix(ctr, 2), .Rows - 1, ctr
            ProcessItem .TextMatrix(ctr, 4), .TextMatrix(ctr, 0), ctr
        Next ctr
        showStatus False
        fillGrid
        cmdRefresh_Click
        Me.MousePointer = 0
    End If
End If
End With
End Sub

Private Sub cmdRefresh_Click()
    fillGrid
End Sub

Private Sub dtpResultdate_Change()
    fillGrid
End Sub

Private Sub Form_Load()
    EmbossText Me
    chkShowAll.BackColor = Val(GetSetting("Medsys Forms", "FormColor", "BodyFrame", CStr(vbButtonFace)))
    chkFormatted.BackColor = Val(GetSetting("Medsys Forms", "FormColor", "BodyFrame", CStr(vbButtonFace)))
    chkShowAll.ForeColor = Val(GetSetting("Medsys Forms", "FormColor", "InputLabels", CStr(vbButtonText)))
    chkFormatted.ForeColor = Val(GetSetting("Medsys Forms", "FormColor", "InputLabels", CStr(vbButtonText)))
    setGrid
    dtpResultdate.value = yPassdate
    Set Qrydef = CreateObject("HostDll.QueryDef")
    fillGrid
    showStatus False
End Sub

Private Sub setGrid()
With msfgSampleNum
    .Clear
    .ColWidth(0) = 0
    .ColWidth(1) = 0
    .ColWidth(2) = 2500
    .ColWidth(3) = 0
    .ColWidth(4) = 0
    .ColWidth(5) = 0
    .ColWidth(6) = 0
End With
End Sub

Private Sub msfgSampleNum_EnterCell()
With msfgSampleNum
    If Len(Trim(.TextMatrix(.Row, 4))) > 0 Then
        ResultOtherInfo = myMessDef.get_OtherResultInfo(findRecorsetData(rstData, .TextMatrix(.Row, 2)))
        If chkFormatted.value = 1 Then
            rtbDisplay.Text = DisplayResult2Text(myMessDef.segment_OBX(findRecorsetData(rstData, .TextMatrix(.Row, 2))), ResultOtherInfo, Format(Mid(.TextMatrix(.Row, 2), 1, 19), "mmmm dd, yyyy") & " " & Format(Mid(.TextMatrix(.Row, 2), 1, 19), "h:mm:ss AMPM"))
        Else
            rtbDisplay.Text = findRecorsetData(rstData, .TextMatrix(.Row, 2))
        End If
    End If
End With
End Sub

Private Sub fillGrid()
Dim tempStr As String
tempStr = IIf(chkShowAll.value = 1, "2", "0")
Me.MousePointer = 11
    Qrydef.myQuery 37, rstData, "'" & tempStr & "','" & InstrumentID & "','" & Format(dtpResultdate.value, "MM/dd/yyyy") & "'"
    If rstData.RecordCount > 0 Then
        Set msfgSampleNum.DataSource = rstData
        msfgSampleNum_EnterCell
        If chkShowAll.value = 1 Then
            cmdProcessAll.Enabled = False
            cmdDelete.Enabled = False
            cmdProcess.Enabled = True
        Else
            cmdProcessAll.Enabled = True
            cmdDelete.Enabled = True
            cmdProcess.Enabled = True
        End If
'        cmdProcess.Enabled = True
'        cmdProcessAll.Enabled = True
'        cmdDelete.Enabled = True
    Else
        msfgSampleNum.Clear
        rtbDisplay.Text = ""
        msfgSampleNum.Rows = 2
        cmdProcess.Enabled = False
        cmdProcessAll.Enabled = False
        cmdDelete.Enabled = False
    End If
Me.MousePointer = 0
End Sub

Private Sub ProcessItem(mess As String, mcode As String, Optional rownum As Integer)
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim strSql As String
Dim rstTemp As ADODB.Recordset
Dim sampleNum As String
Dim tempDate As String
ResultOtherInfo = myMessDef.get_OtherResultInfo(Replace(mess, "'", "''"))
myResults = Split(myMessDef.segment_OBX(Replace(mess, "'", "''")), vbCr)
counter = UBound(myResults) - 1
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    
    If UseDLDate Then
        tempDate = formatDT(Format(Mid(msfgSampleNum.TextMatrix(rownum, 2), 1, 19), "YYYYMMddHHmmss"), 3)
    Else
        tempDate = formatDT(myResults2(14), 3)
    End If

    If Len(ResultOtherInfo(3)) > 3 Then sampleNum = ResultOtherInfo(3) Else sampleNum = String(3 - Len(ResultOtherInfo(3)), "0") & ResultOtherInfo(3)
    strSql = "'" & InstrumentID & "','" & ResultOtherInfo(2) & "','" & sampleNum & "','" & tempDate _
            & "','" & myResults2(3) & "','" & myResults2(5) & "','" & _
            myResults2(6) & "','" & myResults2(8) & "','','0','" & ResultOtherInfo(5) & _
            "','" & ResultOtherInfo(4) & "','" & ResultOtherInfo(7) & "',Null,Null,'" & _
            ResultOtherInfo(8) & "','" & ResultOtherInfo(9) & "','" & ResultOtherInfo(10) & "','" & _
            ResultOtherInfo(11) & "','" & ResultOtherInfo(12) & "','" & ResultOtherInfo(13) & "','" & _
            ResultOtherInfo(14) & "','" & ResultOtherInfo(15) & "','" & ResultOtherInfo(16) & "','" & _
            ResultOtherInfo(17) & "','" & myResults2(1) & "','" & ResultOtherInfo(18) & "'"
        '~~~~sp_InstrumentSaveDLHemaResult
        Qrydef.myQuery 5, rstTemp, strSql
Next ctr1
Qrydef.myQuery 36, rstTemp, "'1','" & InstrumentID & "','','" & mcode & "'"
End Sub

Private Sub showStatus(show As Boolean, Optional message As String = "", Optional max As Integer = 100, Optional value As Integer = 100)
    pbrStatus.Visible = show
    lblLabels(1).Visible = show
    pbrStatus.max = max
    pbrStatus.value = value
    lblLabels(1).Caption = message
End Sub

Private Function findRecorsetData(rstTemp As ADODB.Recordset, findString As String) As String
With rstTemp
    .MoveFirst
    .Find "messagedatetime = '" & findString & "'"
    If Not .EOF Then
        findRecorsetData = .Fields("ResultMessage").value
    Else
        findRecorsetData = ""
    End If
End With
End Function


