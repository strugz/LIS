VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmDbMan 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Database Manager"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4125
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   4125
   StartUpPosition =   1  'CenterOwner
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
      Height          =   1035
      Left            =   5580
      TabIndex        =   19
      Top             =   420
      Width           =   5445
      _ExtentX        =   9604
      _ExtentY        =   1826
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      Caption         =   "Update Database Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1875
      Index           =   3
      Left            =   60
      TabIndex        =   14
      Top             =   4620
      Width           =   3975
      Begin VB.TextBox txtOldPassword 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1620
         PasswordChar    =   "*"
         TabIndex        =   5
         Top             =   390
         Width           =   2115
      End
      Begin VB.TextBox txtNewPassword 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1620
         PasswordChar    =   "*"
         TabIndex        =   6
         Top             =   720
         Width           =   2115
      End
      Begin VB.TextBox txtConfirmPassword 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1620
         PasswordChar    =   "*"
         TabIndex        =   7
         Top             =   1050
         Width           =   2115
      End
      Begin VB.CommandButton cmdChangePassword 
         Caption         =   "Change Passsword"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1980
         TabIndex        =   8
         Top             =   1440
         Width           =   1785
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Old Password:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   510
         TabIndex        =   17
         Top             =   450
         Width           =   1080
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "New Password:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   390
         TabIndex        =   16
         Top             =   780
         Width           =   1185
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Confirm Password:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   150
         TabIndex        =   15
         Top             =   1080
         Width           =   1395
      End
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   5850
      TabIndex        =   10
      Top             =   2940
      Width           =   3975
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Database Manager"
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
         TabIndex        =   11
         Top             =   150
         Width           =   1845
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   4545
      Index           =   0
      Left            =   60
      TabIndex        =   12
      Top             =   30
      Width           =   3975
      Begin VB.CommandButton cmdGenerateResultID 
         Caption         =   "Generate Result ID"
         Height          =   255
         Left            =   210
         TabIndex        =   24
         Top             =   4230
         Visible         =   0   'False
         Width           =   3555
      End
      Begin VB.CommandButton cmdCopy 
         Caption         =   "Copy Data from Old Database..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   180
         TabIndex        =   23
         Top             =   3450
         Width           =   3615
      End
      Begin VB.CommandButton cmdRestoreDB 
         Caption         =   "Restore Database from Backup"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   180
         TabIndex        =   3
         Top             =   2310
         Width           =   3615
      End
      Begin VB.CommandButton cmdClearBuffer 
         Caption         =   "Clear Host Spooler"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   180
         TabIndex        =   0
         Top             =   630
         Width           =   3615
      End
      Begin VB.CommandButton cmdArchive 
         Caption         =   "Archive Samples"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   180
         TabIndex        =   4
         Top             =   2880
         Width           =   3615
      End
      Begin VB.CommandButton cmdFixLink 
         Caption         =   "Link Database"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   180
         TabIndex        =   1
         Top             =   1200
         Width           =   3615
      End
      Begin VB.CommandButton cmdCompactDB 
         Caption         =   "Compact and Backup Database"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   180
         TabIndex        =   2
         Top             =   1740
         Width           =   3615
      End
      Begin MSComctlLib.ProgressBar pbrStatus 
         Height          =   135
         Left            =   210
         TabIndex        =   20
         Top             =   4260
         Width           =   3555
         _ExtentX        =   6271
         _ExtentY        =   238
         _Version        =   393216
         Appearance      =   0
      End
      Begin VB.Label lblStatus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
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
         Left            =   180
         TabIndex        =   21
         Top             =   4020
         Width           =   3555
      End
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Database Version"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Index           =   0
         Left            =   750
         TabIndex        =   22
         Top             =   210
         Width           =   2475
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   795
      Index           =   1
      Left            =   5610
      TabIndex        =   13
      Top             =   1770
      Width           =   3975
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   765
      Index           =   2
      Left            =   60
      TabIndex        =   18
      Top             =   6540
      Width           =   3975
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   120
         TabIndex        =   9
         Top             =   210
         Width           =   3795
      End
   End
End
Attribute VB_Name = "frmDbMan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private cForms As New ClassForms
Private CompactOnly As Boolean

Private Sub cmdChangePassword_Click()
Dim cnn1 As New ADODB.Connection
Dim dbLoc As String
On Error GoTo errorFound
dbLoc = Replace(Format(DBDatabase, ">"), "LABORATORY.MDB", "")
DoEvents
cmdChangePassword.Enabled = False
showStatus True, 1, 12, "Closing Connections..."
CloseConnection

showStatus True, 1, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\Laboratory.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 2, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\InstrumentResults.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 3, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\LabBuffer.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 4, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\LabPatientData.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 5, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\LabPatientValues.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 6, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\InstrumentRValues.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 6, 12, "Updating Password..."
cnn1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbLoc & "\LabRequestBuffer.mdb" & ";User Id=" & "" & ";Password=" & "" & ";" & "Jet OLEDB:Database Password=" & txtOldPassword.Text & ";"
cnn1.ConnectionTimeout = 30
cnn1.CursorLocation = adUseClient
cnn1.Mode = adModeShareExclusive
cnn1.Open
cnn1.Execute "alter database password " & IIf(Len(Trim(txtNewPassword.Text)) > 0, txtNewPassword.Text, "``") & " " & IIf(Len(Trim(txtOldPassword.Text)) > 0, txtOldPassword.Text, "``")
cnn1.Close

showStatus True, 7, 12, "Encrypting..."
If Len(Trim(txtNewPassword.Text)) > 0 Then SaveSetting "LMS", "LOCAL", "DATABASEPASSWORD", Blowfish.EncryptString(txtNewPassword.Text, myKey, True) Else SaveSetting "LMS", "LOCAL", "DATABASEPASSWORD", ""

showStatus True, 8, 12, "Retrieving Settings..."
GetDBSettings
showStatus True, 9, 12, "Opening Connections..."
OpenConnection
showStatus True, 10, 12, "Fixing Attatchments..."
FixLink DBDatabase, False
showStatus True, 11, 12, "Initializing Host Forms..."
setHostForms
showStatus True, 12, 12, "Initializing..."
txtOldPassword.Text = ""
txtNewPassword.Text = ""
txtConfirmPassword.Text = ""
showStatus True, 12, 12, "Done."
MsgBox "Password has been successfully changed!", vbInformation + vbOKOnly, App.ProductName
showStatus False
errorFound:
If Err.Number <> 0 Then
    MsgBox Err.Number & ": " & Err.Description
End If
End Sub

Private Sub cmdClearBuffer_Click()
Me.MousePointer = 11
fraBody(0).Enabled = False
If MsgBox("Are you sure you want to clear the instrument database buffer?", vbCritical + vbYesNo + vbDefaultButton2, App.ProductName) = vbYes Then
    myLocalConnection.Execute "delete from LabUnprocessed where instrumentid = '" & InstrumentID & "'"
    MsgBox "Instrument Database Buffer has been cleared.", vbOKOnly + vbInformation, App.ProductName
End If
fraBody(0).Enabled = True
Me.MousePointer = 0
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdCompactDB_KeyDown(KeyCode As Integer, Shift As Integer)
If Shift = 1 Then CompactOnly = True Else CompactOnly = False
End Sub

Private Sub cmdCopy_Click()
frmDataBaseCopy.Show 1
End Sub

Private Sub cmdFixLink_Click()
    DoEvents
    Me.MousePointer = 11
    showStatus True, 100, 100, "Attaching Database..."
    fraBody(0).Enabled = False
    FixLink DBDatabase, False
    lblStatus.Caption = "Done."
    MsgBox "Fixed Database Link.", vbOKOnly + vbInformation, App.ProductName
    fraBody(0).Enabled = True
    showStatus False
    Me.MousePointer = 0
End Sub

Private Sub showStatus(willShow As Boolean, Optional curCnt As Integer = 100, Optional totCnt As Integer = 100, Optional tStatus As String = "")
If willShow Then
    lblStatus.Visible = True
    pbrStatus.Visible = True
    pbrStatus.Max = totCnt
    pbrStatus.Value = curCnt
    lblStatus.Caption = tStatus
Else
    lblStatus.Visible = False
    pbrStatus.Visible = False
End If
End Sub

Private Sub cmdGenerateResultID_Click()
'Dim rstResults As ADODB.Recordset
'Dim myResultID As String
'Set rstResults = myConnection.Execute("Select Distinct InstrumentID, Resultdate, PatientName, AccessionnumOrg from tbLabInstrumentResults")
'If rstResults.RecordCount > 0 Then
'    rstResults.MoveFirst
'    myConnection.BeginTrans
'    Do While Not rstResults.EOF
'        myResultID = GenerateResultID(rstResults.Fields("InstrumentID").Value & rstResults.Fields("ResultDate").Value & rstResults.Fields("PatientName").Value & rstResults.Fields("AccessionNumOrg").Value)
'        myConnection.Execute "Update tbLabInstrumentResults set ResultID = '" & myResultID & "' " & _
'            "where InstrumentID = '" & _
'            rstResults.Fields("InstrumentID").Value & "' and PatientName = '" & Replace(rstResults.Fields("PatientName").Value, "'", "''") & "' and AccessionNumOrg = '" & _
'            rstResults.Fields("AccessionNumOrg").Value & "' and Resultdate = #" & rstResults.Fields("ResultDate").Value & "#"
'        rstResults.MoveNext
'    Loop
'    myConnection.CommitTrans
'End If
'myConnection.BeginTrans
myConnection.Execute "insert into tbLabInstrumentRValues (ResultID, ExamName, Result, Unit, Status, ResultStr, SortNum, StrResult, Specimen) select ResultID, ExamName, Result, Unit, Status, ResultStr, SortNum, StrResult, Specimen from tbLabInstrumentResults"
'myConnection.CommitTrans
End Sub

Private Sub Form_Load()
Dim rstVersion As ADODB.Recordset
setFormColors Me
CompactOnly = False
On Error GoTo errFound
pbrStatus.Visible = False
lblStatus.Visible = False
txtOldPassword.Text = ""
txtNewPassword.Text = ""
txtConfirmPassword.Text = ""
cmdChangePassword.Enabled = False
Set rstVersion = myConnection.Execute("Select * from tbVersion")
lblText(0).ToolTipText = DBDatabase
If DBServerType = "LOCAL DATABASE" Then
    lblText(0).Caption = "DB Version " & rstVersion.Fields("Major").Value & "." & rstVersion.Fields("Minor").Value
Else
    lblText(0).Caption = "[" & DBServerType & "]-" & rstVersion.Fields("Major").Value & "." & rstVersion.Fields("Minor").Value
    cmdFixLink.Enabled = False
    cmdCompactDB.Enabled = False
    cmdRestoreDB.Enabled = False
    cmdArchive.Enabled = False
    cmdCopy.Enabled = False
    fraBody(3).Enabled = False
End If
errFound:
    If Err.Number = -2147217865 Then
        lblText(0).Caption = "DB Version 1.0"
    ElseIf Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description
    End If
End Sub

Private Sub lblText_DblClick(Index As Integer)
    Shell "explorer " + Replace(Format(DBDatabase, ">"), "LABORATORY.MDB", ""), vbNormalFocus
End Sub

Private Sub MSHFlexGrid1_DblClick()
Dim ctr As Integer
With MSHFlexGrid1
    For ctr = 1 To .Rows - 1
        myConnection.Execute "Insert into tblabclassexams (InstrumentID, ClassID, ExamID, RangeUp, RangeDown, RangeUnit, Display, Active, RangeUpSI, RangeDownSI, RangeUnitSI, DisplaySI )" & _
            "Select '" & .TextMatrix(ctr, 1) & "','" & .TextMatrix(ctr, 2) & "','" & .TextMatrix(ctr, 3) & "'," & .TextMatrix(ctr, 7) & "," & .TextMatrix(ctr, 8) & ",'" & .TextMatrix(ctr, 4) & "','" & .TextMatrix(ctr, 5) & "',TRUE," & .TextMatrix(ctr, 9) & "," & .TextMatrix(ctr, 10) & ",'" & .TextMatrix(ctr, 12) & "','" & .TextMatrix(ctr, 11) & "'"
    Next ctr
    MsgBox "OK"
End With
End Sub

Private Sub txtConfirmPassword_Change()
    If txtNewPassword.Text = txtConfirmPassword.Text And txtOldPassword.Text = DBPassword Then
        cmdChangePassword.Enabled = True
    Else
        cmdChangePassword.Enabled = False
    End If
End Sub

Private Sub txtNewPassword_Change()
    If txtNewPassword.Text = txtConfirmPassword.Text And txtOldPassword.Text = DBPassword Then
        cmdChangePassword.Enabled = True
    Else
        cmdChangePassword.Enabled = False
    End If
End Sub

Private Sub txtOldPassword_Change()
    If txtNewPassword.Text = txtConfirmPassword.Text And txtOldPassword.Text = DBPassword Then
        cmdChangePassword.Enabled = True
    Else
        cmdChangePassword.Enabled = False
    End If
End Sub

