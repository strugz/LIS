VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "LMS PDFPrint"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10980
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   10980
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   5385
      Left            =   0
      TabIndex        =   2
      Top             =   30
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   9499
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      Tab             =   2
      TabsPerRow      =   4
      TabHeight       =   520
      TabCaption(0)   =   "Log"
      TabPicture(0)   =   "frmMain.frx":15162
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "lstStatus"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "wskMain"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Settings"
      TabPicture(1)   =   "frmMain.frx":1517E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label1"
      Tab(1).Control(1)=   "txtDirectory"
      Tab(1).Control(2)=   "cmdExportFolder"
      Tab(1).Control(3)=   "chkVerifyDB"
      Tab(1).Control(4)=   "cmdSaveSettings"
      Tab(1).Control(5)=   "cmdBrowseShell"
      Tab(1).Control(6)=   "txtShell"
      Tab(1).Control(7)=   "optUseInternal"
      Tab(1).Control(8)=   "optUseExternal"
      Tab(1).Control(9)=   "cdOpen"
      Tab(1).Control(10)=   "Frame1"
      Tab(1).ControlCount=   11
      TabCaption(2)   =   "Queue"
      TabPicture(2)   =   "frmMain.frx":1519A
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "lstSampleID"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "txtSampleID"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "txtStatus"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).ControlCount=   3
      TabCaption(3)   =   "PDF Extraction"
      TabPicture(3)   =   "frmMain.frx":151B6
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "cmdCheck"
      Tab(3).Control(1)=   "cmdExtract"
      Tab(3).Control(2)=   "dtpStart"
      Tab(3).Control(3)=   "dtpEnd"
      Tab(3).Control(4)=   "Label10"
      Tab(3).Control(5)=   "lblStatusExtract"
      Tab(3).Control(6)=   "Label9"
      Tab(3).Control(7)=   "Label8"
      Tab(3).ControlCount=   8
      Begin VB.CommandButton cmdCheck 
         Caption         =   "Check"
         Height          =   435
         Left            =   -66300
         TabIndex        =   48
         Top             =   1770
         Width           =   1995
      End
      Begin VB.CommandButton cmdExtract 
         Caption         =   "Queue for Extraction"
         Height          =   645
         Left            =   -70920
         TabIndex        =   45
         Top             =   3090
         Width           =   2625
      End
      Begin MSComCtl2.DTPicker dtpStart 
         Height          =   450
         Left            =   -71580
         TabIndex        =   43
         Top             =   1800
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   794
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   136249345
         CurrentDate     =   44033
      End
      Begin MSWinsockLib.Winsock wskMain 
         Left            =   -64500
         Top             =   630
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.Frame Frame1 
         Caption         =   "Export Name"
         Height          =   3075
         Left            =   -74970
         TabIndex        =   16
         Top             =   1890
         Width           =   10785
         Begin VB.CheckBox chkRestricted 
            Caption         =   "Export ""Restricted Viewing"" requests"
            Height          =   225
            Left            =   6750
            TabIndex        =   49
            Top             =   2670
            Width           =   3315
         End
         Begin VB.ComboBox cboPrimary 
            Height          =   330
            Left            =   3900
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   2610
            Width           =   2595
         End
         Begin VB.TextBox txtExtension 
            Enabled         =   0   'False
            Height          =   315
            Left            =   10080
            TabIndex        =   38
            Text            =   "pdf"
            Top             =   180
            Width           =   645
         End
         Begin VB.ComboBox cboSF21 
            Height          =   330
            Left            =   1980
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   1740
            Width           =   2565
         End
         Begin VB.ComboBox cboSF22 
            Height          =   330
            Left            =   4920
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   1740
            Width           =   2655
         End
         Begin VB.ComboBox cboSF23 
            Height          =   330
            Left            =   8040
            Style           =   2  'Dropdown List
            TabIndex        =   32
            Top             =   1740
            Width           =   2655
         End
         Begin VB.ComboBox cboSF13 
            Height          =   330
            Left            =   8010
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   930
            Width           =   2685
         End
         Begin VB.ComboBox cboSF12 
            Height          =   330
            Left            =   4890
            Style           =   2  'Dropdown List
            TabIndex        =   29
            Top             =   930
            Width           =   2685
         End
         Begin VB.ComboBox cboSF11 
            Height          =   330
            Left            =   1980
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   930
            Width           =   2595
         End
         Begin VB.CheckBox chkSF1 
            Caption         =   "Create Sub Folder 1"
            Height          =   225
            Left            =   90
            TabIndex        =   26
            Top             =   990
            Width           =   1965
         End
         Begin VB.CommandButton cmdEF2 
            Caption         =   "..."
            Height          =   315
            Left            =   10380
            TabIndex        =   25
            Top             =   1380
            Width           =   345
         End
         Begin VB.TextBox txtEF2 
            Height          =   315
            Left            =   1980
            Locked          =   -1  'True
            TabIndex        =   24
            Top             =   1380
            Width           =   8385
         End
         Begin VB.CheckBox chkSF2 
            Caption         =   "Create Sub Folder 2"
            Height          =   225
            Left            =   90
            TabIndex        =   23
            Top             =   1800
            Width           =   2025
         End
         Begin VB.CommandButton cmdEF1 
            Caption         =   "..."
            Height          =   315
            Left            =   10380
            TabIndex        =   22
            Top             =   570
            Width           =   345
         End
         Begin VB.TextBox txtEF1 
            Height          =   315
            Left            =   1980
            Locked          =   -1  'True
            TabIndex        =   21
            Top             =   570
            Width           =   8385
         End
         Begin VB.CheckBox chkEF2 
            Caption         =   "Export Folder (HIS)"
            Height          =   225
            Left            =   90
            TabIndex        =   20
            Top             =   1410
            Width           =   1875
         End
         Begin VB.CheckBox chkEF1 
            Caption         =   "Export Folder (LIS)"
            Height          =   225
            Left            =   90
            TabIndex        =   19
            Top             =   630
            Width           =   2175
         End
         Begin VB.TextBox txtFileName 
            Height          =   315
            Left            =   990
            TabIndex        =   17
            Top             =   180
            Width           =   8895
         End
         Begin VB.CheckBox chkExportCondition 
            Caption         =   "Do not export if value of the field is empty (HIS)"
            Height          =   225
            Left            =   90
            TabIndex        =   40
            Top             =   2670
            Width           =   4185
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "."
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
            Left            =   9960
            TabIndex        =   37
            Top             =   240
            Width           =   60
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "/"
            Height          =   210
            Left            =   4680
            TabIndex        =   36
            Top             =   1800
            Width           =   45
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "/"
            Height          =   210
            Left            =   7800
            TabIndex        =   35
            Top             =   1800
            Width           =   45
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "/"
            Height          =   210
            Left            =   7800
            TabIndex        =   30
            Top             =   990
            Width           =   45
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "/"
            Height          =   210
            Left            =   4680
            TabIndex        =   28
            Top             =   990
            Width           =   45
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "File Name:"
            Height          =   210
            Left            =   210
            TabIndex        =   18
            Top             =   240
            Width           =   735
         End
      End
      Begin MSComDlg.CommonDialog cdOpen 
         Left            =   -74970
         Top             =   4710
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.OptionButton optUseExternal 
         Caption         =   "Use Shell"
         Height          =   375
         Left            =   -74970
         TabIndex        =   15
         Top             =   1110
         Width           =   1575
      End
      Begin VB.OptionButton optUseInternal 
         Caption         =   "Use Internal"
         Height          =   225
         Left            =   -74940
         TabIndex        =   14
         Top             =   390
         Width           =   1845
      End
      Begin VB.TextBox txtShell 
         Enabled         =   0   'False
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
         Left            =   -74940
         TabIndex        =   13
         Text            =   "\"
         Top             =   1500
         Width           =   10365
      End
      Begin VB.CommandButton cmdBrowseShell 
         Caption         =   "..."
         Height          =   315
         Left            =   -64560
         TabIndex        =   12
         Top             =   1500
         Width           =   345
      End
      Begin VB.CommandButton cmdSaveSettings 
         Caption         =   "Save Settings"
         Height          =   315
         Left            =   -65790
         TabIndex        =   11
         Top             =   5010
         Width           =   1635
      End
      Begin VB.CheckBox chkVerifyDB 
         Caption         =   "Verify Database"
         Height          =   225
         Left            =   -72930
         TabIndex        =   10
         Top             =   390
         Width           =   2175
      End
      Begin VB.CommandButton cmdExportFolder 
         Caption         =   "..."
         Height          =   315
         Left            =   -64560
         TabIndex        =   8
         Top             =   720
         Visible         =   0   'False
         Width           =   315
      End
      Begin VB.TextBox txtDirectory 
         Height          =   315
         Left            =   -73920
         TabIndex        =   7
         Top             =   720
         Visible         =   0   'False
         Width           =   9345
      End
      Begin VB.TextBox txtStatus 
         Height          =   315
         Left            =   2850
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   900
         Visible         =   0   'False
         Width           =   2685
      End
      Begin VB.TextBox txtSampleID 
         Height          =   315
         Left            =   90
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   930
         Visible         =   0   'False
         Width           =   2715
      End
      Begin VB.ListBox lstSampleID 
         Appearance      =   0  'Flat
         Height          =   4440
         Left            =   60
         TabIndex        =   4
         Top             =   690
         Width           =   10755
      End
      Begin VB.ListBox lstStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   4350
         Left            =   -74880
         TabIndex        =   3
         Top             =   750
         Width           =   10665
      End
      Begin MSComCtl2.DTPicker dtpEnd 
         Height          =   450
         Left            =   -68550
         TabIndex        =   44
         Top             =   1770
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   794
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   136249345
         CurrentDate     =   44033
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Request Date"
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
         Left            =   -74790
         TabIndex        =   47
         Top             =   1830
         Width           =   2040
      End
      Begin VB.Label lblStatusExtract 
         Alignment       =   2  'Center
         Caption         =   "####"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   -74940
         TabIndex        =   46
         Top             =   2520
         Width           =   10725
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "To"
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
         Left            =   -69120
         TabIndex        =   42
         Top             =   1830
         Width           =   390
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "From"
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
         Left            =   -72480
         TabIndex        =   41
         Top             =   1830
         Width           =   795
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Export Folder:"
         Height          =   210
         Left            =   -74940
         TabIndex        =   9
         Top             =   780
         Visible         =   0   'False
         Width           =   1005
      End
   End
   Begin VB.Timer tmrProcess 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   4860
      Top             =   30
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      Height          =   495
      Left            =   0
      ScaleHeight     =   435
      ScaleWidth      =   10920
      TabIndex        =   0
      Top             =   5505
      Width           =   10980
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         Caption         =   "Disconnected"
         Height          =   210
         Left            =   90
         TabIndex        =   1
         Top             =   60
         Width           =   990
      End
   End
   Begin VB.Menu mnuSysTray 
      Caption         =   "SystemTray"
      Visible         =   0   'False
      Begin VB.Menu mnuPdfPrint 
         Caption         =   "Show LMS PDFPrint"
      End
   End
   Begin VB.Menu mnuFieldEx 
      Caption         =   "Field Explorer"
      Visible         =   0   'False
      Begin VB.Menu mnuField 
         Caption         =   "<Field0> - FIELD 0"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type BrowseInfo
    lngHwnd        As Long
    pIDLRoot       As Long
    pszDisplayName As Long
    lpszTitle      As Long
    ulFlags        As Long
    lpfnCallback   As Long
    lParam         As Long
    iImage         As Long
End Type

Private Const BIF_RETURNONLYFSDIRS = 1
Private Const MAX_PATH = 260

Private Declare Sub CoTaskMemFree Lib "ole32.dll" _
    (ByVal hMem As Long)

Private Declare Function lstrcat Lib "kernel32" _
   Alias "lstrcatA" (ByVal lpString1 As String, _
   ByVal lpString2 As String) As Long
   
Private Declare Function SHBrowseForFolder Lib "shell32" _
   (lpbi As BrowseInfo) As Long
   
Private Declare Function SHGetPathFromIDList Lib "shell32" _
   (ByVal pidList As Long, ByVal lpBuffer As String) As Long


Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

Private Const SYNCHRONIZE = &H100000
Private Const INFINITE = -1&


Private ySampleNumber As String
Public Event SampleIDReceive()
Public ReportForms As New clsFunction
Public UseInternal As Boolean

Private WithEvents SysTray As clsSysTray
Attribute SysTray.VB_VarHelpID = -1
Private rstExport As ADODB.Recordset
Private rstRemove As ADODB.Recordset
Private WaitForRefresh As Boolean
Private LMSConnected As Boolean

Private Sub cboSF12_Change()
    cboSF12_Click
End Sub

Private Sub cboSF12_Click()
    If cboSF12.Text = "" Then
        cboSF13.Enabled = False
        cboSF13.ListIndex = 0
    Else
        cboSF13.Enabled = True
    End If
End Sub

Private Sub cboSF11_Change()
    cboSF11_Click
End Sub

Private Sub cboSF11_Click()
    If cboSF11.Text = "" Then
        cboSF12.Enabled = False
        cboSF12.ListIndex = 0
    Else
        cboSF12.Enabled = True
    End If
End Sub

Private Sub cboSF22_Change()
    cboSF22_Click
End Sub

Private Sub cboSF22_Click()
    If cboSF22.Text = "" Then
        cboSF23.Enabled = False
        cboSF23.ListIndex = 0
    Else
        cboSF23.Enabled = True
    End If
End Sub

Private Sub cboSF21_Change()
    cboSF21_Click
End Sub

Private Sub cboSF21_Click()
    If cboSF21.Text = "" Then
        cboSF22.Enabled = False
        cboSF22.ListIndex = 0
    Else
        cboSF22.Enabled = True
    End If
End Sub

Private Sub cmdBrowseShell_Click()
With cdOpen
    .DialogTitle = "Open Editor"
    .Filter = "Executable|*.exe"
    .ShowOpen
    If Len(cdOpen.FileName) > 0 Then
        txtShell.Text = cdOpen.FileName
    End If
End With
End Sub

Private Sub cmdCheck_Click()
Dim mSql As String
Dim rstTemp As ADODB.Recordset
mSql = "select distinct reqval.RVSampleID as [Verified] from tbLabRequestValues as reqval " & _
    "left outer join tbLabRequestMaster as reqhdr on reqval.RVRequestID = reqhdr.RequestID " & _
    "where reqhdr.RequestDate between '" & Format(dtpStart.Value, "yyyymmdd") & " 00:00' AND '" & Format(dtpEnd.Value, "yyyymmdd") & " 23:59' and reqval.rvstatus = '5' "
Set rstTemp = myConnection.Execute(mSql)
If rstTemp.RecordCount > 0 Then
    lblStatusExtract.Caption = rstTemp.RecordCount & " record(s) found"
Else
    lblStatusExtract.Caption = "No record found"
End If
Set rstTemp = Nothing
End Sub

Private Sub cmdEF1_Click()
txtEF1.Text = BrowseForFolder(Me.hwnd, "Browse for Export Folder")
If Right(Trim(txtEF1.Text), 1) <> "\" Then
    txtEF1.Text = txtEF1.Text & "\"
End If
End Sub

Private Sub cmdEF2_Click()
txtEF2.Text = BrowseForFolder(Me.hwnd, "Browse for Export Folder")
If Right(Trim(txtEF2.Text), 1) <> "\" Then
    txtEF2.Text = txtEF2.Text & "\"
End If
End Sub

Private Sub cmdExportFolder_Click()
    txtDirectory.Text = BrowseForFolder(Me.hwnd, "Browse for Requests Folder")
    If Right(Trim(txtDirectory.Text), 1) <> "\" Then
        txtDirectory.Text = txtDirectory.Text & "\"
    End If
End Sub

Private Sub cmdExtract_Click()
Dim mSql As String
mSql = "INSERT INTO ftbResultExport (SampleID, ExportCommand) " & _
    "select distinct RVSampleID, '1' from tbLabRequestValues as reqval " & _
    "left outer join tbLabRequestMaster as reqhdr on reqval.RVRequestID = reqhdr.RequestID " & _
    "left outer join ftbResultExport as export on export.SampleID  = reqval.RVSampleID " & _
    "where reqhdr.RequestDate between '" & Format(dtpStart.Value, "yyyymmdd") & "' AND '" & Format(dtpEnd.Value, "yyyymmdd") & "' and reqval.rvstatus = '5' and isnull(export.SampleID,'') = ''"
myConnection.Execute mSql
MsgBox "Export Item Queued.", vbOKOnly + vbInformation, "Press OK to Continue"
WaitForRefresh = False
End Sub

Private Sub cmdSaveSettings_Click()
    SaveSetting App.CompanyName, App.Title, "ExportDirectory", txtDirectory.Text
    SaveSetting App.CompanyName, App.Title, "VerifyDB", Str(chkVerifyDB.Value)
    If optUseInternal.Value Then
        SaveSetting App.CompanyName, App.Title, "UseInternal", "1"
    Else
        SaveSetting App.CompanyName, App.Title, "UseInternal", "0"
    End If
    SaveSetting App.CompanyName, App.Title, "ShellFilename", txtShell.Text
    
    SaveSetting App.CompanyName, App.Title, "ExportFileName", txtFileName.Text
    SaveSetting App.CompanyName, App.Title, "ExportFolder1", txtEF1.Text
    SaveSetting App.CompanyName, App.Title, "ExportFolder2", txtEF2.Text
    
    SaveSetting App.CompanyName, App.Title, "EnableExportFolder1", CStr(chkEF1.Value)
    SaveSetting App.CompanyName, App.Title, "EnableExportFolder2", CStr(chkEF2.Value)
    
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder1", CStr(chkSF1.Value)
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder2", CStr(chkSF2.Value)
    
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder11", cboSF11.Text
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder12", cboSF12.Text
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder13", cboSF13.Text
    If cboSF11.Text = "" Then
        SaveSetting App.CompanyName, App.Title, "ExportSubFolder1", "0"
        chkSF1.Value = 0
    End If
    
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder21", cboSF21.Text
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder22", cboSF22.Text
    SaveSetting App.CompanyName, App.Title, "ExportSubFolder23", cboSF23.Text
    If cboSF21.Text = "" Then
        SaveSetting App.CompanyName, App.Title, "ExportSubFolder2", "0"
        chkSF2.Value = 0
    End If
    
    If chkExportCondition.Value = 1 And Len(Trim(cboPrimary.Text)) > 0 Then
        SaveSetting App.CompanyName, App.Title, "EnableExportCondition", CStr(chkExportCondition.Value)
        SaveSetting App.CompanyName, App.Title, "PrimaryField", cboPrimary.Text
    Else
        SaveSetting App.CompanyName, App.Title, "EnableExportCondition", "0"
        SaveSetting App.CompanyName, App.Title, "PrimaryField", ""
        chkExportCondition.Value = 0
    End If
    SaveSetting App.CompanyName, App.Title, "ExportRestricted", CStr(chkRestricted.Value)
    MsgBox "Saved", vbOKOnly + vbInformation, "Settings"
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Load()
Dim PrevHwnd As Long
Dim tempStr As String
Dim mSampleID As String
LMSConnected = False
Set fsoFiles = CreateObject("Scripting.FileSystemObject")
tmrProcess.Enabled = False
WaitForRefresh = False
UseInternal = Val(GetSetting(App.CompanyName, App.Title, "UseInternal", "1"))
txtDirectory.Text = GetSetting(App.CompanyName, App.Title, "ExportDirectory", "")
chkVerifyDB.Value = Val(GetSetting(App.CompanyName, App.Title, "VerifyDB", "0"))
txtShell.Text = GetSetting(App.CompanyName, App.Title, "ShellFilename", "\")
If UseInternal Then
    optUseInternal.Value = True
Else
    optUseExternal.Value = True
End If
wskMain.Close
wskMain.RemoteHost = wskMain.LocalIP
wskMain.RemotePort = "1010"
wskMain.Connect
lstStatus.AddItem "Establishing LMS Director Connection..."
tempStr = Command
tempStr = ProcessCommand(Command)
If App.PrevInstance Then
    PrevHwnd = Val(GetSetting(App.CompanyName, App.Title, "HwndSampleID", 0))
        If PrevHwnd <> 0 Then
            If Len(tempStr) > 0 Then
                SendMessage PrevHwnd, WM_SETTEXT, 0, ByVal tempStr
            End If
            Unload Me
            Exit Sub
        End If
Else
    SaveSetting App.CompanyName, App.Title, "HwndSampleID", txtSampleID.hwnd
    PrevHwnd = Val(GetSetting(App.CompanyName, App.Title, "HwndSampleID", 0))
    tmrProcess.Enabled = True
End If
If myConnection.State = 1 Then
    LoadFieldExplorer
    txtFileName.Text = GetSetting(App.CompanyName, App.Title, "ExportFileName", "")
    chkEF1.Value = Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder1", "0"))
    chkEF2.Value = Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder2", "0"))

    txtEF1.Text = GetSetting(App.CompanyName, App.Title, "ExportFolder1", "")
    txtEF2.Text = GetSetting(App.CompanyName, App.Title, "ExportFolder2", "")

    chkSF1.Value = Val(GetSetting(App.CompanyName, App.Title, "ExportSubFolder1", "0"))
    chkSF2.Value = Val(GetSetting(App.CompanyName, App.Title, "ExportSubFolder2", "0"))

    cboSF11.ListIndex = findCboIndex(cboSF11, GetSetting(App.CompanyName, App.Title, "ExportSubFolder11", ""))
    cboSF12.ListIndex = findCboIndex(cboSF12, GetSetting(App.CompanyName, App.Title, "ExportSubFolder12", ""))
    cboSF13.ListIndex = findCboIndex(cboSF13, GetSetting(App.CompanyName, App.Title, "ExportSubFolder13", ""))

    cboSF21.ListIndex = findCboIndex(cboSF21, GetSetting(App.CompanyName, App.Title, "ExportSubFolder21", ""))
    cboSF22.ListIndex = findCboIndex(cboSF22, GetSetting(App.CompanyName, App.Title, "ExportSubFolder22", ""))
    cboSF23.ListIndex = findCboIndex(cboSF23, GetSetting(App.CompanyName, App.Title, "ExportSubFolder23", ""))
    
    chkExportCondition.Value = Val(GetSetting(App.CompanyName, App.Title, "EnableExportCondition", "0"))
    cboPrimary.ListIndex = findCboIndex(cboPrimary, GetSetting(App.CompanyName, App.Title, "PrimaryField", ""))
    chkRestricted.Value = Val(GetSetting(App.CompanyName, App.Title, "ExportRestricted", "0"))
    GetStartDate
'    txtSampleID.Text = "H20296030001"
'    txtSampleID.Text = "L19197020001"
'    txtSampleID.Text = "H20296030002"
'    txtSampleID.Text = "L17004010003~0"
End If
End Sub

Public Sub ResultPrint(mRefNum As String, Optional mUserID As String = "", _
    Optional mFolder As String = "", Optional mFileName As String = "", Optional mIndex As String)
Dim myReport() As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim mFileStream As New ADODB.Stream
Dim ctr As Integer
Dim tempFilePath As String
Dim OpenReport As String
Dim arrTemp1() As String
Dim arrTemp2() As String
Dim MultiReport As Boolean
Dim newRefNum As String
Dim mProcType As String
Dim RestrictedReportID As String
RestrictedReportID = ""
mProcType = Left(mRefNum, 1)
newRefNum = Mid(mRefNum, 2)
LDSend "PROCESS|" & newRefNum & "|START|" & mIndex
If myConnection.State = 1 Then
    myConnection.Close
    myConnection.Open
End If
MultiReport = False
tempStr = ""
Set rstTemp = myConnection.Execute("sp_GetDefaultResultForm '" & newRefNum & "'")
If rstTemp.RecordCount > 0 Then
    If rstTemp.RecordCount > 1 Then MultiReport = True
    rstTemp.MoveFirst
    ctr = 1
    Do While Not rstTemp.EOF
        If Val(GetSetting(App.CompanyName, App.Title, "ExportRestricted", "0")) = 0 And rstTemp.Fields(8).Value = True Then
            If Len(Trim(RestrictedReportID)) = 0 Then
                RestrictedReportID = GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
            Else
                RestrictedReportID = RestrictedReportID & "|" & GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
            End If
        Else
            If Len(tempStr) = 0 Then
                tempStr = GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
            Else
                tempStr = tempStr & "|" & GetReportID(rstTemp.Fields("ReportID").Value & "", rstTemp.Fields("SavedReportID").Value & "")
            End If
        End If
        ctr = ctr + 1
        rstTemp.MoveNext
    Loop
End If

If Len(Trim(tempStr)) > 0 Then
    myReport = Split(tempStr, "|")
    tempStr = ""
    tempFilePath = ""
    For ctr = 0 To UBound(myReport)
        If IsConfidential(myReport(ctr), RestrictedReportID) = False Then
            Set rstTemp = myConnection.Execute("sp_ReportFormSection_SelectID '" & myReport(ctr) & "'")
            If rstTemp.RecordCount > 0 Then
                rstTemp.MoveFirst
                If Len(rstTemp.Fields("ReportFile").Value) > 0 Then
                    If mFileStream.State = adStateOpen Then mFileStream.Close
                    With mFileStream
                        .Type = adTypeBinary
                        .Open
                        .Write rstTemp.Fields("ReportFile").Value
                        tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & rstTemp.Fields("ReportName").Value & ""
                        .SaveToFile tempFilePath, adSaveCreateOverWrite
                        If ctr = 0 Then
                            tempStr = rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                          "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                          rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                          rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                          rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                          rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                          rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                        Else
                            tempStr = tempStr & vbCr & rstTemp.Fields("ReportDescription").Value & "^" & tempFilePath & "^" & rstTemp.Fields("ReportSize").Value & _
                                          "^" & rstTemp.Fields("ReportSigSection1") & "^" & rstTemp.Fields("ReportSigSection2") & "^" & _
                                          rstTemp.Fields("ReportSigObject1") & "^" & rstTemp.Fields("ReportSigObject2") & "^" & _
                                          rstTemp.Fields("ReportSigField1") & "^" & rstTemp.Fields("ReportSigField2") & "^" & _
                                          rstTemp.Fields("RSS1idx") & "^" & rstTemp.Fields("RSS2idx") & "^" & _
                                          rstTemp.Fields("RSO1idx") & "^" & rstTemp.Fields("RSO2idx") & "^" & _
                                          rstTemp.Fields("RSF1idx") & "^" & rstTemp.Fields("RSF2idx")
                        End If
                    End With
                End If
            End If
        End If
    Next ctr
End If

If Len(Trim(tempStr)) > 0 Then
    OpenReport = OpenReportResult(tempStr, newRefNum, mUserID)
Else
    OpenReport = "No Record"
End If

If OpenReport <> "Error" Then
    If OpenReport = "No Record" Then
        'MsgBox "Report not set or no data to display.", vbInformation + vbOKOnly, "Report Error"
        DisplayLog "No Record found or Confidential Result for " & newRefNum
        LDSend "PROCESS|" & newRefNum & "|NOFOUND|" & mIndex
        myConnection.Execute "Delete from ftbResultExport where SampleID = '" & newRefNum & "'"
        'SendStatus "NODATA|" & newRefNum
    ElseIf OpenReport <> "Done" Then
        'SendStatus "EXPORTSTART|" & newRefNum
        ExportReport newRefNum, "PDF", "PDFEXPORT", tempStr, mProcType, mIndex
        LDSend "PROCESS|" & newRefNum & "|DONE|" & mIndex
    End If
Else
'    SendStatus "ERROR|" & Err.Number & ": " & Err.Description
    LDSend "PROCESS|" & newRefNum & "|ERROR|" & mIndex
    myConnection.Execute "Delete from ftbResultExport where SampleID = '" & newRefNum & "'"
End If
End Sub

Private Function IsConfidential(mReportID As String, mRIDlist As String) As Boolean
Dim arrTemp() As String
Dim ctr As Integer
Dim tempBool As Boolean
tempBool = False
If Len(Trim(mRIDlist)) > 0 Then
    arrTemp = Split(mRIDlist, "|")
    For ctr = 0 To UBound(arrTemp)
        If Trim(mReportID) = Trim(arrTemp(ctr)) Then
            tempBool = True
            Exit For
        End If
    Next ctr
End If
IsConfidential = tempBool
End Function

Private Function GetReportID(CurrentReportID As String, SavedReportID As String) As String
If Len(Trim(SavedReportID)) > 0 Then
    GetReportID = SavedReportID
Else
    GetReportID = CurrentReportID
End If
End Function

Private Sub Form_Unload(Cancel As Integer)
    If myConnection.State = 1 Then myConnection.Close
End Sub

Private Sub lstSampleID_Click()

End Sub

Private Sub lstStatus_Click()
    lstStatus.TooltipText = lstStatus.Text
End Sub

Private Sub mnuField_Click(Index As Integer)
    txtFileName.SelText = mnuField(Index).Tag
    If txtFileName.Enabled Then txtFileName.SetFocus
End Sub


Private Sub optUseExternal_Click()
    If optUseInternal.Value Then
        cmdExportFolder.Enabled = True
        chkVerifyDB.Enabled = True
        cmdBrowseShell.Enabled = False
        txtDirectory.Enabled = True
    Else
        cmdExportFolder.Enabled = False
        chkVerifyDB.Enabled = False
        cmdBrowseShell.Enabled = True
        txtDirectory.Enabled = False
    End If
End Sub

Private Sub optUseInternal_Click()
    If optUseInternal.Value Then
        cmdExportFolder.Enabled = True
        chkVerifyDB.Enabled = True
        cmdBrowseShell.Enabled = False
        txtDirectory.Enabled = True
    Else
        cmdExportFolder.Enabled = False
        chkVerifyDB.Enabled = False
        cmdBrowseShell.Enabled = True
        txtDirectory.Enabled = False
    End If
End Sub

Private Sub tmrProcess_Timer()
'"sp_ReqExamStatus_Select '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & ySpecimen & "','" & ySectionID & "'"
Dim TimeStart As Date
Dim TimeEnd As Date
Dim ContinueProcess As Boolean
Dim arrTemp() As String
Dim tempStr As String
On Error GoTo errFound
ContinueProcess = False
tempStr = ""
If lblStatus.Caption = "Connected" Then
    Do While lstSampleID.ListCount > 0
        lstSampleID.ListIndex = 0
        TimeStart = Now
        If UseInternal Then
            If lstSampleID.Text = "ALL" Then
                ContinueProcess = False
            Else
                If InStr(1, lstSampleID.Text, "~") Then
                    arrTemp = Split(lstSampleID.Text, "~")
                    Select Case Left(arrTemp(0), 1)
                        Case "H"
                            DisplayLog "HIS Export for SampleID:" & Mid(arrTemp(0), 2) & "..."
                            ContinueProcess = True
                        Case "L"
                            DisplayLog "LIS Export for SampleID:" & Mid(arrTemp(0), 2) & "..."
                            ContinueProcess = True
                        Case Else
                            DisplayLog "Unable to process SampleID:" & arrTemp(0) & "..."
                    End Select
                    If ContinueProcess Then
        '                LDSend "PROCESS|" & lstSampleID.Text & "|START|" & arrTemp(1)
                        ResultPrint arrTemp(0), , txtDirectory.Text, "TEST.PDF", arrTemp(1)
        '                LDSend "PROCESS|" & lstSampleID.Text & "|DONE|" & arrTemp(1)
                        TimeEnd = Now
                        DisplayLog "PDF Export for SampleID:" & Mid(lstSampleID.Text, 2) & "(" & DateDiff("s", TimeStart, TimeEnd) & "s)"
                    End If
                Else
                    Select Case Left(lstSampleID.Text, 1)
                        Case "H"
                            DisplayLog "HIS Export for SampleID:" & Mid(lstSampleID.Text, 2) & "..."
                            ContinueProcess = True
                        Case "L"
                            DisplayLog "LIS Export for SampleID:" & Mid(lstSampleID.Text, 2) & "..."
                            ContinueProcess = True
                        Case Else
                            DisplayLog "Unable to process SampleID:" & lstSampleID.Text & "..."
                    End Select
                    If ContinueProcess Then
        '                LDSend "PROCESS|" & lstSampleID.Text & "|START|" & arrTemp(1)
                        ResultPrint lstSampleID.Text, , txtDirectory.Text, "TEST.PDF", 0
        '                LDSend "PROCESS|" & lstSampleID.Text & "|DONE|" & arrTemp(1)
                        TimeEnd = Now
                        DisplayLog "PDF Export for SampleID:" & Mid(lstSampleID.Text, 2) & "(" & DateDiff("s", TimeStart, TimeEnd) & "s)"
                    End If
                End If
            End If
        Else
            If Left(lstSampleID.Text, 1) = "H" Then
                DisplayLog "HIS Export for SampleID:" & lstSampleID.Text & "..."
                ShellAndWait txtShell.Text & " " & Mid(lstSampleID.Text, 2), vbHide
                TimeEnd = Now
                DisplayLog "PDF Export for SampleID:" & lstSampleID.Text & "(" & DateDiff("s", TimeStart, TimeEnd) & "s)"
            Else
                DisplayLog "Unable to process SampleID:" & lstSampleID.Text & "..."
            End If
        End If
        lstSampleID.RemoveItem 0
    Loop
    ProcessPending
End If
errFound:
    If Err.Number <> 0 Then
        DisplayLog "Error at " & Now & "> " & Err.Number & ": " & Err.Description
        Err.Clear
        Resume Next
    End If
End Sub

Private Sub txtFileName_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbRightButton Then
        txtFileName.Enabled = False
        txtFileName.Enabled = True
        PopupMenu mnuFieldEx
    End If
End Sub

Private Sub txtSampleID_Change()
If Len(txtSampleID.Text) > 0 Then
    If myConnection.State = 1 Then
        myConnection.Close
        myConnection.Open
    End If
    lstSampleID.AddItem txtSampleID.Text
    txtSampleID.Text = ""
End If
End Sub

Private Function ProcessCommand(mCommand As String) As String
Dim tempStr As String
Dim tempHwnd As String
Dim arrDB() As String
Dim connString As String
On Error GoTo errFound
Select Case Format(Mid(mCommand, 1, InStr(1, mCommand, "=")), ">")
        Case "SAMPLEID="
            tempStr = Mid(mCommand, Len(Mid(mCommand, 1, InStr(1, mCommand, "="))) + 1)
        Case "CONNECT="
            DisplayLog "Attempting to connect to database..."
            tempStr = Mid(mCommand, Len(Mid(mCommand, 1, InStr(1, mCommand, "="))) + 1)
            arrDB = Split(tempStr, ",")
            If UCase(Trim(arrDB(4))) = "1" Or UCase(Trim(arrDB(4))) = "TRUE" Then
                connString = "Provider=" & arrDB(5) & ";Server=" & arrDB(0) & ";Database=" & arrDB(3) & ";Integrated Security=SSPI;;"
                DBSSPI = "1"
            Else
                connString = "Provider=" & arrDB(5) & ";Data Source=" & arrDB(0) & ";Initial Catalog=" & arrDB(3) & ";User Id=" & arrDB(1) & ";Password=" & arrDB(2)
                DBSSPI = "0"
            End If
            DBDatabase = arrDB(3)
            DBUserName = arrDB(1)
            DBPassword = arrDB(2)
            DBServer = arrDB(0)
            myConnection.ConnectionString = connString
            myConnection.ConnectionTimeout = 30
            myConnection.CursorLocation = adUseClient
            myConnection.Open
            If myConnection.State = 1 Then
                txtStatus.Text = "Connected"
                DisplayLog "Connected successfully"
            Else
                txtStatus.Text = "Disconnected"
                DisplayLog "Unable to connect to database."
            End If
            tempStr = ""
        Case "PROCESS="
            If Mid(mCommand, Len(Mid(mCommand, 1, InStr(1, mCommand, "="))) + 1) = "ALL" Then
                WaitForRefresh = False
            End If
        Case "HWNDSOURCE="
            tempHwnd = Mid(mCommand, Len(Mid(mCommand, 1, InStr(1, mCommand, "="))) + 1)
            SaveSetting App.CompanyName, App.Title, "HwndSource", tempHwnd
            SendStatus "CONNECTED|"
End Select
ProcessCommand = tempStr
errFound:
    If Err.Number <> 0 Then
        ProcessCommand = ""
    End If
End Function

Private Sub LoadFieldExplorer()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim ctr2 As Integer
Set rstTemp = myConnection.Execute("sp_ResultExportData ''")
cboSF11.Clear
cboSF12.Clear
cboSF13.Clear
cboSF21.Clear
cboSF22.Clear
cboSF23.Clear
cboPrimary.Clear

cboSF11.AddItem ""
cboSF12.AddItem ""
cboSF13.AddItem ""
cboSF21.AddItem ""
cboSF22.AddItem ""
cboSF23.AddItem ""
cboPrimary.AddItem ""
ctr2 = 1
If rstTemp.Fields.Count > 1 Then
    For ctr = 1 To rstTemp.Fields.Count - 1
        Load mnuField(ctr2)
        mnuField(ctr2).Caption = rstTemp.Fields(ctr).name
        mnuField(ctr2).Tag = "<" & rstTemp.Fields(ctr).name & ">"
        mnuField(ctr2).Visible = True
        
        If InStr(1, Format(rstTemp.Fields(ctr).name, ">"), "DATE") Then
            
            cboSF11.AddItem rstTemp.Fields(ctr).name
            cboSF12.AddItem rstTemp.Fields(ctr).name
            cboSF13.AddItem rstTemp.Fields(ctr).name
            cboSF21.AddItem rstTemp.Fields(ctr).name
            cboSF22.AddItem rstTemp.Fields(ctr).name
            cboSF23.AddItem rstTemp.Fields(ctr).name
            
            cboSF11.AddItem rstTemp.Fields(ctr).name & "#YEAR"
            cboSF12.AddItem rstTemp.Fields(ctr).name & "#YEAR"
            cboSF13.AddItem rstTemp.Fields(ctr).name & "#YEAR"
            cboSF21.AddItem rstTemp.Fields(ctr).name & "#YEAR"
            cboSF22.AddItem rstTemp.Fields(ctr).name & "#YEAR"
            cboSF23.AddItem rstTemp.Fields(ctr).name & "#YEAR"
        
            cboSF11.AddItem rstTemp.Fields(ctr).name & "#MONTH"
            cboSF12.AddItem rstTemp.Fields(ctr).name & "#MONTH"
            cboSF13.AddItem rstTemp.Fields(ctr).name & "#MONTH"
            cboSF21.AddItem rstTemp.Fields(ctr).name & "#MONTH"
            cboSF22.AddItem rstTemp.Fields(ctr).name & "#MONTH"
            cboSF23.AddItem rstTemp.Fields(ctr).name & "#MONTH"
        
            cboSF11.AddItem rstTemp.Fields(ctr).name & "#DAY"
            cboSF12.AddItem rstTemp.Fields(ctr).name & "#DAY"
            cboSF13.AddItem rstTemp.Fields(ctr).name & "#DAY"
            cboSF21.AddItem rstTemp.Fields(ctr).name & "#DAY"
            cboSF22.AddItem rstTemp.Fields(ctr).name & "#DAY"
            cboSF23.AddItem rstTemp.Fields(ctr).name & "#DAY"

            ctr2 = ctr2 + 1
            Load mnuField(ctr2)
            mnuField(ctr2).Caption = rstTemp.Fields(ctr).name & "-YEAR"
            mnuField(ctr2).Tag = "<" & rstTemp.Fields(ctr).name & "#YEAR>"
            mnuField(ctr2).Visible = True
        
            ctr2 = ctr2 + 1
            Load mnuField(ctr2)
            mnuField(ctr2).Caption = rstTemp.Fields(ctr).name & "-MONTH"
            mnuField(ctr2).Tag = "<" & rstTemp.Fields(ctr).name & "#MONTH>"
            mnuField(ctr2).Visible = True

            ctr2 = ctr2 + 1
            Load mnuField(ctr2)
            mnuField(ctr2).Caption = rstTemp.Fields(ctr).name & "-DAY"
            mnuField(ctr2).Tag = "<" & rstTemp.Fields(ctr).name & "#DAY>"
            mnuField(ctr2).Visible = True

        Else
            cboSF11.AddItem rstTemp.Fields(ctr).name
            cboSF12.AddItem rstTemp.Fields(ctr).name
            cboSF13.AddItem rstTemp.Fields(ctr).name
            cboSF21.AddItem rstTemp.Fields(ctr).name
            cboSF22.AddItem rstTemp.Fields(ctr).name
            cboSF23.AddItem rstTemp.Fields(ctr).name
        End If
        cboPrimary.AddItem rstTemp.Fields(ctr).name
        ctr2 = ctr2 + 1
    Next ctr
    cboSF11.ListIndex = 0
    cboSF21.ListIndex = 0
    cboPrimary.ListIndex = 0
    
    mnuField(0).Visible = False
End If
End Sub

Private Sub txtStatus_Change()
    If Len(Trim(txtStatus.Text)) > 0 Then
        lblStatus.Caption = txtStatus.Text
        txtStatus.Text = ""
    End If
End Sub

Private Function BrowseForFolder(ByVal lngHwnd As Long, ByVal strPrompt As String) As String

    On Error GoTo ehBrowseForFolder 'Trap for errors

    Dim intNull As Integer
    Dim lngIDList As Long, lngResult As Long
    Dim strPath As String
    Dim udtBI As BrowseInfo

    'Set API properties (housed in a UDT)
    With udtBI
        .lngHwnd = lngHwnd
        .lpszTitle = lstrcat(strPrompt, "")
        .ulFlags = BIF_RETURNONLYFSDIRS
    End With

    'Display the browse folder...
    lngIDList = SHBrowseForFolder(udtBI)

    If lngIDList <> 0 Then
        'Create string of nulls so it will fill in with the path
        strPath = String(MAX_PATH, 0)

        'Retrieves the path selected, places in the null
         'character filled string
        lngResult = SHGetPathFromIDList(lngIDList, strPath)

        'Frees memory
        Call CoTaskMemFree(lngIDList)

        'Find the first instance of a null character,
         'so we can get just the path
        intNull = InStr(strPath, vbNullChar)
        'Greater than 0 means the path exists...
        If intNull > 0 Then
            'Set the value
            strPath = Left(strPath, intNull - 1)
        End If
    End If

    'Return the path name
    BrowseForFolder = strPath
    Exit Function 'Abort

ehBrowseForFolder:

    'Return no value
    BrowseForFolder = Empty

End Function

Private Sub ShellAndWait(ByVal program_name As String, ByVal window_style As VbAppWinStyle)
Dim process_id As Long
Dim process_handle As Long

    ' Start the program.
    On Error GoTo ShellError
    process_id = Shell(program_name, window_style)
    On Error GoTo 0

    ' Hide.
    Me.Visible = False
    DoEvents

    ' Wait for the program to finish.
    ' Get the process handle.
    process_handle = OpenProcess(SYNCHRONIZE, 0, process_id)
    If process_handle <> 0 Then
        WaitForSingleObject process_handle, INFINITE
        CloseHandle process_handle
    End If

    ' Reappear.
    Me.Visible = True
    Exit Sub

ShellError:
    If Err.Number <> 0 Then
        DisplayLog Err.Number & ": " & Err.Description
    End If
End Sub

Private Sub SysTray_BalloonClicked()
    MsgBox "Balloon tip was clicked", vbInformation, "Notice"
End Sub

Private Sub SysTray_DoubleClick()
    SysTray.ShowBalloonTip "Double click tray icon", beInformation, "Balloon Tip"
End Sub

Private Sub SysTray_RightClick()
    PopupMenu Me.mnuSysTray
End Sub

Private Sub ProcessPending()
Dim arrTemp() As String
Dim ctr As Integer
If Not WaitForRefresh Then
    Set rstRemove = myConnection.Execute("Select SampleID, ExportLocation from ftbResultExport where ExportCommand='2'")
    If rstRemove.RecordCount > 0 Then
        rstRemove.MoveFirst
        Do While Not rstRemove.EOF
            If Len(Trim(rstRemove.Fields("ExportLocation").Value) & "") > 0 Then
                arrTemp = Split(rstRemove.Fields("Exportlocation").Value & "", "|")
                For ctr = 0 To UBound(arrTemp)
                    fsoFiles.DeleteFile arrTemp(ctr)
                    DisplayLog "Removed Export File: " & arrTemp(ctr)
                Next ctr
            End If
            myConnection.Execute "Update ftbResultExport set EXPORTDATE = NULL, EXPORTLOCATION = NULL," & _
            " EXPORTCOMMAND = '0' where SAMPLEID = '" & rstRemove.Fields("SampleID").Value & "'"
            rstRemove.MoveNext
        Loop
    End If
    Set rstExport = myConnection.Execute("Select top 100 SampleID from ftbResultExport where ExportCommand='1'")
    If Not rstExport.EOF And Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder1", "0")) = 1 Then
        rstExport.Requery
        If rstExport.RecordCount > 0 Then
            rstExport.MoveFirst
            Do While Not rstExport.EOF
                lstSampleID.AddItem "L" & rstExport.Fields("SampleID").Value & "~"
                rstExport.MoveNext
            Loop
        Else
            WaitForRefresh = True
        End If
    Else
        WaitForRefresh = True
    End If
End If
End Sub

Private Sub wskMain_Connect()
'If wskMain.State = 7 Then
'    wskMain.SendData "CANICONNECT"
'End If
End Sub

Private Sub wskMain_DataArrival(ByVal bytesTotal As Long)
Dim tempStr As String
wskMain.GetData tempStr
Select Case tempStr
    Case "OKTOCONNECT"
        lstStatus.AddItem "Connected to LMS Director."
        LMSConnected = True
End Select
tempStr = ""
End Sub

Public Sub LDSend(mess As String)
On Error GoTo errFound
    If LMSConnected Then wskMain.SendData mess & vbCr
errFound:
    If Err.Number > 0 Then
        lstStatus.AddItem Err.Number & ": " & Err.Description
    End If
End Sub

Private Sub GetStartDate()
Dim mSql As String
Dim rstTemp As ADODB.Recordset
mSql = "select MIN(reqhdr.RequestDate) as [StartDate] from tbLabRequestValues as reqval " & _
    "left outer join tbLabRequestMaster as reqhdr on reqval.RVRequestID = reqhdr.RequestID " & _
    "where reqval.rvstatus = '5'"
Set rstTemp = myConnection.Execute(mSql)
If rstTemp.RecordCount > 0 Then
    dtpStart.Value = rstTemp.Fields("StartDate").Value
Else
    dtpStart.Value = Now
End If

mSql = "select MAX(reqhdr.RequestDate) as [StartDate] from tbLabRequestValues as reqval " & _
    "left outer join tbLabRequestMaster as reqhdr on reqval.RVRequestID = reqhdr.RequestID " & _
    "where reqval.rvstatus = '5'"
Set rstTemp = myConnection.Execute(mSql)
If rstTemp.RecordCount > 0 Then
    dtpEnd.Value = rstTemp.Fields("StartDate").Value
Else
    dtpEnd.Value = Now
End If

cmdCheck_Click

Set rstTemp = Nothing
End Sub
