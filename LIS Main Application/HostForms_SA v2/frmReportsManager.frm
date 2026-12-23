VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmReportsManager 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Reports Manager"
   ClientHeight    =   8460
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   14970
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8460
   ScaleWidth      =   14970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdOpenEditor 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   14490
      TabIndex        =   26
      Top             =   90
      Width           =   405
   End
   Begin VB.TextBox txtEditor 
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
      Left            =   7830
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   90
      Width           =   6645
   End
   Begin VB.ComboBox cboFilter 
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
      Left            =   60
      Style           =   2  'Dropdown List
      TabIndex        =   24
      Top             =   60
      Width           =   5115
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   13650
      TabIndex        =   16
      Top             =   8010
      Width           =   1275
   End
   Begin VB.ComboBox cboValue 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8580
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   6480
      Visible         =   0   'False
      Width           =   1245
   End
   Begin VB.TextBox txtEntry 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8580
      TabIndex        =   6
      Top             =   6870
      Visible         =   0   'False
      Width           =   1245
   End
   Begin VB.TextBox txtEntryDisplay 
      BorderStyle     =   0  'None
      Height          =   345
      Left            =   8580
      TabIndex        =   5
      Top             =   7290
      Visible         =   0   'False
      Width           =   1245
   End
   Begin VB.ComboBox cboSelType 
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
      Height          =   345
      ItemData        =   "frmReportsManager.frx":0000
      Left            =   8580
      List            =   "frmReportsManager.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   6090
      Visible         =   0   'False
      Width           =   1245
   End
   Begin VB.ComboBox cboVarType 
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
      Height          =   345
      ItemData        =   "frmReportsManager.frx":0004
      Left            =   8580
      List            =   "frmReportsManager.frx":0017
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   5700
      Visible         =   0   'False
      Width           =   1245
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   2865
      Left            =   8490
      TabIndex        =   0
      Top             =   5100
      Width           =   6435
      _ExtentX        =   11351
      _ExtentY        =   5054
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   7
      FixedCols       =   0
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      BackColorBkg    =   12632256
      GridColor       =   -2147483627
      AllowBigSelection=   0   'False
      FocusRect       =   0
      HighLight       =   0
      GridLinesFixed  =   1
      AllowUserResizing=   1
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   7
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgReports 
      Height          =   4575
      Left            =   60
      TabIndex        =   1
      Top             =   510
      Width           =   14865
      _ExtentX        =   26220
      _ExtentY        =   8070
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      BackColorBkg    =   12632256
      GridColor       =   -2147483632
      FocusRect       =   0
      GridLinesFixed  =   1
      SelectionMode   =   1
      AllowUserResizing=   1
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSComDlg.CommonDialog cdBrowse 
      Left            =   7590
      Top             =   5280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame2 
      Height          =   2835
      Left            =   30
      TabIndex        =   4
      Top             =   5130
      Width           =   8415
      Begin VB.CheckBox chkEnabled 
         Caption         =   "Enable Report"
         Height          =   225
         Left            =   3630
         TabIndex        =   32
         Top             =   1830
         Width           =   2265
      End
      Begin VB.TextBox txtExtName 
         Height          =   345
         Left            =   6000
         Locked          =   -1  'True
         TabIndex        =   31
         Top             =   600
         Width           =   1155
      End
      Begin VB.CommandButton cmdConvert 
         Caption         =   "Convert"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1230
         TabIndex        =   30
         Top             =   960
         Visible         =   0   'False
         Width           =   2235
      End
      Begin RichTextLib.RichTextBox txtNote 
         Height          =   615
         Left            =   1260
         TabIndex        =   29
         Top             =   2190
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   1085
         _Version        =   393217
         MaxLength       =   254
         Appearance      =   0
         TextRTF         =   $"frmReportsManager.frx":004E
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "Edit"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3480
         TabIndex        =   21
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton cmdUpload 
         Caption         =   "Upload"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4710
         TabIndex        =   20
         Top             =   960
         Width           =   1245
      End
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1845
         Left            =   6000
         TabIndex        =   19
         Top             =   960
         Width           =   1155
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1845
         Left            =   7170
         TabIndex        =   15
         Top             =   960
         Width           =   1155
      End
      Begin VB.ComboBox cboSection 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1260
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1770
         Width           =   2175
      End
      Begin VB.TextBox txtDisplayName 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   1260
         TabIndex        =   13
         Top             =   1380
         Width           =   4695
      End
      Begin VB.CommandButton cmdBrowse 
         Caption         =   "Browse..."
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
         Left            =   7170
         TabIndex        =   12
         Top             =   600
         Width           =   1155
      End
      Begin VB.TextBox txtReportName 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   1260
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   600
         Width           =   4695
      End
      Begin VB.Label Label7 
         Caption         =   "Note"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   780
         TabIndex        =   28
         Top             =   2190
         Width           =   795
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "File Size"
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
         Left            =   510
         TabIndex        =   23
         Top             =   1050
         Width           =   600
      End
      Begin VB.Label lblSize 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0K"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   360
         Left            =   1260
         TabIndex        =   22
         Top             =   990
         Width           =   2205
      End
      Begin VB.Label lblReportID 
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1260
         TabIndex        =   18
         Top             =   210
         Width           =   7065
      End
      Begin VB.Label Label5 
         Caption         =   "Report ID"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   450
         TabIndex        =   17
         Top             =   270
         Width           =   885
      End
      Begin VB.Label Label1 
         Caption         =   "Report File"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   390
         TabIndex        =   10
         Top             =   660
         Width           =   1065
      End
      Begin VB.Label Label2 
         Caption         =   "Display Name"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   180
         TabIndex        =   9
         Top             =   1440
         Width           =   1155
      End
      Begin VB.Label Label4 
         Caption         =   "Section"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   600
         TabIndex        =   8
         Top             =   1830
         Width           =   795
      End
   End
   Begin MSComDlg.CommonDialog cdOpen 
      Left            =   14400
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label3 
      Caption         =   "EDITOR:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   7170
      TabIndex        =   27
      Top             =   150
      Width           =   855
   End
End
Attribute VB_Name = "frmReportsManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal hMem As Long)
Private Declare Function SHParseDisplayName Lib "shell32.dll" (ByVal pszName As Long, ByVal pbc As Long, ByRef ppidl As Long, ByVal sfgaoIn As Long, ByRef psfgaoOut As Long) As Long
Private Declare Function SHBrowseForFolder Lib "Shell32" (lpbi As BrowseInfo) As Long
Private Declare Function SHGetPathFromIDList Lib "Shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long

Private Const BIF_RETURNONLYFSDIRS = 1
Private Const MAX_PATH = 260
Private Type BrowseInfo
    hwndOwner      As Long
    pIDLRoot       As Long
    pszDisplayName As Long
    lpszTitle      As Long
    ulFlags        As Long
    lpfnCallback   As Long
    lParam         As Long
    iImage         As Long
End Type

Private SectionID As String
Private CurrReportID As String
Private FileStream As New ADODB.Stream

Public Function BrowseForFolder(Optional Title As String, Optional StartupDir As String) As String
    Dim lpIDList As Long
    Dim sBuffer As String
    Dim szTitle() As Byte
    Dim tBrowseInfo As BrowseInfo
    szTitle() = StrConv(Title & vbNullChar, vbFromUnicode)
    With tBrowseInfo
        .hwndOwner = Me.hWnd
        .lpszTitle = VarPtr(szTitle(0))
        .ulFlags = BIF_RETURNONLYFSDIRS
        If Len(StartupDir) Then
             Call SHParseDisplayName(StrPtr(StartupDir), ByVal 0&, .pIDLRoot, ByVal 0&, ByVal 0&)
        End If
    End With
    lpIDList = SHBrowseForFolder(tBrowseInfo)
    If tBrowseInfo.pIDLRoot Then Call CoTaskMemFree(tBrowseInfo.pIDLRoot)
    
    If (lpIDList) Then
        sBuffer = Space(MAX_PATH)
        SHGetPathFromIDList lpIDList, sBuffer
        sBuffer = Left(sBuffer, InStr(sBuffer, vbNullChar) - 1)
        Call CoTaskMemFree(lpIDList)
        BrowseForFolder = sBuffer
    End If
End Function

Private Sub cboFilter_Click()
Dim ctr As Integer
Dim rstTemp As ADODB.Recordset
Dim tSectionID  As String
If Len(Trim(cboFilter.text)) > 0 And msfgResult.Visible Then
    Set rstTemp = myConnection.Execute("Select SectionID from tbLabSection where Sectionname = '" & cboFilter.text & "'")
    If rstTemp.RecordCount = 1 Then
        tSectionID = rstTemp.Fields("SectionID").Value & ""
    Else
        tSectionID = "0"
    End If
    With msfgReports
        If .Visible Then
            For ctr = 1 To .Rows - 1
                If .TextMatrix(ctr, 3) = tSectionID Then
                    .RowHeight(ctr) = 315
                Else
                    .RowHeight(ctr) = 0
                End If
            Next ctr
        End If
    End With
    Set rstTemp = Nothing
Else
With msfgReports
    If .Visible Then
        For ctr = 1 To .Rows - 1
                .RowHeight(ctr) = 315
        Next ctr
    End If
End With
End If
End Sub

Private Sub cboSection_Click()
Dim rs As ADODB.Recordset
    Set rs = myConnection.Execute("select * from tbLabSection where sectionname = '" & cboSection.text & "'")
    If rs.RecordCount > 0 Then
        SectionID = rs.Fields("SectionID").Value & ""
    Else
        If cboSection.text = "COMMON" Then
            SectionID = "0"
        End If
    End If
End Sub

Private Sub cmdBrowse_Click()
    cdBrowse.Filter = "RPT|*.rpt|EXE|*.exe"
    cdBrowse.InitDir = App.Path + "\Reports"
    cdBrowse.ShowOpen
    txtReportName.text = cdBrowse.Filename
    If Format(Right(txtReportName.text, 4), ">") = ".RPT" Then
        txtExtName.text = "RPT"
    ElseIf Format(Right(txtReportName.text, 4), ">") = ".EXE" Then
        txtExtName.text = "EXE"
    Else
        txtExtName.text = ""
    End If
    lblSize.Caption = LoadReport2Stream(txtReportName.text)
    If lblSize.Caption <> "0K" Then cmdUpload.enabled = False
End Sub

Private Function BrowseMissingFile(mFileName As String) As String
Dim tempFileName As String
    cdBrowse.Filter = mFileName & "|" & mFileName
    cdBrowse.InitDir = App.Path + "\Reports"
    cdBrowse.DialogTitle = mFileName & " missing..."
    cdBrowse.ShowOpen
    tempFileName = cdBrowse.Filename
    If Len(Trim(tempFileName)) > 0 Then
        txtReportName.text = tempFileName
        If Format(Right(txtReportName.text, 4), ">") = ".RPT" Then
            txtExtName.text = "RPT"
        ElseIf Format(Right(txtReportName.text, 4), ">") = ".EXE" Then
            txtExtName.text = "EXE"
        Else
            txtExtName.text = ""
        End If
        lblSize.Caption = LoadReport2Stream(txtReportName.text)
        If lblSize.Caption <> "0K" Then cmdUpload.enabled = False
    End If
    BrowseMissingFile = tempFileName
End Function

Private Function LoadReport2Stream(mFileLocation As String) As String
If FileStream.State = adStateOpen Then FileStream.Close
With FileStream
    .Type = adTypeBinary
    .Open
    If Len(Trim(Dir(mFileLocation))) > 0 And Len(Trim(mFileLocation)) > 0 Then
        .LoadFromFile mFileLocation
        LoadReport2Stream = CStr(CInt((.Size / 1024))) & "KB"
        If .Size > 0 Then cmdEdit.enabled = True
    Else
        LoadReport2Stream = "0K"
    End If
End With
End Function


Private Sub cmdCancel_Click()
    msfgReports.enabled = True
    cboFilter.Locked = False
    cmdSave.Caption = "Save"
    cmdCancel.enabled = False
    cmdConvert.Visible = False
    ClearForm
    cmdClose.Cancel = True
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cboVarType_Click()
With msfgResult
    If .TextMatrix(.row, 2) <> cboVarType.text Then
        .TextMatrix(.row, 3) = ""
        .TextMatrix(.row, 4) = ""
    End If
    .TextMatrix(.row, 2) = cboVarType.text
End With
End Sub

Private Sub deftext()
    cboValue.Visible = False
    cboSelType.Visible = False
    msfgResult.TextMatrix(msfgResult.row, msfgResult.Col) = ""
    defaulttext
End Sub

Private Sub selection()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbselectionType where seltype like 'RPT_%' or  seltype like 'APD_%'")
cboSelType.Clear
Do Until rs.EOF
    cboSelType.AddItem rs("selType")
    rs.MoveNext
Loop
End Sub

Private Sub defdttime()
With cboValue
    .Clear
    .AddItem Date
    .AddItem "Now @ 0hr"
    .AddItem "Now @ 23:59"
    .AddItem "Shift 1"
End With
End Sub

Private Sub defdt()
cboSelType.Visible = False
Dim a As String
a = Format(Date, "m")
With cboValue
    .Clear
    .AddItem Date
    .AddItem "1st Day of the month"
    .AddItem "Last Day of the month"
    .AddItem Format(Date, "m") + "/" + getlastday(Date) + "/" + Format(Date, "yyyy")
    .AddItem "Week"
End With
End Sub

Public Function getlastday(dtdate As Date)
Dim strDays As String
dtdate = Format(dtdate, "mm/yyyy")
dtdate = DateAdd("m", 1, dtdate)
strDays = Day(dtdate - 1)
getlastday = strDays
End Function

Private Sub defGlobal()
cboSelType.Visible = False
With cboValue
    .Clear
    .AddItem "<userid>"
    .AddItem "<workstationid>"
    .AddItem "<login>"
    .AddItem "<sectionid>"
End With
End Sub

Private Sub UpdateData()
Dim rs As New ADODB.Recordset
Dim mycommand As New ADODB.Command
Dim introws As Integer
Dim Prompt As String
Dim nn As Integer
nn = msfgResult.Rows
Dim rr As Integer
Prompt = MsgBox("Update Report?", vbYesNo, "Custom Reports")
If Prompt = vbYes Then
    With mycommand
        .ActiveConnection = myConnection
        .CommandType = adCmdStoredProc
        .CommandText = "sp_ReportsCustom_Update"
        .Parameters("@ReportID") = CurrReportID
        .Parameters("@ReportName") = txtDisplayName.text
        .Parameters("@ReportFile") = txtReportName.text
        .Parameters("@SectionID") = SectionID
        .Parameters("@Parameters") = GenerateParameters
        .Parameters("@Notes") = txtNote.text
        .Parameters("@FileType") = txtExtName.text
        If chkEnabled.Value = 1 Then
            .Parameters("@ReportEnabled") = "1"
        Else
            .Parameters("@ReportEnabled") = "0"
        End If
        If lblSize.Caption <> "0K" Then
            .Parameters("@RptFile") = FileStream.Read
        End If
        .Execute
    End With
    MsgBox "Data updated", vbOKOnly, "Custom Reports"
End If
End Sub

Private Sub cboSelType_Click()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbSelectionValues where selType = '" & cboSelType.text & "'")
cboValue.Clear
Do Until rs.EOF
    cboValue.AddItem rs("SelValues")
    rs.MoveNext
Loop
With msfgResult
    .TextMatrix(.row, 3) = cboSelType.text
End With
End Sub

Private Sub cboValue_Click()

With msfgResult
    .TextMatrix(.row, 4) = cboValue.text
    cboValue.Visible = False
    txtEntry.Visible = False
End With

End Sub

Private Sub cboValue_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    With msfgResult
        .TextMatrix(.row, 4) = cboValue.text
        cboValue.Visible = False
        txtEntry.Visible = False
    End With
End If

End Sub

Private Sub cmdConvert_Click()
Dim mFileName As String
Me.MousePointer = 11
DoEvents
On Error GoTo errFound
mFileName = Dir(txtReportName.text)
If Len(Trim(mFileName)) = 0 Then
    mFileName = BrowseMissingFile(GetFileName(txtReportName.text))
End If
If Len(Trim(mFileName)) > 0 Then
    If MsgBox("This will save the report file to database. Do you want to continue?", vbYesNo + vbDefaultButton2 + vbQuestion, "Custom Reports") = vbYes Then
        If Format(Right(txtReportName.text, 4), ">") = ".RPT" Then
            txtExtName.text = "RPT"
        ElseIf Format(Right(txtReportName.text, 4), ">") = ".EXE" Then
            txtExtName.text = "EXE"
        Else
            txtExtName.text = ""
        End If
        lblSize.Caption = LoadReport2Stream(txtReportName.text)
        cmdConvert.Visible = False
        txtReportName.text = txtDisplayName.text
    End If
End If
errFound:
    If Err.Number <> 0 Then
        If Err.Number = 52 Then
            mFileName = ""
            Err.Clear
            Resume Next
        End If
    End If
Me.MousePointer = 0
End Sub

Private Function GetFileName(mFileLocation As String) As String
Dim tempStr As String
Dim ctr As Integer
Dim foundFilename As Boolean
ctr = Len(mFileLocation)
foundFilename = False
tempStr = ""
Do While ctr <> 1 And foundFilename = False
    If Mid(mFileLocation, ctr, 1) = "\" Then
        foundFilename = True
    Else
        tempStr = Mid(mFileLocation, ctr, 1) & tempStr
    End If
    ctr = ctr - 1
Loop
GetFileName = tempStr
End Function

Private Sub cmdEdit_Click()
On Error Resume Next
Select Case cmdEdit.Caption
    Case "Edit"
        If Len(Trim(txtDisplayName.text)) > 0 Then
            FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text, adSaveCreateOverWrite
            cmdUpload.enabled = True
            Shell txtEditor.text & " """ & IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text
        Else
            FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "TEMP", adSaveCreateOverWrite
            cmdUpload.enabled = True
            Shell txtEditor.text & " """ & IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\TEMP"
        End If
    Case "Open"
        If Len(Trim(txtDisplayName.text)) > 0 Then
            If Format(Right(txtDisplayName.text, 4), ">") = "EXE" Then
                FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text, adSaveCreateOverWrite
                cmdUpload.enabled = True
                Shell IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text, vbNormalFocus
            Else
                FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text & ".exe", adSaveCreateOverWrite
                cmdUpload.enabled = True
                Shell IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text & ".EXE", vbNormalFocus
            End If
        Else
            FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "TEMP.EXE", adSaveCreateOverWrite
            cmdUpload.enabled = True
            Shell IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\TEMP.EXE"
        End If
End Select
End Sub

Private Sub cmdOpenEditor_Click()
With cdOpen
    .DialogTitle = "Open Editor"
    If txtEditor.text = "EDITOR NOT FOUND..." Then
        .InitDir = Environ("ProgramFiles")
    Else
        .InitDir = Left(txtEditor.text, Len(txtEditor.text) - 10)
    End If
    .Filter = "crw32.exe|crw32.exe"
    .ShowOpen
    If Len(cdOpen.Filename) > 0 Then
        txtEditor.text = cdOpen.Filename
        SaveSetting "LMS", "REPORTEDITOR", "FILENAME", txtEditor.text
    End If
End With
End Sub

Private Sub cmdSave_Click()
Dim mycommand As New ADODB.Command
Dim mReportEnabled As String
If cmdSave.Caption = "Save" Then
    If txtReportName.text = "" Then
        MsgBox "No report was selected"
    Else
        Dim rs2 As ADODB.Recordset
        Set rs2 = myConnection.Execute("select * from tbReportManager where reportid = '" & CurrReportID & "'")
        If rs2.EOF = False Then
            MsgBox "Report is already registered", vbInformation
        Else
            If chkEnabled.Value = 1 Then
                mReportEnabled = "1"
            Else
                mReportEnabled = "0"
            End If
            With mycommand
                .ActiveConnection = myConnection
                .CommandType = adCmdStoredProc
                .CommandText = "sp_ReportsCustom_Insert"
                .Parameters("@ReportID") = CurrReportID
                .Parameters("@ReportName") = txtDisplayName.text
                .Parameters("@ReportFile") = txtReportName.text
                .Parameters("@SectionID") = SectionID
                .Parameters("@Parameters") = GenerateParameters
                .Parameters("@Notes") = txtNote.text
                .Parameters("@FileType") = txtExtName.text
                .Parameters("@ReportEnabled") = mReportEnabled
                If lblSize.Caption <> "0K" Then
                    .Parameters("@RptFile") = FileStream.Read
                End If
                .Execute
            End With
'            myConnection.Execute "sp_ReportsCustom_Insert '" & CurrReportID & "', '" & txtReportName.Text & "', '" & txtDisplayName.Text & "', '" & SectionID & "', '" & GenerateParameters & "','"
'            myConnection.Execute "insert into tbReportManager (reportid, reportFile,Name,Section, parameter) values('" & CurrReportID & "', '" & txtReportName.Text & "', '" & txtDisplayName.Text & "', '" & SectionID & "', '" & GenerateParameters & "')"
        End If
    End If
Else
    UpdateData
    cmdSave.Caption = "Save"
    msfgReports.enabled = True
    cboFilter.Locked = False
    cmdCancel.enabled = False
    cmdConvert.Visible = False
End If
refreshrecord
autonum
ClearForm
cboFilter_Click
cmdClose.Cancel = True
End Sub
Private Sub deleterecord()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("delete from  tbReportmanager where reportid = '" & CurrReportID & "'")
End Sub

Private Sub refreshrecord()
Dim rs1 As ADODB.Recordset
Set rs1 = myConnection.Execute("sp_ReportsCustom_Select")
If rs1.RecordCount > 0 Then
    msfgReports.Visible = True
    Set msfgReports.Recordset = rs1
    msfgReports.ColWidth(0) = 500
    msfgReports.ColWidth(1) = 9500
    msfgReports.ColWidth(2) = 2650
    msfgReports.ColWidth(3) = 2000
    msfgReports.ColWidth(4) = 0
    msfgReports.ColWidth(5) = 0
    msfgReports.ColWidth(6) = 0
    
    msfgReports.RowHeight(-1) = 325
    msfgReports.ColSel = 3
Else
    msfgReports.Visible = False
End If
End Sub

Private Sub cmdUpload_Click()
    If Len(Trim(txtDisplayName.text)) > 0 Then
        If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text))) > 0 Then
            lblSize.Caption = LoadReport2Stream(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text)
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text
            cmdUpload.enabled = False
        End If
    End If
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
If Len(Dir(Environ("ProgramFiles") & "\Seagate Software\Crystal Reports\CRW32.exe")) > 0 Then
    txtEditor.text = GetSetting("LMS", "REPORTEDITOR", "FILENAME", Environ("ProgramFiles") & "\Seagate Software\Crystal Reports\CRW32.exe")
    SaveSetting "LMS", "REPORTEDITOR", "FILENAME", txtEditor.text
Else
    If GetSetting("LMS", "REPORTEDITOR", "FILENAME", "") = "" Then
        txtEditor.text = "EDITOR NOT FOUND..."
    Else
        txtEditor.text = GetSetting("LMS", "REPORTEDITOR", "FILENAME", "")
    End If
End If
cmdSave.Caption = "Save"
cmdCancel.enabled = False
Set rs = myConnection.Execute("sp_GetSection")
    cboSection.Clear
    cboFilter.Clear
    cboSection.AddItem "COMMON"
    cboFilter.AddItem "COMMON"
    Do Until rs.EOF
        cboSection.AddItem rs("sectionname")
        cboFilter.AddItem rs("sectionname")
        rs.MoveNext
    Loop
refreshrecord
msfgReports.RowHeight(-1) = 325
ClearForm
cmdClose.Cancel = True
End Sub
Private Sub flexgrid()
Dim I As Integer
msfgResult.TextMatrix(0, 1) = "Label"
msfgResult.TextMatrix(0, 2) = "Selection"
msfgResult.TextMatrix(0, 3) = "Selection Type"
msfgResult.TextMatrix(0, 4) = "Default Values"
msfgResult.TextMatrix(0, 5) = "Visible"
msfgResult.TextMatrix(0, 6) = "Lock"
msfgResult.RowHeight(-1) = 325
msfgResult.ColWidth(0) = 0
msfgResult.ColWidth(1) = 1100
msfgResult.ColWidth(2) = 1100
msfgResult.ColWidth(3) = 1400
msfgResult.ColWidth(4) = 1300
msfgResult.ColWidth(5) = 700
msfgResult.ColWidth(6) = 700
For I = 1 To msfgResult.Rows - 1
    msfgResult.Col = 5
    msfgResult.row = I
    msfgResult.CellAlignment = 3
    msfgResult.CellFontName = "wingdings"
    msfgResult.CellFontSize = 12
    msfgResult.Col = 6
    msfgResult.row = I
    msfgResult.CellAlignment = 3
    msfgResult.CellFontName = "wingdings"
    msfgResult.CellFontSize = 12
Next
End Sub
Private Sub autonum()
Dim rs1 As ADODB.Recordset
Set rs1 = myConnection.Execute("select max(reportid) as [ReportID] from tbReportManager")
    If rs1.EOF = False Then
        rs1.MoveLast
        CurrReportID = Val(rs1("ReportID").Value & "") + 1
    Else
        CurrReportID = 1
    End If
    lblReportID.Caption = CurrReportID
End Sub

Private Sub msfgResult_Click()
With msfgResult
showControl .Col
    If .Col = 1 Then
        msfglabelenter
    ElseIf .Col = 2 Then
        msfgresultenter
    ElseIf .Col = 3 Then
        If msfgResult.TextMatrix(.row, 2) = "Selection" Then
            selection
            cboSelType.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        Else
            cboSelType.Visible = False
        End If
    ElseIf .Col = 4 Then
        col4
    Else
        chkboxVis
    End If
End With
End Sub

Private Sub col4()
With msfgResult
    If .TextMatrix(.row, 2) = "Selection" Then
        selection
    ElseIf .TextMatrix(.row, 2) = "Text" Then
        defaulttext
    ElseIf .TextMatrix(.row, 2) = "Date Time" Then
        defdttime
    ElseIf .TextMatrix(.row, 2) = "Date" Then
        defdt
    ElseIf .TextMatrix(.row, 2) = "Global Variable" Then
        defGlobal
    Else
        cboValue.Clear
        cboSelType.Visible = False
    End If
    If txtEntry.Visible Then
        txtEntry.SetFocus
        txtEntry.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
    ElseIf cboValue.Visible Then
        cboValue.SetFocus
        cboValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    End If
End With
End Sub

Private Sub chkboxVis()
With msfgResult
    .Col = 5
    If .MouseCol = 5 Then
        If .TextMatrix(.row, 5) = "q" Then
            .TextMatrix(.row, 5) = "þ"
        Else
            .TextMatrix(.row, 5) = "q"
        End If
    ElseIf .MouseCol = 6 Then
        If .TextMatrix(.row, 6) = "q" Then
            .TextMatrix(.row, 6) = "þ"
        Else
            .TextMatrix(.row, 6) = "q"
        End If
    End If
End With
End Sub

Private Sub msfgresultenter()
With msfgResult
    .Col = 2
    cboVarType.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    If .TextMatrix(.row, 2) <> cboVarType.text Then
        findCboIndex cboVarType, .TextMatrix(.row, 2)
    End If
    If Trim(.TextMatrix(.row, 2)) <> "Selection" Then
        .TextMatrix(.row, 3) = ""
    End If
End With
End Sub

Private Sub msfglabelenter()
With msfgResult
    .Col = 1
    txtEntryDisplay.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
    txtEntryDisplay.text = .TextMatrix(.row, 1)
    If txtEntryDisplay.Visible Then txtEntryDisplay.SetFocus
End With
End Sub
Private Sub defaulttext()
With msfgResult
    .Col = 4
    txtEntry.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
    txtEntry.text = .TextMatrix(.row, .Col)
End With
End Sub

Private Sub defaulttext1()
With msfgResult
    .Col = 4
    cboValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    cboValue.text = .TextMatrix(.row, .Col)
End With
End Sub

Private Sub msfgReports_DblClick()
Dim I As Integer
Dim a As Integer
Dim rs As New ADODB.Recordset
    cmdSave.Caption = "Update"
    cmdCancel.enabled = True
    msfgReports.enabled = False
    cboFilter.Locked = True
    With msfgReports
        txtDisplayName.text = .TextMatrix(.row, 2)
        CurrReportID = .TextMatrix(msfgReports.row, 0)
        lblReportID.Caption = CurrReportID
        txtReportName.text = .TextMatrix(msfgReports.row, 1)
        SectionID = .TextMatrix(.row, 3)
        If SectionID = "0" Then
            findCboIndex cboSection, "COMMON"
        Else
            findCboIndex cboSection, GetSectionName(SectionID)
        End If
        SetParameter .TextMatrix(.row, 4)
        txtNote.text = .TextMatrix(.row, 5)
        txtExtName.text = .TextMatrix(.row, 6)
        If Len(Trim(.TextMatrix(.row, 7))) > 0 Then
            If Trim(.TextMatrix(.row, 7)) = "1" Then
                chkEnabled.Value = 1
            Else
                chkEnabled.Value = 0
            End If
        Else
            chkEnabled.Value = 1
        End If
    End With
    flexgrid
    cboVarType.Visible = False
    cboSelType.Visible = False
    txtEntryDisplay.Visible = False
    cboValue.Visible = False
    If Trim(txtDisplayName.text) = Trim(txtReportName.text) Then
        cmdConvert.Visible = False
    Else
        cmdConvert.Visible = True
    End If
    Set rs = myConnection.Execute("sp_ReportsCustom_GetBinary '" & CurrReportID & "'")
    If rs.RecordCount > 0 And Len(Trim(rs.Fields("RptFile").Value & "")) > 0 Then
        rs.MoveFirst
        If FileStream.State = adStateOpen Then FileStream.Close
        With FileStream
            .Type = adTypeBinary
            .Open
            .Write rs.Fields("RptFile").Value
            .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text, adSaveCreateOverWrite
            .LoadFromFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtDisplayName.text
            lblSize.Caption = CStr(CInt((.Size / 1024))) & "KB"
            If .Size > 0 Then
                cmdEdit.enabled = True
                cmdUpload.enabled = False
            End If
        End With
    End If
    cmdClose.Cancel = False
    cmdCancel.Cancel = True
End Sub

Private Sub txtDisplayName_Change()
If Not cmdConvert.Visible Then
    txtReportName.text = txtDisplayName.text
End If
If Len(Trim(txtDisplayName.text)) > 0 Then
    cmdUpload.enabled = True
    cmdEdit.enabled = True
Else
    cmdUpload.enabled = False
    cmdEdit.enabled = False
End If
End Sub

Private Sub txtEntry_GotFocus()
    highLight
    highLight_bg
End Sub

Private Sub txtEntryDisplay_Change()
With msfgResult
    .TextMatrix(.row, 1) = txtEntryDisplay.text
End With
End Sub

Private Sub txtEntryDisplay_GotFocus()
    highLight
    highLight_bg
End Sub

Private Sub txtEntryDisplay_KeyPress(KeyAscii As Integer)
Dim I As Integer
Dim a As Integer
If KeyAscii = 13 Then
    With msfgResult
    .Rows = .Rows + 1
    .RowHeight(-1) = 350
        For I = 1 To msfgResult.Rows - 1
            msfgResult.Col = 5
            msfgResult.row = I
            msfgResult.CellAlignment = 3
            msfgResult.CellFontName = "wingdings"
            msfgResult.TextMatrix(I, 5) = "þ"
            msfgResult.Font.Bold = True
            msfgResult.CellFontSize = 12
            msfgResult.Col = 6
            msfgResult.row = I
            msfgResult.CellAlignment = 3
            msfgResult.CellFontName = "wingdings"
            msfgResult.TextMatrix(I, 6) = "q"
            msfgResult.Font.Bold = True
            msfgResult.CellFontSize = 12
         Next
    End With
End If
End Sub

Private Sub txtEntry_Change()
With msfgResult
    .TextMatrix(.row, 4) = txtEntry.text
End With
End Sub

Private Sub txtEntry_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    With msfgResult
        .TextMatrix(.row, 4) = txtEntry.text
        txtEntry.Visible = False
    End With
End If
End Sub

Private Sub ClearForm()
Dim I As Integer
    autonum
    txtReportName.text = ""
    txtDisplayName.text = ""
    txtNote.text = ""
    txtExtName.text = ""
    lblSize.Caption = "0K"
    cboSection.ListIndex = -1
    msfgResult.Clear
    msfgResult.Rows = 2
    flexgrid
    For I = 1 To msfgResult.Rows - 1
        msfgResult.TextMatrix(I, 5) = "þ"
        msfgResult.TextMatrix(I, 6) = "q"
    Next
    txtEntryDisplay.Visible = False
    txtEntry.Visible = False
    cboVarType.Visible = False
    cboSelType.Visible = False
    cboValue.Visible = False
    chkEnabled.enabled = True
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Private Sub showControl(mCol As Integer)
Select Case mCol
    Case 1 'Display Name
        txtEntryDisplay.Visible = True
        txtEntry.Visible = False
        cboVarType.Visible = False
        cboSelType.Visible = False
        cboValue.Visible = False
    Case 2 'Field Type
        If Len(Trim(msfgResult.TextMatrix(msfgResult.row, 1))) > 0 Then
            txtEntryDisplay.Visible = False
            txtEntry.Visible = False
            cboVarType.Visible = True
            cboSelType.Visible = False
            cboValue.Visible = False
        Else
            txtEntryDisplay.Visible = False
            txtEntry.Visible = False
            cboVarType.Visible = False
            cboSelType.Visible = False
            cboValue.Visible = False
        End If
    Case 3 'Selection
        If msfgResult.TextMatrix(msfgResult.row, 2) = "Selection" Then
            txtEntryDisplay.Visible = False
            txtEntry.Visible = False
            cboVarType.Visible = False
            cboSelType.Visible = True
            cboValue.Visible = False
        Else
            txtEntryDisplay.Visible = False
            txtEntry.Visible = False
            cboVarType.Visible = False
            cboSelType.Visible = False
            cboValue.Visible = False
            cboSelType.ListIndex = -1
        End If
    Case 4 'Default Value
        If msfgResult.TextMatrix(msfgResult.row, 2) = "Selection" Or _
        msfgResult.TextMatrix(msfgResult.row, 2) = "Date Time" Or _
        msfgResult.TextMatrix(msfgResult.row, 2) = "Date" Or _
        msfgResult.TextMatrix(msfgResult.row, 2) = "Global Variable" Then
            txtEntryDisplay.Visible = False
            txtEntry.Visible = False
            cboVarType.Visible = False
            cboSelType.Visible = False
            cboValue.Visible = True
        ElseIf msfgResult.TextMatrix(msfgResult.row, 2) = "Text" Then
            txtEntryDisplay.Visible = False
            txtEntry.Visible = True
            cboVarType.Visible = False
            cboSelType.Visible = False
            cboValue.Visible = False
        End If
End Select
End Sub

Private Function GenerateParameters() As String
Dim ctr As Integer
Dim tempStr As String
tempStr = ""
With msfgResult
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 1))) > 0 Then
            If ctr = 1 Then
                tempStr = .TextMatrix(ctr, 1) & "|" & .TextMatrix(ctr, 2) & "|" & .TextMatrix(ctr, 3) & "|" & .TextMatrix(ctr, 4) & "|" & IIf(Trim(.TextMatrix(ctr, 5)) = "q", "0", "1") & "|" & IIf(Trim(.TextMatrix(ctr, 6)) = "q", "0", "1") & "|"
            Else
                tempStr = tempStr & vbCr & .TextMatrix(ctr, 1) & "|" & .TextMatrix(ctr, 2) & "|" & .TextMatrix(ctr, 3) & "|" & .TextMatrix(ctr, 4) & "|" & IIf(Trim(.TextMatrix(ctr, 5)) = "q", "0", "1") & "|" & IIf(Trim(.TextMatrix(ctr, 6)) = "q", "0", "1") & "|"
            End If
        Else
            Exit For
        End If
    Next ctr
End With
GenerateParameters = tempStr
End Function

Private Sub SetParameter(mParam As String)
Dim ctr1 As Integer
Dim arrTemp1() As String
Dim arrTemp2() As String
If Len(Trim(mParam)) > 0 Then
    arrTemp1 = Split(mParam, vbCr)
    With msfgResult
        .Clear
        .Rows = UBound(arrTemp1) + 2
        For ctr1 = 0 To UBound(arrTemp1)
            arrTemp2 = Split(arrTemp1(ctr1), "|")
            .TextMatrix(ctr1 + 1, 1) = arrTemp2(0)
            .TextMatrix(ctr1 + 1, 2) = arrTemp2(1)
            .TextMatrix(ctr1 + 1, 3) = arrTemp2(2)
            .TextMatrix(ctr1 + 1, 4) = arrTemp2(3)
            If Val(arrTemp2(4)) = 1 Then .TextMatrix(ctr1 + 1, 5) = "þ" Else .TextMatrix(ctr1 + 1, 5) = "q"
            If Val(arrTemp2(5)) = 1 Then .TextMatrix(ctr1 + 1, 6) = "þ" Else .TextMatrix(ctr1 + 1, 6) = "q"
        Next ctr1
    End With
End If
End Sub

Private Sub txtExtName_Change()
Select Case txtExtName.text
    Case "RPT"
        cmdEdit.Caption = "Edit"
    Case "EXE"
        cmdEdit.Caption = "Open"
'    Case Else
'        cmdEdit.Caption = "Error..."
End Select
End Sub
