VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.Ocx"
Begin VB.Form frmResultReportManager 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Forms Manager"
   ClientHeight    =   7695
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   14520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7695
   ScaleWidth      =   14520
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame AddFrame 
      Height          =   6855
      Left            =   8370
      TabIndex        =   21
      Top             =   750
      Width           =   5835
      Begin VB.Frame Frame1 
         Height          =   6075
         Left            =   180
         TabIndex        =   24
         Top             =   690
         Width           =   5505
         Begin VB.Frame fraExamDependencies 
            Height          =   2775
            Left            =   30
            TabIndex        =   60
            Top             =   2790
            Visible         =   0   'False
            Width           =   5445
            Begin VB.CommandButton cmdCloseDep 
               Caption         =   "Hide"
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
               Left            =   30
               TabIndex        =   62
               Top             =   2370
               Width           =   5385
            End
            Begin VB.ListBox lstExamRequests 
               Height          =   2160
               ItemData        =   "frmResultReportManager.frx":0000
               Left            =   60
               List            =   "frmResultReportManager.frx":0002
               TabIndex        =   61
               Top             =   150
               Width           =   5325
            End
         End
         Begin VB.CheckBox chkSaveIndex 
            Caption         =   "Save Index Only"
            Height          =   345
            Left            =   180
            TabIndex        =   64
            Top             =   5610
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.CommandButton cmdViewDep 
            Caption         =   "Exam Dependant"
            Height          =   375
            Left            =   3540
            TabIndex        =   63
            Top             =   240
            Width           =   1785
         End
         Begin VB.ComboBox cboRptFld2 
            Height          =   330
            Left            =   4020
            Style           =   2  'Dropdown List
            TabIndex        =   56
            Top             =   3780
            Width           =   1245
         End
         Begin VB.ComboBox cboRptFld1 
            Height          =   330
            Left            =   4020
            Style           =   2  'Dropdown List
            TabIndex        =   55
            Top             =   3420
            Width           =   1245
         End
         Begin VB.ComboBox cboRptObject2 
            Height          =   330
            Left            =   2880
            Style           =   2  'Dropdown List
            TabIndex        =   54
            Top             =   3780
            Width           =   1125
         End
         Begin VB.ComboBox cboRptObject1 
            Height          =   330
            Left            =   2880
            Style           =   2  'Dropdown List
            TabIndex        =   53
            Top             =   3420
            Width           =   1125
         End
         Begin VB.ComboBox cboRptSection2 
            Height          =   330
            Left            =   1500
            Style           =   2  'Dropdown List
            TabIndex        =   52
            Top             =   3780
            Width           =   1365
         End
         Begin VB.ComboBox cboRptSection1 
            Height          =   330
            Left            =   1500
            Style           =   2  'Dropdown List
            TabIndex        =   51
            Top             =   3420
            Width           =   1365
         End
         Begin VB.TextBox txtSigObj2 
            Height          =   315
            Left            =   2880
            Locked          =   -1  'True
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   3780
            Width           =   1125
         End
         Begin VB.TextBox txtSigObj1 
            Height          =   315
            Left            =   2880
            Locked          =   -1  'True
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   3420
            Width           =   1125
         End
         Begin VB.TextBox txtSigSect2 
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   3780
            Width           =   1365
         End
         Begin VB.TextBox txtSigSect1 
            Height          =   315
            Left            =   1500
            Locked          =   -1  'True
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   3420
            Width           =   1365
         End
         Begin VB.ComboBox cboDefaultPaperSize 
            Height          =   330
            Left            =   1500
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   2820
            Width           =   3795
         End
         Begin VB.ComboBox cboReportType 
            Height          =   330
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   4440
            Width           =   3795
         End
         Begin VB.CommandButton cmdEdit2 
            Caption         =   "Edit"
            Enabled         =   0   'False
            Height          =   315
            Left            =   3540
            TabIndex        =   15
            Top             =   5190
            Width           =   885
         End
         Begin VB.CommandButton cmdUpload2 
            Caption         =   "Upload"
            Enabled         =   0   'False
            Height          =   315
            Left            =   4440
            TabIndex        =   16
            Top             =   5190
            Width           =   885
         End
         Begin VB.TextBox txtReportFile2 
            Height          =   315
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   12
            Top             =   4830
            Width           =   2865
         End
         Begin VB.CommandButton cmdBrowse2 
            Caption         =   "..."
            Height          =   315
            Left            =   4440
            TabIndex        =   13
            Top             =   4830
            Width           =   885
         End
         Begin VB.CommandButton cmdNewVersion 
            Caption         =   "Create New Version"
            Enabled         =   0   'False
            Height          =   345
            Left            =   3540
            TabIndex        =   5
            Top             =   990
            Width           =   1785
         End
         Begin VB.CommandButton cmdUpload 
            Caption         =   "Upload"
            Enabled         =   0   'False
            Height          =   315
            Left            =   4410
            TabIndex        =   11
            Top             =   2430
            Width           =   885
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "Edit"
            Enabled         =   0   'False
            Height          =   315
            Left            =   3510
            TabIndex        =   10
            Top             =   2430
            Width           =   885
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "Add"
            Height          =   405
            Left            =   3960
            TabIndex        =   17
            Top             =   5550
            Width           =   1395
         End
         Begin VB.CommandButton cmdBrowse 
            Caption         =   "..."
            Height          =   315
            Left            =   4410
            TabIndex        =   8
            Top             =   2070
            Width           =   885
         End
         Begin VB.ComboBox cboVersion 
            Height          =   330
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   990
            Width           =   1995
         End
         Begin VB.ComboBox cboSection 
            Enabled         =   0   'False
            Height          =   330
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   630
            Width           =   3795
         End
         Begin VB.TextBox txtReportFile 
            Height          =   315
            Left            =   1530
            Locked          =   -1  'True
            TabIndex        =   32
            Top             =   2070
            Width           =   2865
         End
         Begin VB.TextBox txtDesc 
            Height          =   315
            Left            =   1530
            TabIndex        =   7
            Top             =   1710
            Width           =   3765
         End
         Begin VB.TextBox txtReportName 
            Height          =   315
            Left            =   1530
            TabIndex        =   6
            Top             =   1350
            Width           =   3765
         End
         Begin VB.TextBox txtReportID 
            Height          =   315
            Left            =   1530
            Locked          =   -1  'True
            TabIndex        =   31
            Top             =   270
            Width           =   1995
         End
         Begin VB.CommandButton cmdReset 
            Caption         =   "Reset"
            Height          =   405
            Left            =   2520
            TabIndex        =   18
            Top             =   5550
            Width           =   1395
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "Cancel"
            Height          =   405
            Left            =   2520
            TabIndex        =   33
            Top             =   5550
            Visible         =   0   'False
            Width           =   1395
         End
         Begin VB.TextBox txtSigFld2 
            Height          =   315
            Left            =   4020
            Locked          =   -1  'True
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   3780
            Width           =   1245
         End
         Begin VB.TextBox txtSigFld1 
            Height          =   315
            Left            =   4020
            Locked          =   -1  'True
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   3420
            Width           =   1245
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Field:"
            Height          =   210
            Left            =   4080
            TabIndex        =   46
            Top             =   3180
            Width           =   375
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Object:"
            Height          =   210
            Left            =   2940
            TabIndex        =   45
            Top             =   3180
            Width           =   510
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Signature (Patho):"
            Height          =   210
            Left            =   150
            TabIndex        =   44
            Top             =   3810
            Width           =   1305
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Signature (MT):"
            Height          =   210
            Left            =   330
            TabIndex        =   43
            Top             =   3480
            Width           =   1110
         End
         Begin VB.Label lblReportDefault 
            Caption         =   "lblReportDefault"
            Height          =   315
            Left            =   360
            TabIndex        =   42
            Top             =   5640
            Visible         =   0   'False
            Width           =   2505
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Default Paper Size:"
            Height          =   210
            Left            =   60
            TabIndex        =   40
            Top             =   2850
            Width           =   1380
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Initial Report Type:"
            Height          =   210
            Left            =   180
            TabIndex        =   38
            Top             =   4500
            Width           =   1320
         End
         Begin VB.Label lblSize2 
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
            Height          =   300
            Left            =   1560
            TabIndex        =   14
            Top             =   5190
            Width           =   1965
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "File Size:"
            Height          =   210
            Left            =   870
            TabIndex        =   37
            Top             =   5220
            Width           =   645
         End
         Begin VB.Label lblInitialReport 
            AutoSize        =   -1  'True
            Caption         =   "Initial Report File:"
            Height          =   210
            Left            =   330
            TabIndex        =   36
            Top             =   4890
            Width           =   1200
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "File Size:"
            Height          =   210
            Left            =   840
            TabIndex        =   35
            Top             =   2460
            Width           =   645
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
            Height          =   300
            Left            =   1530
            TabIndex        =   9
            Top             =   2430
            Width           =   1965
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Main Report File:"
            Height          =   210
            Left            =   330
            TabIndex        =   30
            Top             =   2130
            Width           =   1185
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Revision No.:"
            Height          =   210
            Left            =   510
            TabIndex        =   29
            Top             =   1050
            Width           =   945
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Report Description:"
            Height          =   210
            Left            =   120
            TabIndex        =   28
            Top             =   1770
            Width           =   1380
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Report Name:"
            Height          =   210
            Left            =   540
            TabIndex        =   27
            Top             =   1410
            Width           =   975
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Report Section:"
            Height          =   210
            Left            =   390
            TabIndex        =   26
            Top             =   660
            Width           =   1110
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Report ID:"
            Height          =   210
            Left            =   780
            TabIndex        =   25
            Top             =   330
            Width           =   705
         End
      End
      Begin VB.CommandButton cmdOpenEditor 
         Caption         =   "..."
         Height          =   315
         Left            =   4620
         TabIndex        =   2
         Top             =   270
         Width           =   885
      End
      Begin VB.TextBox txtEditor 
         Height          =   315
         Left            =   990
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   270
         Width           =   3615
      End
      Begin MSComDlg.CommonDialog cdOpen 
         Left            =   5220
         Top             =   210
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label Label2 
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
         Height          =   285
         Left            =   240
         TabIndex        =   23
         Top             =   300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   405
      Left            =   4620
      TabIndex        =   19
      Top             =   7200
      Width           =   3645
   End
   Begin TabDlg.SSTab tabSection 
      Height          =   6375
      Left            =   240
      TabIndex        =   0
      Top             =   750
      Width           =   8055
      _ExtentX        =   14208
      _ExtentY        =   11245
      _Version        =   393216
      Style           =   1
      Tabs            =   1
      TabsPerRow      =   5
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Section"
      TabPicture(0)   =   "frmResultReportManager.frx":0004
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblNorecord(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "msfgReports(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgReports 
         Height          =   1665
         Index           =   0
         Left            =   510
         TabIndex        =   1
         Top             =   600
         Width           =   3945
         _ExtentX        =   6959
         _ExtentY        =   2937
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
      Begin VB.Label lblNorecord 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NO RECORD FOUND"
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
         Index           =   0
         Left            =   1950
         TabIndex        =   34
         Top             =   3030
         Width           =   3060
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7065
      Left            =   -30
      ScaleHeight     =   7065
      ScaleWidth      =   14595
      TabIndex        =   59
      Top             =   630
      Width           =   14595
      Begin VB.CommandButton cmdExtract 
         Caption         =   "Extract Reports to Local Disk"
         Height          =   405
         Left            =   270
         TabIndex        =   65
         Top             =   6570
         Width           =   2895
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Forms Manager"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   60
      TabIndex        =   20
      Top             =   240
      Width           =   14235
      WordWrap        =   -1  'True
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   1455
      Left            =   0
      Top             =   0
      Width           =   14625
   End
End
Attribute VB_Name = "frmResultReportManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal X1 As Long, _
ByVal Y1 As Long, _
ByVal X2 As Long, _
ByVal Y2 As Long, _
ByVal X3 As Long, _
ByVal Y3 As Long) As Long

Private Declare Function SetWindowRgn _
Lib "user32" (ByVal hWnd As Long, _
ByVal hRgn As Long, _
ByVal bRedraw As Boolean) As Long

Private Declare Function GetClassLong Lib "user32" Alias "GetClassLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLong Lib "user32" Alias "SetClassLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Const CS_DROPSHADOW As Long = &H20000
Private Const GCL_STYLE     As Long = -26

Private SectionName() As String
Private sectionCode() As String
Private InitialLoad As Boolean
Public FileStream As New ADODB.Stream
Public FileStream2 As New ADODB.Stream
Private yForms As New ClassForms
Private ReportHolder As New CRAXDRT.Report
' True only when LoadReportHolder opened the .rpt, so the signature lists are valid.
Private mReportLoaded As Boolean

Private Sub ApplyDropShadow(ByVal hWnd As Long)
    Call SetClassLong(hWnd, GCL_STYLE, GetClassLong(hWnd, GCL_STYLE) Or CS_DROPSHADOW)
End Sub

Public Sub CreateRoundRectFromWindow(ByRef oWindow As Object)

Dim lRight As Long
Dim lBottom As Long
Dim hRgn As Long

With oWindow
lRight = .Width / Screen.TwipsPerPixelX
lBottom = .height / Screen.TwipsPerPixelY
hRgn = CreateRoundRectRgn(0, 0, lRight, lBottom, 40, 40)
SetWindowRgn .hWnd, hRgn, True
End With

End Sub

Private Sub cboReportType_Click()
Select Case cboReportType
    Case "File"
        lblInitialReport.Caption = "Initial Report File:"
        Label11.Visible = True
        lblSize2.Visible = True
        cmdEdit2.Visible = True
        cmdUpload2.Visible = True
    Case "Command"
        lblInitialReport.Caption = "Initial Report ID:"
        Label11.Visible = False
        lblSize2.Visible = False
        cmdEdit2.Visible = False
        cmdUpload2.Visible = False
End Select
End Sub

Private Sub cboRptFld1_Click()
    txtSigFld1.text = cboRptFld1.text
End Sub

Private Sub cboRptFld2_Click()
txtSigFld2.text = cboRptFld2.text
End Sub

Private Sub cboRptObject1_Click()
    txtSigObj1.text = cboRptObject1.text
End Sub

Private Sub cboRptObject2_Click()
    txtSigObj2.text = cboRptObject2.text
End Sub

Private Sub cboRptSection1_Click()
    LoadRptObjects cboRptSection1.text, cboRptObject1
    LoadRptObjects cboRptSection1.text, cboRptFld1
    txtSigSect1.text = cboRptSection1.text
'    MsgBox cboRptSection1.ListIndex
End Sub

Private Sub cboRptSection2_Click()
    LoadRptObjects cboRptSection2.text, cboRptObject2
    LoadRptObjects cboRptSection2.text, cboRptFld2
    txtSigSect2.text = cboRptSection2.text
End Sub

Private Sub cboVersion_Click()
If Not InitialLoad Then
    LoadReportRevision sectionCode(tabSection.Tab), txtReportName.text, cboVersion.text
End If
End Sub

Private Sub cmdBrowse_Click()
With cdOpen
    .DialogTitle = "Select Report"
    .InitDir = App.Path & "\REPORTS\" & DBServerType & "\"
    '.Filter = "*.rpt|*.rpt"
    .ShowOpen
    If Len(cdOpen.Filename) > 0 Then
        txtReportFile.text = cdOpen.Filename
        lblSize.Caption = LoadReport2Stream(cdOpen.Filename)
        txtReportName.text = GetFileName(txtReportFile.text)
        LoadReportHolder True
    End If
End With
End Sub

Private Sub cmdBrowse2_Click()
If cboReportType.text = "File" Then
    With cdOpen
        .DialogTitle = "Select Report"
        .InitDir = App.Path & "\REPORTS\" & DBServerType & "\"
        .Filter = "*.rpt|*.rpt"
        .ShowOpen
        If Len(cdOpen.Filename) > 0 Then
            txtReportFile2.text = cdOpen.Filename
            lblSize2.Caption = LoadReport2Stream2(cdOpen.Filename)
        End If
    End With
Else
    txtReportFile2.text = yForms.ShowReportComTemplate
End If
End Sub

Private Sub cmdCancel_Click()
    tabSection.enabled = True
    ClearFields
    cmdClose.Cancel = True
    cmdCancel.Visible = False
    cmdReset.Visible = True
'    chkSaveIndex.Value = 0
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdCloseDep_Click()
    fraExamDependencies.Visible = False
    cmdViewDep.enabled = True
End Sub

Private Sub cmdEdit_Click()
On Error Resume Next
If Len(Trim(txtReportName.text)) > 0 Then
    FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text, adSaveCreateOverWrite
    cmdUpload.enabled = True
    Shell txtEditor.text & " """ & IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text
Else
    FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "TEMP", adSaveCreateOverWrite
    cmdUpload.enabled = True
    Shell txtEditor.text & " """ & IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\TEMP"
End If
End Sub

Private Sub cmdEdit2_Click()
If Len(Trim(txtReportName.text)) > 0 Then
    FileStream2.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text, adSaveCreateOverWrite
    cmdUpload2.enabled = True
    Shell txtEditor.text & " """ & IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text
Else
    FileStream2.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "INIT_TEMP", adSaveCreateOverWrite
    cmdUpload2.enabled = True
    Shell txtEditor.text & " """ & IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_TEMP"
End If
End Sub

Private Sub cmdExtract_Click()
    cmdExtract.enabled = False
    ExtractReportFile
    cmdExtract.enabled = True
End Sub

Private Sub cmdNewVersion_Click()
Dim rstTemp As ADODB.Recordset
If MsgBox("Are you sure you want to create new version of the Report?", vbYesNo + vbQuestion + vbDefaultButton2, "Result Report Manager") = vbYes Then
    Set rstTemp = myConnection.Execute("sp_ReportFormSection_NewVersion '" & txtReportID.text & "','" & sectionCode(tabSection.Tab) & "','" & txtReportName.text & "'")
    LoadReportsGrid tabSection.Tab
    FillReportVersion txtReportName.text
    cboVersion.ListIndex = cboVersion.ListCount - 1
End If
Set rstTemp = Nothing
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

Private Sub cmdReset_Click()
    ClearFields
End Sub

Private Sub cmdSave_Click()
' Saving without an opened report would store -1 as the signature section/object/field
' indexes and wipe the report's signature settings.
If Not mReportLoaded Then
    MsgBox "This report could not be opened on this computer, so it cannot be saved from here." & vbCrLf & _
           "Its signature settings would be lost." & vbCrLf & vbCrLf & _
           "Save it from a workstation where the report opens, or pick a corrected .rpt with the Main Report File [...] button.", _
           vbExclamation + vbOKOnly, "Forms Manager"
    Exit Sub
End If
' Start from a clean command and rewind the report streams. mycommand is a shared global, so
' its Parameters collection can still hold another procedure's definitions, and a stream left
' mid-way by Edit/Upload makes .Read return a partial file or Null (run-time error 3001).
On Error GoTo errSave
Set mycommand = New ADODB.Command
If FileStream.State = adStateOpen Then FileStream.Position = 0
If FileStream2.State = adStateOpen Then FileStream2.Position = 0
If cmdSave.Caption = "Add" Then
    If Len(txtReportFile.text) > 0 Then
        With mycommand
            Set .ActiveConnection = myConnection
            .CommandType = adCmdStoredProc
            If ReportHolder.Application.GetVersion = 2304 Then
                .CommandText = "sp_ReportFormSection2_Save"
                .Parameters("@ReportSection") = sectionCode(cboSection.ListIndex)
                .Parameters("@ReportName") = txtReportName.text
                .Parameters("@ReportDescription") = txtDesc.text
                .Parameters("@ReportFile").Size = FileStream.Size
                .Parameters("@ReportFile") = FileStream.Read
                .Parameters("@ReportSize") = cboDefaultPaperSize.text
                .Parameters("@RSS1idx") = cboRptSection1.ListIndex
                .Parameters("@RSS2idx") = cboRptSection2.ListIndex
                .Parameters("@RSO1idx") = cboRptObject1.ListIndex
                .Parameters("@RSO2idx") = cboRptObject2.ListIndex
                .Parameters("@RSF1idx") = cboRptFld1.ListIndex
                .Parameters("@RSF2idx") = cboRptFld2.ListIndex
            Else
                .CommandText = "sp_ReportFormSection_Save"
                .Parameters("@ReportSection") = sectionCode(cboSection.ListIndex)
                .Parameters("@ReportName") = txtReportName.text
                .Parameters("@ReportDescription") = txtDesc.text
                .Parameters("@ReportFile").Size = FileStream.Size
                .Parameters("@ReportFile") = FileStream.Read
                .Parameters("@ReportSize") = cboDefaultPaperSize.text
                .Parameters("@ReportSigSection1") = txtSigSect1.text
                .Parameters("@ReportSigSection2") = txtSigSect2.text
                .Parameters("@ReportSigObject1") = txtSigObj1.text
                .Parameters("@ReportSigObject2") = txtSigObj2.text
                .Parameters("@ReportSigField1") = txtSigFld1.text
                .Parameters("@ReportSigField2") = txtSigFld2.text
            End If
            If txtReportID.text = "<AUTO>" Then
                .Parameters("@ReportID") = ""
            End If
            If cboReportType.text = "File" Then
                .Parameters("@Report2Type") = "File"
                .Parameters("@Report2Type2") = ""
                If FileStream2.State = adStateOpen Then
                If FileStream2.Size > 0 Then
                    .Parameters("@Report2Type1").Size = FileStream2.Size
                    .Parameters("@Report2Type1") = FileStream2.Read
                Else
                    .Parameters("@Report2Type1").Size = 1
                    .Parameters("@Report2Type1") = Null
                End If
                Else
                .Parameters("@Report2Type") = "Command"
                .Parameters("@Report2Type2") = txtReportFile2.text
                .Parameters("@Report2Type1").Size = 1
                .Parameters("@Report2Type1") = Null
                End If
            ElseIf cboReportType.text = "Command" Then
                .Parameters("@Report2Type") = "Command"
                .Parameters("@Report2Type2") = txtReportFile2.text
                .Parameters("@Report2Type1").Size = 1
                .Parameters("@Report2Type1") = Null
            End If
            .Execute
        End With
        SaveSigPositions True
        LoadReportsGrid CStr(tabSection.Tab)
        ClearFields
    End If
Else
    With mycommand
        Set .ActiveConnection = myConnection
        .CommandType = adCmdStoredProc
        If ReportHolder.Application.GetVersion = 2304 Then
            .CommandText = "sp_ReportFormSection2_Update"
            .Parameters("@ReportID") = txtReportID.text
            .Parameters("@ReportSection") = sectionCode(cboSection.ListIndex)
            .Parameters("@ReportName") = txtReportName.text
            .Parameters("@ReportDescription") = txtDesc.text
            .Parameters("@ReportFile").Size = FileStream.Size
            .Parameters("@ReportFile") = FileStream.Read
            .Parameters("@ReportVersion") = cboVersion.text
            .Parameters("@ReportSize") = cboDefaultPaperSize.text
            .Parameters("@RSS1idx") = cboRptSection1.ListIndex
            .Parameters("@RSS2idx") = cboRptSection2.ListIndex
            .Parameters("@RSO1idx") = cboRptObject1.ListIndex
            .Parameters("@RSO2idx") = cboRptObject2.ListIndex
            .Parameters("@RSF1idx") = cboRptFld1.ListIndex
            .Parameters("@RSF2idx") = cboRptFld2.ListIndex
        Else
            .CommandText = "sp_ReportFormSection_Update"
            .Parameters("@ReportID") = txtReportID.text
            .Parameters("@ReportSection") = sectionCode(cboSection.ListIndex)
            .Parameters("@ReportName") = txtReportName.text
            .Parameters("@ReportDescription") = txtDesc.text
            .Parameters("@ReportFile").Size = FileStream.Size
            .Parameters("@ReportFile") = FileStream.Read
            .Parameters("@ReportVersion") = cboVersion.text
            .Parameters("@ReportSize") = cboDefaultPaperSize.text
            .Parameters("@ReportSigSection1") = txtSigSect1.text
            .Parameters("@ReportSigSection2") = txtSigSect2.text
            .Parameters("@ReportSigObject1") = txtSigObj1.text
            .Parameters("@ReportSigObject2") = txtSigObj2.text
            .Parameters("@ReportSigField1") = txtSigFld1.text
            .Parameters("@ReportSigField2") = txtSigFld2.text
        End If
        If cboReportType.text = "File" Then
            .Parameters("@Report2Type") = "File"
            .Parameters("@Report2Type2") = ""
            If FileStream2.State = adStateOpen Then
                If FileStream2.Size > 0 Then
                    .Parameters("@Report2Type1").Size = FileStream2.Size
                    .Parameters("@Report2Type1") = FileStream2.Read
                Else
                    .Parameters("@Report2Type1").Size = 1
                    .Parameters("@Report2Type1") = Null
                End If
            Else
                .Parameters("@Report2Type1").Size = 1
                .Parameters("@Report2Type1") = Null
            End If
        ElseIf cboReportType.text = "Command" Then
            .Parameters("@Report2Type") = "Command"
            If InStr(1, txtReportFile2.text, "-") > 0 Then
                .Parameters("@Report2Type2") = Trim(Mid(txtReportFile2.text, 1, InStr(1, txtReportFile2.text, "-") - 1))
            Else
                .Parameters("@Report2Type2") = txtReportFile2.text
            End If
            .Parameters("@Report2Type1").Size = 1
            .Parameters("@Report2Type1") = Null
        End If
        .Execute
    End With
    SaveSigPositions False
    'Else
'        With mycommand
'            .ActiveConnection = myConnection
'            .CommandType = adCmdStoredProc
'            .CommandText = "sp_ReportFormSectionIdx_Update"
'            .Parameters("@RSS1idx") = cboRptSection1.ListIndex
'            .Parameters("@RSS2idx") = cboRptSection2.ListIndex
'            .Parameters("@RSO1idx") = cboRptObject1.ListIndex
'            .Parameters("@RSO2idx") = cboRptObject2.ListIndex
'            .Parameters("@RSF1idx") = cboRptFld1.ListIndex
'            .Parameters("@RSF2idx") = cboRptFld2.ListIndex
'            .Parameters("@ReportID") = txtReportID.text
'            .Execute
'        End With
    'End If
    LoadReportsGrid CStr(tabSection.Tab)
    ClearFields
End If
cmdCancel_Click
Exit Sub

errSave:
' Show which parameter ADO rejected instead of a bare run-time error. Parameters are listed in
' the order they are filled, so the failing one is normally the first with an empty value.
Dim saveErrNo As Long
Dim saveErrDesc As String
Dim saveMsg As String
Dim saveP As ADODB.Parameter
saveErrNo = Err.Number
saveErrDesc = Err.Description
On Error Resume Next
saveMsg = "Save failed: " & saveErrNo & " - " & saveErrDesc & vbCrLf & _
          "Procedure: " & mycommand.CommandText & vbCrLf & _
          "FileStream state/size/pos: " & FileStream.State & " / " & FileStream.Size & " / " & FileStream.Position & vbCrLf & vbCrLf & _
          "Name | ADO type | Size | Value type" & vbCrLf
For Each saveP In mycommand.Parameters
    saveMsg = saveMsg & saveP.Name & " | " & saveP.Type & " | " & saveP.Size & " | " & TypeName(saveP.Value) & vbCrLf
Next saveP
Debug.Print saveMsg
MsgBox saveMsg, vbCritical + vbOKOnly, "Forms Manager"
End Sub

Private Sub cmdSaveIndex_Click()
    LoadReportsGrid CStr(tabSection.Tab)
    ClearFields
End Sub

Private Sub cmdUpload_Click()
    If Len(Trim(txtReportName.text)) > 0 Then
        If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text))) > 0 Then
            lblSize.Caption = LoadReport2Stream(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text)
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text
            cmdUpload.enabled = False
        End If
    End If
End Sub

Private Sub cmdUpload2_Click()
    If Len(Trim(txtReportName.text)) > 0 Then
        If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text))) > 0 Then
            lblSize2.Caption = LoadReport2Stream2(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text)
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text
            cmdUpload2.enabled = False
        End If
    End If
End Sub

Private Sub cmdViewDep_Click()
    cmdViewDep.enabled = False
    GetDependant txtReportName.text
End Sub

Private Sub Form_Activate()
If InitialLoad Then
    SetSectionTabs
    InitialLoad = False
End If
End Sub

Private Sub Form_Load()
Me.MousePointer = 11
InitialLoad = True
'CreateRoundRectFromWindow Me
'Call ApplyDropShadow(Me.hWnd)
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
FillcboDefaultPaperSize
ClearFields
Me.MousePointer = 0
End Sub

Private Sub FillSection()
Dim ctr  As Integer
On Error GoTo errFound
If UBound(SectionName) > 0 Then
    cboSection.Clear
    For ctr = 0 To UBound(SectionName)
        cboSection.AddItem SectionName(ctr)
    Next ctr
End If
errFound:
End Sub

Private Sub FillVersion(Optional mReportName As String = "")
Dim rstTemp As ADODB.Recordset
cboVersion.Clear
cboVersion.AddItem "<AUTO>"
If Len(Trim(mReportName)) > 0 Then
    Set rstTemp = myConnection.Execute("Select * from tbLabReports where ReportName = '" & mReportName & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            cboVersion.AddItem rstTemp.Fields("Reportversion").Value
            rstTemp.MoveNext
        Loop
    End If
End If
cboVersion.ListIndex = 0
Set rstTemp = Nothing
End Sub

Private Sub SetSectionTabs()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim tabCount As Integer
Dim tabHeight As Integer
Dim tSectionName As String
Dim tSectionCode As String
ctr = 0
tSectionName = ""
tSectionCode = ""
Set rstTemp = myConnection.Execute("sp_getSection")
If rstTemp.RecordCount > 0 Then
    tabCount = rstTemp.RecordCount
    tabSection.Tabs = tabCount
    tabSection.TabsPerRow = 5
    tabHeight = ((tabCount - (tabCount Mod tabSection.TabsPerRow)) / tabSection.TabsPerRow + IIf((tabCount Mod tabSection.TabsPerRow) > 0, 1, 0)) * tabSection.tabHeight
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        tabSection.Tab = ctr
        tabSection.TabCaption(ctr) = rstTemp.Fields("SectionName").Value
        If ctr > 0 Then
            Load msfgReports(ctr)
            Load lblNorecord(ctr)
            msfgReports(ctr).Top = msfgReports(0).Top
            lblNorecord(ctr).Visible = True
            Set msfgReports(ctr).Container = tabSection
            Set lblNorecord(ctr).Container = tabSection
            tSectionName = tSectionName & "|" & rstTemp.Fields("SectionName").Value
            tSectionCode = tSectionCode & "|" & rstTemp.Fields("Sectioncode").Value
        Else
            msfgReports(ctr).Visible = True
            msfgReports(ctr).Container = tabSection
            msfgReports(ctr).Visible = True
            tSectionName = rstTemp.Fields("SectionName").Value
            tSectionCode = rstTemp.Fields("Sectioncode").Value
        End If
        msfgReports(ctr).Left = 20
        msfgReports(ctr).Top = tabHeight + 20
        msfgReports(ctr).Width = tabSection.Width - 40
        msfgReports(ctr).height = (tabSection.height - tabHeight) - 40
        lblNorecord(ctr).Left = CInt(tabSection.Width / 2) - CInt(lblNorecord(ctr).Width / 2)
        lblNorecord(ctr).Top = CInt(tabSection.height / 2) - CInt(lblNorecord(ctr).height / 2)
        ctr = ctr + 1
        rstTemp.MoveNext
    Loop
End If

If ctr > 0 Then
    tabSection.Tabs = tabCount + 1
End If
tabSection.TabCaption(ctr) = "MISC FORMS"
tabSection.Tab = ctr
If ctr > 0 Then
    Load msfgReports(ctr)
    Load lblNorecord(ctr)
    msfgReports(ctr).Top = msfgReports(0).Top
    lblNorecord(ctr).Visible = True
    Set msfgReports(ctr).Container = tabSection
    Set lblNorecord(ctr).Container = tabSection
    tSectionName = tSectionName & "|" & "MISC FORMS"
    tSectionCode = tSectionCode & "|" & "MISC"
Else
    msfgReports(ctr).Visible = True
    msfgReports(ctr).Container = tabSection
    msfgReports(ctr).Visible = True
    tSectionName = "MISC FORMS"
    tSectionCode = "MISC"
End If
msfgReports(ctr).Left = 20
msfgReports(ctr).Top = tabHeight + 20
msfgReports(ctr).Width = tabSection.Width - 40
msfgReports(ctr).height = (tabSection.height - tabHeight) - 40
lblNorecord(ctr).Left = CInt(tabSection.Width / 2) - CInt(lblNorecord(ctr).Width / 2)
lblNorecord(ctr).Top = CInt(tabSection.height / 2) - CInt(lblNorecord(ctr).height / 2)


tabSection.Tab = 0
If Len(Trim(tSectionName)) > 0 Then SectionName = Split(tSectionName, "|")
If Len(Trim(tSectionCode)) > 0 Then sectionCode = Split(tSectionCode, "|")
FillSection
findCboIndex cboSection, tabSection.TabCaption(tabSection.Tab)
LoadReportsGrid CStr(tabSection.Tab)
Set rstTemp = Nothing
End Sub

Private Sub ClearFields()
On Error Resume Next
    txtReportID.text = "<AUTO>"
    FillVersion
    If Len(Trim(txtReportName.text)) > 0 Then
        If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text))) > 0 Then
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text
        End If
        If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text))) > 0 Then
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text
        End If
    End If
    txtReportName.text = ""
    txtDesc.text = ""
    txtReportFile.text = ""
    txtReportFile2.text = ""
    txtSigSect1.text = ""
    txtSigSect2.text = ""
    txtSigObj1.text = ""
    txtSigObj2.text = ""
    txtSigFld1.text = ""
    txtSigFld2.text = ""
    cboRptSection1.Visible = False
    cboRptSection2.Visible = False
    cboRptObject1.Visible = False
    cboRptObject2.Visible = False
    cboRptFld1.Visible = False
    cboRptFld2.Visible = False
    FillSection
    findCboIndex cboSection, tabSection.TabCaption(tabSection.Tab)
    cmdSave.Caption = "Add"
    If FileStream.State = adStateOpen Then FileStream.Close
    If FileStream2.State = adStateOpen Then FileStream2.Close
    lblSize.Caption = "0KB"
    lblSize2.Caption = "0KB"
    cmdEdit.enabled = False
    cmdUpload.enabled = False
    cmdBrowse.enabled = True
    cmdEdit2.enabled = False
    cmdUpload2.enabled = False
    cmdBrowse2.enabled = True
    txtReportName.enabled = True
    cmdSave.Caption = "Add"
    txtReportFile.enabled = True
    cmdNewVersion.enabled = False
    cmdViewDep.enabled = False
    fraExamDependencies.Visible = False
    FillReport2Type
    If cboDefaultPaperSize.ListCount >= 0 Then cboDefaultPaperSize.ListIndex = 0
    If tabSection.Caption = "MISC FORMS" Then
        Label12.Visible = False
        cboReportType.Visible = False
        lblInitialReport.Visible = False
        txtReportFile2.Visible = False
        cmdBrowse2.Visible = False
        Label11.Visible = False
        lblSize2.Visible = False
        cmdEdit2.Visible = False
        cmdUpload2.Visible = False
        lblReportDefault.Visible = False
'        cmdReset.Visible = False
'        cmdSave.Visible = False
        Label15.Visible = False
        Label16.Visible = False
        Label13.Visible = False
        Label14.Visible = False
        cboRptSection1.Visible = False
        cboRptSection2.Visible = False
        cboRptObject1.Visible = False
        cboRptObject2.Visible = False
        cboRptFld1.Visible = False
        cboRptFld2.Visible = False
        
        txtSigFld1.Visible = False
        txtSigFld2.Visible = False
        txtSigObj1.Visible = False
        txtSigObj2.Visible = False
        txtSigSect1.Visible = False
        txtSigSect2.Visible = False
    End If
End Sub

Private Sub msfgReports_DblClick(Index As Integer)
tabSection.enabled = False
InitialLoad = True
With msfgReports(Index)
    cmdSave.Caption = "Update"
    txtReportID.text = .TextMatrix(.row, 0)
    findCboIndex cboSection, .TextMatrix(.row, 2)
    txtReportName.text = .TextMatrix(.row, 3)
    txtDesc.text = .TextMatrix(.row, 4)
    FillReportVersion .TextMatrix(.row, 3)
    findCboIndex cboVersion, .TextMatrix(.row, 5)
    findCboIndex cboDefaultPaperSize, .TextMatrix(.row, 6)
    txtSigSect1.text = .TextMatrix(.row, 7)
    txtSigSect2.text = .TextMatrix(.row, 8)
    txtSigObj1.text = .TextMatrix(.row, 9)
    txtSigObj2.text = .TextMatrix(.row, 10)
    txtSigFld1.text = .TextMatrix(.row, 11)
    txtSigFld2.text = .TextMatrix(.row, 12)
    cboSection.enabled = False
    txtReportName.enabled = False
    cmdBrowse.enabled = True
    txtReportFile.enabled = False
    cmdNewVersion.enabled = True
    If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text))) > 0 Then cmdUpload.enabled = True
    If Len(Trim(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text))) > 0 Then cmdUpload2.enabled = True
    cmdCancel.Visible = True
    cmdCancel.Cancel = True
    cmdReset.Visible = False
    LoadReportFile .TextMatrix(.row, 0)
    LoadReportRevision sectionCode(tabSection.Tab), txtReportName.text, cboVersion.text
    LoadReportHolder , Index
    cmdViewDep.enabled = True
End With

If tabSection.Caption = "MISC FORMS" Then
    Label12.Visible = False
    cboReportType.Visible = False
    lblInitialReport.Visible = False
    txtReportFile2.Visible = False
    cmdBrowse2.Visible = False
    Label11.Visible = False
    lblSize2.Visible = False
    cmdEdit2.Visible = False
    cmdUpload2.Visible = False
    lblReportDefault.Visible = False
'    cmdReset.Visible = False
'    cmdSave.Visible = False
    Label15.Visible = False
    Label16.Visible = False
    Label13.Visible = False
    Label14.Visible = False
    cboRptSection1.Visible = False
    cboRptSection2.Visible = False
    cboRptObject1.Visible = False
    cboRptObject2.Visible = False
    cboRptFld1.Visible = False
    cboRptFld2.Visible = False
    
    txtSigFld1.Visible = False
    txtSigFld2.Visible = False
    txtSigObj1.Visible = False
    txtSigObj2.Visible = False
    txtSigSect1.Visible = False
    txtSigSect2.Visible = False
    findCboIndex cboSection, tabSection.TabCaption(tabSection.Tab)
End If

InitialLoad = False
End Sub

Private Sub tabSection_Click(PreviousTab As Integer)
If Not InitialLoad Then
    If tabSection.Caption = "MISC FORMS" Then
        Label12.Visible = False
        cboReportType.Visible = False
        lblInitialReport.Visible = False
        txtReportFile2.Visible = False
        cmdBrowse2.Visible = False
        Label11.Visible = False
        lblSize2.Visible = False
        cmdEdit2.Visible = False
        cmdUpload2.Visible = False
        lblReportDefault.Visible = False
'        cmdReset.Visible = False
'        cmdSave.Visible = False
        Label15.Visible = False
        Label16.Visible = False
        Label13.Visible = False
        Label14.Visible = False
        cboRptSection1.Visible = False
        cboRptSection2.Visible = False
        cboRptObject1.Visible = False
        cboRptObject2.Visible = False
        cboRptFld1.Visible = False
        cboRptFld2.Visible = False
        
        txtSigFld1.Visible = False
        txtSigFld2.Visible = False
        txtSigObj1.Visible = False
        txtSigObj2.Visible = False
        txtSigSect1.Visible = False
        txtSigSect2.Visible = False
    Else
        Label12.Visible = True
        cboReportType.Visible = True
        lblInitialReport.Visible = True
        txtReportFile2.Visible = True
        cmdBrowse2.Visible = True
        Label11.Visible = True
        lblSize2.Visible = True
        cmdEdit2.Visible = True
        cmdUpload2.Visible = True
        lblReportDefault.Visible = True
'        cmdReset.Visible = True
'        cmdSave.Visible = True
        Label15.Visible = True
        Label16.Visible = True
        Label13.Visible = True
        Label14.Visible = True
        cboRptSection1.Visible = True
        cboRptSection2.Visible = True
        cboRptObject1.Visible = True
        cboRptObject2.Visible = True
        cboRptFld1.Visible = True
        cboRptFld2.Visible = True
        txtSigFld1.Visible = True
        txtSigFld2.Visible = True
        txtSigObj1.Visible = True
        txtSigObj2.Visible = True
        txtSigSect1.Visible = True
        txtSigSect2.Visible = True
    End If
    findCboIndex cboSection, tabSection.TabCaption(tabSection.Tab)
    LoadReportsGrid CStr(tabSection.Tab)
End If
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String, Optional mSetFocus As Boolean = False) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            If mSetFocus Then
                If cboTemp.Visible And cboTemp.enabled Then cboTemp.SetFocus
            End If
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
    If mSetFocus Then cboTemp.SetFocus
End With
End Function

Private Sub LoadReportsGrid(Optional SectionIndex As String = "")
Dim rstTemp As ADODB.Recordset
Dim mIndex As Integer
If SectionIndex <> "" Then
    Set rstTemp = myConnection.Execute("sp_GetReportFormSection '" & sectionCode(SectionIndex) & "'")
    If rstTemp.RecordCount > 0 Then
        Set msfgReports(SectionIndex).DataSource = rstTemp
        msfgReports(SectionIndex).Visible = True
        SetReportsGrid Val(SectionIndex)
    Else
        msfgReports(SectionIndex).Visible = False
    End If
End If
Set rstTemp = Nothing
End Sub

'Private Sub LoadOtherReportsGrid()
'Dim rstTemp As adodb.Recordset
'Dim mIndex As Integer
'    Set rstTemp = myConnection.Execute("sp_GetReportFormSection '" & MISC & "'")
'    If rstTemp.RecordCount > 0 Then
'        Set msfgReports(SectionIndex).DataSource = rstTemp
'        msfgReports(SectionIndex).Visible = True
'        SetReportsGrid Val(SectionIndex)
'    Else
'        msfgReports(SectionIndex).Visible = False
'    End If
'Set rstTemp = Nothing
'End Sub

Private Sub SetReportsGrid(mIndex As Integer)
On Error Resume Next
With msfgReports(mIndex)
    .ColWidth(0) = 0
    .ColWidth(1) = 0
    .ColWidth(2) = 0
    .ColWidth(3) = .Width * 0.3
    .ColWidth(4) = .Width * 0.5
    .ColWidth(5) = .Width * 0.2
    .TextMatrix(0, 5) = "Revision No."
End With
End Sub

Private Function LoadReport2Stream(mFileLocation As String) As String
If FileStream.State = adStateOpen Then FileStream.Close
With FileStream
    .Type = adTypeBinary
    .Open
    .LoadFromFile mFileLocation
    LoadReport2Stream = CStr(CInt((.Size / 1024))) & "KB"
    If .Size > 0 Then cmdEdit.enabled = True
End With
End Function

Private Function LoadReport2Stream2(mFileLocation As String) As String
If FileStream2.State = adStateOpen Then FileStream2.Close
With FileStream2
    .Type = adTypeBinary
    .Open
    .LoadFromFile mFileLocation
    LoadReport2Stream2 = CStr(CInt((.Size / 1024))) & "KB"
    If .Size > 0 Then cmdEdit2.enabled = True
End With
End Function

Private Function GetFileName(mFileName As String) As String
    GetFileName = Dir(mFileName)
End Function

Private Sub LoadReportFile(myID As String)
Dim rstTemp As ADODB.Recordset
On Error Resume Next
Set rstTemp = myConnection.Execute("Select * from tbLabReports where ReportID = '" & Trim(myID) & "'")
If rstTemp.RecordCount > 0 Then
    If Len(rstTemp.Fields("ReportFile").Value) > 0 Then
        If FileStream.State = adStateOpen Then FileStream.Close
        With FileStream
            .Type = adTypeBinary
            .Open
            .Write rstTemp.Fields("ReportFile").Value
            .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text, adSaveCreateOverWrite
            .LoadFromFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text
            Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & txtReportName.text
            lblSize.Caption = CStr(CInt((.Size / 1024))) & "KB"
            If .Size > 0 Then cmdEdit.enabled = True
        End With
        If Len(Trim(rstTemp.Fields("Report2Type1").Value) & "") > 0 Then
            If FileStream2.State = adStateOpen Then FileStream2.Close
            With FileStream2
                .Type = adTypeBinary
                .Open
                .Write rstTemp.Fields("Report2Type1").Value
                FileStream2.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text, adSaveCreateOverWrite
                .LoadFromFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text
                Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\INIT_" & txtReportName.text
                lblSize2.Caption = CStr(CInt((.Size / 1024))) & "KB"
                If .Size > 0 Then cmdEdit2.enabled = True
            End With
        Else
            lblSize2.Caption = "0KB"
            cmdEdit2.enabled = False
            If FileStream2.State = adStateOpen Then FileStream2.Close
        End If
    End If
End If
Set rstTemp = Nothing
End Sub

Private Sub ExtractReportFile()
Dim rstTemp As ADODB.Recordset
Dim BaseDir As String
Dim SectionDir As String
On Error Resume Next
If Len(Dir(App.Path & "\Reports\" & DBDatabase, vbDirectory)) = 0 Then
    MkDir App.Path & "\Reports\" & DBDatabase
End If
BaseDir = App.Path & "\Reports\" & DBDatabase & "\"
Set rstTemp = myConnection.Execute("Select * from tbLabReports")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        If Len(Dir(BaseDir & rstTemp.Fields("ReportSection").Value, vbDirectory)) = 0 Then
            MkDir BaseDir & rstTemp.Fields("ReportSection").Value
        End If
        SectionDir = BaseDir & rstTemp.Fields("ReportSection").Value & "\"
        
        If Len(rstTemp.Fields("ReportFile").Value) > 0 Then
            If FileStream.State = adStateOpen Then FileStream.Close
            With FileStream
                .Type = adTypeBinary
                .Open
                .Write rstTemp.Fields("ReportFile").Value
                .SaveToFile SectionDir & rstTemp.Fields("ReportName").Value, adSaveCreateOverWrite
            End With
        End If
        
        If Len(Trim(rstTemp.Fields("Report2Type1").Value) & "") > 0 Then
            If FileStream2.State = adStateOpen Then FileStream2.Close
            With FileStream2
                .Type = adTypeBinary
                .Open
                .Write rstTemp.Fields("Report2Type1").Value
                .SaveToFile SectionDir & rstTemp.Fields("ReportName").Value & "~2", adSaveCreateOverWrite
            End With
        End If
    rstTemp.MoveNext
    Loop
End If
If Err.Number <> 0 Then
    MsgBox "Reports Extracted at " & BaseDir & " with no errors.", vbInformation + vbOKOnly, "Report Extraction"
Else
    MsgBox "Reports Extracted at " & BaseDir & " with errors.", vbInformation + vbOKOnly, "Report Extraction"
End If
Set rstTemp = Nothing
End Sub

Private Sub FillReportVersion(mReportName As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select ReportVersion from tbLabReports where ReportName = '" & mReportName & "' order by reportversion + 0 asc")
If rstTemp.RecordCount > 0 Then
rstTemp.MoveFirst
cboVersion.Clear
Do While Not rstTemp.EOF
    cboVersion.AddItem rstTemp.Fields("ReportVersion").Value
    rstTemp.MoveNext
Loop
cboVersion.ListIndex = 0
End If
Set rstTemp = Nothing
End Sub

Private Sub LoadReportRevision(mReportSection As String, mReportName As String, mReportVersion As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_ReportFormSection_Select '" & mReportSection & "','" & mReportName & "','" & mReportVersion & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    If Len(rstTemp.Fields("ReportFile").Value) > 0 Then
    
    Else
        lblSize.Caption = "0KB"
        cmdEdit.enabled = False
        cmdUpload.enabled = False
        If FileStream.State = adStateOpen Then FileStream.Close
    End If
    
    If rstTemp.Fields("Report2Type").Value & "" = "" Or rstTemp.Fields("Report2Type").Value & "" = "File" Then
        findCboIndex cboReportType, "File"
        If Len(Trim(rstTemp.Fields("Report2Type1").Value & "")) > 0 Then

        Else
            lblSize2.Caption = "0KB"
            cmdEdit2.enabled = False
            cmdUpload2.enabled = False
            If FileStream2.State = adStateOpen Then FileStream2.Close
        End If
    ElseIf rstTemp.Fields("Report2Type").Value & "" = "Command" Then
        findCboIndex cboReportType, "Command"
        txtReportFile2.text = rstTemp.Fields("Report2Type2").Value & ""
    End If
    txtReportID.text = rstTemp.Fields("ReportID").Value
    findCboIndex cboDefaultPaperSize, rstTemp.Fields("ReportSize").Value & ""
    LoadReportFile txtReportID.text
End If
Set rstTemp = Nothing
End Sub

Private Sub FillReport2Type()
With cboReportType
    .Clear
    .AddItem "File"
    .AddItem "Command"
    .ListIndex = 0
End With
End Sub

Public Sub FillcboDefaultPaperSize()
Dim ctr As Integer
Dim totalCtr As Integer
Dim DefaultPaper As Long
DefaultPaper = Printer.PaperSize
totalCtr = 256 + Val(GetSetting("LMS", "Settings", "ExtendedPaperID", "0"))
With cboDefaultPaperSize
.Clear
.AddItem "PAPER NOT DEFINED"
On Error Resume Next
For ctr = 0 To totalCtr
    Printer.PaperSize = ctr
    If Err.Number = 0 Then
        .AddItem Format(Printer.Width / 1440, "0.00") & " x " & Format(Printer.height / 1440, "0.00")
    Else
        Err.Clear
    End If
Next ctr
End With
End Sub

Private Sub LoadReportHolder(Optional isNew As Boolean = False, Optional mIndex As Integer = 0)
Dim crxApplication As New CRAXDRT.Application
Dim ctr As Integer
Dim tempStr1 As String
Dim tempStr2 As String
mReportLoaded = False
On Error GoTo errFound
If tabSection.Caption <> "MISC FORMS" Then
    cboRptSection1.Visible = True
    cboRptSection2.Visible = True
    cboRptObject1.Visible = True
    cboRptObject2.Visible = True
    cboRptFld1.Visible = True
    cboRptFld2.Visible = True
    If Not isNew Then
        FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", adSaveCreateOverWrite
        Set ReportHolder = crxApplication.OpenReport(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", 1)
    Else
        Set ReportHolder = crxApplication.OpenReport(txtReportFile.text, 1)
    End If
    cboRptSection1.Clear
    cboRptSection1.AddItem ""
    cboRptSection2.Clear
    cboRptSection2.AddItem ""
'    If Len(Trim(txtSigSect1.text)) > 0 Then cboRptSection1.AddItem txtSigSect1.text
'    If Len(Trim(txtSigSect2.text)) > 0 Then cboRptSection2.AddItem txtSigSect2.text
    If Len(Trim(txtSigSect1.text)) > 0 Then tempStr1 = txtSigSect1.text
    If Len(Trim(txtSigSect2.text)) > 0 Then tempStr2 = txtSigSect2.text
    
    For ctr = 1 To ReportHolder.Sections.Count
        cboRptSection1.AddItem ReportHolder.Sections(ctr).name
        cboRptSection2.AddItem ReportHolder.Sections(ctr).name
    Next ctr
    ' Index first (same in Crystal 8 and 10), saved name as fallback. See modFunctions.SigSectionIndex.
    SelectSigItem cboRptSection1, GridSigIdx(mIndex, 13, isNew), tempStr1
    SelectSigItem cboRptSection2, GridSigIdx(mIndex, 14, isNew), tempStr2
    SelectSigItem cboRptObject1, GridSigIdx(mIndex, 15, isNew), txtSigObj1.text
    SelectSigItem cboRptObject2, GridSigIdx(mIndex, 16, isNew), txtSigObj2.text
    SelectSigItem cboRptFld1, GridSigIdx(mIndex, 17, isNew), txtSigFld1.text
    SelectSigItem cboRptFld2, GridSigIdx(mIndex, 18, isNew), txtSigFld2.text
Else
    If Not isNew Then
        FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", adSaveCreateOverWrite
        Set ReportHolder = crxApplication.OpenReport(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", 1)
    Else
        Set ReportHolder = crxApplication.OpenReport(txtReportFile.text, 1)
    End If
End If
mReportLoaded = True
errFound:
    If Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description, vbOKOnly, "Report Error"
    End If
End Sub

Private Function GridSigIdx(mIndex As Integer, ByVal mCol As Integer, ByVal isNew As Boolean) As String
    If isNew Then Exit Function
    With msfgReports(mIndex)
        If .Rows > 1 And .row > 0 And mCol < .Cols Then GridSigIdx = Trim$(.TextMatrix(.row, mCol))
    End With
End Function

Private Sub SelectSigItem(cboTemp As ComboBox, ByVal idxText As String, ByVal nameText As String)
    If Val(idxText) > 0 And Val(idxText) < cboTemp.ListCount Then
        cboTemp.ListIndex = CInt(Val(idxText))
    Else
        findCboIndex cboTemp, nameText
    End If
End Sub

' Writes both the index and the name of every signature position, whichever Crystal version
' saved the report. Prints on Crystal 8 and 10 use the index; the name is kept for older builds.
Private Sub SaveSigPositions(ByVal isAdd As Boolean)
Dim cmd As New ADODB.Command
On Error GoTo errFound
With cmd
    Set .ActiveConnection = myConnection
    .CommandType = adCmdText
    .CommandText = "UPDATE tbLabReports SET RSS1idx = ?, RSS2idx = ?, RSO1idx = ?, RSO2idx = ?, RSF1idx = ?, RSF2idx = ?, " & _
                   "ReportSigSection1 = ?, ReportSigSection2 = ?, ReportSigObject1 = ?, ReportSigObject2 = ?, " & _
                   "ReportSigField1 = ?, ReportSigField2 = ? WHERE ReportID = " & _
                   IIf(isAdd, "(SELECT MAX(ReportID) FROM tbLabReports WHERE ReportName = ? AND ReportSection = ?)", "?")
    .Parameters.Append .CreateParameter("RSS1idx", adVarChar, adParamInput, 3, CStr(cboRptSection1.ListIndex))
    .Parameters.Append .CreateParameter("RSS2idx", adVarChar, adParamInput, 3, CStr(cboRptSection2.ListIndex))
    .Parameters.Append .CreateParameter("RSO1idx", adVarChar, adParamInput, 3, CStr(cboRptObject1.ListIndex))
    .Parameters.Append .CreateParameter("RSO2idx", adVarChar, adParamInput, 3, CStr(cboRptObject2.ListIndex))
    .Parameters.Append .CreateParameter("RSF1idx", adVarChar, adParamInput, 3, CStr(cboRptFld1.ListIndex))
    .Parameters.Append .CreateParameter("RSF2idx", adVarChar, adParamInput, 3, CStr(cboRptFld2.ListIndex))
    .Parameters.Append .CreateParameter("SigSection1", adVarChar, adParamInput, 20, Left$(txtSigSect1.text, 20))
    .Parameters.Append .CreateParameter("SigSection2", adVarChar, adParamInput, 20, Left$(txtSigSect2.text, 20))
    .Parameters.Append .CreateParameter("SigObject1", adVarChar, adParamInput, 20, Left$(txtSigObj1.text, 20))
    .Parameters.Append .CreateParameter("SigObject2", adVarChar, adParamInput, 20, Left$(txtSigObj2.text, 20))
    .Parameters.Append .CreateParameter("SigField1", adVarChar, adParamInput, 20, Left$(txtSigFld1.text, 20))
    .Parameters.Append .CreateParameter("SigField2", adVarChar, adParamInput, 20, Left$(txtSigFld2.text, 20))
    If isAdd Then
        .Parameters.Append .CreateParameter("ReportName", adVarChar, adParamInput, 35, txtReportName.text)
        .Parameters.Append .CreateParameter("ReportSection", adVarChar, adParamInput, 25, sectionCode(cboSection.ListIndex))
    Else
        .Parameters.Append .CreateParameter("ReportID", adInteger, adParamInput, , CLng(Val(txtReportID.text)))
    End If
    .Execute , , adExecuteNoRecords
End With
Exit Sub
errFound:
    MsgBox "The report was saved, but its signature positions could not be saved for both Crystal versions." & vbCrLf & _
           Err.Number & ": " & Err.Description, vbExclamation + vbOKOnly, "Forms Manager"
End Sub

Private Sub LoadRptObjects(mSection As String, cboTemp As ComboBox)
Dim ctr As Integer
Dim mIndex As Integer
mIndex = 0
With cboTemp
    .Clear
    .AddItem ""
    For ctr = 1 To ReportHolder.Sections.Count
        If ReportHolder.Sections(ctr).name = mSection Then
            mIndex = ctr
            Exit For
        End If
    Next ctr
    If mIndex > 0 Then
        If ReportHolder.Sections(mIndex).ReportObjects.Count > 0 Then
            For ctr = 1 To ReportHolder.Sections(mIndex).ReportObjects.Count
                .AddItem ReportHolder.Sections(mIndex).ReportObjects.Item(ctr).name
            Next ctr
        End If
    End If
End With
End Sub

Private Sub GetDependant(mReportName As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select distinct ExamRequestName from tbCoLabRequestExam where RptTemplate = '" & mReportName & "' and InstrumentID  = '" & sectionCode(tabSection.Tab) & "'")
If rstTemp.RecordCount > 0 Then
    fraExamDependencies.Visible = True
    With lstExamRequests
        .Clear
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("ExamRequestName").Value & ""
            rstTemp.MoveNext
        Loop
    End With
Else
    fraExamDependencies.Visible = False
    MsgBox "No Exam Found", vbOKOnly + vbInformation, "Exam Dependant"
    cmdViewDep.enabled = True
End If
Set rstTemp = Nothing
End Sub
