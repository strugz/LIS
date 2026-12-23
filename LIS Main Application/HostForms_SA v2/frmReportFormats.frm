VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmReportFormats 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Report Formats"
   ClientHeight    =   4920
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5640
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4920
   ScaleWidth      =   5640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame4 
      Caption         =   "Frame4"
      Height          =   375
      Left            =   5670
      TabIndex        =   6
      Top             =   120
      Width           =   2055
      Begin VB.CommandButton cmdPreview 
         Caption         =   "Preview"
         Height          =   405
         Left            =   0
         TabIndex        =   12
         Top             =   0
         Width           =   1365
      End
      Begin VB.TextBox txtRptID 
         Alignment       =   1  'Right Justify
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
         Left            =   990
         MaxLength       =   8
         TabIndex        =   8
         Top             =   540
         Width           =   465
      End
      Begin RichTextLib.RichTextBox txtDesciption 
         Height          =   1215
         Left            =   990
         TabIndex        =   7
         Top             =   900
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   2143
         _Version        =   393217
         ReadOnly        =   -1  'True
         Appearance      =   0
         TextRTF         =   $"frmReportFormats.frx":0000
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "Profile Exam:"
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
         Left            =   60
         TabIndex        =   11
         Top             =   570
         Width           =   930
      End
      Begin VB.Label lblRptName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   1470
         TabIndex        =   10
         Top             =   540
         Width           =   3135
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "Description:"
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
         Left            =   120
         TabIndex        =   9
         Top             =   900
         Width           =   855
      End
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   525
      Left            =   5820
      TabIndex        =   0
      Top             =   540
      Width           =   3315
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Report Formats]"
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
         TabIndex        =   1
         Top             =   180
         Width           =   2715
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   4065
      Index           =   0
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   5505
      Begin VB.FileListBox fileList 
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
         Height          =   3390
         Left            =   120
         Pattern         =   "*.rpt"
         TabIndex        =   13
         Top             =   600
         Width           =   5235
      End
      Begin VB.Label lblReportFormat 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1440
         TabIndex        =   15
         Top             =   270
         Width           =   3915
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Default Report:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   180
         TabIndex        =   14
         Top             =   270
         Width           =   1215
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   675
      Index           =   1
      Left            =   60
      TabIndex        =   3
      Top             =   4170
      Width           =   5505
      Begin VB.CommandButton cmdSave 
         Caption         =   "Set as default..."
         Height          =   405
         Left            =   2580
         TabIndex        =   5
         Top             =   180
         Width           =   1365
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   405
         Left            =   3990
         TabIndex        =   4
         Top             =   180
         Width           =   1365
      End
   End
End
Attribute VB_Name = "frmReportFormats"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
    lblReportFormat.Caption = fileList.FileName
    If Len(Trim(lblReportFormat.Caption)) = 0 Or lblReportFormat.Caption = "None" Then
        lblReportFormat.Caption = "None"
    End If
    SaveSetting "HostForms2_SA", "Settings", "ReportForm", Trim(lblReportFormat.Caption)
    MsgBox "Record Saved", vbOKOnly + vbInformation, "Report Formats"
End Sub

Private Sub fileList_DblClick()
    If Len(Trim(fileList.FileName)) > 0 Or fileList.FileName <> "None" Then
        If DBServerType = "LOCAL DATABASE" Then
            OpenMainReport App.Path & "\reports\" & fileList.FileName, SectionCode & "_TESTPREVIEW"
        Else
            OpenMainReport App.Path & "\reports\" & DBServerType & "\" & fileList.FileName, SectionCode & "_TESTPREVIEW"
        End If
        ShowReportViewer False, "Result Print Preview", False
    Else
        MsgBox "Error"
    End If
End Sub

Private Sub Form_Load()
setFormColors Me
    Dim tempReport As String
    tempReport = GetSetting("HostForms2_SA", "Settings", "ReportForm", "")
    If Len(Trim(tempReport)) > 0 Then
        lblReportFormat.Caption = tempReport
    Else
        lblReportFormat.Caption = "None"
    End If
    With fileList
        If DBServerType = "LOCAL DATABASE" Then
            .Path = App.Path & "\Reports"
        Else
            .Path = App.Path & "\Reports" & "\" & DBServerType
        End If
        .Pattern = SectionCode & "*.rpt"
    End With
End Sub

