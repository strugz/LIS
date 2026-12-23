VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmResultEntry2 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Result Entry and Verification"
   ClientHeight    =   10800
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   18960
   BeginProperty Font 
      Name            =   "Arial Narrow"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10800
   ScaleWidth      =   18960
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboNormalValues 
      Height          =   345
      Left            =   930
      Style           =   2  'Dropdown List
      TabIndex        =   25
      Top             =   4380
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.Frame fraPrevious 
      Caption         =   "PREVIOUS RESULT(S)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   15480
      TabIndex        =   21
      Top             =   7860
      Visible         =   0   'False
      Width           =   2865
      Begin VB.TextBox txtExamID 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   90
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   1440
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.CommandButton cmdHidePrevious 
         Caption         =   "Hide Previous Result"
         Height          =   345
         Left            =   120
         TabIndex        =   22
         Top             =   1020
         Width           =   1545
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgPrevious 
         Height          =   615
         Left            =   150
         TabIndex        =   23
         Top             =   330
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   1085
         _Version        =   393216
         BackColor       =   16777215
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         FocusRect       =   0
         HighLight       =   0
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
   End
   Begin VB.TextBox txtSampleID 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   810
      Locked          =   -1  'True
      MaxLength       =   15
      TabIndex        =   20
      Top             =   3630
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.PictureBox picLock 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      ForeColor       =   &H80000008&
      Height          =   825
      Left            =   19710
      ScaleHeight     =   795
      ScaleWidth      =   975
      TabIndex        =   18
      Top             =   10170
      Visible         =   0   'False
      Width           =   1005
      Begin VB.Label lblLock 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Locked. Sample is already opened by another user."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2190
         TabIndex        =   19
         Top             =   180
         Width           =   11505
      End
   End
   Begin VB.ComboBox cboPathologist 
      Height          =   345
      Left            =   930
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   3990
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.TextBox txtClassID 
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
      Left            =   5460
      MaxLength       =   8
      TabIndex        =   15
      Top             =   9900
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   525
      Left            =   180
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   9960
      Width           =   1245
   End
   Begin VB.CommandButton cmdStringValue 
      Caption         =   "Enter Result..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4920
      TabIndex        =   13
      Top             =   2910
      Visible         =   0   'False
      Width           =   2025
   End
   Begin MSComctlLib.ImageList imgList 
      Left            =   60
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16777215
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   14
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":03F1
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":07FD
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":0C10
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":1014
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":13DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":182E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":1BFB
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":1F92
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":2328
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":26F5
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":2B03
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":2EBC
            Key             =   "preview"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":329B
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbrCommands 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   18960
      _ExtentX        =   33443
      _ExtentY        =   1058
      ButtonWidth     =   2725
      ButtonHeight    =   1005
      ToolTips        =   0   'False
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imgList"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   14
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Check-In"
            Key             =   "checkin"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print Label"
            Key             =   "barcode"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Instrument Result"
            Key             =   "autoresult"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Save"
            Key             =   "save"
            ImageIndex      =   2
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "savepreview"
                  Text            =   "Save / Preview"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print Preview"
            Key             =   "preview"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "print"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Approve and Print"
            Key             =   "approve"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Unapprove Result"
            Key             =   "unapprove"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "close"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sep01"
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "First"
            Key             =   "first"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Previous"
            Key             =   "previous"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Next"
            Key             =   "next"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Last"
            Key             =   "last"
            ImageIndex      =   10
         EndProperty
      EndProperty
   End
   Begin VB.Frame fraBody 
      Caption         =   "Frame1"
      Height          =   2475
      Index           =   0
      Left            =   19920
      TabIndex        =   5
      Top             =   1350
      Visible         =   0   'False
      Width           =   1605
      Begin VB.Label lblText 
         Caption         =   "lblText"
         Height          =   255
         Index           =   0
         Left            =   390
         TabIndex        =   12
         Top             =   840
         Width           =   525
      End
      Begin VB.Label Label1 
         Caption         =   "lblTitle"
         Height          =   240
         Left            =   390
         TabIndex        =   11
         Top             =   1170
         Width           =   885
      End
   End
   Begin VB.Frame fraTitle 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   19890
      TabIndex        =   4
      Top             =   900
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtEntry 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4920
      MaxLength       =   15
      TabIndex        =   2
      Top             =   2580
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboResult 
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
      Height          =   330
      Left            =   4920
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2250
      Visible         =   0   'False
      Width           =   2055
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgPatientInfo 
      Height          =   8685
      Left            =   0
      TabIndex        =   0
      Top             =   630
      Width           =   4845
      _ExtentX        =   8546
      _ExtentY        =   15319
      _Version        =   393216
      FixedRows       =   0
      FixedCols       =   0
      BackColorFixed  =   12615680
      FocusRect       =   0
      HighLight       =   0
      GridLines       =   0
      GridLinesFixed  =   0
      ScrollBars      =   2
      SelectionMode   =   1
      BorderStyle     =   0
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
      _Band(0).GridLinesBand=   2
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   7725
      Left            =   4890
      TabIndex        =   3
      Top             =   630
      Width           =   13035
      _ExtentX        =   22992
      _ExtentY        =   13626
      _Version        =   393216
      BackColor       =   16777215
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      FocusRect       =   0
      HighLight       =   0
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
   Begin RichTextLib.RichTextBox txtRemarks 
      Height          =   765
      Left            =   7650
      TabIndex        =   7
      Top             =   8730
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   1349
      _Version        =   393217
      ScrollBars      =   2
      MaxLength       =   254
      Appearance      =   0
      TextRTF         =   $"frmResultEntry2.frx":369F
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblClassName 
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
      Left            =   5940
      TabIndex        =   16
      Top             =   9900
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Label lblRemarks 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Remarks:"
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
      Height          =   270
      Left            =   7650
      TabIndex        =   10
      Top             =   8430
      Width           =   10275
   End
   Begin VB.Label lblTextDiff 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H000000C0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Differential Count Total:"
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
      Height          =   240
      Left            =   4890
      TabIndex        =   9
      Top             =   8400
      Width           =   2085
   End
   Begin VB.Label lblDiff 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   240
      Left            =   6960
      TabIndex        =   8
      Top             =   8400
      Width           =   645
   End
   Begin VB.Menu mnuFile 
      Caption         =   "Commands"
      Begin VB.Menu mnuCheckIn 
         Caption         =   "Check-In"
         Shortcut        =   ^I
      End
      Begin VB.Menu mnuPrintLabel 
         Caption         =   "Print Label"
         Shortcut        =   ^B
      End
      Begin VB.Menu mnuInstrumentResult 
         Caption         =   "Instrument Result"
         Shortcut        =   ^R
      End
      Begin VB.Menu mnuSave 
         Caption         =   "Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuSavePreview 
         Caption         =   "Save / Preview"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPreview 
         Caption         =   "Print Preview"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuPrint 
         Caption         =   "Print Report"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuApprove 
         Caption         =   "Approve and Print"
         Shortcut        =   ^V
      End
      Begin VB.Menu mnuUnapprove 
         Caption         =   "Unapprove"
         Shortcut        =   ^U
      End
      Begin VB.Menu mnuSep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuTestRequest 
         Caption         =   "View Test Request"
      End
      Begin VB.Menu mnuSep02 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "Close"
         Shortcut        =   ^X
      End
   End
End
Attribute VB_Name = "frmResultEntry2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstPatient As ADODB.Recordset
Dim rstSettings As ADODB.Recordset
Dim rstSetReq As ADODB.Recordset
Dim rstClass As ADODB.Recordset
Dim yUserID As String
Dim yUserName As String
Dim yUserRights As String
Dim ySampleDetails As String
Dim ySpecimen As String
Dim ySectionID As String
Dim ySampleID As String
Dim arrSampleDetails() As String
Dim arrSampleDetails2() As String
Dim SampleCount As Long
Dim CurrentCount As Long
Dim yClassForms As New ClassForms
Dim OpenResult As Boolean
Dim InstrumentResultsUsed As String
Private ShowPrintCopy As Boolean
Private LoadOnce As Boolean
Private PrevRow As Integer
Private CurrRow As Integer
Private AutoUnload As Boolean

Private Sub cboNormalValues_Change()
    cboNormalValues_Click
End Sub

Private Sub cboNormalValues_Click()
    msfgPatientInfo.TextMatrix(29, 1) = cboNormalValues.Text
    msfgPatientInfo.TextMatrix(28, 1) = getNVclass(msfgPatientInfo.TextMatrix(29, 1), "1")
    setNValuesNew msfgPatientInfo.TextMatrix(28, 1)
End Sub

Private Sub cboNormalValues_LostFocus()
    cboNormalValues.Visible = False
End Sub

Private Sub cboPathologist_Change()
    msfgPatientInfo.TextMatrix(27, 1) = cboPathologist.Text
End Sub

Private Sub cboPathologist_Click()
msfgPatientInfo.TextMatrix(27, 1) = cboPathologist.Text
End Sub

Private Sub cboPathologist_LostFocus()
    cboPathologist.Visible = False
End Sub

Private Sub cboResult_Change()
    With msfgResult
        .TextMatrix(.Row, .Col) = cboResult.Text
    End With
End Sub

Private Sub cboResult_Click()
    cboResult_Change
End Sub

Private Sub cboResult_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
If KeyCode = vbKeyReturn Then
    If Shift = 1 Then
            If .Row = .Rows - 1 Then
                .Row = .Row
            Else
                .Row = .Row - 1
                msfgResult_EnterCell
            End If
    Else
            If .Row = .Rows - 1 Then
                .Row = .Row
                If txtRemarks.Visible Then txtRemarks.SetFocus
                cboResult.Visible = False
                If fraPrevious.Visible Then fraPrevious.Visible = False
            Else
                .Row = .Row + 1
                msfgResult_EnterCell
            End If
    End If
    highLight
End If
If KeyCode = vbKeyF3 Then
        .TextMatrix(.Row, 0) = yClassForms.showInputBox(.TextMatrix(.Row, 1) & " - String Value", , , .TextMatrix(.Row, 0), 50, , , True)
        If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then
            .Col = 0
            .CellBackColor = .CellForeColor
        Else
            .Col = 0
            .CellBackColor = .BackColorFixed
        End If
        .Visible = False
        .Visible = True
End If
If KeyCode = vbKeyDown Then
    KeyCode = 0
    If .Row = .Rows - 1 Then
        .Row = .Row
'        If txtRemarks.Visible Then txtRemarks.SetFocus
'        txtEntry.Visible = False
    Else
        .Row = .Row + 1
        msfgResult_EnterCell
    End If
End If
If KeyCode = vbKeyUp Then
    KeyCode = 0
            If .Row = 1 Then
                .Row = .Row
            ElseIf .Row = .Rows - 1 And .Row > 1 Then
                .Row = .Row - 1
                msfgResult_EnterCell
            Else
                .Row = .Row - 1
                msfgResult_EnterCell
            End If
End If
If KeyCode = vbKeyDelete Then
    cboResult.ListIndex = 0
End If

If KeyCode = vbKeyLeft And Shift = 1 Then
    KeyCode = 0
    If cboResult.ListIndex = 0 Then
        cboResult.ListIndex = cboResult.ListCount - 1
    Else
        cboResult.ListIndex = cboResult.ListIndex - 1
    End If
End If
'If KeyCode = vbKeyF5 Then
'    showClassItems
'End If
If KeyCode = vbKeyRight Then
    OpenPrevious True
End If
If KeyCode = vbKeyLeft Then
    OpenPrevious False
End If
End With

End Sub

Private Sub cboResult_LostFocus()
    cboResult.Visible = False
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdHidePrevious_Click()
    fraPrevious.Visible = False
End Sub

Private Sub Form_Load()
    LoadOnce = False
    AutoUnload = False
    InstrumentResultsUsed = ""
    ShowPrintCopy = Val(GetSetting("HostForms_SA", "Settings", "ShowPrintCopy", "0"))
    If Screen.Width < Me.Width Then
        Me.Width = Screen.Width
    End If
    If ScaleHeight < Me.Height Then
        Me.Height = ScaleHeight - (Me.Height - ScaleHeight)
    End If
    If Val(GetSetting("HostForms_SA", "Settings", "AutoResize", "0")) = 1 Then
        Me.Top = 1
        Me.Left = 1
        Me.Height = Screen.Height
        Me.Width = Screen.Width
    End If
    picLock.Visible = False
    GblSampleDetails = ""
    getSectionID
    Set rstSettings = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    Set rstSetReq = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    setFormColors Me
    setGridItems
    processSampleID
    CurrentCount = 0
    cmdClose.Top = 0 - cmdClose.Height
    cmdClose.Left = 0 - cmdClose.Width
    FillCboPathologist
    FillCboNormalValues
    SetPatientDetails
    txtRemarks_Change
    PrevRow = 0
    CurrRow = 0
End Sub

Private Sub setRights(mStatus As String)
With tbrCommands
    If .Buttons(1).Enabled = True Then
        .Buttons(5).Enabled = False
        .Buttons("approve").Enabled = False
        mnuPreview.Enabled = False
        mnuApprove.Enabled = False
    Else
        Select Case Trim(yUserRights)
            Case "1", "2"
                If mStatus = "5" Then
                    .Buttons("approve").Enabled = True
                    .Buttons("approve").Visible = False
                    .Buttons("unapprove").Enabled = True
                    .Buttons("unapprove").Visible = True
                    mnuApprove.Enabled = False
                    mnuUnapprove.Enabled = True
                ElseIf mStatus = "6" Then
                    .Buttons("approve").Enabled = True
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").Enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.Enabled = True
                    mnuUnapprove.Enabled = False
                ElseIf mStatus = "2" Then
                    .Buttons("approve").Enabled = False
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").Enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.Enabled = False
                    mnuUnapprove.Enabled = False
                Else
                    .Buttons("approve").Enabled = True
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").Enabled = True
                    .Buttons("unapprove").Visible = False
                    mnuApprove.Enabled = True
                    mnuUnapprove.Enabled = False
                End If
            Case "3"
                If mStatus = "5" Then
                    .Buttons("approve").Enabled = False
                    .Buttons("approve").Visible = False
                    .Buttons("unapprove").Enabled = False
                    .Buttons("unapprove").Visible = True
                    mnuApprove.Enabled = False
                    mnuUnapprove.Enabled = True
                ElseIf mStatus = "6" Then
                    .Buttons("approve").Enabled = False
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").Enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.Enabled = True
                    mnuUnapprove.Enabled = False
                Else
                    .Buttons("approve").Enabled = False
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").Enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.Enabled = True
                    mnuUnapprove.Enabled = False
                End If
        End Select
    End If
End With
End Sub

Private Sub processSampleID()
Dim arrSample() As String
If InStr(1, ySampleDetails, "|") > 0 Then
    arrSampleDetails = Split(ySampleDetails, "|")
    arrSampleDetails2 = Split(ySampleDetails, "|")
    SampleCount = UBound(arrSampleDetails) + 1
Else
    If InStr(1, ySampleDetails, "^") > 0 Then
        arrSample = Split(ySampleDetails, "^")
        SampleCount = 1
    End If
End If
End Sub

Private Sub SetPatientDetails()
Dim rstTemp As ADODB.Recordset
Dim tempSID As String
Dim tempStatus As String
Dim tempSample() As String
If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        tempSample = Split(ySampleDetails, "^")
        tempSID = tempSample(0) & ""
        tempStatus = tempSample(1) & ""
        ySpecimen = tempSample(2) & ""
        ySampleID = tempSample(3) & ""
    End If
ElseIf SampleCount > 1 Then
    If CurrentCount >= 0 And CurrentCount <= SampleCount - 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
            tempSID = tempSample(0) & ""
            tempStatus = tempSample(1) & ""
            ySpecimen = tempSample(2) & ""
            ySampleID = tempSample(3) & ""
        Else
            tempSample = Split(arrSampleDetails2(CurrentCount), "^")
            tempSID = tempSample(0) & ""
            tempStatus = tempSample(1) & ""
            ySpecimen = tempSample(2) & ""
            ySampleID = tempSample(3) & ""
        End If
    Else
        If CurrentCount > SampleCount - 1 Then
            CurrentCount = SampleCount - 1
        End If
    End If
End If

Set rstTemp = myConnection.Execute("sp_RequestDemo_Select2 '" & tempSID & "','" & ySpecimen & "','" & ySectionID & "','" & ySampleID & "'")
If rstTemp.RecordCount > 0 Then
    With msfgPatientInfo
        .TextMatrix(0, 1) = rstTemp.Fields("PID").Value & ""
        .TextMatrix(1, 1) = rstTemp.Fields("RequestId").Value & ""
        .TextMatrix(2, 1) = rstTemp.Fields("RVSampleID").Value & ""
        .TextMatrix(3, 1) = rstTemp.Fields("PLNAME").Value & ""
        .TextMatrix(4, 1) = rstTemp.Fields("PFNAME").Value & ""
        .TextMatrix(5, 1) = rstTemp.Fields("PMNAME").Value & ""
        .TextMatrix(6, 1) = rstTemp.Fields("PGENDER").Value & ""
        .TextMatrix(7, 1) = rstTemp.Fields("PDOB").Value & ""
        .TextMatrix(8, 1) = rstTemp.Fields("REQUESTAGE").Value & ""
        .TextMatrix(9, 1) = rstTemp.Fields("PCIVILSTATUS").Value & ""
        .TextMatrix(10, 1) = rstTemp.Fields("PPHICID").Value & ""
        .TextMatrix(11, 1) = rstTemp.Fields("PADDRESS1").Value & ""
        .TextMatrix(12, 1) = rstTemp.Fields("PADDRESS2").Value & ""
        .TextMatrix(13, 1) = rstTemp.Fields("PEMAIL").Value & ""
        .TextMatrix(14, 1) = rstTemp.Fields("PPHONE").Value & ""
        
        .TextMatrix(15, 1) = rstTemp.Fields("REQUESTROOM").Value & ""
        .TextMatrix(16, 1) = rstTemp.Fields("REQUESTWARD").Value & ""
        .TextMatrix(17, 1) = rstTemp.Fields("REQUESTPTYPE").Value & ""
        .TextMatrix(18, 1) = rstTemp.Fields("REQUESTPRIORITY").Value & ""
        .TextMatrix(19, 1) = rstTemp.Fields("REQUESTDATE").Value & ""
        .TextMatrix(20, 1) = CodeLookUp("PHYSICIAN", rstTemp.Fields("REQUESTPHYSICIANID").Value & "")
        .TextMatrix(21, 1) = CodeLookUp("USER", rstTemp.Fields("REQUESTBY").Value & "")
        
        .TextMatrix(22, 1) = rstTemp.Fields("RESERVE1").Value & ""
        .TextMatrix(23, 1) = rstTemp.Fields("RESERVE2").Value & ""
        .TextMatrix(24, 1) = rstTemp.Fields("RESERVE3").Value & ""
        .TextMatrix(25, 1) = rstTemp.Fields("RESERVE4").Value & ""
        .TextMatrix(26, 1) = rstTemp.Fields("RESERVE5").Value & ""
        Select Case tempStatus
            Case "", "0", "1", "2", "3"
                .TextMatrix(27, 1) = CboPathologistDefault
            Case "4", "5", "6"
                .TextMatrix(27, 1) = rstTemp.Fields("PATHOLOGIST").Value & ""
        End Select
        txtRemarks.Text = rstTemp.Fields("Remarks").Value & ""
    End With
End If
setNavigation
setCommands tempStatus
setRights tempStatus
setExamEntry
setGridItems
Select Case tempStatus
    Case "", "0", "1", "2"
        If Val(GetSetting("HostForms_SA", "Settings", "DetectNV", "0")) = 1 Then
            If Len(Trim(msfgPatientInfo.TextMatrix(6, 1))) > 0 Then
                msfgPatientInfo.TextMatrix(28, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                setNValuesNew msfgPatientInfo.TextMatrix(28, 1)
                Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & InstrumentID & "' and ClassID ='" & msfgPatientInfo.TextMatrix(28, 1) & "'")
            End If
        Else
            msfgPatientInfo.TextMatrix(28, 1) = GetSetting("Lab-I", "Settings", "ClassID", "")
        End If
    Case "3"
        If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then setAutoInstResult yClassForms.showInstrumentResults(msfgPatientInfo.TextMatrix(2, 1), msfgPatientInfo.TextMatrix(1, 1), ySpecimen, InstrumentResultsUsed, False)
        If Val(GetSetting("HostForms_SA", "Settings", "DetectNV", "0")) = 1 Then
            If Len(Trim(msfgPatientInfo.TextMatrix(6, 1))) > 0 Then
                msfgPatientInfo.TextMatrix(28, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1))
                msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & InstrumentID & "' and ClassID ='" & msfgPatientInfo.TextMatrix(28, 1) & "'")
                setNValuesNew msfgPatientInfo.TextMatrix(28, 1)
            End If
        Else
            msfgPatientInfo.TextMatrix(28, 1) = GetSetting("Lab-I", "Settings", "ClassID", "")
        End If
        lblDiff.Caption = getTotalDiff
    Case "4", "5", "6"
        SetSavedResults
        lblDiff.Caption = getTotalDiff
        msfgPatientInfo.TextMatrix(27, 1) = rstTemp.Fields("PATHOLOGIST").Value & ""
        msfgPatientInfo.TextMatrix(28, 1) = rstTemp.Fields("NormalRange").Value & ""
        Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & InstrumentID & "' and ClassID ='" & msfgPatientInfo.TextMatrix(28, 1) & "'")
        If (tempStatus = "6" Or tempStatus = "4") And Val(GetSetting("HostForms_SA", "Settings", "DetectNV", "0")) = 1 Then
            If Len(Trim(msfgPatientInfo.TextMatrix(28, 1))) > 0 Then
                msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(28, 1), "3")
                setNValuesNew msfgPatientInfo.TextMatrix(28, 1)
            Else
                If Len(Trim(GetSetting("Lab-I", "Settings", "ClassID", ""))) > 0 Then
                    msfgPatientInfo.TextMatrix(28, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                    msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                Else
                    msfgPatientInfo.TextMatrix(28, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                    msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                End If
            End If
        Else
            If Len(Trim(msfgPatientInfo.TextMatrix(28, 1))) > 0 Then
                msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(28, 1), "3")
            Else
                msfgPatientInfo.TextMatrix(28, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                msfgPatientInfo.TextMatrix(29, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
            End If
        End If
End Select
If msfgResult.Visible Then
    If Trim(tempStatus) = "0" Or Trim(tempStatus) = "5" Then
        txtEntry.Visible = False
    Else
        If msfgResult.Rows > 1 Then
            msfgResult.Row = 1
            msfgResult.Col = 3
            txtEntry.Visible = True
            If txtEntry.Visible Then msfgResult_EnterCell
        End If
    End If
Else
    txtEntry.Visible = msfgResult.Visible
End If
If IsRequestLocked(tempSID, ySpecimen, tempStatus) Then
    setCommands "LOCKED"
    ShowLockInfo
Else
    picLock.Visible = False
    ShowLockInfo False
End If
End Sub

Private Sub setGridItems()
Dim ctr As Integer
Dim countVis As Integer
With msfgPatientInfo
    .BackColorFixed = msfgResult.BackColorFixed
    .ForeColorFixed = msfgResult.ForeColorFixed
    .BackColorBkg = Me.BackColor
    .Rows = 30
    '.Rows = CInt(Me.ScaleHeight / 315) - 2
    .Height = 315 * 28
    countVis = .Rows
    .TextMatrix(0, 0) = FindSetting("DEMO", "PID", "PATIENT ID")
    .TextMatrix(1, 0) = FindSetting("REQ", "ID", "ID")
    .RowHeight(1) = IIf(Val(FindSetting("REQ", "VIS_ID", "0")) = 0, 0, 315)
    .TextMatrix(2, 0) = "SAMPLE ID"
    .TextMatrix(3, 0) = FindSetting("DEMO", "LASTNAME", "LAST NAME")
    .TextMatrix(4, 0) = FindSetting("DEMO", "NAME", "FIRST NAME")
    .TextMatrix(5, 0) = FindSetting("DEMO", "MIDDLENAME", "MIDDLE NAME")
    .TextMatrix(6, 0) = FindSetting("DEMO", "GENDER", "GENDER")
    .RowHeight(6) = IIf(Val(FindSetting("DEMO", "ENA_GENDER", "0")) = 0, 0, 315)
    .TextMatrix(7, 0) = FindSetting("DEMO", "DATEOFBIRTH", "DATE OF BIRTH")
    .RowHeight(7) = IIf(Val(FindSetting("DEMO", "ENA_DOB", "0")) = 0, 0, 315)
    .TextMatrix(8, 0) = FindSetting("REQ", "AGE", "AGE")
    .RowHeight(8) = IIf(Val(FindSetting("REQ", "VIS_AGE", "0")) = 0, 0, 315)
    .TextMatrix(9, 0) = FindSetting("DEMO", "CIVILSTATUS", "CIVIL STATUS")
    .TextMatrix(10, 0) = FindSetting("DEMO", "PHILHEALTHID", "PHIC #")

    .TextMatrix(11, 0) = FindSetting("DEMO", "ADDRESS", "ADDRESS")
    .RowHeight(11) = IIf(Val(FindSetting("DEMO", "ENA_ADDRESS", "0")) = 0, 0, 315)
    .TextMatrix(12, 0) = FindSetting("DEMO", "ADDRESS2", "")
    .RowHeight(12) = IIf(Val(FindSetting("DEMO", "ENA_ADDRESS2", "0")) = 0, 0, 315)
    .TextMatrix(13, 0) = FindSetting("DEMO", "EMAIL", "E-MAIL")
    .RowHeight(13) = IIf(Val(FindSetting("DEMO", "ENA_EMAIL", "0")) = 0, 0, 315)
    .TextMatrix(14, 0) = FindSetting("DEMO", "PHONE", "PHONE#")
    .RowHeight(14) = IIf(Val(FindSetting("DEMO", "ENA_PHONE", "0")) = 0, 0, 315)
    
    .TextMatrix(15, 0) = FindSetting("REQ", "ROOM", "ROOM")
    .RowHeight(15) = IIf(Val(FindSetting("REQ", "VIS_ROOM", "0")) = 0, 0, 315)
    .TextMatrix(16, 0) = FindSetting("REQ", "WARD", "WARD")
    .RowHeight(16) = IIf(Val(FindSetting("REQ", "VIS_WARD", "0")) = 0, 0, 315)
    .TextMatrix(17, 0) = FindSetting("REQ", "PTYPE", "TYPE")
    .RowHeight(17) = IIf(Val(FindSetting("REQ", "VIS_PTYPE", "0")) = 0, 0, 315)
    .TextMatrix(18, 0) = FindSetting("REQ", "PRIORITY", "PRIORITY")
    .RowHeight(18) = IIf(Val(FindSetting("REQ", "VIS_PRIORITY", "0")) = 0, 0, 315)
    .TextMatrix(19, 0) = FindSetting("REQ", "DATE", "DATE")
    .RowHeight(19) = IIf(Val(FindSetting("REQ", "VIS_DATE", "0")) = 0, 0, 315)
    .TextMatrix(20, 0) = FindSetting("REQ", "PHYSICIANID", "PHYSICIAN")
    .RowHeight(20) = IIf(Val(FindSetting("REQ", "VIS_PHYSICIANID", "0")) = 0, 0, 315)
    .TextMatrix(21, 0) = FindSetting("REQ", "BY", "REQUESTED BY")
    .RowHeight(21) = IIf(Val(FindSetting("REQ", "VIS_BY", "0")) = 0, 0, 315)
    
    .TextMatrix(22, 0) = FindSetting("REQ", "RESERVE1", "RESERVE")
    .RowHeight(22) = IIf(Val(FindSetting("REQ", "VIS_RESERVE1", "0")) = 0, 0, 315)
    .TextMatrix(23, 0) = FindSetting("REQ", "RESERVE2", "RESERVE")
    .RowHeight(23) = IIf(Val(FindSetting("REQ", "VIS_RESERVE2", "0")) = 0, 0, 315)
    .TextMatrix(24, 0) = FindSetting("REQ", "RESERVE3", "RESERVE")
    .RowHeight(24) = IIf(Val(FindSetting("REQ", "VIS_RESERVE3", "0")) = 0, 0, 315)
    .TextMatrix(25, 0) = FindSetting("REQ", "RESERVE4", "RESERVE")
    .RowHeight(25) = IIf(Val(FindSetting("REQ", "VIS_RESERVE4", "0")) = 0, 0, 315)
    .TextMatrix(26, 0) = FindSetting("REQ", "RESERVE5", "RESERVE")
    .RowHeight(26) = IIf(Val(FindSetting("REQ", "VIS_RESERVE5", "0")) = 0, 0, 315)
    .TextMatrix(27, 0) = "PATHOLOGIST"
    .TextMatrix(28, 0) = "CLASS ID"
    .RowHeight(28) = 0
    .TextMatrix(29, 0) = "NORMAL VALUES"
    .ColWidth(0) = .Width * 0.4 - 100
    .ColWidth(1) = (.Width * 0.6) - 200
    For ctr = 0 To .Rows - 1
        .Col = 0
        .Row = ctr
        If .Row = 27 Or .Row = 28 Or .Row = 29 Then
            .CellBackColor = lblRemarks.BackColor
            .CellForeColor = lblRemarks.ForeColor
        Else
            .CellBackColor = msfgResult.BackColorFixed
            .CellForeColor = msfgResult.ForeColorFixed
        End If
        If .RowHeight(ctr) = 0 Then countVis = countVis - 1 Else .RowHeight(ctr) = 315
    Next ctr
    .ColAlignment(1) = 1
    countVis = .Rows - countVis
    .Rows = .Rows + countVis
    For ctr = .Rows - countVis To .Rows - 1
        .RowHeight(ctr) = 315
        .Col = 0
        .Row = ctr
        .CellBackColor = msfgResult.BackColorFixed
        .CellForeColor = msfgResult.ForeColorFixed
    Next ctr
End With
End Sub

Public Property Let wUSERID(ByVal vNewValue As String)
    yUserID = vNewValue
End Property

Public Property Let wUSERNAME(ByVal vNewValue As String)
    yUserName = vNewValue
End Property

Public Property Let wUSERRIGHTS(ByVal vNewValue As String)
    yUserRights = vNewValue
End Property

Public Property Let wSAMPLEDETAILS(ByVal vNewValue As String)
    ySampleDetails = vNewValue
End Property

Private Sub hideBlankInstrumentResults()
Dim ctr As Integer
Dim myrow As Integer
With msfgResult
    myrow = .Row
    For ctr = 1 To .Rows - 1
        If ctr <> myrow Then
            If Len(Trim(.TextMatrix(ctr, 3))) = 0 Then
                If .RowHeight(ctr) = 0 Then
                    .RowHeight(ctr) = 315
                    .Row = 1
                Else
                    .RowHeight(ctr) = 0
                End If
            End If
        End If
    Next ctr
End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    RemoveRequestLock
    setGBLValues
End Sub

Private Sub setGBLValues()
Dim tempStr As String
Dim ctr As Integer
If SampleCount = 1 Then
    tempStr = ySampleDetails
Else
    RefreshAllSample
    For ctr = 0 To SampleCount - 1
        If InStr(1, arrSampleDetails(ctr), "^") > 0 Then
            If ctr = 0 Then
                tempStr = arrSampleDetails(ctr)
            Else
                tempStr = tempStr & "|" & arrSampleDetails(ctr)
            End If
        Else
            If ctr = 0 Then
                tempStr = arrSampleDetails2(ctr)
            Else
                tempStr = tempStr & "|" & arrSampleDetails2(ctr)
            End If
        End If
    Next ctr
End If
GblSampleDetails = tempStr
End Sub

Private Sub lblDiff_Change()
If validateDiff Then
    lblTextDiff.BackStyle = 1
    lblTextDiff.BorderStyle = 1
    lblTextDiff.BackColor = &H80000005
    lblTextDiff.ForeColor = &H0&
Else
    lblTextDiff.BackStyle = 1
    lblTextDiff.BorderStyle = 1
    lblTextDiff.BackColor = &HC0&
    lblTextDiff.ForeColor = &HFFFFFF
End If
End Sub

Private Sub mnuApprove_Click()
Dim tempStr As String
Dim myArray() As String
Dim ctr As Integer
    If SaveResultItems(False, True, True) Then
        If ShowPrintCopy Then
            tempStr = yClassForms.showPrintCopies
            myArray = Split(tempStr, "|")
            If Val(myArray(0)) > 0 Then
                For ctr = 1 To Val(myArray(0))
                    If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
                        ShowReportViewer False, "Result Print Preview", True, msfgPatientInfo.TextMatrix(2, 1)
                    End If
                Next ctr
            End If
        Else
            If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
                ShowReportViewer False, "Result Print Preview", True, msfgPatientInfo.TextMatrix(2, 1)
            End If
        End If
        myConnection.Execute "sp_RequestLog_Update 'PRINT','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & yUserID & "'"
    End If
    RefreshSample
    If SampleCount = 1 Then
        If Val(GetSetting("HostForms_SA", "Settings", "ByPassDiff", "0")) = 0 Then
            If validateDiff Then AutoUnload = True
        Else
            AutoUnload = True
        End If
    ElseIf SampleCount > 1 Then
        If tbrCommands.Buttons("last").Enabled = True Then
            CurrentCount = CurrentCount + 1
'            SetPatientDetails
        Else
            If Val(GetSetting("HostForms_SA", "Settings", "ByPassDiff", "0")) = 0 Then
                If validateDiff Then AutoUnload = True
            Else
                AutoUnload = True
            End If
        End If
    End If
    'SetPatientDetails
    If AutoUnload Then Unload Me
End Sub

Private Sub mnuCheckIn_Click()
    HostRE.CheckInSample msfgPatientInfo.TextMatrix(1, 1), ySectionID, ySpecimen, yUserID
    RefreshSample
    SetPatientDetails
End Sub

Private Sub mnuClose_Click()
RefreshSample
AutoUnload = True
If AutoUnload Then Unload Me
End Sub

Private Sub mnuInstrumentResult_Click()
    If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then setAutoInstResult yClassForms.showInstrumentResults(msfgPatientInfo.TextMatrix(2, 1), msfgPatientInfo.TextMatrix(1, 1), ySpecimen, InstrumentResultsUsed)
End Sub

Private Sub mnuPreview_Click()
    mnuSavePreview_Click
'    Me.MousePointer = 11
'    If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
'        ShowReportViewer False, "Result Print Preview", False, msfgPatientInfo.TextMatrix(2, 1)
'    End If
'    Me.MousePointer = 0
End Sub

Private Sub mnuPrint_Click()
Dim tempStr As String
Dim myArray() As String
Dim ctr As Integer
    Me.MousePointer = 11
    If ShowPrintCopy Then
        tempStr = yClassForms.showPrintCopies
        myArray = Split(tempStr, "|")
        If Val(myArray(0)) > 0 Then
            For ctr = 1 To Val(myArray(0))
                If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
                    ShowReportViewer False, "Result Print Preview", True, msfgPatientInfo.TextMatrix(2, 1)
                End If
            Next ctr
        End If
    Else
        If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
            ShowReportViewer False, "Result Print Preview", True, msfgPatientInfo.TextMatrix(2, 1)
        End If
    End If
    Me.MousePointer = 0
End Sub

Private Sub mnuPrintLabel_Click()
    HostRE.PrintBarCode msfgPatientInfo.TextMatrix(2, 1)
End Sub

Private Sub mnuSave_Click()
Dim tempSample() As String
    If SampleCount = 1 Then
        If InStr(1, ySampleDetails, "^") > 0 Then
            tempSample = Split(ySampleDetails, "^")
        End If
    ElseIf SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
        Else
            tempSample = Split(arrSampleDetails2(CurrentCount), "^")
        End If
    End If
    If tempSample(1) = "6" Then
        SaveResultItems True, False, False, "6"
    Else
        SaveResultItems True
    End If
    RefreshSample
    If SampleCount = 1 Then
        If hasResultValues Then AutoUnload = True Else AutoUnload = False
    ElseIf SampleCount > 1 Then
        If tbrCommands.Buttons("last").Enabled = True Then
            CurrentCount = CurrentCount + 1
            SetPatientDetails
        Else
            If hasResultValues Then AutoUnload = True Else AutoUnload = False
        End If
    End If
If AutoUnload Then Unload Me
End Sub

Private Sub mnuSavePreview_Click()
Dim tempSample() As String
Dim mSaved As Boolean
mSaved = False
    If SampleCount = 1 Then
        If InStr(1, ySampleDetails, "^") > 0 Then
            tempSample = Split(ySampleDetails, "^")
        End If
    ElseIf SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
        Else
            tempSample = Split(arrSampleDetails2(CurrentCount), "^")
        End If
    End If
    If tempSample(1) = "6" Then
        mSaved = SaveResultItems(True, False, False, "6")
    ElseIf tempSample(1) = "5" Then
        Me.MousePointer = 11
        If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
            ShowReportViewer False, "Result Print Preview", False, msfgPatientInfo.TextMatrix(2, 1)
        End If
        Me.MousePointer = 0
        mSaved = False
    Else
        mSaved = SaveResultItems(True)
    End If
    If mSaved Then
        Me.MousePointer = 11
        If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & GetSetting("HostForms_SA", "Settings", "ReportForm", ""), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
            ShowReportViewer False, "Result Print Preview", False, msfgPatientInfo.TextMatrix(2, 1), , , False
        End If
        Me.MousePointer = 0
    End If
    RefreshSample
    If SampleCount = 1 Then
        If hasResultValues Then AutoUnload = True Else AutoUnload = False
    ElseIf SampleCount > 1 Then
        If tbrCommands.Buttons("last").Enabled = True Then
'            CurrentCount = CurrentCount + 1
'            SetPatientDetails
        Else
            If hasResultValues Then AutoUnload = True Else AutoUnload = False
        End If
    End If
End Sub

Private Sub mnuUnapprove_Click()
    UnApprove
    RefreshSample
    Set rstSettings = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    Set rstSetReq = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    SetPatientDetails
End Sub

Private Sub msfgPatientInfo_Click()
If OpenResult Then
    With msfgPatientInfo
        Select Case .TextMatrix(.Row, 0)
            Case "PATHOLOGIST"
                cboNormalValues.Visible = False
                cboPathologist.Visible = True
                cboPathologist.ListIndex = findCboIndex(cboPathologist, .TextMatrix(.Row, 1))
                .Col = 1
                cboPathologist.Top = .CellTop + .Top
                cboPathologist.Left = .CellLeft + .Left
                cboPathologist.Width = .CellWidth
            Case "NORMAL VALUES"
                cboPathologist.Visible = False
                cboNormalValues.Visible = True
                cboNormalValues.ListIndex = findCboIndex(cboNormalValues, .TextMatrix(.Row, 1))
                .Col = 1
                cboNormalValues.Top = .CellTop + .Top
                cboNormalValues.Left = .CellLeft + .Left
                cboNormalValues.Width = .CellWidth
            Case ""
            Case Else
                cboPathologist.Visible = False
                cboNormalValues.Visible = False
        End Select
    End With
End If
End Sub

Private Sub msfgPatientInfo_DblClick()
With msfgPatientInfo
    If .Row = 2 Then
        .Col = 1
        txtSampleID.Visible = True
        txtSampleID.SetFocus
        txtSampleID.Text = .TextMatrix(2, 1)
        txtSampleID.Width = .CellWidth
        txtSampleID.Height = .CellHeight
        txtSampleID.Top = .CellTop + .Top
        txtSampleID.Left = .CellLeft + .Left
    Else
        txtSampleID.Visible = False
    End If
End With
End Sub

Private Sub msfgResult_Click()
With msfgResult
    CurrRow = .Row
    If Not OpenResult Then
        txtEntry.Visible = False
'    ElseIf tbrCommands.Buttons("approve").Enabled Or tbrCommands.Buttons("unapprove").Enabled Then
'        txtEntry.Visible = False
    Else
'        If .MouseRow = 0 And .MouseCol = 0 Then
'            hideBlankInstrumentResults
'        End If
'        .Visible = False
        If Val(GetSetting("HostForms_SA", "Settings", "HighLightRow", "0")) = 1 Then
            If CurrRow <> PrevRow Then
                HighLightRow PrevRow, False
                HighLightRow CurrRow, True
                PrevRow = CurrRow
            End If
        End If
        If .TextMatrix(.Row, 22) = "NV" Or Len(Trim(.TextMatrix(.Row, 22))) = 0 Then
            .Col = 3
            If .RowHeight(.Row) <= 0 Then txtEntry.Visible = False Else txtEntry.Visible = True
            cmdStringValue.Visible = False
            cboResult.Visible = False
            If txtEntry.Visible Then
                txtEntry.SetFocus
                txtEntry.Text = .TextMatrix(.Row, 3)
                txtEntry.Width = .CellWidth
                txtEntry.Height = .CellHeight
                txtEntry.Top = .CellTop + .Top
                txtEntry.Left = .CellLeft + .Left
            End If
            If Len(Trim(.TextMatrix(.Row, 19))) = 0 Then
                txtEntry.Locked = False
                txtEntry.BackColor = &HC0E0FF
            Else
                txtEntry.Locked = True
                txtEntry.BackColor = &H80000005
            End If
        ElseIf .TextMatrix(.Row, 22) = "SV" Then
            .Col = 3
            txtEntry.Visible = False
            cmdStringValue.Visible = True
            cboResult.Visible = False
            cmdStringValue.SetFocus
            cmdStringValue.Width = .CellWidth
            cmdStringValue.Height = .CellHeight
            cmdStringValue.Top = .CellTop + .Top
            cmdStringValue.Left = .CellLeft + .Left
        ElseIf .TextMatrix(.Row, 22) = "MV" Then
            .Col = 3
            txtEntry.Visible = False
            cmdStringValue.Visible = False
            cboResult.Visible = True
            cboResult.Width = .CellWidth
            cboResult.Top = .CellTop + .Top
            cboResult.Left = .CellLeft + .Left
            FillCBOResult .TextMatrix(.Row, 23)
            cboResult.ListIndex = findCboIndex(cboResult, .TextMatrix(.Row, .Col))
            cboResult.SetFocus
        End If
'        .Visible = True
    End If
End With
End Sub

Private Sub msfgResult_EnterCell()
    msfgResult_Click
    If fraPrevious.Visible Then OpenPrevious True
End Sub

Private Sub msfgResult_GotFocus()
    msfgResult_Click
End Sub

Private Sub msfgResult_Scroll()
With msfgResult
        If .RowIsVisible(.Row) Then
            If Val(GetSetting("HostForms_SA", "Settings", "Remarks", "1")) = 1 Then
                If .Row - .TopRow = 13 Then
                    txtEntry.Visible = False
                    cmdStringValue.Visible = False
                    cboResult.Visible = False
                Else
                    msfgResult_Click
                End If
            Else
                If .Row - .TopRow = 15 Then
                    txtEntry.Visible = False
                    cmdStringValue.Visible = False
                    cboResult.Visible = False
                Else
                    msfgResult_Click
                End If
            End If
        Else
            txtEntry.Visible = False
            cmdStringValue.Visible = False
            cboResult.Visible = False
        End If
'lblRemarks.Caption = .Row & " / " & .TopRow
End With
End Sub

Private Sub tbrCommands_ButtonClick(ByVal Button As MSComctlLib.Button)
'DoEvents
Me.MousePointer = 11
AutoUnload = False
Select Case Button.Key
    Case "checkin"
        mnuCheckIn_Click
    Case "barcode"
        mnuPrintLabel_Click
    Case "save"
        mnuSave_Click
    Case "approve"
        mnuApprove_Click
    Case "print"
        mnuPrint_Click
    Case "preview"
        mnuSavePreview_Click
    Case "unapprove"
        mnuUnapprove_Click
    Case "autoresult"
        mnuInstrumentResult_Click
    Case "close"
        mnuClose_Click
    Case "first"
        RemoveRequestLock
        CurrentCount = 0
        processSampleID
        SetPatientDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
    Case "previous"
        RemoveRequestLock
        CurrentCount = CurrentCount - 1
        processSampleID
        SetPatientDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
    Case "next"
        RemoveRequestLock
        CurrentCount = CurrentCount + 1
        processSampleID
        SetPatientDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
    Case "last"
        RemoveRequestLock
        CurrentCount = SampleCount - 1
        processSampleID
        SetPatientDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
End Select
Me.MousePointer = 0
End Sub

Private Sub setNavigation()
Me.Caption = "Result Entry and Verification - [" & CurrentCount + 1 & " of " & SampleCount & "]"
If SampleCount = 1 Then
    tbrCommands.Buttons("first").Enabled = False
    tbrCommands.Buttons("previous").Enabled = False
    tbrCommands.Buttons("next").Enabled = False
    tbrCommands.Buttons("last").Enabled = False
    tbrCommands.Buttons("first").Visible = False
    tbrCommands.Buttons("previous").Visible = False
    tbrCommands.Buttons("next").Visible = False
    tbrCommands.Buttons("last").Visible = False
    tbrCommands.Buttons("sep01").Visible = False
    Me.Caption = "Result Entry and Verification - [1 of 1]"
ElseIf CurrentCount >= SampleCount - 1 Then
    CurrentCount = SampleCount - 1
    tbrCommands.Buttons("first").Enabled = True
    tbrCommands.Buttons("previous").Enabled = True
    tbrCommands.Buttons("next").Enabled = False
    tbrCommands.Buttons("last").Enabled = False
ElseIf CurrentCount <= 0 Then
    CurrentCount = 0
    tbrCommands.Buttons("first").Enabled = False
    tbrCommands.Buttons("previous").Enabled = False
    tbrCommands.Buttons("next").Enabled = True
    tbrCommands.Buttons("last").Enabled = True
Else
    tbrCommands.Buttons("first").Enabled = True
    tbrCommands.Buttons("previous").Enabled = True
    tbrCommands.Buttons("next").Enabled = True
    tbrCommands.Buttons("last").Enabled = True
End If
End Sub

Private Sub setCommands(myStatus As String)
Select Case Trim(myStatus)
    Case "0"
       tbrCommands.Buttons("checkin").Enabled = True
       tbrCommands.Buttons("barcode").Enabled = False
       tbrCommands.Buttons("autoresult").Enabled = False
       tbrCommands.Buttons("save").Enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = False
       tbrCommands.Buttons("unapprove").Enabled = False
       tbrCommands.Buttons("preview").Enabled = False
       tbrCommands.Buttons("print").Enabled = False
       mnuCheckIn.Enabled = True
       mnuPrintLabel.Enabled = False
       mnuInstrumentResult.Enabled = False
       mnuSave.Enabled = False
       mnuSavePreview.Enabled = False
       mnuUnapprove.Enabled = False
       mnuPreview.Enabled = False
       mnuPrint.Enabled = False
       OpenResult = False
    Case "1"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = True
       tbrCommands.Buttons("autoresult").Enabled = False
       tbrCommands.Buttons("save").Enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = True
       tbrCommands.Buttons("preview").Enabled = True
       tbrCommands.Buttons("print").Enabled = False
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = True
       mnuInstrumentResult.Enabled = False
       mnuSave.Enabled = True
       mnuSavePreview.Enabled = True
       mnuPreview.Enabled = True
       mnuPrint.Enabled = False
       OpenResult = True
    Case "2"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = True
       tbrCommands.Buttons("autoresult").Enabled = False
       tbrCommands.Buttons("save").Enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = False
       tbrCommands.Buttons("preview").Enabled = False
       tbrCommands.Buttons("print").Enabled = False
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = True
       mnuInstrumentResult.Enabled = False
       mnuSave.Enabled = False
       mnuSavePreview.Enabled = False
       mnuPreview.Enabled = False
       mnuPrint.Enabled = False
       OpenResult = False
    Case "3"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = True
       tbrCommands.Buttons("autoresult").Enabled = True
       tbrCommands.Buttons("save").Enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = True
       tbrCommands.Buttons("preview").Enabled = True
       tbrCommands.Buttons("print").Enabled = False
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = True
       mnuInstrumentResult.Enabled = True
       mnuSave.Enabled = True
       mnuSavePreview.Enabled = True
       mnuPreview.Enabled = True
       mnuPrint.Enabled = False
       OpenResult = True
    Case "4"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = True
       tbrCommands.Buttons("autoresult").Enabled = hasInstrumentResult
       tbrCommands.Buttons("save").Enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = True
       tbrCommands.Buttons("preview").Enabled = True
       tbrCommands.Buttons("print").Enabled = False
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = True
       mnuInstrumentResult.Enabled = hasInstrumentResult
       mnuSave.Enabled = True
       mnuSavePreview.Enabled = True
       mnuPreview.Enabled = True
       mnuPrint.Enabled = False
       OpenResult = True
    Case "5"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = False
       tbrCommands.Buttons("autoresult").Enabled = False
       tbrCommands.Buttons("save").Enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = False
       tbrCommands.Buttons("preview").Enabled = True
       tbrCommands.Buttons("print").Enabled = True
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = False
       mnuInstrumentResult.Enabled = False
       mnuSave.Enabled = False
       mnuSavePreview.Enabled = False
       mnuPreview.Enabled = True
       mnuPrint.Enabled = True
       OpenResult = False
    Case "6"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = True
       tbrCommands.Buttons("autoresult").Enabled = hasInstrumentResult
       tbrCommands.Buttons("save").Enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = False
       tbrCommands.Buttons("preview").Enabled = True
       tbrCommands.Buttons("print").Enabled = False
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = True
       mnuInstrumentResult.Enabled = hasInstrumentResult
       mnuSave.Enabled = False
       mnuSavePreview.Enabled = False
       mnuPreview.Enabled = True
       mnuPrint.Enabled = False
       OpenResult = True
    Case "LOCKED"
       tbrCommands.Buttons("checkin").Enabled = False
       tbrCommands.Buttons("barcode").Enabled = False
       tbrCommands.Buttons("autoresult").Enabled = False
       tbrCommands.Buttons("save").Enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").Enabled = False
       tbrCommands.Buttons("preview").Enabled = False
       tbrCommands.Buttons("print").Enabled = False
       tbrCommands.Buttons("unapprove").Enabled = False
       tbrCommands.Buttons("approve").Enabled = False
       mnuCheckIn.Enabled = False
       mnuPrintLabel.Enabled = False
       mnuInstrumentResult.Enabled = False
       mnuSave.Enabled = False
       mnuSavePreview.Enabled = False
       mnuUnapprove.Enabled = False
       mnuPreview.Enabled = False
       mnuPrint.Enabled = False
       OpenResult = False
End Select
End Sub

Private Sub setExamEntry()
Dim rstTemp As ADODB.Recordset
    If InStr(1, ySampleDetails, "^") Then
        arrSampleDetails = Split(ySampleDetails, "^")
    End If
    If UBound(arrSampleDetails) > 0 Then
        Set rstTemp = myConnection.Execute("sp_DisplayResultEntry '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & InstrumentID & "','" & arrSampleDetails(2) & "'")
    Else
        Set rstTemp = myConnection.Execute("sp_DisplayResultEntry '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & InstrumentID & "'")
    End If
    If rstTemp.RecordCount > 0 Then
        Set msfgResult.DataSource = rstTemp
        msfgResult.Visible = True
        SetGrid
'        SetSavedResults
'        lblDiff.Caption = getTotalDiff
    Else
        msfgResult.Visible = False
    End If
'    If Val(GetSetting("HostForms_SA", "Settings", "DetectNV", "0")) = 1 Then
'        If Len(Trim(msfgPatientInfo.TextMatrix(6, 1))) > 0 Then
'            txtClassID.Text = getNVclass(msfgPatientInfo.TextMatrix(6, 1))
'        End If
'    Else
'        txtClassID.Text = GetSetting("Lab-I", "Settings", "ClassID", "")
'    End If
'    If Len(Trim(txtClassID.Text)) > 0 Then txtClassID_KeyDown vbKeyReturn, 0
End Sub

Private Sub SetGrid()
Dim mShowSI As String
Dim ctr As Integer
mShowSI = Val(GetSetting("HostForms_SA", "Settings", "ShowSI", "1"))
With msfgResult
    .Height = Me.ScaleHeight - tbrCommands.Height - lblRemarks.Height - txtRemarks.Height
    .Height = (315 * FindVisibleRows(msfgResult, 24)) + .RowHeight(0)
    .Width = (Me.ScaleWidth - msfgPatientInfo.Width) - 100
    Select Case SectionCode
        Case "CHEM", "PLMO", "PULMO"
            If mShowSI = "1" Then
                .ColWidth(0) = .Width * 0.03 - (3 * 3) 'Fixed
                .ColWidth(1) = .Width * 0.15 - (15 * 3) 'ExamName
                .ColWidth(2) = .Width * 0.15 - (15 * 3) 'Original Result
                .ColWidth(3) = .Width * 0.15 - (15 * 3) 'Edited Result
                .ColWidth(4) = .Width * 0.15 - (15 * 3)  'Normal Values
                .ColWidth(5) = .Width * 0.07 - (7 * 3)  'Status
                .ColWidth(15) = .Width * 0.14 - (14 * 3)
                .ColWidth(16) = .Width * 0.14 - (14 * 3)
                .ColWidth(17) = 0   'DilutionSI
                .ColWidth(18) = 0   'Additional Profile
                .ColWidth(19) = 0 'Formula
                .ColWidth(20) = 0 'High - Low Flags
                .ColWidth(21) = 0   'Exam Notes
                .ColWidth(22) = 0   'Exam Type
                .ColWidth(23) = 0   'Exam Type Values
                .ColWidth(24) = 0
            Else
                .ColWidth(0) = .Width * 0.05 - (30 * 3)
                .ColWidth(1) = .Width * 0.25 - (30 * 3)
                .ColWidth(2) = .Width * 0.15 - (20 * 3)
                .ColWidth(3) = .Width * 0.15 - (10 * 3)
                .ColWidth(4) = .Width * 0.2 - (10 * 3)
                .ColWidth(5) = .Width * 0.2 - (10 * 3)
                .ColWidth(15) = 0
                .ColWidth(16) = 0
                .ColWidth(17) = 0   'DilutionSI
                .ColWidth(18) = 0   'Additional Profile
                .ColWidth(19) = 0 'Formula
                .ColWidth(20) = 0 'High - Low Flags
                .ColWidth(21) = 0   'Exam Notes
                .ColWidth(22) = 0   'Exam Type
                .ColWidth(23) = 0   'Exam Type Values
                .ColWidth(24) = 0
            End If
            .ColWidth(6) = 0 'Instrument Exam Name
            .ColWidth(7) = 0 'Dilution
            .ColWidth(8) = 0 'Data Format
            .ColWidth(9) = 0 'Exam ID
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0
            .ColWidth(13) = 0   'FactorOP
            .ColWidth(14) = 0   'UnitSI
            .ColWidth(17) = 0   'DilutionSI
            .ColWidth(18) = 0   'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Type
            .ColWidth(23) = 0
            .ColWidth(24) = 0
        Case "HEMA", "MCRO", "MICRO"
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(8) = 0
            .ColWidth(9) = 0
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0
            .ColWidth(13) = 0 'FactorOP
            .ColWidth(14) = 0 'UnitSI
            .ColWidth(17) = 0 'DilutionSI
            .ColWidth(18) = 0 'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Type
            .ColWidth(23) = 0   'Exam Type Values
            .ColWidth(24) = 0
            If mShowSI Then
                .ColWidth(0) = .Width * 0.03 - (3 * 3) 'Fixed
                .ColWidth(1) = .Width * 0.15 - (15 * 3) 'ExamName
                .ColWidth(2) = .Width * 0.15 - (15 * 3) 'Original Result
                .ColWidth(3) = .Width * 0.15 - (15 * 3) 'Edited Result
                .ColWidth(4) = .Width * 0.15 - (15 * 3)  'Normal Values
                .ColWidth(5) = .Width * 0.07 - (7 * 3)  'Status
                .ColWidth(15) = .Width * 0.14 - (14 * 3)
                .ColWidth(16) = .Width * 0.14 - (14 * 3)
            Else
                .ColWidth(0) = .Width * 0.05 - (30 * 3)
                .ColWidth(1) = .Width * 0.25 - (30 * 3)
                .ColWidth(2) = .Width * 0.15 - (20 * 3)
                .ColWidth(3) = .Width * 0.15 - (10 * 3)
                .ColWidth(4) = .Width * 0.2 - (10 * 3)
                .ColWidth(5) = .Width * 0.2 - (10 * 3)
                .ColWidth(15) = 0 'ResultSI
                .ColWidth(16) = 0 'NVSI
            End If
        Case "IMMU"
            .ColWidth(0) = .Width * 0.05 - (30 * 3)
            .ColWidth(1) = .Width * 0.25 - (30 * 3)
            .ColWidth(2) = .Width * 0.15 - (20 * 3)
            .ColWidth(3) = .Width * 0.15 - (10 * 3)
            .ColWidth(4) = .Width * 0.2 - (10 * 3)
            .ColWidth(5) = .Width * 0.2 - (10 * 3)
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(8) = 0
            .ColWidth(9) = 0
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0
            .ColWidth(13) = 0 'FactorOP
            .ColWidth(14) = 0 'UnitSI
            .ColWidth(15) = 0 'ResultSI
            .ColWidth(16) = 0 'NVSI
            .ColWidth(17) = 0 'DilutionSI
            .ColWidth(18) = 0 'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Notes
            .ColWidth(23) = 0   'Exam Type Values
            .ColWidth(24) = 0
    End Select
    If Val(GetSetting("HostForms_SA", "Settings", "Remarks", "1")) = 1 Then
        lblRemarks.Visible = True
        txtRemarks.Visible = True
        lblRemarks.Top = .Top + .Height + 20
        txtRemarks.Top = .Top + .Height + 20 + lblRemarks.Height
        If OpenResult Then txtRemarks.Enabled = True Else txtRemarks.Enabled = False
        If .Visible Then
'            If OpenResult Then txtRemarks.Enabled = True Else txtRemarks.Enabled = False
            If Not hasDiff Then
                txtRemarks.Width = msfgResult.Width
                lblRemarks.Width = msfgResult.Width
                lblRemarks.Left = msfgResult.Left
                txtRemarks.Left = msfgResult.Left
            Else
                lblRemarks.Width = (.Width - (lblDiff.Width + lblTextDiff.Width)) - 50
                txtRemarks.Width = lblRemarks.Width
                lblRemarks.Left = 7650
                txtRemarks.Left = 7650
            End If
        Else
            lblRemarks.Visible = False
            txtRemarks.Visible = False
        End If
    Else
        lblRemarks.Visible = False
        txtRemarks.Visible = False
    End If
    lblTextDiff.Top = .Top + .Height + 20
    lblDiff.Top = .Top + .Height + 20

    For ctr = 1 To .Rows - 1
        .RowHeight(ctr) = 315
    Next ctr
    If .Visible Then
        If .Rows > 1 Then
            .Col = 3
            txtEntry.Text = .TextMatrix(.Row, 3)
            txtEntry.Width = .CellWidth
            txtEntry.Height = .CellHeight
            txtEntry.Top = .CellTop + .Top
            txtEntry.Left = .CellLeft + .Left
        End If
    End If
    If Len(Trim(lblClassName.Caption)) > 0 And .Visible Then
       .TextMatrix(0, 4) = "Normal Values - " & lblClassName.Caption
    End If
End With
End Sub

Private Function FindVisibleRows(myGrid As MSHFlexGrid, Optional mDefault As Integer = 28) As Integer
Dim ctr As Integer
With myGrid
    For ctr = 1 To .Rows - 1
        If Not .RowIsVisible(ctr) Then
            ctr = ctr - 2
            Exit For
        End If
    Next ctr
End With
If ctr > mDefault Then
    FindVisibleRows = mDefault
Else
    FindVisibleRows = mDefault
End If
End Function

Private Sub FillCBOResult(myStr As String)
Dim rstSelection As ADODB.Recordset
Set rstSelection = myConnection.Execute("Select SelValues from tbSelectionValues where SelType = '" & myStr & "' order by SelSortOrder")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    cboResult.Clear
    cboResult.AddItem ""
    Do While Not rstSelection.EOF
        cboResult.AddItem rstSelection.Fields("SelValues").Value
        rstSelection.MoveNext
    Loop
End If
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Private Sub tbrCommands_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
Select Case ButtonMenu.Key
    Case "savepreview"
        mnuSavePreview_Click
End Select
End Sub

Private Sub txtClassID_Change()
    lblClassName.Caption = ""
End Sub

Private Sub txtClassID_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    yClassForms.showSearchCode 8, txtClassID
    txtClassID.Text = yClassForms.LastsearchID
    lblClassName.Caption = yClassForms.LastSearchName
End If
End Sub

Private Sub txtEntry_Change()
With msfgResult
    .TextMatrix(.Row, .Col) = txtEntry.Text
    setComputedValue
    setSIvalues
    If Len(Trim(msfgPatientInfo.TextMatrix(28, 1))) > 0 Then setNValuesItem .Row
    lblDiff.Caption = getTotalDiff
End With
End Sub

Private Sub txtEntry_GotFocus()
    With msfgResult
        If Len(Trim(.TextMatrix(.Row, 19))) = 0 Then
            txtEntry.Locked = False
            txtEntry.BackColor = &HC0E0FF
        Else
            txtEntry.Locked = True
            txtEntry.BackColor = &H80000005
        End If
        txtEntry.Text = .TextMatrix(.Row, 3)
    End With
    highLight
    highLight_bg
End Sub

Private Sub txtEntry_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
If KeyCode = vbKeyReturn Then
        If .Row = .Rows - 1 Then
            .Row = .Row
'            keybd_event VK_TAB, 0, 0, 0
            If txtRemarks.Visible Then txtRemarks.SetFocus
            txtEntry.Visible = False
            If fraPrevious.Visible Then fraPrevious.Visible = False
            'msfgResult_EnterCell
        Else
            .Row = .Row + 1
            msfgResult_EnterCell
        End If
        highLight
End If
If KeyCode = vbKeyRight And (txtEntry.SelStart = Len(txtEntry.Text) Or txtEntry.SelLength = Len(txtEntry.Text)) And .Col <> .Cols - 1 Then
    .SetFocus
    .Col = .Col + 1
    msfgResult_EnterCell
End If
If KeyCode = vbKeyLeft And .Col <> 1 And txtEntry.SelStart = 0 Then
    .SetFocus
    .Col = .Col - 1
    msfgResult_EnterCell
End If
If KeyCode = vbKeyUp And .Row <> 1 Then
    .SetFocus
    .Row = .Row - 1
    msfgResult_EnterCell
End If
If KeyCode = vbKeyDown And .Row <> .Rows - 1 Then
    .Row = .Row + 1
    .SetFocus
    msfgResult_EnterCell
End If
If KeyCode = vbKeyF3 Then
        .TextMatrix(.Row, 0) = yClassForms.showInputBox(.TextMatrix(.Row, 1) & " - String Value", , , .TextMatrix(.Row, 0), 50, , , True)
        If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then
            .Col = 0
            .CellBackColor = .CellForeColor
        Else
            .Col = 0
            .CellBackColor = .BackColorFixed
        End If
        .Visible = False
        .Visible = True
End If
If KeyCode = vbKeyF2 Then
    If IsNumeric(.TextMatrix(.Row, 2)) Then txtEntry.Text = Val(.TextMatrix(.Row, 2) * Val(.TextMatrix(.Row, 7)))
    txtEntry.Text = Format(txtEntry.Text, IIf((Len(Trim(.TextMatrix(.Row, 8))) > 0), .TextMatrix(.Row, 8), ""))
    'If txtEntry.SelLength > 0 Then txtEntry.SelStart = 0
End If
If KeyCode = vbKeyF10 Then
    If Len(Trim(.TextMatrix(.Row, 21))) > 0 Then
        MsgBox .TextMatrix(.Row, 21), vbOKOnly, "Details"
    End If
End If
If KeyCode = vbKeyF4 Then
    hideBlankInstrumentResults
    If .RowHeight(.Row) <= 0 Then
        txtEntry.Visible = False
        If .RowIsVisible(.Row) Then
            .Row = .Rows - 1
        End If
    End If
    msfgResult_EnterCell
End If

If KeyCode = vbKeyRight Then
    OpenPrevious True
End If
If KeyCode = vbKeyLeft Then
    OpenPrevious False
End If
End With

End Sub

Private Sub OpenPrevious(Optional mOpen As Boolean = True)
Dim rstPrev As ADODB.Recordset
Dim ctr As Integer
With msfgResult
If mOpen Then
    txtExamID.Text = .TextMatrix(.Row, 9)
    Set rstPrev = myConnection.Execute("sp_PreviousResult '" & msfgPatientInfo.TextMatrix(0, 1) & "','" & .TextMatrix(.Row, 9) & "'")
    .Col = 4
    msfgPrevious.Visible = True
    fraPrevious.Visible = True
    fraPrevious.Top = .Top
    fraPrevious.Left = .CellLeft + .Left
    fraPrevious.Height = .Height
    fraPrevious.BackColor = fraBody(0).BackColor
    fraPrevious.ForeColor = lblText(0).ForeColor
    If rstPrev.RecordCount > 0 Then
        fraPrevious.Caption = "Previous Result(s) - " & Trim(.TextMatrix(.Row, 1))
        msfgPrevious.Visible = True
        Set msfgPrevious.DataSource = rstPrev
        msfgPrevious.TextMatrix(0, 0) = "Date"
        If Val(GetSetting("HostForms_SA", "Settings", "ReverseSI", "0")) = 1 Then
            msfgPrevious.TextMatrix(0, 2) = "Result(SI)"
            msfgPrevious.TextMatrix(0, 3) = "Range(SI)"
            msfgPrevious.TextMatrix(0, 4) = "Result(C)"
            msfgPrevious.TextMatrix(0, 5) = "Range(C)"
        Else
            msfgPrevious.TextMatrix(0, 2) = "Result(C)"
            msfgPrevious.TextMatrix(0, 3) = "Range(C)"
            msfgPrevious.TextMatrix(0, 4) = "Result(SI)"
            msfgPrevious.TextMatrix(0, 5) = "Range(SI)"
        End If
        msfgPrevious.TextMatrix(0, 6) = "Status"
        If Val(GetSetting("HostForms_SA", "Settings", "ShowSI", "1")) = 1 Then
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5) + .ColWidth(15) + .ColWidth(16)
            msfgPrevious.Width = fraPrevious.Width - 300
            msfgPrevious.Height = fraPrevious.Height - 850
            msfgPrevious.ColWidth(0) = msfgPrevious.Width * 0.25 - (30 * 3)
            msfgPrevious.ColWidth(1) = 0
            msfgPrevious.ColWidth(2) = msfgPrevious.Width * 0.15 - (30 * 3)
            msfgPrevious.ColWidth(3) = msfgPrevious.Width * 0.15 - (20 * 3)
            msfgPrevious.ColWidth(4) = msfgPrevious.Width * 0.15 - (20 * 3)
            msfgPrevious.ColWidth(5) = msfgPrevious.Width * 0.15 - (20 * 3)
            msfgPrevious.ColWidth(6) = msfgPrevious.Width * 0.15 - (10 * 3)
        Else
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5)
            msfgPrevious.Width = fraPrevious.Width - 300
            msfgPrevious.Height = fraPrevious.Height - 850
            msfgPrevious.ColWidth(0) = msfgPrevious.Width * 0.3 - (30 * 3)
            msfgPrevious.ColWidth(1) = 0
            msfgPrevious.ColWidth(2) = msfgPrevious.Width * 0.25 - (30 * 3)
            msfgPrevious.ColWidth(3) = msfgPrevious.Width * 0.25 - (20 * 3)
            msfgPrevious.ColWidth(4) = 0
            msfgPrevious.ColWidth(5) = 0
            msfgPrevious.ColWidth(6) = msfgPrevious.Width * 0.2 - (10 * 3)
            msfgPrevious.TextMatrix(0, 2) = "Result"
            msfgPrevious.TextMatrix(0, 3) = "Range"
        End If
    Else
        fraPrevious.Caption = "No Previous Result for " & Trim(.TextMatrix(.Row, 1))
        msfgPrevious.Visible = False
        If Val(GetSetting("HostForms_SA", "Settings", "ShowSI", "1")) = 1 Then
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5) + .ColWidth(15) + .ColWidth(16)
        Else
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5)
        End If
    End If
    cmdHidePrevious.Left = fraPrevious.Width - cmdHidePrevious.Width - 100
    cmdHidePrevious.Top = fraPrevious.Height - cmdHidePrevious.Height - 100
Else
    If fraPrevious.Visible Then
        fraPrevious.Visible = False
    End If
End If
End With
End Sub

Private Sub txtEntry_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtEntry_LostFocus()
        txtEntry.BackColor = &H80000005
End Sub

Private Sub setComputedValue()
Dim tempStr As String
Dim ctr As Integer
On Error Resume Next
With msfgResult
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 19))) > 0 Then
            tempStr = FormulaValue(.TextMatrix(ctr, 19))
            .TextMatrix(ctr, 3) = Format(tempStr, .TextMatrix(ctr, 8))
        End If
    Next ctr
End With
End Sub

Private Sub setSIvalues()
Dim ctr As Integer
On Error Resume Next
With msfgResult
For ctr = 1 To .Rows - 1
    If Len(Trim(.TextMatrix(ctr, 3))) = 0 Then
        .TextMatrix(ctr, 15) = ""
    Else
        If .TextMatrix(ctr, 13) = "/" Then
            .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) / Val(.TextMatrix(ctr, 17))
            .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), "0.00")
        ElseIf .TextMatrix(ctr, 13) = "+" Then
            .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) + Val(.TextMatrix(ctr, 17))
            .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), "0.00")
        ElseIf .TextMatrix(ctr, 13) = "-" Then
            .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) - Val(.TextMatrix(ctr, 17))
            .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), "0.00")
        Else
            .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) * Val(.TextMatrix(ctr, 17))
            .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), "0.00")
        End If
    End If
Next ctr
End With
End Sub

Private Function getTotalDiff() As String
Dim ctr As Integer
Dim tempInt As Double
'If msfgResult.Visible Then
    If hasDiff Then
        lblTextDiff.Visible = True
        lblDiff.Visible = True
        tempInt = 0
        With msfgResult
            For ctr = 1 To .Rows - 1
                If Format(.TextMatrix(ctr, 11), ">") = "TRUE" Then
                    tempInt = tempInt + Val(.TextMatrix(ctr, 3))
                End If
            Next ctr
        End With
        getTotalDiff = Format(Trim(tempInt), GetSetting("Lab-I", "Settings", "DiffCountFormat", "0"))
    Else
        lblTextDiff.Visible = False
        lblDiff.Visible = False
    End If
'End If
End Function

Private Function FormulaValue(mFormula As String) As String
Dim ctr As Integer
Dim tempFormula As String
Dim tempValue As String
Dim value1, value2 As Double
Dim getValue As Boolean
Dim valueCount As Integer
Dim tempFunction As String
Dim myValue As Double
Dim isConstant As Boolean
Dim hasBlank As Boolean
Dim tempResultValue As String
hasBlank = False
value1 = 0
value2 = 0
tempValue = ""
valueCount = 0
getValue = False
isConstant = False
myValue = 0
If InStr(1, mFormula, "|") Then

Else
    For ctr = 1 To Len(Trim(mFormula))
        Select Case Mid(mFormula, ctr, 1)
            Case "<"
                getValue = True
                valueCount = valueCount + 1
            Case ">"
                If getValue Then
                    getValue = False
                    If valueCount = 2 Then
                        tempResultValue = getResultValue(tempValue)
                        If Len(Trim(tempResultValue)) = 0 Then hasBlank = True
                        value2 = Val(tempResultValue)
                        Select Case tempFunction
                            Case "+"
                                myValue = value1 + value2
                            Case "-"
                                myValue = value1 - value2
                            Case "*"
                                myValue = value1 * value2
                            Case "/"
                                If value1 = 0 Or value2 = 0 Then
                                    myValue = 0
                                Else
                                    myValue = value1 / value2
                                End If
                        End Select
                        valueCount = 1
                        value1 = myValue
                        tempFunction = ""
                        tempValue = ""
                    Else
                        tempResultValue = getResultValue(tempValue)
                        If Len(Trim(tempResultValue)) = 0 Then hasBlank = True
                        value1 = Val(tempResultValue)
                        tempValue = ""
                    End If
                End If
            Case "("
            
            Case ")"
            Case "-", "+", "/", "*", "^"
                tempFunction = Mid(mFormula, ctr, 1)
            Case " "
                If IsNumeric(tempValue) And Not getValue Then
                    If valueCount = 1 Then
                        value2 = Val(tempValue)
                        Select Case tempFunction
                            Case "+"
                                myValue = value1 + value2
                            Case "-"
                                myValue = value1 - value2
                            Case "*"
                                myValue = value1 * value2
                            Case "/"
                                If value1 = 0 Or value2 = 0 Then
                                    myValue = 0
                                Else
                                    myValue = value1 / value2
                                End If
                        End Select
                        valueCount = 1
                        value1 = myValue
                        tempFunction = ""
                    Else
                        tempResultValue = getResultValue(tempValue)
                        If Len(Trim(tempResultValue)) = 0 Then hasBlank = True
                        value1 = Val(tempResultValue)
                        tempValue = ""
                    End If
                End If
            Case Else
                tempValue = tempValue & Mid(mFormula, ctr, 1)
                If IsNumeric(tempValue) And Not getValue And ctr = Len(mFormula) Then
                    If valueCount = 1 Then
                        value2 = Val(tempValue)
                        Select Case tempFunction
                            Case "+"
                                myValue = value1 + value2
                            Case "-"
                                myValue = value1 - value2
                            Case "*"
                                myValue = value1 * value2
                            Case "/"
                                If value1 = 0 Or value2 = 0 Then
                                    myValue = 0
                                Else
                                    myValue = value1 / value2
                                End If
                        End Select
                        valueCount = 0
                        value1 = myValue
                        tempFunction = ""
                    Else
                        value1 = Val(tempValue)
                        tempValue = ""
                    End If
                End If
        End Select
'        tempFormula = Mid(mFormula, ctr, 1)
    Next ctr
End If
If hasBlank Then
    FormulaValue = ""
Else
    If InStr(1, mFormula, "+") > 0 Or InStr(1, mFormula, "-") > 0 Or InStr(1, mFormula, "*") > 0 Or InStr(1, mFormula, "/") > 0 Or InStr(1, mFormula, "^") > 0 Then
        FormulaValue = myValue
    Else
        FormulaValue = value1 + value2
    End If
End If
End Function

Private Function hasDiff() As Boolean
Dim ctr As Integer
Dim tempBln As Boolean
tempBln = False
With msfgResult
If .Cols > 5 Then
    For ctr = 1 To .Rows - 1
        If Format(.TextMatrix(ctr, 11), ">") = "TRUE" Then
            tempBln = True
            Exit For
        End If
    Next ctr
End If
End With
hasDiff = tempBln
End Function

Private Function getResultValue(mCode As String) As String
Dim ctr As Integer
getResultValue = "0"
With msfgResult
    For ctr = 1 To .Rows - 1
        If Trim(.TextMatrix(ctr, 9)) = Trim(mCode) Then
            getResultValue = .TextMatrix(ctr, 3)
            Exit For
        Else
            getResultValue = ""
        End If
    Next ctr
End With
End Function

Private Function validateDiff() As Boolean
If hasDiff Then
        If Val(Format(TotalDiff, GetSetting("Lab-I", "Settings", "DiffCountFormat", "0"))) = Val(Format(getTotalDiff, GetSetting("Lab-I", "Settings", "DiffCountFormat", "0"))) Then
            validateDiff = True
        Else
            validateDiff = False
        End If
Else
    validateDiff = True
End If
End Function

Private Function FindSetting(mTrans As String, mSetName As String, mDefault As String) As String
On Error GoTo errFound
    If rstSettings.RecordCount > 0 Or rstSetReq.RecordCount > 0 Then
        rstSettings.Filter = "SetName = '" & mSetName & "'"
        rstSetReq.Filter = "SetName = '" & mSetName & "'"
        If rstSettings.RecordCount > 0 Or rstSetReq.RecordCount > 0 Then
            If mTrans = "DEMO" Then
                FindSetting = rstSettings.Fields("SetValues").Value
            ElseIf mTrans = "REQ" Then
                FindSetting = rstSetReq.Fields("SetValues").Value
            Else
                FindSetting = mDefault
            End If
        Else
            FindSetting = mDefault
        End If
        rstSettings.Filter = ""
        rstSetReq.Filter = ""
    Else
        FindSetting = mDefault
    End If
errFound:
    If Err.Number = 3021 Then
        FindSetting = mDefault
    ElseIf Err.Number <> 0 Then
        FindSetting = mDefault
    End If
End Function

Private Sub RefreshSample()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
 Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & ySpecimen & "','" & ySectionID & "'")
 If rstTemp.RecordCount > 0 Then
    If SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            arrSampleDetails(CurrentCount) = rstTemp.Fields("SampleDetails").Value
        Else
            arrSampleDetails2(CurrentCount) = rstTemp.Fields("SampleDetails").Value
        End If
    Else
        If Len(Trim(rstTemp.Fields("SampleDetails").Value & "")) > 0 Then
            ySampleDetails = rstTemp.Fields("SampleDetails").Value & ""
        End If
    End If
 End If
End Sub

Private Sub RefreshAllSample()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim arrTemp() As String
If SampleCount > 1 Then
    For ctr = 0 To SampleCount - 1
        If InStr(1, arrSampleDetails(ctr), "^") > 0 Then
            arrTemp = Split(arrSampleDetails(ctr), "^")
            Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & arrTemp(0) & "','" & ySpecimen & "','" & ySectionID & "'")
            If rstTemp.RecordCount > 0 Then arrSampleDetails(ctr) = rstTemp.Fields("SampleDetails").Value
        ElseIf InStr(1, arrSampleDetails2(ctr), "^") > 0 Then
            arrTemp = Split(arrSampleDetails2(ctr), "^")
            Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & arrTemp(0) & "','" & ySpecimen & "','" & ySectionID & "'")
            If rstTemp.RecordCount > 0 Then arrSampleDetails2(ctr) = rstTemp.Fields("SampleDetails").Value
        End If
    Next ctr
Else
    Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & ySpecimen & "','" & ySectionID & "'")
    If rstTemp.RecordCount > 0 Then
        If Len(Trim(rstTemp.Fields("SampleDetails").Value & "")) > 0 Then
            ySampleDetails = rstTemp.Fields("SampleDetails").Value & ""
        End If
    End If
End If
End Sub

Private Sub getSectionID()
Dim rstTemp As ADODB.Recordset
ySectionID = ""
Set rstTemp = myConnection.Execute("Select SectionID from tbLabSection where sectioncode = '" & SectionCode & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    ySectionID = rstTemp.Fields("SectionID").Value & ""
End If
Set rstTemp = Nothing
End Sub

Private Function SaveResultItems(Optional SaveOnly As Boolean = True, Optional VerifySave As Boolean = False, Optional VerifyPrint As Boolean = False, Optional mStatus As String = "") As Boolean
Dim strVerSaHdr As String
Dim strVerSaDtl As String
Dim ctr As Integer
Dim tempStatus As String
Dim tempStr As String
Dim valDiff As Boolean
Dim tempBool As Boolean
tempBool = False
strVerSaHdr = ""
strVerSaDtl = ""
If Val(GetSetting("HostForms_SA", "Settings", "ByPassDiff", "0")) = 0 Then
    valDiff = validateDiff
Else
    If validateDiff = False Then
        MsgBox "Differential count is not equal to " & TotalDiff & ". Press Ok to continue.", vbInformation + vbOKOnly, "Diff Error"
    End If
    valDiff = True
End If
If hasResultValues And (valDiff Or SaveOnly) Then
    With msfgResult
        CboPathologistSetDefault msfgPatientInfo.TextMatrix(27, 1)
        If SaveOnly Then
            If Len(Trim(mStatus)) > 0 Then
                myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & mStatus & "','" & yUserID & "','" & msfgPatientInfo.TextMatrix(27, 1) & "','" & txtRemarks.Text & "'")
                myConnection.Execute ("sp_RequestLog_Update 'SAVENV', '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgPatientInfo.TextMatrix(28, 1) & "'")
            Else
                myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','4','" & yUserID & "','" & msfgPatientInfo.TextMatrix(27, 1) & "','" & txtRemarks.Text & "'")
                myConnection.Execute ("sp_RequestLog_Update 'SAVENV', '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgPatientInfo.TextMatrix(28, 1) & "'")
            End If
        ElseIf VerifySave Then
            myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','5','" & yUserID & "','" & msfgPatientInfo.TextMatrix(27, 1) & "','" & txtRemarks.Text & "'")
            myConnection.Execute ("sp_RequestLog_Update 'SAVENV', '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgPatientInfo.TextMatrix(28, 1) & "'")
        End If
        myConnection.Execute "sp_ResultValues_Delete '" & msfgPatientInfo.TextMatrix(2, 1) & "'"
        myConnection.BeginTrans
        For ctr = 1 To .Rows - 1
            If Len(Trim(.TextMatrix(ctr, 20))) > 0 Then
                tempStatus = .TextMatrix(ctr, 5)
            Else
                tempStatus = .TextMatrix(ctr, 5)
            End If
            tempStr = "sp_ResultValues_Insert '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & .TextMatrix(ctr, 9) & "','" & Replace(.TextMatrix(ctr, 2), "'", "''") & "','" & _
                Replace(.TextMatrix(ctr, 3), "'", "''") & "','" & .TextMatrix(ctr, 4) & "','" & .TextMatrix(ctr, 12) & "','" & tempStatus & "','" & .TextMatrix(ctr, 0) & "','" & Replace(.TextMatrix(ctr, 1), "'", "''") & "'," & ctr & ",'" & .TextMatrix(ctr, 16) & "','" & .TextMatrix(ctr, 14) & "','" & .TextMatrix(ctr, 15) & "','" & .TextMatrix(ctr, 18) & "','" & .TextMatrix(ctr, 21) & "','" & .TextMatrix(ctr, 24) & "'"
            
            If Val(GetSetting("HostForms_SA", "Settings", "SaveBlankResult", "1")) = 1 Then
                myConnection.Execute tempStr
                strVerSaDtl = strVerSaDtl & msfgPatientInfo.TextMatrix(2, 1) & "|" & .TextMatrix(ctr, 9) & "|" & .TextMatrix(ctr, 2) & "|" & _
                     Replace(.TextMatrix(ctr, 3), "'", "''") & "|" & .TextMatrix(ctr, 4) & "|" & .TextMatrix(ctr, 12) & "|" & tempStatus & "|" & .TextMatrix(ctr, 0) & "|" & .TextMatrix(ctr, 1) & "|" & ctr & "|" & .TextMatrix(ctr, 16) & "|" & .TextMatrix(ctr, 14) & "|" & .TextMatrix(ctr, 15) & "|" & .TextMatrix(ctr, 18) & "|" & .TextMatrix(ctr, 21) & "|" & .TextMatrix(ctr, 6) & "<SP>"
            Else
                If Len(Trim(.TextMatrix(ctr, 3))) > 0 Then
                    myConnection.Execute tempStr
                    strVerSaDtl = strVerSaDtl & msfgPatientInfo.TextMatrix(2, 1) & "|" & .TextMatrix(ctr, 9) & "|" & .TextMatrix(ctr, 2) & "|" & _
                         Replace(.TextMatrix(ctr, 3), "'", "''") & "|" & .TextMatrix(ctr, 4) & "|" & .TextMatrix(ctr, 12) & "|" & tempStatus & "|" & .TextMatrix(ctr, 0) & "|" & .TextMatrix(ctr, 1) & "|" & ctr & "|" & .TextMatrix(ctr, 16) & "|" & .TextMatrix(ctr, 14) & "|" & .TextMatrix(ctr, 15) & "|" & .TextMatrix(ctr, 18) & "|" & .TextMatrix(ctr, 21) & "|" & .TextMatrix(ctr, 6) & "<SP>"
                End If
            End If
        Next ctr
        myConnection.CommitTrans
        UpdateInstrumentResults
        myConnection.Execute "sp_RequestLog_Update 'SAVEREPORT','" & msfgPatientInfo.TextMatrix(2, 1) & "','','','" & GetSetting("HostForms_SA", "Settings", "ReportForm", "") & "'"
        tempBool = True
    End With
Else
    If hasResultValues Then
        MsgBox "Differential count is not equal to " & TotalDiff, vbInformation + vbOKOnly, "Diff Error"
        tempBool = False
    Else
        MsgBox "No Result data to save.", vbInformation + vbOKOnly, "Result Data"
        tempBool = False
    End If
End If
SaveResultItems = tempBool
End Function

Private Sub UpdateInstrumentResults()
Dim ctr As Integer
Dim arrStr1() As String
Dim arrStr2() As String
If Len(Trim(InstrumentResultsUsed)) > 0 And InStr(1, InstrumentResultsUsed, "|") > 0 Then
    myConnection.Execute "sp_InstResult2Used_Update '1','" & msfgPatientInfo.TextMatrix(2, 1) & "',null,'',''"
    arrStr1 = Split(InstrumentResultsUsed, vbCrLf)
    For ctr = 0 To UBound(arrStr1) - 1
        arrStr2 = Split(arrStr1(ctr), "|")
        myConnection.Execute "sp_InstResult2Used_Update '2','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & arrStr2(2) & "','" & arrStr2(4) & "','" & arrStr2(3) & "'"
    Next ctr
End If
InstrumentResultsUsed = ""
End Sub

Private Sub SetSavedResults()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim tempSID As String
Dim tempStatus As String
Dim tempSample() As String
If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        tempSample = Split(ySampleDetails, "^")
        tempSID = tempSample(0)
        tempStatus = tempSample(1)
        ySpecimen = tempSample(2)
        ySampleID = tempSample(3)
    End If
ElseIf SampleCount > 1 Then
    arrSampleDetails2 = Split(ySampleDetails, "|")
    If InStr(1, arrSampleDetails2(CurrentCount), "^") > 0 Then
        tempSample = Split(arrSampleDetails2(CurrentCount), "^")
        tempSID = tempSample(0)
        tempStatus = tempSample(1)
        ySpecimen = tempSample(2)
        ySampleID = tempSample(3)
    End If
End If
Select Case Trim(tempStatus)
    Case "4", "5", "6"
        With msfgResult
            Set rstTemp = myConnection.Execute("sp_RequestValues_Select '" & msfgPatientInfo.TextMatrix(2, 1) & "'")
            If rstTemp.RecordCount > 0 Then
                rstTemp.MoveFirst
                Do While Not rstTemp.EOF
                    For ctr = 1 To .Rows - 1
                        If rstTemp.Fields("ExamID").Value = .TextMatrix(ctr, 9) Then
                            .TextMatrix(ctr, 3) = rstTemp.Fields("Result").Value
                            .TextMatrix(ctr, 2) = rstTemp.Fields("InstrumentResult").Value
                            .TextMatrix(ctr, 5) = rstTemp.Fields("Status").Value
                            .TextMatrix(ctr, 15) = rstTemp.Fields("ResultSI").Value
                            If Trim(tempStatus) <> "6" Then
                                .TextMatrix(ctr, 16) = rstTemp.Fields("NValuesSIDisplay").Value
                                .TextMatrix(ctr, 4) = rstTemp.Fields("NValuesDisplay").Value
                                .TextMatrix(ctr, 12) = rstTemp.Fields("Unit").Value & ""
                                .TextMatrix(ctr, 14) = rstTemp.Fields("UnitSI").Value & ""
                            End If
                        End If
                    Next ctr
                    rstTemp.MoveNext
                Loop
            End If
            If Trim(tempStatus) = "5" Then hideBlankInstrumentResults
        End With
End Select
End Sub

Private Function getNVclass(mSex As String, Optional mTrans As String = "1") As String
Dim rstTemp As ADODB.Recordset
Dim tSex As String
Select Case Trim(Format(mSex, ">"))
    Case "F", "FEMALE", "FEM"
        tSex = "FEMALE"
    Case "M", "MALE", "MAL"
        tSex = "MALE"
    Case Else
        tSex = mSex
End Select
If mTrans = "1" Or mTrans = "2" Then
    Set rstTemp = myConnection.Execute("Select * from tblabclassifications where instrumentid = '" & InstrumentID & "' and classname = '" & tSex & "'")
ElseIf mTrans = "3" Then
    Set rstTemp = myConnection.Execute("Select * from tblabclassifications where instrumentid = '" & InstrumentID & "' and classid = '" & mSex & "'")
End If
If rstTemp.RecordCount > 0 And Len(Trim(mSex)) > 0 Then
    rstTemp.MoveFirst
    Select Case mTrans
        Case "1"
            getNVclass = rstTemp.Fields("classid").Value
        Case "2"
            getNVclass = rstTemp.Fields("classname").Value
        Case "3"
            getNVclass = rstTemp.Fields("classname").Value
    End Select
End If
Set rstTemp = Nothing
End Function

Private Sub setNValues(Optional blankvalues As Boolean = False)
Dim ctr As Integer
If Not blankvalues Then
    With msfgResult
        For ctr = 1 To .Rows - 1
            setNValuesItem ctr
        Next ctr
    End With
Else
    With msfgResult
        For ctr = 1 To .Rows - 1
            .TextMatrix(ctr, 4) = ""
            .TextMatrix(ctr, 5) = ""
            .TextMatrix(ctr, 16) = ""
        Next ctr
    End With
End If
End Sub

Private Sub setNValuesItem(mRow As Integer)
Dim mHigh As String
Dim mLow As String
Dim mNormal As String
Dim mArray() As String
On Error GoTo errFound
mHigh = "High"
mLow = "Low"
mNormal = ""
With msfgResult
.Redraw = False
If Len(Trim(.TextMatrix(mRow, 20))) > 0 Then
    If InStr(1, .TextMatrix(mRow, 20), "|") Then
        mArray = Split(.TextMatrix(mRow, 20), "|")
        If UBound(mArray) >= 2 Then
            mHigh = mArray(2)
            mLow = mArray(0)
            mNormal = mArray(1)
        End If
    End If
End If
'If Not HasRefNum Then
    If Not rstClass Is Nothing Then
    If rstClass.RecordCount > 0 Then
        rstClass.MoveFirst
        rstClass.Find "ExamID = '" & .TextMatrix(mRow, 9) & "'"
        If Not rstClass.EOF Then
            .TextMatrix(mRow, 4) = rstClass.Fields("Display").Value & ""
            .TextMatrix(mRow, 16) = rstClass.Fields("DisplaySI").Value & ""
            .TextMatrix(mRow, 12) = rstClass.Fields("RangeUnit").Value & ""
            .TextMatrix(mRow, 14) = rstClass.Fields("RangeUnitSI").Value & ""
            If Len(Trim(.TextMatrix(mRow, 3))) > 0 And IsNumeric(.TextMatrix(mRow, 3)) Then
                If CDbl(.TextMatrix(mRow, 3)) > Val(rstClass.Fields("RangeUp").Value) And CDbl(.TextMatrix(mRow, 3)) > Val(rstClass.Fields("RangeDown").Value) Then
                    .TextMatrix(mRow, 5) = mHigh
                ElseIf CDbl(.TextMatrix(mRow, 3)) < Val(rstClass.Fields("RangeDown").Value) And CDbl(.TextMatrix(mRow, 3)) < Val(rstClass.Fields("RangeUp").Value) Then
                    .TextMatrix(mRow, 5) = mLow
                Else
                    .TextMatrix(mRow, 5) = mNormal
                End If
            Else
                .TextMatrix(mRow, 5) = ""
            End If
            If Len(Trim(.TextMatrix(mRow, 3))) = 0 Then
                .TextMatrix(mRow, 15) = ""
            Else
                If Len(Trim(.TextMatrix(mRow, 3))) = 0 Then
                    .TextMatrix(mRow, 15) = ""
                Else
                    If .TextMatrix(mRow, 13) = "/" Then
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) / Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
                    ElseIf .TextMatrix(mRow, 13) = "+" Then
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) + Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
                    ElseIf .TextMatrix(mRow, 13) = "-" Then
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) - Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
                    Else
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) * Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
                    End If
                End If
            End If
        End If
    Else
        If Len(Trim(.TextMatrix(mRow, 3))) = 0 Then
            .TextMatrix(mRow, 15) = ""
        Else
            If .TextMatrix(mRow, 13) = "/" Then
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) / Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
            ElseIf .TextMatrix(mRow, 13) = "+" Then
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) + Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
            ElseIf .TextMatrix(mRow, 13) = "-" Then
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) - Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
            Else
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) * Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), "0.00")
            End If
        End If
    End If
End If
.Redraw = True
End With
errFound:
    If Err.Number = 381 Then
    ElseIf Err.Number = 0 Then
    ElseIf Err.Number = 91 Then
        Resume Next
    ElseIf Err.Number = 3704 Then
        setNValuesNew msfgPatientInfo.TextMatrix(28, 1)
        Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & InstrumentID & "' and ClassID ='" & msfgPatientInfo.TextMatrix(28, 1) & "'")
        Resume Next
    Else
        MsgBox Err.Number & ": " & Err.Description, vbExclamation, "MODULE: SETNVALUESITEM"
    End If
End Sub

'Private Sub showClassItems()
'Dim orgID, orgVal As String
'orgVal = lblClassName.Caption
'orgID = txtClassID.Text
'txtClassID.Text = ""
'txtClassID_KeyDown vbKeyReturn, 0
'If Len(Trim(lblClassName.Caption)) = 0 Then
'    txtClassID.Text = orgID
'    txtClassID_KeyDown vbKeyReturn, 0
'End If
'End Sub

Private Function hasInstrumentResult() As Boolean
hasInstrumentResult = False
If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then
    If myConnection.Execute("sp_InstrumentResults_Select '" & msfgPatientInfo.TextMatrix(2, 1) & "'").RecordCount > 0 Then hasInstrumentResult = True Else hasInstrumentResult = False
End If
End Function

Private Function CodeLookUp(mTrans As String, mSearchID As String, Optional mReturnCol As Integer = 1) As String
Dim rstTemp As ADODB.Recordset
On Error GoTo errFound
Select Case mTrans
    Case "PHYSICIAN"
        Set rstTemp = myConnection.Execute("sp_SearchCodes 1,'" & mSearchID & "',''")
    Case "USER"
        Set rstTemp = myConnection.Execute("sp_SearchCodes 3,'" & mSearchID & "',''")
End Select
If rstTemp.RecordCount = 1 Then
    CodeLookUp = rstTemp.Fields(mReturnCol).Value
Else
    CodeLookUp = ""
End If
errFound:
    If Err.Number <> 0 Then
        CodeLookUp = ""
    End If
End Function

Private Sub UnApprove()
Dim mUserID As String
mUserID = yClassForms.showLogin(True, "Unapprove Result Login", False, , False)
Select Case CodeLookUp("USER", mUserID, 3)
    Case "1", "2"
        myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','6','" & mUserID & "','" & msfgPatientInfo.TextMatrix(27, 1) & "','" & txtRemarks.Text & "'")
        myConnection.Execute "sp_RequestLog_Update 'SAVEREPORT','" & msfgPatientInfo.TextMatrix(2, 1) & "','','',''"
    Case ""
    Case Else
        MsgBox "User not allowed to unapprove result.", vbOKOnly + vbExclamation, "Security"
End Select
End Sub

Private Sub txtRemarks_Change()
If Len(txtRemarks.Text) > 0 Then
     lblRemarks.Caption = GetSetting("HostForms_SA", "LabelSettings", "Remarks", "Remarks") & " (" & Len(txtRemarks.Text) & ")"
Else
    lblRemarks.Caption = GetSetting("HostForms_SA", "LabelSettings", "Remarks", "Remarks")
End If
End Sub

Private Sub txtRemarks_GotFocus()
    highLight_bg
End Sub

Private Function hasResultValues() As Boolean
Dim ctr As Integer
Dim HasValue As Boolean
HasValue = False
With msfgResult
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 3))) > 0 Then
            HasValue = True
            Exit For
        End If
    Next ctr
End With
hasResultValues = HasValue
End Function

Private Sub txtRemarks_LostFocus()
    txtRemarks.BackColor = &H80000005
End Sub

Private Sub FillCboPathologist()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_Pathologist_SelectAll")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboPathologist.Clear
    cboPathologist.AddItem ""
    Do While Not rstTemp.EOF
        cboPathologist.AddItem rstTemp.Fields("Pathologist").Value
        rstTemp.MoveNext
    Loop
End If
Set rstTemp = Nothing
End Sub

Private Sub FillCboNormalValues()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tbLabClassifications where Instrumentid = '" & InstrumentID & "' and Active = 1")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboNormalValues.Clear
    cboNormalValues.AddItem ""
    Do While Not rstTemp.EOF
        cboNormalValues.AddItem rstTemp.Fields("ClassName").Value
        rstTemp.MoveNext
    Loop
End If
Set rstTemp = Nothing
End Sub


Private Function CboPathologistDefault() As String
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_Pathologist_SelectDefault")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    CboPathologistDefault = rstTemp.Fields("Pathologist")
Else
    CboPathologistDefault = ""
End If
Set rstTemp = Nothing
End Function

Private Sub CboPathologistSetDefault(mPathologist As String)
    myConnection.Execute ("sp_Pathologist_UpdateDefault '" & mPathologist & "'")
End Sub

Private Function IsRequestLocked(myRequestID As String, mySpecimen As String, myStatus As String) As Boolean
Dim rstTemp As ADODB.Recordset
Dim tempLock As Boolean
tempLock = False
Select Case myStatus
    Case "", "0", "1", "2", "3", "4", "6"
        Set rstTemp = myConnection.Execute("sp_LockRequest_Select '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
        If rstTemp.RecordCount = 0 Then
            myConnection.Execute ("sp_LockRequest_Insert '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
            tempLock = False
        Else
            If Trim(rstTemp.Fields("WSID").Value & "") = Trim(WorkStationID) Then
                myConnection.Execute ("sp_LockRequest_Update '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
                tempLock = False
            Else
                If Val(Trim(rstTemp.Fields("TimeElapse").Value & "")) <= 5 Then
                    tempLock = True
                Else
                    myConnection.Execute ("sp_LockRequest_Update '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
                    tempLock = False
                End If
            End If
        End If
    Case Else
        tempLock = False
End Select
IsRequestLocked = tempLock
'lblClassName_Change
End Function

Private Sub RemoveRequestLock()
    myConnection.Execute "sp_LockRequest_Delete '" & WorkStationID & "'"
End Sub

Private Sub ShowLockInfo(Optional isVisible = True)
With msfgResult
    If isVisible Then
        msfgResult.Height = msfgResult.Height - (picLock.Height + 100)
        If Val(GetSetting("HostForms_SA", "Settings", "Remarks", "1")) = 1 Then
            lblRemarks.Visible = True
            txtRemarks.Visible = True
            lblRemarks.Top = .Top + .Height + 20
            txtRemarks.Top = .Top + .Height + 20 + lblRemarks.Height
            lblTextDiff.Top = lblRemarks.Top
            lblDiff.Top = lblRemarks.Top
            
            If OpenResult Then txtRemarks.Enabled = True Else txtRemarks.Enabled = False
            If Not hasDiff Then
                txtRemarks.Width = msfgResult.Width
                lblRemarks.Width = msfgResult.Width
                lblRemarks.Left = msfgResult.Left
                txtRemarks.Left = msfgResult.Left
            Else
                lblRemarks.Width = (.Width - (lblDiff.Width + lblTextDiff.Width)) - 50
                txtRemarks.Width = lblRemarks.Width
                lblRemarks.Left = 7650
                txtRemarks.Left = 7650
            End If
                
        picLock.Top = txtRemarks.Top + txtRemarks.Height + 100
        picLock.Visible = True
        picLock.Width = .Width
        picLock.Left = .Left
        lblLock.Width = picLock.Width
        lblLock.Left = 0
        Else
            lblRemarks.Visible = False
            txtRemarks.Visible = False
        End If
    Else
        picLock.Visible = False
        If Val(GetSetting("HostForms_SA", "Settings", "Remarks", "1")) = 1 Then
            lblRemarks.Visible = True
            txtRemarks.Visible = True
            lblRemarks.Top = .Top + .Height + 20
            txtRemarks.Top = .Top + .Height + 20 + lblRemarks.Height
            lblTextDiff.Top = lblRemarks.Top
            lblDiff.Top = lblRemarks.Top
            If Not hasDiff Then
                txtRemarks.Width = msfgResult.Width
                lblRemarks.Width = msfgResult.Width
                lblRemarks.Left = msfgResult.Left
                txtRemarks.Left = msfgResult.Left
            Else
                lblRemarks.Width = (.Width - (lblDiff.Width + lblTextDiff.Width)) - 50
                txtRemarks.Width = lblRemarks.Width
                lblRemarks.Left = 7650
                txtRemarks.Left = 7650
            End If
        End If
    End If
End With
End Sub

Private Sub setAutoInstResult(mValues As String)
Dim arrValues1() As String
Dim arrValues2() As String
Dim ctr, ctr2 As Integer
InstrumentResultsUsed = mValues
With msfgResult
    If InStr(1, mValues, "|") > 0 Then
        arrValues1 = Split(mValues, vbCrLf)
        For ctr = 1 To .Rows - 1
            If Len(Trim(.TextMatrix(ctr, 2))) > 0 Then
                .TextMatrix(ctr, 3) = ""
                .TextMatrix(ctr, 2) = ""
            End If
        Next ctr
        For ctr = 0 To UBound(arrValues1)
            If InStr(1, arrValues1(ctr), "|") > 0 Then
                arrValues2 = Split(arrValues1(ctr), "|")
                For ctr2 = 1 To .Rows - 1
                    If .TextMatrix(ctr2, 9) = arrValues2(0) Then
                        .TextMatrix(ctr2, 2) = arrValues2(1)

                        If IsNumeric(.TextMatrix(ctr2, 2)) Then .TextMatrix(ctr2, 3) = Val(.TextMatrix(ctr2, 2) * Val(.TextMatrix(ctr2, 7)))
                        .TextMatrix(ctr2, 3) = Format(.TextMatrix(ctr2, 3), IIf((Len(Trim(.TextMatrix(ctr2, 8))) > 0), .TextMatrix(ctr2, 8), ""))
                    End If
                Next ctr2
            End If
        Next ctr
    End If
End With
End Sub

Private Sub HighLightRow(myrow As Integer, mHighlight As Boolean)
Dim ctr As Integer
If myrow <> 0 Then
    With msfgResult
        If .Rows > myrow Then
            .Row = myrow
            For ctr = 1 To .Cols - 1
                .Col = ctr
                If mHighlight Then
                    .CellBackColor = vbHighlight
                    .CellForeColor = vbHighlightText
                Else
                    .CellBackColor = vbWindowBackground
                    .CellForeColor = vbButtonText
                End If
            Next ctr
        End If
    End With
End If
End Sub

Private Sub setNValuesNew(mClassID As String)
Dim ctr As Integer
Dim rstNormalRange As ADODB.Recordset
Dim mHigh As String
Dim mLow As String
Dim mNormal As String
Dim mArray() As String
mHigh = "High"
mLow = "Low"
mNormal = ""

Set rstNormalRange = myConnection.Execute("sp_GetNvalues '" & InstrumentID & "','" & mClassID & "'")
For ctr = 1 To msfgResult.Rows - 1
    msfgResult.TextMatrix(ctr, 4) = ""
    msfgResult.TextMatrix(ctr, 16) = ""
    msfgResult.TextMatrix(ctr, 12) = ""
    msfgResult.TextMatrix(ctr, 14) = ""
Next ctr
If rstNormalRange.RecordCount > 0 Then
    rstNormalRange.MoveFirst
    Do While Not rstNormalRange.EOF
    With msfgResult
        For ctr = 1 To .Rows - 1
            If Len(Trim(msfgResult.TextMatrix(ctr, 20))) > 0 Then
                If InStr(1, msfgResult.TextMatrix(ctr, 20), "|") Then
                    mArray = Split(msfgResult.TextMatrix(ctr, 20), "|")
                    If UBound(mArray) >= 2 Then
                        mHigh = mArray(2)
                        mLow = mArray(0)
                        mNormal = mArray(1)
                    End If
                End If
            End If

            If Trim(.TextMatrix(ctr, 9)) = Trim(rstNormalRange.Fields("ExamID").Value) Then
                .TextMatrix(ctr, 4) = rstNormalRange.Fields("Display").Value
                .TextMatrix(ctr, 16) = rstNormalRange.Fields("DisplaySI").Value
                .TextMatrix(ctr, 12) = rstNormalRange.Fields("RangeUnit").Value & ""
                .TextMatrix(ctr, 14) = rstNormalRange.Fields("RangeUnitSI").Value & ""
                If Len(Trim(.TextMatrix(ctr, 3))) > 0 And IsNumeric(.TextMatrix(ctr, 3)) Then
                    If CDbl(.TextMatrix(ctr, 3)) > Val(rstNormalRange.Fields("RangeUp").Value) And CDbl(.TextMatrix(ctr, 3)) > Val(rstNormalRange.Fields("RangeDown").Value) Then
                        .TextMatrix(ctr, 5) = mHigh
                    ElseIf CDbl(.TextMatrix(ctr, 3)) < Val(rstNormalRange.Fields("RangeDown").Value) And CDbl(.TextMatrix(ctr, 3)) < Val(rstNormalRange.Fields("RangeUp").Value) Then
                        .TextMatrix(ctr, 5) = mLow
                    Else
                        .TextMatrix(ctr, 5) = mNormal
                    End If
                Else
                    .TextMatrix(ctr, 5) = ""
                End If



                Exit For
            End If
        Next ctr
    End With
    rstNormalRange.MoveNext
    Loop
End If
End Sub
