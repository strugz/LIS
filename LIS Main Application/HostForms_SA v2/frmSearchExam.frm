VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmSearchExam 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Search Exam"
   ClientHeight    =   5115
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   7575
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5115
   ScaleWidth      =   7575
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   8280
      TabIndex        =   3
      Top             =   2520
      Width           =   7485
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search Code"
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
         TabIndex        =   4
         Top             =   150
         Width           =   1215
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   555
      Index           =   2
      Left            =   30
      TabIndex        =   7
      Top             =   30
      Width           =   7485
      Begin VB.TextBox txtFilter 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   540
         TabIndex        =   0
         Top             =   180
         Width           =   6825
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Filter"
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
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   345
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   3705
      Index           =   0
      Left            =   30
      TabIndex        =   5
      Top             =   600
      Width           =   7485
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   3405
         Left            =   120
         TabIndex        =   10
         Top             =   180
         Width           =   7245
         _ExtentX        =   12779
         _ExtentY        =   6006
         _Version        =   393216
         BackColor       =   16777215
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         BackColorBkg    =   12632256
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
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "No Record Found..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Index           =   1
         Left            =   60
         TabIndex        =   9
         Top             =   1410
         Width           =   7395
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   705
      Index           =   1
      Left            =   30
      TabIndex        =   6
      Top             =   4350
      Width           =   7485
      Begin VB.CheckBox chkShowSingle 
         Appearance      =   0  'Flat
         BackColor       =   &H00404040&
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
         Height          =   405
         Left            =   90
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   11
         Top             =   210
         UseMaskColor    =   -1  'True
         Width           =   195
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5970
         TabIndex        =   2
         Top             =   210
         Width           =   1395
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "Select"
         Default         =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4440
         TabIndex        =   1
         Top             =   210
         Width           =   1395
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Show Single Tests"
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
         Left            =   300
         TabIndex        =   12
         Top             =   300
         Width           =   1365
      End
   End
End
Attribute VB_Name = "frmSearchExam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstExams As ADODB.Recordset
Private yInstrumentID As String
Private ySearchID As String
Private ySearchType As String

Private Sub SetGrid()
With msfgResult
    .ColWidth(0) = 0
    .ColWidth(1) = 750
    .ColWidth(2) = 750
    .ColWidth(3) = 3500
    .ColWidth(4) = 1800
    .height = 13 * .RowHeight(0)
    .ColSel = 4
End With
End Sub

Private Sub chkShowSingle_Click()
txtFilter_Change
End Sub

Private Sub cmdClose_Click()
    ReturnValueStr = ""
    Unload Me
End Sub

Private Sub cmdSelect_Click()
With msfgResult
    ReturnValueStr = .TextMatrix(.row, 1) & "|" & .TextMatrix(.row, 2) & "|" & .TextMatrix(.row, 3) & "|" & .TextMatrix(.row, 4)
End With
Unload Me
End Sub

Private Sub Form_Activate()
If Len(Trim(ySearchID)) > 0 Then Unload Me
End Sub

Private Sub Form_Load()
    setFormColors Me
    chkShowSingle.BackColor = fraBody(0).BackColor
    chkShowSingle.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    chkShowSingle.Value = 0
    ReturnValueStr = ""
    If yInstrumentID = "ALL" Then
        lblText(2).Visible = False
        chkShowSingle.Visible = False
    End If
    Set rstExams = myConnection.Execute("sp_SearchExam '" & yInstrumentID & "'")
    Set msfgResult.DataSource = rstExams
    txtFilter_Change
    SetGrid
    If Len(Trim(ySearchID)) > 0 Then
        rstExams.Filter = "[" & rstExams.Fields(1).name & "] = '" & Trim(ySearchID) & "' and [" & rstExams.Fields(0).name & "] = '" & Trim(ySearchType) & "'"
        If rstExams.RecordCount = 1 Then
            Set msfgResult.Recordset = rstExams
            msfgResult.row = 1
            With msfgResult
                ReturnValueStr = .TextMatrix(.row, 1) & "|" & .TextMatrix(.row, 2) & "|" & .TextMatrix(.row, 3) & "|" & .TextMatrix(.row, 4)
            End With
        End If
    End If
End Sub

Public Property Let wInstrumentID(ByVal vNewValue As String)
    yInstrumentID = vNewValue
End Property

Private Sub msfgResult_DblClick()
    cmdSelect_Click
End Sub

Private Sub txtFilter_Change()
Dim tempStr As String
Dim SingleTestFilter As String
    If chkShowSingle.Value = 0 Then
        SingleTestFilter = "[" & rstExams.Fields(0).name & "] = 'P'"
    Else
        SingleTestFilter = ""
    End If
    tempStr = "[" & rstExams.Fields(2).name & "] like '%" & txtFilter.text & "%'"
    If Len(Trim(txtFilter)) > 0 And Len(Trim(SingleTestFilter)) > 0 Then
        rstExams.Filter = tempStr & " and " & SingleTestFilter
    ElseIf Len(Trim(txtFilter)) > 0 And Len(Trim(SingleTestFilter)) = 0 Then
        rstExams.Filter = tempStr
    ElseIf Len(Trim(txtFilter)) = 0 And Len(Trim(SingleTestFilter)) > 0 Then
        rstExams.Filter = SingleTestFilter
    Else
        rstExams.Filter = ""
    End If
    If rstExams.RecordCount = 0 Then
        Set msfgResult.Recordset = Nothing
        msfgResult.Visible = False
        cmdSelect.enabled = False
    Else
        Set msfgResult.Recordset = rstExams
        msfgResult.Visible = True
        cmdSelect.enabled = True
    End If
End Sub

Private Sub txtFilter_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
    Select Case KeyCode
        Case vbKeyDown
            If .row + 1 <> .Rows Then
                .row = .row + 1
                .ColSel = 4
            End If
            If Not .RowIsVisible(.row) Then
                .TopRow = .TopRow + 1
            End If
        Case vbKeyUp
            If .row <> 1 Then
                .row = .row - 1
                .ColSel = 4
            End If
            If Not .RowIsVisible(.row) Then
                .TopRow = .TopRow - 1
            End If
        Case vbKeyPageDown
            If .row + 12 <= .Rows Then
                .row = .row + 12
                .ColSel = 4
            End If
            If Not .RowIsVisible(.row) Then
                .TopRow = .TopRow + 12
            End If
        Case vbKeyPageUp
            If .row <> 1 Then
                If .TopRow < 12 Then
                    .TopRow = 1
                    .ColSel = 4
                Else
                    .row = .row - 12
                    .ColSel = 4
                End If
            End If
            If Not .RowIsVisible(.row) Then
                If .TopRow > 12 Then
                    .TopRow = .TopRow - 12
                End If
            End If
    End Select
End With

End Sub

Public Property Let wSearchID(ByVal vNewValue As String)
    ySearchID = vNewValue
End Property

Public Property Let wSearchType(ByVal vNewValue As String)
    ySearchType = vNewValue
End Property

