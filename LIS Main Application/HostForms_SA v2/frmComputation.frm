VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmComputation 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Computation Settings"
   ClientHeight    =   7785
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8895
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7785
   ScaleWidth      =   8895
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   2685
      Index           =   0
      Left            =   30
      TabIndex        =   25
      Top             =   30
      Width           =   8835
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   2415
         Left            =   90
         TabIndex        =   90
         Top             =   180
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   4260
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
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   4305
      Index           =   1
      Left            =   30
      TabIndex        =   26
      Top             =   2745
      Width           =   8835
      Begin VB.ComboBox cboExam 
         Style           =   2  'Dropdown List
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
         Left            =   1500
         TabIndex        =   0
         Top             =   180
         Width           =   4200
      End
      Begin VB.ComboBox cboType 
         Style           =   2  'Dropdown List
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
         Left            =   1500
         TabIndex        =   1
         Top             =   570
         Width           =   4200
      End
      Begin VB.ComboBox cboCreatinine 
         Style           =   2  'Dropdown List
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
         Left            =   1500
         TabIndex        =   2
         Top             =   960
         Width           =   4200
      End
      Begin VB.CheckBox chkCutoff 
         BackColor       =   &H006B4B01&
         Caption         =   "Only when creatinine is above (mg/dL):"
         ForeColor       =   &H00FFFFFF&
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
         Left            =   1500
         TabIndex        =   3
         Top             =   1350
         Width           =   3150
      End
      Begin VB.TextBox txtCutoff 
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
         Left            =   4680
         TabIndex        =   4
         Top             =   1350
         Width           =   1020
      End
      Begin VB.TextBox txtFormula 
         Appearance      =   0  'Flat
         MaxLength       =   150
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
         Left            =   1500
         TabIndex        =   5
         Top             =   1740
         Width           =   7245
      End
      Begin VB.TextBox txtEquation 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabStop         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1620
         Left            =   1500
         TabIndex        =   6
         Top             =   2130
         Width           =   7245
      End
      Begin VB.TextBox txtTestCreatinine 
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
         Left            =   2400
         TabIndex        =   7
         Top             =   3870
         Width           =   780
      End
      Begin VB.TextBox txtTestAge 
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
         Left            =   3750
         TabIndex        =   8
         Top             =   3870
         Width           =   600
      End
      Begin VB.ComboBox cboTestSex 
         Style           =   2  'Dropdown List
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
         Left            =   4980
         TabIndex        =   9
         Top             =   3870
         Width           =   1200
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Exam:"
         ForeColor       =   &H00FFFFFF&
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
         Left            =   150
         TabIndex        =   10
         Top             =   240
         Width           =   1300
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Computation:"
         ForeColor       =   &H00FFFFFF&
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
         Left            =   150
         TabIndex        =   11
         Top             =   630
         Width           =   1300
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Creatinine:"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   2
         Left            =   150
         TabIndex        =   12
         Top             =   1020
         Width           =   1300
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Formula:"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   3
         Left            =   150
         TabIndex        =   13
         Top             =   1800
         Width           =   1300
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "How it works:"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   4
         Left            =   150
         TabIndex        =   14
         Top             =   2190
         Width           =   1300
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Test:"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   5
         Left            =   150
         TabIndex        =   15
         Top             =   3930
         Width           =   1300
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Creatinine"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   6
         Left            =   1500
         TabIndex        =   16
         Top             =   3930
         Width           =   870
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Age"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   7
         Left            =   3330
         TabIndex        =   17
         Top             =   3930
         Width           =   400
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Sex"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   8
         Left            =   4530
         TabIndex        =   18
         Top             =   3930
         Width           =   400
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "eGFR:"
         ForeColor       =   &H00FFFFFF&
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
         Index           =   9
         Left            =   6360
         TabIndex        =   19
         Top             =   3930
         Width           =   500
      End
      Begin VB.Label lblTestResult 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H0080FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   6900
         TabIndex        =   20
         Top             =   3900
         Width           =   1845
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   675
      Index           =   2
      Left            =   30
      TabIndex        =   27
      Top             =   7080
      Width           =   8835
      Begin VB.CommandButton cmdRemove 
         Caption         =   "Remove Formula"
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
         Left            =   3700
         TabIndex        =   21
         Top             =   180
         Width           =   1455
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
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
         Left            =   5260
         TabIndex        =   22
         Top             =   180
         Width           =   1155
      End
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
         Height          =   375
         Left            =   7490
         TabIndex        =   23
         Top             =   180
         Width           =   1155
      End
      Begin VB.Label lblStatus 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   120
         TabIndex        =   24
         Top             =   120
         Width           =   3450
      End
   End
End
Attribute VB_Name = "frmComputation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const TYPE_EGFR As Integer = 0
Private Const TYPE_SIMPLE As Integer = 1
Private allIDs() As String
Private allNames() As String
Private allCount As Integer
Private examIDs() As String
Private savedFormula As String
Private isLoading As Boolean
Private mInstrumentID As String
Private mUserID As String

Public Property Let wInstrumentID(ByVal vNewValue As String)
    mInstrumentID = vNewValue
End Property

Public Property Let wUserID(ByVal vNewValue As String)
    mUserID = vNewValue
End Property

Private Sub Form_Load()
    setFormColors Me
    Me.Caption = "Computation Settings - " & mInstrumentID
    chkCutoff.BackColor = fraBody(1).BackColor
    chkCutoff.ForeColor = lblText(0).ForeColor
    isLoading = True
    cboType.AddItem EGFR2021_NAME
    cboType.AddItem "Simple formula"
    cboTestSex.AddItem "MALE"
    cboTestSex.AddItem "FEMALE"
    cboTestSex.ListIndex = 0
    isLoading = False
    loadExams ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If hasChanges Then
        If MsgBox("The formula was not saved. Close anyway?", vbYesNo + vbQuestion + vbDefaultButton2, "Computation Settings") = vbNo Then Cancel = 1
    End If
End Sub

Private Sub loadExams(ByVal selectID As String)
Dim cmd As New ADODB.Command
Dim rstExams As New ADODB.Recordset
Dim formulaText As String
Dim selected As Integer
Dim listPass As Integer
On Error GoTo errFound
    isLoading = True
    Set cmd.ActiveConnection = myConnection
    cmd.CommandText = "Select ExamID, DisplayName, Formula, HisExamCode, HisResultCode from tbCoLabExam where InstrumentID = ? order by DisplayName"
    cmd.Parameters.Append cmd.CreateParameter("InstrumentID", adVarChar, adParamInput, 50, mInstrumentID)
    rstExams.CursorLocation = adUseClient
    rstExams.Open cmd, , adOpenStatic, adLockReadOnly

    allCount = 0
    ReDim allIDs(rstExams.RecordCount)
    ReDim allNames(rstExams.RecordCount)
    ReDim examIDs(rstExams.RecordCount)
    cboExam.Clear
    cboCreatinine.Clear
    setGrid
    Do While Not rstExams.EOF
        allIDs(allCount) = Trim(rstExams.Fields("ExamID").Value & "")
        allNames(allCount) = Trim(rstExams.Fields("DisplayName").Value & "")
        cboCreatinine.AddItem allIDs(allCount) & " - " & allNames(allCount)
        allCount = allCount + 1
        rstExams.MoveNext
    Loop
    ' Exams with a formula come first. An exam with both LIS codes is measured, not computed
    ' (same rule as Laboratory Exams). Section exams all have code 0, so all of them are listed.
    For listPass = 1 To 2
        If allCount > 0 Then rstExams.MoveFirst
        Do While Not rstExams.EOF
            formulaText = Trim(rstExams.Fields("Formula").Value & "")
            If (listPass = 1 And Len(formulaText) > 0) Or (listPass = 2 And Len(formulaText) = 0 And _
                (Trim(rstExams.Fields("HisExamCode").Value & "") = "0" Or Trim(rstExams.Fields("HisResultCode").Value & "") = "0")) Then
                addExam Trim(rstExams.Fields("ExamID").Value & ""), Trim(rstExams.Fields("DisplayName").Value & ""), formulaText
                If examIDs(cboExam.ListCount - 1) = selectID Then selected = cboExam.ListCount - 1
            End If
            rstExams.MoveNext
        Loop
    Next listPass
    rstExams.Close
    isLoading = False

    If cboExam.ListCount > 0 Then
        cboExam.ListIndex = selected
    Else
        fraBody(1).Enabled = False
        cmdSave.Enabled = False
        cmdRemove.Enabled = False
        lblStatus.Caption = "No computed exams. Add the exam in Laboratory Exams first, with LIS Exam Code 0."
    End If
    Exit Sub
errFound:
    isLoading = False
    cmdSave.Enabled = False
    cmdRemove.Enabled = False
    MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbExclamation, "Computation Settings"
End Sub

Private Sub setGrid()
Dim ctr As Integer
With msfgResult
    .Clear
    .rows = 2
    .Cols = 4
    .TextMatrix(0, 0) = "Code"
    .TextMatrix(0, 1) = "Exam"
    .TextMatrix(0, 2) = "Computation"
    .TextMatrix(0, 3) = "Formula"
    .ColWidth(0) = .Width * 0.08
    .ColWidth(1) = .Width * 0.27
    .ColWidth(2) = .Width * 0.24
    .ColWidth(3) = .Width * 0.37
    For ctr = 0 To 3
        .ColAlignment(ctr) = flexAlignLeftCenter
    Next ctr
End With
End Sub

Private Sub addExam(ByVal mExamID As String, ByVal mName As String, ByVal mFormula As String)
Dim newRow As Integer
    examIDs(cboExam.ListCount) = mExamID
    cboExam.AddItem mExamID & " - " & mName
With msfgResult
    newRow = cboExam.ListCount
    If newRow >= .rows Then .rows = newRow + 1
    .TextMatrix(newRow, 0) = mExamID
    .TextMatrix(newRow, 1) = mName
    If Len(mFormula) = 0 Then
        .TextMatrix(newRow, 2) = "(none)"
    ElseIf IsEGFRFormula(mFormula) Then
        .TextMatrix(newRow, 2) = EGFR2021_NAME
    ElseIf InStr(1, mFormula, "FORMULA(", vbTextCompare) > 0 Then
        .TextMatrix(newRow, 2) = "HostCAL formula"
    Else
        .TextMatrix(newRow, 2) = "Simple formula"
    End If
    .TextMatrix(newRow, 3) = mFormula
End With
End Sub

Private Sub msfgResult_Click()
    If msfgResult.MouseRow > 0 And msfgResult.MouseRow <= cboExam.ListCount Then cboExam.ListIndex = msfgResult.MouseRow - 1
End Sub

Private Sub cboExam_Click()
Dim ctr As Integer
Dim creatinineID As String
Dim cutoff As Double
    If isLoading Or cboExam.ListIndex < 0 Then Exit Sub
    isLoading = True
    msfgResult.Row = cboExam.ListIndex + 1
    msfgResult.Col = 0
    msfgResult.ColSel = msfgResult.Cols - 1
    savedFormula = msfgResult.TextMatrix(cboExam.ListIndex + 1, 3)
    txtFormula.Text = savedFormula
    chkCutoff.Value = vbUnchecked
    txtCutoff.Text = ""
    cboCreatinine.ListIndex = -1
    If IsEGFRFormula(savedFormula) Then
        cboType.ListIndex = TYPE_EGFR
        creatinineID = EGFRCreatinineID(savedFormula)
        cutoff = EGFRCutoff(savedFormula)
        If cutoff > 0 Then
            chkCutoff.Value = vbChecked
            txtCutoff.Text = Format(cutoff, "0.00##")
        End If
    ElseIf Len(savedFormula) = 0 And InStr(1, cboExam.Text, "GFR", vbTextCompare) > 0 Then
        cboType.ListIndex = TYPE_EGFR
    Else
        cboType.ListIndex = TYPE_SIMPLE
    End If
    For ctr = 0 To allCount - 1
        If Len(creatinineID) > 0 Then
            If allIDs(ctr) = creatinineID Then cboCreatinine.ListIndex = ctr
        ElseIf UCase(allNames(ctr)) = "CREATININE" Then
            cboCreatinine.ListIndex = ctr
        End If
    Next ctr
    isLoading = False
    lblStatus.Caption = ""
    showType
    If Not IsEGFRFormula(savedFormula) Then refreshFormula
    refreshTest
End Sub

Private Sub cboType_Click()
    If isLoading Then Exit Sub
    showType
    If cboType.ListIndex = TYPE_SIMPLE And IsEGFRFormula(txtFormula.Text) Then txtFormula.Text = ""
    refreshFormula
End Sub

Private Sub showType()
Dim isEGFR As Boolean
    isEGFR = (cboType.ListIndex = TYPE_EGFR)
    cboCreatinine.Enabled = isEGFR
    chkCutoff.Enabled = isEGFR
    txtCutoff.Enabled = isEGFR And chkCutoff.Value = vbChecked
    txtFormula.Locked = isEGFR
    txtFormula.BackColor = IIf(isEGFR, vbButtonFace, vbWindowBackground)
    txtTestCreatinine.Enabled = isEGFR
    txtTestAge.Enabled = isEGFR
    cboTestSex.Enabled = isEGFR
    If isEGFR Then
        txtEquation.Text = EGFR2021_PLAIN
        txtEquation.ToolTipText = "Exact equation: " & EGFR2021_EQUATION
    Else
        txtEquation.ToolTipText = ""
        txtEquation.Text = "Use exam codes inside < > with + - * / ^ and parentheses, for example <12> / <13>." & vbCrLf & _
            "It follows the normal math order: parentheses first, then * and /, then + and -. The result is blank when an exam has no result." & vbCrLf & _
            "Older HostCAL formulas, for example FORMULA(4,<12>,<18>), still work."
    End If
End Sub

Private Sub cboCreatinine_Click()
    refreshFormula
End Sub

Private Sub chkCutoff_Click()
    If isLoading Then Exit Sub
    txtCutoff.Enabled = (chkCutoff.Value = vbChecked)
    If chkCutoff.Value = vbChecked And Len(txtCutoff.Text) = 0 Then txtCutoff.Text = "1.20"
    refreshFormula
End Sub

Private Sub txtCutoff_Change()
    refreshFormula
End Sub

Private Sub txtCutoff_KeyPress(KeyAscii As Integer)
    If InStr(1, "1234567890.", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then KeyAscii = 0
End Sub

Private Sub refreshFormula()
    If isLoading Then Exit Sub
    If cboType.ListIndex = TYPE_EGFR Then
        If cboCreatinine.ListIndex < 0 Then
            txtFormula.Text = ""
        Else
            txtFormula.Text = EGFRFormulaText(allIDs(cboCreatinine.ListIndex), IIf(chkCutoff.Value = vbChecked, txtCutoff.Text, ""))
        End If
    End If
    refreshTest
End Sub

Private Sub txtFormula_Change()
    If Not isLoading Then lblStatus.Caption = IIf(hasChanges, "Not saved yet.", "")
End Sub

Private Sub txtTestCreatinine_Change()
    refreshTest
End Sub

Private Sub txtTestAge_Change()
    refreshTest
End Sub

Private Sub cboTestSex_Click()
    refreshTest
End Sub

Private Sub refreshTest()
Dim testValue As String
    lblTestResult.Caption = ""
    If isLoading Or cboType.ListIndex <> TYPE_EGFR Then Exit Sub
    If Len(txtTestCreatinine.Text) = 0 Or Len(txtTestAge.Text) = 0 Or Not IsEGFRFormula(txtFormula.Text) Then Exit Sub
    testValue = EGFR2021(txtTestCreatinine.Text, "", EGFRAge("", Date, txtTestAge.Text), cboTestSex.Text, EGFRCutoff(txtFormula.Text))
    lblTestResult.Caption = IIf(Len(testValue) = 0, "(blank)", testValue)
End Sub

Private Function hasChanges() As Boolean
    hasChanges = (Trim(txtFormula.Text) <> savedFormula)
End Function

' Returns "" when the formula can be saved, otherwise what to fix.
Private Function formulaProblem() As String
Dim formulaText As String
Dim ctr As Integer
Dim closePos As Integer
Dim openCount As Integer
Dim hasHostCal As Boolean
Dim examID As String
    formulaText = Trim(txtFormula.Text)
    If cboType.ListIndex = TYPE_EGFR Then
        If cboCreatinine.ListIndex < 0 Then
            formulaProblem = "Choose the creatinine exam."
        ElseIf allIDs(cboCreatinine.ListIndex) = examIDs(cboExam.ListIndex) Then
            formulaProblem = "Creatinine cannot be the eGFR exam itself."
        ElseIf chkCutoff.Value = vbChecked And Val(txtCutoff.Text) <= 0 Then
            formulaProblem = "Enter the creatinine limit, for example 1.20."
        ElseIf Not IsEGFRFormula(formulaText) Then
            formulaProblem = "Check the creatinine limit."
        End If
        Exit Function
    End If

    If InStr(1, formulaText, "<") = 0 And Not IsNumeric(formulaText) Then
        formulaProblem = "Use at least one exam code, for example <12> / <13>."
        Exit Function
    End If
    ctr = 1
    Do While ctr <= Len(formulaText)
        If Mid(formulaText, ctr, 1) = "<" Then
            closePos = InStr(ctr, formulaText, ">")
            If closePos = 0 Then
                formulaProblem = "A code is missing its closing >."
                Exit Function
            End If
            examID = Mid(formulaText, ctr + 1, closePos - ctr - 1)
            If examID = examIDs(cboExam.ListIndex) Then
                formulaProblem = "The exam cannot use its own code " & examID & "."
                Exit Function
            ElseIf InStr(1, "|$SEX|$AGE|$SID|$DOB|", "|" & examID & "|") = 0 And Not isExamID(examID) Then
                formulaProblem = "There is no exam with code " & examID & "."
                Exit Function
            End If
            ctr = closePos
        ElseIf Mid(formulaText, ctr, 8) = "FORMULA(" And Mid(formulaText, ctr, 9) <> "FORMULA()" Then
            hasHostCal = True
            openCount = openCount + 1
            ctr = ctr + 7
        ElseIf InStr(1, "1234567890.+-*/^() " & IIf(hasHostCal, ",", ""), Mid(formulaText, ctr, 1)) = 0 Then
            formulaProblem = "Character not allowed: " & Mid(formulaText, ctr, 1)
            Exit Function
        ElseIf Mid(formulaText, ctr, 1) = "(" Then
            openCount = openCount + 1
        ElseIf Mid(formulaText, ctr, 1) = ")" Then
            openCount = openCount - 1
            If openCount < 0 Then Exit Do
        End If
        ctr = ctr + 1
    Loop
    If openCount <> 0 Then formulaProblem = "Check the parentheses."
End Function

Private Function isExamID(ByVal mExamID As String) As Boolean
Dim ctr As Integer
    For ctr = 0 To allCount - 1
        If allIDs(ctr) = mExamID And Len(mExamID) > 0 Then isExamID = True
    Next ctr
End Function

Private Sub cmdSave_Click()
Dim problem As String
    problem = formulaProblem
    If Len(problem) > 0 Then
        lblStatus.Caption = problem
    Else
        If Len(savedFormula) = 0 Then
            If MsgBox(cboExam.Text & " has no formula yet. After saving, its result is computed and can no longer be typed. Continue?", vbYesNo + vbQuestion + vbDefaultButton2, "Computation Settings") <> vbYes Then Exit Sub
        End If
        saveFormula Trim(txtFormula.Text), "Saved."
    End If
End Sub

Private Sub cmdRemove_Click()
    If Len(savedFormula) = 0 Then
        lblStatus.Caption = "This exam has no saved formula."
    ElseIf MsgBox("Remove the formula of " & cboExam.Text & "? It will no longer be computed.", vbYesNo + vbQuestion + vbDefaultButton2, "Computation Settings") = vbYes Then
        saveFormula "", "Formula removed."
    End If
End Sub

Private Sub saveFormula(ByVal mFormula As String, ByVal doneText As String)
Dim cmd As New ADODB.Command
Dim updated As Long
Dim examID As String
Dim inTrans As Boolean
Dim errText As String
On Error GoTo errFound
    examID = examIDs(cboExam.ListIndex)
    myConnection.BeginTrans
    inTrans = True
    If DBServerType = "MSSQL SERVER" Then saveHistory examID
    Set cmd.ActiveConnection = myConnection
    cmd.CommandText = "Update tbCoLabExam set Formula = ? where InstrumentID = ? and ExamID = ?"
    cmd.Parameters.Append cmd.CreateParameter("Formula", adVarChar, adParamInput, 150, mFormula)
    cmd.Parameters.Append cmd.CreateParameter("InstrumentID", adVarChar, adParamInput, 50, mInstrumentID)
    cmd.Parameters.Append cmd.CreateParameter("ExamID", adVarChar, adParamInput, 50, examID)
    cmd.Execute updated, , adCmdText + adExecuteNoRecords
    If updated = 0 Then
        myConnection.RollbackTrans
        lblStatus.Caption = "Not saved: the exam was not found."
        Exit Sub
    End If
    myConnection.CommitTrans
    inTrans = False
    loadExams examID
    lblStatus.Caption = doneText
    Exit Sub
errFound:
    errText = Err.Number & ": " & Err.Description
    On Error Resume Next
    If inTrans Then myConnection.RollbackTrans
    MsgBox "Not saved. " & errText, vbOKOnly + vbExclamation, "Computation Settings"
End Sub

' Keeps the exam as it was before the change, the same way qryUpdateExam does.
Private Sub saveHistory(ByVal mExamID As String)
Const EXAM_FIELDS As String = "InstrumentID, ExamID, InstExamName, HISExamCode, DisplayName, Active, HISResultCode, Unit, DIFFCOUNT, Dilution, FactorOP, Formula, HiloFlags, ExamNotes, ExamType, ExamTypeValues, DefaultFactor, DataFormat, PeriodRun, GlobalExamCode, SIFormat, Supplementary, LinkID, GroupName, SupplementaryHandler"
Dim cmd As New ADODB.Command
    Set cmd.ActiveConnection = myConnection
    cmd.CommandText = "Insert into tbCoLabExam_History (HDATE, HUSER, " & EXAM_FIELDS & ") " & _
        "Select GetDate(), (Select top 1 convert(varchar(15), UserID) + '-' + UserDisplay + ' (' + UserName + ')' from tbLabUsers where convert(varchar(15), UserID) = ?), " & EXAM_FIELDS & _
        " from tbCoLabExam where InstrumentID = ? and ExamID = ?"
    cmd.Parameters.Append cmd.CreateParameter("UserID", adVarChar, adParamInput, 15, mUserID)
    cmd.Parameters.Append cmd.CreateParameter("InstrumentID", adVarChar, adParamInput, 50, mInstrumentID)
    cmd.Parameters.Append cmd.CreateParameter("ExamID", adVarChar, adParamInput, 50, mExamID)
    cmd.Execute , , adCmdText + adExecuteNoRecords
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
