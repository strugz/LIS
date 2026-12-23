VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMiscReportViewer 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Miscellaneous Forms"
   ClientHeight    =   3045
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7005
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3045
   ScaleWidth      =   7005
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraLoading 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   3075
      Left            =   0
      TabIndex        =   6
      Top             =   -60
      Width           =   7005
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Loading..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   7
         Top             =   210
         Width           =   6765
      End
   End
   Begin VB.ComboBox cboSelection 
      Height          =   315
      Left            =   7350
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1770
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtSelectText 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   7320
      TabIndex        =   2
      Top             =   1290
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "View"
      Default         =   -1  'True
      Height          =   2955
      Left            =   5640
      TabIndex        =   1
      Top             =   30
      Width           =   1365
   End
   Begin MSComCtl2.DTPicker dtpDate 
      Height          =   375
      Left            =   7350
      TabIndex        =   4
      Top             =   360
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   661
      _Version        =   393216
      Format          =   149291009
      CurrentDate     =   41417
   End
   Begin MSComCtl2.DTPicker dtpDateTime 
      Height          =   375
      Left            =   7380
      TabIndex        =   5
      Top             =   840
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "MM/dd/yyyy HH:mm"
      Format          =   149291011
      CurrentDate     =   41417
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgReports 
      Height          =   2985
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   5595
      _ExtentX        =   9869
      _ExtentY        =   5265
      _Version        =   393216
      Rows            =   3
      FixedCols       =   0
      ForeColorFixed  =   0
      GridColor       =   -2147483634
      GridColorFixed  =   -2147483633
      GridColorUnpopulated=   16777215
      FocusRect       =   0
      HighLight       =   2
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "frmMiscReportViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim yLocalVariables As String
Dim yLocalValues As String
Dim yFormName As String
Dim yControlName As String
Dim ActivateCount As Integer

Public Property Let wLocalVariables(ByVal vNewValue As String)
    yLocalVariables = vNewValue
End Property

Public Property Let wLocalValues(ByVal vNewValue As String)
    yLocalValues = vNewValue
End Property

Public Property Let wFormName(ByVal vNewValue As String)
    yFormName = vNewValue
End Property

Public Property Let wControlName(ByVal vNewValue As String)
    yControlName = vNewValue
End Property

Private Sub OpenMiscReport(InitialLoad As Boolean)
Dim rstReport As ADODB.Recordset
Dim rstValues As ADODB.Recordset
Dim tempStr As String
Dim mFileStream As New ADODB.Stream
Dim arrFN() As String
Dim arrFV() As String
Dim arrParam1() As String
Dim arrParam2() As String
Dim arrValues() As String
arrFN = Split(yLocalVariables, "|")
arrFV = Split(yLocalValues, "|")
Dim tempFileName As String
Dim tempFilePath As String
Dim tempCaption As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim tempvalue As String
Dim HasVisible As Boolean
On Error GoTo errFound
HasVisible = False
tempStr = ""
Set rstReport = myConnection.Execute("sp_GetMiscReports '" & yFormName & "','" & yControlName & "'")
If rstReport.RecordCount > 0 Then
    rstReport.MoveFirst
    SetValues rstReport.Fields("ReportParameters").Value
    If mFileStream.State = adStateOpen Then mFileStream.Close
    With mFileStream
        .Type = adTypeBinary
        .Open
        .Write rstReport.Fields("ReportFile").Value
        tempFileName = rstReport.Fields("ReportName").Value & ""
        tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & tempFileName
        tempCaption = rstReport.Fields("ReportName").Value & ""
        .SaveToFile tempFilePath, adSaveCreateOverWrite
        .Close
    End With
    Me.Caption = rstReport.Fields("ReportName").Value & ""
    arrParam1 = Split(rstReport.Fields("ReportParameters").Value, vbCr)
    If UBound(arrParam1) >= 0 Then
        ReDim arrValues(UBound(arrParam1))
        For ctr = 0 To msfgReports.Rows - 2
            arrValues(ctr) = msfgReports.TextMatrix(ctr + 1, 6)
            If msfgReports.TextMatrix(ctr + 1, 4) = "TRUE" Then HasVisible = True
        Next ctr
    Else
        HasVisible = False
        ReDim arrValues(1)
    End If
    If InitialLoad Then
        If Not HasVisible Then
            fraLoading.Visible = True
            OpenMainReport2 tempFilePath, arrValues
            ShowReportViewer False, tempCaption, False, "", 1, "", True, False
        Else
            fraLoading.Visible = False
        End If
        ActivateCount = ActivateCount + 1
    Else
        ActivateCount = ActivateCount + 1
        fraLoading.Visible = False
        OpenMainReport2 tempFilePath, arrValues
        ShowReportViewer False, tempCaption, False, "", 1, "", True, False
    End If
    Set Report = Nothing
End If
errFound:
If Err.Number <> 0 Then
    MsgBox Err.Number & ":" & Err.Description, vbInformation + vbOKOnly, "Error"
End If
Set rstReport = Nothing
Set rstValues = Nothing
End Sub

Private Sub cboSelection_Change()
cboSelection_Click
End Sub

Private Sub cboSelection_Click()
msfgReports.TextMatrix(msfgReports.row, 6) = cboSelection.text
End Sub

Private Sub cmdPrint_Click()
    OpenMiscReport False
    If ActivateCount > 0 Then Unload Me
End Sub

Private Sub dtpDate_Change()
dtpDate_Click
End Sub

Private Sub dtpDate_Click()
msfgReports.TextMatrix(msfgReports.row, 6) = dtpDate.Value
End Sub

Private Sub dtpDateTime_Change()
dtpDateTime_Click
End Sub

Private Sub dtpDateTime_Click()
msfgReports.TextMatrix(msfgReports.row, 6) = dtpDateTime.Value
End Sub

Private Sub Form_Activate()
If ActivateCount = 0 Then
    OpenMiscReport True
Else
    Unload Me
End If
End Sub

Private Sub Form_Load()
'Dim mStart As Long
'mStart = Timer
'Do While Me.Visible = False Or CInt(Timer - mStart) >= 10
'
'Loop
ActivateCount = 0

'OpenMiscReport True
'Unload Me
End Sub

Private Sub SetValues(mParam As String)
Dim arrRowVal() As String
Dim arrColVal() As String
Dim ctrRow As Integer
Dim ctrCol As Integer
Dim mRowHeight As Integer
Dim ctr2 As Integer
Dim tempvalue As String
Dim tempStr As String
Dim arrFN() As String
Dim arrFV() As String
Dim StartTime As Long
arrFN = Split(yLocalVariables, "|")
arrFV = Split(yLocalValues, "|")
With msfgReports
    arrRowVal = Split(mParam, vbCr)
    .Rows = UBound(arrRowVal) + 2
    mRowHeight = 315
    For ctrRow = 1 To UBound(arrRowVal) + 1
        arrColVal = Split(arrRowVal(ctrRow - 1), "|")
        .Cols = UBound(arrColVal) + 2
        If arrColVal(4) <> "TRUE" Then
            .RowHeight(ctrRow) = 0
        Else
            .RowHeight(ctrRow) = 315
            mRowHeight = mRowHeight + 315
        End If
        For ctrCol = 0 To UBound(arrColVal)
            .TextMatrix(ctrRow, ctrCol) = arrColVal(ctrCol)
        Next ctrCol
        tempvalue = ""
        Select Case .TextMatrix(ctrRow, 2)
            Case "Form Values"
                For ctr2 = 0 To UBound(arrFN)
                    If .TextMatrix(ctrRow, 3) = arrFN(ctr2) Then
'                        If Len(arrFV(ctr2)) > 254 Then
'                            tempStr = myConnection.Execute("Select NEWID() as MYID").Fields("MYID").Value & ""
'                            tempStr = Replace(Trim(tempStr), "{", "")
'                            tempStr = Replace(tempStr, "}", "")
'                            tempStr = Replace(tempStr, "-", "")
'                            myConnection.Execute "Delete From tbTransientValues where WorkStationName = HOST_NAME() "
'                            myConnection.Execute "Insert INTO tbTransientValues (WorkStationName,RefCode,Value) VALUES(HOST_NAME(),'" & tempStr & "','" & arrFV(ctr2) & "')"
'                            tempvalue = tempStr
'                            tempStr = ""
'                        Else
                            tempvalue = arrFV(ctr2)
                            Exit For
'                        End If
                    End If
                Next ctr2
            Case "Date"
                If .TextMatrix(ctrRow, 3) = "Now @ 0hr" Then
                    tempvalue = Date & " 00:00"
                ElseIf .TextMatrix(ctrRow, 3) = "Now @ 23:59" Then
                    tempvalue = Date & " 23:59"
                Else
                    tempvalue = Format(Now, "mm/dd/yyyy HH:mm")
                End If
            Case "Date Time"
                If .TextMatrix(ctrRow, 3) = "Last Day of the month" Then
                    tempvalue = Format(Format(Date, "mm") & "/" & getlastday(Date) & "/" & Format(Date, "yyyy"), "mm/dd/yyyy")
                ElseIf .TextMatrix(ctrRow, 3) = "1st Day of the month" Then
                    tempvalue = Format(Trim(Format(Date, "mm") & "/" & "1" & "/" & Format(Date, "yyyy")), "mm/dd/yyyy")
                ElseIf .TextMatrix(ctrRow, 3) = "Now @ 0hr" Then
                    tempvalue = Date & " 00:00"
                ElseIf .TextMatrix(ctrRow, 3) = "Now @ 23:59" Then
                    tempvalue = Date & " 23:59"
                Else
                    tempvalue = Format(Now, "mm/dd/yyyy HH:mm")
                End If
            Case Else
                tempvalue = ""
        End Select
        .TextMatrix(ctrRow, 6) = tempvalue
        .Col = ctrCol
        .row = ctrRow
        .CellAlignment = 1
    Next ctrRow
    
    
    
    .height = mRowHeight + 500
    frmMiscReportViewer.height = .height
    cmdPrint.height = Me.ScaleHeight
    .Top = 0
    cmdPrint.Top = 0
    .RowHeight(0) = 315
    
    .ColWidth(0) = 0
    .ColWidth(1) = (.Width * 0.5) - 50
    .ColWidth(2) = 0
    .ColWidth(3) = 0
    .ColWidth(4) = 0
    .ColWidth(5) = 0
    .ColWidth(6) = (.Width * 0.5) - 50
    .TextMatrix(0, 1) = "Parameter"
    .TextMatrix(0, 6) = "Value"
End With
End Sub

Public Function getlastday(dtdate As Date) As String

    Dim strDays As String
    dtdate = Format(dtdate, "mm/yyyy")
    dtdate = DateAdd("m", 1, dtdate)
    strDays = Day(dtdate - 1)
    getlastday = strDays

End Function

Private Sub msfgReports_Click()
    msfgReports_EnterCell
End Sub

Private Sub msfgReports_EnterCell()
With msfgReports
    Select Case .TextMatrix(.row, 2)
        Case "Date"
            txtSelectText.Visible = False
            cboSelection.Visible = False
            dtpDate.Visible = True
            dtpDateTime.Visible = False
            .Col = 6
            dtpDate.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
            dtpDate.Value = .TextMatrix(.row, 6)
        Case "Date Time"
            txtSelectText.Visible = False
            cboSelection.Visible = False
            dtpDate.Visible = False
            dtpDateTime.Visible = True
            .Col = 6
            dtpDateTime.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
            dtpDateTime.Value = .TextMatrix(.row, 6)
        Case "Selection"
            txtSelectText.Visible = False
            cboSelection.Visible = True
            dtpDate.Visible = False
            dtpDateTime.Visible = False
            fillCboSelection .TextMatrix(.row, 3)
            .Col = 6
            cboSelection.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        Case "Text"
            txtSelectText.Visible = True
            cboSelection.Visible = False
            dtpDate.Visible = False
            dtpDateTime.Visible = False
            .Col = 6
            txtSelectText.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
            txtSelectText.text = .TextMatrix(.row, 6)
        Case Else
            txtSelectText.Visible = False
            cboSelection.Visible = False
            dtpDate.Visible = False
            dtpDateTime.Visible = False
    End Select
    .Col = 0
    .ColSel = 6
End With
End Sub

Private Sub fillCboSelection(mSelType As String)
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbSelectionValues where selType = '" & mSelType & "'")
cboSelection.Clear
cboSelection.AddItem ""
Do Until rs.EOF
    cboSelection.AddItem rs("SelValues")
    rs.MoveNext
Loop
End Sub

Private Sub txtSelectText_Change()
msfgReports.TextMatrix(msfgReports.row, 6) = txtSelectText.text
End Sub
