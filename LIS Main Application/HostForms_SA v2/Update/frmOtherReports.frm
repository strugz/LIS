VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOtherReports 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Custom Reports"
   ClientHeight    =   6180
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   8505
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6180
   ScaleWidth      =   8505
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
      Height          =   4575
      Left            =   240
      TabIndex        =   26
      Top             =   600
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   8070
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
   Begin VB.FileListBox fileList 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4290
      Left            =   240
      Pattern         =   "OR_*.RPT"
      TabIndex        =   6
      Top             =   600
      Width           =   3165
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   8640
      TabIndex        =   0
      Top             =   3480
      Width           =   3975
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Other Reports"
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
         Left            =   90
         TabIndex        =   1
         Top             =   150
         Width           =   1395
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   5685
      Index           =   0
      Left            =   0
      TabIndex        =   2
      Top             =   -240
      Width           =   8445
      Begin VB.Frame Frame1 
         Height          =   4935
         Left            =   120
         TabIndex        =   27
         Top             =   600
         Width           =   8175
         Begin VB.TextBox Text4 
            Height          =   285
            Left            =   4080
            TabIndex        =   34
            Top             =   2280
            Visible         =   0   'False
            Width           =   1935
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            ItemData        =   "frmOtherReports.frx":0000
            Left            =   4080
            List            =   "frmOtherReports.frx":0007
            TabIndex        =   33
            Top             =   2640
            Visible         =   0   'False
            Width           =   1935
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   375
            Left            =   4080
            TabIndex        =   31
            Top             =   3720
            Visible         =   0   'False
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   661
            _Version        =   393216
            Format          =   62324737
            CurrentDate     =   41417
         End
         Begin VB.ComboBox Combo1 
            Height          =   315
            Left            =   4080
            TabIndex        =   30
            Top             =   3360
            Visible         =   0   'False
            Width           =   1935
         End
         Begin VB.TextBox Text3 
            Height          =   375
            Left            =   4080
            TabIndex        =   29
            Top             =   3000
            Visible         =   0   'False
            Width           =   1935
         End
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   375
            Left            =   4080
            TabIndex        =   32
            Top             =   4080
            Visible         =   0   'False
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   661
            _Version        =   393216
            CustomFormat    =   "MM/dd/yyyy hh:mm"
            Format          =   63045635
            CurrentDate     =   41417
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid2 
            Height          =   4575
            Left            =   3840
            TabIndex        =   28
            Top             =   240
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   8070
            _Version        =   393216
            ForeColor       =   0
            Rows            =   0
            Cols            =   1
            FixedRows       =   0
            FixedCols       =   0
            ForeColorFixed  =   16777215
            GridColor       =   -2147483641
            GridColorFixed  =   0
            GridLinesFixed  =   1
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
            _Band(0).Cols   =   1
         End
      End
      Begin VB.Frame fraSel2 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         Height          =   405
         Left            =   4290
         TabIndex        =   15
         Top             =   3000
         Visible         =   0   'False
         Width           =   3135
         Begin VB.ComboBox cboSelection2 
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
            Left            =   900
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Selection:"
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
            Index           =   6
            Left            =   60
            TabIndex        =   21
            Top             =   60
            Width           =   705
         End
      End
      Begin VB.Frame fraSel1 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         Height          =   405
         Left            =   4290
         TabIndex        =   14
         Top             =   2500
         Visible         =   0   'False
         Width           =   3135
         Begin VB.ComboBox cboSelection1 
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
            Left            =   900
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Selection:"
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
            Index           =   5
            Left            =   60
            TabIndex        =   20
            Top             =   60
            Width           =   705
         End
      End
      Begin VB.Frame fraText2 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         Height          =   405
         Left            =   4290
         TabIndex        =   13
         Top             =   2000
         Visible         =   0   'False
         Width           =   3135
         Begin VB.TextBox Text2 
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
            Left            =   900
            TabIndex        =   23
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Text:"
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
            Index           =   4
            Left            =   60
            TabIndex        =   19
            Top             =   60
            Width           =   360
         End
      End
      Begin VB.Frame fraText1 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         Height          =   405
         Left            =   4290
         TabIndex        =   12
         Top             =   1500
         Visible         =   0   'False
         Width           =   3135
         Begin VB.TextBox Text1 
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
            Left            =   900
            TabIndex        =   22
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Text:"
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
            Left            =   60
            TabIndex        =   18
            Top             =   60
            Width           =   360
         End
      End
      Begin VB.Frame fraDate2 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         Height          =   405
         Left            =   4290
         TabIndex        =   9
         Top             =   1000
         Visible         =   0   'False
         Width           =   3135
         Begin MSComCtl2.DTPicker dtpDate2 
            Height          =   315
            Left            =   900
            TabIndex        =   16
            Top             =   240
            Width           =   2175
            _ExtentX        =   3836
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
            CustomFormat    =   "MM/dd/yyyy HH:mm"
            Format          =   33161219
            CurrentDate     =   38453
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Date/Time"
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
            Left            =   60
            TabIndex        =   17
            Top             =   90
            Width           =   705
         End
      End
      Begin VB.Frame fraDate1 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   405
         Left            =   4290
         TabIndex        =   8
         Top             =   840
         Visible         =   0   'False
         Width           =   3135
         Begin MSComCtl2.DTPicker dtpDate1 
            Height          =   315
            Left            =   900
            TabIndex        =   10
            Top             =   360
            Width           =   2175
            _ExtentX        =   3836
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
            CustomFormat    =   "MM/dd/yyyy HH:mm"
            Format          =   62849027
            CurrentDate     =   38453
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Date/Time:"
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
            Left            =   60
            TabIndex        =   11
            Top             =   360
            Width           =   750
         End
      End
      Begin VB.Label lbltext 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Select Report:"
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
         Left            =   120
         TabIndex        =   7
         Top             =   300
         Width           =   1020
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   675
      Index           =   1
      Left            =   0
      TabIndex        =   3
      Top             =   5490
      Width           =   8445
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   375
         Left            =   6210
         TabIndex        =   5
         Top             =   180
         Width           =   1215
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print..."
         Height          =   375
         Left            =   4950
         TabIndex        =   4
         Top             =   180
         Width           =   1215
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   495
      Left            =   840
      TabIndex        =   35
      Top             =   2160
      Width           =   495
   End
End
Attribute VB_Name = "frmOtherReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private xuserid
Private xworkstationid
Private mClass As New HostForms_SA.ClassForms

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()

Dim introws As Integer
Dim mPassParam() As String
Dim b As Integer
Dim strtemp As String

strtemp = ""
With MSHFlexGrid2

    If .Cols = 0 Then
        MsgBox "No parameters"
    Else
    'Dim a(introws = 0 To .Rows) As String
    
    '    For b = 0 To .Rows - 1
    '        If b = 0 Then
        strtemp = .TextMatrix(b, 6)
    '        Else
    '            strtemp = strtemp & "|" & .TextMatrix(b, 4)
    '        End If
    '    Next
        mPassParam() = Split(strtemp, "|")
        OpenMainReport2 .TextMatrix(0, 3), mPassParam()
    '    "", "01/01/2013", "05/31/2013", "1", "asdf", "asdf"
    ShowReportViewer False, "asdf", False, "asdf", 1, "adsf", False, False = True
    
    End If
    
End With


End Sub

Private Sub DTPicker1_Change()
With MSHFlexGrid2
.TextMatrix(.Row, .Col) = DTPicker1.Value

End With
End Sub

Private Sub DTPicker2_Change()
With MSHFlexGrid2
.TextMatrix(.Row, .Col) = DTPicker2.Value


End With

End Sub

Private Sub fileList_Click()
    fraDate1.Visible = False
    fraDate2.Visible = False
    fraText1.Visible = False
    fraText2.Visible = False
    fraSel1.Visible = False
    fraSel2.Visible = False
    setParameters fileList.FileName
End Sub

Public Sub FlexGridColumnColor(flexgrid As MSHFlexGrid, ByVal lngColumn As Long, ByVal lngColor As Long)
    Dim lngPrevCol As Long
    Dim lngPrevColSel As Long
    Dim lngPrevRow As Long
    Dim lngPrevRowSel As Long
    Dim lngPrevFillStyle As Long
    If lngColumn > flexgrid.Cols - 1 Then
        Exit Sub
    End If
    lngPrevCol = flexgrid.Col
    lngPrevRow = flexgrid.Row
    lngPrevColSel = flexgrid.ColSel
    lngPrevRowSel = flexgrid.RowSel
    lngPrevFillStyle = flexgrid.FillStyle
    flexgrid.Col = lngColumn
    flexgrid.Row = flexgrid.FixedRows
    flexgrid.ColSel = lngColumn
    flexgrid.RowSel = flexgrid.Rows - 1
    flexgrid.FillStyle = flexFillRepeat
    flexgrid.CellBackColor = lngColor
    flexgrid.Col = lngPrevCol
    flexgrid.Row = lngPrevRow
    flexgrid.ColSel = lngPrevColSel
    flexgrid.RowSel = lngPrevRowSel
    flexgrid.FillStyle = lngPrevFillStyle
End Sub
Private Sub Form_Load()
    setFormColors Me

    fraDate1.BackColor = fraBody(0).BackColor
    fraDate2.BackColor = fraBody(0).BackColor
    fraText1.BackColor = fraBody(0).BackColor
    fraText2.BackColor = fraBody(0).BackColor
    fraSel1.BackColor = fraBody(0).BackColor
    fraSel2.BackColor = fraBody(0).BackColor
    With fileList
        .Pattern = "MISC_*.rpt"
        .Path = App.Path & "\Reports\" & DBServerType
    End With
    If fileList.ListCount > 0 Then fileList.ListIndex = 0
    Dim rs As ADODB.Recordset
    Set rs = myConnection.Execute("select distinct reportid, ReportFile, name from tbReportManager")
    Set MSHFlexGrid1.Recordset = rs
    MSHFlexGrid1.TextArray(2) = "File Name"
    MSHFlexGrid1.ColWidth(0) = 0
    MSHFlexGrid1.ColWidth(1) = 0
    MSHFlexGrid1.ColWidth(2) = MSHFlexGrid1.Width - 65
     MSHFlexGrid1.ColWidth(3) = 0
    MSHFlexGrid1.ColWidth(4) = 0
     MSHFlexGrid1.ColWidth(5) = 0
     MSHFlexGrid1.RowHeight(-1) = 325
     
     With MSHFlexGrid2
     
     .ColWidth(0) = MSHFlexGrid2.Width / 2 - 100
     
     .ColWidth(1) = MSHFlexGrid2.Width / 2
     .RowHeight(-1) = 325
     
     End With
    
End Sub

Private Sub setParameters(mReport As String)
Dim arrValues() As String
Dim mTop As Integer
Dim ctr As Integer
Dim rstSelection As ADODB.Recordset
Dim tempRptName As String
Dim tempCtr As Integer
Dim tempLabel As String
mTop = 500
tempRptName = Replace(mReport, ".rpt", "")
If InStr(1, tempRptName, "_") > 0 Then
    arrValues = Split(tempRptName, "_")
    tempCtr = UBound(arrValues)
    If UBound(arrValues) > 1 Then
        For ctr = 2 To UBound(arrValues)
            tempLabel = Mid(arrValues(ctr), 3)
            Select Case Left(arrValues(ctr), 2)
                Case "D1"
                    fraDate1.Visible = True
                    fraDate1.Top = mTop
                    dtpDate1.Value = Now
                    If Len(Trim(tempLabel)) > 0 Then lblText(0).Caption = tempLabel
                Case "D2"
                    fraDate2.Visible = True
                    fraDate2.Top = mTop
                    dtpDate2.Value = Now
                    If Len(Trim(tempLabel)) > 0 Then lblText(1).Caption = tempLabel
                Case "T1"
                    fraText1.Visible = True
                    fraText1.Top = mTop
                    If Len(Trim(tempLabel)) > 0 Then lblText(2).Caption = tempLabel
                Case "T2"
                    fraText2.Visible = True
                    fraText2.Top = mTop
                    If Len(Trim(tempLabel)) > 0 Then lblText(3).Caption = tempLabel
                Case "S1"
                    fraSel1.Visible = True
                    fraSel1.Top = mTop
                    setList cboSelection1, "S1"
                    If Len(Trim(tempLabel)) > 0 Then lblText(4).Caption = tempLabel
                Case "S2"
                    fraSel2.Visible = True
                    fraSel2.Top = mTop
                    setList cboSelection2, "S2"
                    If Len(Trim(tempLabel)) > 0 Then lblText(5).Caption = tempLabel
            End Select
            mTop = mTop + 450
        Next ctr
    End If
End If
End Sub

Private Sub setList(myCbo As ComboBox, mParam As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_GetSelValues '" & mParam & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    With myCbo
        myCbo.Clear
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("Values").Value
            rstTemp.MoveNext
        Loop
    End With
End If
End Sub

Private Sub MSHFlexGrid1_Click()
MSHFlexGrid1_DblClick
End Sub

Private Sub MSHFlexGrid1_DblClick()
hidetxt
Dim a As Integer

displaydata

End Sub

Private Sub displaydata()
Dim rs As New ADODB.Recordset
Dim rs2 As New ADODB.Recordset
Dim i As Integer
Dim a As Integer
Set rs = myConnection.Execute("select label,Selection, DefaultVal,ReportFile,visible, lock from tbReportManager where reportid = '" & MSHFlexGrid1.TextMatrix(MSHFlexGrid1.Row, 0) & "'")
Set rs2 = myConnection.Execute("select * from tbreportmanager where reportid = '" & MSHFlexGrid1.TextMatrix(MSHFlexGrid1.Row, 0) & "'")
If rs.EOF = False Then
    Set MSHFlexGrid2.Recordset = rs
   
    With MSHFlexGrid2

        .Cols = .Cols + 1
        .ColAlignment = 0
        
        For i = 0 To MSHFlexGrid2.Rows - 1
         If MSHFlexGrid2.TextMatrix(i, 4) = "q" Then
                
             .RowHeight(i) = 0
                
                Else
        For a = 0 To rs.RecordCount - 1
         
        
            Select Case .TextMatrix(a, 1)
                Case "Date"
                    If .TextMatrix(a, 2) = "Last Day of the month" Then
                        .TextMatrix(a, 6) = Format(Format(Date, "mm") & "/" & getlastday(Date) & "/" & Format(Date, "yyyy"), "mm/dd/yyyy")
                    ElseIf .TextMatrix(a, 2) = "1st Day of the month" Then
                        .TextMatrix(a, 6) = Format(Trim(Format(Date, "mm") & "/" & "1" & "/" & Format(Date, "yyyy")), "mm/dd/yyyy")
                    ElseIf .TextMatrix(a, 2) = "Now @ 0hr" Then
                        .TextMatrix(a, 6) = Date & " 00:00:00"
                    ElseIf .TextMatrix(a, 2) = "Now @ 23:59" Then
                        .TextMatrix(a, 6) = Date & " 23:59"
                    Else
                        .TextMatrix(a, 6) = .TextMatrix(a, 2)
                    End If
                Case "Global Variable"
                    If .TextMatrix(a, 2) = "<login>" Then
                        .TextMatrix(a, 6) = mClass.showLogin(False, "LOGIN", False, True)
                    ElseIf .TextMatrix(a, 2) = "<userid>" Then
                        .TextMatrix(a, 6) = xuserid
                    ElseIf .TextMatrix(a, 2) = "<workstationid>" Then
                        .TextMatrix(a, 6) = xworkstationid
                    End If
                
                
            End Select
        Next
        .ColWidth(0) = 1700
        .ColWidth(2) = 0
        .ColWidth(1) = 0
        .ColWidth(3) = 0
        .ColWidth(4) = 0
        .ColWidth(5) = 0
        .ColWidth(6) = 2000
         
        .RowHeight(-1) = 325
        
        End If
        Next i
    End With
    
    For i = 0 To MSHFlexGrid2.Rows - 1
        MSHFlexGrid2.Col = 0
        MSHFlexGrid2.Row = i
        MSHFlexGrid2.CellForeColor = vbWhite
        MSHFlexGrid2.Font.Bold = True
    Next
    
    Call FlexGridColumnColor(MSHFlexGrid2, 0, vbBlue)
Else
    MSHFlexGrid2.Cols = 0
End If
End Sub

Private Sub hidetxt()
Text3.Visible = False
Combo1.Visible = False
DTPicker1.Visible = False
DTPicker2.Visible = False

End Sub

Private Sub msfglabelenter()
On Error Resume Next
If MSHFlexGrid2.Col = 0 Then

Else

If MSHFlexGrid2.TextMatrix(MSHFlexGrid2.Row, 5) = "þ" Then
Text3.Visible = False
Text4.Visible = False
Combo2.Visible = False
Combo1.Visible = False
DTPicker1.Visible = False
DTPicker2.Visible = False


Else




If MSHFlexGrid2.TextMatrix(MSHFlexGrid2.Row, 1) = "Text" Then

With MSHFlexGrid2
.Col = 6
Text3.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
Text3.Text = .TextMatrix(.Row, .Col)
Text3.Visible = True

End With


ElseIf MSHFlexGrid2.TextMatrix(MSHFlexGrid2.Row, 1) = "Selection" Then

With MSHFlexGrid2
.Col = 6
Combo1.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
Combo1.Text = .TextMatrix(.Row, .Col)
Combo1.Visible = True
End With

ElseIf MSHFlexGrid2.TextMatrix(MSHFlexGrid2.Row, 1) = "Date" Then
With MSHFlexGrid2

.Col = 6

DTPicker1.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
DTPicker1.Value = .TextMatrix(.Row, .Col)

DTPicker1.Visible = True

End With
ElseIf MSHFlexGrid2.TextMatrix(MSHFlexGrid2.Row, 1) = "Date Time" Then

With MSHFlexGrid2
.Col = 6
DTPicker2.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
DTPicker2.Value = .TextMatrix(.Row, .Col)
DTPicker2.Visible = True
End With

ElseIf MSHFlexGrid2.TextMatrix(MSHFlexGrid2.Row, 1) = "Global Variable" Then
With MSHFlexGrid2
.Col = 6
Text3.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
Text3.Text = .TextMatrix(.Row, .Col)
Text3.Visible = True
End With
End If
End If

End If
End Sub
Public Function getlastday(dtdate As Date)
Dim strDays As String
dtdate = Format(dtdate, "mm/yyyy")
dtdate = DateAdd("m", 1, dtdate)
strDays = Day(dtdate - 1)
getlastday = strDays

End Function

Private Sub MSHFlexGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
displaydata
hidetxt

End If
End Sub

Private Sub MSHFlexGrid2_Click()
MSHFlexGrid2.Row = MSHFlexGrid2.Row
msfglabelenter


End Sub

Private Sub MSHFlexGrid2_LeaveCell()
Text3.Visible = False
Combo1.Visible = False
DTPicker1.Visible = False
DTPicker2.Visible = False
Text4.Visible = False
Combo2.Visible = False

End Sub

Private Sub Text3_Change()
With MSHFlexGrid2
.TextMatrix(.Row, .Col) = Text3.Text
End With
End Sub



Public Property Let varuserid(ByVal vNewValue As String)
xuserid = vNewValue

End Property



Public Property Let varworkstationid(ByVal vNewValue As String)
xworkstationid = vNewValue

End Property
