VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmOtherReports 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "LMS Reports"
   ClientHeight    =   6015
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   8205
   BeginProperty Font 
      Name            =   "Arial"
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
   ScaleHeight     =   6015
   ScaleWidth      =   8205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   465
      Left            =   6540
      TabIndex        =   8
      Top             =   5490
      Width           =   1605
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   9420
      TabIndex        =   9
      Top             =   3390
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
         TabIndex        =   10
         Top             =   150
         Width           =   1395
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1275
      Index           =   0
      Left            =   10710
      TabIndex        =   11
      Top             =   1500
      Width           =   3945
      Begin VB.Frame fraSel2 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4290
         TabIndex        =   21
         Top             =   3000
         Visible         =   0   'False
         Width           =   3135
         Begin VB.ComboBox cboSelection2 
            Height          =   330
            Left            =   900
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Selection:"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Index           =   6
            Left            =   60
            TabIndex        =   27
            Top             =   60
            Width           =   705
         End
      End
      Begin VB.Frame fraSel1 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4290
         TabIndex        =   20
         Top             =   2500
         Visible         =   0   'False
         Width           =   3135
         Begin VB.ComboBox cboSelection1 
            Height          =   330
            Left            =   900
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Selection:"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Index           =   5
            Left            =   60
            TabIndex        =   26
            Top             =   60
            Width           =   705
         End
      End
      Begin VB.Frame fraText2 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4290
         TabIndex        =   19
         Top             =   2000
         Visible         =   0   'False
         Width           =   3135
         Begin VB.TextBox Text2 
            Height          =   315
            Left            =   900
            TabIndex        =   29
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Text:"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Index           =   4
            Left            =   60
            TabIndex        =   25
            Top             =   60
            Width           =   360
         End
      End
      Begin VB.Frame fraText1 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4290
         TabIndex        =   18
         Top             =   1500
         Visible         =   0   'False
         Width           =   3135
         Begin VB.TextBox Text1 
            Height          =   315
            Left            =   900
            TabIndex        =   28
            Top             =   30
            Width           =   2145
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Text:"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Index           =   3
            Left            =   60
            TabIndex        =   24
            Top             =   60
            Width           =   360
         End
      End
      Begin VB.Frame fraDate2 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "fraDate2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4290
         TabIndex        =   15
         Top             =   1000
         Visible         =   0   'False
         Width           =   3135
         Begin MSComCtl2.DTPicker dtpDate2 
            Height          =   315
            Left            =   900
            TabIndex        =   22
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
            Format          =   63766531
            CurrentDate     =   38453
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Date/Time"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Index           =   1
            Left            =   60
            TabIndex        =   23
            Top             =   90
            Width           =   705
         End
      End
      Begin VB.Frame fraDate1 
         BackColor       =   &H006B4B01&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4290
         TabIndex        =   14
         Top             =   840
         Visible         =   0   'False
         Width           =   3135
         Begin MSComCtl2.DTPicker dtpDate1 
            Height          =   315
            Left            =   900
            TabIndex        =   16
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
            Format          =   63766531
            CurrentDate     =   38453
         End
         Begin VB.Label lbltext 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "Date/Time:"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Index           =   0
            Left            =   60
            TabIndex        =   17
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
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   120
         TabIndex        =   13
         Top             =   300
         Width           =   1020
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   675
      Index           =   1
      Left            =   10200
      TabIndex        =   12
      Top             =   4680
      Width           =   8445
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5475
      Left            =   30
      TabIndex        =   33
      Top             =   -60
      Width           =   8175
      Begin VB.Frame fraNotes 
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   765
         Left            =   3870
         TabIndex        =   36
         Top             =   540
         Visible         =   0   'False
         Width           =   3195
         Begin VB.Label lblNotes 
            BackColor       =   &H0000FFFF&
            Caption         =   "Notes"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   675
            Left            =   0
            TabIndex        =   37
            Top             =   60
            Visible         =   0   'False
            Width           =   2325
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "View"
         Default         =   -1  'True
         Height          =   465
         Left            =   3840
         TabIndex        =   7
         Top             =   4920
         Width           =   1395
      End
      Begin VB.TextBox txtSelectText 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   4080
         TabIndex        =   3
         Top             =   3000
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.ComboBox cboSelection 
         Height          =   330
         Left            =   4080
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   3390
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.TextBox Text4 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   4080
         TabIndex        =   2
         Top             =   2520
         Visible         =   0   'False
         Width           =   1935
      End
      Begin MSComCtl2.DTPicker dtpDate 
         Height          =   375
         Left            =   4080
         TabIndex        =   5
         Top             =   3720
         Visible         =   0   'False
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         Format          =   63766529
         CurrentDate     =   41417
      End
      Begin MSComCtl2.DTPicker dtpDateTime 
         Height          =   375
         Left            =   4080
         TabIndex        =   6
         Top             =   4080
         Visible         =   0   'False
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         CustomFormat    =   "MM/dd/yyyy HH:mm"
         Format          =   63766531
         CurrentDate     =   41417
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgParameter 
         Height          =   4275
         Left            =   3840
         TabIndex        =   1
         Top             =   660
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   7541
         _Version        =   393216
         ForeColor       =   0
         Rows            =   0
         Cols            =   1
         FixedRows       =   0
         FixedCols       =   0
         ForeColorFixed  =   16777215
         GridColor       =   14737632
         GridColorFixed  =   0
         FocusRect       =   0
         HighLight       =   0
         GridLinesFixed  =   1
         ScrollBars      =   0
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
         _Band(0).Cols   =   1
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgReports 
         Height          =   4815
         Left            =   30
         TabIndex        =   0
         Top             =   630
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   8493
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
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "PARAMETERS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3840
         TabIndex        =   35
         Top             =   210
         Width           =   4275
      End
      Begin VB.Label Label2 
         Caption         =   "SELECT REPORT"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   34
         Top             =   210
         Width           =   1965
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10440
      TabIndex        =   32
      Top             =   2130
      Width           =   495
   End
End
Attribute VB_Name = "frmOtherReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private xuserid As String
Private xRights As String
Private xworkstationid As String
Private xTrans As String
Private xReportID As String
Private xCaption As String
Private mClass As New HostForms2_SA.ClassForms

Private Sub cboSelection_Click()
With msfgParameter
    .TextMatrix(.row, 6) = cboSelection.text
End With
End Sub

Private Sub cboSelection_LostFocus()
    cboSelection.Visible = False
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
Dim introws As Integer
Dim mPassParam() As String
Dim b As Integer
Dim strTemp As String
Dim tempFilePath As String
Dim tempFileName As String
Dim tempCaption As String
Dim rstTemp As ADODB.Recordset
Dim mFileStream As New ADODB.Stream
tempFilePath = ""
tempCaption = ""
Set rstTemp = myConnection.Execute("sp_ReportsCustom_GetBinary '" & xReportID & "'")
If rstTemp.RecordCount > 0 Then
    If Trim(rstTemp.Fields("ReportFile").Value & "") = Trim(rstTemp.Fields("Name").Value & "") Then
        If mFileStream.State = adStateOpen Then mFileStream.Close
        With mFileStream
            .Type = adTypeBinary
            .Open
            .Write rstTemp.Fields("RptFile").Value
            tempFileName = rstTemp.Fields("ReportFile").Value & "." & rstTemp.Fields("FileType").Value
            tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & tempFileName
            tempCaption = rstTemp.Fields("Name").Value & ""
            .SaveToFile tempFilePath, adSaveCreateOverWrite
            .Close
        End With
    End If
    strTemp = ""
    With msfgParameter
            If .Rows = 0 Then
                 MsgBox "No parameters"
            Else
                For b = 0 To .Rows - 1
                    If b = 0 Then
                        strTemp = .TextMatrix(b, 6)
                    Else
                        strTemp = strTemp & "|" & .TextMatrix(b, 6)
                    End If
                Next b
                mPassParam() = Split(strTemp, "|")
                If Len(Trim(tempFileName)) > 0 Then
                    OpenMainReport2 tempFilePath, mPassParam()
                Else
                    OpenMainReport2 .TextMatrix(0, 3), mPassParam()
                End If
                ShowReportViewer False, tempCaption, False, "", 1, "", True, False
            End If
    End With
End If
Set rstTemp = Nothing
End Sub

Private Sub dtpDate_Change()

    With msfgParameter
        .TextMatrix(.row, .Col) = dtpDate.Value
    End With
    
End Sub



Private Sub dtpDateTime_Change()

    With msfgParameter
        .TextMatrix(.row, .Col) = Format(dtpDateTime.Value, "MM/dd/yyyy hh:mm")
    End With

End Sub

Public Sub FlexGridColumnColor(flexgrid As MSHFlexGrid, ByVal lngColumn As Long, ByVal lngColor As Long, ByVal lngForeColor As Long)
    Dim lngPrevCol As Long
    Dim lngPrevColSel As Long
    Dim lngPrevRow As Long
    Dim lngPrevRowSel As Long
    Dim lngPrevFillStyle As Long
    
        If lngColumn > flexgrid.Cols - 1 Then
            Exit Sub
        End If
        
    lngPrevCol = flexgrid.Col
    lngPrevRow = flexgrid.row
    lngPrevColSel = flexgrid.ColSel
    lngPrevRowSel = flexgrid.RowSel
    lngPrevFillStyle = flexgrid.FillStyle
    flexgrid.Col = lngColumn
    flexgrid.row = flexgrid.FixedRows
    flexgrid.ColSel = lngColumn
    flexgrid.RowSel = flexgrid.Rows - 1
    flexgrid.FillStyle = flexFillRepeat
    flexgrid.CellBackColor = lngColor
    flexgrid.CellForeColor = lngForeColor
    flexgrid.Col = lngPrevCol
    flexgrid.row = lngPrevRow
    flexgrid.ColSel = lngPrevColSel
    flexgrid.RowSel = lngPrevRowSel
    flexgrid.FillStyle = lngPrevFillStyle
End Sub
Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    
    Dim rs1 As ADODB.Recordset
    Dim first As String
    Dim rs2 As ADODB.Recordset
    Dim second As String
    Dim C As String
    Dim rsRights As ADODB.Recordset
    Dim rights As String
    Dim rsReception As ADODB.Recordset
    Dim reception As String
    Dim rsRecepSec As String
    Dim RecepSec As String
    Dim ctr As Integer
    Dim tempStr As String
    Dim HasReport As Boolean
    HasReport = False
    tempStr = ""
    ReturnValueStr = ""
        
    setFormColors Me
    Frame1.BackColor = fraBody(0).BackColor
    msfgParameter.BackColorBkg = fraBody(0).BackColor
    
    fraDate1.BackColor = fraBody(0).BackColor
    fraDate2.BackColor = fraBody(0).BackColor
    fraText1.BackColor = fraBody(0).BackColor
    fraText2.BackColor = fraBody(0).BackColor
    fraSel1.BackColor = fraBody(0).BackColor
    fraSel2.BackColor = fraBody(0).BackColor
    Label3.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    Set rsReception = myConnection.Execute("select sectionid,sectionname, sectioncode from tbLabSection where sectionname = 'RECEPTION'")
    If rsReception.RecordCount > 0 Then
        reception = rsReception!SectionID
    Else
        reception = ""
    End If
    
    Set rsRights = myConnection.Execute("select userid, UserRights from tbLabUsers where userid = '" & xuserid & "'")
    xRights = rsRights!userrights
    
    If xRights = "4" Then
        Set rs = myConnection.Execute("select distinct reportid, ReportFile, name, section, notes from tbReportManager where Section = '" & reception & "'")
            Set msfgReports.Recordset = rs
            If rs.RecordCount > 0 Then HasReport = True
    Else
        Set rs1 = myConnection.Execute("select UserID, SectionID from tbLabUserSettings where userid = '" & xuserid & "' order by sectionID asc")
            If rs1.RecordCount > 0 Then
                rs1.MoveFirst
                first = "''"
                Do While Not rs1.EOF
                    If first = "" Then
                        first = "'" & rs1.Fields("SectionID").Value & "'"
                    Else
                        first = first & ", '" & rs1.Fields("SectionID").Value & "'"
                    End If
                    rs1.MoveNext
                Loop
            Set rs = myConnection.Execute("select distinct reportid, ReportFile, name, section, notes from tbReportManager where Section in (" & first & ")")
            Set msfgReports.Recordset = rs
            HasReport = True
            Else
                HasReport = False
            End If
    End If
        msfgReports.TextArray(2) = "File Name"
        msfgReports.ColWidth(0) = 0
        msfgReports.ColWidth(1) = 0
        msfgReports.ColWidth(2) = msfgReports.Width - 65
        msfgReports.ColWidth(3) = 0
        msfgReports.ColWidth(4) = 0
        msfgReports.ColWidth(5) = 0
        msfgReports.RowHeight(-1) = 325
     
     With msfgParameter
        .ColWidth(0) = msfgParameter.Width * 0.5 '- 100
        .ColWidth(1) = msfgParameter.Width * 0.5
        .Width = .ColWidth(0) + .ColWidth(1)
        .RowHeight(-1) = 325
     End With
    
If xTrans = "2" Then
    If HasReport Then
        If rs.RecordCount > 0 Then
            With msfgReports
                For ctr = 1 To .Rows - 1
                    If ctr = 1 Then
                        tempStr = .TextMatrix(ctr, 0) & "-" & .TextMatrix(ctr, 2) '& "-" & .TextMatrix(ctr, 3) & "-" & reception
                    Else
                        tempStr = tempStr & "|" & .TextMatrix(ctr, 0) & "-" & .TextMatrix(ctr, 2) '& "-" & .TextMatrix(ctr, 3) & "-" & reception
                    End If
                Next ctr
                ReturnValueStr = tempStr
            End With
        End If
        cmdClose_Click
    Else
        cmdClose_Click
    End If
ElseIf xTrans = "3" Then
    Label2.Visible = False
    msfgReports.Visible = False
    Label3.Left = 120
    msfgParameter.Left = 120
    cmdPrint.Left = 120
    Frame1.Width = msfgParameter.Width + 1400
    Me.Width = Frame1.Width + 100
    cmdClose.Left = Me.Width - (cmdClose.Width + 120)
    Label3.Caption = xCaption
    cmdPrint.Top = msfgParameter.Top
    cmdPrint.Left = msfgParameter.Left + msfgParameter.Width
    If Not displaydata(xReportID) Then Unload Me
End If
End Sub

Private Sub setList(myCbo As ComboBox, mParam As String)
Dim rstTemp As ADODB.Recordset
    Set rstTemp = myConnection.Execute("sp_GetSelValues '" & mParam & "'")
        If rstTemp.RecordCount > 0 Then
                With myCbo
                    .Clear
                        Do While Not rstTemp.EOF
                            .AddItem rstTemp.Fields("Values").Value
                            rstTemp.MoveNext
                        Loop
                End With
        End If
End Sub

Private Sub msfgReports_Click()
msfgReports_DblClick
End Sub

Private Sub msfgReports_DblClick()
Dim a As Integer
hidetxt
displaydata msfgReports.TextMatrix(msfgReports.row, 0)
End Sub

Private Function displaydata(mReportID As String) As Boolean
On Error Resume Next
Dim willDisplay As Boolean
Dim rs2 As New ADODB.Recordset
Dim I As Integer
Dim a As Integer
Dim ReportNotes As String
Dim ReportTxStart As Integer
Dim ReportLineCtr As Integer
Dim tempFilePath As String
Dim tempFileName As String
Dim mFileStream As New ADODB.Stream
tempFileName = ""
tempFilePath = ""
willDisplay = False
Set rs2 = myConnection.Execute("sp_ReportsCustom_GetBinary '" & mReportID & "'")
    If rs2.RecordCount <> 0 Then
        rs2.MoveFirst
        ReportNotes = rs2.Fields("Notes").Value & ""
        If rs2.Fields("FileType").Value & "" = "EXE" And Len(Trim(rs2.Fields("Parameter").Value & "")) = 0 Then
            If Trim(rs2.Fields("ReportFile").Value & "") = Trim(rs2.Fields("Name").Value & "") Then
                If mFileStream.State = adStateOpen Then mFileStream.Close
                With mFileStream
                    .Type = adTypeBinary
                    .Open
                    .Write rs2.Fields("RptFile").Value
                    tempFileName = rs2.Fields("ReportFile").Value & "." & rs2.Fields("FileType").Value
                    tempFilePath = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & tempFileName
                    .SaveToFile tempFilePath, adSaveCreateOverWrite
                    .Close
                End With
            End If
            TerminateProcess Dir(tempFilePath)
            Shell tempFilePath, vbNormalFocus
            willDisplay = False
        Else
            willDisplay = True
            SetParameterGrid rs2.Fields("ReportFile").Value & "", rs2.Fields("Parameter").Value & "|" & rs2.Fields("Section").Value & ""
            With msfgParameter
    '            .Cols = .Cols + 1
                .ColAlignment = 0
                For I = 0 To msfgParameter.Rows
                    For a = 0 To .Rows
                        Select Case .TextMatrix(a, 1)
                            Case "Date", "Date Time"
                                If .TextMatrix(a, 2) = "Last Day of the month" Then
                                    .TextMatrix(a, 6) = Format(Format(Date, "mm") & "/" & getlastday(Date) & "/" & Format(Date, "yyyy"), "mm/dd/yyyy")
                                ElseIf .TextMatrix(a, 2) = "1st Day of the month" Then
                                    .TextMatrix(a, 6) = Format(Trim(Format(Date, "mm") & "/" & "1" & "/" & Format(Date, "yyyy")), "mm/dd/yyyy")
                                ElseIf .TextMatrix(a, 2) = "Now @ 0hr" Then
                                    .TextMatrix(a, 6) = Date & " 00:00"
                                ElseIf .TextMatrix(a, 2) = "Now @ 23:59" Then
                                    .TextMatrix(a, 6) = Date & " 23:59"
                                Else
                                    .TextMatrix(a, 6) = .TextMatrix(a, 2)
                                End If
                            Case "Selection", "Text"
                                fillCboSelection .TextMatrix(a, 7)
                                .TextMatrix(a, 6) = .TextMatrix(a, 2)
                            Case "Global Variable"
                                If .TextMatrix(a, 2) = "<login>" Then
                                    .TextMatrix(a, 6) = "" 'mClass.showLogin(False, "LOGIN", False, True)
                                ElseIf .TextMatrix(a, 2) = "<userid>" Then
                                    .TextMatrix(a, 6) = xuserid
                                ElseIf .TextMatrix(a, 2) = "<workstationid>" Then
                                    .TextMatrix(a, 6) = xworkstationid
                                ElseIf .TextMatrix(a, 2) = "<sectionid>" Then
                                    .TextMatrix(a, 6) = .TextMatrix(a, 8)
                                End If
                        End Select
                    Next a
                    .ColWidth(0) = .Width * 0.35
                    .ColWidth(2) = 0
                    .ColWidth(1) = 0
                    .ColWidth(3) = 0
                    .ColWidth(4) = 0
                    .ColWidth(5) = 0
                    .ColWidth(6) = .Width * 0.65
                    .ColWidth(7) = 0
                    .ColWidth(8) = 0
                    If I = 0 Then .height = 0
                    If msfgParameter.TextMatrix(I, 4) = "q" Then
                        .RowHeight(I) = 0
                    Else
                        .RowHeight(I) = 325
                    End If
                    .height = .height + .RowHeight(I)
                    .Col = 0
                    .row = I
                    .CellFontBold = True
                Next I
            Frame1.Width = .Width + cmdPrint.Width + (.Left * 2)
            Me.Width = Frame1.Width
            If Len(ReportNotes) > 0 Then
                lblNotes.Caption = ReportNotes
                If InStr(1, ReportNotes, vbLf) > 0 Then
                    ReportLineCtr = 0
                    ReportTxStart = 1
                    Do While InStr(ReportTxStart, ReportNotes, vbLf) > 0
                        ReportLineCtr = ReportLineCtr + 1
                        ReportTxStart = InStr(ReportTxStart, ReportNotes, vbLf) + 1
                        If ReportTxStart > Len(ReportNotes) Then Exit Do
                    Loop
                Else
                    ReportLineCtr = 1
                End If
                fraNotes.height = 315 * ReportLineCtr
                fraNotes.Visible = True
                lblNotes.Visible = True
                fraNotes.Width = Frame1.Width
                fraNotes.Left = 10
                lblNotes.Top = 0
                lblNotes.Left = 0
                lblNotes.height = fraNotes.height
                lblNotes.Width = fraNotes.Width
            Else
                fraNotes.height = 0
                fraNotes.Visible = False
                lblNotes.Visible = False
            End If
            Frame1.height = Label3.Top + Label3.height + .Top + .height + fraNotes.height
            Me.height = Frame1.height
            If .height <= 30 Then
                cmdPrint.Top = Label3.Top
                cmdPrint.height = Label3.height + 50
            Else
                cmdPrint.height = .height - 50
            End If
            fraNotes.Top = cmdPrint.Top + cmdPrint.height + 50
            End With
            Call FlexGridColumnColor(msfgParameter, 0, GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B), GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF))
        End If
    Else
        msfgParameter.Cols = 0
        willDisplay = False
    End If
    displaydata = willDisplay
End Function

Private Sub TerminateProcess(app_exe As String)
    Dim Process As Object
    For Each Process In GetObject("winmgmts:").ExecQuery("Select Name from Win32_Process Where Name = '" & app_exe & "'")
        Process.Terminate
    Next
End Sub

Private Sub SetParameterGrid(mReportName As String, mParam As String)
Dim arrStr1() As String
Dim arrStr2() As String
Dim ctr As Integer
If Len(Trim(mParam)) > 0 Then
    arrStr1 = Split(mParam, vbCr)
    With msfgParameter
        .Clear
        .Rows = UBound(arrStr1) + 1
        .Cols = 9
        For ctr = 0 To UBound(arrStr1)
            arrStr2 = Split(arrStr1(ctr), "|")
            .TextMatrix(ctr, 0) = arrStr2(0)
            .TextMatrix(ctr, 1) = arrStr2(1)
            .TextMatrix(ctr, 2) = arrStr2(3)
            .TextMatrix(ctr, 3) = mReportName
            .TextMatrix(ctr, 7) = arrStr2(2)
            .TextMatrix(ctr, 8) = arrStr2(6)
            If Val(arrStr2(4)) = 1 Then .TextMatrix(ctr, 4) = "þ" Else .TextMatrix(ctr, 4) = "q"
            If Val(arrStr2(5)) = 1 Then .TextMatrix(ctr, 5) = "þ" Else .TextMatrix(ctr, 5) = "q"
        Next ctr
    End With
End If
End Sub

Private Sub hidetxt()
txtSelectText.Visible = False
cboSelection.Visible = False
dtpDate.Visible = False
dtpDateTime.Visible = False

End Sub

Private Sub msfglabelenter()
On Error Resume Next
If msfgParameter.Col <> 0 Then
    If msfgParameter.TextMatrix(msfgParameter.row, 5) = "þ" Then
        txtSelectText.Visible = False
        cboSelection.Visible = False
        dtpDate.Visible = False
        dtpDateTime.Visible = False
    Else
        If msfgParameter.TextMatrix(msfgParameter.row, 1) = "Text" Then
            With msfgParameter
                .Col = 6
                txtSelectText.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
                txtSelectText.text = .TextMatrix(.row, .Col)
                txtSelectText.Visible = True
                If txtSelectText.Visible Then txtSelectText.SetFocus
            End With
        ElseIf msfgParameter.TextMatrix(msfgParameter.row, 1) = "Selection" Then
            With msfgParameter
                fillCboSelection .TextMatrix(.row, 7)
                .Col = 6
                cboSelection.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
                cboSelection.text = .TextMatrix(.row, .Col)
                cboSelection.Visible = True
                If Len(Trim(.TextMatrix(.row, 6))) > 0 Then
                    findCboIndex cboSelection, .TextMatrix(.row, 6)
                End If
                If cboSelection.Visible Then cboSelection.SetFocus
            End With
        ElseIf msfgParameter.TextMatrix(msfgParameter.row, 1) = "Date" Then
            With msfgParameter
                .Col = 6
                dtpDate.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
                dtpDate.Value = .TextMatrix(.row, .Col)
                dtpDate.Visible = True
                If dtpDate.Visible Then dtpDate.SetFocus
            End With
        ElseIf msfgParameter.TextMatrix(msfgParameter.row, 1) = "Date Time" Then
            With msfgParameter
                .Col = 6
                dtpDateTime.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
                dtpDateTime.Value = .TextMatrix(.row, .Col)
                dtpDateTime.Visible = True
                If dtpDateTime.Visible Then dtpDateTime.SetFocus
            End With
        ElseIf msfgParameter.TextMatrix(msfgParameter.row, 1) = "Global Variable" Then
            With msfgParameter
                If .TextMatrix(.row, 2) = "<login>" Then
                    .TextMatrix(.row, 6) = mClass.showLogin(False, "LOGIN", False, True)
                ElseIf .TextMatrix(.row, 2) = "<userid>" Then
                    .TextMatrix(.row, 6) = xuserid
                ElseIf .TextMatrix(.row, 2) = "<workstationid>" Then
                    .TextMatrix(.row, 6) = xworkstationid
                End If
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

Private Sub msfgReports_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
displaydata msfgReports.TextMatrix(msfgReports.row, 0)
hidetxt

End If
End Sub

Private Sub msfgParameter_Click()
On Error Resume Next
msfgParameter.Col = 1
msfglabelenter
End Sub

Private Sub msfgParameter_LeaveCell()
txtSelectText.Visible = False
cboSelection.Visible = False
dtpDate.Visible = False
dtpDateTime.Visible = False
End Sub

Private Sub Text4_GotFocus()
    highLight
    highLight_bg
End Sub

Private Sub txtSelectText_Change()
With msfgParameter
.TextMatrix(.row, .Col) = txtSelectText.text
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

Public Property Let varuserid(ByVal vNewValue As String)
    xuserid = vNewValue
End Property

Public Property Let varrights(ByVal vNewValue As String)
    xRights = vNewValue
End Property

Public Property Let varworkstationid(ByVal vNewValue As String)
    xworkstationid = vNewValue
End Property

Public Property Let varTrans(ByVal vNewValue As String)
    xTrans = vNewValue
End Property

Public Property Let varReportID(ByVal vNewValue As String)
    xReportID = vNewValue
End Property

Public Property Let varCaption(ByVal vNewValue As String)
    xCaption = vNewValue
End Property

Private Sub txtSelectText_GotFocus()
    highLight
    highLight_bg
End Sub
