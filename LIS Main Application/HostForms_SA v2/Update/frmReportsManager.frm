VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "Comdlg32.ocx"
Begin VB.Form frmReportsManager 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Reports Manager"
   ClientHeight    =   9030
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   15225
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9030
   ScaleWidth      =   15225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Save"
      Height          =   615
      Left            =   5880
      TabIndex        =   10
      Top             =   8280
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Update"
      Height          =   615
      Left            =   5880
      TabIndex        =   24
      Top             =   8280
      Width           =   1575
   End
   Begin VB.ComboBox Combo3 
      Height          =   315
      Left            =   7560
      TabIndex        =   23
      Top             =   3240
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox Text5 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   6000
      TabIndex        =   22
      Top             =   3240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   1800
      TabIndex        =   15
      Top             =   3240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.ComboBox Combo2 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmReportsManager.frx":0000
      Left            =   4560
      List            =   "frmReportsManager.frx":0002
      TabIndex        =   9
      Top             =   3240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmReportsManager.frx":0004
      Left            =   3240
      List            =   "frmReportsManager.frx":0017
      TabIndex        =   8
      Top             =   3240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   480
      Top             =   5400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.ComboBox cboSection 
      Height          =   315
      Left            =   1440
      TabIndex        =   6
      Top             =   1440
      Width           =   3645
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   615
      Left            =   7680
      TabIndex        =   5
      Top             =   8280
      Width           =   1575
   End
   Begin VB.TextBox Text4 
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
      Left            =   1440
      TabIndex        =   4
      Top             =   1920
      Width           =   5235
   End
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
      Height          =   350
      Left            =   1440
      TabIndex        =   3
      Top             =   960
      Width           =   5235
   End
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
      Height          =   350
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   480
      Width           =   5685
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "Browse"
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
      Left            =   7200
      TabIndex        =   1
      Top             =   480
      Width           =   765
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   2355
      Left            =   8280
      TabIndex        =   0
      Top             =   240
      Width           =   6765
      _ExtentX        =   11933
      _ExtentY        =   4154
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   7
      FixedCols       =   0
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      BackColorBkg    =   12632256
      GridColor       =   -2147483627
      AllowBigSelection=   0   'False
      FocusRect       =   2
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
      Height          =   5055
      Left            =   240
      TabIndex        =   7
      Top             =   3000
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   8916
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
   Begin VB.Frame Frame1 
      Height          =   5415
      Left            =   120
      TabIndex        =   11
      Top             =   2760
      Width           =   15015
   End
   Begin VB.Frame Frame2 
      Height          =   2535
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   15015
      Begin VB.Frame Frame3 
         Height          =   2295
         Left            =   120
         TabIndex        =   17
         Top             =   120
         Width           =   7935
         Begin VB.Label Label5 
            Caption         =   "Parameters"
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
            Left            =   120
            TabIndex        =   21
            Top             =   1680
            Width           =   1065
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
            Left            =   120
            TabIndex        =   20
            Top             =   1200
            Width           =   705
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
            Left            =   120
            TabIndex        =   19
            Top             =   720
            Width           =   1065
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
            Left            =   120
            TabIndex        =   18
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Label Label6 
         Height          =   615
         Left            =   360
         TabIndex        =   13
         Top             =   2880
         Width           =   855
      End
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   600
      TabIndex        =   16
      Top             =   6720
      Width           =   1095
   End
   Begin VB.Label Label7 
      Caption         =   "Label7"
      Height          =   495
      Left            =   0
      TabIndex        =   14
      Top             =   6120
      Width           =   615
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

Public Function BrowseForFolder(Optional Title As String, Optional StartupDir As String) As String
    Dim lpIDList As Long
    Dim sBuffer As String
    Dim szTitle() As Byte
    Dim tBrowseInfo As BrowseInfo
    szTitle() = StrConv(Title & vbNullChar, vbFromUnicode)
    With tBrowseInfo
        .hwndOwner = Me.hwnd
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




Private Sub cboSection_Click()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbLabSection where sectionname = '" & cboSection.Text & "'")
Label6.Caption = rs!sectionid

End Sub

'Public Enum FieldValues
'    mUser = 1
'    mSection = 2
'    mPatientID = 3
'    mSampleId = 4
'    mInstrumentId = 5
'
'End Enum

'Private Function FieldSelection(myField As FieldValues) As String
'    Select Case myField
'        Case mUser: FieldSelection = ""
'        Case mSection
'
'    End Select
'End Function

Private Sub cmdBrowse_Click()
CommonDialog1.Filter = "RPT|*.rpt"
CommonDialog1.InitDir = App.Path + "\Reports"


CommonDialog1.ShowOpen

Text1.Text = CommonDialog1.FileName
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub



Private Sub Combo1_Click()
Dim rs As ADODB.Recordset

If Combo1.Text = "Selection" Then
selection
ElseIf Combo1.Text = "Text" Then
 deftext
ElseIf Combo1.Text = "Date Time" Then

defdttime
ElseIf Combo1.Text = "Date" Then
defdt
ElseIf Combo1.Text = "Global Variable" Then
defGlobal
Else


Combo3.Clear

End If
Combo2.Visible = False
With msfgResult
.TextMatrix(.Row, 2) = Combo1.Text
'.TextMatrix(.Row, 1) = Text3.Text
End With

End Sub
Private Sub deftext()
'msfgResult.TextMatrix(msfgResult.Row, 4) = ""
'msfgResult.TextMatrix(msfgResult.Row, 3) = ""
Combo3.Visible = False
Combo2.Visible = False
Combo2.Text = ""
defaulttext

End Sub
Private Sub selection()
'msfgResult.TextMatrix(msfgResult.Row, 4) = ""
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbselectionType")

Do Until rs.EOF
Combo2.AddItem rs("selType")

rs.MoveNext
Loop

msfgResult.Col = 3
comboseclect
Combo3.Visible = False
defaulttext
Text3.Visible = False
End Sub
Private Sub defdttime()
'msfgResult.TextMatrix(msfgResult.Row, 3) = ""
Combo2.Visible = False
Combo3.Visible = True
With Combo3
.Clear
.AddItem Date
.AddItem "Now @ 0hr"
.AddItem "Now @ 23:59"
.AddItem "Shift 1"
End With

txtshow
Combo2.Text = ""
End Sub
Private Sub defdt()
'msfgResult.TextMatrix(msfgResult.Row, 4) = ""
'msfgResult.TextMatrix(msfgResult.Row, 3) = ""
Combo2.Visible = False
Dim a As String
a = Format(Date, "m")

With Combo3
.Clear
.AddItem Date
.AddItem "1st Day of the month"
.AddItem "Last Day of the month"
.AddItem Format(Date, "m") + "/" + getlastday(Date) + "/" + Format(Date, "yyyy")
.AddItem "Week"

End With

txtshow

End Sub
Public Function getlastday(dtdate As Date)
Dim strDays As String
dtdate = Format(dtdate, "mm/yyyy")
dtdate = DateAdd("m", 1, dtdate)
strDays = Day(dtdate - 1)
getlastday = strDays

End Function


Private Sub defGlobal()

Combo2.Visible = False
Combo2.Text = ""
With Combo3
.Clear
.AddItem "<userid>"
.AddItem "<workstationid>"
.AddItem "<login>"
End With

txtshow

End Sub

Private Sub Command1_Click()


Dim rs As New ADODB.Recordset
Dim introws As Integer
Dim prompt As String
Dim nn As Integer
nn = msfgResult.Rows
Dim rr As Integer

prompt = MsgBox("Update Record", vbYesNo)
If prompt = vbYes Then
deleterecord

For rr = 1 To msfgResult.Rows - 1
Set rs = myConnection.Execute("insert into tbReportManager (reportid, reportFile,Name,Section, parameter, Label,Selection, SelectionType, DefaultVal,visible,lock) values('" & Label3.Caption & "', '" & Text1.Text & "', '" & Text2.Text & "', '" & Label6.Caption & "', '" & Text4.Text & "', '" & msfgResult.TextMatrix(rr, 1) & "', '" & msfgResult.TextMatrix(rr, 2) & "', '" & msfgResult.TextMatrix(rr, 3) & "', '" & msfgResult.TextMatrix(rr, 4) & "', '" & msfgResult.TextMatrix(rr, 5) & "', '" & msfgResult.TextMatrix(rr, 6) & "')")
Next rr
'With msfgResult
'For introws = 0 To nn - 1
'
'
'Set rs = myConnection.Execute("update tbReportManager set ReportFile = '" & Text1.Text & "', Name = '" & Text2.Text & "',section = '" & Label6.Caption & "',Parameter = '" & Text4.Text & "', label = '" & msfgResult.TextMatrix(introws, 1) & "', selection = 'date', SelectionType = '" & msfgResult.TextMatrix(introws, 3) & "', DefaultVal = '" & msfgResult.TextMatrix(introws, 4) & "', Visible = '" & msfgResult.TextMatrix(introws, 5) & "', lock = '" & msfgResult.TextMatrix(introws, 6) & "' where reportid = '" & Label3.Caption & "'")
'Debug.Print "update tbReportManager set ReportFile = '" & Text1.Text & "', Name = '" & Text2.Text & "',section = '" & Label6.Caption & "',Parameter = '" & Text4.Text & "', label = '" & msfgResult.TextMatrix(introws, 1) & "', selection = 'date', SelectionType = '" & msfgResult.TextMatrix(introws, 3) & "', DefaultVal = '" & msfgResult.TextMatrix(introws, 4) & "', Visible = '" & msfgResult.TextMatrix(introws, 5) & "', lock = '" & msfgResult.TextMatrix(introws, 6) & "' where reportid = '" & Label3.Caption & "'"
'Next introws
'End With
MsgBox "Data was updated"
Else

End If
Unload Me
frmReportsManager.Show 1


End Sub

Private Sub Dir1_Change()

End Sub

Private Sub Combo2_Click()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbSelectionValues where selType = '" & Combo2.Text & "'")
Combo3.Clear
Do Until rs.EOF

Combo3.AddItem rs("SelValues")
rs.MoveNext
Loop
txtshow
Combo3.Visible = True
With msfgResult
.TextMatrix(.Row, 3) = Combo2.Text

End With

End Sub

Private Sub Combo3_Click()
With msfgResult
.TextMatrix(.Row, 4) = Combo3.Text
Combo3.Visible = False
Text5.Visible = False

End With
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
With msfgResult
.TextMatrix(.Row, 4) = Combo3.Text
Combo3.Visible = False
Text5.Visible = False

End With
End If
End Sub

Private Sub Command2_Click()
If Text1.Text = "" Then
MsgBox "No report was selected"
Else

Dim rs As ADODB.Recordset
Dim nn As Integer
Dim rr As Integer
Dim rs2 As ADODB.Recordset
Set rs2 = myConnection.Execute("select * from tbReportManager where reportid = '" & Label3.Caption & "'")

If rs2.EOF = False Then
MsgBox "Report is already registered", vbInformation

Else
nn = msfgResult.Rows
For rr = 1 To nn - 1
    
Set rs = myConnection.Execute("insert into tbReportManager (reportid, reportFile,Name,Section, parameter, Label,Selection, SelectionType, DefaultVal,visible,lock) values('" & Label3.Caption & "', '" & Text1.Text & "', '" & Text2.Text & "', '" & Label6.Caption & "', '" & Text4.Text & "', '" & msfgResult.TextMatrix(rr, 1) & "', '" & msfgResult.TextMatrix(rr, 2) & "', '" & msfgResult.TextMatrix(rr, 3) & "', '" & msfgResult.TextMatrix(rr, 4) & "', '" & msfgResult.TextMatrix(rr, 5) & "', '" & msfgResult.TextMatrix(rr, 6) & "')")

Next rr

End If
End If

refreshrecord
autonum
Unload Me
Me.Show 1


End Sub
Private Sub deleterecord()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("delete from  tbReportmanager where reportid = '" & Label3.Caption & "'")

End Sub

Private Sub refreshrecord()
Dim rs1 As ADODB.Recordset
Set rs1 = myConnection.Execute("select distinct reportid,reportfile,name,section, parameter from tbReportManager")

Set MSHFlexGrid1.Recordset = rs1
MSHFlexGrid1.ColWidth(0) = 500
MSHFlexGrid1.ColWidth(1) = 7500
MSHFlexGrid1.ColWidth(2) = 2650
MSHFlexGrid1.ColWidth(3) = 2000
MSHFlexGrid1.ColWidth(4) = 2000
MSHFlexGrid1.ColWidth(5) = 1000
MSHFlexGrid1.ColWidth(6) = 1500


MSHFlexGrid1.RowHeight(-1) = 325
End Sub

Private Sub Form_Load()
Command2.Visible = True
flexgrid

Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbLabSection")
    
    Do Until rs.EOF
        cboSection.AddItem rs("sectionname")
        rs.MoveNext
    Loop

    refreshrecord
    MSHFlexGrid1.RowHeight(-1) = 325


autonum

Dim i As Integer
Dim a As Integer

For i = 1 To msfgResult.Rows - 1
For a = 5 To 6
    msfgResult.Col = a
    msfgResult.Row = i
    msfgResult.CellAlignment = 3
    msfgResult.CellFontName = "wingdings"
    msfgResult.TextMatrix(i, a) = "q"
    msfgResult.Font.Bold = True
    msfgResult.CellFontSize = 12

  Next
    Next

End Sub
Private Sub flexgrid()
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
msfgResult.ColWidth(3) = 1500
msfgResult.ColWidth(4) = 1300
msfgResult.ColWidth(5) = 800
msfgResult.ColWidth(6) = 800
End Sub
Private Sub autonum()
Dim rs1 As ADODB.Recordset
Set rs1 = myConnection.Execute("select * from tbReportManager")

If rs1.EOF = False Then
rs1.MoveLast
Label3.Caption = rs1(0) + 1
Else
Label3.Caption = 1
End If
End Sub

Private Sub Label6_Change()
Dim rs As ADODB.Recordset
Set rs = myConnection.Execute("select * from tbLabSection where sectionid = '" & Label6.Caption & "'")
If rs.RecordCount > 0 Then
cboSection.Text = rs!sectionname
End If

End Sub

Private Sub msfgResult_Click()

With msfgResult
If .Col = 1 Then


msfglabelenter

ElseIf .Col = 2 Then

msfgresultenter

ElseIf .Col = 3 Then

If msfgResult.TextMatrix(.Row, 2) = "Selection" Then
selection
Else
Combo2.Visible = False
Combo2.Text = ""

End If

ElseIf .Col = 4 Then

col4


'
'Else
''If Combo1.Text = "Text" Then
''
''Combo3.Visible = False
''Combo2.Visible = False
''Combo2.Text = ""
''defaulttext
''ElseIf Combo1.Text = "Selection" Then
''Dim rs As adodb.Recordset
''Set rs = myConnection.Execute("select * from tbselectionType")
''
''Do Until rs.EOF
''Combo2.AddItem rs("selType")
''rs.MoveNext
''Loop
''
''comboseclect
''defaulttext1
''Else
''
''
''defaulttext1
''Combo2.Visible = False
''Combo2.Text = ""
''
''End If
'
'
'
Else
chkboxVis
End If
    
End With
End Sub

Private Sub col4()
With msfgResult
If .TextMatrix(.Row, 2) = "Selection" Then
selection
ElseIf .TextMatrix(.Row, 2) = "Text" Then
 defaulttext
ElseIf .TextMatrix(.Row, 2) = "Date Time" Then

defdttime
ElseIf .TextMatrix(.Row, 2) = "Date" Then
defdt
ElseIf .TextMatrix(.Row, 2) = "Global Variable" Then
defGlobal
Else

Combo3.Clear
Combo2.Visible = False

End If

End With

End Sub

Private Sub chkboxVis()
With msfgResult
.Col = 5
If .MouseCol = 5 Then
If .TextMatrix(.Row, 5) = "q" Then
.TextMatrix(.Row, 5) = "þ"
Else
.TextMatrix(.Row, 5) = "q"

End If
ElseIf .MouseCol = 6 Then
If .TextMatrix(.Row, 6) = "q" Then
.TextMatrix(.Row, 6) = "þ"
Else
.TextMatrix(.Row, 6) = "q"
End If
End If

End With
End Sub

Private Sub msfgresultenter()
With msfgResult
msfgResult.Col = 2
Combo1.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
Combo1.Text = msfgResult.TextMatrix(.Row, .Col)

Combo1.Visible = True
Text3.Visible = False

End With

End Sub

Private Sub txtshow()
With msfgResult
msfgResult.Col = 4
Combo3.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
Combo3.Text = msfgResult.TextMatrix(.Row, .Col)

Combo3.Visible = True


End With

End Sub

Private Sub msfglabelenter()
With msfgResult
.Col = 1
Text3.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
Text3.Text = .TextMatrix(.Row, .Col)
Text3.Visible = True

End With

End Sub
Private Sub defaulttext()
With msfgResult
.Col = 4
Text5.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
Text5.Text = .TextMatrix(.Row, .Col)
Text5.Visible = True
Combo3.Visible = False
End With
End Sub

Private Sub defaulttext1()
With msfgResult
.Col = 4
Combo3.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
Combo3.Text = .TextMatrix(.Row, .Col)
Combo3.Visible = True
Text5.Visible = False

End With
End Sub

Private Sub comboseclect()


With msfgResult

.Col = 3
Combo2.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
Combo2.Text = msfgResult.TextMatrix(.Row, .Col)

Combo2.Visible = True
'Combo2.SetFocus

End With


End Sub



Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
'
'    With msfgResult
'        Select Case KeyCode
'            Case vbKeyUp
'                If .Row > 1 Then
'                    msfgResult_LeaveCell
'                    .Row = .Row - 1
'                    msfgResult_Click
'                End If
'            Case vbKeyDown
'                If .Row < .Rows - 1 Then
'                    msfgResult_LeaveCell
'
'                    .Row = .Row + 1
'                    msfgResult_Click
'
'
''                   Else
''                    .AddItem "", 1
'
'                End If
'            Case vbKeyLeft
'                If .Col = 2 Then
'                    msfgResult_LeaveCell
'                    .Col = 1
'                    msfgResult_Click
'                ElseIf .Col = 1 Then
'                    msfgResult_LeaveCell
'                    .Col = 0
'                    msfgResult_Click
'                End If
'            Case vbKeyRight
'                If .Col = 0 Then
'                    msfgResult_LeaveCell
'                    .Col = 1
'                    msfgResult_Click
'                ElseIf .Col = 1 Then
'                    msfgResult_LeaveCell
'                    .Col = 2
'                    msfgResult_Click
'                End If
'                Case vbKeyTab
'
'
'        End Select
'    End With
End Sub

Private Sub msfgResult_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then
'        msfgResult_LeaveCell
'        With msfgResult
'            If .Col = 0 Then
'                .Col = 1
'            ElseIf .Col = 1 Then
'                .Col = 2
'            Else
'                If .Row = .Rows - 1 Then
'                    If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then
'                        .Rows = .Rows + 1
'                        .Row = .Rows - 1
'                    End If
'                Else
'                    .Row = .Row + 1
'                End If
'                .Col = 0
'            End If
'        End With
'        msfgResult_Click
'        KeyAscii = 0
'    End If
End Sub

Private Sub msfgResult_LeaveCell()
'With msfgResult
'.TextMatrix(.Row, 2) = Combo1.Text
'.TextMatrix(.Row, 3) = Combo2.Text
'.TextMatrix(.Row, 1) = Text3.Text
'If Combo1.Text = "Text" Then
'
'.TextMatrix(.Row, 4) = Text5.Text
'Else
'.TextMatrix(.Row, 4) = Combo3.Text
'
'End If

'Text3.Text = ""
'Text5.Text = ""
'Combo1.Text = ""
'Combo2.Text = ""
'Combo3.Text = ""
Combo3.Visible = False
'Combo2.Visible = False
Combo1.Visible = False
Text3.Visible = False
Text5.Visible = False

End Sub

Private Sub MSHFlexGrid1_DblClick()
Command2.Visible = False

Dim i As Integer
Dim a As Integer
Dim rs As New ADODB.Recordset

Set rs = myConnection.Execute("select reportid, label, selection, selectiontype, DefaultVal, Visible, Lock from tbReportManager where reportid = '" & MSHFlexGrid1.TextMatrix(MSHFlexGrid1.Row, 0) & "'")
Set msfgResult.Recordset = rs

    For i = 1 To rs.RecordCount
    For a = 5 To 6
        msfgResult.Col = a
        msfgResult.Row = i
        msfgResult.CellAlignment = 3
        msfgResult.CellFontName = "wingdings"
        msfgResult.CellFontSize = 12
    
        Next
        Next

     With MSHFlexGrid1
    
        Label3.Caption = .TextMatrix(MSHFlexGrid1.Row, 0)
        Text1.Text = .TextMatrix(MSHFlexGrid1.Row, 1)
        Text2.Text = .TextMatrix(.Row, 2)
        
        Label6.Caption = .TextMatrix(.Row, 3)
        Text4.Text = .TextMatrix(.Row, 4)
    
    End With

        flexgrid
    
        Combo1.Visible = False
        Combo2.Visible = False
        Text3.Visible = False
        Combo3.Visible = False


End Sub

Private Sub Text3_Change()
With msfgResult
.TextMatrix(.Row, 1) = Text3.Text


End With
End Sub

Private Sub Text3_GotFocus()
With Text3
.SelStart = 0
.SelLength = Len(.Text)
End With
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
With msfgResult

.Rows = .Rows + 1
.RowHeight(-1) = 350

Dim i As Integer
Dim a As Integer

    For i = 1 To msfgResult.Rows - 1

        msfgResult.Col = 5
        msfgResult.Row = i
        msfgResult.CellAlignment = 3
        msfgResult.CellFontName = "wingdings"
        msfgResult.TextMatrix(i, 5) = "þ"
        msfgResult.Font.Bold = True
        msfgResult.CellFontSize = 12
        msfgResult.Col = 6
        msfgResult.Row = i
        msfgResult.CellAlignment = 3
        msfgResult.CellFontName = "wingdings"
        msfgResult.TextMatrix(i, 6) = "q"
        msfgResult.Font.Bold = True
        msfgResult.CellFontSize = 12

     Next
    
    End With
    End If
End Sub

Private Sub Text5_Change()
With msfgResult
.TextMatrix(.Row, 4) = Text5.Text

End With
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
With msfgResult
.TextMatrix(.Row, 4) = Text5.Text
Text5.Visible = False
End With
End If
End Sub
