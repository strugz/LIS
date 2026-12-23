VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frmWSProperties 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LabStation Properties"
   ClientHeight    =   6135
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   15165
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmWSProperties.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   15165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelectBarcode 
      Caption         =   "..."
      Height          =   375
      Left            =   6240
      TabIndex        =   20
      Top             =   3000
      Width           =   405
   End
   Begin VB.CommandButton cmdSelSection 
      Caption         =   "..."
      Height          =   375
      Left            =   6090
      TabIndex        =   19
      Top             =   3900
      Width           =   405
   End
   Begin VB.CommandButton cmdBrowseFiles 
      Caption         =   "Browse Files"
      Height          =   375
      Left            =   2010
      TabIndex        =   18
      Top             =   5640
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.ComboBox cboValue 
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
      Left            =   8790
      TabIndex        =   17
      Top             =   4380
      Width           =   1785
   End
   Begin VB.ComboBox cboLOperator 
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
      Left            =   8100
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   3270
      Width           =   1785
   End
   Begin VB.TextBox txtValue 
      Height          =   375
      Left            =   8010
      TabIndex        =   15
      Top             =   2460
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.ComboBox cboOperator 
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
      Left            =   7890
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   1740
      Width           =   1785
   End
   Begin VB.ComboBox cboCols 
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
      Left            =   7920
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1260
      Width           =   1785
   End
   Begin VB.ComboBox cboLocation 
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
      Left            =   4140
      TabIndex        =   4
      Top             =   1500
      Width           =   1785
   End
   Begin VB.ComboBox cboReception 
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
      Left            =   4200
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2700
      Width           =   1785
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H008080FF&
      Caption         =   "DELETE LABSTATION"
      Default         =   -1  'True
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
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   450
      Visible         =   0   'False
      Width           =   2835
   End
   Begin VB.CommandButton cmdRemote 
      Caption         =   "Remote LabStation"
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   5670
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.ComboBox cboEnableBarcode 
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
      ItemData        =   "frmWSProperties.frx":08CA
      Left            =   4080
      List            =   "frmWSProperties.frx":08CC
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1020
      Width           =   1785
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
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
      Left            =   11010
      TabIndex        =   7
      Top             =   5670
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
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
      Left            =   12390
      TabIndex        =   8
      Top             =   5670
      Width           =   1335
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "&Apply"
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
      Left            =   13770
      TabIndex        =   9
      Top             =   5670
      Width           =   1335
   End
   Begin VB.ComboBox cboHostID 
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
      Left            =   4110
      TabIndex        =   2
      Top             =   570
      Width           =   1785
   End
   Begin VB.ComboBox cboMode 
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
      Left            =   4110
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   1785
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgDetails 
      Height          =   5475
      Left            =   30
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   60
      Width           =   7305
      _ExtentX        =   12885
      _ExtentY        =   9657
      _Version        =   393216
      Rows            =   14
      Cols            =   3
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   390
      BackColorFixed  =   12615680
      GridColor       =   12632256
      AllowBigSelection=   0   'False
      FocusRect       =   0
      HighLight       =   0
      GridLines       =   0
      GridLinesFixed  =   0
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
      _Band(0).Cols   =   3
      _Band(0).GridLinesBand=   0
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgCriteria 
      Height          =   5025
      Left            =   7410
      TabIndex        =   11
      Top             =   510
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   8864
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      RowHeightMin    =   330
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      GridColor       =   -2147483632
      AllowBigSelection=   0   'False
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLinesFixed  =   1
      SelectionMode   =   1
      PictureType     =   1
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
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Search Filter Criteria"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7470
      TabIndex        =   12
      Top             =   120
      Width           =   3855
   End
End
Attribute VB_Name = "frmWSProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mWSID As String
Private mCriteria As String
Private mSearch As Boolean
Private mSection As String

Public Property Let WSID(ByVal vNewValue As String)
    mWSID = vNewValue
End Property

Private Sub cboCols_Change()
    cboCols_Click
End Sub

Private Sub cboCols_Click()
With msfgCriteria
    .TextMatrix(.Row, 0) = cboCols.Text
End With
SetCommand
End Sub

Private Sub cboCols_LostFocus()
FillcboData cboCols.Text
End Sub

Private Sub cboEnableBarcode_Change()
SetCommand
End Sub

Private Sub cboEnableBarcode_Click()
SetCommand
End Sub

Private Sub cboHostID_Change()
SetCommand
End Sub

Private Sub cboHostID_Click()
SetCommand
End Sub

Private Sub cboHostID_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboLocation_Click()
SetCommand
End Sub

Private Sub cboLOperator_Change()
    cboLOperator_Click
End Sub

Private Sub cboLOperator_Click()
If mSearch Then
    With msfgCriteria
        If .Rows - 1 = .Row Then
            If Len(Trim(cboLOperator)) > 0 Then
                .Rows = .Rows + 1
            End If
        Else
            If Len(Trim(cboLOperator)) = 0 Then
                .Rows = .Row + 1
            End If
        End If
        .TextMatrix(.Row, 3) = cboLOperator.Text
    End With
End If
SetCommand
End Sub

Private Sub cboMode_Change()
SetCommand
End Sub

Private Sub cboMode_Click()
SetCommand
End Sub

Private Sub cboOperator_Change()
    cboOperator_Click
End Sub

Private Sub cboOperator_Click()
With msfgCriteria
    .TextMatrix(.Row, 1) = cboOperator.Text
End With
SetCommand
End Sub

Private Sub cboReception_Change()
SetCommand
End Sub

Private Sub cboReception_Click()
SetCommand
End Sub


Private Sub cboValue_Click()
cboValue_Change
End Sub

Private Sub cmdApply_Click()
    UpdateValues
    LoadValues
'    If WSPing(msfgDetails.TextMatrix(2, 1)) = "Success!" Then
'        cmdRemote.Enabled = True
'    Else
'        cmdRemote.Enabled = False
'    End If
End Sub

Private Sub cmdBrowseFiles_Click()
Shell "explorer.exe /e, \\" & msfgDetails.TextMatrix(2, 1) & "\c$\", vbNormalFocus
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
If MsgBox("Are you sure you want to delete the LabStation?", vbQuestion + vbYesNo + vbDefaultButton2, "Delete LabStation") = vbYes Then
    myConnection.Execute "Delete from tbWorkStations where WSID = '" & msfgDetails.TextMatrix(0, 1) & "'"
    Unload Me
End If
End Sub

Private Sub cmdOK_Click()
    If IsModified Then UpdateValues
    Unload Me
End Sub

Private Sub cmdRemote_Click()
    Shell GetSetting("LMSDirector", "RemoteViewer", "FILENAME", Environ("ProgramFiles") & "\TightVNC\tvnviewer.exe") & " " & msfgDetails.TextMatrix(2, 1) & " -password=" & GetSetting("LMSDirector", "RemoteViewer", "Setting", ""), vbNormalFocus
End Sub

Private Sub cmdSelectBarcode_Click()
Dim tempStr As String
    tempStr = SelectBarcode
    msfgDetails.TextMatrix(6, 1) = tempStr
    SetCommand
End Sub

Private Sub cmdSelSection_Click()
Dim tempStr As String
    tempStr = SelectSection(msfgDetails.TextMatrix(8, 1))
    msfgDetails.TextMatrix(8, 1) = tempStr
    SetCommand
End Sub

Private Sub Form_Load()
    LoadValues
    FillCriteriaLists
'    If WSPing(msfgDetails.TextMatrix(2, 1)) = "Success!" Then
'        cmdRemote.Enabled = True
'    Else
'        cmdRemote.Enabled = False
'    End If
    SetCriteria
    mSearch = False
    msfgCriteria_Click
    mSearch = True
    cboHostID.Enabled = False
End Sub

Private Sub SetGrid()
Dim ctr  As Integer
With msfgDetails
    .ColWidth(0) = .Width * 0.3
    .ColWidth(1) = .Width * 0.7
    .ColWidth(2) = 0
    .Col = 0
    For ctr = 0 To .Rows - 1
        .Row = ctr
        .CellBackColor = &HC08000
        .CellForeColor = &HFFFFFF
        .CellAlignment = 7
        .CellFontBold = True
    Next ctr
    .TextMatrix(0, 0) = "ID"
    .TextMatrix(1, 0) = "Name"
    .TextMatrix(2, 0) = "IP Address"
    .TextMatrix(3, 0) = "Last Login"
    .TextMatrix(4, 0) = "Mode"
    .TextMatrix(5, 0) = "Host ID"
    .TextMatrix(6, 0) = "Barcode Print"
    .TextMatrix(7, 0) = "Report Print"
    .TextMatrix(8, 0) = "Section Override"
    .TextMatrix(9, 0) = "Print Barcode to"
    .TextMatrix(10, 0) = "Location"
    .TextMatrix(11, 0) = "Reception Mode"
    .TextMatrix(12, 0) = "Base Version"
    .TextMatrix(13, 0) = "Operating System"
    
    .Col = 1
    .Row = 0
        cmdDelete.Move (.CellLeft + .CellWidth) - cmdDelete.Width, .CellTop + 10, cmdDelete.Width, .CellHeight
    .Row = 4
    cboMode.Move .CellLeft + 10, .CellTop + 10, .CellWidth
    .Row = 5
    cboHostID.Move .CellLeft + 10, .CellTop + 10, .CellWidth
    .Row = 6
    cmdSelectBarcode.Move .Width - cmdSelSection.Width, .CellTop + 10
    .Row = 9
    cboEnableBarcode.Move .CellLeft + 10, .CellTop + 10, .CellWidth
    .Row = 10
    cboLocation.Move .CellLeft + 10, .CellTop + 10, .CellWidth
    .Row = 11
    cboReception.Move .CellLeft + 10, .CellTop + 10, .CellWidth
    .Row = 8
    cmdSelSection.Move .Width - cmdSelSection.Width, .CellTop + 10
End With
End Sub

Private Sub LoadValues()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
fillLists
msfgDetails.BackColorBkg = Me.BackColor
msfgDetails.Height = msfgDetails.RowHeightMin * 14
Set rstTemp = myConnection.Execute("sp_WSReg_Select '" & mWSID & "'")
If rstTemp.RecordCount > 0 Then
    SetGrid
    With msfgDetails
        For ctr = 0 To .Rows - 1
            .TextMatrix(ctr, 1) = rstTemp.Fields(ctr).Value & ""
            .Col = 1
            .Row = ctr
            .CellAlignment = 1
            .Font.Size = 12
        Next ctr
        mCriteria = rstTemp.Fields("WSCRITERIA").Value & ""
        mSection = rstTemp.Fields("WSSECOVERRIDE").Value & ""
        .TextMatrix(8, 1) = mSection
        .TextMatrix(8, 2) = mSection
        .TextMatrix(3, 1) = Format(.TextMatrix(3, 1), "dddd, MMMMYYYY")
        .TextMatrix(1, 1) = Format(.TextMatrix(1, 1), ">")
        cboMode.ListIndex = Val(.TextMatrix(4, 1))
        .TextMatrix(4, 2) = cboMode.Text
        cboHostID.Text = .TextMatrix(5, 1)
        .TextMatrix(5, 2) = cboHostID.Text
        Select Case .TextMatrix(9, 1)
            Case "1"
                cboEnableBarcode.ListIndex = 1
            Case "2"
                cboEnableBarcode.ListIndex = 2
            Case Else
                cboEnableBarcode.ListIndex = 0
        End Select
        .TextMatrix(9, 2) = cboEnableBarcode.Text
        cboLocation.Text = .TextMatrix(10, 1)
        .TextMatrix(10, 2) = cboLocation.Text
        Select Case .TextMatrix(11, 1)
            Case "", "0"
                cboReception.ListIndex = 1
            Case "1"
                cboReception.ListIndex = 0
        End Select
        .TextMatrix(11, 2) = cboReception.Text
        cmdApply.Enabled = False
    End With
End If
End Sub

Private Sub fillLists()
Dim rstTemp As ADODB.Recordset
With cboMode
    .Clear
    .AddItem "Deactivate"
    .AddItem "Activate"
    .AddItem "Instrument"
    .AddItem "Maintenance"
End With
With cboEnableBarcode
    .Clear
    .AddItem "DISABLED"
    .AddItem "SECTION"
    .AddItem "WORKSTATION"
End With
With cboReception
    .Clear
    .AddItem "True"
    .AddItem "False"
End With
Set rstTemp = myConnection.Execute("select distinct WSMACID, WSNAME from tbWorkStations where len(WSMACID)>0")
cboHostID.Clear
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        cboHostID.AddItem rstTemp.Fields("WSMACID").Value & ""
        rstTemp.MoveNext
    Loop
End If
Set rstTemp = myConnection.Execute("select distinct WSLocation from tbWorkStations where len(WSLOCATION)>0")
cboLocation.Clear
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        cboLocation.AddItem rstTemp.Fields("WSLOCATION").Value & ""
        rstTemp.MoveNext
    Loop
End If
End Sub

Private Sub cboLocation_Change()
SetCommand
End Sub

Private Sub cboLocation_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Function IsModified() As Boolean
Dim tempMod As Boolean
tempMod = False
With msfgDetails
    If cboMode.Text <> .TextMatrix(4, 2) Or _
        cboHostID.Text <> .TextMatrix(5, 2) Or _
        cboEnableBarcode.Text <> .TextMatrix(9, 2) Or _
        cboLocation.Text <> .TextMatrix(10, 2) Or _
        cboReception.Text <> .TextMatrix(11, 2) Or mCriteria <> GetCriteria Or .TextMatrix(8, 1) <> .TextMatrix(8, 2) Or .TextMatrix(6, 1) <> .TextMatrix(6, 2) Then
        tempMod = True
    End If
IsModified = tempMod
End With
End Function

Private Sub SetCommand()
If IsModified Then
    cmdApply.Enabled = True
Else
    cmdApply.Enabled = False
End If
End Sub

Private Sub UpdateValues()
Dim tStatus As String
Dim tBCEnable As String
Dim tRecept As String
tStatus = cboMode.ListIndex
Select Case cboEnableBarcode.Text
    Case "SECTION"
        tBCEnable = "1"
    Case "WORKSTATION"
        tBCEnable = "2"
    Case "DISABLED"
        tBCEnable = "0"
End Select
Select Case cboReception.Text
    Case "True"
        tRecept = "1"
    Case "False"
        tRecept = "0"
End Select
myConnection.Execute "sp_WSREG_Modify '" & msfgDetails.TextMatrix(0, 1) & "','" & tStatus & "','" & Replace(cboHostID.Text, "'", "''") & "','" & _
        tBCEnable & "','" & Replace(cboLocation.Text, "'", "''") & "','" & tRecept & "','" & GetCriteria & "','" & msfgDetails.TextMatrix(8, 1) & _
        "','" & msfgDetails.TextMatrix(6, 1) & "'"
End Sub

Private Sub FillCriteriaLists()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_GetRequestMasterCols")
cboCols.Clear
cboCols.AddItem ""
If rstTemp.RecordCount > 0 Then
    With cboCols
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("COLUMN_NAME").Value & ""
            rstTemp.MoveNext
        Loop
    End With
End If
With cboOperator
    .Clear
    .AddItem "="
    .AddItem "<>"
    .AddItem ">"
    .AddItem "<"
    .AddItem "LIKE"
    .ListIndex = 0
End With
With cboLOperator
    .Clear
    .AddItem ""
    .AddItem "AND"
    .AddItem "OR"
End With
cboValue.Text = ""
SetCriteriaList
End Sub

Private Sub SetCriteriaList()
With msfgCriteria
    .Clear
    .Cols = 4
    .TextMatrix(0, 0) = "FIELD NAME"
    .TextMatrix(0, 1) = "COMPARISON"
    .TextMatrix(0, 2) = "VALUE"
    .TextMatrix(0, 3) = "LOGICAL OPERATOR"
    .ColWidth(0) = (.Width * 0.25) - 10
    .ColWidth(1) = .Width * 0.25
    .ColWidth(2) = .Width * 0.25
    .ColWidth(3) = (.Width * 0.25) - 10
    
End With
End Sub

Private Sub SetControls()
With msfgCriteria
    .Col = 0
    cboCols.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    .Col = 1
    cboOperator.Move .Left + .CellLeft, .CellTop + .Top, .CellWidth
    .Col = 2
    cboValue.Move .Left + .CellLeft, .CellTop + .Top, .CellWidth
    .Col = 3
    cboLOperator.Move .Left + .CellLeft, .CellTop + .Top, .CellWidth
    cboCols.ListIndex = findCboIndex(cboCols, .TextMatrix(.Row, 0))
    cboOperator.ListIndex = findCboIndex(cboOperator, .TextMatrix(.Row, 1))
    cboValue.Text = .TextMatrix(.Row, 2)
    mSearch = False
    cboLOperator.ListIndex = findCboIndex(cboLOperator, .TextMatrix(.Row, 3))
    mSearch = True
End With
End Sub


Private Sub msfgCriteria_Click()
    msfgCriteria_EnterCell
End Sub

Private Sub msfgCriteria_EnterCell()
    SetControls
End Sub

Private Sub cboValue_Change()
With msfgCriteria
    .TextMatrix(.Row, 2) = cboValue.Text
End With
SetCommand
End Sub

Private Sub FillcboData(mFieldName As String)
Dim rstTemp As ADODB.Recordset
If Len(Trim(mFieldName)) > 0 Then
    Set rstTemp = myConnection.Execute("Select distinct " & mFieldName & " as mValue from tbLabRequestMaster order by mvalue")
    cboValue.Clear
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If Len(Trim(rstTemp.Fields("mValue") & "")) > 0 Then
                cboValue.AddItem rstTemp.Fields("mValue") & ""
            End If
            rstTemp.MoveNext
        Loop
    End If
    Set rstTemp = Nothing
End If
End Sub

Private Function GetCriteria() As String
Dim ctr As Integer
Dim tempStr As String
With msfgCriteria
    tempStr = ""
    If .Cols > 2 Then
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 0))) > 0 And Len(Trim(.TextMatrix(ctr, 2))) > 0 Then
            If ctr = 1 Then
                tempStr = .TextMatrix(ctr, 0) & "^" & .TextMatrix(ctr, 1) & "^" & .TextMatrix(ctr, 2) & "^"
            Else
                tempStr = tempStr & "|" & .TextMatrix(ctr, 0) & "^" & .TextMatrix(ctr, 1) & "^" & .TextMatrix(ctr, 2) & "^"
            End If
            If Len(Trim(.TextMatrix(ctr, 3))) > 0 Then
                tempStr = tempStr & .TextMatrix(ctr, 3)
            End If
        Else
            If ctr > 1 Then
                If Right(Trim(tempStr), 3) = "AND" Then
                    tempStr = Left(tempStr, Len(tempStr) - 3)
                ElseIf Right(Trim(tempStr), 2) = "OR" Then
                    tempStr = Left(tempStr, Len(tempStr) - 2)
                End If
            End If
            Exit For
        End If
    Next ctr
    End If
End With
GetCriteria = tempStr
End Function

Private Function SetCriteria() As String
Dim arr1() As String
Dim arr2() As String
Dim ctr1 As Integer

Dim mrow As Integer
mrow = 1
With msfgCriteria
    If Len(Trim(mCriteria)) > 0 Then
        arr1 = Split(mCriteria, "|")
        .Rows = UBound(arr1) + 2
        For ctr1 = 0 To UBound(arr1)
            If Len(Trim(arr1(ctr1))) > 0 Then
                arr2 = Split(arr1(ctr1), "^")
                .TextMatrix(mrow, 0) = arr2(0)
                .TextMatrix(mrow, 1) = arr2(1)
                .TextMatrix(mrow, 2) = arr2(2)
                .TextMatrix(mrow, 3) = arr2(3)
            End If
            mrow = mrow + 1
        Next ctr1
    End If
End With
End Function
