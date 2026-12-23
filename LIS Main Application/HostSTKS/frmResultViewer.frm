VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmResultViewer 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6555
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   10335
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6555
   ScaleWidth      =   10335
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraHeader 
      Appearance      =   0  'Flat
      BackColor       =   &H80000001&
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   10335
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "frmResultViewer.frx":0000
         Top             =   180
         Width           =   480
      End
      Begin VB.Label lblHeader 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Downloaded Result Viewer"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   660
         TabIndex        =   2
         Top             =   270
         Width           =   3705
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H00FF8080&
      ForeColor       =   &H80000008&
      Height          =   5415
      Index           =   0
      Left            =   0
      TabIndex        =   1
      Top             =   570
      Width           =   10335
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgSampleNum 
         Height          =   4785
         Left            =   150
         TabIndex        =   8
         Top             =   540
         Width           =   4275
         _ExtentX        =   7541
         _ExtentY        =   8440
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
      Begin MSComCtl2.DTPicker dtpResultdate 
         Height          =   315
         Left            =   1050
         TabIndex        =   6
         Top             =   180
         Width           =   2505
         _ExtentX        =   4419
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
         Format          =   68747265
         CurrentDate     =   37814
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   4785
         Left            =   4470
         TabIndex        =   5
         Top             =   540
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   8440
         _Version        =   393216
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
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Result Date:"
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
         TabIndex        =   9
         Top             =   270
         Width           =   870
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H00FF8080&
      ForeColor       =   &H80000008&
      Height          =   645
      Index           =   1
      Left            =   0
      TabIndex        =   3
      Top             =   5910
      Width           =   10335
      Begin VB.CommandButton cmdProcess 
         Caption         =   "Process Data..."
         Height          =   435
         Left            =   3570
         TabIndex        =   11
         Top             =   150
         Width           =   1665
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "Refresh"
         Height          =   435
         Left            =   5280
         TabIndex        =   10
         Top             =   150
         Width           =   1665
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete Sample"
         Height          =   435
         Left            =   6990
         TabIndex        =   7
         Top             =   150
         Width           =   1635
      End
      Begin VB.CommandButton cmdCLose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   435
         Left            =   8670
         TabIndex        =   4
         Top             =   150
         Width           =   1545
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Double Click the Sample Number to Edit."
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
         Index           =   0
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   3300
      End
   End
End
Attribute VB_Name = "frmResultViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Qrydef As Object
Private rstSampleNum As ADODB.Recordset
Private rstResult As ADODB.Recordset
Private yInstrumentID As String
Private cForms As Object

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
Dim rstTemp As ADODB.Recordset
    If MsgBox("Are you sure you want to delete Sample Number: " & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0), vbYesNo + vbExclamation + vbDefaultButton2, "Delete") = vbYes Then
        Qrydef.myQuery 27, rstTemp, " '" & InstrumentID & "','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 1) & "','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0) & "','" & Format(dtpResultdate.value, "MM/dd/yyyy") & "'"
        MsgBox "Record has been Deleted. Press OK to Continue.", vbInformation, "Delete"
        msfgSampleNum.Clear
        setSampleNumGrid
        fillSampleList
        fillViewResults
    End If
End Sub

Private Sub cmdProcess_Click()
    frmProcessRaw.wPassDate = dtpResultdate.value
    frmProcessRaw.show 1
End Sub

Private Sub cmdRefresh_Click()
    dtpResultdate_Change
End Sub

Private Sub dtpResultdate_Change()
    setSampleNumGrid
    fillSampleList
End Sub

Private Sub Form_Load()
    Me.Caption = App.Title & " v" & App.Major & "." & App.Minor & "." & App.Revision
    EmbossText Me
    dtpResultdate.value = Now
    Set Qrydef = CreateObject("HostDll.QueryDef")
    fillSampleList
    setResultGrid
    setSampleNumGrid
    Set cForms = CreateObject("HostDll.ClassForms")
    fillViewResults
End Sub

Private Sub fillSampleList()
Dim ctr As Integer
    Qrydef.myQuery 9, rstSampleNum, "'0','" & Format(dtpResultdate.value, "MM/dd/yyyy") & "','" & yInstrumentID & "',''"
    If rstSampleNum.RecordCount > 0 Then
        Set msfgSampleNum.DataSource = rstSampleNum
        msfgSampleNum.Row = 1
        'msfgSampleNum_LeaveCell
    Else
        msfgResult.Clear
        msfgResult.Rows = 2
        msfgSampleNum.Clear
        msfgSampleNum.Rows = 2
    End If
End Sub

Public Property Let wInstrumentID(ByVal vNewValue As String)
    yInstrumentID = vNewValue
End Property

Private Sub fillViewResults()
    Qrydef.myQuery 9, rstResult, "'1','" & Format(dtpResultdate.value, "MM/dd/yyyy") & "','" & yInstrumentID & "','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0) & "','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 1) & "'"
    If rstResult.RecordCount > 0 Then
        Set msfgResult.DataSource = rstResult
    Else
        msfgResult.Clear
        msfgResult.Rows = 2
    End If
End Sub

Private Sub setResultGrid()
With msfgResult
    .ColWidth(0) = 100
    .ColWidth(3) = 3000
    If .Cols > 4 Then .TextMatrix(0, 4) = "Code"
    .ColWidth(4) = 0
    .ColWidth(5) = 0
    .ColWidth(6) = 0
    .ColWidth(7) = 0
    .ColWidth(8) = 0
    .ColWidth(9) = 0
    .ColWidth(10) = 0
    .ColWidth(11) = 0
    .ColWidth(12) = 0
    .ColWidth(13) = 0
    .ColWidth(14) = 0
    .ColWidth(15) = 0
    .ColWidth(16) = 0
    .ColWidth(17) = 0
    .ColWidth(18) = 0
End With
End Sub

Private Sub setSampleNumGrid()
With msfgSampleNum
    .ColWidth(0) = 2000
    .ColWidth(1) = 2000
End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set cForms = Nothing
End Sub

Private Sub msfgSampleNum_DblClick()
Dim mNewValue As String
Dim rstTemp As ADODB.Recordset
    mNewValue = cForms.showInputBox("Enter New Sample Number:", , , msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0), 30)
    If Len(Trim(mNewValue)) > 0 And msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0) <> mNewValue Then
        If MsgBox("Are you sure you want to change the sample from" & vbCrLf & vbCrLf & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0) & " to " & mNewValue & "?", vbYesNo + vbQuestion + vbDefaultButton2, "Rename") = vbYes Then
            Qrydef.myQuery 26, rstTemp, " '" & InstrumentID & "','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 1) & "','" & msfgSampleNum.TextMatrix(msfgSampleNum.Row, 0) & "','" & Format(dtpResultdate.value, "MM/dd/yyyy") & "','" & mNewValue & "'"
            MsgBox "Record has been successfully saved. Press OK to Continue.", vbInformation, "Saved"
            msfgSampleNum.Clear
            setSampleNumGrid
            fillSampleList
        End If
    End If
End Sub

Private Sub msfgSampleNum_EnterCell()
    fillViewResults
End Sub
