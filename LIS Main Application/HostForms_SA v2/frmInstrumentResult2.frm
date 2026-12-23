VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmInstrumentResult2 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "iResult Viewer"
   ClientHeight    =   7710
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7710
   ScaleWidth      =   9600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   10320
      TabIndex        =   3
      Top             =   1470
      Width           =   1545
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Title"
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
         Width           =   405
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgExam 
      Height          =   1185
      Left            =   6870
      TabIndex        =   2
      Top             =   3900
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   2090
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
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
      Left            =   8010
      TabIndex        =   1
      Top             =   7290
      Width           =   1515
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   7185
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   9525
      _ExtentX        =   16801
      _ExtentY        =   12674
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      RowHeightMin    =   330
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLinesFixed  =   1
      SelectionMode   =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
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
Attribute VB_Name = "frmInstrumentResult2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ySampleNumber As String
Private yRequestID As String
Private yInstrumentID As String
Private ySpecimen As String

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub Form_Load()
'    setFormColors Me
    LoadIResult
    SetGrid
End Sub

Private Sub LoadIResult()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_InstrumentResults_Select '" & ySampleNumber & "'")
Set msfgResult.DataSource = rstTemp

Set rstTemp = myConnection.Execute("sp_DisplayResultEntry2 '" & yRequestID & "','" & yInstrumentID & "','" & ySpecimen & "'")
Set msfgExam.DataSource = rstTemp

Set rstTemp = Nothing
End Sub

Private Sub SetGrid()
Dim ctr As Integer
Dim tempStr1 As String
Dim tempStr2 As String
tempStr1 = ""
tempStr2 = ""
With msfgResult
    .ColWidth(0) = 0
    .ColWidth(1) = 2000
    .ColWidth(2) = 1600
    .ColWidth(3) = 0
    .ColWidth(4) = 0
    .ColWidth(5) = 1500
    .ColWidth(6) = 1600
    .ColWidth(7) = 0
    .ColWidth(8) = 0
    .ColWidth(9) = 2100
    .ColWidth(10) = 0
    .ColWidth(11) = 0
    .ColWidth(12) = 0

    For ctr = 1 To .Rows - 1
        If Len(Trim(tempStr1)) > 0 Then
            If tempStr1 = .TextMatrix(ctr, 3) And tempStr2 = .TextMatrix(ctr, 4) Then
                .TextMatrix(ctr, 1) = ""
                .TextMatrix(ctr, 2) = ""
            Else
                tempStr1 = .TextMatrix(ctr, 3)
                tempStr2 = .TextMatrix(ctr, 4)
                .TextMatrix(ctr, 1) = Format(tempStr1, "dd-MMM-yyyy HH:mm")
                .TextMatrix(ctr, 2) = tempStr2
            End If
        Else
            tempStr1 = .TextMatrix(ctr, 3)
            tempStr2 = .TextMatrix(ctr, 4)
            .TextMatrix(ctr, 1) = Format(tempStr1, "dd-MMM-yyyy HH:mm")
            .TextMatrix(ctr, 2) = tempStr2
        End If
        .TextMatrix(ctr, 9) = getExamName(.TextMatrix(ctr, 5), .TextMatrix(ctr, 10))
    Next ctr
End With
End Sub

Private Function getExamName(mExamCode As String, mPeriodRun As String) As String
Dim ctr As Integer
With msfgExam
    If .Rows > 0 Then
        For ctr = 1 To .Rows - 1
            If InStr(1, Format(.TextMatrix(ctr, 6), ">"), "<" & Format(mExamCode, ">") & ">") > 0 Then
                getExamName = .TextMatrix(ctr, 1)
                Exit For
            End If
        Next ctr
    End If
End With
End Function

Public Property Let wSampleNumber(ByVal vNewValue As String)
    ySampleNumber = vNewValue
End Property

Public Property Let wRequestID(ByVal vNewValue As String)
    yRequestID = vNewValue
End Property

Public Property Let wInstrumentID(ByVal vNewValue As String)
    yInstrumentID = vNewValue
End Property

Public Property Let wSpecimen(ByVal vNewValue As String)
    ySpecimen = vNewValue
End Property

Private Sub msfgResult_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'Dim C, R As Long
'Dim H1, H2, W1, W2 As Long
'Dim MyRowName, MyColName As String
'On Error GoTo errFound
'For R = 0 To msfgResult.Rows - 1
'    H1 = msfgResult.RowPos(R)
'    H2 = msfgResult.RowHeight(R)
'    If Y >= H1 And Y <= (H1 + H2) Then
'        MyRowName = " Row = " & R
'        If R > 0 Then
'            msfgResult.row = R
'            msfgResult.ToolTipText = msfgResult.TextMatrix(msfgResult.row, 2)
'        End If
'        Exit For
'    End If
'Next R
'For C = 0 To msfgResult.Cols - 1
'    W1 = msfgResult.ColPos(C)
'    W2 = msfgResult.ColWidth(C)
'    If X >= W1 And X <= (W1 + W2) Then
'        MyColName = " Col = " & C
'        Exit For
'    End If
'Next C
'msfgResult.ColSel = 11
'errFound:
End Sub
