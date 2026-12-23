VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmSpecimenReqCheckIn 
   BorderStyle     =   0  'None
   ClientHeight    =   7035
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13035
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
   ScaleHeight     =   7035
   ScaleWidth      =   13035
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCheckIn 
      Caption         =   "Check-In Specimen"
      Height          =   435
      Left            =   210
      TabIndex        =   13
      Top             =   6330
      Width           =   1815
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   1335
      Left            =   210
      ScaleHeight     =   1305
      ScaleWidth      =   12555
      TabIndex        =   4
      Top             =   960
      Width           =   12585
      Begin VB.TextBox txtAge 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   8070
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   630
         Width           =   1905
      End
      Begin VB.TextBox txtBirthday 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   4560
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   630
         Width           =   2625
      End
      Begin VB.TextBox txtGender 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   630
         Width           =   1695
      End
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1200
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   150
         Width           =   8775
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Age:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   7410
         TabIndex        =   11
         Top             =   660
         Width           =   600
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Birth Date:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   3210
         TabIndex        =   7
         Top             =   690
         Width           =   1320
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gender:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   120
         TabIndex        =   6
         Top             =   690
         Width           =   1035
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   330
         TabIndex        =   5
         Top             =   210
         Width           =   825
      End
   End
   Begin VB.CheckBox chkCheckIn 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Check In"
      Height          =   210
      Index           =   0
      Left            =   600
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   3
      Top             =   3720
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Check-In Later"
      Height          =   435
      Left            =   2220
      TabIndex        =   0
      Top             =   6330
      Width           =   1815
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgDetails 
      Height          =   3795
      Left            =   210
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2340
      Width           =   12585
      _ExtentX        =   22199
      _ExtentY        =   6694
      _Version        =   393216
      Rows            =   14
      Cols            =   3
      FixedCols       =   0
      RowHeightMin    =   390
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      GridColor       =   12632256
      AllowBigSelection=   0   'False
      FocusRect       =   0
      HighLight       =   0
      GridLines       =   0
      GridLinesFixed  =   1
      GridLinesUnpopulated=   1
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
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Specimen Check In"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   120
      TabIndex        =   1
      Top             =   240
      Width           =   12885
      WordWrap        =   -1  'True
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   885
      Left            =   0
      Top             =   0
      Width           =   13185
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H006B4B01&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      FillColor       =   &H006B4B01&
      Height          =   6555
      Left            =   -30
      Top             =   540
      Width           =   13125
   End
End
Attribute VB_Name = "frmSpecimenReqCheckIn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal X1 As Long, _
ByVal Y1 As Long, _
ByVal X2 As Long, _
ByVal Y2 As Long, _
ByVal X3 As Long, _
ByVal Y3 As Long) As Long

Private Declare Function SetWindowRgn _
Lib "user32" (ByVal hwnd As Long, _
ByVal hRgn As Long, _
ByVal bRedraw As Boolean) As Long
Private Declare Function GetClassLong Lib "user32" Alias "GetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLong Lib "user32" Alias "SetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Const CS_DROPSHADOW As Long = &H20000
Private Const GCL_STYLE     As Long = -26
Private mRequestID As String
Dim myTop() As String

Private Sub ApplyDropShadow(ByVal hwnd As Long)
    Call SetClassLong(hwnd, GCL_STYLE, GetClassLong(hwnd, GCL_STYLE) Or CS_DROPSHADOW)
End Sub

Public Sub CreateRoundRectFromWindow(ByRef oWindow As Object)
Dim lRight As Long
Dim lBottom As Long
Dim hRgn As Long

With oWindow
lRight = .Width / Screen.TwipsPerPixelX
lBottom = .Height / Screen.TwipsPerPixelY
hRgn = CreateRoundRectRgn(0, 0, lRight, lBottom, 40, 40)
SetWindowRgn .hwnd, hRgn, True
End With
End Sub


Public Property Let wRequestID(ByVal vNewValue As String)
    mRequestID = vNewValue
End Property

Private Sub LoadSpecimen()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_SpecimenByRequest_Select '" & mRequestID & "'")
If rstTemp.RecordCount > 0 Then
    msfgDetails.Visible = True
    Set msfgDetails.DataSource = rstTemp
    SetGrid
Else
    msfgDetails.Visible = False
End If
End Sub

Private Sub chkCheckIn_Click(Index As Integer)
    If HasChecked Then
        cmdCheckIn.Enabled = True
        cmdCancel.Caption = "Cancel"
    Else
        cmdCheckIn.Enabled = False
        cmdCancel.Caption = "Check-In Later"
    End If
End Sub

Private Sub cmdCancel_Click()
If MsgBox("Are you sure want to cancel specimen check-in?", vbQuestion + vbYesNo, "Specimen Check-In") = vbYes Then
    Unload Me
End If
End Sub

Private Sub cmdCheckIn_Click()
Dim ctr As Integer
Dim tempStr As String
Dim checkCtr As Integer
checkCtr = 0
tempStr = ""
With msfgDetails
    For ctr = 1 To .Rows - 1
        If chkCheckIn(ctr).Value = 1 And chkCheckIn(ctr).Enabled Then
            If ctr = 1 Then
                tempStr = ProcessSampleID(.TextMatrix(ctr, 1), "CHECKIN")
            Else
                tempStr = tempStr & vbCrLf & ProcessSampleID(.TextMatrix(ctr, 1), "CHECKIN")
            End If
        End If
        If chkCheckIn(ctr).Value = 1 Then
            checkCtr = checkCtr + 1
        End If
    Next ctr
    If Len(tempStr) > 0 Then MsgBox tempStr
    If checkCtr = .Rows - 1 Then ReturnValue = "Done"
End With
Unload Me
End Sub

Private Sub Form_Load()
    Label2.Caption = WorkStationLocation & " " & Label2.Caption
    CreateRoundRectFromWindow Me
    Call ApplyDropShadow(Me.hwnd)
    LoadSpecimen
    LoadPatientDetails mRequestID
    If HasChecked Then cmdCheckIn.Enabled = True Else cmdCheckIn.Enabled = False
End Sub

Private Sub SetGrid()
Dim ctr As Integer
Dim tempstrrow As String
Dim ctrStr As Integer
Dim ctrStart As Integer
Dim checkCtr As Integer
tempstrrow = ""
checkCtr = 0
With msfgDetails
    .ScrollBars = flexScrollBarNone
    .Height = (.RowHeight(0) * 10) - 10
'    .RowHeightMin = 350
    .ColWidth(0) = .Width * 0.1 'ICON
    .ColWidth(1) = .Width * 0.1 'Specimen
    .ColWidth(2) = .Width * 0.15  'SampleID
    .ColWidth(3) = .Width * 0.12 'Section
    .ColWidth(4) = .Width * 0.2 'Exam
    .ColWidth(5) = .Width * 0.33  'Last Transaction
    .ColWidth(6) = 0 'Trans
    .ColWidth(7) = 0 'Location
    .ColWidth(8) = 0  'Transdate
    .WordWrap = True
    For ctr = 0 To .Cols - 1
        .ColAlignment(ctr) = 0
    Next ctr
    For ctr = 1 To .Rows - 1
        ctrStr = 1
        ctrStart = 1
        Do While InStr(ctrStart, .TextMatrix(ctr, 4), ",") > 0
            If InStr(ctrStart, .TextMatrix(ctr, 4), ",") > 0 Then
                ctrStr = ctrStr + 1
                ctrStart = ctrStart + InStr(ctrStart, .TextMatrix(ctr, 4), ",") + 1
            End If
        Loop
        .Row = ctr
        .Col = 4
        .RowHeight(ctr) = .RowHeight(ctr) * ctrStr
        .TextMatrix(ctr, 4) = Replace(.TextMatrix(ctr, 4), ",", Chr(13))
    Next ctr
    tempstrrow = ""
    For ctr = 1 To .Rows - 1
        .Col = 0
        .Row = ctr
        Load chkCheckIn(ctr)
        chkCheckIn(ctr).Enabled = True
        chkCheckIn(ctr).Visible = True
        chkCheckIn(ctr).Width = .ColWidth(0) - 10
        chkCheckIn(ctr).ZOrder 0
        chkCheckIn(ctr).Move .CellLeft + .Left + 10, .CellTop + .Top
        chkCheckIn(ctr).Visible = .RowIsVisible(ctr)
        tempstrrow = tempstrrow & chkCheckIn(ctr).Top & "|"
        If Len(Trim(.TextMatrix(ctr, 8))) > 0 Then
            .TextMatrix(ctr, 5) = Format(Left(.TextMatrix(ctr, 8), 19), "mm/dd/yyyy HH:nn:ss: ") & "Checked in at " & .TextMatrix(ctr, 7)
            chkCheckIn(ctr).Enabled = False
            chkCheckIn(ctr).Value = 1
            checkCtr = checkCtr + 1
        End If
    Next ctr
    If checkCtr = .Rows - 1 Then
        cmdCancel.Caption = "Done"
    Else
        cmdCancel.Caption = "Check-In Later"
    End If
    If Len(Trim(tempstrrow)) > 0 Then
        tempstrrow = Left(tempstrrow, Len(tempstrrow) - 1)
        myTop = Split(tempstrrow, "|")
    End If
    .ScrollBars = flexScrollBarVertical
End With
End Sub

Private Sub msfgDetails_Scroll()
Dim ctr As Integer
Dim ctr2 As Integer
Dim cTop As Integer
On Error GoTo errFound
With msfgDetails
    If UBound(myTop) > 0 Then
        For ctr = 1 To .Rows - 1
            chkCheckIn(ctr).Visible = .RowIsVisible(ctr)
        Next ctr
        ctr2 = 0
        cTop = myTop(0)
        For ctr = .TopRow To .Rows - 1
            If ctr2 = 0 Then
                chkCheckIn(ctr).Top = cTop
            Else
                cTop = cTop + (myTop(ctr - 1) - myTop(ctr - 2))
                chkCheckIn(ctr).Top = cTop
            End If
            ctr2 = ctr2 + 1
        Next ctr
    End If
End With
errFound:
End Sub

Private Sub LoadPatientDetails(tempRequestID As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_SpecimenByRequest_Demo '" & tempRequestID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    txtName.Text = rstTemp.Fields("PDisplayname").Value & ""
    txtGender.Text = rstTemp.Fields("PGender").Value & ""
    txtBirthday.Text = rstTemp.Fields("PDOB").Value & ""
    txtAge.Text = ComputeAge(txtBirthday.Text)
Else
    txtName.Text = ""
    txtGender.Text = ""
    txtBirthday.Text = ""
    txtAge.Text = ""
End If
Set rstTemp = Nothing
End Sub

Private Function HasChecked() As Boolean
Dim ctr As Integer
HasChecked = False
With chkCheckIn
    For ctr = 0 To .Count - 1
        If .Item(ctr).Value = 1 And .Item(ctr).Enabled Then
            HasChecked = True
            Exit For
        End If
    Next ctr
End With
End Function
