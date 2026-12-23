VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmSelectSampleID 
   BorderStyle     =   0  'None
   Caption         =   "Select Specimen Barcode"
   ClientHeight    =   3825
   ClientLeft      =   0
   ClientTop       =   -75
   ClientWidth     =   9840
   BeginProperty Font 
      Name            =   "Arial Narrow"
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
   ScaleHeight     =   3825
   ScaleWidth      =   9840
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Default         =   -1  'True
      Height          =   405
      Left            =   6360
      TabIndex        =   2
      Top             =   3270
      Width           =   1635
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "Select"
      Height          =   405
      Left            =   8070
      TabIndex        =   1
      Top             =   3270
      Width           =   1635
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   2445
      Left            =   90
      TabIndex        =   0
      Top             =   720
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   4313
      _Version        =   393216
      BackColor       =   16777215
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      BackColorBkg    =   12632256
      FocusRect       =   0
      GridLinesFixed  =   1
      ScrollBars      =   0
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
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
      _Band(0).GridLinesBand=   0
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Laboratory Management System"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   30
      TabIndex        =   3
      Top             =   150
      Width           =   9795
      WordWrap        =   -1  'True
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H006B4B01&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   3465
      Left            =   -330
      Top             =   600
      Width           =   10545
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   1035
      Left            =   -90
      Top             =   -30
      Width           =   10365
   End
End
Attribute VB_Name = "frmSelectSampleID"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ySampleNum As String
Private Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal X1 As Long, _
ByVal Y1 As Long, _
ByVal X2 As Long, _
ByVal Y2 As Long, _
ByVal X3 As Long, _
ByVal Y3 As Long) As Long

Private Declare Function SetWindowRgn _
Lib "user32" (ByVal hWnd As Long, _
ByVal hRgn As Long, _
ByVal bRedraw As Boolean) As Long

Private Declare Function GetClassLong Lib "user32" Alias "GetClassLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLong Lib "user32" Alias "SetClassLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Const CS_DROPSHADOW As Long = &H20000
Private Const GCL_STYLE     As Long = -26

Private Sub ApplyDropShadow(ByVal hWnd As Long)
    Call SetClassLong(hWnd, GCL_STYLE, GetClassLong(hWnd, GCL_STYLE) Or CS_DROPSHADOW)
End Sub

Public Sub CreateRoundRectFromWindow(ByRef oWindow As Object)

Dim lRight As Long
Dim lBottom As Long
Dim hRgn As Long

With oWindow
lRight = .Width / Screen.TwipsPerPixelX
lBottom = .Height / Screen.TwipsPerPixelY
hRgn = CreateRoundRectRgn(0, 0, lRight, lBottom, 40, 40)
SetWindowRgn .hWnd, hRgn, True
End With

End Sub


Public Property Let wSampleNum(ByVal vNewValue As String)
    ySampleNum = vNewValue
End Property

Private Sub cmdCancel_Click()
    ReturnValueStr = ""
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    ReturnValueStr = msfgResult.TextMatrix(msfgResult.Row, 1)
    Unload Me
End Sub

Private Sub Form_Load()
Dim rstTemp As adodb.Recordset
CreateRoundRectFromWindow Me
Call ApplyDropShadow(Me.hWnd)
lblTitle.Caption = Me.Caption
With msfgResult
    Set rstTemp = myConnection.Execute("sp_CheckSampleNumber2 '" & ySampleNum & "'")
    If rstTemp.RecordCount > 0 Then
        .Visible = True
        Set .DataSource = rstTemp
        SetGrid
    Else
        .Visible = False
    End If
End With
Shape1.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
lblTitle.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
End Sub

Private Sub SetGrid()
Dim ctr As Integer
Dim ctr2 As Integer
Dim rstExams As adodb.Recordset
Dim tempExams As String
tempExams = ""
With msfgResult
    .TextMatrix(0, 1) = "Sample Number (Barcode)"
    .ColWidth(0) = 0
    .ColWidth(1) = .Width * 0.3
    .ColWidth(2) = .Width * 0.7
    .ColWidth(3) = 0
    For ctr = 1 To .Rows - 1
        tempExams = ""
        Set rstExams = myConnection.Execute("sp_DisplayRequestExam_Others2 '" & .TextMatrix(ctr, 1) & "','" & .TextMatrix(ctr, 3) & "'")
        If rstExams.RecordCount > 0 Then
            rstExams.MoveFirst
            Do While Not rstExams.EOF
                If Len(tempExams) = 0 Then
                    tempExams = Trim(rstExams.Fields("DisplayName").Value & "")
                Else
                    tempExams = tempExams & ", " & Trim(rstExams.Fields("DisplayName").Value & "")
                End If
                rstExams.MoveNext
            Loop
        End If
        If .TextMatrix(ctr, 3) <> "0" Then
            .TextMatrix(ctr, 1) = .TextMatrix(ctr, 1) & "-" & .TextMatrix(ctr, 3)
        End If
        tempExams = IIf(Trim(Mid(.TextMatrix(ctr, 1), 6, 1)) = "9", "INTEGRATED-", "") & tempExams
        If Len(tempExams) > 65 Then tempExams = Mid(tempExams, 1, 65) & "..."
        .TextMatrix(ctr, 2) = tempExams
    Next ctr
    .Row = 1
    .ColSel = 3
End With
End Sub

Private Sub msfgResult_DblClick()
    cmdSelect_Click
End Sub

Private Sub msfgResult_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
msfgResult.Row = msfgResult.RowSel
msfgResult.ColSel = 3
End Sub
