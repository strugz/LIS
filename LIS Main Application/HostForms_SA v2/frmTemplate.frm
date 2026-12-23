VERSION 5.00
Begin VB.Form frmTemplate 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Report Templates"
   ClientHeight    =   5550
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4215
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5550
   ScaleWidth      =   4215
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstReports 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4890
      Left            =   60
      TabIndex        =   6
      Top             =   60
      Width           =   4095
   End
   Begin VB.CommandButton cmdClose 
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
      Left            =   840
      TabIndex        =   5
      Top             =   5070
      Width           =   1185
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "Select"
      Default         =   -1  'True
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
      Left            =   2250
      TabIndex        =   4
      Top             =   5070
      Width           =   1185
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   5130
      TabIndex        =   0
      Top             =   2100
      Width           =   3825
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   3795
      Index           =   0
      Left            =   6120
      TabIndex        =   1
      Top             =   1110
      Width           =   3825
      Begin VB.FileListBox fileTemplate 
         Appearance      =   0  'Flat
         Height          =   3345
         Left            =   120
         Pattern         =   "*.rpt"
         TabIndex        =   3
         Top             =   210
         Width           =   3615
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   705
      Index           =   1
      Left            =   5700
      TabIndex        =   2
      Top             =   3660
      Width           =   3825
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Report Templates"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4080
      TabIndex        =   7
      Top             =   420
      Width           =   4215
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   945
      Left            =   6420
      Top             =   90
      Width           =   7545
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H006B4B01&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   5595
      Left            =   -120
      Top             =   -30
      Width           =   7755
   End
End
Attribute VB_Name = "frmTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ySectionCode
Private rstSettings As ADODB.Recordset
Private tempForms As New ClassForms
Dim changeUserDisplay As Boolean
Dim yCloseApps As Boolean
Dim yInitLoad As Boolean
Dim yChangeDisplay As Boolean
Dim yDefaultUserName As String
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
lBottom = .height / Screen.TwipsPerPixelY
hRgn = CreateRoundRectRgn(0, 0, lRight, lBottom, 40, 40)
SetWindowRgn .hWnd, hRgn, True
End With

End Sub

Private Sub cmdClose_Click()
    TemplateValue = ""
    ReturnValueStr = ""
    Unload Me
End Sub

Private Sub cmdSelect_Click()
lstReports_DblClick
End Sub

Private Sub fileTemplate_DblClick()
    TemplateValue = fileTemplate.Filename
    ReturnValueStr = fileTemplate.Filename
    Unload Me
End Sub

Private Sub Form_Load()
setFormColors Me
FillReports
'CreateRoundRectFromWindow Me
'Call ApplyDropShadow(Me.hWnd)
'With fileTemplate
'    If DBServerType = "LOCAL DATABASE" Then
'        .Path = App.Path & "\Reports"
'    Else
'        .Path = App.Path & "\Reports\" & DBServerType
'    End If
'    .Pattern = ySectionCode & "_*.rpt"
'End With
End Sub

Public Property Let wSectionCode(ByVal vNewValue As String)
    ySectionCode = vNewValue
End Property

Private Sub FillReports()
Dim rstTemp As ADODB.Recordset
lstReports.Clear
Set rstTemp = myConnection.Execute("sp_ReportFormSection_SelectAll '" & ySectionCode & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        lstReports.AddItem rstTemp.Fields("ReportName").Value
        rstTemp.MoveNext
    Loop
End If
Set rstTemp = Nothing
End Sub

Private Sub lstReports_DblClick()
    TemplateValue = lstReports.text
    ReturnValueStr = lstReports.text
    Unload Me
End Sub
