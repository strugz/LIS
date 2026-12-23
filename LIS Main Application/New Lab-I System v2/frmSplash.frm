VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSplash 
   Appearance      =   0  'Flat
   BackColor       =   &H00800000&
   BorderStyle     =   0  'None
   ClientHeight    =   3795
   ClientLeft      =   210
   ClientTop       =   1365
   ClientWidth     =   8250
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmSplash.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3795
   ScaleWidth      =   8250
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrLoad 
      Interval        =   3000
      Left            =   120
      Top             =   3210
   End
   Begin MSComctlLib.ProgressBar ProgressBar 
      Height          =   75
      Left            =   0
      TabIndex        =   0
      Top             =   1770
      Width           =   8265
      _ExtentX        =   14579
      _ExtentY        =   132
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "S"
      BeginProperty Font 
         Name            =   "Garamond"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   630
      Left            =   390
      TabIndex        =   11
      Top             =   960
      Width           =   285
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "M"
      BeginProperty Font 
         Name            =   "Garamond"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   630
      Left            =   210
      TabIndex        =   10
      Top             =   540
      Width           =   510
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "L"
      BeginProperty Font 
         Name            =   "Garamond"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   630
      Left            =   330
      TabIndex        =   9
      Top             =   90
      Width           =   360
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Marsman Drysdale Medical Products, Inc."
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   225
      Left            =   45
      TabIndex        =   8
      Top             =   3480
      Visible         =   0   'False
      Width           =   8160
   End
   Begin VB.Label lblVersion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Version"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   420
      TabIndex        =   7
      Top             =   1500
      Width           =   465
   End
   Begin VB.Label lblDBcompatibility 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Database compatibility check has been disabled."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0C0C0&
      Height          =   210
      Left            =   360
      TabIndex        =   6
      Top             =   1890
      Width           =   3675
   End
   Begin VB.Label lblStatus2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0C0FF&
      Height          =   210
      Left            =   390
      TabIndex        =   5
      Top             =   2850
      Width           =   465
   End
   Begin VB.Label lblTitle3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "YSTEM"
      BeginProperty Font 
         Name            =   "Garamond"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   690
      TabIndex        =   4
      Top             =   1170
      Width           =   1080
   End
   Begin VB.Label lblTitle2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ANAGEMENT"
      BeginProperty Font 
         Name            =   "Garamond"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   720
      TabIndex        =   3
      Top             =   750
      Width           =   2130
   End
   Begin VB.Label lblTitle1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ABORATORY "
      BeginProperty Font 
         Name            =   "Garamond"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   720
      TabIndex        =   2
      Top             =   300
      Width           =   2085
   End
   Begin VB.Label lblStatus 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Loading..."
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   390
      TabIndex        =   1
      Top             =   2580
      Width           =   945
   End
   Begin VB.Shape mAccent 
      BackColor       =   &H006B4B01&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      FillColor       =   &H006B4B01&
      Height          =   2115
      Left            =   -90
      Top             =   1860
      Width           =   8355
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const SWP_NOMOVE = 2
Private Const SWP_NOSIZE = 1
Private Const FLAGS = SWP_NOMOVE Or SWP_NOSIZE
Private Const HWND_TOPMOST = -1
Private Const HWND_NOTOPMOST = -2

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
Private mSampleID As String
Private TimeCount As Integer


Private Declare Function SetWindowPos Lib "user32" _
      (ByVal hwnd As Long, _
      ByVal hWndInsertAfter As Long, _
      ByVal x As Long, _
      ByVal y As Long, _
      ByVal cx As Long, _
      ByVal cy As Long, _
      ByVal wFlags As Long) As Long
      
Private WaitKey As Boolean
Private mCode As String

Public Function SetTopMostWindow(hwnd As Long, Topmost As Boolean) _
   As Long

   If Topmost = True Then 'Make the window topmost
      SetTopMostWindow = SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, _
         0, FLAGS)
   Else
      SetTopMostWindow = SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, _
         0, 0, FLAGS)
      SetTopMostWindow = False
   End If
End Function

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

Private Sub Form_Click()
If WaitKey Then
    WaitKey = False
    lblStatus2.Caption = ""
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
mCode = mCode & Chr(KeyAscii)
If WaitKey Then
    WaitKey = False
    lblStatus2.Caption = ""
End If
ProcessCode mCode
End Sub

Private Sub Form_Load()
Dim lR As Long
'    setFormColors Me
    If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
        lblTitle3.Caption = "YSTEM | ONE"
    End If
    mCode = ""
    lblDBcompatibility.Visible = False
    WaitKey = False
    lblStatus2.Caption = ""
    lR = SetTopMostWindow(Me.hwnd, True)
    CreateRoundRectFromWindow Me
    Call ApplyDropShadow(Me.hwnd)
    tmrLoad.Enabled = False
    Me.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    lblTitle1.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    lblTitle2.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    lblTitle3.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    mAccent.BackColor = GetSetting("LMS", "FormColors", "Accent", &H271A01)
'    Label2.ForeColor = Me.BackColor + 35120
'    Label3.ForeColor = Me.BackColor + 35120
'    Label4.ForeColor = Me.BackColor + 35120
    lblVersion.Caption = "Version " & App.Major & "." & App.Minor & "." & App.Revision
    If GetSetting("LMS", "Settings", "DBCheckVersion", "1") = "1" Then
        DBVersionCheck = True
        lblDBcompatibility.Visible = False
    Else
        DBVersionCheck = False
        lblDBcompatibility.Visible = True
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    WaitKey = False
End Sub

Private Sub lblStatus_Click()
Form_Click
End Sub

Private Sub lblStatus2_Click()
Form_Click
End Sub

Private Sub tmrLoad_Timer()
Do While TimeCount < 4
    TimeCount = TimeCount + 1
Loop
Unload Me
End Sub

Public Sub ShowWait(mMessage As String)
    lblStatus2.Caption = mMessage & vbCrLf & "Press any key to continue..."
    WaitKey = True
    If Me.Visible Then Me.SetFocus
    Do While WaitKey
        DoEvents
    Loop
End Sub

Private Sub ProcessCode(mStr As String)
If InStr(1, mStr, "~") > 0 Then
    If SetDBCheck = "1" Then
        DBVersionCheck = True
        lblDBcompatibility.Visible = False
    Else
        DBVersionCheck = False
        lblDBcompatibility.Visible = True
    End If
    mCode = ""
End If
End Sub

Private Function SetDBCheck() As String
If GetSetting("LMS", "Settings", "DBCheckVersion", "1") = "1" Then
    SaveSetting "LMS", "Settings", "DBCheckVersion", "0"
Else
    SaveSetting "LMS", "Settings", "DBCheckVersion", "1"
End If
SetDBCheck = GetSetting("LMS", "Settings", "DBCheckVersion", "1")
End Function

