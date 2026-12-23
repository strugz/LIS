VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   0  'None
   Caption         =   "Login"
   ClientHeight    =   2295
   ClientLeft      =   0
   ClientTop       =   -75
   ClientWidth     =   5670
   ClipControls    =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   5670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   870
      TabIndex        =   7
      Top             =   5070
      Width           =   2685
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Title Bar"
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
         TabIndex        =   8
         Top             =   150
         Width           =   795
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   2025
      Index           =   0
      Left            =   1080
      TabIndex        =   6
      Top             =   5580
      Visible         =   0   'False
      Width           =   2955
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
      Left            =   2730
      TabIndex        =   2
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox txtPassword 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1890
      MaxLength       =   50
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1410
      Width           =   3285
   End
   Begin VB.TextBox txtUserName 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1890
      TabIndex        =   0
      Top             =   990
      Width           =   3285
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4020
      TabIndex        =   3
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Shape Shape4 
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFC0C0&
      Height          =   375
      Left            =   1830
      Shape           =   4  'Rounded Rectangle
      Top             =   1350
      Width           =   3405
   End
   Begin VB.Shape Shape3 
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFC0C0&
      Height          =   375
      Left            =   1830
      Shape           =   4  'Rounded Rectangle
      Top             =   930
      Width           =   3405
   End
   Begin VB.Label Label1 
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
      Height          =   465
      Left            =   120
      TabIndex        =   9
      Top             =   210
      Width           =   5535
      WordWrap        =   -1  'True
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00C0C0C0&
      BorderWidth     =   2
      X1              =   1710
      X2              =   1710
      Y1              =   480
      Y2              =   2100
   End
   Begin VB.Label lbltext1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   540
      TabIndex        =   5
      Top             =   1380
      Width           =   945
   End
   Begin VB.Label lbltext1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "User Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   450
      TabIndex        =   4
      Top             =   960
      Width           =   1065
   End
   Begin VB.Shape mAccent 
      BackColor       =   &H006B4B01&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   1485
      Left            =   0
      Top             =   810
      Width           =   7755
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   945
      Left            =   0
      Top             =   -60
      Width           =   7545
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstSettings As adodb.Recordset
Private tempForms As New ClassForms
Dim changeUserDisplay As Boolean
Dim yCloseApps As Boolean
Dim yInitLoad As Boolean
Dim yChangeDisplay As Boolean
Dim yDefaultUserName As String
Dim yUserCanRelease As Boolean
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


Private Sub cmdCancel_Click()
    ReturnValueStr = ""
    Unload Me
End Sub

Private Sub cmdOK_Click()
    CheckUser
End Sub

Private Sub Form_Activate()
If Len(txtUserName.Text) > 0 And txtPassword.Visible Then txtPassword.SetFocus
Label1.Caption = Me.Caption
End Sub

Private Sub Form_Load()
Dim ReOpen As Boolean
Dim ctr As Integer
On Error GoTo errFound
    CreateRoundRectFromWindow Me
    Call ApplyDropShadow(Me.hWnd)
    ctr = 1
    ReOpen = False
    If yCloseApps Then
        CloseForms
    End If
    If yInitLoad = False Then
        HostRE.CloseForms
    End If
    setFormColors Me
    
    Shape1.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    Line1.BorderColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    Label1.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    Label1.Caption = Me.Caption
'    lbltext1(1).ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    Me.Caption = "Laboratory Management System"
    With txtPassword
        .FontName = "Symbol"
        .FontBold = False
        .PasswordChar = Chr$(183)
    End With
ReOpenConnection:
    If ctr >= 5 Then Exit Sub
    If ReOpen Then
        If myConnection.State = 1 Then myConnection.Close
        myConnection.Open
        ReOpen = False
    End If
    Set rstSettings = myConnection.Execute("Select * from tblabsettings where Instrumentid = '" & InstrumentID & "'")
    rstSettings.Filter = "SetName = 'CHANGEDISPLAY'"
    If rstSettings.RecordCount = 0 Then
         changeUserDisplay = False
    Else
         rstSettings.MoveFirst
         If rstSettings.Fields("SETVALUES").Value = "1" Then
             changeUserDisplay = True
         Else
             changeUserDisplay = False
         End If
    End If
    If yCloseApps Then
        txtUserName.Text = GetSetting("HostForms2_SA", "LOGIN", "LastUser", "")
    ElseIf Len(Trim(yDefaultUserName)) > 0 Then
        txtUserName.Text = Trim(yDefaultUserName)
        txtUserName.Enabled = False
    End If
errFound:
    If Err.Number = -2147467259 Then
        ctr = ctr + 1
        ReOpen = True
        GoTo ReOpenConnection
    End If
End Sub

Private Sub txtPassword_Change()
    If Len(txtPassword.Text) > 0 Then cmdOK.Enabled = True Else cmdOK.Enabled = False
End Sub

Private Sub txtPassword_GotFocus()
    highLight
End Sub

Private Sub txtuserName_GotFocus()
    highLight
End Sub

Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub CheckUser()
Dim rstTemp As adodb.Recordset
Dim tempStr As String
Dim BlowFish As New clsBlowfish
On Error Resume Next
If myConnection.State = 1 Then
    myConnection.Close
    myConnection.Open
End If
Set rstTemp = myConnection.Execute("Select * from tbLabUsers where username = '" & Replace(txtUserName.Text, "'", "''") & "'")
If rstTemp.RecordCount = 1 Then
    rstTemp.MoveFirst
    If BlowFish.DecryptString(rstTemp.Fields("UserPassword").Value, myKey, True) = txtPassword.Text Then
        If yCloseApps Then SaveSetting "HostForms2_SA", "LOGIN", "LastUser", txtUserName.Text
        If yUserCanRelease Then
            If rstTemp.Fields("UserCanRelease").Value & "" = "1" Then
                ReturnValueStr = rstTemp.Fields("UserID").Value
            Else
                MsgBox "User not allowed.", vbOKOnly + vbInformation, "Security"
                ReturnValueStr = ""
            End If
        Else
            ReturnValueStr = rstTemp.Fields("UserID").Value
        End If
        If rstTemp.RecordCount = 1 Then
            If changeUserDisplay And rstTemp.Fields("UserRights").Value <> "4" And yChangeDisplay Then
                 tempStr = tempForms.showInputBox("Change Display Name", , , rstTemp.Fields("USERDISPLAY").Value)
                 If Len(Trim(tempStr)) > 0 And rstTemp.Fields("USERDISPLAY").Value <> tempStr Then
                    myConnection.Execute "Update tbLabUsers set USERDISPLAY = '" & tempStr & "' where USERID = " & rstTemp.Fields("UserID").Value
                 End If
            End If
            Unload Me
        End If
    Else
        MsgBox "User Name or Password not Valid.", vbOKOnly + vbInformation
        If txtUserName.Visible Then txtUserName.SetFocus
        txtPassword.Text = ""
        If Len(Trim(txtUserName.Text)) > 0 Then
            If txtPassword.Visible Then txtPassword.SetFocus
        End If
    End If
Else
    MsgBox "User Name or Password not Valid.", vbOKOnly + vbInformation
    If txtUserName.Visible Then txtUserName.SetFocus
    txtPassword.Text = ""
    If Len(Trim(txtUserName.Text)) > 0 Then
        If txtPassword.Visible Then txtPassword.SetFocus
    End If
End If
End Sub

Private Sub txtUserName_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub CloseForms()
Dim ctr As Integer
Dim tempStr As String
Dim mhWnd() As Form
ctr = 0
tempStr = ""
    Dim frm As Form
    For Each frm In Forms
       If frm.hWnd <> Me.hWnd Then
            ctr = ctr + 1
       End If
   Next frm
   ReDim mhWnd(ctr) As Form
   ctr = 0
   For Each frm In Forms
       If frm.hWnd <> Me.hWnd Then
           ctr = ctr + 1
           Set mhWnd(ctr) = frm
       End If
   Next frm
   Do While ctr <> 0
        Unload mhWnd(ctr)
        Set mhWnd(ctr) = Nothing
        ctr = ctr - 1
    Loop
End Sub

Public Property Let wCloseApps(ByVal vNewValue As Boolean)
    yCloseApps = vNewValue
End Property

Public Property Let wInitLoad(ByVal vNewValue As String)
    yInitLoad = vNewValue
End Property

Public Property Let wChangeDisplay(ByVal vNewValue As Boolean)
    yChangeDisplay = vNewValue
End Property

Public Property Let wDefaultUserName(ByVal vNewValue As String)
    yDefaultUserName = vNewValue
End Property

Public Property Let wUserCanRelease(ByVal vNewValue As Boolean)
    yUserCanRelease = vNewValue
End Property
