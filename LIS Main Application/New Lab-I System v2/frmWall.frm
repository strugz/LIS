VERSION 5.00
Begin VB.Form frmWall 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   ClientHeight    =   5670
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7785
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5670
   ScaleWidth      =   7785
   ShowInTaskbar   =   0   'False
   Begin VB.Image imgHospitalLogo 
      Height          =   2250
      Left            =   330
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2940
   End
   Begin VB.Label lblVersion 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Version"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   180
      Left            =   480
      TabIndex        =   0
      Top             =   5190
      Width           =   645
   End
   Begin VB.Label lblApplication 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Application Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   1845
      TabIndex        =   4
      Top             =   4500
      Width           =   4725
   End
   Begin VB.Label lblApplicationLight 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Application Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000016&
      Height          =   630
      Left            =   1845
      TabIndex        =   6
      Top             =   4440
      Width           =   4725
   End
   Begin VB.Label lblApplicationDark 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Application Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000015&
      Height          =   630
      Left            =   1875
      TabIndex        =   5
      Top             =   4530
      Width           =   4725
   End
   Begin VB.Label lblAddress2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Address 2"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   240
      TabIndex        =   3
      Top             =   3570
      Width           =   7215
   End
   Begin VB.Label lblAddress1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Address 1"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   60
      TabIndex        =   2
      Top             =   2970
      Width           =   7215
   End
   Begin VB.Image Image1 
      Height          =   2595
      Left            =   270
      Stretch         =   -1  'True
      Top             =   360
      Width           =   4755
   End
   Begin VB.Label lblHospitalName 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Hospital Name"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   330
      TabIndex        =   1
      Top             =   2250
      Width           =   7215
   End
   Begin VB.Image Logo1 
      Height          =   1395
      Left            =   5670
      Top             =   1830
      Width           =   1725
   End
   Begin VB.Shape Color1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      FillColor       =   &H00404040&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Color2 
      FillColor       =   &H00808080&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   420
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
End
Attribute VB_Name = "frmWall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
Dim rstTemp As ADODB.Recordset
On Error Resume Next
    AutoRedraw = True
    lblHospitalName.Caption = "Laboratory Management System"
    lblAddress1.Caption = "Marsman Drysdale Medical Products, Inc."
    lblAddress2.Caption = "Makati City"
    Me.Height = mdiMain.ScaleHeight
    Me.Width = mdiMain.ScaleWidth - frmSearch.Width
    Me.Left = frmSearch.Width
    Me.Top = 1
    Form_Resize
    lblVersion.Caption = "Version " & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf & getIP
    
    Color2.FillColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    Color1.FillColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    If Val(GetSetting("LMS", "Main", "UseBackgroundImage", "1")) = 1 Then
        lblApplication.Visible = False
        lblApplicationLight.Visible = False
        lblApplicationDark.Visible = False
        lblApplication.Visible = False
        lblHospitalName.Visible = False
        lblAddress1.Visible = False
        lblAddress2.Visible = False
        Image1.Picture = LoadResPicture("IMAGEMAIN", vbResBitmap)
        'Image1.Picture = LoadPicture(App.Path & "\" & "lab-i.jpg")
        
    Else
        lblApplication.Visible = True
        lblApplicationLight.Visible = True
        lblApplicationDark.Visible = True
        lblApplication.Visible = True
        lblHospitalName.Visible = True
        lblAddress1.Visible = True
        lblAddress2.Visible = True
        If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
            lblApplication.Caption = "LABORATORY MANAGEMENT SYSTEM | ONE"
        Else
            lblApplication.Caption = "LABORATORY MANAGEMENT SYSTEM"
        End If
        lblApplicationLight.Caption = lblApplication.Caption
        lblApplicationDark.Caption = lblApplication.Caption
        lblApplication.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        lblHospitalName.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        lblAddress1.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        lblAddress2.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)

        Set rstTemp = myConnection.Execute("Select * from tbHospitalInfo where active=1")
        If rstTemp.RecordCount > 0 Then
            lblHospitalName.Caption = rstTemp.Fields("HospitalName").Value & ""
            lblAddress1.Caption = rstTemp.Fields("HospitalAddress1").Value & ""
            lblAddress2.Caption = rstTemp.Fields("HospitalAddress2").Value & ""
        Else
            lblHospitalName.Caption = "Laboratory Management System"
            lblAddress1.Caption = "No Default Hospital Name."
            lblAddress2.Caption = "Please Update Hospital Profile."
        End If
    End If
'    imgHospitalLogo.Picture = LoadPicture(App.Path & "\" & "HLOGOLEFT.jpg")
    '    DrawGradient Me, Color1.FillColor, Color2.FillColor, 1
End Sub

Private Sub Form_Resize()
    Image1.Width = Me.Width
    Image1.Height = Me.Height
    Image1.Top = 1
    Image1.Left = 1
    lblHospitalName.Left = 1
    lblHospitalName.Width = Me.Width
    lblHospitalName.Top = 100 '(Me.Height / 4) - (lblHospitalName.Height / 2)
    lblAddress1.Left = 1
    lblAddress1.Top = lblHospitalName.Top + lblHospitalName.Height
    lblAddress1.Width = Me.Width
    lblAddress2.Left = 1
    lblAddress2.Top = lblAddress1.Top + lblAddress1.Height
    lblAddress2.Width = Me.Width
    
    lblVersion.Left = Me.Width - (lblVersion.Width + 50)
    lblVersion.Top = 100
    If Val(GetSetting("LMS", "Main", "UseBackgroundImage", "1")) = 0 Then
        If Me.Height = mdiMain.ScaleHeight And Me.Width = mdiMain.ScaleWidth - frmSearch.Width Then
            DrawGradient Me, Color2.FillColor, Color1.FillColor, 1
        End If
    End If
    lblApplication.Left = 1
    lblApplication.Width = Me.Width
    lblApplication.Top = (Me.Height / 2) - (lblApplication.Height / 2)
    lblApplicationLight.Left = lblApplication.Left - 10
    lblApplicationLight.Width = lblApplication.Width
    lblApplicationLight.Top = lblApplication.Top - 10
    lblApplicationDark.Left = lblApplication.Left + 10
    lblApplicationDark.Width = lblApplication.Width
    lblApplicationDark.Top = lblApplication.Top + 10
End Sub

Public Sub changeSize()
    On Error Resume Next
    Me.Height = mdiMain.ScaleHeight
    Me.Width = mdiMain.ScaleWidth - frmSearch.Width
    Me.Left = frmSearch.Width
    Me.Top = 1
    Form_Resize
End Sub

