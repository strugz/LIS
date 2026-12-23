VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "mswinsck.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm mdiMain 
   Appearance      =   0  'Flat
   BackColor       =   &H00800000&
   Caption         =   "Host Interface"
   ClientHeight    =   7995
   ClientLeft      =   540
   ClientTop       =   765
   ClientWidth     =   11280
   Icon            =   "mdiMain.frx":0000
   LinkTopic       =   "MDIForm1"
   Moveable        =   0   'False
   Begin VB.Timer tmrNotification 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   1890
      Top             =   1650
   End
   Begin VB.PictureBox Notification 
      Align           =   1  'Align Top
      AutoRedraw      =   -1  'True
      BackColor       =   &H000000C0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   0
      ScaleHeight     =   345
      ScaleWidth      =   11280
      TabIndex        =   19
      Top             =   1080
      Visible         =   0   'False
      Width           =   11280
      Begin VB.Label lblNotification 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00FF0000&
         BackStyle       =   0  'Transparent
         Caption         =   $"mdiMain.frx":2982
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
         Left            =   4620
         TabIndex        =   20
         Top             =   60
         Visible         =   0   'False
         Width           =   24885
      End
   End
   Begin HostInterface.InactiveTimer InactiveTimer1 
      Left            =   1350
      Top             =   1650
      _ExtentX        =   847
      _ExtentY        =   847
      Enabled         =   0   'False
      InactiveInterval=   60000
   End
   Begin VB.Timer tmrRegistration 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   840
      Top             =   1680
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   1590
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   48
      ImageHeight     =   48
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":2A8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":3968
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":4842
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":571C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":65F6
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":74D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":83AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":9284
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":F51E
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":157B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "mdiMain.frx":17492
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar sbrStatus 
      Align           =   2  'Align Bottom
      Height          =   435
      Left            =   0
      TabIndex        =   0
      Top             =   7560
      Width           =   11280
      _ExtentX        =   19897
      _ExtentY        =   767
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   8
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            TextSave        =   "08/07/2026"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            TextSave        =   "5:30 PM"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   2
            AutoSize        =   2
            Enabled         =   0   'False
            TextSave        =   "NUM"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   1
            AutoSize        =   2
            Enabled         =   0   'False
            TextSave        =   "CAPS"
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbrMain 
      Align           =   1  'Align Top
      Height          =   1080
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11280
      _ExtentX        =   19897
      _ExtentY        =   1905
      ButtonWidth     =   2963
      ButtonHeight    =   1852
      AllowCustomize  =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   16
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          Connect          "
            Key             =   "Connect"
            Object.ToolTipText     =   "Connect"
            ImageIndex      =   10
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   3
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "c1"
                  Text            =   "Connect(Receive Only)"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Enabled         =   0   'False
                  Key             =   "c2"
                  Text            =   "Connect(Send/Receive)"
               EndProperty
               BeginProperty ButtonMenu3 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Enabled         =   0   'False
                  Key             =   "c3"
                  Text            =   "Connect(Send ID)"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Disconnect"
            Key             =   "Disconnect"
            Object.ToolTipText     =   "Disconnect"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Search"
            Key             =   "Search"
            Object.ToolTipText     =   "Search"
            ImageIndex      =   3
            Style           =   1
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Lab Exams"
            Key             =   "Lab Exams"
            Object.ToolTipText     =   "Laboratory Exams"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Communication"
            Key             =   "Communication"
            Object.ToolTipText     =   "Communication Settings"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "medtechs"
            Object.ToolTipText     =   "Add Medtech"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "doctors"
            Object.ToolTipText     =   "Add Doctors"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "pathologists"
            Object.ToolTipText     =   "Add Pathologists"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Database Manager"
            Key             =   "database"
            Object.ToolTipText     =   "Database Maintenance"
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Log Off"
            Key             =   "Logoff"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Exit"
            Key             =   "Exit"
            Object.ToolTipText     =   "Exit Application"
            ImageIndex      =   7
         EndProperty
      EndProperty
      BorderStyle     =   1
      Begin VB.Timer tmrDailyBackup 
         Interval        =   1000
         Left            =   6600
         Top             =   0
      End
      Begin MSWinsockLib.Winsock wsBroadcast 
         Left            =   5220
         Top             =   0
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.Frame fraQueueing 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1125
         Left            =   7080
         TabIndex        =   2
         Top             =   -90
         Visible         =   0   'False
         Width           =   6225
         Begin VB.CommandButton cmdCheckin 
            Caption         =   "~"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   9.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   5190
            TabIndex        =   21
            Top             =   450
            Width           =   330
         End
         Begin VB.Timer tmrCall 
            Enabled         =   0   'False
            Interval        =   1000
            Left            =   1020
            Top             =   450
         End
         Begin VB.Timer tmrElapse 
            Enabled         =   0   'False
            Interval        =   1000
            Left            =   600
            Top             =   450
         End
         Begin VB.CommandButton cmdStart 
            Caption         =   "4"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   9.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   5910
            TabIndex        =   14
            ToolTipText     =   "Start"
            Top             =   120
            Width           =   285
         End
         Begin VB.Timer tmrServingElapse 
            Enabled         =   0   'False
            Interval        =   1000
            Left            =   420
            Top             =   120
         End
         Begin VB.CommandButton cmdInfo 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   9.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   5580
            TabIndex        =   6
            ToolTipText     =   "Information"
            Top             =   120
            Width           =   285
         End
         Begin VB.CommandButton cmdCall 
            Caption         =   "U"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   15.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   675
            Left            =   1380
            TabIndex        =   4
            ToolTipText     =   "Call"
            Top             =   420
            Width           =   615
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "x"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   15.75
               Charset         =   2
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   675
            Left            =   1440
            TabIndex        =   15
            ToolTipText     =   "Cancel"
            Top             =   420
            Width           =   615
         End
         Begin VB.CommandButton cmdOK 
            Caption         =   "a"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   15.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   675
            Left            =   5580
            TabIndex        =   9
            ToolTipText     =   "Done"
            Top             =   420
            Width           =   615
         End
         Begin VB.CommandButton cmdSkip 
            Caption         =   ":"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   15.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   675
            Left            =   5580
            TabIndex        =   8
            ToolTipText     =   "Skip"
            Top             =   420
            Width           =   615
         End
         Begin VB.CommandButton cmdServe 
            Caption         =   "^"
            BeginProperty Font 
               Name            =   "Webdings"
               Size            =   15.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   675
            Left            =   2040
            TabIndex        =   7
            ToolTipText     =   "Serve"
            Top             =   420
            Width           =   675
         End
         Begin VB.Label lblTempTime 
            Caption         =   "lblTempTime"
            Height          =   195
            Left            =   1260
            TabIndex        =   18
            Top             =   180
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.Label lblSet 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            Left            =   1230
            TabIndex        =   16
            Top             =   150
            Width           =   4125
         End
         Begin VB.Label lblOnQueueNum 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "NONE"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   150
            TabIndex        =   13
            Top             =   690
            Width           =   1125
         End
         Begin VB.Label lblOnQueue 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "On Queue"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   675
            Left            =   60
            TabIndex        =   12
            Top             =   420
            Width           =   1305
         End
         Begin VB.Label lblName 
            BackStyle       =   0  'Transparent
            Caption         =   "Q-Lab"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   90
            TabIndex        =   3
            Top             =   150
            Width           =   5100
         End
         Begin VB.Shape shpQueue 
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00404040&
            BorderStyle     =   0  'Transparent
            FillColor       =   &H00808080&
            FillStyle       =   0  'Solid
            Height          =   285
            Left            =   150
            Top             =   120
            Width           =   6045
         End
         Begin VB.Label lblNowServing 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "NOW SERVING N0088"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   375
            Left            =   2100
            TabIndex        =   10
            Top             =   450
            Width           =   3075
         End
         Begin VB.Label lblNumber 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "N0088"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   405
            Left            =   2760
            TabIndex        =   5
            Top             =   420
            Width           =   2805
         End
         Begin VB.Label lblNextQueue 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "NEXT: ----"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   2760
            TabIndex        =   17
            Top             =   840
            Width           =   2805
         End
         Begin VB.Label lblServingTime 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "00:00:00"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   2100
            TabIndex        =   11
            Top             =   810
            Width           =   3465
         End
         Begin VB.Shape shapeQueue 
            BackColor       =   &H00808080&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00808080&
            Height          =   1035
            Left            =   30
            Top             =   90
            Width           =   6195
         End
      End
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuUser 
         Caption         =   "User"
         Begin VB.Menu mnuChangePassword 
            Caption         =   "Change License Details && Password"
         End
         Begin VB.Menu mnuLogOff 
            Caption         =   "Log Off"
            Shortcut        =   ^L
         End
      End
      Begin VB.Menu mnuSearch 
         Caption         =   "Search Results"
         Checked         =   -1  'True
         Shortcut        =   {F3}
      End
      Begin VB.Menu mnuStat 
         Caption         =   "Statistics"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuRequest 
         Caption         =   "New Requests"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuWorklist 
         Caption         =   "Worklist"
         Shortcut        =   ^W
         Visible         =   0   'False
      End
      Begin VB.Menu mnuQC 
         Caption         =   "Quality Control"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuConsole 
         Caption         =   "LMS Console"
         Shortcut        =   +^{F1}
      End
      Begin VB.Menu mnuSep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCheckIn 
         Caption         =   "Specimen Check In"
         Shortcut        =   {F4}
      End
      Begin VB.Menu mnuCheckout 
         Caption         =   "Result Check Out"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuSep02 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu mnuConnection 
      Caption         =   "&Connection"
      Begin VB.Menu mnuConnect 
         Caption         =   "Connect(Receive Only)"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuSendReceive 
         Caption         =   "Connect(Send/Receive)"
         Shortcut        =   ^R
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSendID 
         Caption         =   "Connect(Send ID)"
         Shortcut        =   ^I
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSep00 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDisconnect 
         Caption         =   "Disconnect"
         Enabled         =   0   'False
         Shortcut        =   ^D
      End
      Begin VB.Menu mnusep18 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuRemote 
         Caption         =   "Connect to Remote Computer"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuBuildFile 
      Caption         =   "Maintenance"
      Visible         =   0   'False
      Begin VB.Menu mnuLabExam 
         Caption         =   "&Exams"
         Shortcut        =   ^E
      End
      Begin VB.Menu mnusep11 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClass 
         Caption         =   "N.V. Classi&fications"
         Shortcut        =   ^F
      End
      Begin VB.Menu mnuNvalues 
         Caption         =   "Normal &Values"
         Shortcut        =   ^V
      End
      Begin VB.Menu mnusep10 
         Caption         =   "-"
      End
      Begin VB.Menu mnuLabprofiles 
         Caption         =   "Profiles"
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuprofiles 
         Caption         =   "Profi&le Exams"
      End
      Begin VB.Menu mnusep09 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHospital 
         Caption         =   "&Hospital Profile"
         Shortcut        =   ^H
      End
      Begin VB.Menu mnuPathologist 
         Caption         =   "Pathologist"
         Shortcut        =   ^G
      End
      Begin VB.Menu mnuDoctors 
         Caption         =   "Physician"
         Shortcut        =   ^Y
      End
      Begin VB.Menu mnuMedtech 
         Caption         =   "Med. Tech."
         Shortcut        =   ^M
      End
      Begin VB.Menu sep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFlagLists 
         Caption         =   "Flag List&s"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuSelectionLists 
         Caption         =   "Selection Lists &Update..."
         Shortcut        =   ^U
      End
      Begin VB.Menu mnusep12 
         Caption         =   "-"
      End
      Begin VB.Menu mnuReportFormats 
         Caption         =   "Repor&t Formats"
         Shortcut        =   ^T
      End
   End
   Begin VB.Menu mnuReports 
      Caption         =   "Reports"
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   0
         Begin VB.Menu mnuReports0 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   1
         Visible         =   0   'False
         Begin VB.Menu mnuReports1 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   2
         Visible         =   0   'False
         Begin VB.Menu mnuReports2 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   3
         Visible         =   0   'False
         Begin VB.Menu mnuReports3 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   4
         Visible         =   0   'False
         Begin VB.Menu mnuReports4 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   5
         Visible         =   0   'False
         Begin VB.Menu mnuReports5 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   6
         Visible         =   0   'False
         Begin VB.Menu mnuReports6 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   7
         Visible         =   0   'False
         Begin VB.Menu mnuReports7 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   8
         Visible         =   0   'False
         Begin VB.Menu mnuReports8 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   9
         Visible         =   0   'False
         Begin VB.Menu mnuReports9 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   10
         Visible         =   0   'False
         Begin VB.Menu mnuReports10 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   11
         Visible         =   0   'False
         Begin VB.Menu mnuReports11 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   12
         Visible         =   0   'False
         Begin VB.Menu mnuReports12 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   13
         Visible         =   0   'False
         Begin VB.Menu mnuReports13 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   14
         Visible         =   0   'False
         Begin VB.Menu mnuReports14 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   15
         Visible         =   0   'False
         Begin VB.Menu mnuReports15 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   16
         Visible         =   0   'False
         Begin VB.Menu mnuReports16 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   17
         Visible         =   0   'False
         Begin VB.Menu mnuReports17 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   18
         Visible         =   0   'False
         Begin VB.Menu mnuReports18 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuSection 
         Caption         =   "Section..."
         Index           =   19
         Visible         =   0   'False
         Begin VB.Menu mnuReports19 
            Caption         =   "No Reports Defined..."
            Index           =   0
         End
      End
      Begin VB.Menu mnuWorklistReport 
         Caption         =   "Worklist Report"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuLogbook 
         Caption         =   "Summary Logbook"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuOtherReports 
         Caption         =   "Custom Reports..."
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnusep08 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReprint 
         Caption         =   "Reprint Result"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuSupplies 
      Caption         =   "Supplies"
      Visible         =   0   'False
      Begin VB.Menu mnuInventory 
         Caption         =   "Laboratory Inventory"
      End
   End
   Begin VB.Menu mnuSettings 
      Caption         =   "&Settings"
      Begin VB.Menu mnuControlPanel 
         Caption         =   "Pr&ogram Setup..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuProgSettings 
         Caption         =   "Program Settings"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFormSet 
         Caption         =   "Result Form Settings"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSep03 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuComSet 
         Caption         =   "Communication Settings"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuConSet 
         Caption         =   "Database Connection Settings"
      End
      Begin VB.Menu mnuConnServ 
         Caption         =   "Connect to Server..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuInitDTP 
         Caption         =   "Initialize DTP..."
      End
      Begin VB.Menu mnuSep05 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuOptions 
         Caption         =   "Options..."
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuQlab 
      Caption         =   "QLAB"
      Begin VB.Menu mnuQlabCall 
         Caption         =   "Call"
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuQlabServe 
         Caption         =   "Serve"
         Shortcut        =   {F9}
      End
      Begin VB.Menu mnuQlabSkip 
         Caption         =   "Skip"
         Shortcut        =   {F12}
      End
   End
   Begin VB.Menu mnuTools 
      Caption         =   "Tools"
      Visible         =   0   'False
      Begin VB.Menu mnuBarCode 
         Caption         =   "Print Barcode"
      End
      Begin VB.Menu mnuFixAttachment 
         Caption         =   "Fix Database Attachments..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuClearBuffer 
         Caption         =   "Clear Database Buffer..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuArchive 
         Caption         =   "Archive Database"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuBackUp 
         Caption         =   "Database Maintenance..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPlugTest 
         Caption         =   "Plugin Test..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuStatistics 
         Caption         =   "Statistics..."
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "&Window"
      Visible         =   0   'False
      WindowList      =   -1  'True
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "Help"
      Visible         =   0   'False
      Begin VB.Menu mnuAbout 
         Caption         =   "About LMS | ONE"
      End
      Begin VB.Menu mnuSep07 
         Caption         =   "-"
      End
      Begin VB.Menu mnuactivation 
         Caption         =   "License Manager"
      End
   End
End
Attribute VB_Name = "mdiMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ResizeFirst As Boolean
#If Win32 Then
   Private Declare Function SetWindowLong Lib "user32" Alias _
      "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, _
      ByVal dwNewLong As Long) As Long
   Private Declare Function GetWindowLong Lib "user32" Alias _
      "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) _
      As Long
#Else
   Declare Function SetWindowLong Lib "User" (ByVal hwnd As Integer, _
      ByVal nIndex As Integer, ByVal dwNewLong As Long) As Long
    Declare Function GetWindowLong Lib "User" (ByVal hwnd As Integer, _
      ByVal nIndex As Integer) As Long
#End If

Const WS_MINIMIZEBOX = &H20000
Const WS_MAXIMIZEBOX = &H10000
Const GWL_STYLE = (-16)
Dim ScrollX As Long
Private mForms As New ClassForms

Private Sub cmdCancel_Click()
    QLab.CancelServeNumber lblNumber.Caption, QLab.QueueType
    lblServingTime.Caption = "00:00:00"
    lblOnQueueNum_Change
    tmrServingElapse_Timer
End Sub

Private Sub cmdCheckIn_Click()
Dim cForms As New ClassForms
    If cForms.ShowSpecimenReqCheckin(QLab.GetQueueRequestID(QLab.GetQueueServe)) = "Done" Then
        If cmdOK.Visible Then cmdOK_Click
    End If
End Sub

Private Sub InactiveTimer1_UserInactive()
    'HostSA.showLogin
    mnuLogOff_Click
End Sub

Private Sub MDIForm_Click()
If Not frmWall.Visible Then frmWall.Show
End Sub

Private Sub MDIForm_Load()
Dim rstVersion As adodb.Recordset
Dim isCorrectVersion As Boolean
Dim DInstrumentId As String
Dim cx As Long
Dim cy As Long
Dim retval As Long
Dim L As Long
Dim InitActivex As String
On Error GoTo errFound
InitActivex = ""
Me.MousePointer = 11
ResizeFirst = True
    ShowTaskbar True
    Me.Width = Screen.Width
    Me.Height = Screen.Height
    Me.Left = 1
    Me.Top = 1
'    InitCommonControlsVB
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Opening Broadcast Port..."
    DoEvents
    InitActivex = "FileSystemObject"
    OpenWSBroadcast
    Me.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    isCorrectVersion = True
    Set rstVersion = myConnection.Execute("Select * from tbVersion")
    Set rstSettings = myConnection.Execute("Select * from tblabsettings where instrumentID = '" & InstrumentID & "'")
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Checking Version..."
'    DoEvents
    If isCorrectVersion Then
        If Val(rstVersion.Fields("Major").Value & "") = 2 And Val(rstVersion.Fields("Minor").Value) < 55 Then
            sbrStatus.Panels(1).Text = "DB Version " & rstVersion.Fields("Major").Value & "." & rstVersion.Fields("Minor").Value
        Else
            sbrStatus.Panels(1).Text = "DB Version " & rstVersion.Fields("Major").Value & "." & rstVersion.Fields("Minor").Value & " (" & rstVersion.Fields("Date").Value & ")"
        End If
        Set rstVersion = Nothing
    End If
    sbrStatus.Panels(6).Text = WinVersion
'    mnuactivation.Visible = ShowActivation
    GetDBSettings
    If DBServerType = "LOCAL DATABASE" Then
        sbrStatus.Panels(1).Text = "[LOCAL DB] - " & sbrStatus.Panels(1).Text
    Else
        sbrStatus.Panels(1).Text = "[" & myConnection.DefaultDatabase & "] " & sbrStatus.Panels(1).Text
    End If
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing Comset..."
'    DoEvents
    InitActivex = "ComsetLSM.dll"
    Set mComSet = CreateObject("ComsetLMS.ComSettings")
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing FSO..."
    DoEvents
    If InstrumentID = "HMX" Then DInstrumentId = "STKS/HMX/LH" Else DInstrumentId = InstrumentID
    If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
        Me.Caption = UCase(App.Title) & " | ONE v" & App.Major & "." & App.Minor
    Else
        Me.Caption = App.Title & " v" & App.Major & "." & App.Minor
    End If
    If Not HostRE Is Nothing Then
        sbrStatus.Panels(3).Text = "HostForms(SA/RE): " & HostSA.Version & " / " & HostRE.Version
    End If
    'sbrStatus.Panels(3).Text = "HostForms(SA): " & HostSA.Version
    sbrStatus.Panels(2).Text = ""
    setButtons 1, 0, 1, 1, 1
    InitActivex = "DTP"
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing DTP..."
    DoEvents
    If EnableDTP Then
        If Val(ObjDTP.ErrorNum) <> 0 Then
            mnuInitDTP.Visible = True
        Else
            mnuInitDTP.Visible = False
        End If
    Else
        mnuInitDTP.Visible = False
    End If
    InitActivex = ""
    If Val(GetSetting("LMS", "Settings", "AutoConnect", "0")) = 1 Then
        frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
        frmSplash.lblStatus.Caption = "Initializing Serial Communication..."
        DoEvents
        ReturnValue = ""
        mnuConnect_Click
        If Len(Trim(ReturnValue)) > 0 Then
            Me.Enabled = False
            frmSplash.ShowWait ReturnValue
            ReturnValue = ""
            Me.Enabled = True
        End If
        MDIForm_Resize
    End If
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "OS Check..."
    DoEvents
    If WinVersion = "Windows Vista" Or WinVersion = "Windows 7" Then
        If Val(GetSetting("LMS", "Settings", "VistaFolder", "0")) = 0 Then
            SaveSetting "LMS", "LOCAL", "DATABASE", Blowfish.EncryptString(App.Path & "\Data\LabBuffer.mdb", myKey, True)
            SaveSetting "LMS", "LOCAL", "DATABASEPASSWORD", Blowfish.EncryptString("instantiation", myKey, True)
            SaveSetting "LMS", "Settings", "VistaFolder", "1"
        End If
    End If
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Loading Forms..."
    DoEvents
    frmWall.Show
    MDIForm_Resize
    If Val(getGlobalSettings("LOCKTIMEOUT", "30", False)) = 0 Then
        InactiveTimer1.Enabled = False
    Else
        InactiveTimer1.Enabled = True
        InactiveTimer1.InactiveInterval = Val(getGlobalSettings("LOCKTIMEOUT", "30", False)) * 60000
    End If
    ResizeFirst = False
    If WorkstationStatus = "2" Then
        SetInstrumentMode
        L = GetWindowLong(Me.hwnd, GWL_STYLE)
        L = L And Not (WS_MAXIMIZEBOX)
        L = SetWindowLong(Me.hwnd, GWL_STYLE, L)
    Else
        L = GetWindowLong(Me.hwnd, GWL_STYLE)
        L = L And Not (WS_MINIMIZEBOX)
        L = L And Not (WS_MAXIMIZEBOX)
        L = SetWindowLong(Me.hwnd, GWL_STYLE, L)
    End If
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing QLab..."
    DoEvents
    frmSplash.lblStatus.Caption = "Initializing Inventory..."
    If Val(FindSetting("LMS", "LabInventory", "EnableInventory", "0")) = 1 Then
        InitializeInventory True
    Else
        InitializeInventory False
    End If
    InitializeQLab
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Finalize Setup..."
    DoEvents
    MDIForm_Resize
    ProcessNotification
    BackupSched = GetSetting("LMS", "Database", "DailyBackup", "")
    If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
        mnuHelp.Visible = True
    End If
errFound:
    If Err.Number <> 0 Then
        Me.Enabled = False
        Select Case Err.Number
            Case 429
                frmSplash.ShowWait InitActivex & ": " & "Failed to initialize component."
                'MsgBox "Failed to initialize program. Some components are not installed properly." & vbCrLf & "Component: " & InitActivex, vbOKOnly + vbExclamation, App.ProductName
            Case 53
                'frmSplash.ShowWait Err.Number & Err.Description
                Err.Clear
                Resume Next
            Case -2147217865
                sbrStatus.Panels(1).Text = "DB Version 1.0"
                isCorrectVersion = False
                Err.Clear
                Resume Next
            Case 3704
                Unload frmSplash
                ShowTaskbar False
                Set HostSA = CreateObject("HostForms2_SA.ClassForms")
                If HostSA.showInputBox("Database not set. Enter Password.", , , , , , True) = "spaceenter" Then
                    mnuConSet_Click
                End If
1            Case Else
                frmSplash.ShowWait Err.Number & ": " & Err.Description
                'MsgBox Err.Description, vbOKOnly + vbExclamation, App.ProductName
        End Select
        End
'        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
'        frmSplash.lblStatus.Caption = "Error Detected: " & Err.Description
'        DoEvents
    End If
    If frmSplash.Visible Then Unload frmSplash
    Me.Enabled = True
    Me.MousePointer = 0
End Sub

Private Sub MDIForm_Resize()
On Error Resume Next
    If ResizeFirst Then
        If Screen.Width <> initScreenSize Then
            Me.Top = 1
            Me.Left = 1
            Me.Width = Screen.Width
            Me.Height = Screen.Height
            initScreenSize = Screen.Width
            DoEvents
            If Screen.Width = 12000 Then
                Me.Picture = LoadPicture(App.Path & "\" & "lab-i.sys")
            Else
                Me.Picture = LoadPicture(App.Path & "\" & "lab-i_L.sys")
            End If
        End If
    
        If GetSetting("HostForms", "Forms", "Viewsearch", "0") = "1" Then
            If EnableDTP And Val(GetSetting("LMS", "DaTran", "DisableSearch", "0")) = 1 Then
                mnuSearch.Checked = False
                tbrMain.Buttons("Search").Value = tbrUnpressed
                tbrMain.Buttons("Search").Enabled = False
                mnuSearch.Enabled = False
                frmSearch.Hide
                frmReceiveData.Top = 1
                frmReceiveData.Height = mdiMain.ScaleHeight
            Else
                mnuSearch.Checked = True
                tbrMain.Buttons("Search").Value = tbrPressed
                tbrMain.Buttons("Search").Enabled = True
                mnuSearch.Enabled = True
                frmSearch.Show
                If isConnected Then
                        frmSearch.Top = 1
                        frmSearch.Height = mdiMain.ScaleHeight / 2
                        frmReceiveData.Top = frmReceiveData.Height
                        frmReceiveData.Height = mdiMain.ScaleHeight / 2
                Else
                        frmSearch.Top = 1
                        frmSearch.Height = mdiMain.ScaleHeight
                        frmSearch.fraBody(0).Height = frmSearch.Height
                End If
            End If
        Else
            If isConnected Then
                frmReceiveData.Top = 1
                frmReceiveData.Height = mdiMain.ScaleHeight
            End If
            mnuSearch.Checked = False
            frmSearch.Hide
        End If
        If isResultVisible Then
            frmSearchResult2.Top = 1
            frmSearchResult2.Height = mdiMain.ScaleHeight  'mdiMain.Height - 800
            frmSearchResult2.Width = mdiMain.ScaleWidth - frmSearch.Width 'mdiMain.Width - 5100
            If mdiMain.mnuSearch.Checked Or isConnected Then
                frmSearchResult2.Left = frmSearch.Width  '4815 + 80
            Else
                frmSearchResult2.Left = 1
            End If
        End If
        frmWall.changeSize
    Else
        Me.Width = Screen.Width
        Me.Height = Screen.Height
        Me.Left = 1
        Me.Top = 1
    End If
    fraQueueing.Left = tbrMain.Width - (fraQueueing.Width + 50)
    ScrollX = Notification.Width
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
On Error Resume Next
ShowTaskbar False
If Not ForceUnload Then
    If MsgBox("Are you sure you want to close the application?", vbYesNo + vbQuestion, App.ProductName) = vbYes Then
    '    CloseWSBroadcast
        If isDBconnected Then
            If DBServerType = "MSSQL SERVER" Then
                myConnection.Execute "sp_LockRequest_Delete '" & WorkStationID & "'"
'                myConnection.Execute "sp_ProcessBufferUnLock '" & WorkStationID & "','" & InstrumentID & "'"
            End If
        End If
'        Unload frmProcess
        If isDBconnected Then
            myConnection.Close
            isDBconnected = False
        End If
        Set HostSA = Nothing
        Set myConnection = Nothing
        SendWSRequest "OFFLINE" & "|" & wsBroadcast.LocalHostName & "|SERVER"
    Else
        Cancel = 1
        If isConnected Then frmReceiveData.Show
        If isResultVisible Then frmSearchResult2.Show
        frmWall.Show
        ShowTaskbar True
    End If
Else
    SendWSRequest "OFFLINE" & "|" & wsBroadcast.LocalHostName & "|SERVER"
End If
End Sub

Private Sub mnuAbout_Click()
'    frmAbout.Show 1
End Sub

Private Sub mnuactivation_Click()
    frmLicenseManager.Show 1
End Sub

'Private Sub mnuactivation_Click()
'    frmActivation.Show 1
'End Sub

Private Sub mnuBackUp_Click()
'    If isResultVisible Then frmSearchResult2.Visible = False
'    frmDbMan.Show 1
End Sub

'Private Sub mnuBarCode_Click()
'    frmBarCode.Show 1
'End Sub

Private Sub mnuChangePassword_Click()
    frmChangePassword.Show 1
End Sub

Private Sub mnuCheckIn_Click()
Dim myCommand As String
Dim rstTemp As adodb.Recordset
Dim rstTemp2 As adodb.Recordset
Dim myString As String
Dim mySampleID As String
Dim StringtoSend As String
Dim arrTemp() As String
    myString = ""
    mySampleID = ""
    frmSpecimenCheckIn.Show 1
    If Len(ReturnValue) > 0 Then
        myCommand = "select a.RVRequestID as RequestID,b.Specimen, b.SectionID " & _
        "from tbLabRequestValues as a left outer join " & _
        "tbCoLabRequestExam as b on a.RVTestID  = b.ExamRequestID and a.RVSectionID = b.SectionID " & _
        "where RVSampleID in ('" & Replace(ReturnValue, "|", "','") & "')"
        Set rstTemp = myConnection.Execute(myCommand)
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            Do While Not rstTemp.EOF
                Set rstTemp2 = myConnection.Execute("sp_ReqExamStatus_Select '" & rstTemp.Fields("RequestID").Value & "','" & rstTemp.Fields("Specimen").Value & "','" & rstTemp.Fields("SectionID").Value & "'")
                If rstTemp2.RecordCount > 0 Then
                    arrTemp = Split(rstTemp2.Fields("SampleDetails").Value, "^")
                    If Len(Trim(myString)) = 0 Then
                        myString = rstTemp2.Fields("SampleDetails").Value
                        mySampleID = arrTemp(3)
                    Else
                        myString = myString & "|" & rstTemp2.Fields("SampleDetails").Value
                        mySampleID = mySampleID & "^" & arrTemp(3)
                    End If
                End If
                rstTemp.MoveNext
            Loop
            If isResultVisible And Len(Trim(myString)) > 0 Then
                frmSearchResult2.RefreshSearchResult Blowfish.EncryptString(myString, myKey, True)
                SendWSRequest "RFSSRC2|" & WorkStationName & "|LOCATION|" & InstrumentID & "|" & WorkStationLocation & "|" & mySampleID
                myString = ""
            End If
        End If
    End If
End Sub

Private Sub mnuCheckout_Click()
    frmSpecimenCheckOut.Show 1
End Sub

Private Sub mnuClass_Click()
    HostSA.showClassifications
End Sub

Private Sub mnuClearBuffer_Click()
If MsgBox("Are you sure you want to clear the instrument database buffer?", vbCritical + vbYesNo + vbDefaultButton2, App.ProductName) = vbYes Then
    myConnection.Execute "delete from LabUnprocessed"
    MsgBox "Instrument Database Buffer has been cleared.", vbOKOnly + vbInformation, App.ProductName
End If
End Sub

Private Sub mnuComSet_Click()
    mComSet.showsettings
End Sub

Private Sub mnuConnect_Click()
On Error Resume Next
    Load frmReceiveData
    If isConnected Then setButtons 0, 1, 0, 0, 0 Else setButtons 1, 0, 1, 1, 0
End Sub

Private Sub mnuConnServ_Click()
OpenConnection
Me.mnuConnServ.Visible = Not isDBconnected
End Sub

Private Sub mnuConSet_Click()
Dim mConnected As Boolean
mConnected = isDBconnected
Unload frmSearchResult2
isResultVisible = False
frmDBsettings.Show 1
frmSplash.Show
frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
frmSplash.lblStatus.Caption = "Connecting to database..."
DoEvents
CloseConnection
GetDBSettings2
Me.Enabled = False
OpenConnection
If Not mConnected Then
    If isDBconnected Then
        frmSplash.lblStatus.Caption = "Connected to database..."
        frmSplash.ShowWait "Connection Succesful. Application will now close."
    Else
        frmSplash.lblStatus.Caption = "Connection Failed..."
        frmSplash.ShowWait "Unable to connect to database. Application will now close."
    End If
Else
    If Not isDBconnected Then
        frmSplash.lblStatus.Caption = "Connection Failed..."
        frmSplash.ShowWait "Unable to connect to database. Application will now close."
        ForceUnload = True
    End If
End If
Me.Enabled = True
Unload frmSplash
mdiMain.mnuConnServ.Visible = Not isDBconnected
If ForceUnload Then Unload Me
End Sub

Private Sub mnuConsole_Click()
    frmConsole.Show 1
End Sub

Private Sub mnuControlPanel_Click()
If isConnected Then
    If MsgBox("Do you want to disconnect from machine?", vbQuestion + vbYesNo + vbDefaultButton2, "Disconnect") = vbYes Then
        mnuDisconnect_Click
    End If
End If
frmControlPanel.Show 1
End Sub

Private Sub mnuDisconnect_Click()
    Unload frmReceiveData
        If WorkstationStatus = "1" Then
            If isConnected Then
                    frmSearch.Top = 1
                    frmSearch.Height = mdiMain.ScaleHeight / 2
                    frmReceiveData.Top = frmReceiveData.Height
                    frmReceiveData.Height = mdiMain.ScaleHeight / 2
            Else
                    frmSearch.Top = 1
                    frmSearch.Height = mdiMain.ScaleHeight
                    frmSearch.fraBody(0).Height = frmSearch.Height - 300
            End If
        End If
End Sub

Private Sub mnuDoctors_Click()
    HostSA.showphysician
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuFlagLists_Click()
    HostSA.showRemarksTemplate
End Sub

Private Sub mnuFormSet_Click()
    HostSA.showformsettings
End Sub

Private Sub mnuHospital_Click()
    HostSA.showHospitalInfo
End Sub

Private Sub mnuInitDTP_Click()
    If MsgBox("DTP LOG " & vbCrLf & ObjDTP.ErrorNum & ": " & ObjDTP.ErrorDesc & vbCrLf & vbCrLf & "Do you want to Initialize Plugin?", vbYesNo + vbQuestion + vbDefaultButton2, "DTP") = vbYes Then
        ObjDTP.ReInit
        If ObjDTP.ErrorNum <> 0 Then
            mnuInitDTP.Visible = True
        Else
            mnuInitDTP.Visible = False
        End If
    End If
End Sub

Private Sub mnuInventory_Click()
On Error GoTo errFound
    HostInventory.ShowForms UserID
errFound:
If Err.Number <> 0 Then
    MsgBox "Unable to initialize Inventory due to:" & vbCrLf & Err.Number & ":" & Err.Description, vbOKOnly + vbInformation, "Inventory Error"
End If
End Sub

Private Sub mnuLabExam_Click()
    HostSA.showLabExams
End Sub

Private Sub mnuLabprofiles_Click()
    HostSA.showLabProfiles
End Sub

Private Sub mnuLogbook_Click()
    HostSA.showlogbook
End Sub

Private Sub mnuLogOff_Click()
Dim L As Long
    sbrStatus.Panels(2).Text = ""
    InactiveTimer1.Enabled = False
    UserID = ""
    SendWSRequest "LOGINCHKOUT" & "|" & WorkStationName & "|ALL|" & UserID & "|" & getUserDisplayName(True)
    If cmdStart.Caption = "<" And cmdStart.Visible Then
        cmdStart_Click
    End If
    UserID = HostSA.showLogin
    If Len(UserID) = 0 Then
        ForceUnload = True
        frmReceiveData.AutoUnload = True
        mdiMain.tmrRegistration.Enabled = True
    Else
        If myConnection.State = 1 Then
            myConnection.Close
            myConnection.Open
        End If
        InactiveTimer1.Enabled = True
        If WorkStationReceptOverride = "1" Then
            UserRights = "4"
            setUserRights UserRights
        Else
            UserRights = GetUserRights(UserID)
            setUserRights UserRights
        End If
        If UserRights = "1" Then
            Me.Caption = App.Title & " v" & App.Major & "." & App.Minor & " rev. " & App.Revision
        Else
            Me.Caption = App.Title & " v" & App.Major & "." & App.Minor
        End If
        If WorkStationReceptOverride = "1" Then
            Me.Caption = Me.Caption & " - [RECEPTION MODE]"
        End If
        CloseForms
        SendWSRequest "LOGINCHKIN" & "|" & WorkStationName & "|ALL|" & UserID & "|" & getUserDisplayName
        'SendWSRequest "LOGINCHKIN" & "|" & WorkStationName & "|SERVER|" & UserID & "|" & getUserDisplayName
        If mdiMain.mnuSearch.Checked Then
            frmSearch.FillFilter
        End If
        LoadOtherReports
    End If
    sbrStatus.Panels(2).Text = " " & getUserDisplayName & " "
    If Len(Trim(Dir(App.Path & "\DBLogger.txt"))) > 0 Then
        Kill App.Path & "\DBLogger.txt"
    End If
    SetDBLogger
    If WorkstationStatus = "2" Then
        SetInstrumentMode
        L = GetWindowLong(Me.hwnd, GWL_STYLE)
        L = L And Not (WS_MAXIMIZEBOX)
        L = SetWindowLong(Me.hwnd, GWL_STYLE, L)
    Else
        L = GetWindowLong(Me.hwnd, GWL_STYLE)
        L = L And Not (WS_MINIMIZEBOX)
        L = L And Not (WS_MAXIMIZEBOX)
        L = SetWindowLong(Me.hwnd, GWL_STYLE, L)
    End If
End Sub

Private Sub mnuMedtech_Click()
    HostSA.showmedTech
End Sub

Private Sub mnuNvalues_Click()
    HostSA.showNormalValues
End Sub

Private Sub mnuOtherReports_Click()
    HostSA.UserIDshowOtherReports , WorkStationID
End Sub

Private Sub mnuOtherRpt_Click(Index As Integer)
If Index > 0 Then
'     HostSA.showOtherReports UserID, WorkStationID, "3", mnuOtherRpt(Index).Tag, mnuOtherRpt(Index).Caption
End If
End Sub

Private Sub mnuPathologist_Click()
    HostSA.showPathologist
End Sub

Private Sub mnuPlugTest_Click()
Dim cForms As New ClassForms
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("select * from labunprocessed")
    If rstTemp.RecordCount > 0 Then
        If cForms.showInputBox("Password", , , , , , True) = "standard" Then frmPlugInTest.Show 1
    Else
        MsgBox "No Record found.", vbOKOnly, App.ProductName
    End If
End Sub

Private Sub mnuprofiles_Click()
    HostSA.showProfileExams
End Sub

Private Sub mnuProgSettings_Click()
Dim EnablePlugin As Integer
Dim PluginName As String
frmSettings.Show 1
EnablePlugin = Val(GetSetting("LMS", "Settings", "EnablePlugin", "0"))
If EnablePlugin = 1 Then
    PluginName = Format(GetSetting("LMS", "Settings", "PlugIN", ""), ">")
    Set MsgDef = CreateObject(Replace(PluginName, ".DLL", ".MessageDef"))
    InstrumentID = MsgDef.InstrumentID
    MessageFormat = MsgDef.MessageFormat
Else
    InstrumentID = "HMX"
    MessageFormat = "STKS"
End If
End Sub

Private Sub mnuQlabCall_Click()
    If cmdCall.Enabled Then cmdCall_Click
End Sub

Private Sub mnuQlabServe_Click()
    If cmdServe.Enabled Then cmdServe_Click
End Sub

Private Sub mnuQlabSkip_Click()
    If cmdSkip.Enabled Then cmdSkip_Click
End Sub

Private Sub mnuReportFormats_Click()
    HostSA.showReportFormats
    setResultReport
    HostSA.wRPTname = RPTName
End Sub

Private Sub mnuReports0_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports0(Index).Tag, mnuReports0(Index).Caption
End Sub

Private Sub mnuReports1_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports1(Index).Tag, mnuReports1(Index).Caption
End Sub

Private Sub mnuReports2_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports2(Index).Tag, mnuReports2(Index).Caption
End Sub

Private Sub mnuReports3_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports3(Index).Tag, mnuReports3(Index).Caption
End Sub

Private Sub mnuReports4_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports4(Index).Tag, mnuReports4(Index).Caption
End Sub

Private Sub mnuReports5_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports5(Index).Tag, mnuReports5(Index).Caption
End Sub

Private Sub mnuReports6_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports6(Index).Tag, mnuReports6(Index).Caption
End Sub

Private Sub mnuReports7_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports7(Index).Tag, mnuReports7(Index).Caption
End Sub

Private Sub mnuReports8_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports8(Index).Tag, mnuReports8(Index).Caption
End Sub

Private Sub mnuReports9_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports9(Index).Tag, mnuReports9(Index).Caption
End Sub

Private Sub mnuReports10_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports10(Index).Tag, mnuReports10(Index).Caption
End Sub
Private Sub mnuReports11_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports11(Index).Tag, mnuReports11(Index).Caption
End Sub

Private Sub mnuReports12_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports12(Index).Tag, mnuReports12(Index).Caption
End Sub

Private Sub mnuReports13_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports13(Index).Tag, mnuReports13(Index).Caption
End Sub

Private Sub mnuReports14_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports14(Index).Tag, mnuReports14(Index).Caption
End Sub

Private Sub mnuReports15_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports15(Index).Tag, mnuReports15(Index).Caption
End Sub

Private Sub mnuReports16_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports16(Index).Tag, mnuReports16(Index).Caption
End Sub

Private Sub mnuReports17_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports17(Index).Tag, mnuReports17(Index).Caption
End Sub

Private Sub mnuReports18_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports18(Index).Tag, mnuReports18(Index).Caption
End Sub

Private Sub mnuReports19_Click(Index As Integer)
    HostSA.showOtherReports UserID, WorkStationID, "3", mnuReports19(Index).Tag, mnuReports19(Index).Caption
End Sub

Private Sub mnuRequest_Click()
    HostRE.showSearchForm UserID, getUserDisplayName, ""
    'frmRequest.Show 1
End Sub

Private Sub mnuSearch_Click()
If mnuSearch.Checked Then
    mnuSearch.Checked = False
    tbrMain.Buttons("Search").Value = tbrUnpressed
    frmSearch.Hide
    If isResultVisible Then frmSearchResult2.Hide
    SaveSetting "HostForms", "Forms", "Viewsearch", "0"
    If isConnected Then
        frmReceiveData.Height = mdiMain.ScaleHeight
        frmReceiveData.Top = 1
    End If
Else
    mnuSearch.Checked = True
    tbrMain.Buttons("Search").Value = tbrPressed
    frmSearch.Show
    frmSearch.dtstart.Value = Format(Now, "mm/dd/yyyy ") & "00:00"
    frmSearch.dtEnd.Value = Format(Now, "mm/dd/yyyy ") & "23:59"
    SaveSetting "HostForms", "Forms", "Viewsearch", "1"
    If isConnected Then
        frmReceiveData.Height = mdiMain.ScaleHeight / 2
        frmReceiveData.Top = frmSearch.Height
    End If
End If
End Sub

Private Sub mnuSelectionLists_Click()
    HostSA.showSelectionLists
End Sub

Private Sub mnuSendID_Click()
'    myCommStat = cs_SendID
    Load frmReceiveData
    If isConnected Then setButtons 0, 1, 0, 0, 0
End Sub

Private Sub mnuSendReceive_Click()
'    myCommStat = cs_SendReceive
    Load frmReceiveData
    If isConnected Then setButtons 0, 1, 0, 0, 0
End Sub


Private Sub mnuStat_Click()
'On Error Resume Next
'    frmStatistics.Show 1
'    If Len(Trim(ReturnValue)) > 0 And mnuSearch.Checked Then
'        frmSearch.dtstart = Format(ReturnValue, "mm/dd/yyyy 00:00")
'        frmSearch.dtEnd = Format(ReturnValue, "mm/dd/yyyy 23:59")
'        frmSearch.txtPatientName = ""
'        frmSearch.txtSequenceNum = ""
'        frmSearch.chkResultDate.Value = 1
'        frmSearch.cmdSearch_Click
'    End If
End Sub

Private Sub mnuWorklist_Click()
    frmWorkList.Show 1
End Sub

Private Sub mnuWorklistReport_Click()
    HostSA.showWorklistReport
End Sub

Private Sub tbrMain_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.Key
    Case "Search"
        mnuSearch_Click
    Case "Lab Exams"
        mnuLabExam_Click
    Case "Connect"
        mnuConnect_Click
    Case "Exit"
        mnuExit_Click
    Case "Communication"
        mnuComSet_Click
    Case "Disconnect"
        mnuDisconnect_Click
    Case "database"
        mnuBackUp_Click
    Case "medtechs"
        mnuMedtech_Click
    Case "doctors"
        mnuDoctors_Click
    Case "pathologists"
        mnuPathologist_Click
    Case "Logoff"
        mnuLogOff_Click
End Select
End Sub

Private Sub tbrMain_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
Select Case ButtonMenu.Key
    Case "c1"
        mnuConnect_Click
    Case "c2"
        mnuSendReceive_Click
    Case "c3"
        mnuSendID_Click
End Select
End Sub

Private Sub tmrCall_Timer()
If cmdSkip.Visible Then
    lblServingTime.Caption = TimerElapse(Format(lblTempTime, "HH:mm:ss"), Format(Now, "MM/dd/yyyy HH:mm:ss"))
    If Len(lblServingTime.Caption) >= 8 Then
        If Val(Mid(lblServingTime.Caption, 4, 2)) >= 0 And Val(Mid(lblServingTime.Caption, 7, 2)) > 10 Then
            cmdSkip.Enabled = False
            tmrCall.Enabled = False
        Else
            cmdSkip.Enabled = True
        End If
    End If
End If
End Sub

Private Sub tmrDailyBackup_Timer()
Dim timeS As String
Dim tempNow As Date
On Error GoTo errFound
If DBDatabase <> "" And isDBconnected Then
    If BackupSched = "" Then
        timeS = 0
    Else
        timeS = DateDiff("s", Format(Now, "dd-MMM-YY HH:mm:ss"), BackupSched)
        If timeS > 30 Then
            tmrDailyBackup.Interval = 30000
            Exit Sub
        End If
    End If
    If timeS <= 0 Then
        tempNow = Now
        SaveSetting "LMS", "Database", "DailyBackup", Format(DateAdd("d", 1, Now), "mm/dd/yyyy 23:59")
        BackupSched = GetSetting("LMS", "Database", "DailyBackup", "")
        timeS = DateDiff("s", Format(Now, "dd-MMM-YY HH:mm:ss"), BackupSched)
        frmDailyBackup.Show 1
    End If
    If timeS <= 30 Then
        tmrDailyBackup.Interval = timeS * 1000
    End If
End If
errFound:
End Sub

Private Sub tmrNotification_Timer()
Notification.Cls
If Len(Trim(lblNotification.Caption)) > 0 Then
    If ScrollX >= (0 - lblNotification.Width) Then
        ScrollX = ScrollX - 10
        Notification.CurrentX = ScrollX
    Else
        ScrollX = Notification.Width
        Notification.CurrentX = ScrollX
    End If
    Notification.CurrentY = 50
    Notification.Print lblNotification.Caption
Else
    tmrNotification.Enabled = False
End If
End Sub

Private Sub tmrRegistration_Timer()
    If ForceUnload Then
        Unload Me
    Else
        tmrRegistration.Enabled = False
        UserID = HostSA.showLogin
        If Len(UserID) = 0 Then
            ForceUnload = True
            frmReceiveData.AutoUnload = True
            mdiMain.tmrRegistration.Enabled = True
        End If
        sbrStatus.Panels(2).Text = "     " & getUserDisplayName & "     "
    End If
End Sub

Private Sub CloseForms()
Dim ctr As Integer
Dim mhWnd() As Form
Dim willReset As Boolean
On Error GoTo errFound
willReset = False
ctr = 0
    Dim frm As Form
    For Each frm In Forms
       If frm.Name <> "mdiMain" And frm.Name <> "frmReceiveData" And frm.Name <> "frmSearch" And frm.Name <> "frmSearchResult2" And frm.Name <> "frmWall" Then
            ctr = ctr + 1
       End If
   Next frm
   ReDim mhWnd(ctr) As Form
   ctr = 0
   For Each frm In Forms
'       If frm.hWnd <> Me.hWnd And frm.hWnd <> frmReceiveData.hWnd And frm.hWnd <> frmSearch.hWnd And frm.hWnd <> frmSearchResult2.hWnd And frm.hWnd <> frmWall.hWnd Then
       If frm.Name <> "mdiMain" And frm.Name <> "frmReceiveData" And frm.Name <> "frmSearch" And frm.Name <> "frmSearchResult2" And frm.Name <> "frmWall" Then
           ctr = ctr + 1
           Set mhWnd(ctr) = frm
       End If
       If frm.Name = "frmSearchResult2" Then
            If frm.Visible Then willReset = True
       End If
   Next frm
   Do While ctr <> 0
        Unload mhWnd(ctr)
        Set mhWnd(ctr) = Nothing
        ctr = ctr - 1
    Loop
    If willReset Then frmSearch.clearSearchResult
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case 402
                MsgBox Err.Number & ": " & Err.Description
                Err.Clear
                Resume Next
            Case Else
                MsgBox Err.Number & ": " & Err.Description
                Err.Clear
                Resume Next
        End Select
    End If
End Sub

Private Sub OpenWSBroadcast()
Dim reBind As Boolean
On Error GoTo errFound
    reBind = False
    wsBroadcast.Protocol = sckUDPProtocol
    wsBroadcast.Bind GetSetting("LMS", "Communication", "LOCALPORT", "1007"), GetSetting("LMS", "Communication", "LOCALIP", wsBroadcast.LocalIP)
    If reBind Then
        wsBroadcast.Bind "1007", getIP(True)
    End If
    wsBroadcast.RemoteHost = "255.255.255.255"
    'wsBroadcast.RemoteHost = "0.0.0.0"
    SendWSRequest "ONLINE" & "|" & wsBroadcast.LocalHostName & "|SERVER"
    WorkStationName = wsBroadcast.LocalHostName
errFound:
    If Err.Number <> 0 Then
        Me.Enabled = False
        If Err.Number = 10048 Then
            frmSplash.ShowWait "Application Messaging will be disabled." & vbCrLf & "Some functions may not work properly."
        ElseIf Err.Number = 10049 Then
            If Not reBind Then
                reBind = True
                Err.Clear
                Resume Next
            Else
                frmSplash.ShowWait "Cannot find saved address. Application Messaging will be disabled." & vbCrLf & "Some functions may not work properly. Please report this error to MDMPI IMS."
            End If
        Else
            frmSplash.ShowWait Err.Number & ": " & Err.Description
        End If
        Me.Enabled = True
    End If
End Sub

Private Sub CloseWSBroadcast()
    wsBroadcast.RemoteHost = "255.255.255.255"
    wsBroadcast.SendData wsBroadcast.LocalHostName
End Sub

Private Sub wsBroadcast_DataArrival(ByVal bytesTotal As Long)
    Dim IncomingData As String
    wsBroadcast.GetData IncomingData
    ExecRemoteCommand IncomingData
End Sub

Private Sub ExecRemoteCommand(myCommand As String)
Dim tempCommand As String
Dim arrCommand() As String
Dim mSender As String
Dim mReceiver As String
Dim mLocal As String
Dim rstBuffer As adodb.Recordset
Dim tSampleDetails As String
Dim arrSampleDetails() As String
Dim ctr As Integer
Dim tempStr As String
On Error GoTo errFound
mLocal = Format(WorkStationName, ">")
tempCommand = Blowfish.DecryptString(myCommand, myKey, True)
'Debug.Print tempCommand
If InStr(1, tempCommand, "|") > 0 Then
    arrCommand = Split(tempCommand, "|")
    If UBound(arrCommand) >= 2 Then
    mSender = Format(arrCommand(1), ">")
    mReceiver = Format(arrCommand(2), ">")
    If mSender <> mLocal And (mLocal = mReceiver Or mReceiver = "ALL" Or mReceiver = "LOCATION") Then
        Select Case arrCommand(0)
            Case "NEWREQ"
                SaveRequestToSpooler
            Case "NEWREQ2"
                'SaveRequestToSpooler
                If isResultVisible And (InstrumentID = arrCommand(3) Or Val(UserRights) = 4) Then
                    frmSearchResult2.RefreshSearchResult arrCommand(4)
                End If
            Case "ONLINE"
            Case "LOGINCHKIN"
                If UserID = arrCommand(3) And Len(Trim(UserID)) > 0 Then
                    If UBound(arrCommand) >= 4 Then
                        If getUserDisplayName(False) = arrCommand(4) Then mnuLogOff_Click
                    End If
                End If
            Case "LOGINCHKOUT"
                'If Format(WorkStationName, ">") <> Format(arrCommand(1), ">") And UserID = arrCommand(2) Then mnuLogOff_Click
            Case "RFSSRC"
                If arrCommand(2) = "ALL" Then
                    frmSearchResult2.RefreshSearchResult arrCommand(4)
                End If
            Case "RFSSRC2"
                If isResultVisible Then
                    If arrCommand(2) = "LOCATION" Then
                        If arrCommand(4) = WorkStationLocation Then
                            RefreshSearchResultMain arrCommand(5)
                            SaveRequestToSpooler
                        End If
                    ElseIf arrCommand(2) = "ALL" Then
                        RefreshSearchResultMain arrCommand(5)
                    End If
                End If
            Case "MESS"
                If getUserDisplayName(True) = arrCommand(5) And Len(Trim(UserID)) > 0 Then
                    MsgBox arrCommand(6) & vbCrLf & vbCrLf & "MESSAGE FROM " & arrCommand(4), vbOKOnly + vbInformation, "INFORMATION"
                End If
            Case "WSSTATUS"
                If Len(UserID) > 0 Then
                    SendWSRequest "LOGINCHKIN" & "|" & WorkStationName & "|SERVER|" & UserID & "|" & getUserDisplayName
                Else
                    SendWSRequest "ONLINE" & "|" & wsBroadcast.LocalHostName & "|" & mSender & ""
                End If
            Case "NOTIFY"
                lblNotification.Caption = GetNotification
                If Len(lblNotification.Caption) > 0 Then
                    tmrNotification.Enabled = True
                    Notification.Visible = True
                Else
                    tmrNotification.Enabled = False
                    Notification.Visible = False
                End If
                ResizeFirst = True
                MDIForm_Resize
                ResizeFirst = False
            Case "TRNSHISOK"
                mForms.ShowHSendAck tempCommand
            Case Else
        End Select
    End If
    End If
End If
errFound:
    If Err.Number <> 0 Then
        ErrorLog "MdiMain-ExecRemoteCommand" & tempCommand, Err.Number & ": " & Err.Description
        Err.Clear
        Resume Next
    End If
End Sub

Public Sub LoadOtherReports()
Dim mLabel() As String
Dim mSection As String
Dim tempStr As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim rstTemp As adodb.Recordset
Dim rstTemp2 As adodb.Recordset
On Error GoTo errFound
EmptyMenu
ctr = 0
mnuSection(ctr).Caption = "COMMON REPORTS"
mnuSection(ctr).Tag = "COMMON"
mnuSection(ctr).Visible = True
Set rstTemp2 = myConnection.Execute("sp_ReportsCustom_GetBySection '0'")
If rstTemp2.RecordCount > 0 Then
    ctr2 = 0
    rstTemp2.MoveFirst
    Do While Not rstTemp2.EOF
        CreateSubMenu ctr, ctr2, rstTemp2.Fields("Caption").Value & "", rstTemp2.Fields("ID").Value & ""
        ctr2 = ctr2 + 1
        rstTemp2.MoveNext
    Loop
End If
ctr = ctr + 1
Set rstTemp = myConnection.Execute("sp_GetUserSection '" & UserID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        mnuSection(ctr).Caption = rstTemp.Fields("SECTIONNAME").Value & ""
        mnuSection(ctr).Tag = rstTemp.Fields("SECTIONNAME").Value & ""
        mnuSection(ctr).Visible = True
        Set rstTemp2 = myConnection.Execute("sp_ReportsCustom_GetBySection '" & rstTemp.Fields("SECTIONID").Value & "'")
        If rstTemp2.RecordCount > 0 Then
            ctr2 = 0
            rstTemp2.MoveFirst
            Do While Not rstTemp2.EOF
                CreateSubMenu ctr, ctr2, rstTemp2.Fields("Caption").Value & "", rstTemp2.Fields("ID").Value & ""
                ctr2 = ctr2 + 1
                rstTemp2.MoveNext
            Loop
        End If
        
'        Load mnuCustomReport(ctr + 1)
'        mnuCustomReport(ctr + 1).Caption = "    My Report"
'        mnuCustomReport(ctr + 1).Tag = "    My Report"
        
        ctr = ctr + 1
        rstTemp.MoveNext
    Loop
Else
    mnuSection(ctr).Caption = "No Reports Defined..."
End If


'mnuOtherRpt(0).Visible = False
'mnuCustomReport(0).Visible = False
'tempstr = HostSA.showOtherReports(UserID, WorkStationID, "2", , , UserRights)
'If Len(tempstr) > 0 Then
'    mLabel = Split(tempstr, "|")
'    mSection = ""
'    For ctr = 0 To UBound(mLabel)
'        Load mnuOtherRpt(ctr + 1)
'        mnuOtherRpt(ctr + 1).Caption = Mid(mLabel(ctr), InStr(1, mLabel(ctr), "-") + 1)
'        mnuOtherRpt(ctr + 1).Tag = Mid(mLabel(ctr), 1, InStr(1, mLabel(ctr), "-") - 1)
'    Next ctr
'    mnuOtherRpt(0).Visible = False
'End If
errFound:
End Sub

Private Sub CreateSubMenu(mSectionIndex As Integer, mSubIndex As Integer, mCaption As String, mReportID As String)
Select Case mSectionIndex
    Case 0
        If mSubIndex = 0 Then
            mnuReports0(0).Caption = mCaption
            mnuReports0(0).Tag = mReportID
            mnuReports0(0).Visible = True
        Else
            Load mnuReports0(mSubIndex)
            mnuReports0(mSubIndex).Caption = mCaption
            mnuReports0(mSubIndex).Tag = mReportID
            mnuReports0(mSubIndex).Visible = True
        End If
    Case 1
        If mSubIndex = 0 Then
            mnuReports1(0).Caption = mCaption
            mnuReports1(0).Tag = mReportID
            mnuReports1(0).Visible = True
        Else
            Load mnuReports1(mSubIndex)
            mnuReports1(mSubIndex).Caption = mCaption
            mnuReports1(mSubIndex).Tag = mReportID
            mnuReports1(mSubIndex).Visible = True
        End If
    Case 2
        If mSubIndex = 0 Then
            mnuReports2(0).Caption = mCaption
            mnuReports2(0).Tag = mReportID
            mnuReports2(0).Visible = True
        Else
            Load mnuReports2(mSubIndex)
            mnuReports2(mSubIndex).Caption = mCaption
            mnuReports2(mSubIndex).Tag = mReportID
            mnuReports2(mSubIndex).Visible = True
        End If
    Case 3
        If mSubIndex = 0 Then
            mnuReports3(0).Caption = mCaption
            mnuReports3(0).Tag = mReportID
            mnuReports3(0).Visible = True
        Else
            Load mnuReports3(mSubIndex)
            mnuReports3(mSubIndex).Caption = mCaption
            mnuReports3(mSubIndex).Tag = mReportID
            mnuReports3(mSubIndex).Visible = True
        End If
    Case 4
        If mSubIndex = 0 Then
            mnuReports4(0).Caption = mCaption
            mnuReports4(0).Tag = mReportID
            mnuReports4(0).Visible = True
        Else
            Load mnuReports4(mSubIndex)
            mnuReports4(mSubIndex).Caption = mCaption
            mnuReports4(mSubIndex).Tag = mReportID
            mnuReports4(mSubIndex).Visible = True
        End If
    Case 5
        If mSubIndex = 0 Then
            mnuReports5(0).Caption = mCaption
            mnuReports5(0).Tag = mReportID
            mnuReports5(0).Visible = True
        Else
            Load mnuReports5(mSubIndex)
            mnuReports5(mSubIndex).Caption = mCaption
            mnuReports5(mSubIndex).Tag = mReportID
            mnuReports5(mSubIndex).Visible = True
        End If
    Case 6
        If mSubIndex = 0 Then
            mnuReports6(0).Caption = mCaption
            mnuReports6(0).Tag = mReportID
            mnuReports6(0).Visible = True
        Else
            Load mnuReports6(mSubIndex)
            mnuReports6(mSubIndex).Caption = mCaption
            mnuReports6(mSubIndex).Tag = mReportID
            mnuReports6(mSubIndex).Visible = True
        End If
    Case 7
        If mSubIndex = 0 Then
            mnuReports7(0).Caption = mCaption
            mnuReports7(0).Tag = mReportID
            mnuReports7(0).Visible = True
        Else
            Load mnuReports7(mSubIndex)
            mnuReports7(mSubIndex).Caption = mCaption
            mnuReports7(mSubIndex).Tag = mReportID
            mnuReports7(mSubIndex).Visible = True
        End If
    Case 8
        If mSubIndex = 0 Then
            mnuReports8(0).Caption = mCaption
            mnuReports8(0).Tag = mReportID
            mnuReports8(0).Visible = True
        Else
            Load mnuReports8(mSubIndex)
            mnuReports8(mSubIndex).Caption = mCaption
            mnuReports8(mSubIndex).Tag = mReportID
            mnuReports8(mSubIndex).Visible = True
        End If
    Case 9
        If mSubIndex = 0 Then
            mnuReports9(0).Caption = mCaption
            mnuReports9(0).Tag = mReportID
            mnuReports9(0).Visible = True
        Else
            Load mnuReports9(mSubIndex)
            mnuReports9(mSubIndex).Caption = mCaption
            mnuReports9(mSubIndex).Tag = mReportID
            mnuReports9(mSubIndex).Visible = True
        End If
    Case 10
        If mSubIndex = 0 Then
            mnuReports10(0).Caption = mCaption
            mnuReports10(0).Tag = mReportID
            mnuReports10(0).Visible = True
        Else
            Load mnuReports10(mSubIndex)
            mnuReports10(mSubIndex).Caption = mCaption
            mnuReports10(mSubIndex).Tag = mReportID
            mnuReports10(mSubIndex).Visible = True
        End If
    Case 11
        If mSubIndex = 0 Then
            mnuReports11(0).Caption = mCaption
            mnuReports11(0).Tag = mReportID
            mnuReports11(0).Visible = True
        Else
            Load mnuReports11(mSubIndex)
            mnuReports11(mSubIndex).Caption = mCaption
            mnuReports11(mSubIndex).Tag = mReportID
            mnuReports11(mSubIndex).Visible = True
        End If
    Case 12
        If mSubIndex = 0 Then
            mnuReports12(0).Caption = mCaption
            mnuReports12(0).Tag = mReportID
            mnuReports12(0).Visible = True
        Else
            Load mnuReports12(mSubIndex)
            mnuReports12(mSubIndex).Caption = mCaption
            mnuReports12(mSubIndex).Tag = mReportID
            mnuReports12(mSubIndex).Visible = True
        End If
    Case 13
        If mSubIndex = 0 Then
            mnuReports13(0).Caption = mCaption
            mnuReports13(0).Tag = mReportID
            mnuReports13(0).Visible = True
        Else
            Load mnuReports13(mSubIndex)
            mnuReports13(mSubIndex).Caption = mCaption
            mnuReports13(mSubIndex).Tag = mReportID
            mnuReports13(mSubIndex).Visible = True
        End If
    Case 14
        If mSubIndex = 0 Then
            mnuReports14(0).Caption = mCaption
            mnuReports14(0).Tag = mReportID
            mnuReports14(0).Visible = True
        Else
            Load mnuReports14(mSubIndex)
            mnuReports14(mSubIndex).Caption = mCaption
            mnuReports14(mSubIndex).Tag = mReportID
            mnuReports14(mSubIndex).Visible = True
        End If
    Case 15
        If mSubIndex = 0 Then
            mnuReports15(0).Caption = mCaption
            mnuReports15(0).Tag = mReportID
            mnuReports15(0).Visible = True
        Else
            Load mnuReports15(mSubIndex)
            mnuReports15(mSubIndex).Caption = mCaption
            mnuReports15(mSubIndex).Tag = mReportID
            mnuReports15(mSubIndex).Visible = True
        End If
    Case 16
        If mSubIndex = 0 Then
            mnuReports16(0).Caption = mCaption
            mnuReports16(0).Tag = mReportID
            mnuReports16(0).Visible = True
        Else
            Load mnuReports16(mSubIndex)
            mnuReports16(mSubIndex).Caption = mCaption
            mnuReports16(mSubIndex).Tag = mReportID
            mnuReports16(mSubIndex).Visible = True
        End If
    Case 17
        If mSubIndex = 0 Then
            mnuReports17(0).Caption = mCaption
            mnuReports17(0).Tag = mReportID
            mnuReports17(0).Visible = True
        Else
            Load mnuReports17(mSubIndex)
            mnuReports17(mSubIndex).Caption = mCaption
            mnuReports17(mSubIndex).Tag = mReportID
            mnuReports17(mSubIndex).Visible = True
        End If
    Case 18
        If mSubIndex = 0 Then
            mnuReports18(0).Caption = mCaption
            mnuReports18(0).Tag = mReportID
            mnuReports18(0).Visible = True
        Else
            Load mnuReports18(mSubIndex)
            mnuReports18(mSubIndex).Caption = mCaption
            mnuReports18(mSubIndex).Tag = mReportID
            mnuReports18(mSubIndex).Visible = True
        End If
    Case 19
        If mSubIndex = 0 Then
            mnuReports19(0).Caption = mCaption
            mnuReports19(0).Tag = mReportID
            mnuReports19(0).Visible = True
        Else
            Load mnuReports19(mSubIndex)
            mnuReports19(mSubIndex).Caption = mCaption
            mnuReports19(mSubIndex).Tag = mReportID
            mnuReports19(mSubIndex).Visible = True
        End If
End Select
End Sub

Private Sub EmptyMenu()
    Dim I As Integer
    For I = 0 To 19
        If I <> 0 Then mnuSection(I).Visible = False
    Next I
    For I = 1 To mnuReports0.Count - 1
        Unload mnuReports0(I)
    Next I
    For I = 1 To mnuReports1.Count - 1
        Unload mnuReports1(I)
    Next I
    For I = 1 To mnuReports2.Count - 1
        Unload mnuReports2(I)
    Next I
    For I = 1 To mnuReports3.Count - 1
        Unload mnuReports3(I)
    Next I
    For I = 1 To mnuReports4.Count - 1
        Unload mnuReports4(I)
    Next I
    For I = 1 To mnuReports5.Count - 1
        Unload mnuReports5(I)
    Next I
    For I = 1 To mnuReports6.Count - 1
        Unload mnuReports6(I)
    Next I
    For I = 1 To mnuReports7.Count - 1
        Unload mnuReports7(I)
    Next I
    For I = 1 To mnuReports8.Count - 1
        Unload mnuReports8(I)
    Next I
    For I = 1 To mnuReports9.Count - 1
        Unload mnuReports9(I)
    Next I
    For I = 1 To mnuReports10.Count - 1
        Unload mnuReports10(I)
    Next I
    For I = 1 To mnuReports11.Count - 1
        Unload mnuReports11(I)
    Next I
    For I = 1 To mnuReports12.Count - 1
        Unload mnuReports12(I)
    Next I
    For I = 1 To mnuReports13.Count - 1
        Unload mnuReports13(I)
    Next I
    For I = 1 To mnuReports14.Count - 1
        Unload mnuReports14(I)
    Next I
    For I = 1 To mnuReports15.Count - 1
        Unload mnuReports15(I)
    Next I
    For I = 1 To mnuReports16.Count - 1
        Unload mnuReports16(I)
    Next I
    For I = 1 To mnuReports17.Count - 1
        Unload mnuReports17(I)
    Next I
    For I = 1 To mnuReports18.Count - 1
        Unload mnuReports18(I)
    Next I
    For I = 1 To mnuReports19.Count - 1
        Unload mnuReports19(I)
    Next I
End Sub

Private Sub SetInstrumentMode()
    ShowTaskbar False
    mdiMain.tbrMain.Buttons("Search").Visible = False
    mdiMain.tbrMain.Buttons(3).Visible = False
    mnuCheckIn.Enabled = False
    mnuCheckout.Enabled = False
    If frmSearch.Visible Then Unload frmSearch
    InactiveTimer1.Enabled = False
    Me.Caption = Me.Caption & "- [INSTRUMENT MODE]"
    mnuReports.Visible = False
    mnuUser.Visible = False
    mnuSearch.Visible = False
    mnuRequest.Visible = False
    mnuSep01.Visible = False
    mnuSep02.Visible = False
    mnuCheckIn.Visible = False
    Me.Width = Screen.Width
    Me.Height = Screen.Height
    Me.Left = 1
    Me.Top = 1
End Sub

Private Sub ErrorLog(SourceModule As String, ErrMsg As String)
    Dim mComLogFile As Object
    Dim TempLogFile As String
    If Len(Trim(Dir(App.Path & "\ErrorLog", vbDirectory))) = 0 Then
        If Len(Trim(Dir(App.Title & "\ErrorLog", vbDirectory))) = 0 Then
            fsoFiles.Createfolder (App.Path & "\ErrorLog")
        End If
    End If
    TempLogFile = Format(Now, "YYYYmmddHHmmss") & " [" & SourceModule & "]-" & ErrMsg & vbCrLf
    Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\ErrorLog\" & Format(Now, "YYYYmmdd") & ".txt", 8, True)
    mComLogFile.Write TempLogFile
    mComLogFile.Close
End Sub

Private Sub QDisplay(Optional mTrans As Integer = 0)
Select Case mTrans
    Case 0
        SetQDisplay 1, 1, 0, 1, 1, 0, 0, 0, 0, 0, 0
        lblOnQueueNum.Caption = "NONE"
        lblNumber.Caption = "----"
End Select
End Sub

Public Sub SetQDisplay(ParamArray mParameters())
If UBound(mParameters) >= 0 Then cmdCall.Visible = mParameters(0)
If UBound(mParameters) >= 1 Then cmdServe.Visible = mParameters(1)
If UBound(mParameters) >= 2 Then cmdOK.Visible = mParameters(2)
If UBound(mParameters) >= 2 Then cmdCheckin.Visible = mParameters(2)
If UBound(mParameters) >= 3 Then cmdSkip.Visible = mParameters(3)
If UBound(mParameters) >= 4 Then lblNumber.Visible = mParameters(4)
If UBound(mParameters) >= 4 Then lblNextQueue.Visible = mParameters(4)
If UBound(mParameters) >= 5 Then lblNowServing.Visible = mParameters(5)
If UBound(mParameters) >= 6 Then lblServingTime.Visible = mParameters(6)
If UBound(mParameters) >= 7 Then cmdCall.Enabled = mParameters(7)
If UBound(mParameters) >= 8 Then cmdServe.Enabled = mParameters(8)
If UBound(mParameters) >= 9 Then cmdSkip.Enabled = mParameters(9)
If UBound(mParameters) >= 10 Then cmdCancel.Visible = mParameters(10)
End Sub

Private Sub cmdCall_Click()
lblNumber.Caption = QLab.CallNumber(True)
SendWSRequest "QLAB|" & WorkStationName & "|ALL|CALL|" & lblNumber.Caption & "-" & QLab.QueueWindow
tmrServingElapse_Timer
lblTempTime.Caption = Now
tmrCall.Enabled = True
tmrCall_Timer
BlinkNumber Timer
End Sub

Private Sub BlinkNumber(mTimer As Long)
Dim Count As Long
Count = 0
Do While Count <= 4
    DoEvents
    If isDBconnected = False Then Exit Sub
    If (CLng(Timer) - CLng(mTimer)) Mod 2 = 1 Then
        DoEvents
        lblNumber.ForeColor = &H80000005
    Else
        DoEvents
        lblNumber.ForeColor = &H800000
    End If
    Count = CLng(Timer) - CLng(mTimer)
Loop
lblNumber.ForeColor = &H800000
End Sub
Private Sub cmdServe_Click()
    tmrCall.Enabled = False
    lblServingTime.Caption = "00:00:00"
    QLab.ServeNumber lblNumber.Caption, QLab.QueueType
    tmrServingElapse_Timer
    SetServe
    If Val(GetSetting("LMS", "QLab", "NoTat", "0")) = 1 Then
        cmdOK_Click
    End If
End Sub

Public Sub SetServe()
Dim cForms As New ClassForms
Dim tempServingNum As String
    tempServingNum = QLab.GetQueueServe
    SetQDisplay 0, 0, 1, 0, 0, 1, 1, 0, 0, 0, 1
    lblNowServing.Caption = "NOW SERVING " & tempServingNum
    lblTempTime.Caption = QLab.GetServeDate(tempServingNum)
    If Len(Trim(QLab.GetQueueRequestID(tempServingNum))) > 0 Then
        cmdCheckin.Enabled = True
        If cForms.ShowSpecimenReqCheckin(QLab.GetQueueRequestID(tempServingNum)) = "Done" Then
            If cmdOK.Visible Then cmdOK_Click
        End If
    Else
        cmdCheckin.Enabled = False
    End If
End Sub

Private Sub cmdOK_Click()
    SendWSRequest "QLAB|" & WorkStationName & "|ALL|CALL|" & lblNumber.Caption & "-clear"
    QLab.ServeNumberDone lblNowServing.Caption, "", Mid(getUserDisplayName, 1, 150)
    SetQDisplay 1, 1, 0, 1, 1, 0, 0, 1, 1, 1, 0
    lblServingTime.Caption = "00:00:00"
    tmrServingElapse_Timer
End Sub

Private Sub cmdStart_Click()
Dim mStr As String
Dim Process As String
On Error GoTo errFound
Me.MousePointer = 11
Process = "Getting AppName"
lblName.Caption = QLab.AppName & " [" & "Connecting..." & "]"
If cmdStart.Caption = "4" Then
    Process = "Starting Queue"
    mStr = QLab.StartQueue
    If mStr = "OK" Then
        Process = "Start OK"
        cmdStart.Caption = "<"
        Process = "Start Getting AppName"
        lblName.Caption = QLab.AppName & " [" & "Started" & "]"
        tmrElapse.Enabled = True
        tmrServingElapse.Enabled = True
        tmrServingElapse_Timer
        lblSet.Caption = "You are serving " & QLab.QueueTypeDesc & " at Window " & QLab.QueueWindow
        cmdStart.ToolTipText = "Stop"
        mnuQlab.Visible = True
    Else
        Process = "Stop Getting AppName"
        lblName.Caption = QLab.AppName & " [" & "Stopped" & "]"
        tmrServingElapse.Enabled = False
        tmrElapse.Enabled = False
        lblSet.Caption = ""
        cmdStart.ToolTipText = "Start"
        mnuQlab.Visible = False
    End If
Else
    cmdStart.Caption = "4"
    lblOnQueueNum.Caption = "NONE"
    lblNumber.Caption = "----"
    Process = "Stopping"
    QLab.StopQueue
    lblName.Caption = QLab.AppName & " [" & "Stopped" & "]"
    tmrServingElapse.Enabled = False
    tmrElapse.Enabled = False
    lblSet.Caption = ""
    cmdStart.ToolTipText = "Start"
    mnuQlab.Visible = False
End If
Me.MousePointer = 0
errFound:
    If Err.Number > 0 Then
        MsgBox Process & vbCrLf & Err.Number & ":" & Err.Description
    End If
End Sub

Public Sub InitializeQLab()
    mnuQlab.Visible = False
    If Val(GetSetting("LMS", "QLab", "EnablePlugin", "0")) = 1 And Len(GetSetting("LMS", "QLab", "PlugIN", "")) Then
        fraQueueing.Visible = Val(GetSetting("LMS", "QLab", "EnablePlugin", "0"))
        If fraQueueing.Visible Then QDisplay 0
        Set QLab = CreateObject(Replace(Format(GetSetting("LMS", "QLab", "PlugIN", ""), ">"), ".DLL", ".ClassDef"))
        lblName.Caption = QLab.AppName & " [Stopped]"
        shpQueue.FillColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
        lblName.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        lblSet.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        lblOnQueue.BackColor = GetSetting("LMS", "FormColors", "Accent", &H6B4B01)
        lblOnQueue.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        lblOnQueueNum.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
        shapeQueue.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    End If
End Sub

Public Sub InitializeInventory(mShow As Boolean)
Dim invConStr As String
Dim invDB As String
If mShow Then
    mnuSupplies.Visible = True
    invDB = FindSetting("LMS", "LabInventory", "InventoryTable", "LABINVENTORY")
    If Val(Blowfish.DecryptString(GetSetting("LMS", "MSSQL", "SSPI", Blowfish.EncryptString("0", myKey, True)), myKey, True)) = 1 Then
        invConStr = "Provider=sqloledb;Server=" & DBServer & ";Database=" & invDB & ";Integrated Security=SSPI;;"
    Else
        invConStr = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & invDB & ";User Id=" & DBUserName & ";Password=" & DBPassword
    End If
    Set HostInventory = CreateObject("HostInventory.ClassForms")
    HostInventory.SetConnString = invConStr
Else
    mnuSupplies.Visible = False
End If
End Sub

Private Sub cmdInfo_Click()
    tmrServingElapse.Enabled = False
    QLab.AppInfo
    tmrServingElapse.Enabled = True
    lblOnQueueNum_Change
    tmrServingElapse_Timer
    If lblOnQueueNum.Caption <> "NONE" Then
        lblSet.Caption = "You are serving " & QLab.QueueTypeDesc & " at Window " & QLab.QueueWindow
    End If
End Sub

Private Sub lblOnQueueNum_Change()
lblNumber.Caption = QLab.CallNumber(False)
If lblOnQueueNum.Caption = "NONE" Or lblOnQueueNum.Caption = "0" Then
    SetQDisplay 1, 1, 0, 1, 1, 0, 0, 0, 0, 0, 0
    lblNextQueue.Caption = "NEXT: ----"
    lblTempTime.Caption = ""
Else
    If lblNumber.Caption = "----" Then
        SetQDisplay 1, 1, 0, 1, 1, 0, 0, 1, 0, 0, 0
    Else
        SetQDisplay 1, 1, 0, 1, 1, 0, 0, 1, 1, 1, 0
        lblTempTime.Caption = Now
        tmrCall.Enabled = True
        tmrCall_Timer
        If QLab.GetQueueServe <> "----" Then
            tmrCall.Enabled = False
            lblNumber.Caption = QLab.GetQueueServe
            SetServe
        End If
    End If
End If
End Sub

Private Sub tmrServingElapse_Timer()
    lblOnQueueNum.Caption = QLab.GetOnQueue
    lblNextQueue.Caption = "NEXT: " & QLab.GetQueueDisplay(True)
    If lblOnQueueNum.Caption = "NONE" Then
        cmdStart.Caption = "4"
        lblOnQueueNum.Caption = "NONE"
        lblNumber.Caption = "----"
        lblName.Caption = QLab.AppName & " [" & "Stopped" & "]"
        tmrServingElapse.Enabled = False
        lblSet.Caption = ""
        cmdStart.ToolTipText = "Start"
        lblNextQueue.Caption = "NEXT: ----"
    End If
End Sub

Private Sub lblNumber_Change()
If lblNumber.Caption <> "----" Then
    SetQDisplay 1, 1, 0, 1, 1, 0, 0, 1, 1, 1, 0
End If
End Sub

Private Sub cmdSkip_Click()
    Dim dateStart As Date
    SendWSRequest "QLAB|" & WorkStationName & "|ALL|CALL|" & lblNumber.Caption & "-clear"
    QLab.SkipNumber lblNumber.Caption
    tmrServingElapse_Timer
    tmrCall.Enabled = False
    If cmdCall.Enabled Then
        dateStart = Now
        Do While DateDiff("s", dateStart, Now) <= 1
            'wait 3 sec.
        Loop
        cmdCall_Click
    End If
End Sub

Private Sub tmrElapse_Timer()
If lblServingTime.Visible Then
    lblServingTime.Caption = TimerElapse(Format(lblTempTime, "HH:mm:ss"), QLab.GetCurrentDateTime)
    If Len(lblServingTime.Caption) >= 8 Then
        If Val(Mid(lblServingTime.Caption, 4, 2)) >= 0 And Val(Mid(lblServingTime.Caption, 7, 2)) > 10 Then
            cmdCancel.Enabled = False
        Else
            cmdCancel.Enabled = True
        End If
    End If
End If
End Sub

Private Function TimerElapse(timeBase As String, timeCurrent As String) As String
Dim timeH As String, timeM As String, timeS As String
Dim mTimeBase As String
On Error Resume Next
mTimeBase = Format(Month(Now) & "/" & Day(Now) & "/" & Year(Now) & " " & Left(timeBase, 8), "dd-MMM-YY HH:mm:ss")
timeH = DateDiff("h", mTimeBase, Format(timeCurrent, "dd-MMM-YY HH:mm:ss"))
timeM = DateDiff("n", mTimeBase, Format(timeCurrent, "dd-MMM-YY HH:mm:ss"))
timeS = DateDiff("s", mTimeBase, Format(timeCurrent, "dd-MMM-YY HH:mm:ss"))
TimerElapse = SetElapseTime(timeH, timeM, timeS)
End Function

Private Sub ProcessNotification()
    lblNotification.Caption = GetNotification
    If Len(lblNotification.Caption) > 0 Then
        tmrNotification.Enabled = True
        Notification.Visible = True
    Else
        tmrNotification.Enabled = False
        Notification.Visible = False
    End If
    ResizeFirst = True
    MDIForm_Resize
    ResizeFirst = False
End Sub

Public Sub SetDBLogger()
If GetSetting("LMS", "Settings", "DBLogger", "OFF") = "ON" And UserRights = "1" Then
    sbrStatus.Panels(8).Text = "DBLOG Started..."
    Set ConnTest.myConnection = myConnection
ElseIf GetSetting("LMS", "Settings", "DBLogger", "OFF") = "OFF" Then
    sbrStatus.Panels(8).Text = ""
    Set ConnTest.myConnection = Nothing
ElseIf GetSetting("LMS", "Settings", "DBLogger", "OFF") = "ON" And UserRights <> "1" Then
    If Len(Trim(Dir(App.Path & "\DBLogger.txt"))) > 0 Then
        Kill App.Path & "\DBLogger.txt"
    End If
    SaveSetting "LMS", "Settings", "DBLogger", "OFF"
Else
    sbrStatus.Panels(8).Text = ""
    Set ConnTest.myConnection = Nothing
End If
End Sub
