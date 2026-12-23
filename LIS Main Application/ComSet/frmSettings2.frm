VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form frmSettings2 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "LMS Communication Settings"
   ClientHeight    =   6420
   ClientLeft      =   6120
   ClientTop       =   3165
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   8400
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      Height          =   3015
      Index           =   4
      Left            =   60
      TabIndex        =   36
      Top             =   60
      Width           =   8295
      Begin MSCommLib.MSComm mscTest 
         Left            =   7620
         Top             =   1620
         _ExtentX        =   1005
         _ExtentY        =   1005
         _Version        =   393216
         DTREnable       =   -1  'True
      End
      Begin VB.Frame fraBody 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   855
         Index           =   5
         Left            =   1920
         TabIndex        =   62
         Top             =   1980
         Width           =   1395
         Begin VB.OptionButton optClient 
            Height          =   285
            Left            =   60
            TabIndex        =   64
            Top             =   480
            Width           =   195
         End
         Begin VB.OptionButton optServer 
            Height          =   285
            Left            =   60
            TabIndex        =   63
            Top             =   150
            Width           =   195
         End
         Begin VB.Label lblText 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Client"
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   28
            Left            =   300
            TabIndex        =   79
            Top             =   510
            Width           =   390
         End
         Begin VB.Label lblText 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Server"
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   27
            Left            =   300
            TabIndex        =   78
            Top             =   180
            Width           =   495
         End
      End
      Begin VB.TextBox txtInstName 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6420
         TabIndex        =   73
         Top             =   240
         Width           =   1605
      End
      Begin VB.Frame fraBody 
         BackColor       =   &H006B4B01&
         Height          =   855
         Index           =   6
         Left            =   3360
         TabIndex        =   65
         Top             =   1980
         Width           =   4755
         Begin VB.ComboBox cboIpServer 
            Height          =   330
            Left            =   1080
            TabIndex        =   85
            Top             =   120
            Width           =   3525
         End
         Begin VB.TextBox txtClientIP 
            Height          =   315
            Left            =   1080
            TabIndex        =   84
            Top             =   120
            Width           =   3525
         End
         Begin VB.TextBox txtPort 
            Height          =   315
            Left            =   1080
            TabIndex        =   83
            Top             =   480
            Width           =   3525
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Port"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   630
            TabIndex        =   82
            Top             =   540
            Width           =   285
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IP Address"
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   150
            TabIndex        =   81
            Top             =   150
            Width           =   795
         End
      End
      Begin VB.TextBox txtFileReaderInt 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1920
         TabIndex        =   61
         Top             =   2550
         Width           =   915
      End
      Begin VB.CommandButton cmdFileReader 
         Caption         =   "..."
         Height          =   315
         Left            =   6030
         TabIndex        =   59
         Top             =   2100
         Width           =   345
      End
      Begin VB.TextBox txtFileReaderExt 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   7140
         TabIndex        =   57
         Top             =   2100
         Width           =   885
      End
      Begin VB.ComboBox cboTransMode 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   55
         Top             =   2100
         Width           =   1635
      End
      Begin VB.TextBox txtUploadExt 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   7140
         TabIndex        =   54
         Top             =   1290
         Width           =   885
      End
      Begin VB.CommandButton cmdBrowseUpload 
         Caption         =   "..."
         Height          =   315
         Left            =   6030
         TabIndex        =   52
         Top             =   1290
         Width           =   345
      End
      Begin VB.CommandButton cmdSettings 
         Caption         =   "@"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   8.25
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7680
         TabIndex        =   49
         Top             =   630
         Width           =   315
      End
      Begin VB.CheckBox chkLog 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   3720
         TabIndex        =   48
         Top             =   1620
         Width           =   195
      End
      Begin VB.CheckBox chkDebug 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   5520
         TabIndex        =   47
         Top             =   1620
         Width           =   195
      End
      Begin VB.TextBox txtHostID 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4170
         TabIndex        =   46
         Top             =   240
         Width           =   1125
      End
      Begin VB.TextBox txtReqSpoolerPath 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1950
         Locked          =   -1  'True
         TabIndex        =   44
         Text            =   "\"
         Top             =   1290
         Width           =   4065
      End
      Begin VB.CheckBox chkFullHandShake 
         Height          =   345
         Left            =   1950
         TabIndex        =   43
         Top             =   1620
         Width           =   195
      End
      Begin VB.ComboBox cboControl 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   1980
         Style           =   2  'Dropdown List
         TabIndex        =   42
         Top             =   240
         Width           =   1305
      End
      Begin VB.CheckBox chkEnabled 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   1920
         TabIndex        =   40
         Top             =   2160
         Width           =   195
      End
      Begin VB.CommandButton cmdInstrument 
         Caption         =   "..."
         Height          =   315
         Left            =   7350
         TabIndex        =   39
         Top             =   630
         Width           =   315
      End
      Begin VB.TextBox txtInstrument 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1950
         Locked          =   -1  'True
         TabIndex        =   38
         Top             =   630
         Width           =   5385
      End
      Begin VB.TextBox txtFileReaderPath 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1950
         Locked          =   -1  'True
         TabIndex        =   58
         Text            =   "\"
         Top             =   2100
         Width           =   4065
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Enable Port"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   26
         Left            =   2190
         TabIndex        =   74
         Top             =   2160
         Width           =   810
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Inst. Desc:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   25
         Left            =   5400
         TabIndex        =   72
         Top             =   270
         Width           =   945
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Debug Mode"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   21
         Left            =   5730
         TabIndex        =   68
         Top             =   1680
         Width           =   900
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Log Communication"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   20
         Left            =   3930
         TabIndex        =   67
         Top             =   1680
         Width           =   1395
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Full Handshake"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   19
         Left            =   2160
         TabIndex        =   66
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Read Interval (sec.):"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   18
         Left            =   360
         TabIndex        =   60
         Top             =   2580
         Width           =   1470
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "File Ext.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   17
         Left            =   6450
         TabIndex        =   56
         Top             =   2160
         Width           =   600
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "File Ext.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   16
         Left            =   6450
         TabIndex        =   53
         Top             =   1350
         Width           =   600
      End
      Begin VB.Label lblPluginVersion 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument Version"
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
         Left            =   1950
         TabIndex        =   51
         Top             =   1020
         Width           =   1635
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Request Spooler:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   15
         Left            =   570
         TabIndex        =   50
         Top             =   1350
         Width           =   1245
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Host ID:"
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
         Index           =   14
         Left            =   3420
         TabIndex        =   45
         Top             =   270
         Width           =   720
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Communication Control:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   13
         Left            =   150
         TabIndex        =   41
         Top             =   270
         Width           =   1680
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument Plugins:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   12
         Left            =   480
         TabIndex        =   37
         Top             =   660
         Width           =   1350
      End
   End
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      ForeColor       =   &H0000FFFF&
      Height          =   3255
      Index           =   0
      Left            =   60
      TabIndex        =   8
      Top             =   2580
      Width           =   4155
      Begin VB.ComboBox cboComport 
         Height          =   330
         ItemData        =   "frmSettings2.frx":0000
         Left            =   1710
         List            =   "frmSettings2.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   270
         Width           =   2175
      End
      Begin VB.ComboBox cboBaudRate 
         Height          =   330
         ItemData        =   "frmSettings2.frx":0004
         Left            =   1710
         List            =   "frmSettings2.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   630
         Width           =   2175
      End
      Begin VB.ComboBox cboParity 
         Height          =   330
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   990
         Width           =   2175
      End
      Begin VB.ComboBox cboDatabits 
         Height          =   330
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1350
         Width           =   2175
      End
      Begin VB.ComboBox cboStopBits 
         Height          =   330
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1710
         Width           =   2175
      End
      Begin VB.ComboBox cboHandShake 
         Height          =   330
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   2070
         Width           =   2175
      End
      Begin VB.Label lblGeneral 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "General"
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
         Left            =   120
         TabIndex        =   75
         Top             =   0
         Width           =   765
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Communication Port:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   180
         TabIndex        =   20
         Top             =   330
         Width           =   1455
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Baud Rate:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   810
         TabIndex        =   19
         Top             =   690
         Width           =   795
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Parity:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   1140
         TabIndex        =   18
         Top             =   1080
         Width           =   450
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data Bits:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   900
         TabIndex        =   17
         Top             =   1440
         Width           =   690
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Stop Bits:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   4
         Left            =   900
         TabIndex        =   16
         Top             =   1830
         Width           =   690
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Handshaking:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   5
         Left            =   600
         TabIndex        =   15
         Top             =   2160
         Width           =   975
      End
   End
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      Height          =   645
      Index           =   1
      Left            =   60
      TabIndex        =   33
      Top             =   5760
      Width           =   8295
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   315
         Left            =   6960
         TabIndex        =   35
         Top             =   210
         Width           =   1245
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Height          =   315
         Left            =   5640
         TabIndex        =   34
         Top             =   210
         Width           =   1245
      End
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   10200
      TabIndex        =   0
      Top             =   2550
      Width           =   4155
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Communication Settings 2"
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
         TabIndex        =   1
         Top             =   150
         Width           =   2505
      End
   End
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      ForeColor       =   &H0000FFFF&
      Height          =   1635
      Index           =   2
      Left            =   4230
      TabIndex        =   21
      Top             =   2580
      Width           =   4125
      Begin VB.CheckBox chkValues 
         Appearance      =   0  'Flat
         BackColor       =   &H006B4B01&
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   1110
         TabIndex        =   27
         Top             =   1350
         Width           =   195
      End
      Begin VB.TextBox txtInbufferSize 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         TabIndex        =   26
         Top             =   300
         Width           =   705
      End
      Begin VB.TextBox txtRtresHold 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         TabIndex        =   25
         Top             =   630
         Width           =   705
      End
      Begin VB.TextBox txtInputLen 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1110
         TabIndex        =   24
         Top             =   960
         Width           =   705
      End
      Begin VB.TextBox txtOutBufferSize 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   3180
         TabIndex        =   23
         Top             =   300
         Width           =   705
      End
      Begin VB.TextBox txtStresHold 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   3180
         TabIndex        =   22
         Top             =   630
         Width           =   705
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "EOFEnable"
         ForeColor       =   &H00000000&
         Height          =   210
         Index           =   29
         Left            =   1350
         TabIndex        =   80
         Top             =   1350
         Width           =   780
      End
      Begin VB.Label lblBuffers 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "Buffers"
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
         Left            =   90
         TabIndex        =   76
         Top             =   0
         Width           =   660
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "InBufferSize:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   6
         Left            =   120
         TabIndex        =   32
         Top             =   330
         Width           =   945
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OutBufferSize:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   7
         Left            =   2040
         TabIndex        =   31
         Top             =   330
         Width           =   1080
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RTreshold:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   8
         Left            =   270
         TabIndex        =   30
         Top             =   690
         Width           =   780
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "STreshold:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   9
         Left            =   2340
         TabIndex        =   29
         Top             =   690
         Width           =   780
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "InputLen:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   10
         Left            =   360
         TabIndex        =   28
         Top             =   990
         Width           =   660
      End
   End
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      ForeColor       =   &H0000FFFF&
      Height          =   1605
      Index           =   3
      Left            =   4230
      TabIndex        =   2
      Top             =   4230
      Width           =   4125
      Begin VB.CheckBox chkValues 
         Appearance      =   0  'Flat
         BackColor       =   &H006B4B01&
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   300
         TabIndex        =   6
         Top             =   540
         Width           =   195
      End
      Begin VB.CheckBox chkValues 
         Appearance      =   0  'Flat
         BackColor       =   &H006B4B01&
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   300
         TabIndex        =   5
         Top             =   840
         Width           =   195
      End
      Begin VB.CheckBox chkValues 
         Appearance      =   0  'Flat
         BackColor       =   &H006B4B01&
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   300
         TabIndex        =   4
         Top             =   1140
         Width           =   195
      End
      Begin VB.TextBox txtParityReplace 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1380
         TabIndex        =   3
         Top             =   210
         Width           =   705
      End
      Begin VB.Label lblHardware 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "Hardware"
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
         Left            =   90
         TabIndex        =   77
         Top             =   30
         Width           =   930
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DTREnable"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   24
         Left            =   510
         TabIndex        =   71
         Top             =   1140
         Width           =   780
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RTSEnable"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   23
         Left            =   510
         TabIndex        =   70
         Top             =   840
         Width           =   780
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NullDiscard"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   22
         Left            =   510
         TabIndex        =   69
         Top             =   540
         Width           =   810
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ParityReplace:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   11
         Left            =   300
         TabIndex        =   7
         Top             =   270
         Width           =   1035
      End
   End
End
Attribute VB_Name = "frmSettings2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mySettings As New ComSettings
Private mDef As Object

Private Sub cboControl_Change()
AssignValues
End Sub

Private Sub cboControl_Click()
AssignValues
End Sub

Private Sub cboTransMode_Change()
    cboTransMode_Click
End Sub

Private Sub cboTransMode_Click()
Dim tempStr As String
Dim arrTemp() As String
Dim ctr As Integer
Select Case cboTransMode.Text
    Case "DISABLED"
        chkEnabled.Visible = False
        txtFileReaderPath.Visible = False
        txtFileReaderExt.Visible = False
        lblText(17).Visible = False
        cmdFileReader.Visible = False
        lblText(18).Visible = False
        txtFileReaderInt.Visible = False
        fraBody(0).Visible = False
        fraBody(2).Visible = False
        fraBody(3).Visible = False
        fraBody(1).Top = 2580
        Me.Height = 3660
        fraBody(5).Visible = False
        fraBody(6).Visible = False
        fraBody(4).Height = 2535
        lblText(26).Visible = chkEnabled.Visible
    Case "SERIAL"
        chkEnabled.Visible = True
        txtFileReaderPath.Visible = False
        txtFileReaderExt.Visible = False
        lblText(17).Visible = False
        cmdFileReader.Visible = False
        lblText(18).Visible = False
        txtFileReaderInt.Visible = False
        fraBody(0).Visible = True
        fraBody(2).Visible = True
        fraBody(3).Visible = True
        fraBody(1).Top = 5760
        Me.Height = 6855
        fraBody(5).Visible = False
        fraBody(6).Visible = False
        fraBody(4).Height = 2535
        lblText(26).Visible = chkEnabled.Visible
    Case "FILE READER"
        chkEnabled.Visible = False
        txtFileReaderPath.Visible = True
        txtFileReaderExt.Visible = True
        lblText(17).Visible = True
        cmdFileReader.Visible = True
        lblText(18).Visible = True
        txtFileReaderInt.Visible = True
        fraBody(0).Visible = False
        fraBody(2).Visible = False
        fraBody(3).Visible = False
        fraBody(1).Top = 3060
        Me.Height = 4140
        fraBody(5).Visible = False
        fraBody(6).Visible = False
        fraBody(4).Height = 3015
        lblText(26).Visible = chkEnabled.Visible
    Case "TCP/IP"
        chkEnabled.Visible = False
        txtFileReaderPath.Visible = False
        txtFileReaderExt.Visible = False
        lblText(17).Visible = False
        cmdFileReader.Visible = False
        lblText(18).Visible = False
        txtFileReaderInt.Visible = False
        fraBody(0).Visible = False
        fraBody(2).Visible = False
        fraBody(3).Visible = False
        fraBody(1).Top = 3060
        Me.Height = 4140
        fraBody(5).Visible = True
        fraBody(6).Visible = True
        fraBody(4).Height = 3015
        lblText(26).Visible = chkEnabled.Visible
        tempStr = getIP
        arrTemp = Split(tempStr, vbCrLf)
        With cboIpServer
            .Clear
            For ctr = 0 To UBound(arrTemp)
                .AddItem arrTemp(ctr)
            Next ctr
        End With
        If GetSetting("ComSet", cboControl.Text, "TCPIPMODE", "SERVER") = "SERVER" Then
            optServer.Value = True
        Else
            optClient.Value = True
        End If
End Select
End Sub


Private Sub cmdBrowseUpload_Click()
Dim tempStr As String
tempStr = BrowseForFolder(Me.hwnd, "Browse for Request Upload Folder")
If Len(Trim(tempStr)) = 0 Then
    If Len(Trim(txtReqSpoolerPath.Text)) > 0 Then
        tempStr = txtReqSpoolerPath.Text
    Else
        tempStr = ""
    End If
Else
    tempStr = tempStr & "\"
End If
txtReqSpoolerPath.Text = tempStr
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub fillcbo()
Dim i As Integer
With cboComport
Select Case getVersion
    Case "WIN32", "Failed"
        For i = 1 To 16
            .AddItem "COM" & i
        Next
    Case "NT"
        For i = 1 To 16
            If COMAvailable2(i) Then
                .AddItem "COM" & i
            End If
        Next
End Select
If .ListCount = 0 Then
    For i = 1 To 16
        .AddItem "COM" & i
    Next
End If
End With
With cboBaudRate
    .AddItem "110"
    .AddItem "300"
    .AddItem "1200"
    .AddItem "2400"
    .AddItem "4800"
    .AddItem "9600"
    .AddItem "19200"
    .AddItem "38400"
    .AddItem "57600"
    .AddItem "115200"
    .AddItem "230400"
    .AddItem "460800"
    .AddItem "921600"
End With
With cboParity
    .AddItem "ODD"
    .AddItem "EVEN"
    .AddItem "NONE"
End With
With cboDatabits
    .AddItem "5"
    .AddItem "6"
    .AddItem "7"
    .AddItem "8"
End With
With cboStopBits
    .AddItem "1"
    .AddItem "1.5"
    .AddItem "2"
End With
With cboHandShake
    .AddItem "0-ComNone"
    .AddItem "1-ComXonXoff"
    .AddItem "2-ComRTS"
End With
With cboControl
    .AddItem "Control 1"
    .AddItem "Control 2"
    .AddItem "Control 3"
    .AddItem "Control 4"
    .ListIndex = 0
End With
With cboTransMode
    .AddItem "DISABLED"
    .AddItem "SERIAL"
    .AddItem "FILE READER"
    .AddItem "TCP/IP"
    .ListIndex = 0
End With
End Sub

Private Sub cmdFileReader_Click()
Dim tempStr As String
tempStr = BrowseForFolder(Me.hwnd, "Browse for Results Folder")
If Len(Trim(tempStr)) = 0 Then
    If Len(Trim(txtFileReaderPath.Text)) > 0 Then
        tempStr = txtFileReaderPath.Text
    Else
        tempStr = ""
    End If
Else
    tempStr = tempStr & "\"
End If
txtFileReaderPath.Text = tempStr
End Sub

Private Sub cmdInstrument_Click()
frmSelectPlugins.Show 1
txtInstrument.Text = returnValue
End Sub

Private Sub cmdSave_Click()
    SaveValues
    MsgBox "Values has been successfully saved!", vbOKOnly, "Communication Settings"
End Sub

Private Sub cmdSettings_Click()
Dim tDef As Object
On Error GoTo errNum
    Set tDef = CreateObject(Replace(Format(txtInstrument.Text, ">"), ".DLL", ".MessageDef"))
    tDef.showSettings
    txtInstrument_Change
errNum:
If Err.Number = 438 Then
    MsgBox "Not Supported", vbOKOnly + vbInformation, txtInstrument.Text
End If
End Sub

Private Sub Form_Activate()
    lblText(26).Visible = chkEnabled.Visible
End Sub

Private Sub Form_Load()
setFormColors Me
    chkDebug.BackColor = fraBody(0).BackColor
    chkDebug.ForeColor = lblText(0).ForeColor
    chkLog.BackColor = fraBody(0).BackColor
    chkLog.ForeColor = lblText(1).ForeColor
    chkFullHandShake.BackColor = fraBody(0).BackColor
    chkFullHandShake.ForeColor = lblText(0).ForeColor
    lblPluginVersion.ForeColor = lblText(0).ForeColor
    chkDebug.ForeColor = lblText(0).ForeColor
    chkLog.ForeColor = lblText(0).ForeColor
    chkFullHandShake.ForeColor = lblText(0).ForeColor
    optServer.BackColor = fraBody(0).BackColor
    optClient.BackColor = fraBody(0).BackColor
    optServer.ForeColor = fraBody(0).ForeColor
    optClient.ForeColor = fraBody(0).ForeColor
    lblGeneral.ForeColor = fraBody(0).ForeColor
    lblGeneral.BackColor = fraBody(0).BackColor
    lblBuffers.ForeColor = fraBody(0).ForeColor
    lblBuffers.BackColor = fraBody(0).BackColor
    lblHardware.ForeColor = fraBody(0).ForeColor
    lblHardware.BackColor = fraBody(0).BackColor
    fillcbo
    AssignValues
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    If .ListCount > 0 Then
        For ctr = 0 To .ListCount - 1
            .ListIndex = ctr
            If .Text = texttofind Then
                findCboIndex = .ListIndex
                Exit Function
            End If
        Next ctr
    Else
        findCboIndex = -1
    End If
End With
End Function

Private Sub AssignValues()
    cboComport.ListIndex = findCboIndex(cboComport, GetSetting("ComSet", cboControl.Text, "ComPort", "COM1"))
    cboBaudRate.ListIndex = findCboIndex(cboBaudRate, GetSetting("ComSet", cboControl.Text, "BaudRate", "9600"))
    cboParity.ListIndex = findCboIndex(cboParity, GetSetting("ComSet", cboControl.Text, "Parity", "NONE"))
    cboDatabits.ListIndex = findCboIndex(cboDatabits, GetSetting("ComSet", cboControl.Text, "DataBits", "8"))
    cboStopBits.ListIndex = findCboIndex(cboStopBits, GetSetting("ComSet", cboControl.Text, "StopBits", "1"))
    cboHandShake.ListIndex = findCboIndex(cboHandShake, GetSetting("ComSet", cboControl.Text, "HandShake", "0-ComNone"))
    txtInbufferSize.Text = GetSetting("ComSet", cboControl.Text, "InbufferSize", "1024")
    txtOutBufferSize.Text = GetSetting("ComSet", cboControl.Text, "OutbufferSize", "512")
    txtRtresHold.Text = GetSetting("ComSet", cboControl.Text, "RTresHold", "1")
    txtStresHold.Text = GetSetting("ComSet", cboControl.Text, "STresHold", "1")
    txtInputLen.Text = GetSetting("ComSet", cboControl.Text, "InputLen", "1")
    txtParityReplace.Text = GetSetting("ComSet", cboControl.Text, "ParityReplace", "?")
    chkValues(0).Value = Val(GetSetting("ComSet", cboControl.Text, "EOFEnable", "0"))
    chkValues(1).Value = Val(GetSetting("ComSet", cboControl.Text, "NullDiscard", "1"))
    chkValues(2).Value = Val(GetSetting("ComSet", cboControl.Text, "RTSEnable", "1"))
    chkValues(3).Value = Val(GetSetting("ComSet", cboControl.Text, "DTREnable", "1"))
    chkEnabled.Value = Val(GetSetting("ComSet", cboControl.Text, "Enabled", "0"))
    txtInstrument.Text = GetSetting("ComSet", cboControl.Text, "Plug-Ins", "")
    chkFullHandShake.Value = Val(GetSetting("ComSet", cboControl.Text, "FullHandshake", "0"))
    txtReqSpoolerPath.Text = GetSetting("ComSet", cboControl.Text, "ReqSpoolerPath", App.Path & "\REQSPOOLER\")
    txtHostID.Text = GetSetting("ComSet", cboControl.Text, "HostID", "")
    chkDebug.Value = Val(GetSetting("ComSet", "Settings", "DebugMode", "0"))
    chkLog.Value = Val(GetSetting("ComSet", "Settings", "LogTrans", "0"))
    
    txtUploadExt.Text = GetSetting("ComSet", cboControl.Text, "ReqSpoolerExt", ".txt")
    txtFileReaderPath.Text = GetSetting("ComSet", cboControl.Text, "FileReaderPath", ".\")
    txtFileReaderExt.Text = GetSetting("ComSet", cboControl.Text, "FileReaderExt", ".txt")
    cboTransMode.ListIndex = findCboIndex(cboTransMode, GetSetting("ComSet", cboControl.Text, "TransMode", "DISABLED"))
    txtFileReaderInt.Text = GetSetting("ComSet", cboControl.Text, "FileReaderInt", "30")
    txtInstName.Text = GetSetting("ComSet", cboControl.Text, "InstrumentName", "")
    If GetSetting("ComSet", cboControl.Text, "TCPIPMODE", "SERVER") = "SERVER" Then
        optServer.Value = True
    Else
        optClient.Value = True
    End If
    cboIpServer.Text = GetSetting("ComSet", cboControl.Text, "TCPSERVERIP", "127.0.0.1")
    txtClientIP.Text = GetSetting("ComSet", cboControl.Text, "TCPCLIENTIP", "0.0.0.0")
    txtPort.Text = GetSetting("ComSet", cboControl.Text, "TCPPORT", "1008")
End Sub

Private Sub SaveValues()
    SaveSetting "ComSet", cboControl.Text, "ComPort", cboComport.Text
    SaveSetting "ComSet", cboControl.Text, "BaudRate", cboBaudRate.Text
    SaveSetting "ComSet", cboControl.Text, "Parity", cboParity.Text
    SaveSetting "ComSet", cboControl.Text, "DataBits", cboDatabits.Text
    SaveSetting "ComSet", cboControl.Text, "StopBits", cboStopBits.Text
    SaveSetting "ComSet", cboControl.Text, "HandShake", cboHandShake.Text
    SaveSetting "ComSet", cboControl.Text, "InbufferSize", txtInbufferSize.Text
    SaveSetting "ComSet", cboControl.Text, "OutbufferSize", txtOutBufferSize.Text
    SaveSetting "ComSet", cboControl.Text, "RTresHold", txtRtresHold.Text
    SaveSetting "ComSet", cboControl.Text, "STresHold", txtStresHold.Text
    SaveSetting "ComSet", cboControl.Text, "InputLen", txtInputLen.Text
    SaveSetting "ComSet", cboControl.Text, "ParityReplace", txtParityReplace
    SaveSetting "ComSet", cboControl.Text, "EOFEnable", chkValues(0).Value
    SaveSetting "ComSet", cboControl.Text, "NullDiscard", chkValues(1).Value
    SaveSetting "ComSet", cboControl.Text, "RTSEnable", chkValues(2).Value
    SaveSetting "ComSet", cboControl.Text, "DTREnable", chkValues(3).Value
    SaveSetting "ComSet", cboControl.Text, "Enabled", chkEnabled.Value
    SaveSetting "ComSet", cboControl.Text, "Plug-Ins", txtInstrument.Text
    SaveSetting "ComSet", cboControl.Text, "FullHandshake", chkFullHandShake.Value
    If Right(txtReqSpoolerPath.Text, 1) = "\" Then
        SaveSetting "ComSet", cboControl.Text, "ReqSpoolerPath", txtReqSpoolerPath.Text
    Else
        If Len(Trim(txtReqSpoolerPath.Text)) > 0 Then SaveSetting "ComSet", cboControl.Text, "ReqSpoolerPath", txtReqSpoolerPath.Text & "\" Else SaveSetting "ComSet", cboControl.Text, "ReqSpoolerPath", txtReqSpoolerPath.Text
    End If
    SaveSetting "ComSet", cboControl.Text, "ReqSpoolerExt", txtUploadExt.Text
    SaveSetting "ComSet", cboControl.Text, "FileReaderPath", txtFileReaderPath.Text
    SaveSetting "ComSet", cboControl.Text, "FileReaderExt", txtFileReaderExt.Text
    SaveSetting "ComSet", cboControl.Text, "TransMode", cboTransMode.Text
    SaveSetting "ComSet", cboControl.Text, "FileReaderInt", Val(txtFileReaderInt.Text)
    
    SaveSetting "ComSet", cboControl.Text, "HostID", txtHostID.Text
    SaveSetting "ComSet", "Settings", "DebugMode", chkDebug.Value
    SaveSetting "ComSet", "Settings", "LogTrans", chkLog.Value
    
    If Len(Trim(txtInstName.Text)) = 0 Then
        SaveSetting "ComSet", cboControl.Text, "InstrumentName", txtHostID.Text
    Else
        SaveSetting "ComSet", cboControl.Text, "InstrumentName", txtInstName.Text
    End If
    
    If optServer.Value = True Then SaveSetting "ComSet", cboControl.Text, "TCPIPMODE", "SERVER"
    If optClient.Value = True Then SaveSetting "ComSet", cboControl.Text, "TCPIPMODE", "CLIENT"
    
    SaveSetting "ComSet", cboControl.Text, "TCPSERVERIP", cboIpServer.Text
    SaveSetting "ComSet", cboControl.Text, "TCPCLIENTIP", txtClientIP.Text
    SaveSetting "ComSet", cboControl.Text, "TCPPORT", txtPort.Text
        
End Sub

Private Sub lblText_DblClick(Index As Integer)
Dim i As Integer
With cboComport
    .Clear
    For i = 1 To 4
        .AddItem "COM" & i
    Next
End With
End Sub

Private Sub lblText_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Index = 12 Then lblText(12).ToolTipText = App.Path & "\Plugins"
End Sub

Private Sub optClient_Click()
    txtClientIP.Visible = True
    cboIpServer.Visible = False
End Sub

Private Sub optServer_Click()
    txtClientIP.Visible = False
    cboIpServer.Visible = True
End Sub

Private Sub txtFileReaderPath_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete Then txtFileReaderPath.Text = ""
End Sub

Private Sub txtInstName_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtInstrument_Change()
On Error GoTo errFound
    If Len(Trim(txtInstrument.Text)) > 0 Then
        Set mDef = CreateObject(Replace(Format(txtInstrument.Text, ">"), ".DLL", "") & ".MessageDef")
        lblPluginVersion.Caption = "VERSION:" & mDef.Version & "   /   INST.ID: " & mDef.InstrumentID & "   /   FORMAT: " & mDef.MessageFormat
    Else
        lblPluginVersion.Caption = "NO INSTRUMENT PLUGINS SELECTED."
    End If
errFound:
If Err.Number <> 0 Then
    If Err.Number = 429 Then
        MsgBox "Instrument Plugin not registered properly.", vbOKOnly + vbInformation, txtInstrument.Text
    Else
        MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbInformation, txtInstrument.Text
    End If
    txtInstrument.Text = ""
    lblPluginVersion.Caption = ""
End If
End Sub

Private Sub txtInstrument_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete Then
    txtInstrument.Text = ""
    lblPluginVersion.Caption = ""
End If
End Sub

Private Sub txtReqSpoolerPath_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete Then txtReqSpoolerPath.Text = ""
End Sub

Private Function COMAvailable2(COMNum As Integer) As Boolean
On Error GoTo errFound
With mscTest
    .CommPort = COMNum
    If .PortOpen Then
        COMAvailable2 = False
    Else
        COMAvailable2 = True
        .PortOpen = True
        .PortOpen = False
    End If
End With
errFound:
    If Err.Number <> 0 Then
        COMAvailable2 = False
    End If
End Function

