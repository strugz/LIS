VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "Comdlg32.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Program Settings"
   ClientHeight    =   5295
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7500
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5295
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame5 
      Appearance      =   0  'Flat
      Caption         =   "Result Editing Method"
      ForeColor       =   &H80000008&
      Height          =   1005
      Left            =   450
      TabIndex        =   95
      Top             =   5520
      Width           =   2985
      Begin VB.OptionButton optMethodA 
         Appearance      =   0  'Flat
         Caption         =   "Method A (Version 2.0.22)"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   240
         TabIndex        =   97
         Top             =   300
         Width           =   2565
      End
      Begin VB.OptionButton optMethodB 
         Appearance      =   0  'Flat
         Caption         =   "Method B (Newer Version)"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   240
         TabIndex        =   96
         Top             =   630
         Width           =   2565
      End
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   9600
      TabIndex        =   21
      Top             =   3690
      Width           =   2685
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Program Settings"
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
         TabIndex        =   22
         Top             =   150
         Width           =   1695
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   5265
      Index           =   0
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   7515
      Begin VB.CommandButton cmdWSSettings 
         Caption         =   "Workstation Settings"
         Height          =   435
         Left            =   90
         TabIndex        =   173
         Top             =   4710
         Width           =   1965
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save Settings"
         Height          =   435
         Left            =   4380
         TabIndex        =   19
         Top             =   4710
         Width           =   1425
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   435
         Left            =   5850
         TabIndex        =   20
         Top             =   4710
         Width           =   1545
      End
      Begin TabDlg.SSTab sstSettings 
         Height          =   4455
         Left            =   90
         TabIndex        =   24
         Top             =   210
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   7858
         _Version        =   393216
         Style           =   1
         Tabs            =   7
         TabsPerRow      =   8
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "General"
         TabPicture(0)   =   "frmSettings2.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "txtDetails"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label10"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label26"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Label34"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Label44"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Frame6"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "txtDiffCountTotal"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Frame2"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "txtProfileID"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Frame4"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "cmdSetPlugins"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtClass"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "txtDiffFormat"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "Check33"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "cboPaperID"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "Check34"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).ControlCount=   17
         TabCaption(1)   =   "iPlugins"
         TabPicture(1)   =   "frmSettings2.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame8"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "Frame12"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "Frame13"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "DT Plugins"
         TabPicture(2)   =   "frmSettings2.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame3"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "VS Plugins"
         TabPicture(3)   =   "frmSettings2.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Label27"
         Tab(3).Control(1)=   "Label28"
         Tab(3).Control(2)=   "Frame7"
         Tab(3).Control(3)=   "chkExport"
         Tab(3).Control(4)=   "txtLocation"
         Tab(3).Control(5)=   "cboExport"
         Tab(3).Control(6)=   "cdgExportLocation"
         Tab(3).Control(7)=   "cmdBrowse"
         Tab(3).ControlCount=   8
         TabCaption(4)   =   "Form Colors"
         TabPicture(4)   =   "frmSettings2.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Frame10"
         Tab(4).Control(1)=   "Frame1"
         Tab(4).Control(2)=   "Frame9"
         Tab(4).Control(3)=   "cdgColor"
         Tab(4).ControlCount=   4
         TabCaption(5)   =   "Others"
         TabPicture(5)   =   "frmSettings2.frx":008C
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "Label32"
         Tab(5).Control(1)=   "Label33"
         Tab(5).Control(2)=   "txtMessage"
         Tab(5).Control(3)=   "txtSamples"
         Tab(5).Control(4)=   "chkWarning"
         Tab(5).Control(5)=   "cmdSetting"
         Tab(5).Control(6)=   "Frame11"
         Tab(5).ControlCount=   7
         TabCaption(6)   =   "Q-Lab"
         TabPicture(6)   =   "frmSettings2.frx":00A8
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "Label41"
         Tab(6).Control(1)=   "Label42"
         Tab(6).Control(2)=   "Label43"
         Tab(6).Control(3)=   "msfgDetails"
         Tab(6).Control(4)=   "chkQlab"
         Tab(6).Control(5)=   "File3"
         Tab(6).Control(6)=   "cmdQlabSet"
         Tab(6).Control(7)=   "txtQLComments"
         Tab(6).Control(8)=   "txtQLCompany"
         Tab(6).Control(9)=   "txtQLVersion"
         Tab(6).Control(10)=   "cboQlabCommands"
         Tab(6).Control(11)=   "cboCols"
         Tab(6).Control(12)=   "chkNoTat"
         Tab(6).ControlCount=   13
         Begin VB.Frame Frame13 
            Caption         =   "Other Plugins"
            Height          =   3945
            Left            =   -72330
            TabIndex        =   166
            Top             =   390
            Width           =   4485
            Begin VB.TextBox txtInventoryTable 
               Enabled         =   0   'False
               Height          =   330
               Left            =   1380
               TabIndex        =   168
               Top             =   690
               Width           =   3015
            End
            Begin VB.CheckBox chkEnableInventory 
               Caption         =   "Enable Inventory (Global)"
               Height          =   345
               Left            =   180
               TabIndex        =   167
               Top             =   330
               Width           =   4215
            End
            Begin VB.Label Label47 
               AutoSize        =   -1  'True
               Caption         =   "Inventory Table"
               Height          =   210
               Left            =   210
               TabIndex        =   169
               Top             =   720
               Width           =   1110
            End
         End
         Begin VB.Frame Frame12 
            Caption         =   "Instrument Plugins Tools"
            Height          =   3945
            Left            =   -74940
            TabIndex        =   163
            Top             =   390
            Width           =   2565
            Begin VB.CheckBox chkProcessAtServer 
               Caption         =   "Remote Data Process"
               Height          =   285
               Left            =   90
               TabIndex        =   174
               Top             =   3570
               Width           =   2235
            End
            Begin VB.CommandButton cmdTestPlugin 
               Caption         =   "Test Plugins"
               Height          =   315
               Left            =   60
               TabIndex        =   165
               Top             =   630
               Width           =   2445
            End
            Begin VB.CommandButton cmdUpdateInstTable 
               Caption         =   "Update Instrument Table"
               Height          =   330
               Left            =   60
               TabIndex        =   164
               Top             =   300
               Width           =   2445
            End
         End
         Begin VB.CheckBox chkNoTat 
            Caption         =   "Disable Time Monitoring"
            Height          =   285
            Left            =   -74910
            TabIndex        =   160
            Top             =   1980
            Width           =   3945
         End
         Begin VB.CheckBox Check34 
            Appearance      =   0  'Flat
            Caption         =   "Use Default Result Report Paper Size"
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   120
            TabIndex        =   154
            Top             =   4080
            Width           =   3465
         End
         Begin VB.ComboBox cboPaperID 
            Height          =   330
            Left            =   2490
            Style           =   2  'Dropdown List
            TabIndex        =   153
            Top             =   3750
            Width           =   945
         End
         Begin VB.CheckBox Check33 
            Appearance      =   0  'Flat
            Caption         =   "Autoprint Barcode On Specimen Check-In"
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   120
            TabIndex        =   145
            Top             =   3480
            Width           =   3465
         End
         Begin VB.ComboBox cboCols 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   -71370
            Style           =   2  'Dropdown List
            TabIndex        =   144
            Top             =   2820
            Visible         =   0   'False
            Width           =   1785
         End
         Begin VB.ComboBox cboQlabCommands 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   -73590
            TabIndex        =   143
            Top             =   2730
            Visible         =   0   'False
            Width           =   1785
         End
         Begin VB.TextBox txtQLVersion 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -71280
            Locked          =   -1  'True
            TabIndex        =   138
            Top             =   1440
            Width           =   2085
         End
         Begin VB.TextBox txtQLCompany 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -71280
            Locked          =   -1  'True
            TabIndex        =   137
            Top             =   720
            Width           =   3435
         End
         Begin VB.TextBox txtQLComments 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -71280
            Locked          =   -1  'True
            TabIndex        =   136
            Top             =   1080
            Width           =   3435
         End
         Begin VB.CommandButton cmdQlabSet 
            Caption         =   "QLab Settings"
            Height          =   345
            Left            =   -69180
            TabIndex        =   135
            Top             =   1440
            Width           =   1335
         End
         Begin VB.FileListBox File3 
            Appearance      =   0  'Flat
            Height          =   1080
            Left            =   -74910
            Pattern         =   "QLAB_*.dll"
            TabIndex        =   134
            Top             =   630
            Width           =   2385
         End
         Begin VB.CheckBox chkQlab 
            Caption         =   "Enable QLab"
            Height          =   285
            Left            =   -74910
            TabIndex        =   133
            Top             =   360
            Width           =   1785
         End
         Begin VB.TextBox txtDiffFormat 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1470
            TabIndex        =   1
            Top             =   1110
            Width           =   735
         End
         Begin VB.Frame Frame11 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2085
            Left            =   -71850
            TabIndex        =   108
            Top             =   2310
            Width           =   3945
            Begin VB.CheckBox chkSRanimation 
               Appearance      =   0  'Flat
               Caption         =   "Disable Search Result Animation"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   120
               TabIndex        =   161
               Top             =   1320
               Width           =   3555
            End
            Begin VB.CommandButton cmdTaskMAn 
               Caption         =   "Task Manager"
               Height          =   345
               Left            =   1200
               TabIndex        =   114
               Top             =   1680
               Width           =   1305
            End
            Begin VB.CheckBox chkTaskM 
               Appearance      =   0  'Flat
               Caption         =   "Disable Task Manager"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   120
               TabIndex        =   113
               Top             =   780
               Width           =   2355
            End
            Begin VB.CheckBox Check1 
               Appearance      =   0  'Flat
               Caption         =   "Disable Folder Options"
               Enabled         =   0   'False
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   120
               TabIndex        =   112
               Top             =   1050
               Width           =   2445
            End
            Begin VB.CheckBox chkUsbStor 
               Appearance      =   0  'Flat
               Caption         =   "Disable USB Mass Storage"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   120
               TabIndex        =   111
               Top             =   510
               Width           =   2355
            End
            Begin VB.CommandButton cmdRegistry 
               Caption         =   " Registry Editor"
               Height          =   345
               Left            =   2550
               TabIndex        =   110
               Top             =   1680
               Width           =   1305
            End
            Begin VB.CheckBox chkRegistry 
               Appearance      =   0  'Flat
               Caption         =   "Disable Registry"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   120
               TabIndex        =   109
               Top             =   240
               Width           =   1755
            End
         End
         Begin VB.CommandButton cmdSetting 
            Caption         =   "External Request Database Settings"
            Height          =   465
            Left            =   -74850
            TabIndex        =   107
            Top             =   3750
            Width           =   2805
         End
         Begin VB.CheckBox chkWarning 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Show Warning"
            ForeColor       =   &H80000008&
            Height          =   225
            Left            =   -74880
            TabIndex        =   104
            Top             =   750
            Width           =   1545
         End
         Begin VB.TextBox txtSamples 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -73560
            TabIndex        =   102
            Top             =   2400
            Width           =   555
         End
         Begin VB.CommandButton cmdBrowse 
            Caption         =   "..."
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
            Left            =   -69480
            TabIndex        =   87
            Top             =   720
            Width           =   285
         End
         Begin MSComDlg.CommonDialog cdgExportLocation 
            Left            =   -68310
            Top             =   960
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
         End
         Begin VB.ComboBox cboExport 
            Height          =   330
            ItemData        =   "frmSettings2.frx":00C4
            Left            =   -74130
            List            =   "frmSettings2.frx":00C6
            Style           =   2  'Dropdown List
            TabIndex        =   86
            Top             =   1080
            Width           =   4665
         End
         Begin VB.TextBox txtLocation 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -74130
            TabIndex        =   83
            Top             =   720
            Width           =   4635
         End
         Begin VB.CheckBox chkExport 
            Appearance      =   0  'Flat
            Caption         =   "Export"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   -74880
            TabIndex        =   82
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox txtClass 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1470
            TabIndex        =   3
            Top             =   1770
            Width           =   735
         End
         Begin MSComDlg.CommonDialog cdgColor 
            Left            =   -74940
            Top             =   4050
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
         End
         Begin VB.Frame Frame9 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   4005
            Left            =   -71280
            TabIndex        =   76
            Top             =   360
            Width           =   3465
            Begin VB.PictureBox picUnapproved 
               Appearance      =   0  'Flat
               BackColor       =   &H000080FF&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   156
               Top             =   2970
               Width           =   2265
               Begin VB.Label lblUnapproved 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Left            =   900
                  TabIndex        =   157
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.PictureBox picReady 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0FFC0&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   127
               Top             =   2520
               Width           =   2265
               Begin VB.Label lblReady 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Left            =   900
                  TabIndex        =   151
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.PictureBox picCancelled 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0C0C0&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   125
               Top             =   2070
               Width           =   2265
               Begin VB.Label lblCancelled 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Left            =   900
                  TabIndex        =   150
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.PictureBox picOngoing 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFC0&
               FillColor       =   &H0080FFFF&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   124
               Top             =   720
               Width           =   2265
               Begin VB.Label lblOngoing 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   375
                  Left            =   900
                  TabIndex        =   147
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.PictureBox picCheckedIn 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFC0FF&
               FillColor       =   &H0080FFFF&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   123
               Top             =   270
               Width           =   2265
               Begin VB.Label lblCheckedIn 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Left            =   900
                  TabIndex        =   146
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.PictureBox picPrinted 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0E0FF&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   78
               Top             =   1620
               Width           =   2265
               Begin VB.Label lblPrinted 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Left            =   900
                  TabIndex        =   149
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.PictureBox picSaved 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0FFFF&
               FillColor       =   &H0080FFFF&
               ForeColor       =   &H80000008&
               Height          =   435
               Left            =   1140
               ScaleHeight     =   405
               ScaleWidth      =   2235
               TabIndex        =   77
               Top             =   1170
               Width           =   2265
               Begin VB.Label lblSaved 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Left            =   900
                  TabIndex        =   148
                  Top             =   0
                  Width           =   1305
               End
            End
            Begin VB.Label Label45 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Unapproved"
               Height          =   210
               Left            =   180
               TabIndex        =   155
               Top             =   3060
               Width           =   885
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Ready"
               Height          =   210
               Left            =   540
               TabIndex        =   126
               Top             =   2580
               Width           =   465
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cancelled"
               Height          =   210
               Left            =   360
               TabIndex        =   122
               Top             =   2160
               Width           =   705
            End
            Begin VB.Label Label37 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "On Goin"
               Height          =   210
               Left            =   360
               TabIndex        =   121
               Top             =   810
               Width           =   585
            End
            Begin VB.Label Label36 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Checked In"
               Height          =   210
               Left            =   240
               TabIndex        =   120
               Top             =   390
               Width           =   795
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Printed Result"
               Height          =   210
               Left            =   90
               TabIndex        =   80
               Top             =   1710
               Width           =   990
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Saved Result"
               Height          =   210
               Left            =   120
               TabIndex        =   79
               Top             =   1260
               Width           =   960
            End
         End
         Begin VB.Frame Frame1 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   4005
            Left            =   -74970
            TabIndex        =   65
            Top             =   360
            Width           =   3645
            Begin VB.PictureBox picHighlight 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0E0FF&
               ForeColor       =   &H80000008&
               Height          =   375
               Left            =   1170
               ScaleHeight     =   345
               ScaleWidth      =   2325
               TabIndex        =   171
               Top             =   2460
               Width           =   2355
               Begin VB.Label lblHighlight 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Text Color"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00800000&
                  Height          =   315
                  Left            =   900
                  TabIndex        =   172
                  Top             =   0
                  Width           =   1425
               End
            End
            Begin VB.PictureBox picAccent 
               Appearance      =   0  'Flat
               BackColor       =   &H006B4B01&
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   1170
               ScaleHeight     =   315
               ScaleWidth      =   2325
               TabIndex        =   159
               Top             =   2100
               Width           =   2355
            End
            Begin VB.CheckBox chkLargeIcon 
               Caption         =   "Use Large Icons on Search Result "
               Height          =   210
               Left            =   240
               TabIndex        =   132
               Top             =   3690
               Visible         =   0   'False
               Width           =   3255
            End
            Begin VB.CheckBox chkImageBG 
               Caption         =   "Use Background Image"
               Height          =   210
               Left            =   240
               TabIndex        =   130
               Top             =   3420
               Width           =   2505
            End
            Begin VB.PictureBox picTitleBar 
               Appearance      =   0  'Flat
               BackColor       =   &H00A66B2B&
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   1170
               ScaleHeight     =   315
               ScaleWidth      =   2325
               TabIndex        =   70
               Top             =   1380
               Width           =   2355
            End
            Begin VB.PictureBox picTitleText 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   1170
               ScaleHeight     =   315
               ScaleWidth      =   2325
               TabIndex        =   69
               Top             =   1740
               Width           =   2355
            End
            Begin VB.PictureBox picBodyText 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   1170
               ScaleHeight     =   315
               ScaleWidth      =   2325
               TabIndex        =   68
               Top             =   1020
               Width           =   2355
            End
            Begin VB.PictureBox picBodyFrame 
               Appearance      =   0  'Flat
               BackColor       =   &H006B4B01&
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   1170
               ScaleHeight     =   315
               ScaleWidth      =   2325
               TabIndex        =   67
               Top             =   660
               Width           =   2355
            End
            Begin VB.ComboBox cboScheme 
               Height          =   330
               Left            =   1170
               Style           =   2  'Dropdown List
               TabIndex        =   66
               Top             =   210
               Width           =   2325
            End
            Begin VB.Label Label48 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Highlight"
               Height          =   210
               Left            =   480
               TabIndex        =   170
               Top             =   2550
               Width           =   600
            End
            Begin VB.Label Label46 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Accent"
               Height          =   210
               Left            =   540
               TabIndex        =   158
               Top             =   2160
               Width           =   525
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Title Bar"
               Height          =   210
               Left            =   480
               TabIndex        =   75
               Top             =   1440
               Width           =   585
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Title Bar Text"
               Height          =   210
               Left            =   150
               TabIndex        =   74
               Top             =   1800
               Width           =   945
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Body Text"
               Height          =   210
               Left            =   360
               TabIndex        =   73
               Top             =   1050
               Width           =   735
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Body Frame"
               Height          =   210
               Left            =   240
               TabIndex        =   72
               Top             =   720
               Width           =   870
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Color Scheme"
               Height          =   210
               Left            =   90
               TabIndex        =   71
               Top             =   270
               Width           =   1005
            End
         End
         Begin VB.Frame Frame8 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   3345
            Left            =   -74970
            TabIndex        =   44
            Top             =   3570
            Visible         =   0   'False
            Width           =   7095
            Begin VB.CommandButton cmdPluginSettings 
               Caption         =   "Plugin Settings"
               Height          =   345
               Left            =   4830
               TabIndex        =   131
               Top             =   2760
               Width           =   1875
            End
            Begin VB.TextBox txtDtlSection 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   128
               Top             =   2400
               Width           =   3435
            End
            Begin VB.FileListBox fileList 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   2760
               Left            =   120
               Pattern         =   "HOST_*.dll"
               TabIndex        =   51
               Top             =   450
               Width           =   1785
            End
            Begin VB.CheckBox chkPlugin 
               Appearance      =   0  'Flat
               Caption         =   "Enable Plugin"
               ForeColor       =   &H80000008&
               Height          =   255
               Left            =   90
               TabIndex        =   50
               Top             =   180
               Width           =   1785
            End
            Begin VB.TextBox txtInstrumentID 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   49
               Top             =   600
               Width           =   2715
            End
            Begin VB.TextBox txtVersion 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   48
               Top             =   1320
               Width           =   2715
            End
            Begin VB.TextBox txtCompanyName 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   47
               Top             =   1680
               Width           =   3435
            End
            Begin VB.TextBox txtComments 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   46
               Top             =   2040
               Width           =   3435
            End
            Begin VB.TextBox txtMessageFormat 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   45
               Top             =   960
               Width           =   2715
            End
            Begin VB.Label Label40 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Section:"
               Height          =   210
               Left            =   2640
               TabIndex        =   129
               Top             =   2430
               Width           =   585
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Details:"
               Height          =   210
               Left            =   1920
               TabIndex        =   57
               Top             =   210
               Width           =   525
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Instrument ID:"
               Height          =   210
               Left            =   2220
               TabIndex        =   56
               Top             =   660
               Width           =   975
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Version:"
               Height          =   210
               Left            =   2580
               TabIndex        =   55
               Top             =   1350
               Width           =   615
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Company Name:"
               Height          =   210
               Left            =   2040
               TabIndex        =   54
               Top             =   1710
               Width           =   1170
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Comments:"
               Height          =   210
               Left            =   2400
               TabIndex        =   53
               Top             =   2070
               Width           =   795
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Message Format:"
               Height          =   210
               Left            =   1980
               TabIndex        =   52
               Top             =   1020
               Width           =   1245
            End
            Begin VB.Shape Shape1 
               BackStyle       =   1  'Opaque
               Height          =   2745
               Left            =   1920
               Top             =   450
               Width           =   5085
            End
         End
         Begin VB.Frame Frame7 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2475
            Left            =   -74970
            TabIndex        =   40
            Top             =   1560
            Width           =   7095
            Begin VB.TextBox txtVSComments 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3330
               Locked          =   -1  'True
               TabIndex        =   61
               Top             =   1410
               Width           =   3435
            End
            Begin VB.TextBox txtVSCompanyName 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3330
               Locked          =   -1  'True
               TabIndex        =   60
               Top             =   1050
               Width           =   3435
            End
            Begin VB.TextBox txtVSVersion 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3330
               Locked          =   -1  'True
               TabIndex        =   59
               Top             =   690
               Width           =   2715
            End
            Begin VB.CommandButton cmdVerSaSettings 
               Caption         =   "VerSa Settings..."
               Enabled         =   0   'False
               Height          =   435
               Left            =   5400
               TabIndex        =   58
               Top             =   1800
               Width           =   1485
            End
            Begin VB.CheckBox chkVersa 
               Appearance      =   0  'Flat
               Caption         =   "Enable Plugin"
               ForeColor       =   &H80000008&
               Height          =   255
               Left            =   90
               TabIndex        =   42
               Top             =   180
               Width           =   1785
            End
            Begin VB.FileListBox File2 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   1710
               Left            =   120
               Pattern         =   "VS_*.dll"
               TabIndex        =   41
               Top             =   450
               Width           =   1785
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Comments:"
               Height          =   210
               Left            =   2490
               TabIndex        =   64
               Top             =   1440
               Width           =   795
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Company Name:"
               Height          =   210
               Left            =   2130
               TabIndex        =   63
               Top             =   1080
               Width           =   1170
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Version:"
               Height          =   210
               Left            =   2670
               TabIndex        =   62
               Top             =   720
               Width           =   615
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Details:"
               Height          =   210
               Left            =   1920
               TabIndex        =   43
               Top             =   210
               Width           =   525
            End
            Begin VB.Shape Shape3 
               BackStyle       =   1  'Opaque
               Height          =   1905
               Left            =   1920
               Top             =   450
               Width           =   5085
            End
         End
         Begin VB.CommandButton cmdSetPlugins 
            Caption         =   "Set Plugins"
            Height          =   615
            Left            =   4020
            TabIndex        =   18
            Top             =   3660
            Width           =   3015
         End
         Begin VB.Frame Frame4 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   1875
            Left            =   2640
            TabIndex        =   33
            Top             =   330
            Width           =   4395
            Begin VB.CheckBox chkShowHisTrans 
               Appearance      =   0  'Flat
               Caption         =   "Always Show Transmit to HIS (Global)"
               ForeColor       =   &H80000008&
               Height          =   195
               Left            =   210
               TabIndex        =   162
               Top             =   1530
               Width           =   4095
            End
            Begin VB.CommandButton cmdHL7Settings 
               Caption         =   "Options..."
               Height          =   255
               Left            =   2310
               TabIndex        =   9
               Top             =   1230
               Width           =   1965
            End
            Begin VB.CheckBox chkHL7 
               Appearance      =   0  'Flat
               Caption         =   "Save HL7 format to disk."
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   210
               TabIndex        =   8
               Top             =   1200
               Width           =   2115
            End
            Begin VB.CheckBox chkUseCTime 
               Appearance      =   0  'Flat
               Caption         =   "Use Current Time on Result Processing."
               ForeColor       =   &H80000008&
               Height          =   210
               Left            =   210
               TabIndex        =   7
               Top             =   990
               Width           =   3615
            End
            Begin VB.CheckBox chkAutoConnect 
               Appearance      =   0  'Flat
               Caption         =   "Auto Connect Host"
               ForeColor       =   &H80000008&
               Height          =   195
               Left            =   210
               TabIndex        =   4
               Top             =   180
               Width           =   2625
            End
            Begin VB.CheckBox chkDateOnly 
               Appearance      =   0  'Flat
               Caption         =   "Do not save time on Result Processing"
               ForeColor       =   &H80000008&
               Height          =   210
               Left            =   210
               TabIndex        =   6
               Top             =   720
               Width           =   3375
            End
            Begin VB.CheckBox chkConDetect 
               Appearance      =   0  'Flat
               Caption         =   "Detect Instrument Connection"
               ForeColor       =   &H80000008&
               Height          =   195
               Left            =   210
               TabIndex        =   5
               Top             =   450
               Width           =   2625
            End
         End
         Begin VB.Frame Frame3 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   3585
            Left            =   -74910
            TabIndex        =   31
            Top             =   660
            Width           =   7095
            Begin VB.CheckBox chkdisableSave 
               Appearance      =   0  'Flat
               Caption         =   "Disable Save to Database"
               ForeColor       =   &H80000008&
               Height          =   210
               Left            =   150
               TabIndex        =   116
               Top             =   3120
               Width           =   2325
            End
            Begin VB.CheckBox chkDisableSearch 
               Appearance      =   0  'Flat
               Caption         =   "Disable Search"
               ForeColor       =   &H80000008&
               Height          =   210
               Left            =   150
               TabIndex        =   115
               Top             =   2790
               Width           =   1725
            End
            Begin VB.CommandButton cmdDTPsettings 
               Caption         =   "DTP Settings..."
               Enabled         =   0   'False
               Height          =   405
               Left            =   5070
               TabIndex        =   94
               Top             =   2100
               Width           =   1635
            End
            Begin VB.TextBox txtDTPcomments 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   90
               Top             =   1590
               Width           =   3435
            End
            Begin VB.TextBox txtDTPcompany 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   89
               Top             =   1230
               Width           =   3435
            End
            Begin VB.TextBox txtDTPversion 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   88
               Top             =   870
               Width           =   2715
            End
            Begin VB.FileListBox File1 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   1920
               Left            =   90
               Pattern         =   "DTP_*.dll"
               TabIndex        =   35
               Top             =   450
               Width           =   1785
            End
            Begin VB.CheckBox chkDatran 
               Appearance      =   0  'Flat
               Caption         =   "Enable Plugin"
               ForeColor       =   &H80000008&
               Height          =   255
               Left            =   90
               TabIndex        =   34
               Top             =   180
               Width           =   1785
            End
            Begin VB.Label Label31 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Comments:"
               Height          =   210
               Left            =   2400
               TabIndex        =   93
               Top             =   1620
               Width           =   795
            End
            Begin VB.Label Label30 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Company Name:"
               Height          =   210
               Left            =   2040
               TabIndex        =   92
               Top             =   1260
               Width           =   1170
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Version:"
               Height          =   210
               Left            =   2580
               TabIndex        =   91
               Top             =   900
               Width           =   615
            End
            Begin VB.Shape Shape2 
               BackStyle       =   1  'Opaque
               Height          =   2145
               Left            =   1920
               Top             =   450
               Width           =   5085
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Details:"
               Height          =   210
               Left            =   1920
               TabIndex        =   36
               Top             =   210
               Width           =   525
            End
         End
         Begin VB.TextBox txtProfileID 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1470
            TabIndex        =   2
            Top             =   1440
            Width           =   735
         End
         Begin VB.Frame Frame2 
            Appearance      =   0  'Flat
            Caption         =   "Settings Details"
            ForeColor       =   &H80000008&
            Height          =   1335
            Left            =   30
            TabIndex        =   26
            Top             =   2130
            Width           =   3825
            Begin VB.TextBox txtActivationDate 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   1410
               Width           =   2235
            End
            Begin VB.TextBox txtExpirationDate 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   1770
               Width           =   2235
            End
            Begin VB.TextBox txtSectionCode 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               TabIndex        =   12
               Top             =   960
               Width           =   2235
            End
            Begin VB.TextBox txtInstrumentIDdetails 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               TabIndex        =   10
               Top             =   240
               Width           =   2235
            End
            Begin VB.TextBox txtMessageFormatDetails 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               TabIndex        =   11
               Top             =   600
               Width           =   2235
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Expiration Date:"
               Height          =   210
               Left            =   300
               TabIndex        =   38
               Top             =   1770
               Width           =   1125
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Activation Date:"
               Height          =   210
               Left            =   330
               TabIndex        =   37
               Top             =   1410
               Width           =   1140
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Section Code:"
               Height          =   210
               Left            =   480
               TabIndex        =   32
               Top             =   1020
               Width           =   1005
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Instrument ID:"
               Height          =   210
               Left            =   480
               TabIndex        =   29
               Top             =   300
               Width           =   975
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Message Format:"
               Height          =   210
               Left            =   240
               TabIndex        =   28
               Top             =   660
               Width           =   1245
            End
         End
         Begin VB.TextBox txtDiffCountTotal 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1470
            TabIndex        =   0
            Top             =   780
            Width           =   735
         End
         Begin VB.Frame Frame6 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   1425
            Left            =   3990
            TabIndex        =   39
            Top             =   2160
            Width           =   3045
            Begin VB.TextBox txtSearchCount 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1680
               TabIndex        =   119
               Top             =   1050
               Width           =   1215
            End
            Begin VB.CheckBox Check17 
               Appearance      =   0  'Flat
               Caption         =   "Save Non-Numeric Result"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   210
               TabIndex        =   15
               Top             =   150
               Width           =   2655
            End
            Begin VB.CheckBox chkAutoprint 
               Appearance      =   0  'Flat
               Caption         =   "Auto Print"
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   210
               TabIndex        =   17
               Top             =   690
               Width           =   1485
            End
            Begin VB.CheckBox chkAutoprocess 
               Appearance      =   0  'Flat
               Caption         =   "Auto Process"
               ForeColor       =   &H80000008&
               Height          =   345
               Left            =   210
               TabIndex        =   16
               Top             =   420
               Width           =   1425
            End
            Begin VB.Label Label35 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Search Result Limit:"
               Height          =   210
               Left            =   240
               TabIndex        =   118
               Top             =   1080
               Width           =   1425
            End
         End
         Begin VB.Frame Frame10 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2145
            Left            =   -71280
            TabIndex        =   98
            Top             =   4740
            Width           =   3465
            Begin VB.TextBox txtTemp 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   120
               TabIndex        =   101
               Top             =   1740
               Visible         =   0   'False
               Width           =   1905
            End
            Begin VB.ListBox List1 
               Appearance      =   0  'Flat
               Height          =   1290
               ItemData        =   "frmSettings2.frx":00C8
               Left            =   120
               List            =   "frmSettings2.frx":00CA
               Sorted          =   -1  'True
               TabIndex        =   100
               Top             =   180
               Width           =   3225
            End
            Begin VB.CommandButton cmdSet 
               Caption         =   "Set"
               Enabled         =   0   'False
               Height          =   375
               Left            =   2070
               TabIndex        =   99
               Top             =   1710
               Width           =   1275
            End
         End
         Begin RichTextLib.RichTextBox txtMessage 
            Height          =   1275
            Left            =   -74880
            TabIndex        =   103
            Top             =   1020
            Width           =   6975
            _ExtentX        =   12303
            _ExtentY        =   2249
            _Version        =   393217
            Appearance      =   0
            TextRTF         =   $"frmSettings2.frx":00CC
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgDetails 
            Height          =   1575
            Left            =   -74910
            TabIndex        =   142
            TabStop         =   0   'False
            Top             =   2310
            Width           =   6945
            _ExtentX        =   12250
            _ExtentY        =   2778
            _Version        =   393216
            Rows            =   14
            Cols            =   3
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
         Begin VB.Label Label44 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Extended Printer Paper ID Scan:"
            Height          =   210
            Left            =   150
            TabIndex        =   152
            Top             =   3810
            Width           =   2295
         End
         Begin VB.Label Label43 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Version:"
            Height          =   210
            Left            =   -71910
            TabIndex        =   141
            Top             =   1470
            Width           =   615
         End
         Begin VB.Label Label42 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Company Name:"
            Height          =   210
            Left            =   -72450
            TabIndex        =   140
            Top             =   750
            Width           =   1170
         End
         Begin VB.Label Label41 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Comments:"
            Height          =   210
            Left            =   -72090
            TabIndex        =   139
            Top             =   1110
            Width           =   795
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Diff Total Format:"
            Height          =   210
            Left            =   210
            TabIndex        =   117
            Top             =   1140
            Width           =   1230
         End
         Begin VB.Label Label33 
            Caption         =   "Show Warning at "
            Height          =   255
            Left            =   -74880
            TabIndex        =   106
            Top             =   2430
            Width           =   1335
         End
         Begin VB.Label Label32 
            Caption         =   "samples."
            Height          =   255
            Left            =   -72960
            TabIndex        =   105
            Top             =   2430
            Width           =   735
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Format::"
            Height          =   210
            Left            =   -74730
            TabIndex        =   85
            Top             =   1140
            Width           =   585
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Location:"
            Height          =   210
            Left            =   -74820
            TabIndex        =   84
            Top             =   780
            Width           =   660
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Default Class ID:"
            Height          =   210
            Left            =   240
            TabIndex        =   81
            Top             =   1800
            Width           =   1185
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Default Profile ID:"
            Height          =   210
            Left            =   210
            TabIndex        =   30
            Top             =   1470
            Width           =   1230
         End
         Begin VB.Label txtDetails 
            Height          =   105
            Left            =   150
            TabIndex        =   27
            Top             =   3360
            Width           =   75
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Diff Count Total:"
            Height          =   210
            Left            =   270
            TabIndex        =   25
            Top             =   810
            Width           =   1155
         End
      End
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const REG_SZ As Long = 1 'REG_SZ represents a fixed-length text string.
Private Const REG_BINARY As Long = 3
Private Const REG_DWORD As Long = 4 'REG_DWORD represents data by a number that is 4 bytes long.

Private Const HKEY_CLASSES_ROOT = &H80000000 'The information stored here ensures that the correct program opens when you open a file by using Windows Explorer.
Private Const HKEY_CURRENT_USER = &H80000001 'Contains the root of the configuration information for the user who is currently logged on.
Private Const HKEY_LOCAL_MACHINE = &H80000002 'Contains configuration information particular to the computer (for any user).
Private Const HKEY_USERS = &H80000003 'Contains the root of all user profiles on the computer.

'Return values for all registry functions
Private Const ERROR_SUCCESS = 0
Private Const ERROR_NONE = 0

Private Const KEY_QUERY_VALUE = &H1 'Required to query the values of a registry key.
Private Const KEY_ALL_ACCESS = &H3F 'Combines the STANDARD_RIGHTS_REQUIRED, KEY_QUERY_VALUE, KEY_SET_VALUE, KEY_CREATE_SUB_KEY, KEY_ENUMERATE_SUB_KEYS, KEY_NOTIFY, and KEY_CREATE_LINK access rights.

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueExString Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegQueryValueExLong Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Long, lpcbData As Long) As Long
Private Declare Function RegQueryValueExNULL Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As Long, lpcbData As Long) As Long
Private Declare Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, ByVal cbName As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, lpData As Any, ByVal cbData As Long) As Long
Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long

Private EnablePlugin As Integer
Private EnableVerSa As Integer
Private EnableQLab As Integer
Private PlugIN As String
Private VerSa As String
Private DaTran As String
Private QLab As String
Private Restart As Boolean

Private Enum regkeyFolder
   CLASSES_ROOT = &H80000000
   Current_User = &H80000001
   Local_Machine = &H80000002
   Users = &H80000003
End Enum

Private Enum regkeyDType
   dt_String = 1
   dt_Binary = 3
   dt_DWord = 4
End Enum

Private Declare Function GetClassLong Lib "user32" Alias "GetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLong Lib "user32" Alias "SetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Const CS_DROPSHADOW As Long = &H20000
Private Const GCL_STYLE     As Long = -26

Private Sub ApplyDropShadow(ByVal hwnd As Long)
    Call SetClassLong(hwnd, GCL_STYLE, GetClassLong(hwnd, GCL_STYLE) Or CS_DROPSHADOW)
End Sub


Private Sub SaveValue(hKey As regkeyFolder, regType As regkeyDType, strPath As String, strvalue As String, Optional strData As String = "", Optional numData As Long = 0)
Dim ret
RegCreateKey hKey, strPath, ret
If regType = dt_DWord Then
    RegSetValueEx ret, strvalue, 0, regType, numData, Len(numData)
ElseIf regType = dt_Binary Then
    RegSetValueEx ret, strvalue, 0, regType, strData, Len(strData)
ElseIf regType = dt_String Then
    RegSetValueEx ret, strvalue, 0, regType, strData, Len(strData)
End If
RegCloseKey ret
End Sub
 
Private Function QueryValue(myKey1 As regkeyFolder, sKeyName As String, sValueName As String) As String
       
  Dim lRetVal As Long         'result of the API functions
  Dim hKey As Long         'handle of opened key
  Dim vValue As Variant      'setting of queried value

  lRetVal = RegOpenKeyEx(myKey1, sKeyName, 0, KEY_QUERY_VALUE, hKey) 'Open Key to Query a value
  lRetVal = QueryValueEx(hKey, sValueName, vValue) 'Query (determine) the value stored

  QueryValue = vValue 'Set the Form's Caption to whatever text was stored
  RegCloseKey (hKey) 'Close the Key
       
End Function
   
Function QueryValueEx(ByVal lhKey As Long, ByVal szValueName As String, vValue As Variant) As Long
       
       Dim Data As Long
       Dim retval As Long 'Return value of RegQuery functions
       Dim lType As Long 'Determine data type of present data
       Dim lValue As Long 'Long value
       Dim sValue As String 'String value

       On Error GoTo QueryValueExError

       ' Determine the size and type of data to be read
       retval = RegQueryValueExNULL(lhKey, szValueName, 0&, lType, 0&, Data)
       
       If retval <> ERROR_NONE Then Error 5

       Select Case lType
           ' Determine strings
           Case REG_SZ:
               sValue = String(Data, 0)

               retval = RegQueryValueExString(lhKey, szValueName, 0&, lType, sValue, Data)
               
               If retval = ERROR_NONE Then
                   vValue = Left$(sValue, Data - 1)
               Else
                   vValue = Empty
               End If
               
           ' Determine DWORDS
           Case REG_DWORD:
               retval = RegQueryValueExLong(lhKey, szValueName, 0&, lType, lValue, Data)
               
               If retval = ERROR_NONE Then vValue = lValue
           
           Case Else
               'all other data types not supported
               retval = -1
       End Select
    
QueryValueExError:
       QueryValueEx = retval
       Exit Function

   End Function

Private Sub cboCols_Change()
With msfgDetails
    .TextMatrix(.Row, 2) = cboCols.Text
End With
End Sub

Private Sub cboCols_Click()
cboCols_Change
End Sub

Private Sub cboScheme_Click()
Select Case cboScheme.Text
    Case "Default"
        picTitleBar.BackColor = &HA66B2B
        picTitleText.BackColor = &HFFFFFF
        picBodyFrame.BackColor = &H6B4B01
        picBodyText.BackColor = &HFFFFFF
        picAccent.BackColor = &H271A01
        picCheckedIn.BackColor = &HFFFFFF
        lblCheckedIn.ForeColor = &H80000008
        picOngoing.BackColor = &HFFFFFF
        lblOngoing.ForeColor = &H80000008
        picSaved.BackColor = &HC0FFFF
        lblSaved.ForeColor = &H80000008
        picPrinted.BackColor = &HC0E0FF
        lblPrinted.ForeColor = &H80000008
        picCancelled.BackColor = &HFFFFFF
        lblCancelled.ForeColor = &H80000008
        picReady.BackColor = &HFFFFFF
        lblReady.ForeColor = &H80000008
        picUnapproved.BackColor = &HFFFFFF
        lblUnapproved.ForeColor = &H80000008
    Case "Blues and Greys"
        picTitleBar.BackColor = &HAD9519
        picTitleText.BackColor = &HFFFFFF
        picBodyFrame.BackColor = &HF2F1F1
        picBodyText.BackColor = &H6B4B01
        picAccent.BackColor = &H271A01
        picCheckedIn.BackColor = &HC5AF90
        lblCheckedIn.ForeColor = &H80000012
        picOngoing.BackColor = &HF9E1D0
        lblOngoing.ForeColor = &H261F1E
        picSaved.BackColor = &H8D644D
        lblSaved.ForeColor = &HFFFFFF
        picPrinted.BackColor = &H381F0F
        lblPrinted.ForeColor = &HFFFFFF
        picCancelled.BackColor = &H904D34
        lblCancelled.ForeColor = &HFFFFFF
        picReady.BackColor = &HF5B54C
        lblReady.ForeColor = &H6B4B01
        picUnapproved.BackColor = &H831206
        lblUnapproved.ForeColor = &HFFFFFF
    Case "Traditional"
        picTitleBar.BackColor = &H80B2D1
        picTitleText.BackColor = &HFFFFFF
        picBodyFrame.BackColor = &H282F2F
        picBodyText.BackColor = &HFFFFFF
        picAccent.BackColor = &H464D59
        picCheckedIn.BackColor = &HDBEBF4
        lblCheckedIn.ForeColor = &H524A2C
        picOngoing.BackColor = &H979B8E
        lblOngoing.ForeColor = &HFFFFFF
        picSaved.BackColor = &H727053
        lblSaved.ForeColor = &HFFFFFF
        picPrinted.BackColor = &H524A2C
        lblPrinted.ForeColor = &HFFFFFF
        picCancelled.BackColor = &H495061
        lblCancelled.ForeColor = &HFFFFFF
        picReady.BackColor = &H657CA5
        lblReady.ForeColor = &HFFFFFF
        picUnapproved.BackColor = &HE7E9FB
        lblUnapproved.ForeColor = &H524A2C
    Case "Garden Fresh"
        picTitleBar.BackColor = &HACC85B
        picTitleText.BackColor = &H10462E
        picBodyFrame.BackColor = &H657CA5
        picBodyText.BackColor = &HFFFFFF
        picAccent.BackColor = &H2AD7E6
        picCheckedIn.BackColor = &H9EBD80
        lblCheckedIn.ForeColor = &H524A2C
        picOngoing.BackColor = &H3C3CFD
        lblOngoing.ForeColor = &HFFFFFF
        picSaved.BackColor = &H10B6E4
        lblSaved.ForeColor = &H373236
        picPrinted.BackColor = &H59DA89
        lblPrinted.ForeColor = &H3A4A52
        picCancelled.BackColor = &HE42FF
        lblCancelled.ForeColor = &HFFFFFF
        picReady.BackColor = &H23C5A2
        lblReady.ForeColor = &HFFFFFF
        picUnapproved.BackColor = &HE7E9FB
        lblUnapproved.ForeColor = &H524A2C
    Case "Vintage"
        picTitleBar.BackColor = &H75C8FC
        picTitleText.BackColor = &H404030
        picBodyFrame.BackColor = &HB5CCE6
        picBodyText.BackColor = &H524A2C
        picAccent.BackColor = &H375CD3
        picCheckedIn.BackColor = &H81ABCD
        lblCheckedIn.ForeColor = &H524A2C
        picOngoing.BackColor = &HB3C3DA
        lblOngoing.ForeColor = &HFFFFFF
        picSaved.BackColor = &H454A4F
        lblSaved.ForeColor = &HFFFFFF
        picPrinted.BackColor = &H857925
        lblPrinted.ForeColor = &HFFFFFF
        picCancelled.BackColor = &H4744FF
        lblCancelled.ForeColor = &HFFFFFF
        picReady.BackColor = &HA7A85E
        lblReady.ForeColor = &HFFFFFF
        picUnapproved.BackColor = &H6D612B
        lblUnapproved.ForeColor = &HE1DDD4
End Select
End Sub

Private Sub Check1_Click()
If chkRegistry.Value = 1 Then
    SaveValue Current_User, dt_Binary, "Software\Microsoft\Windows\CurrentVersion\Policies\Explorer", "NoFolderOptions", "16777216"
Else
'    RegDeleteKey HKEY_CURRENT_USER, "Software\Microsoft\Windows\CurrentVersion\Policies\Explorer" & App.Title 'Delete the Key created with API
    SaveValue Current_User, dt_Binary, "Software\Microsoft\Windows\CurrentVersion\Policies\Explorer", "NoFolderOptions", 0
End If
End Sub

Private Sub chkAutoprint_Click()
If chkAutoprint.Value = 1 Then chkAutoprocess.Value = 1
End Sub

Private Sub chkAutoprocess_Click()
    If chkAutoprocess.Value = 0 Then chkAutoprint.Value = 0
End Sub

Private Sub chkDateOnly_Click()
If chkDateOnly.Value = 1 Then chkUseCTime.Value = 0
End Sub

Private Sub chkDatran_Click()
If chkDatran.Value = 1 Then
    File1.Enabled = True
    If Len(txtDTPversion.Text) > 0 Then
        cmdDTPsettings.Enabled = True
    Else
        cmdDTPsettings.Enabled = False
    End If
    chkDisableSearch.Enabled = True
    chkdisableSave.Enabled = True
Else
    File1.Enabled = False
    cmdDTPsettings.Enabled = False
    txtDTPversion.Text = ""
    txtDTPcompany.Text = ""
    txtDTPcomments.Text = ""
    chkDisableSearch.Enabled = False
    chkdisableSave.Enabled = False
End If
End Sub

Private Sub chkEnableInventory_Click()
If chkEnableInventory.Value = 1 Then
    txtInventoryTable.Enabled = True
Else
    txtInventoryTable.Enabled = False
End If
End Sub

Private Sub chkExport_Click()
If chkExport.Value = 1 Then
    txtLocation.Enabled = True
    cboExport.Enabled = True
Else
    txtLocation.Enabled = False
    cboExport.Enabled = False
End If
End Sub

Private Sub chkHL7_Click()
If chkHL7.Value = 1 Then cmdHL7Settings.Enabled = True Else cmdHL7Settings.Enabled = False
End Sub

Private Sub chkPlugin_Click()
    If chkPlugin.Value = 1 Then
        fileList.Enabled = True
        setDetails
    Else
        fileList.Enabled = False
        clearDetails
    End If
End Sub

Private Sub chkQlab_Click()
    If chkQlab.Value = 1 Then
        File3.Enabled = True
        If Len(txtVSVersion.Text) > 0 Then
            cmdQlabSet.Enabled = True
        Else
            cmdQlabSet.Enabled = False
        End If
    Else
        File3.Enabled = False
        txtVSVersion.Text = ""
        txtVSCompanyName.Text = ""
        txtVSComments.Text = ""
    End If
End Sub

Private Sub chkRegistry_Click()
If chkRegistry.Value = 1 Then
    SaveValue Current_User, dt_DWord, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableRegistryTools", , 1
Else
    SaveValue Current_User, dt_DWord, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableRegistryTools", , 0
End If
End Sub

Private Sub chkTaskM_Click()
If chkTaskM.Value = 1 Then
    SaveValue Current_User, dt_DWord, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableTaskMgr", , 1
Else
    SaveValue Current_User, dt_DWord, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableTaskMgr", , 0
End If
End Sub

Private Sub chkUsbStor_Click()
If chkUsbStor.Value = 1 Then
    SaveValue Local_Machine, dt_DWord, "System\CurrentControlSet\Services\USBSTOR", "Start", , 4
Else
    SaveValue Local_Machine, dt_DWord, "System\CurrentControlSet\Services\USBSTOR", "Start", , 3
End If
End Sub

Private Sub chkUseCTime_Click()
If chkUseCTime.Value = 1 Then
    chkDateOnly.Value = 0
End If
End Sub

Private Sub chkVersa_Click()
    If chkVersa.Value = 1 Then
        File2.Enabled = True
        If Len(txtVSVersion.Text) > 0 Then
            cmdVerSaSettings.Enabled = True
        Else
            cmdVerSaSettings.Enabled = False
        End If
    Else
        File2.Enabled = False
        txtVSVersion.Text = ""
        txtVSCompanyName.Text = ""
        txtVSComments.Text = ""
    End If
End Sub

Private Sub cmdBrowse_Click()
    Dim x As Integer
    '-- Cheap way to use the common dialog box as a directory-picker
    x = 3

    cdgExportLocation.CancelError = True        'do not terminate on error

    On Error Resume Next         'I will hande errors

    cdgExportLocation.Action = 1              'Present "open" dialog

    '-- If FileTitle is null, user did not override the default (*.*)
    If cdgExportLocation.FileTitle <> "" Then x = Len(cdgExportLocation.FileTitle)

    If Err = 0 Then
        ChDrive cdgExportLocation.FileName
        txtLocation.Text = Left(cdgExportLocation.FileName, Len(cdgExportLocation.FileName) - x)
    Else
      '-- User pressed "Cancel"
    End If
End Sub

Private Sub initCdgExportLocation()
    With cdgExportLocation
        .FLAGS = cdlOFNPathMustExist
        .FLAGS = .FLAGS Or cdlOFNHideReadOnly
        .FLAGS = .FLAGS Or cdlOFNNoChangeDir
        .FLAGS = .FLAGS Or cdlOFNExplorer
        .FLAGS = .FLAGS Or cdlOFNNoValidate
        .FileName = "*.*"
    End With
End Sub

Private Sub cmdClose_Click()
    If Restart Then
'        If isResultVisible Then frmSearchResult.Visible = False
        InitPlugin
'        If isResultVisible Then frmSearchResult.Visible = False
    End If
    InitPlugin
    Unload Me
End Sub

Private Sub cmdDTPsettings_Click()
Dim mDef As Object
Set mDef = CreateObject(Replace(Format(File1.FileName, ">"), ".DLL", ".MessageDef"))
mDef.showsettings
End Sub

Private Sub cmdHL7Settings_Click()
    frmHL7Settings.Show 1
End Sub

Private Sub cmdPluginSettings_Click()
Dim mDef As Object
On Error GoTo errNum
    Set mDef = CreateObject(Replace(Format(fileList.FileName, ">"), ".DLL", ".MessageDef"))
    mDef.showsettings
errNum:
If Err.Number = 438 Then
    MsgBox "Not Supported", vbOKOnly + vbInformation
End If
End Sub

Private Sub cmdQlabSet_Click()
Dim mDef As Object
Set mDef = CreateObject(Replace(Format(File3.FileName, ">"), ".DLL", ".ClassDef"))
mDef.Settings
End Sub

Private Sub cmdRegistry_Click()
SaveValue Current_User, dt_DWord, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableRegistryTools", , 0
chkRegistry.Value = 0
Shell "regedit.exe"
End Sub

Private Sub cmdSave_Click()
saveSettings
If WorkstationStatus = "1" Then
    If frmSearch.Visible Then
        setFormColors frmSearch
        frmSearch.chkResultDate.BackColor = picBodyFrame.BackColor
        frmSearch.chkResultDate.ForeColor = picBodyText.BackColor
    End If
End If
setFormColors frmControlPanel
If isConnected Then setFormColors frmReceiveData
'If isResultVisible Then setFormColors frmSearchResult
setFormColors Me
sstSettings.BackColor = fraBody(0).BackColor
If sstSettings.TabVisible(1) = True Then
    Restart = True
End If
sstSettings.TabVisible(1) = False
sstSettings.TabVisible(2) = False
sstSettings.TabVisible(3) = False
sstSettings.TabVisible(5) = False
sstSettings.TabVisible(6) = False
EnablePlugin = Val(GetSetting("LMS", "Settings", "EnablePlugin", "0"))
If EnablePlugin = 1 Then
    txtInstrumentIDdetails.Text = txtInstrumentID
    txtMessageFormatDetails.Text = txtMessageFormat
Else
    txtInstrumentIDdetails.Text = "HMX"
    txtMessageFormatDetails.Text = "STKS"
    txtSectionCode.Text = "HEMA"
End If
mdiMain.InitializeQLab
MsgBox "Settings has been successfully saved.", vbOKOnly, App.ProductName
End Sub

Private Sub cmdSet_Click()
Dim sourceFile As String
Dim arrColor() As String
On Error Resume Next
    If Len(Trim(txtTemp)) > 0 Then
        arrColor = Split(txtTemp.Text, "|")
        picBodyFrame.BackColor = Val(arrColor(0))
        picBodyText.BackColor = Val(arrColor(1))
        picTitleBar.BackColor = Val(arrColor(2))
        picTitleText.BackColor = Val(arrColor(3))
    End If
    sourceFile = App.Path & "\Themes\" & Trim(List1.Text) & "\lab-i_L.sys"
    fsoFiles.DeleteFile App.Path & "\lab-i_L.sys", True
    fsoFiles.CopyFile sourceFile, App.Path & "\lab-i_L.sys", True
    If Screen.Width = 12000 Then
        If (Val(Format(Date, "mm")) = 12 And Val(Format(Date, "dd")) >= 25 And Val(Format(Date, "dd")) <= 31) Or Format(Date, "mmdd") = "0101" Then
            mdiMain.Picture = LoadPicture(App.Path & "\" & "lab-ix.sys")
        Else
            mdiMain.Picture = LoadPicture(App.Path & "\" & "lab-i.sys")
        End If
    Else
        If (Val(Format(Date, "mm")) = 12 And Val(Format(Date, "dd")) >= 25 And Val(Format(Date, "dd")) <= 31) Or Format(Date, "mmdd") = "0101" Then
            mdiMain.Picture = LoadPicture(App.Path & "\" & "lab-ixl.sys")
        Else
            mdiMain.Picture = LoadPicture(App.Path & "\" & "lab-i_L.sys")
        End If
    End If
End Sub

Private Sub cmdSetPlugins_Click()
    txtDetails_DblClick
End Sub

Private Sub cmdSetting_Click()
    frmOBISetiings.Show 1
End Sub

Private Sub cmdSettings_Click()
    MsgBox "Not Supported."
End Sub

Private Sub cmdTaskMAn_Click()
SaveValue Current_User, dt_DWord, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableTaskMgr", , 0
cmdTaskMAn.Value = 0
Shell "taskmgr.exe"
End Sub

Private Sub cmdTestPlugin_Click()
'Dim cForms As New ClassForms
'Dim rstTemp As ADODB.Recordset
'Set rstTemp = myLocalConnection.Execute("select * from labunprocessed")
'    If rstTemp.RecordCount > 0 Then
        frmPlugInTest.Show 1
'    Else
'        MsgBox "No Record found.", vbOKOnly, App.ProductName
'    End If
End Sub

Private Sub cmdUpdateInstTable_Click()
    myConnection.Execute "sp_UpdateInstrumentTable '" & txtInstrumentID & "','" & txtDtlSection & "'"
    MsgBox "Instrument Table has been updated.", vbInformation + vbOKOnly, "Table Update"
End Sub

Private Sub cmdVerSaSettings_Click()
Dim mDef As Object
Set mDef = CreateObject(Replace(Format(File2.FileName, ">"), ".DLL", ".mFunctions"))
mDef.Settings
End Sub

Private Sub cmdWSSettings_Click()
With frmWSProperties
    .WSID = WorkStationID
    .Show 1
End With
End Sub

Private Sub File1_Click()
setDTP_Details True
End Sub

Private Sub File2_Click()
setVerSaDetails True
End Sub

Private Sub File3_Click()
setQLABDetails True
End Sub

Private Sub fileList_Click()
setDetails True
End Sub

Private Sub setThemeDir()
On Error Resume Next
ListSubDirs App.Path & "\Themes\"
End Sub

Private Sub Form_Load()
setFormColors Me
'Call ApplyDropShadow(Me.hWnd)
fillcboScheme
fillcboExport
FillCBOPaperID
initCdgExportLocation
sstSettings.BackColor = fraBody(0).BackColor
setThemeDir
Restart = False
sstSettings.TabVisible(1) = False
sstSettings.TabVisible(2) = False
sstSettings.TabVisible(3) = False
sstSettings.TabVisible(5) = False
sstSettings.TabVisible(6) = False
If IsDate(ActivationDate) Then txtActivationDate.Text = Format(ActivationDate, "dddd, mmmm dd, yyyy") Else txtActivationDate.Text = "Date Not Set"
If IsDate(ExpirationDate) Then txtExpirationDate.Text = Format(ExpirationDate, "dddd, mmmm dd, yyyy") Else txtExpirationDate.Text = "Date Not Set"
fileList.Path = App.Path & "\Plugins"
File1.Path = App.Path & "\Plugins"
File2.Path = App.Path & "\Plugins"
File3.Path = App.Path & "\Plugins"
txtDiffCountTotal.Text = GetSetting("LMS", "Settings", "DiffCount", "1")
txtDiffFormat.Text = GetSetting("LMS", "Settings", "DiffCountFormat", "0")
txtProfileID.Text = GetSetting("LMS", "Settings", "ProfileID", "1")
txtSearchCount.Text = GetSetting("LMS", "Settings", "SearchCount", "300")
txtClass.Text = GetSetting("LMS", "Settings", "ClassID", "")
EnablePlugin = Val(GetSetting("LMS", "Settings", "EnablePlugin", "0"))
EnableVerSa = Val(GetSetting("LMS", "VerSa", "EnablePlugin", "0"))
EnableQLab = Val(GetSetting("LMS", "QLab", "EnablePlugin", "0"))
chkDatran.Value = Val(GetSetting("LMS", "Datran", "EnablePlugin", "0"))
PlugIN = Format(GetSetting("LMS", "Settings", "PlugIN", ""), ">")
VerSa = Format(GetSetting("LMS", "VerSa", "PlugIN", ""), ">")
DaTran = Format(GetSetting("LMS", "DaTran", "PlugIN", ""), ">")
QLab = Format(GetSetting("LMS", "QLab", "PlugIN", ""), ">")
chkPlugin.Value = EnablePlugin
chkVersa.Value = EnableVerSa
chkQlab.Value = EnableQLab
chkConDetect.Value = Val(GetSetting("LMS", "Settings", "DetectConnection", "1"))
chkDateOnly.Value = Val(GetSetting("LMS", "Settings", "DateOnly", "0"))
chkUseCTime.Value = Val(GetSetting("LMS", "Settings", "UseCurrentTime", "0"))
chkAutoprocess.Value = Val(GetSetting("LMS", "Settings", "Autoprocess", "0"))
chkAutoprint.Value = Val(GetSetting("LMS", "Settings", "Autoprint", "0"))
chkAutoConnect.Value = Val(GetSetting("LMS", "Settings", "AutoConnect", "0"))
Check17.Value = Val(GetSetting("HostForms2_SA", "Settings", "SaveStringResult", "0"))
chkExport.Value = Val(GetSetting("LMS", "VerSa", "EnableExport", "0"))
txtLocation.Text = GetSetting("LMS", "VerSa", "ExportLocation", "")
findcboType GetSetting("LMS", "VerSa", "ExportType", "")
If chkExport.Value = 1 Then
    txtLocation.Enabled = True
    cboExport.Enabled = True
Else
    txtLocation.Enabled = False
    cboExport.Enabled = False
End If
If EnablePlugin = 1 Then
    fileList.Enabled = True
    setDetails
    txtInstrumentIDdetails.Text = txtInstrumentID
    txtMessageFormatDetails.Text = txtMessageFormat
Else
    fileList.Enabled = False
    clearDetails
    txtInstrumentIDdetails.Text = "HMX"
    txtMessageFormatDetails.Text = "STKS"
    txtSectionCode.Text = "HEMA"
End If
If EnableVerSa Then
    setVerSaDetails
    File2.Enabled = True
Else
    File2.Enabled = False
End If

If chkDatran.Value = 1 Then
    setDTP_Details
    File1.Enabled = True
    chkDisableSearch.Enabled = True
    chkdisableSave.Enabled = True
Else
    File1.Enabled = False
    chkDisableSearch.Enabled = False
    chkdisableSave.Enabled = False
End If

If EnableQLab Then
    setQLABDetails
    File3.Enabled = True
Else
    File3.Enabled = False
End If

If GetSetting("LMS", "Settings", "Method", "B") = "A" Then optMethodA.Value = True Else optMethodB.Value = True

picTitleBar.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
picTitleText.BackColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
picBodyFrame.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H80000008)
picBodyText.BackColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
picAccent.BackColor = GetSetting("LMS", "FormColors", "Accent", &HA66B2B)

picSaved.BackColor = GetSetting("LMS", "FormColors", "SavedDocCol", picSaved.BackColor)
picPrinted.BackColor = GetSetting("LMS", "FormColors", "PrintedDocCol", picPrinted.BackColor)
picCheckedIn.BackColor = GetSetting("LMS", "FormColors", "CheckedInCol", picCheckedIn.BackColor)
picOngoing.BackColor = GetSetting("LMS", "FormColors", "OnGoingCol", picOngoing.BackColor)
picCancelled.BackColor = GetSetting("LMS", "FormColors", "CancelledCol", picCancelled.BackColor)
picReady.BackColor = GetSetting("LMS", "FormColors", "ReadyCol", picReady.BackColor)
picUnapproved.BackColor = GetSetting("LMS", "FormColors", "UnapprovedCol", picUnapproved.BackColor)
picHighlight.BackColor = Val(GetSetting("LMS", "FormColors", "Highlight", &HC0E0FF))

lblSaved.ForeColor = GetSetting("LMS", "FormColors", "SavedDocColText", lblSaved.ForeColor)
lblPrinted.ForeColor = GetSetting("LMS", "FormColors", "PrintedDocColText", lblPrinted.ForeColor)
lblCheckedIn.ForeColor = GetSetting("LMS", "FormColors", "CheckedInColText", lblCheckedIn.ForeColor)
lblOngoing.ForeColor = GetSetting("LMS", "FormColors", "OnGoingColText", lblOngoing.ForeColor)
lblCancelled.ForeColor = GetSetting("LMS", "FormColors", "CancelledColText", lblCancelled.ForeColor)
lblReady.ForeColor = GetSetting("LMS", "FormColors", "ReadyColText", lblReady.ForeColor)
lblUnapproved.ForeColor = GetSetting("LMS", "FormColors", "UnapprovedColText", lblUnapproved.ForeColor)
lblHighlight.ForeColor = Val(GetSetting("LMS", "FormColors", "HighlightText", &H800000))

chkWarning.Value = Val(GetSetting("LMS", "Others", "ENABLEWARNING", "0"))
txtMessage.Text = GetSetting("LMS", "Others", "WARNINGMESSAGE", "")
txtSamples.Text = GetSetting("LMS", "Others", "WARNINGCOUNT", "0")

chkDisableSearch.Value = Val(GetSetting("LMS", "DaTran", "DisableSearch", "0"))
chkdisableSave.Value = Val(GetSetting("LMS", "DaTran", "DisableSave", "0"))

chkProcessAtServer.Value = Val(GetSetting("LMS", "Settings", "RemoteProcessing", "1"))
Check34.Value = Val(GetSetting("LMS", "Settings", "UseDefaultPaperSize", "1"))
'Registry
chkRegistry.Value = Val(QueryValue(Current_User, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableRegistryTools"))
chkTaskM.Value = Val(QueryValue(Current_User, "Software\Microsoft\Windows\CurrentVersion\Policies\System", "DisableTaskMgr"))
Check1.Value = Val(QueryValue(Current_User, "Software\Microsoft\Windows\CurrentVersion\Policies\Explorer", "NoFolderOptions"))
If Val(QueryValue(Local_Machine, "System\CurrentControlSet\Services\USBSTOR", "Start")) = 3 Then
    chkUsbStor.Value = 0
Else
    chkUsbStor.Value = 1
End If
chkHL7.Value = Val(GetSetting("LMS", "HL7", "Enable", "0"))
If chkHL7.Value = 1 Then cmdHL7Settings.Enabled = True Else cmdHL7Settings.Enabled = False
If WorkstationStatus = "2" Then
        cmdSetPlugins.Enabled = True
        Frame6.Enabled = True
        Frame4.Enabled = True
Else
    If UserRights = 1 Then
        cmdSetPlugins.Enabled = True
        Frame6.Enabled = True
        Frame4.Enabled = True
    Else
        cmdSetPlugins.Enabled = False
        Frame6.Enabled = False
        Frame4.Enabled = False
    End If
End If
chkImageBG.Value = Val(GetSetting("LMS", "Main", "UseBackgroundImage", "1"))
chkLargeIcon.Value = Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0"))
Check33.Value = Val(GetSetting("LMS", "Settings", "CheckInAutoPrintBC", "0"))
findcboPaperID Val(GetSetting("LMS", "Settings", "ExtendedPaperID", "0"))
chkNoTat.Value = Val(GetSetting("LMS", "QLab", "NoTat", "0"))
chkSRanimation.Value = Val(GetSetting("LMS", "SearchResult", "DisableAnimation", "1"))
chkShowHisTrans.Value = Val(FindSetting("LMS", "SearchResult", "ShowHisTrans", "0"))
chkEnableInventory.Value = Val(FindSetting("LMS", "LabInventory", "EnableInventory", "0"))
txtInventoryTable.Text = FindSetting("LMS", "LabInventory", "InventoryTable", "LABINVENTORY")
SetQLabValues
If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" And UserRights = 1 Then
    cmdWSSettings.Visible = True
Else
    cmdWSSettings.Visible = False
End If
End Sub

Private Sub findcboType(myvalue As String)
Dim ctr As Integer
Dim mFound As Boolean
Dim tIndex As Integer
mFound = False
With cboExport
    For ctr = 0 To .ListCount
        .ListIndex = ctr
        If .Text = myvalue Then
            mFound = True
            tIndex = .ListIndex
            Exit For
        End If
    Next ctr
If mFound Then .ListIndex = tIndex
End With
End Sub

Private Sub setDetails(Optional setSelected As Boolean = False)
Dim mDef As Object
Dim ctr As Integer
On Error GoTo errFound
If Not setSelected Then
    For ctr = 0 To fileList.ListCount - 1
        If Format(fileList.List(ctr), ">") = PlugIN Then
            Set mDef = CreateObject(Replace(PlugIN, ".DLL", ".MessageDef"))
            fileList.Selected(ctr) = True
            txtInstrumentID.Text = mDef.InstrumentID
            txtVersion.Text = mDef.Version
            txtCompanyName.Text = mDef.CompanyName
            txtComments.Text = mDef.Comments
            txtMessageFormat.Text = mDef.MessageFormat
            txtSectionCode.Text = mDef.SectionCode
            Exit For
        End If
    Next ctr
Else
    Set mDef = CreateObject(Replace(Format(fileList.FileName, ">"), ".DLL", ".MessageDef"))
    txtInstrumentID.Text = mDef.InstrumentID
    txtVersion.Text = mDef.Version
    txtCompanyName.Text = mDef.CompanyName
    txtComments.Text = mDef.Comments
    txtMessageFormat.Text = mDef.MessageFormat
    txtDtlSection.Text = mDef.SectionCode
End If
errFound:
    If Err.Number = 429 Then
        txtInstrumentID.Text = "Error Loading DLL..."
        txtVersion.Text = ""
        txtCompanyName.Text = ""
        txtComments.Text = ""
        txtMessageFormat.Text = ""
        txtSectionCode.Text = ""
        cmdSave.Enabled = False
    ElseIf Err.Number <> 0 Then
        MsgBox Err.Number & ":" & Err.Description, vbOKOnly + vbExclamation, "Set Plugins Error"
        cmdSave.Enabled = False
    Else
        cmdSave.Enabled = True
    End If
End Sub

Private Sub setDTP_Details(Optional setSelected As Boolean = False)
Dim mDef As Object
Dim ctr As Integer
If Not setSelected Then
    For ctr = 0 To File1.ListCount - 1
        If Format(File1.List(ctr), ">") = DaTran Then
            Set mDef = CreateObject(Replace(DaTran, ".DLL", ".MessageDef"))
            File1.Selected(ctr) = True
            txtDTPversion.Text = mDef.Version
            txtDTPcompany.Text = mDef.CompanyName
            txtDTPcomments.Text = mDef.Comments
            Exit For
        End If
    Next ctr
Else
    Set mDef = CreateObject(Replace(Format(File1.FileName, ">"), ".DLL", ".MessageDef"))
    txtDTPversion.Text = mDef.Version
    txtDTPcompany.Text = mDef.CompanyName
    txtDTPcomments.Text = mDef.Comments
End If
End Sub

Private Sub setVerSaDetails(Optional setSelected As Boolean = False)
Dim mDef As Object
Dim ctr As Integer
On Error GoTo errFound
If Not setSelected Then
    For ctr = 0 To File2.ListCount - 1
        If Format(File2.List(ctr), ">") = VerSa Then
            Set mDef = CreateObject(Replace(VerSa, ".DLL", ".mFunctions"))
            File2.Selected(ctr) = True
            txtVSVersion.Text = mDef.Version
            txtVSCompanyName.Text = mDef.CompanyName
            txtComments.Text = mDef.Comments
            Exit For
        End If
    Next ctr
Else
    Set mDef = CreateObject(Replace(Format(File2.FileName, ">"), ".DLL", ".mFunctions"))
    txtVSVersion.Text = mDef.Version
    txtVSCompanyName.Text = mDef.CompanyName
    txtVSComments.Text = mDef.Comments
End If
errFound:
    If Err.Number <> 0 Then
        txtVSVersion.Text = Err.Source
        txtVSCompanyName.Text = Err.Number
        txtVSComments.Text = Err.Description
        cmdVerSaSettings.Enabled = False
    Else
        cmdVerSaSettings.Enabled = True
    End If
End Sub

Private Sub clearDetails()
    txtInstrumentID.Text = ""
    txtVersion.Text = ""
    txtCompanyName.Text = ""
    txtComments.Text = ""
    txtMessageFormat.Text = ""
End Sub

Private Sub saveSettings()
If optMethodA.Value = True Then SaveSetting "LMS", "Settings", "Method", "A" Else SaveSetting "LMS", "Settings", "Method", "B"
SaveSetting "LMS", "Settings", "DiffCount", txtDiffCountTotal.Text
SaveSetting "LMS", "Settings", "DiffCountFormat", txtDiffFormat.Text
SaveSetting "LMS", "Settings", "ClassID", txtClass.Text
SaveSetting "LMS", "Settings", "ProfileID", txtProfileID.Text
SaveSetting "LMS", "Settings", "SearchCount", txtSearchCount.Text
SaveSetting "LMS", "Settings", "EnablePlugin", Trim(Str(chkPlugin.Value))
SaveSetting "LMS", "Settings", "DetectConnection", Str(chkConDetect.Value)
SaveSetting "LMS", "Settings", "DateOnly", Str(chkDateOnly.Value)
SaveSetting "LMS", "Settings", "UseCurrentTime", Str(chkUseCTime.Value)
SaveSetting "LMS", "Settings", "Autoprocess", Trim(Str(chkAutoprocess.Value))
SaveSetting "LMS", "Settings", "Autoprint", Trim(Str(chkAutoprint.Value))
SaveSetting "HostForms2_SA", "Settings", "SaveStringResult", Trim(Str(Check17.Value))
SaveSetting "LMS", "VerSa", "EnablePlugin", Trim(Str(chkVersa.Value))
SaveSetting "LMS", "DaTran", "EnablePlugin", Trim(Str(chkDatran.Value))
SaveSetting "LMS", "QLab", "EnablePlugin", Trim(Str(chkQlab.Value))
SaveSetting "LMS", "Settings", "AutoConnect", Trim(Str(chkAutoConnect))
SaveSetting "LMS", "Settings", "CheckInAutoPrintBC", Check33.Value
SaveSetting "LMS", "Settings", "ExtendedPaperID", cboPaperID.Text
SaveSetting "LMS", "Settings", "UseDefaultPaperSize", Str(Check34.Value)
If chkPlugin.Value = 1 And Len(Trim(fileList.FileName)) > 0 Then
    SaveSetting "LMS", "Settings", "PlugIN", fileList.FileName
Else
    SaveSetting "LMS", "Settings", "PlugIN", ""
End If
If chkVersa.Value = 1 And Len(Trim(File2.FileName)) > 0 Then
    SaveSetting "LMS", "VerSa", "PlugIN", File2.FileName
Else
    SaveSetting "LMS", "VerSa", "PlugIN", ""
End If
If chkDatran.Value = 1 And Len(Trim(File1.FileName)) > 0 Then
    SaveSetting "LMS", "DaTran", "PlugIN", File1.FileName
Else
    SaveSetting "LMS", "DaTran", "PlugIN", ""
End If
If chkQlab.Value = 1 And Len(Trim(File3.FileName)) > 0 Then
    SaveSetting "LMS", "QLab", "PlugIN", File3.FileName
Else
    SaveSetting "LMS", "QLab", "PlugIN", ""
End If
SaveSetting "LMS", "QLab", "NoTat", chkNoTat.Value

SaveSetting "LMS", "Settings", "RemoteProcessing", chkProcessAtServer.Value

If cboScheme.Text = "" Then cboScheme.ListIndex = 0

SaveSetting "LMS", "FormColors", "TitleBar", picTitleBar.BackColor
SaveSetting "LMS", "FormColors", "TitleText", picTitleText.BackColor
SaveSetting "LMS", "FormColors", "BodyFrame", picBodyFrame.BackColor
SaveSetting "LMS", "FormColors", "BodyText", picBodyText.BackColor
SaveSetting "LMS", "FormColors", "Accent", picAccent.BackColor

SaveSetting "LMS", "FormColors", "SavedDocCol", picSaved.BackColor
SaveSetting "LMS", "FormColors", "PrintedDocCol", picPrinted.BackColor
SaveSetting "LMS", "FormColors", "CheckedInCol", picCheckedIn.BackColor
SaveSetting "LMS", "FormColors", "OnGoingCol", picOngoing.BackColor
SaveSetting "LMS", "FormColors", "CancelledCol", picCancelled.BackColor
SaveSetting "LMS", "FormColors", "ReadyCol", picReady.BackColor
SaveSetting "LMS", "FormColors", "UnapprovedCol", picUnapproved.BackColor
SaveSetting "LMS", "FormColors", "Highlight", picHighlight.BackColor

SaveSetting "LMS", "FormColors", "SavedDocColText", lblSaved.ForeColor
SaveSetting "LMS", "FormColors", "PrintedDocColText", lblPrinted.ForeColor
SaveSetting "LMS", "FormColors", "CheckedInColText", lblCheckedIn.ForeColor
SaveSetting "LMS", "FormColors", "OnGoingColText", lblOngoing.ForeColor
SaveSetting "LMS", "FormColors", "CancelledColText", lblCancelled.ForeColor
SaveSetting "LMS", "FormColors", "ReadyColText", lblReady.ForeColor
SaveSetting "LMS", "FormColors", "UnapprovedColText", lblUnapproved.ForeColor
SaveSetting "LMS", "FormColors", "HighlightText", lblHighlight.ForeColor

SaveSetting "LMS", "VerSa", "EnableExport", Trim(Str(chkExport.Value))
SaveSetting "LMS", "VerSa", "ExportLocation", Trim(txtLocation.Text)
SaveSetting "LMS", "VerSa", "ExportType", Trim(cboExport.Text)
SaveSetting "LMS", "Others", "ENABLEWARNING", chkWarning.Value
SaveSetting "LMS", "Others", "WARNINGMESSAGE", txtMessage.Text
SaveSetting "LMS", "Others", "WARNINGCOUNT", txtSamples.Text
SaveSetting "LMS", "DaTran", "DisableSearch", chkDisableSearch.Value
SaveSetting "LMS", "DaTran", "DisableSave", chkdisableSave.Value
SaveSetting "LMS", "HL7", "Enable", chkHL7.Value
SaveSetting "LMS", "Main", "UseBackgroundImage", chkImageBG.Value
SaveSetting "LMS", "SearchResult", "LargeIconSize", chkLargeIcon.Value
SaveSetting "LMS", "SearchResult", "DisableAnimation", chkSRanimation.Value
UpdateSetting "LMS", "SearchResult", "ShowHisTrans", chkShowHisTrans.Value
UpdateSetting "LMS", "LabInventory", "EnableInventory", chkEnableInventory.Value
UpdateSetting "LMS", "LabInventory", "InventoryTable", txtInventoryTable.Text
SaveQLabValues
End Sub


Private Sub lblCancelled_Click()
    cdgColor.Color = lblCancelled.ForeColor
    cdgColor.ShowColor
    lblCancelled.ForeColor = cdgColor.Color
End Sub

Private Sub lblCheckedIn_Click()
    cdgColor.Color = lblCheckedIn.ForeColor
    cdgColor.ShowColor
    lblCheckedIn.ForeColor = cdgColor.Color
End Sub

Private Sub lblHighlight_Click()
    cdgColor.Color = lblHighlight.ForeColor
    cdgColor.ShowColor
    lblHighlight.ForeColor = cdgColor.Color
End Sub

Private Sub lblOngoing_Click()
    cdgColor.Color = lblHighlight.ForeColor
    cdgColor.ShowColor
    lblHighlight.ForeColor = cdgColor.Color
End Sub

Private Sub lblPrinted_Click()
    cdgColor.Color = lblPrinted.ForeColor
    cdgColor.ShowColor
    lblPrinted.ForeColor = cdgColor.Color
End Sub

Private Sub lblReady_Click()
    cdgColor.Color = lblReady.ForeColor
    cdgColor.ShowColor
    lblReady.ForeColor = cdgColor.Color
End Sub

Private Sub lblSaved_Click()
    cdgColor.Color = lblSaved.ForeColor
    cdgColor.ShowColor
    lblSaved.ForeColor = cdgColor.Color
End Sub

Private Sub lblUnapproved_Click()
    cdgColor.Color = lblUnapproved.ForeColor
    cdgColor.ShowColor
    lblUnapproved.ForeColor = cdgColor.Color
End Sub

Private Sub List1_Click()
On Error Resume Next
If Not LoadFileToTB(txtTemp, App.Path & "\Themes\" & Trim(List1.Text) & "\Theme.lit") Then
    txtTemp.Text = ""
End If
End Sub

Private Sub msfgDetails_Click()
    msfgDetails_EnterCell
End Sub

Private Sub msfgDetails_EnterCell()
    SetControls
End Sub

Private Sub picAccent_Click()
    cdgColor.Color = picAccent.BackColor
    cdgColor.ShowColor
    picAccent.BackColor = cdgColor.Color
End Sub

Private Sub picBodyFrame_Click()
    cdgColor.Color = picTitleBar.BackColor
    cdgColor.ShowColor
    picBodyFrame.BackColor = cdgColor.Color
End Sub

Private Sub picBodyText_Click()
    cdgColor.Color = picTitleBar.BackColor
    cdgColor.ShowColor
    picBodyText.BackColor = cdgColor.Color
End Sub

Private Sub picCancelled_Click()
    cdgColor.Color = picCancelled.BackColor
    cdgColor.ShowColor
    picCancelled.BackColor = cdgColor.Color
End Sub

Private Sub picCheckedIn_Click()
    cdgColor.Color = picCheckedIn.BackColor
    cdgColor.ShowColor
    picCheckedIn.BackColor = cdgColor.Color
End Sub

Private Sub picHighlight_Click()
    cdgColor.Color = picHighlight.BackColor
    cdgColor.ShowColor
    picHighlight.BackColor = cdgColor.Color
End Sub

Private Sub picOngoing_Click()
    cdgColor.Color = picOngoing.BackColor
    cdgColor.ShowColor
    picOngoing.BackColor = cdgColor.Color
End Sub

Private Sub picPrinted_Click()
    cdgColor.Color = picPrinted.BackColor
    cdgColor.ShowColor
    picPrinted.BackColor = cdgColor.Color
End Sub

Private Sub picReady_Click()
    cdgColor.Color = picReady.BackColor
    cdgColor.ShowColor
    picReady.BackColor = cdgColor.Color
End Sub

Private Sub picSaved_Click()
    cdgColor.Color = picSaved.BackColor
    cdgColor.ShowColor
    picSaved.BackColor = cdgColor.Color
End Sub

Private Sub picTitleBar_Click()
    cdgColor.Color = picTitleBar.BackColor
    cdgColor.ShowColor
    picTitleBar.BackColor = cdgColor.Color
    Debug.Print cdgColor.Color
End Sub

Private Sub picTitleText_Click()
    cdgColor.Color = picTitleBar.BackColor
    cdgColor.ShowColor
    picTitleText.BackColor = cdgColor.Color
End Sub

Private Sub picUnapproved_Click()
    cdgColor.Color = picUnapproved.BackColor
    cdgColor.ShowColor
    picUnapproved.BackColor = cdgColor.Color
End Sub

Private Sub sstSettings_Click(PreviousTab As Integer)
If PreviousTab <> sstSettings.Tab Then
    If sstSettings.TabCaption(sstSettings.Tab) = "Q-LAB" Then
        msfgDetails_Click
    End If
End If
End Sub

Private Sub txtDetails_DblClick()
    Dim cForms As New ClassForms
    If sstSettings.TabVisible(1) = True Then
        sstSettings.TabVisible(1) = False
        sstSettings.TabVisible(2) = False
        sstSettings.TabVisible(3) = False
        sstSettings.TabVisible(5) = False
        sstSettings.TabVisible(6) = False
    Else
        If cForms.showInputBox("Password", , , , , , True) = "standard" Then
            sstSettings.TabVisible(1) = True
            sstSettings.TabVisible(2) = True
            sstSettings.TabVisible(3) = True
            sstSettings.TabVisible(5) = True
            sstSettings.TabVisible(6) = True
        End If
    End If
End Sub

Private Sub fillcboScheme()
With cboScheme
    .AddItem "Default"
    .AddItem "Blues and Greys"
    .AddItem "Traditional"
    .AddItem "Garden Fresh"
    .AddItem "Vintage"
End With
End Sub

Private Sub fillcboExport()
With cboExport
    .AddItem ""
    .AddItem "Comma Separated Values (CSV)"
    .AddItem "Excel (XLS)"
    .AddItem "Rich Text Format (RTF)"
    .AddItem "HTML"
    .AddItem "Word for Windows (DOC)"
    .AddItem "Text File"
    .AddItem "PDF File"
    .ListIndex = 0
End With
End Sub

Private Sub txtDTPversion_Change()
If Len(txtDTPversion.Text) > 0 Then
    cmdDTPsettings.Enabled = True
Else
    cmdDTPsettings.Enabled = False
End If
End Sub

Private Sub txtQLVersion_Change()
If Len(txtQLVersion.Text) > 0 Then
    cmdQlabSet.Enabled = True
Else
    cmdQlabSet.Enabled = False
End If
End Sub

Private Sub txtVSVersion_Change()
If Len(txtVSVersion.Text) > 0 Then
    cmdVerSaSettings.Enabled = True
Else
    cmdVerSaSettings.Enabled = False
End If
End Sub

Private Sub ListSubDirs(Path)
    On Error Resume Next
    Dim Count, D(), I, DirName      ' Declare variables.
    DirName = Dir(Path, 16)         ' Get first directory name.
    Do While DirName <> ""
        ' A file or directory name was returned
        If DirName <> "." And DirName <> ".." Then
            ' Not a parent or current directory entry so process it
            If GetAttr(Path + DirName) = 16 Then
                ' This is a directory
                If (Count Mod 10) = 0 Then
                    ' Resize the array
                    ReDim Preserve D(Count + 10)
                End If
                Count = Count + 1   ' Increment counter.
                D(Count) = DirName  ' Add directory name to array
            End If
        End If
        DirName = Dir   ' Get another directory name.
    Loop
    For I = 1 To Count
        ' Put each directory's name in the list box.
        List1.AddItem D(I)
        ' The following is the recursive call
        ' Find this directory's sub-directories
        ListSubDirs Path & D(I) & "\"
    Next I
    DoEvents
End Sub

Public Function LoadFileToTB(TxtBox As Object, FilePath As _
   String, Optional Append As Boolean = False) As Boolean
   
'PURPOSE: Loads file specified by FilePath into textcontrol
'(e.g., Text Box, Rich Text Box) specified by TxtBox

'If Append = true, then loaded text is appended to existing
' contents else existing contents are overwritten

'Returns: True if Successful, false otherwise

Dim iFile As Integer
Dim s As String

If Dir(FilePath) = "" Then Exit Function

On Error GoTo errorhandler:
s = TxtBox.Text

iFile = FreeFile
Open FilePath For Input As #iFile
s = Input(LOF(iFile), #iFile)
If Append Then
    TxtBox.Text = TxtBox.Text & s
Else
    TxtBox.Text = s
End If

LoadFileToTB = True

errorhandler:
If iFile > 0 Then Close #iFile

End Function

Private Sub setQLABDetails(Optional setSelected As Boolean = False)
Dim mDef As Object
Dim ctr As Integer
If Not setSelected Then
    For ctr = 0 To File3.ListCount - 1
        If EnableQLab = 1 And Format(File3.List(ctr), ">") = QLab Then
            Set mDef = CreateObject(Replace(QLab, ".DLL", ".ClassDef"))
            File3.Selected(ctr) = True
            txtQLVersion.Text = mDef.Version
            txtQLCompany.Text = mDef.CompanyName
            txtQLComments.Text = mDef.Comments
            FillQlabCommands mDef, cboQlabCommands
            Exit For
        End If
    Next ctr
Else
    If Len(Trim(File3.FileName)) > 0 Then
        Set mDef = CreateObject(Replace(Format(File3.FileName, ">"), ".DLL", ".ClassDef"))
        txtQLVersion.Text = mDef.Version
        txtQLCompany.Text = mDef.CompanyName
        txtQLComments.Text = mDef.Comments
        FillQlabCommands mDef, cboQlabCommands
    End If
End If
End Sub

Private Sub SetQLabValues()
With msfgDetails
    .Cols = 3
    .Rows = 4
    .TextMatrix(0, 0) = "LMS Command"
    .TextMatrix(0, 1) = "QLAB Command"
    .TextMatrix(0, 2) = "LMS Request Field"
    .TextMatrix(1, 0) = "Request"
    .TextMatrix(2, 0) = "Extraction"
    .TextMatrix(3, 0) = "Result"
    .Height = .RowHeightMin * 4
    .ColWidth(0) = .Width * 0.2
    .ColWidth(1) = .Width * 0.4
    .ColWidth(2) = .Width * 0.4
    .Row = 1
    .TextMatrix(1, 1) = FindSetting(WorkStationName, "QLAB", "ReqCommand", "")
    .TextMatrix(1, 2) = FindSetting(WorkStationName, "QLAB", "ReqField", "")
    .TextMatrix(2, 1) = FindSetting(WorkStationName, "QLAB", "ExtCommand", "")
    .TextMatrix(2, 2) = FindSetting(WorkStationName, "QLAB", "ExtField", "")
    .TextMatrix(3, 1) = FindSetting(WorkStationName, "QLAB", "ResCommand", "")
    .TextMatrix(3, 2) = FindSetting(WorkStationName, "QLAB", "ResField", "")
End With
End Sub

Private Sub FillQlabCommands(tQlab As Object, tCbo As ComboBox)
Dim arrTemp() As String
Dim tempStr As String
Dim ctr As Integer
tempStr = Trim(tQlab.GetCommands(True))
If Len(tempStr) > 0 Then
    arrTemp = Split(tempStr, "|")
    tCbo.Clear
    For ctr = 0 To UBound(arrTemp)
        tCbo.AddItem arrTemp(ctr)
    Next ctr
End If
FillReqFields
End Sub

Private Sub FillReqFields()
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("sp_GetRequestMasterCols")
cboCols.Clear
cboCols.AddItem ""
If rstTemp.RecordCount > 0 Then
    With cboCols
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("COLUMN_NAME").Value & ""
            rstTemp.MoveNext
        Loop
    End With
End If
End Sub

Private Sub SetControls()
With msfgDetails
    cboQlabCommands.Visible = True
    cboCols.Visible = True
    .Col = 1
    cboQlabCommands.Move .Left + .CellLeft, .CellTop + .Top, .CellWidth
    cboQlabCommands.Text = .TextMatrix(.Row, .Col)
    .Col = 2
    cboCols.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    findCboIndex cboCols, .TextMatrix(.Row, .Col)
End With
End Sub

Private Sub SaveQLabValues()
With msfgDetails
    UpdateSetting WorkStationName, "QLAB", "ReqCommand", .TextMatrix(1, 1)
    UpdateSetting WorkStationName, "QLAB", "ReqField", .TextMatrix(1, 2)
    UpdateSetting WorkStationName, "QLAB", "ExtCommand", .TextMatrix(2, 1)
    UpdateSetting WorkStationName, "QLAB", "ExtField", .TextMatrix(2, 2)
    UpdateSetting WorkStationName, "QLAB", "ResCommand", .TextMatrix(3, 1)
    UpdateSetting WorkStationName, "QLAB", "ResField", .TextMatrix(3, 2)
End With
End Sub

Private Sub UpdateSetting(WSNAME As String, SetName As String, SetCategory As String, SetValues As String)
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select * from tblabsettings where InstrumentId = '" & WSNAME & "' and setname = '" & SetName & "' and setcategory = '" & SetCategory & "'")
If rstTemp.RecordCount > 0 Then
    myConnection.Execute "Update tblabsettings set SetValues = '" & SetValues & "' where SetCategory = '" & SetCategory & "' and InstrumentID = '" & WSNAME & "' and SetName = '" & SetName & "'"
Else
    myConnection.Execute "Insert Into tblabsettings (InstrumentID, SetName, SetCategory, Setvalues) values('" & WSNAME & "','" & SetName & "','" & SetCategory & "','" & SetValues & "')"
End If
Set rstTemp = Nothing
End Sub

Private Sub cboQlabCommands_Change()
    cboQlabCommands_Click
End Sub

Private Sub cboQlabCommands_Click()
With msfgDetails
    .TextMatrix(.Row, 1) = cboQlabCommands.Text
End With
End Sub

Private Sub FillCBOPaperID()
Dim ctr As Integer
For ctr = 0 To 256
    cboPaperID.AddItem ctr
Next ctr
End Sub

Private Sub findcboPaperID(myvalue As String)
Dim ctr As Integer
Dim mFound As Boolean
Dim tIndex As Integer
mFound = False
With cboPaperID
    For ctr = 0 To .ListCount
        .ListIndex = ctr
        If .Text = myvalue Then
            mFound = True
            tIndex = .ListIndex
            Exit For
        End If
    Next ctr
If mFound Then .ListIndex = tIndex
End With
End Sub
