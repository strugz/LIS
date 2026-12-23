VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "LMS Director"
   ClientHeight    =   8760
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   14250
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8760
   ScaleWidth      =   14250
   StartUpPosition =   2  'CenterScreen
   Begin MSWinsockLib.Winsock wsMain 
      Left            =   13680
      Top             =   120
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   8685
      Left            =   30
      TabIndex        =   6
      Top             =   60
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   15319
      _Version        =   393216
      Style           =   1
      Tabs            =   8
      Tab             =   2
      TabsPerRow      =   10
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
      TabCaption(0)   =   "LabStation Manager"
      TabPicture(0)   =   "frmMain.frx":15162
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(1)=   "imgOnline"
      Tab(0).Control(2)=   "imgOffline"
      Tab(0).Control(3)=   "Label1"
      Tab(0).Control(4)=   "imgLMS"
      Tab(0).Control(5)=   "msfgWS"
      Tab(0).Control(6)=   "cdOpen"
      Tab(0).Control(7)=   "cmdOpenEditor"
      Tab(0).Control(8)=   "txtEditor"
      Tab(0).Control(9)=   "tmrCheckStatus"
      Tab(0).Control(10)=   "txtPassword"
      Tab(0).Control(11)=   "Picture2"
      Tab(0).ControlCount=   12
      TabCaption(1)   =   "iResult"
      TabPicture(1)   =   "frmMain.frx":1517E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtLog"
      Tab(1).Control(1)=   "txtCommand"
      Tab(1).Control(2)=   "chkAutoPrintResult"
      Tab(1).ControlCount=   3
      TabCaption(2)   =   "iNtegration"
      TabPicture(2)   =   "frmMain.frx":1519A
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "Label19"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "Label20"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "tmrIrequest"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).Control(3)=   "chkDirectory"
      Tab(2).Control(3).Enabled=   0   'False
      Tab(2).Control(4)=   "txtDirectory"
      Tab(2).Control(4).Enabled=   0   'False
      Tab(2).Control(5)=   "chkSaveSampleID"
      Tab(2).Control(5).Enabled=   0   'False
      Tab(2).Control(6)=   "txtIntegResult"
      Tab(2).Control(6).Enabled=   0   'False
      Tab(2).Control(7)=   "cmdBrowseResultFolder"
      Tab(2).Control(7).Enabled=   0   'False
      Tab(2).Control(8)=   "cmdIntegRequest"
      Tab(2).Control(8).Enabled=   0   'False
      Tab(2).Control(9)=   "chkUpdateExTbl"
      Tab(2).Control(9).Enabled=   0   'False
      Tab(2).Control(10)=   "chkPdfExport"
      Tab(2).Control(10).Enabled=   0   'False
      Tab(2).Control(11)=   "txtPDFPrintResponse"
      Tab(2).Control(11).Enabled=   0   'False
      Tab(2).ControlCount=   12
      TabCaption(3)   =   "Notification Manager"
      TabPicture(3)   =   "frmMain.frx":151B6
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label3"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).Control(1)=   "tmrNotify"
      Tab(3).Control(1).Enabled=   0   'False
      Tab(3).Control(2)=   "SSTab2"
      Tab(3).Control(2).Enabled=   0   'False
      Tab(3).Control(3)=   "tmrStartDate"
      Tab(3).Control(3).Enabled=   0   'False
      Tab(3).ControlCount=   4
      TabCaption(4)   =   "RSS Server"
      TabPicture(4)   =   "frmMain.frx":151D2
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "RichTextBox1"
      Tab(4).ControlCount=   1
      TabCaption(5)   =   "Section && Template Manager"
      TabPicture(5)   =   "frmMain.frx":151EE
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Label12"
      Tab(5).Control(0).Enabled=   0   'False
      Tab(5).Control(1)=   "Label11"
      Tab(5).Control(1).Enabled=   0   'False
      Tab(5).Control(2)=   "Label21"
      Tab(5).Control(2).Enabled=   0   'False
      Tab(5).Control(3)=   "lblStatus"
      Tab(5).Control(3).Enabled=   0   'False
      Tab(5).Control(4)=   "msfgSection"
      Tab(5).Control(4).Enabled=   0   'False
      Tab(5).Control(5)=   "cboInstrument"
      Tab(5).Control(5).Enabled=   0   'False
      Tab(5).Control(6)=   "cmdTemplateUdt"
      Tab(5).Control(6).Enabled=   0   'False
      Tab(5).Control(7)=   "cboDerived"
      Tab(5).Control(7).Enabled=   0   'False
      Tab(5).Control(8)=   "cmdBCprint"
      Tab(5).Control(8).Enabled=   0   'False
      Tab(5).Control(9)=   "txtSectionCode"
      Tab(5).Control(9).Enabled=   0   'False
      Tab(5).Control(10)=   "txtSectionName"
      Tab(5).Control(10).Enabled=   0   'False
      Tab(5).Control(11)=   "cmdAddSection"
      Tab(5).Control(11).Enabled=   0   'False
      Tab(5).ControlCount=   12
      TabCaption(6)   =   "QLAB"
      TabPicture(6)   =   "frmMain.frx":1520A
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "chkWrite"
      Tab(6).Control(0).Enabled=   0   'False
      Tab(6).Control(1)=   "Command2"
      Tab(6).Control(1).Enabled=   0   'False
      Tab(6).Control(2)=   "txtQlabLoc"
      Tab(6).Control(2).Enabled=   0   'False
      Tab(6).ControlCount=   3
      TabCaption(7)   =   "Web Services"
      TabPicture(7)   =   "frmMain.frx":15226
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "lstHistory"
      Tab(7).Control(0).Enabled=   0   'False
      Tab(7).Control(1)=   "wscDistributer"
      Tab(7).Control(1).Enabled=   0   'False
      Tab(7).Control(2)=   "wscSender(0)"
      Tab(7).Control(2).Enabled=   0   'False
      Tab(7).Control(3)=   "WebServicesSettings"
      Tab(7).Control(3).Enabled=   0   'False
      Tab(7).Control(4)=   "wscWebsock"
      Tab(7).Control(4).Enabled=   0   'False
      Tab(7).Control(5)=   "wscWebsockSender(0)"
      Tab(7).Control(5).Enabled=   0   'False
      Tab(7).Control(6)=   "Picture3"
      Tab(7).Control(6).Enabled=   0   'False
      Tab(7).Control(7)=   "cmdStartWebService"
      Tab(7).Control(7).Enabled=   0   'False
      Tab(7).Control(8)=   "cmdStopWebService"
      Tab(7).Control(8).Enabled=   0   'False
      Tab(7).Control(9)=   "cmdCreateDataBase"
      Tab(7).Control(9).Enabled=   0   'False
      Tab(7).Control(10)=   "wskIREPORT"
      Tab(7).Control(10).Enabled=   0   'False
      Tab(7).Control(11)=   "wskIreportClient"
      Tab(7).Control(11).Enabled=   0   'False
      Tab(7).Control(12)=   "wscSender2(0)"
      Tab(7).Control(12).Enabled=   0   'False
      Tab(7).ControlCount=   13
      Begin MSWinsockLib.Winsock wscSender2 
         Index           =   0
         Left            =   -73530
         Top             =   810
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         LocalPort       =   80
      End
      Begin MSWinsockLib.Winsock wskIreportClient 
         Left            =   -73980
         Top             =   1230
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin MSWinsockLib.Winsock wskIREPORT 
         Left            =   -73980
         Top             =   810
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.TextBox txtPDFPrintResponse 
         Height          =   315
         Left            =   150
         TabIndex        =   92
         Top             =   3270
         Width           =   4155
      End
      Begin VB.CheckBox chkPdfExport 
         Caption         =   "Export PDF (PDFPrint.exe)"
         Height          =   225
         Left            =   150
         TabIndex        =   91
         Top             =   2910
         Width           =   2595
      End
      Begin VB.CommandButton cmdCreateDataBase 
         Caption         =   "Page Creator"
         Height          =   615
         Left            =   -69600
         TabIndex        =   89
         Top             =   5610
         Width           =   2715
      End
      Begin VB.CommandButton cmdStopWebService 
         Caption         =   "Stop Web Service"
         Enabled         =   0   'False
         Height          =   615
         Left            =   -69600
         TabIndex        =   88
         Top             =   5010
         Width           =   2715
      End
      Begin VB.CommandButton cmdStartWebService 
         Caption         =   "Start Web Service"
         Height          =   615
         Left            =   -69600
         TabIndex        =   87
         Top             =   4380
         Width           =   2715
      End
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   4515
         Left            =   -66840
         ScaleHeight     =   4485
         ScaleWidth      =   5925
         TabIndex        =   77
         Top             =   3810
         Width           =   5955
         Begin VB.CheckBox chkWebSockMsgMask 
            Caption         =   "Mask Message"
            Height          =   210
            Left            =   3270
            TabIndex        =   90
            Top             =   780
            Width           =   2655
         End
         Begin VB.TextBox txtWbsockTest 
            Height          =   435
            Left            =   30
            TabIndex        =   86
            Top             =   3960
            Width           =   4515
         End
         Begin VB.CommandButton cmdWebsockStop 
            Caption         =   "Stop Websocket Service"
            Height          =   615
            Left            =   30
            TabIndex        =   85
            Top             =   2940
            Width           =   5865
         End
         Begin VB.CommandButton cmdWebsockSave 
            Caption         =   "Save "
            Height          =   525
            Left            =   30
            TabIndex        =   84
            Top             =   1110
            Width           =   5865
         End
         Begin VB.TextBox txtWebsockPort 
            Height          =   315
            Left            =   420
            TabIndex        =   82
            Top             =   600
            Width           =   2655
         End
         Begin VB.CommandButton cmdWebsockStart 
            Caption         =   "Start Websocket Service"
            Height          =   615
            Left            =   30
            TabIndex        =   81
            Top             =   2340
            Width           =   5865
         End
         Begin VB.CheckBox chkWebSockAutostart 
            Caption         =   "Autostart Websocket Service"
            Height          =   210
            Left            =   3270
            TabIndex        =   80
            Top             =   510
            Width           =   2655
         End
         Begin VB.CommandButton cmdSend 
            Caption         =   "Send Message"
            Enabled         =   0   'False
            Height          =   435
            Left            =   4560
            TabIndex        =   78
            Top             =   3960
            Width           =   1365
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "Port:"
            Height          =   210
            Left            =   60
            TabIndex        =   83
            Top             =   660
            Width           =   330
         End
         Begin VB.Label Label22 
            Alignment       =   2  'Center
            BackColor       =   &H000040C0&
            Caption         =   "Websocket Settings"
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
            Height          =   450
            Left            =   0
            TabIndex        =   79
            Top             =   0
            Width           =   5940
         End
      End
      Begin VB.CommandButton cmdAddSection 
         Caption         =   "Add Section"
         Enabled         =   0   'False
         Height          =   405
         Left            =   -62400
         TabIndex        =   75
         Top             =   1770
         Width           =   1485
      End
      Begin VB.TextBox txtSectionName 
         Height          =   315
         Left            =   -64680
         TabIndex        =   74
         Top             =   1410
         Width           =   3765
      End
      Begin VB.TextBox txtSectionCode 
         Height          =   315
         Left            =   -64680
         MaxLength       =   4
         TabIndex        =   73
         Top             =   1050
         Width           =   3765
      End
      Begin VB.CommandButton cmdBCprint 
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
         Left            =   -72990
         TabIndex        =   70
         Top             =   3420
         Width           =   345
      End
      Begin VB.ComboBox cboDerived 
         Height          =   315
         ItemData        =   "frmMain.frx":15242
         Left            =   -74190
         List            =   "frmMain.frx":1524C
         Style           =   2  'Dropdown List
         TabIndex        =   69
         Top             =   3120
         Width           =   1575
      End
      Begin VB.CheckBox chkUpdateExTbl 
         Caption         =   "Update Database Export Table"
         Height          =   225
         Left            =   150
         TabIndex        =   68
         Top             =   2550
         Width           =   3225
      End
      Begin VB.CommandButton cmdIntegRequest 
         Caption         =   "..."
         Height          =   315
         Left            =   10140
         TabIndex        =   66
         Top             =   1230
         Width           =   345
      End
      Begin VB.CommandButton cmdBrowseResultFolder 
         Caption         =   "..."
         Height          =   315
         Left            =   10170
         TabIndex        =   65
         Top             =   2130
         Width           =   345
      End
      Begin VB.TextBox txtIntegResult 
         Enabled         =   0   'False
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
         Left            =   2340
         TabIndex        =   64
         Text            =   "\"
         Top             =   2130
         Width           =   7815
      End
      Begin VB.CheckBox chkSaveSampleID 
         Caption         =   "Save Approved Sample ID"
         Height          =   225
         Left            =   150
         TabIndex        =   63
         Top             =   2190
         Width           =   3225
      End
      Begin MSWinsockLib.Winsock wscWebsockSender 
         Index           =   0
         Left            =   -74400
         Top             =   1230
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         LocalPort       =   80
      End
      Begin MSWinsockLib.Winsock wscWebsock 
         Left            =   -74820
         Top             =   1230
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         LocalPort       =   80
      End
      Begin VB.CheckBox chkAutoPrintResult 
         Caption         =   "Auto Print Instrument Result"
         Height          =   225
         Left            =   -74850
         TabIndex        =   56
         Top             =   8310
         Visible         =   0   'False
         Width           =   2355
      End
      Begin VB.PictureBox WebServicesSettings 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   4515
         Left            =   -74850
         ScaleHeight     =   4485
         ScaleWidth      =   7965
         TabIndex        =   46
         Top             =   3810
         Width           =   7995
         Begin RichTextLib.RichTextBox rtbFooter 
            Height          =   1965
            Left            =   1350
            TabIndex        =   60
            Top             =   2010
            Width           =   3825
            _ExtentX        =   6747
            _ExtentY        =   3466
            _Version        =   393217
            Appearance      =   0
            TextRTF         =   $"frmMain.frx":15257
         End
         Begin VB.ComboBox cboLWP 
            Height          =   330
            Left            =   1350
            Style           =   2  'Dropdown List
            TabIndex        =   58
            Top             =   1290
            Width           =   3855
         End
         Begin VB.CheckBox chkWebAutoStart 
            Caption         =   "Autostart Web Service"
            Height          =   210
            Left            =   1350
            TabIndex        =   55
            Top             =   1710
            Width           =   3825
         End
         Begin VB.TextBox txtHomeDirectory 
            Height          =   315
            Left            =   1320
            TabIndex        =   54
            Top             =   2610
            Visible         =   0   'False
            Width           =   3855
         End
         Begin VB.CommandButton cmdSaveWebSettings 
            Caption         =   "Save "
            Height          =   375
            Left            =   1350
            TabIndex        =   52
            Top             =   4050
            Width           =   3855
         End
         Begin VB.TextBox txtPort 
            Height          =   315
            Left            =   1350
            TabIndex        =   51
            Top             =   930
            Width           =   3855
         End
         Begin VB.TextBox txtMaxConnection 
            Height          =   315
            Left            =   1350
            TabIndex        =   50
            Top             =   570
            Width           =   3855
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Server Footer:"
            Height          =   210
            Left            =   270
            TabIndex        =   59
            Top             =   2010
            Width           =   1050
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Default LWP:"
            Height          =   210
            Left            =   390
            TabIndex        =   57
            Top             =   1320
            Width           =   930
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Home Directory:"
            Height          =   210
            Left            =   90
            TabIndex        =   53
            Top             =   2700
            Visible         =   0   'False
            Width           =   1155
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Port:"
            Height          =   210
            Left            =   990
            TabIndex        =   49
            Top             =   990
            Width           =   330
         End
         Begin VB.Label Label14 
            Alignment       =   2  'Center
            BackColor       =   &H00C00000&
            Caption         =   "Web Server Settings"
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
            Height          =   450
            Left            =   0
            TabIndex        =   48
            Top             =   0
            Width           =   7980
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Max Connection:"
            Height          =   210
            Left            =   120
            TabIndex        =   47
            Top             =   630
            Width           =   1200
         End
      End
      Begin VB.TextBox txtQlabLoc 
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
         Left            =   -73170
         TabIndex        =   42
         Text            =   ".\"
         Top             =   960
         Width           =   8025
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Command2"
         Height          =   555
         Left            =   -74730
         TabIndex        =   44
         Top             =   1770
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CheckBox chkWrite 
         Caption         =   "Write to directory"
         Height          =   225
         Left            =   -74820
         TabIndex        =   43
         Top             =   1020
         Width           =   2505
      End
      Begin VB.CommandButton cmdTemplateUdt 
         Caption         =   "Update Template"
         Height          =   330
         Left            =   -74490
         TabIndex        =   41
         Top             =   2400
         Width           =   1545
      End
      Begin VB.ComboBox cboInstrument 
         Height          =   315
         Left            =   -74430
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   2070
         Width           =   1575
      End
      Begin RichTextLib.RichTextBox RichTextBox1 
         Height          =   4245
         Left            =   -74550
         TabIndex        =   37
         Top             =   1170
         Width           =   9555
         _ExtentX        =   16854
         _ExtentY        =   7488
         _Version        =   393217
         Enabled         =   -1  'True
         TextRTF         =   $"frmMain.frx":152D9
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   765
         Left            =   -69210
         ScaleHeight     =   735
         ScaleWidth      =   8235
         TabIndex        =   30
         Top             =   7830
         Width           =   8265
         Begin VB.Timer tmrUptime 
            Interval        =   1000
            Left            =   7800
            Top             =   0
         End
         Begin VB.Label lblServer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "-----"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   225
            Left            =   60
            TabIndex        =   67
            Top             =   480
            Width           =   225
         End
         Begin VB.Label lblDatabase 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "-----"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   240
            Left            =   60
            TabIndex        =   36
            Top             =   270
            Width           =   300
         End
         Begin VB.Label lbldbVersion 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Database:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0C0C0&
            Height          =   285
            Left            =   60
            TabIndex        =   35
            Top             =   30
            Width           =   1170
         End
         Begin VB.Label lblUptime 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "System Uptime"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   5760
            TabIndex        =   34
            Top             =   390
            Width           =   1170
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "System Uptime:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   5730
            TabIndex        =   33
            Top             =   30
            Width           =   1815
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Last System Shutdown:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2850
            TabIndex        =   32
            Top             =   30
            Width           =   2745
         End
         Begin VB.Label lblLastShutdown 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Last System Shutdown"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   2880
            TabIndex        =   31
            Top             =   420
            Width           =   1815
         End
         Begin VB.Shape Shape1 
            BorderStyle     =   0  'Transparent
            FillColor       =   &H00C00000&
            FillStyle       =   0  'Solid
            Height          =   855
            Left            =   0
            Top             =   -60
            Width           =   2775
         End
      End
      Begin VB.Timer tmrStartDate 
         Interval        =   1000
         Left            =   -70380
         Top             =   1290
      End
      Begin TabDlg.SSTab SSTab2 
         Height          =   6825
         Left            =   -74820
         TabIndex        =   17
         Top             =   1740
         Width           =   13845
         _ExtentX        =   24421
         _ExtentY        =   12039
         _Version        =   393216
         Style           =   1
         Tabs            =   2
         TabHeight       =   520
         TabCaption(0)   =   "Notifications"
         TabPicture(0)   =   "frmMain.frx":1535B
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "msfgNotification"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Picture1"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).ControlCount=   2
         TabCaption(1)   =   "Archive"
         TabPicture(1)   =   "frmMain.frx":15377
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "msfgArchive"
         Tab(1).ControlCount=   1
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   6195
            Left            =   120
            ScaleHeight     =   6165
            ScaleWidth      =   4335
            TabIndex        =   20
            Top             =   480
            Width           =   4365
            Begin VB.CommandButton cmdCancel 
               Caption         =   "Cancel"
               Height          =   375
               Left            =   1950
               TabIndex        =   28
               Top             =   5130
               Width           =   1095
            End
            Begin VB.TextBox txtNotificationID 
               Height          =   315
               Left            =   240
               TabIndex        =   26
               Top             =   5010
               Visible         =   0   'False
               Width           =   1815
            End
            Begin VB.CommandButton cmdSaveN 
               Caption         =   "Save"
               Height          =   375
               Left            =   3120
               TabIndex        =   5
               Top             =   5130
               Width           =   1095
            End
            Begin VB.TextBox txtReceiver 
               Height          =   345
               Left            =   1020
               MaxLength       =   30
               TabIndex        =   2
               Top             =   930
               Width           =   3195
            End
            Begin VB.TextBox txtMessage 
               Height          =   2745
               Left            =   240
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   4
               Top             =   2250
               Width           =   3975
            End
            Begin VB.TextBox txtSubject 
               Height          =   345
               Left            =   240
               MaxLength       =   30
               TabIndex        =   3
               Top             =   1620
               Width           =   3975
            End
            Begin MSComCtl2.DTPicker dtStart 
               Height          =   345
               Left            =   1020
               TabIndex        =   0
               Top             =   120
               Width           =   2145
               _ExtentX        =   3784
               _ExtentY        =   609
               _Version        =   393216
               CustomFormat    =   "MM/dd/yyyy HH:mm:ss"
               Format          =   88408067
               CurrentDate     =   42209
            End
            Begin MSComCtl2.DTPicker dtEnd 
               Height          =   345
               Left            =   1020
               TabIndex        =   1
               Top             =   510
               Width           =   2145
               _ExtentX        =   3784
               _ExtentY        =   609
               _Version        =   393216
               CustomFormat    =   "MM/dd/yyyy HH:mm:ss"
               Format          =   88408067
               CurrentDate     =   42209
            End
            Begin VB.Label lblCounter 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               Caption         =   "00:00:00"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   3270
               TabIndex        =   29
               Top             =   360
               Width           =   885
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "Receiver:"
               Height          =   210
               Left            =   270
               TabIndex        =   25
               Top             =   990
               Width           =   690
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Message:"
               Height          =   210
               Left            =   270
               TabIndex        =   24
               Top             =   2010
               Width           =   705
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Subject:"
               Height          =   210
               Left            =   270
               TabIndex        =   23
               Top             =   1380
               Width           =   585
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "End Date:"
               Height          =   210
               Left            =   270
               TabIndex        =   22
               Top             =   570
               Width           =   690
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Start Date:"
               Height          =   210
               Left            =   210
               TabIndex        =   21
               Top             =   180
               Width           =   765
            End
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgNotification 
            Height          =   6135
            Left            =   4710
            TabIndex        =   19
            Top             =   510
            Width           =   9015
            _ExtentX        =   15901
            _ExtentY        =   10821
            _Version        =   393216
            BackColor       =   16777215
            FixedCols       =   0
            BackColorFixed  =   12615680
            ForeColorFixed  =   16777215
            GridColor       =   -2147483632
            AllowBigSelection=   0   'False
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            GridLinesFixed  =   1
            SelectionMode   =   1
            PictureType     =   1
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
            _Band(0).Cols   =   2
            _Band(0).GridLinesBand=   0
            _Band(0).TextStyleBand=   0
            _Band(0).TextStyleHeader=   0
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgArchive 
            Height          =   5685
            Left            =   -74700
            TabIndex        =   27
            Top             =   720
            Width           =   13245
            _ExtentX        =   23363
            _ExtentY        =   10028
            _Version        =   393216
            BackColor       =   16777215
            FixedCols       =   0
            BackColorFixed  =   12615680
            ForeColorFixed  =   16777215
            GridColor       =   -2147483632
            AllowBigSelection=   0   'False
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            GridLinesFixed  =   1
            SelectionMode   =   1
            PictureType     =   1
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
            _Band(0).Cols   =   2
            _Band(0).GridLinesBand=   0
            _Band(0).TextStyleBand=   0
            _Band(0).TextStyleHeader=   0
         End
      End
      Begin VB.TextBox txtDirectory 
         Enabled         =   0   'False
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
         Left            =   1650
         TabIndex        =   16
         Text            =   ".\"
         Top             =   1230
         Width           =   8475
      End
      Begin VB.CheckBox chkDirectory 
         Caption         =   "Check Directory"
         Height          =   225
         Left            =   150
         TabIndex        =   15
         Top             =   1260
         Width           =   3255
      End
      Begin VB.Timer tmrIrequest 
         Enabled         =   0   'False
         Interval        =   5000
         Left            =   10260
         Top             =   1230
      End
      Begin VB.Timer tmrNotify 
         Interval        =   1000
         Left            =   -70800
         Top             =   1290
      End
      Begin VB.TextBox txtPassword 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   -72510
         PasswordChar    =   "*"
         TabIndex        =   14
         Top             =   8250
         Width           =   3165
      End
      Begin VB.Timer tmrCheckStatus 
         Interval        =   3000
         Left            =   -65190
         Top             =   8160
      End
      Begin VB.TextBox txtCommand 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   -74880
         TabIndex        =   8
         Top             =   7800
         Visible         =   0   'False
         Width           =   13935
      End
      Begin VB.TextBox txtEditor 
         Height          =   315
         Left            =   -73500
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   7830
         Width           =   3255
      End
      Begin VB.CommandButton cmdOpenEditor 
         Caption         =   "..."
         Height          =   315
         Left            =   -70200
         TabIndex        =   9
         Top             =   7830
         Width           =   885
      End
      Begin MSComDlg.CommonDialog cdOpen 
         Left            =   -66390
         Top             =   7800
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgWS 
         Height          =   6195
         Left            =   -74820
         TabIndex        =   12
         Top             =   720
         Width           =   13815
         _ExtentX        =   24368
         _ExtentY        =   10927
         _Version        =   393216
         BackColor       =   16777215
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         GridColor       =   -2147483632
         AllowBigSelection=   0   'False
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
         PictureType     =   1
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
         _Band(0).Cols   =   2
         _Band(0).GridLinesBand=   0
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgSection 
         Height          =   6945
         Left            =   -74730
         TabIndex        =   38
         Top             =   1020
         Width           =   8750
         _ExtentX        =   15425
         _ExtentY        =   12250
         _Version        =   393216
         BackColor       =   16777215
         FixedCols       =   0
         RowHeightMin    =   330
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         GridColor       =   -2147483632
         AllowBigSelection=   0   'False
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
         PictureType     =   1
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
         _Band(0).Cols   =   2
         _Band(0).GridLinesBand=   1
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
      Begin MSWinsockLib.Winsock wscSender 
         Index           =   0
         Left            =   -74400
         Top             =   810
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         LocalPort       =   80
      End
      Begin MSWinsockLib.Winsock wscDistributer 
         Left            =   -74820
         Top             =   810
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
         LocalPort       =   80
      End
      Begin VB.ListBox lstHistory 
         Height          =   2985
         ItemData        =   "frmMain.frx":15393
         Left            =   -74850
         List            =   "frmMain.frx":15395
         MultiSelect     =   2  'Extended
         TabIndex        =   45
         Top             =   780
         Width           =   13905
      End
      Begin RichTextLib.RichTextBox txtLog 
         Height          =   6915
         Left            =   -74880
         TabIndex        =   7
         Top             =   810
         Width           =   13935
         _ExtentX        =   24580
         _ExtentY        =   12197
         _Version        =   393217
         ReadOnly        =   -1  'True
         ScrollBars      =   2
         TextRTF         =   $"frmMain.frx":15397
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "lblStatus"
         ForeColor       =   &H000000C0&
         Height          =   210
         Left            =   -64650
         TabIndex        =   76
         Top             =   1860
         Width           =   615
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Section Name:"
         Height          =   210
         Left            =   -65760
         TabIndex        =   72
         Top             =   1440
         Width           =   1035
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Section Code:"
         Height          =   210
         Left            =   -65730
         TabIndex        =   71
         Top             =   1080
         Width           =   1005
      End
      Begin VB.Label Label20 
         Caption         =   "Results"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   150
         TabIndex        =   62
         Top             =   1890
         Width           =   1185
      End
      Begin VB.Label Label19 
         Caption         =   "Requests"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   150
         TabIndex        =   61
         Top             =   990
         Width           =   1185
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Section && Template Manager "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   -74700
         TabIndex        =   39
         Top             =   570
         Width           =   4080
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "NOTIFICATION MANAGER"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   -74760
         TabIndex        =   18
         Top             =   1320
         Width           =   7125
      End
      Begin VB.Image imgLMS 
         Height          =   240
         Left            =   -66570
         Picture         =   "frmMain.frx":15417
         Top             =   8280
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "REMOTE VIEWER PASSWORD:"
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
         Left            =   -74910
         TabIndex        =   13
         Top             =   8310
         Width           =   2310
      End
      Begin VB.Image imgOffline 
         Height          =   240
         Left            =   -67050
         Picture         =   "frmMain.frx":159A1
         Top             =   8280
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image imgOnline 
         Height          =   240
         Left            =   -67650
         Picture         =   "frmMain.frx":15F2B
         Top             =   8250
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "REMOTE VIEWER:"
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
         Left            =   -74910
         TabIndex        =   11
         Top             =   7890
         Width           =   1350
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WorkStationName As String
Private Const myKey = "3BlindMice"
Private Blowfish As New clsBlowfish
Private ProcData As Object
Private Processing As Boolean
Private ServerLoginTime As String

Private mMaxCurrentProcesses As Integer
Private mPort As Long
Private ReceivedString() As String

Private Declare Function ShellExecute Lib "shell32.dll" Alias _
    "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As _
    String, ByVal lpFile As String, ByVal lpParameters As String, _
    ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
    
    
    
Private Type BrowseInfo
    lngHwnd        As Long
    pIDLRoot       As Long
    pszDisplayName As Long
    lpszTitle      As Long
    ulFlags        As Long
    lpfnCallback   As Long
    lParam         As Long
    iImage         As Long
End Type

Private Const BIF_RETURNONLYFSDIRS = 1
Private Const MAX_PATH = 260

Private Declare Sub CoTaskMemFree Lib "ole32.dll" _
    (ByVal hMem As Long)

Private Declare Function lstrcat Lib "kernel32" _
   Alias "lstrcatA" (ByVal lpString1 As String, _
   ByVal lpString2 As String) As Long
   
Private Declare Function SHBrowseForFolder Lib "shell32" _
   (lpbi As BrowseInfo) As Long
   
Private Declare Function SHGetPathFromIDList Lib "shell32" _
   (ByVal pidList As Long, ByVal lpBuffer As String) As Long

Private SectionSave As Boolean
Public AutoRunPdfPrint As Boolean

Private Sub cboDerived_Change()
cboDerived_Click
End Sub

Private Sub cboDerived_Click()
Dim tempStr As String
With msfgSection
    If .TextMatrix(.Row, 5) <> cboDerived.Text And SectionSave Then
        If cboDerived.Text = "YES" Then
            tempStr = "'1'"
        Else
            tempStr = "'0'"
        End If
        myConnection.Execute "Update tbLabSection set SectionShowSI = " & tempStr & " where Sectionid = '" & .TextMatrix(.Row, 7) & "'"
    End If
    .TextMatrix(.Row, 5) = cboDerived.Text
End With
End Sub

Private Sub cboInstrument_Change()
    cboInstrument_Click
End Sub

Private Sub cboInstrument_Click()
With msfgSection
.TextMatrix(.Row, 2) = cboInstrument.Text
End With
End Sub

Private Sub chkAutoPrintResult_Click()
    SaveSetting "LMSDirector", "iResult", "AutoPrint", chkAutoPrintResult.Value
End Sub

Private Sub chkDirectory_Click()
If chkDirectory.Value = 1 Then
    tmrIrequest.Enabled = True
    tmrIrequest_Timer
Else
    tmrIrequest.Enabled = False
End If
SaveSetting "LMSDirector", "iRequest", "CheckDirectory", chkDirectory.Value
End Sub

Private Sub chkPdfExport_Click()
If chkPdfExport.Value = 1 Then
    SaveSetting "LMSDirector", "iResult", "RunPDFPrint", "1"
Else
    SaveSetting "LMSDirector", "iResult", "RunPDFPrint", "0"
End If
End Sub

Private Sub chkSaveSampleID_Click()
    SaveSetting "LMSDirector", "ResultMonitor", "SaveFile", chkSaveSampleID.Value
End Sub

Private Sub chkUpdateExTbl_Click()
    SaveSetting "LMSDirector", "ResultMonitor", "UpdateExportTable", chkUpdateExTbl.Value
End Sub

Private Sub chkWrite_Click()
    SaveSetting "LMSDirector", "QLAB", "WriteToFolder", chkWrite.Value
End Sub

Private Sub cmdAddSection_Click()
If MsgBox("Are you sure you to add section?", vbYesNo + vbQuestion + vbDefaultButton2, "Add Section") = vbYes Then
    myConnection.Execute "Insert Into tbLabSection(SectionID, SectionName, SECTIONCODE) values(isnull((select max(SECTIONID)+1 from tblabsection),1), '" & txtSectionName.Text & "','" & txtSectionCode.Text & "')"
    txtSectionName.Text = ""
    txtSectionCode.Text = ""
    cmdAddSection.Enabled = False
    LoadSection
    lblStatus.Caption = ""
End If
End Sub

Private Sub cmdBCprint_Click()
Dim tempStr As String
    tempStr = SelectBarcode
    msfgSection.TextMatrix(msfgSection.Row, 6) = tempStr
    myConnection.Execute "Update tbLabSection set SectionBCPrint = '" & tempStr & "' where Sectionid = '" & msfgSection.TextMatrix(msfgSection.Row, 7) & "'"

End Sub

Private Sub cmdBrowseResultFolder_Click()
Dim tempStr As String
tempStr = BrowseForFolder(Me.hWnd, "Browse for Results Folder")
If Len(Trim(tempStr)) = 0 Then
    If Len(Trim(txtIntegResult.Text)) > 0 Then
        tempStr = txtIntegResult.Text
    Else
        tempStr = ".\"
    End If
Else
    tempStr = tempStr & "\"
End If
txtIntegResult.Text = tempStr
End Sub

Private Sub cmdCreateDataBase_Click()
DoEvents
LMSWS.OpenSiteEditor wscDistributer.LocalIP, wscDistributer.LocalPort
End Sub

Private Sub cmdIntegRequest_Click()
txtDirectory.Text = BrowseForFolder(Me.hWnd, "Browse for Requests Folder") & "\"
End Sub

Private Sub cmdOpenEditor_Click()
With cdOpen
    .DialogTitle = "Open Editor"
    If txtEditor.Text = "VIEWER NOT FOUND..." Then
        .InitDir = Environ("ProgramFiles")
    Else
        .InitDir = Left(txtEditor.Text, Len(txtEditor.Text) - 13)
    End If
    .Filter = "tvnviewer.exe|tvnviewer.exe"
    .ShowOpen
    If Len(cdOpen.FileName) > 0 Then
        txtEditor.Text = cdOpen.FileName
        SaveSetting "LMSDirector", "RemoteViewer", "FILENAME", txtEditor.Text
    End If
End With
End Sub

Private Sub RefreshWS(ReloadWS As Boolean, Optional PingWS As Boolean = False)
    If ReloadWS Then
        LoadWS PingWS
    Else
        setWSIcons PingWS
    End If
    SendWSRequest "WSSTATUS" & "|" & wsMain.LocalHostName & "|ALL"
End Sub

Private Sub cmdSaveWebSettings_Click()
    SaveWebServicesSettings
End Sub

Private Sub cmdSend_Click()
WebSocketSend txtWbsockTest.Text, "TEXT"
txtWbsockTest.Text = ""
End Sub

Private Sub WebSocketSend(mMsg As String, Optional mOpCode As String = "TEXT")
Dim ctr As Integer
Dim arrTemp() As String
Dim strSampleID As String
Dim arrSampleID() As String
Dim hasMultipleSampleID As Boolean
Dim ctr2 As Integer
Dim tempStr As String
hasMultipleSampleID = False
If InStr(1, mMsg, "|") > 0 Then
    arrTemp = Split(mMsg, "|")
    If Trim(arrTemp(0)) = "RFSSRC2" Then
        strSampleID = arrTemp(5)
        If InStr(1, strSampleID, "^") > 0 Then
            arrSampleID = Split(strSampleID, "^")
            hasMultipleSampleID = True
        End If
    End If
End If
If Not cmdWebsockStart.Enabled Then
    For ctr = 0 To wscWebsockSender.Count - 1
        If wscWebsockSender(ctr).State = 7 Then
            If hasMultipleSampleID Then
                For ctr2 = 0 To UBound(arrSampleID)
                    tempStr = arrTemp(0) & "|" & arrTemp(1) & "|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|" & arrSampleID(ctr2) & "|1"
                    wscWebsockSender(ctr).SendData SetBaseFrame(tempStr, Val(GetSetting("iResultMon", "WebSocketMsgMask", "MessageMask", "0")), mOpCode)
                Next ctr2
            Else
                wscWebsockSender(ctr).SendData SetBaseFrame(mMsg, Val(GetSetting("iResultMon", "WebSocketMsgMask", "MessageMask", "0")), mOpCode)
            End If
        End If
    Next ctr
End If
End Sub

Private Sub cmdStartWebService_Click()
    StartWebService
End Sub

Private Sub cmdStopWebService_Click()
    StopWebService
End Sub

Private Sub cmdTemplateUdt_Click()
Dim ContinueSave As Boolean
ContinueSave = False
With msfgSection
    If Val(.TextMatrix(.Row, 4)) > 0 Then
        If MsgBox(Val(.TextMatrix(.Row, 4)) & " Test Items Found for " & .TextMatrix(.Row, 1) & "." & vbCrLf & _
            "Do you want to continue?", vbQuestion + vbYesNo, "Template Update") = vbYes Then
            ContinueSave = True
        End If
    Else
        If MsgBox("Are you sure you want to continue?", vbQuestion + vbYesNo, "Template Update") = vbYes Then
            ContinueSave = True
        End If
    End If
    If ContinueSave Then
        myConnection.Execute "sp_DTools_TemplateUpdate '" & .TextMatrix(.Row, 2) & "','" & .TextMatrix(.Row, 0) & "'"
        MsgBox "Update Successful.", vbInformation + vbOKOnly, "Template Update"
        LoadSection
    End If
End With
End Sub

Private Sub cmdWebsockSave_Click()
    SaveWebsockSettings
End Sub

Private Sub cmdWebsockStart_Click()
    StartWebsocketService
End Sub

Private Sub cmdWebsockStop_Click()
    StopWebsocketService
End Sub

Private Sub Command2_Click()
Dim ctr As Integer
Dim qlabloc As String
    qlabloc = Trim(GetSetting("LMSDirector", "QLAB", "FolderLocation", ".\"))
    If Right(qlabloc, 1) <> "\" Then
        qlabloc = qlabloc & "\"
    End If
    For ctr = 0 To 9
        WriteToFile "TEST", qlabloc & "Screen" & String(2 - Len(Trim(CStr(ctr))), "0") & ctr, "file.txt"
    Next ctr
End Sub

Private Sub Form_Load()
    Me.Caption = "LMS Director" & " v." & app.Major & "." & app.Minor & "." & app.Revision
    Set fsoFiles = CreateObject("Scripting.FileSystemObject")
    lblStatus.Caption = ""
    SSTab1.TabVisible(4) = False
    DisableCloseButton Me
    CreateLogDir
    SectionSave = True
    txtLog.BackColor = vbBlack
    If Len(Dir(app.Path & "\PDFPrint.exe")) > 0 Then
        chkPdfExport.Enabled = True
        AutoRunPdfPrint = Val(GetSetting("LMSDirector", "iResult", "RunPDFPrint", "0"))
    Else
        chkPdfExport.Enabled = False
        AutoRunPdfPrint = False
    End If
    txtLog.Height = 7365
    displayresults app.Title
    displayresults "VERSION: " & app.Major & "." & app.Minor & "." & app.Revision
    displayresults "Marsman Drysdale Medical Products, Inc."
    displayresults "=======================================" & vbCrLf
    OpenWSBroadcast
    OpenConnection
    InitPlugins
    If AutoRunPdfPrint Then
        wskIREPORT.LocalPort = "1010"
        wskIREPORT.Listen
        chkPdfExport.Value = 1
        TerminateProcess "PDFPrint.exe"
        Shell app.Path & "\PDFPrint.exe connect=" & DBServer & "," & DBUserName & "," & DBPassword & "," & DBDatabase & "," & DBSSPI & "," & DBPROVIDER, vbNormalFocus
        Shell app.Path & "\PDFPrint.exe HWNDSOURCE=" & txtPDFPrintResponse.hWnd
    End If
    GetDBStatus
    If isDBconnected Then
        lbldbVersion.Caption = "DB Version: " & GetDBVersion
        If SetPlugin Then
            With ProcData
                Set .Receiver = Me
                .ObjName = "ProcData"
                .SetConnection = myConnection
            End With
            Processing = True
            ProcData.StartProcess
            Processing = False
        End If
        LoadWS
        RefreshWS True, False
    End If
    If Len(Dir(Environ("ProgramFiles") & "\TightVNC\tvnviewer.exe")) > 0 Then
        txtEditor.Text = GetSetting("LMSDirector", "RemoteViewer", "FILENAME", Environ("ProgramFiles") & "\TightVNC\tvnviewer.exe")
        SaveSetting "LMSDirector", "RemoteViewer", "FILENAME", txtEditor.Text
    Else
        If GetSetting("LMSDirector", "RemoteViewer", "FILENAME", "") = "" Then
            txtEditor.Text = "VIEWER NOT FOUND..."
        Else
            txtEditor.Text = GetSetting("LMSDirector", "RemoteViewer", "FILENAME", "")
        End If
    End If
    txtPassword.Text = GetSetting("LMSDirector", "RemoteViewer", "Setting", "")
    chkDirectory.Value = Val(GetSetting("LMSDirector", "iRequest", "CheckDirectory", "0"))
    txtDirectory.Text = GetSetting("LMSDirector", "iRequest", "Directory", app.Path & "\")
    chkAutoPrintResult.Value = GetSetting("LMSDirector", "iResult", "AutoPrint", 0)
    
    txtIntegResult.Text = GetSetting("LMSDirector", "ResultMonitor", "Directory", "\")
    chkSaveSampleID.Value = Val(GetSetting("LMSDirector", "ResultMonitor", "SaveFile", "0"))
    chkUpdateExTbl.Value = Val(GetSetting("LMSDirector", "ResultMonitor", "UpdateExportTable", "0"))
    
    If chkDirectory.Value = 1 Then
        tmrIrequest_Timer
    End If
    NMClear
    NMLoadLists
    NMLoadArchive
    lblLastShutdown.Caption = GetLastShutDown
    ServerLoginTime = getServerLogin
    SetUptime
    If GetSetting("LMSDirector", "iResult", "Initialize", "0") = "0" Then
        myConnection.Execute "sp_LabBuffer_Create"
        SaveSetting "LMSDirector", "iResult", "Initialize", "1"
    End If
    LoadSection
    chkWrite.Value = Val(GetSetting("LMSDirector", "QLAB", "WriteToFolder", 0))
    txtQlabLoc.Text = GetSetting("LMSDirector", "QLAB", "FolderLocation", ".\")
    InitPlugins
    LoadLWP LMSWS.GetLWP
    LoadWebServicesSettings
    LoadWebsockSettings
'    On Error Resume Next
'    RichTextBox1.Text = Inet1.OpenURL("http://www.gmanetwork.com/news/rss/news")
'    SendEmail
    'Post "a4UEHkiyeY8ss2GgXhMdqRJBLUZaM2", "gyqZzVkrZz5EPwZnidA3kiz"
'    Post "parameter1", "parameter2", ""
    txtLog.SelStart = 0
    txtLog.SelLength = Len(txtLog.Text)
    txtLog.SelColor = vbWhite
    End Sub

Private Sub LoadSection()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
On Error GoTo errFound
Set rstTemp = myConnection.Execute("sp_DTools_GetTemplate")
If rstTemp.RecordCount > 0 Then
    msfgSection.Visible = True
    cboInstrument.Visible = True
    cmdTemplateUdt.Visible = True
    cboDerived.Visible = True
    cmdBCprint.Visible = True
    Set msfgSection.DataSource = rstTemp
    With msfgSection
        .ColWidth(0) = 1000
        .ColWidth(1) = 1300
        .ColWidth(2) = 1700
        .ColWidth(3) = 1700
        .ColWidth(4) = 0
        .ColWidth(5) = 1500
        .ColWidth(6) = 1500
        .Width = 8750
        For ctr = 1 To .Rows - 1
            If .TextMatrix(ctr, 5) = "" Or .TextMatrix(ctr, 5) = "0" Then
                .TextMatrix(ctr, 5) = ""
            Else
                .TextMatrix(ctr, 5) = "YES"
            End If
        Next ctr
        msfgSection_EnterCell
    End With
Else
    msfgSection.Visible = False
    cboInstrument.Visible = False
    cmdTemplateUdt.Visible = False
    cboDerived.Visible = False
    cmdBCprint.Visible = False
End If
errFound:
End Sub

Private Function SetPlugin() As Boolean
On Error GoTo errFound
    Set ProcData = CreateObject("PROC_iResult.ClassProcess")
errFound:
    If Err.Number = 429 Then
        displayresults "Unable to Initialize PROC_iResult.dll..."
        SetPlugin = False
    Else
        displayresults "PROC_iResult.dll Initialization OK..."
        SetPlugin = True
    End If
End Function

Private Sub StopPlugin()
    Set ProcData = Nothing
End Sub

Private Sub GetDBStatus()
    If isDBconnected Then
        displayresults "Connected", , "DATABASE:> "
    Else
        displayresults "Disconnected", , "DATABASE:>"
    End If
    lblDatabase.Caption = DBDatabase
    lblServer.Caption = DBServer
End Sub

Private Sub msfgSection_EnterCell()
Dim rstInstrument As ADODB.Recordset
Dim ctr As Integer
Dim tempStr As String
With msfgSection
    tempStr = .TextMatrix(.Row, 2)
    .Col = 2
    cboInstrument.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    .Col = 3
    cmdTemplateUdt.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    .Col = 5
    cboDerived.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
    SectionSave = False
    cboDerived.ListIndex = findCboIndex(cboDerived, .TextMatrix(.Row, 5))
    SectionSave = True
    .Col = 6
    cmdBCprint.Move .Left + .CellLeft + (.CellWidth - cmdBCprint.Width), .Top + .CellTop
    .Col = 0
    .ColSel = 3
    If .TextMatrix(.Row, 0) = .TextMatrix(.Row, 1) Then
        cboInstrument.Enabled = False
        cmdTemplateUdt.Enabled = False
        cboInstrument.Clear
    Else
        Set rstInstrument = myConnection.Execute("sp_DTools_GetInstrument '" & .TextMatrix(.Row, .Col) & "'")
        If rstInstrument.RecordCount > 0 Then
            cboInstrument.Enabled = True
            cmdTemplateUdt.Enabled = True
            cboInstrument.Clear
            cboInstrument.AddItem ""
            For ctr = 1 To rstInstrument.RecordCount
                cboInstrument.AddItem rstInstrument.Fields("InstrumentID").Value & ""
                rstInstrument.MoveNext
            Next ctr
        Else
            cboInstrument.Enabled = False
            cmdTemplateUdt.Enabled = False
            cboInstrument.Clear
        End If
    End If
    If cboInstrument.Enabled Then cboInstrument.ListIndex = findCboIndex(cboInstrument, tempStr)
End With
End Sub

Private Sub msfgWS_DblClick()
On Error Resume Next
With msfgWS
    ShowProperties .TextMatrix(.Row, 7)
    RefreshWS True
End With
End Sub

Private Sub msfgWS_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF5 And Shift = 0 Then
    RefreshWS False
ElseIf KeyCode = vbKeyF5 And Shift = 1 Then
    RefreshWS True, True
End If
End Sub

Private Sub txtPDFPrintResponse_Change()
Dim arrTemp() As String
If Len(Trim(txtPDFPrintResponse.Text)) Then
    arrTemp = Split(txtPDFPrintResponse, "|")
    Select Case Trim(arrTemp(0))
        Case "CONNECTED":
            displayresults "PDF PRINT: CONNECTED"
        Case "NOREPORT"
            displayresults "PDF PRINT: NO REPORT TO GENERATE for SID " & arrTemp(1)
        Case "EXPORTSTART"
            displayresults "PDF PRINT: Export started for SID " & arrTemp(1)
        Case "EXPORTDONE"
            displayresults "PDF PRINT: Export Done for SID " & arrTemp(1)
        Case "NODATA"
            displayresults "PDF PRINT: No Data for SID " & arrTemp(1)
    End Select
    txtPDFPrintResponse.Text = ""
End If
End Sub

Private Sub txtSectionCode_Change()
    ValidateSection
End Sub

Private Sub txtSectionCode_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub ValidateSection()
    If SectionCodeExists(txtSectionCode.Text) Then
        If Len(Trim(txtSectionCode.Text)) > 0 Then
            lblStatus.Caption = "Code Already Exists."
        Else
            lblStatus.Caption = ""
        End If
    Else
        lblStatus.Caption = ""
    End If
    Select Case txtSectionCode.Text
        Case "HEMA"
            txtSectionName.Text = "HEMATOLOGY"
        Case "CHEM"
            txtSectionName.Text = "CHEMISTRY"
        Case "IMMU"
            txtSectionName.Text = "IMMUNOLOGY"
        Case "BBNK"
            txtSectionName.Text = "BLOOD BANK"
        Case "COAG"
            txtSectionName.Text = "COAGULATION"
        Case "MCBO"
            txtSectionName.Text = "MICROBIOLOGY"
        Case "MCRO"
            txtSectionName.Text = "MICROSCOPY"
        Case "PLMO"
            txtSectionName.Text = "PULMONOLOGY"
        Case "HSTO"
            txtSectionName.Text = "HISTOPATH"
        Case Else
            txtSectionName.Text = ""
    End Select
    cmdAddSection.Enabled = (Len(txtSectionCode.Text) = 4 And Len(Trim(txtSectionName.Text)) > 0 And SectionCodeExists(txtSectionCode.Text) = False)
End Sub

Private Sub tmrIrequest_Timer()
Dim mFileName As String
On Error GoTo errFound
mFileName = Dir(txtDirectory.Text & "*.txt", vbDirectory)
If Len(mFileName) > 0 Then
    SendWSRequest "NEWREQ|" & WorkStationName & "|ALL"
    Kill txtDirectory.Text & mFileName
    mFileName = ""
End If
errFound:
    If Err.Number > 0 Then
        Err.Clear
    End If
End Sub

Private Sub tmrStartDate_Timer()
If cmdSaveN.Enabled = False And cmdSaveN.Visible Then
    dtStart.Value = Now
    dtEnd.Value = DateAdd("D", 1, Now)
End If
lblCounter.Caption = TimerCountDown(dtEnd.Value)
End Sub

Private Sub tmrUptime_Timer()
    SetUptime
'    If lblDowntime.Caption <> "Undetermined" Then
'        SetDowntime
'    End If
End Sub

Private Sub txtCommand_KeyDown(KeyCode As Integer, Shift As Integer)
Dim myCommand As String
If KeyCode = vbKeyReturn Then
    myCommand = txtCommand.Text
    If Len(Trim(txtCommand.Text)) > 0 Then
        consoleCmd txtCommand.Text
    End If
    txtCommand.Text = ""
End If
If KeyCode = 192 Then
    showConsole
End If
End Sub

Private Sub txtCommand_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub


Private Sub txtDirectory_Change()
    SaveSetting "LMSDirector", "iRequest", "Directory", txtDirectory.Text
End Sub

Private Sub txtIntegResult_Change()
    SaveSetting "LMSDirector", "ResultMonitor", "Directory", txtIntegResult.Text
End Sub

Private Sub txtLog_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 192 Then
    showConsole
End If
End Sub

Public Sub showConsole()
    If txtCommand.Visible = False Then
        txtLog.Height = 6915
        txtCommand.Visible = True
        txtCommand.SetFocus
        displayresults "------------"
        displayresults "COMMANDS"
        displayresults "------------"
        displayresults ShowHelp
    Else
        txtLog.Height = 7365
        txtCommand.Visible = False
        txtLog.SetFocus
    End If
    txtCommand.Text = ""
End Sub

Private Sub consoleCmd(myCommand As String)
Dim mCommand As String
Dim mParseCommand() As String
Dim mParam() As String
Dim ctr As Integer
On Error GoTo errFound
mCommand = Trim(UCase(myCommand))
mCommand = Replace(mCommand, "   ", " ")
mCommand = Replace(mCommand, "  ", " ")
mCommand = Replace(mCommand, " ", "|")
mParseCommand = Split(mCommand, "|")
displayresults mParseCommand(0), , "COMMAND:>"
Select Case mParseCommand(0)
    Case "VER", "VERSION", "BERSYON"
        displayresults app.Title
        displayresults "VERSION: " & app.Major & "." & app.Minor & "." & app.Revision
        displayresults "Marsman Drysdale Medical Products, Inc."
    Case "DB", "DATABASE"
        displayresults "SERVER: " & DBServerType
        displayresults "DATABASE: " & DBDatabase
    Case "DC", "DISCONNECT", "DCDB"
        If isDBconnected Then
            CloseConnection
            GetDBStatus
            StopPlugin
        Else
            displayresults "Database is already disconnected."
        End If
    Case "OPENDB", "CON", "CONNECT"
        If isDBconnected Then
            displayresults "Database is already connected."
        Else
            OpenConnection
            GetDBStatus
            SetPlugin
            InitPlugins
        End If
    Case "MESS", "MESSAGE", "MENSAHE"
        
    Case "QUIT", "EXIT", "CLOSE", "SARADO", "LABAS"
        If AutoRunPdfPrint Then
            TerminateProcess "PDFPrint.exe"
        End If
        End
    Case "CLS", "CLRSCR", "LINISAN", "CLEAR"
        displayresults "", True
    Case "SET"
    Case "IPCONFIG"
        Shell ""
    Case "PROCESS"
        If isDBconnected Then
            Processing = True
            ProcData.StartProcess
            Processing = False
            displayresults "Process Done."
        End If
    Case "BIND"
        If UBound(mParseCommand) = 1 Then
            If InStr(1, mParseCommand(1), ",") > 0 Then
                mParam = Split(mParseCommand(1), ",")
            End If
            wsMain.Close
            wsMain.Bind Trim(mParam(0)), Trim(mParam(1))
            displayresults "BIND to " & Trim(mParam(0)) & ", " & Trim(mParam(1)) & " successful."
            SaveSetting "iResultMon", "Communication", "LOCALPORT", mParam(0)
            SaveSetting "iResultMon", "Communication", "LOCALIP", mParam(1)
        ElseIf UBound(mParseCommand) > 1 Then
            wsMain.Close
            wsMain.Bind Replace(mParseCommand(1), ",", ""), mParseCommand(2)
            displayresults "BIND to " & Replace(mParseCommand(1), ",", "") & ", " & mParseCommand(2) & " successful."
            SaveSetting "iResultMon", "Communication", "LOCALPORT", Replace(mParseCommand(1), ",", "")
            SaveSetting "iResultMon", "Communication", "LOCALIP", mParseCommand(2)
        ElseIf UBound(mParseCommand) = 0 Then
            displayresults "BIND to " & wsMain.LocalPort & ", " & wsMain.LocalIP & "."
        End If
    Case "LOCALPORT"
        displayresults wsMain.LocalPort
    Case "LOCALIP"
        displayresults wsMain.LocalIP
    Case "IPLIST"
        displayresults getIP
    Case "INIT"
        myConnection.Execute "sp_LabBuffer_Create"
        displayresults "Table Initialized."
    Case "VIEWLOG"
        frmLogViewer.Show 1
    Case "HELP"
        displayresults ShowHelp
    Case "PORTSCAN"
        displayresults PortScan
    Case Else
        displayresults "UNKNOWN COMMAND"
End Select
errFound:
    If Err.Number <> 0 Then
        displayresults Err.Number & ": " & Err.Description
    End If
End Sub

Private Sub displayresults(Optional displayText As String = "", Optional Clear As Boolean = False, Optional Prompt As String = "")
On Error GoTo errFound
If Len(Dir(app.Path & "\LOG\" & Format(Now, "yyyyMMdd") & ".txt")) = 0 Then
    txtLog.Text = ""
End If
If Clear Then
    txtLog.Text = ""
Else
    If Len(Trim(displayText)) > 0 Then
        txtLog.Text = Right(txtLog.Text, 10000) & Prompt & displayText & vbCrLf
    Else
        txtLog.Text = Right(txtLog.Text, 10000) & Prompt & displayText & vbCrLf
    End If
End If
txtLog.SelStart = Len(txtLog.Text)
SaveLog Prompt & displayText & vbCrLf
errFound:
    If Err.Number <> 0 Then
        Resume Next
    End If
End Sub

Private Sub OpenWSBroadcast()
On Error GoTo errFound
    wsMain.Protocol = sckUDPProtocol
    wsMain.Bind GetSetting("iResultMon", "Communication", "LOCALPORT", "1007"), GetSetting("iResultMon", "Communication", "LOCALIP", wsMain.LocalIP)
    SendWSRequest "ONLINE" & "|" & wsMain.LocalHostName & "|SERVER"
    WorkStationName = wsMain.LocalHostName
errFound:
    If Err.Number <> 0 Then
        If Err.Number = 10049 Then
'            displayresults "Unable to bind IP."
            wsMain.Bind "1007", "127.0.0.1"
            Err.Clear
            Resume Next
        End If
    End If
End Sub

Public Sub SendWSRequest(myData As String)
On Error GoTo errFound
    wsMain.RemotePort = 1007
    wsMain.RemoteHost = "255.255.255.255"
    wsMain.SendData Blowfish.EncryptString(myData, myKey, True)
errFound:
    If Err.Number <> 0 Then
'        displayresults Err.Number & ": " & Err.Description
    End If
End Sub

Private Sub txtLog_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtMessage_Change()
    cmdSaveN.Enabled = NMCanSave
End Sub

Private Sub txtPassword_Change()
    SaveSetting "LMSDirector", "RemoteViewer", "Setting", txtPassword.Text
End Sub

Private Sub txtQlabLoc_Change()
    SaveSetting "LMSDirector", "QLAB", "FolderLocation", txtQlabLoc.Text
End Sub

Private Sub txtReceiver_Change()
    cmdSaveN.Enabled = NMCanSave
End Sub

Private Sub txtReceiver_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtSectionName_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtSubject_Change()
    cmdSaveN.Enabled = NMCanSave
End Sub


Private Sub txtWbsockTest_Change()
    If Len(txtWbsockTest.Text) > 0 Then cmdSend.Enabled = True Else cmdSend.Enabled = False
End Sub

Private Sub wscDistributer_ConnectionRequest(ByVal requestID As Long)
  Dim ctr As Integer
  Dim obj As clsIPResolve
  Set obj = New clsIPResolve
  For ctr = 0 To Val(txtMaxConnection)
    If wscSender(ctr).State = sckClosed Then
        wscSender(ctr).Close
        wscSender(ctr).Accept requestID
        Exit For
    End If
  Next ctr
End Sub

Private Sub wscSender_DataArrival(Index As Integer, ByVal bytesTotal As Long)
    Dim strRequest As String
    Dim intPosBegin As Integer
    Dim intPosEnd As Integer
    Dim strFilePath As String
    Dim strRequestedPage As String
    Dim tempStr As String
    Dim ResponseError As String
    Dim ResponseOK As String
    Dim PageError As String
    Dim TimeStart As Date
    Dim TimeEnd As Date
    Dim SyncStart As Long
    Dim mLocation As String
    On Error GoTo errFound
    TimeStart = Now
    wscSender(Index).GetData strRequest
    ReceivedString(Index) = ReceivedString(Index) & strRequest
'    Debug.Print "-------------CLIENT------------" & vbCrLf & ReceivedString(Index) & vbCrLf & "-------"
    If HasTrailer(ReceivedString(Index)) Then
        tempStr = LMSWS.OpenPage(ReceivedString(Index), wscDistributer.RemoteHostIP, , , Index)
        Debug.Print ReceivedString(Index)
        AsyncRequest(Index) = ReceivedString(Index)
        If Len(Trim(tempStr)) > 0 Then
            If tempStr = "AUTH_ERROR" Then
                ResponseError = "HTTP/1.1 403 Forbidden " & vbCrLf & _
                                "Date: " & Format(Now, "Ddd, dd Mmm yyyy HH:mm:ss") & vbCrLf & _
                                "Server: LMSWEBSERVICES/1.0.0 (Win32)" & vbCrLf & _
                                "Content-Type: text/html; charset=iso-8859-1" & vbCrLf & vbCrLf
                tempStr = LMSWS.OpenPage("GET /403 HTTP/1.1" & vbCr, wscDistributer.RemoteHostIP, , True, Index)
                If Len(tempStr) > 0 Then
                    wscSender(Index).SendData ResponseError & tempStr
                Else
                    PageError = "Page not found..."
                    wscSender(Index).SendData ResponseError & AddServerFooter("<html style=""height:100%; margin:0; overflow:hidden;""> <header style=""height:15%; background-color:red;"">" & _
                        "<p style=""margin:10px;background-color:red; color:white; font-family:verdana; font-size:22px; align:center; position:absolute; top:7.5%; margin-top: -0.5em; ""><b>PAGE ERROR</b></p></header>" & _
                        " <body> <section style=""height:80%"">" & PageError & "</section> </body> </html>")
                End If
                TimeEnd = Now
                lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHost
                lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & ") : REQUESTED PAGE DOES NOT EXIST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                lstHistory.ListIndex = lstHistory.ListCount - 1
                If lstHistory.ListCount > 50 Then
                    lstHistory.RemoveItem 0
                End If
            Else
                If Mid(strRequest, 1, 3) = "GET" Then
                    intPosBegin = InStr(strRequest, "GET") + Len("GET") + 1
                    intPosEnd = InStr(intPosBegin, strRequest, " ")
                    strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
                    If Left(tempStr, 9) = "HTTP/1.1 " Then
                        If InStr(1, tempStr, "|HEADSTART|") > 0 Then
                            tempStr = Replace(tempStr, "|HEADSTART|", vbCrLf)
                            tempStr = Replace(tempStr, "|HEADSTOP|", vbCrLf & vbCrLf)
                        End If
                    Else
                        If InStr(1, tempStr, "|HEADSTART|") = 0 Then
                            tempStr = "HTTP/1.1 200 OK" & vbCrLf & vbCrLf & tempStr
                        Else
                            tempStr = "HTTP/1.1 200 OK" & tempStr
                            tempStr = Replace(tempStr, "|HEADSTART|", vbCrLf)
                            tempStr = Replace(tempStr, "|HEADSTOP|", vbCrLf & vbCrLf)
                        End If
                    End If
                    wscSender(Index).SendData AddServerFooter(tempStr)
                    Debug.Print "----------SERVER----------" & vbCrLf & AddServerFooter(tempStr) & vbCrLf & "------------------------"
                    TimeEnd = Now
                    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & "): PAGE FOUND - GET(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                    lstHistory.ListIndex = lstHistory.ListCount - 1
                    If lstHistory.ListCount > 50 Then
                        lstHistory.RemoveItem 0
                    End If
                ElseIf Mid(strRequest, 1, 7) = "OPTIONS" Then
                    intPosBegin = InStr(strRequest, "OPTIONS") + Len("OPTIONS") + 1
                    intPosEnd = InStr(intPosBegin, strRequest, " ")
                    strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
                    wscSender(Index).SendData AddServerFooter(tempStr)
                    Debug.Print "----------SERVER----------" & vbCrLf & AddServerFooter(tempStr) & vbCrLf & "------------------------"
                    TimeEnd = Now
                    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & "): PAGE FOUND - OPTIONS(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                    lstHistory.ListIndex = lstHistory.ListCount - 1
                    If lstHistory.ListCount > 50 Then
                        lstHistory.RemoveItem 0
                    End If
                ElseIf Mid(strRequest, 1, 4) = "POST" Then
                    If Mid(tempStr, 1, 21) = "HTTP/1.1 100 Continue" Then
                        ResponseOK = tempStr
                        wscSender(Index).SendData ResponseOK
                        Debug.Print "----------SERVER----------" & vbCrLf & ResponseOK & vbCrLf & "------------------------"
                        TimeEnd = Now
                        lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & "): PAGE FOUND - POST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                        lstHistory.ListIndex = lstHistory.ListCount - 1
                        If lstHistory.ListCount > 50 Then
                            lstHistory.RemoveItem 0
                        End If
                        PostWait(Index) = True
                    Else
                        If Not AsyncWait(Index) Then
                            intPosBegin = InStr(strRequest, "POST") + Len("POST") + 1
                            intPosEnd = InStr(intPosBegin, strRequest, " ")
                            strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
                            mLocation = strRequestedPage
                            ResponseOK = "HTTP/1.1 200 OK" & vbCrLf & _
                                "Location: " & "login" & vbCrLf & _
                                "Cache-Control: no-cache" & vbCrLf & _
                                "Connection: closed" & vbCrLf & vbCrLf
                            wscSender(Index).SendData ResponseOK
                            Debug.Print "----------SERVER----------" & vbCrLf & ResponseOK & vbCrLf & "------------------------"
                            wscSender(Index).SendData AddServerFooter(tempStr)
                            Debug.Print "----------SERVER----------" & vbCrLf & AddServerFooter(tempStr) & vbCrLf & "------------------------"
                        End If
                        TimeEnd = Now
                        lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & "): PAGE FOUND - POST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                        lstHistory.ListIndex = lstHistory.ListCount - 1
                        If lstHistory.ListCount > 50 Then
                            lstHistory.RemoveItem 0
                        End If
                    End If
                End If
            End If
        Else
            ResponseError = "HTTP/1.1 404 Not Found" & vbCrLf & _
                            "Date: " & Format(Now, "Ddd, dd Mmm yyyy HH:mm:ss") & vbCrLf & _
                            "Server: LMSWEBSERVICES/1.0.0 (Win32)" & vbCrLf & _
                            "Connection: keep-alive" & vbCrLf & _
                            "Content-Type: text/html; charset=iso-8859-1" & vbCrLf & vbCrLf
                           
            tempStr = LMSWS.OpenPage("GET /404 HTTP/1.1" & vbCr, wscDistributer.RemoteHostIP, , True, Index)
            If Len(tempStr) > 0 Then
                wscSender(Index).SendData ResponseError & tempStr
            Else
                PageError = "Page not found..."
                wscSender(Index).SendData ResponseError & AddServerFooter("<html style=""height:100%; margin:0; overflow:hidden;""> <header style=""height:15%; background-color:red;"">" & _
                    "<p style=""margin:10px;background-color:red; color:white; font-family:verdana; font-size:22px; align:center; position:absolute; top:7.5%; margin-top: -0.5em; ""><b>PAGE ERROR</b></p></header>" & _
                    " <body> <section style=""height:80%"">" & PageError & "</section> </body> </html>")
            End If
            If Mid(strRequest, 1, 3) = "GET" Then
                intPosBegin = InStr(strRequest, "GET") + Len("GET") + 1
                intPosEnd = InStr(intPosBegin, strRequest, " ")
                strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
            End If
            TimeEnd = Now
            lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHost
            lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & ") : REQUESTED PAGE DOES NOT EXIST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
            lstHistory.ListIndex = lstHistory.ListCount - 1
            If lstHistory.ListCount > 50 Then
                lstHistory.RemoveItem 0
            End If
        End If
        ReceivedString(Index) = ""
    Else
        tempStr = LMSWS.OpenPage(ReceivedString(Index), wscDistributer.RemoteHostIP, , , Index)
        If tempStr = "AUTH_ERROR" Then
            ResponseError = "HTTP/1.1 403 Forbidden " & vbCrLf & _
                            "Date: " & Format(Now, "Ddd, dd Mmm yyyy HH:mm:ss") & vbCrLf & _
                            "Server: LMSWEBSERVICES/1.0.0 (Win32)" & vbCrLf & _
                            "Content-Type: text/html; charset=iso-8859-1" & vbCrLf & vbCrLf
            tempStr = LMSWS.OpenPage("GET /403 HTTP/1.1" & vbCr, wscDistributer.RemoteHostIP, , True, Index)
            If Len(tempStr) > 0 Then
                wscSender(Index).SendData ResponseError & tempStr
            Else
                PageError = "Page not found..."
                wscSender(Index).SendData ResponseError & AddServerFooter("<html style=""height:100%; margin:0; overflow:hidden;""> <header style=""height:15%; background-color:red;"">" & _
                    "<p style=""margin:10px;background-color:red; color:white; font-family:verdana; font-size:22px; align:center; position:absolute; top:7.5%; margin-top: -0.5em; ""><b>PAGE ERROR</b></p></header>" & _
                    " <body> <section style=""height:80%"">" & PageError & "</section> </body> </html>")
            End If
            TimeEnd = Now
            lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHost
            lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & ") : REQUESTED PAGE DOES NOT EXIST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
            lstHistory.ListIndex = lstHistory.ListCount - 1
            If lstHistory.ListCount > 50 Then
                lstHistory.RemoveItem 0
            End If
        Else
            AsyncRequest(Index) = ReceivedString(Index)
            If PostWait(Index) Then
                strRequest = ReceivedString(Index)
                PostWait(Index) = False
            End If
            If Len(Trim(tempStr)) > 0 Then
                If Mid(strRequest, 1, 3) = "GET" Then
                    intPosBegin = InStr(strRequest, "GET") + Len("GET") + 1
                    intPosEnd = InStr(intPosBegin, strRequest, " ")
                    strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
                    ResponseOK = "HTTP/1.1 200 OK" & "|HEADERSTART|" & _
                        "Content-Type: " & HTMLheaderValues(strRequest, "Content-Type") & vbCrLf & _
                        "Cache-Control: no-cache" & vbCrLf & _
                        "Access-Control-Allow-Origin:" & HTMLheaderValues(strRequest, "Origin") & vbCrLf & _
                        "Connection: keep-alive" & "|HEADERSTOP|"
                    ResponseOK = Replace(ResponseOK, "|HEADSTART|", vbCrLf)
                    wscSender(Index).SendData ResponseOK
                    wscSender(Index).SendData AddServerFooter(tempStr)
                    TimeEnd = Now
                    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & ") : PAGE FOUND - GET(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                    lstHistory.ListIndex = lstHistory.ListCount - 1
                    If lstHistory.ListCount > 50 Then
                        lstHistory.RemoveItem 0
                    End If
                ElseIf Mid(strRequest, 1, 4) = "POST" Then
                    If Mid(tempStr, 1, 21) = "HTTP/1.1 100 Continue" Then
                        ResponseOK = tempStr
                        wscSender(Index).SendData ResponseOK
                        TimeEnd = Now
                        lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & "): PAGE FOUND - POST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                        lstHistory.ListIndex = lstHistory.ListCount - 1
                        If lstHistory.ListCount > 50 Then
                            lstHistory.RemoveItem 0
                        End If
                        PostWait(Index) = True
                    Else
                        If Not AsyncWait(Index) Then
                            intPosBegin = InStr(strRequest, "POST") + Len("POST") + 1
                            intPosEnd = InStr(intPosBegin, strRequest, " ")
                            strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
                            mLocation = strRequestedPage
                            If InStr(1, tempStr, "|HEADSTART|") = 0 Then
                                tempStr = "HTTP/1.1 200 OK" & vbCrLf & vbCrLf & tempStr
                            Else
                                tempStr = "HTTP/1.1 200 OK" & tempStr
                                tempStr = Replace(tempStr, "|HEADSTART|", vbCrLf)
                                tempStr = Replace(tempStr, "|HEADSTOP|", vbCrLf & vbCrLf)
                            End If
                            Debug.Print tempStr
                            wscSender(Index).SendData AddServerFooter(tempStr)
                        Else
                             AsyncWait(Index) = False
                            tempStr = LMSWS.OpenPage(ReceivedString(Index), wscDistributer.RemoteHostIP, , , Index)
                            
                            intPosBegin = InStr(strRequest, "POST") + Len("POST") + 1
                            intPosEnd = InStr(intPosBegin, strRequest, " ")
                            strRequestedPage = Mid(strRequest, intPosBegin, intPosEnd - intPosBegin)
                            mLocation = strRequestedPage
                            If InStr(1, tempStr, "|HEADSTART|") = 0 Then
                                tempStr = "HTTP/1.1 200 OK" & vbCrLf & vbCrLf & tempStr
                            Else
                                tempStr = "HTTP/1.1 200 OK" & tempStr
                                tempStr = Replace(tempStr, "|HEADSTART|", vbCrLf)
                                tempStr = Replace(tempStr, "|HEADSTOP|", vbCrLf & vbCrLf)
                            End If
                            wscSender(Index).SendData AddServerFooter(tempStr)

                        End If
                        TimeEnd = Now
                        lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscSender(Index).RemoteHostIP & "(" & Index & "): PAGE FOUND - POST(" & strRequestedPage & ")" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
                        lstHistory.ListIndex = lstHistory.ListCount - 1
                        If lstHistory.ListCount > 50 Then
                            lstHistory.RemoveItem 0
                        End If
                    End If
                End If
                ReceivedString(Index) = ""
            End If
        End If
    End If
'    If PostWait Then
''        tempStr = LMSWS.OpenPage(ReceivedString(Index), wscDistributer.RemoteHostIP)
'        Debug.Print "PostWait = True"
'    Else
'        Debug.Print "PostWait = False"
'    End If
'    Debug.Print ReceivedString(Index)
errFound:
    If Err.Number <> 0 Then
        TimeEnd = Now
        lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & ":" & "While sending the files an error occured. " & _
              "The action has benn aborted!" & "(" & DateDiff("s", TimeStart, TimeEnd) & "s" & ")"
        lstHistory.ListIndex = lstHistory.ListCount - 1
        If lstHistory.ListCount > 50 Then
            lstHistory.RemoveItem 0
        End If
        wscSender(Index).Close
    End If
End Sub

Private Sub wscSender_SendComplete(Index As Integer)
    If Not PostWait(Index) Then
        wscSender(Index).Close
    End If
End Sub

Private Sub wscWebsock_ConnectionRequest(ByVal requestID As Long)
  Dim ctr As Integer
  For ctr = 0 To Val(txtMaxConnection)
    If wscWebsockSender(ctr).State = sckClosed Then
        wscWebsockSender(ctr).Close
        wscWebsockSender(ctr).Accept requestID
        Exit For
    End If
  Next ctr
  'wscWebsockSender
End Sub

Private Sub wscWebsockSender_DataArrival(Index As Integer, ByVal bytesTotal As Long)
Dim strRequest As String
Dim mReply As String
mReply = ""
wscWebsockSender(Index).GetData strRequest
mReply = HandleWebSockInput(strRequest)
If Len(Trim(mReply)) > 0 Then
    If Left(mReply, 32) = "HTTP/1.1 101 Switching Protocols" Then
        wscWebsockSender(Index).SendData mReply
        lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscWebsockSender(Index).RemoteHostIP & ": CONNECTED TO SOCKET(" & Index & ")"
        lstHistory.ListIndex = lstHistory.ListCount - 1
        If lstHistory.ListCount > 50 Then
            lstHistory.RemoveItem 0
        End If
    Else
        If mReply = "<PING>" Then
            wscWebsockSender(Index).SendData SetBaseFrame("HELLO", Val(GetSetting("iResultMon", "WebSocketMsgMask", "MessageMask", "0")), "PONG")
        ElseIf mReply = "<PONG>" Then
        ElseIf mReply = "<CLOSECONNECTION>" Then
            wscWebsockSender(Index).Close
            lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscWebsockSender(Index).RemoteHostIP & ": DISCONNECTED TO SOCKET(" & Index & ")"
            lstHistory.ListIndex = lstHistory.ListCount - 1
            If lstHistory.ListCount > 50 Then
                lstHistory.RemoveItem 0
            End If
        Else
            If UCase(Left(mReply, InStr(1, mReply, ":"))) = "BROADCAST:" Then
                WebSocketSend Mid(mReply, InStr(1, mReply, ":") + 1)
            Else
                wscWebsockSender(Index).SendData SetBaseFrame("OK", Val(GetSetting("iResultMon", "WebSocketMsgMask", "MessageMask", "0")))
            End If
        End If
    End If
    mReply = ""
Else
    wscWebsockSender(Index).Close
    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & wscWebsockSender(Index).RemoteHostIP & ": DISCONNECTED TO SOCKET(" & Index & ")"
    lstHistory.ListIndex = lstHistory.ListCount - 1
    If lstHistory.ListCount > 50 Then
        lstHistory.RemoveItem 0
    End If
End If
End Sub

Private Sub wskIREPORT_ConnectionRequest(ByVal requestID As Long)
If wskIreportClient.State = 0 Or wskIreportClient.State = 8 Then
    wskIreportClient.Close
    wskIreportClient.Accept requestID
    wskIreportClient.SendData "OKTOCONNECT"
End If
End Sub



Private Sub wskIREPORT_DataArrival(ByVal bytesTotal As Long)
Dim mDataStr As String
wskIREPORT.GetData mDataStr
'MsgBox mDataStr
End Sub

Private Sub wskIreportClient_DataArrival(ByVal bytesTotal As Long)
Dim arrTemp() As String
Dim arrIndex() As String
Dim tempStr As String
Dim mIndex As Integer
Dim RequestPage As String
Dim arrMess() As String
Dim ctr As Integer
wskIreportClient.GetData tempStr
arrMess = Split(tempStr, vbCr)
For ctr = 0 To UBound(arrMess)
    Select Case arrMess(ctr)
        Case "CANICONNECT"
            wskIreportClient.SendData "OKTOCONNECT"
        Case Else
            If InStr(1, arrMess(ctr), "|") > 0 Then
                arrTemp = Split(arrMess(ctr), "|")
                Select Case arrTemp(0)
                    Case "PROCESS"
                        mIndex = Val(arrTemp(3))
                        If arrTemp(2) = "START" Then
                            AsyncWait(mIndex) = True
                        ElseIf arrTemp(2) = "DONE" Then
                            If Len(AsyncRequest(mIndex)) > 0 Then
                                AsyncWait(mIndex) = False
                                RequestPage = LMSWS.OpenPage(AsyncRequest(mIndex), wscDistributer.RemoteHostIP, , , mIndex)
                                If InStr(1, RequestPage, "|HEADSTART|") = 0 Then
                                    RequestPage = "HTTP/1.1 200 OK" & vbCrLf & vbCrLf & RequestPage
                                Else
                                    RequestPage = "HTTP/1.1 200 OK" & RequestPage
                                    RequestPage = Replace(RequestPage, "|HEADSTART|", vbCrLf)
                                    RequestPage = Replace(RequestPage, "|HEADSTOP|", vbCrLf & vbCrLf)
                                End If
                                Debug.Print arrMess(ctr)
                                wscSender(mIndex).SendData RequestPage
                                AsyncRequest(mIndex) = ""
                            End If
                        ElseIf arrTemp(2) = "NOFOUND" Then
                            If Len(AsyncRequest(mIndex)) > 0 Then
                                AsyncWait(mIndex) = False
                                RequestPage = "HTTP/1.1 200 OK" & vbCrLf
                                RequestPage = RequestPage & "Content-Type: application/json;charset=UTF-8" & vbCrLf
                                RequestPage = RequestPage & "Access -Control - Allow - Origin:" & vbCrLf
                                RequestPage = RequestPage & "Connection: keep -alive" & vbCrLf
                                RequestPage = RequestPage & vbCrLf & vbCrLf & "[]"
                                wscSender(mIndex).SendData RequestPage
                                AsyncRequest(mIndex) = ""
                            End If
                        End If
                        Debug.Print "---------ASYNC---------"
                        Debug.Print AsyncWait(mIndex)
                End Select
            End If
    End Select
Next ctr
tempStr = ""
End Sub

Private Sub wsMain_DataArrival(ByVal bytesTotal As Long)
    Dim IncomingData As String
    On Error GoTo errFound
    wsMain.GetData IncomingData
    ExecRemoteCommand IncomingData, wsMain.RemoteHost
errFound:
    If Err.Number <> 0 Then
        ErrorLog Err.Number & ": " & Err.Description
        Err.Clear
    End If
End Sub

Private Sub ExecRemoteCommand(myCommand As String, Optional SenderHost As String = "")
Dim tempCommand As String
Dim arrCommand() As String
Dim mSender As String
Dim mReceiver As String
Dim mLocal As String
Dim ctr As Integer
Dim qlabloc As String
Dim tempStr As String
Dim InsertData As Boolean
Dim hisTrnsOK As Boolean
Dim strCmd As String
On Error GoTo errFound
hisTrnsOK = False
InsertData = False
If isDBconnected Then
    If myConnection.State = 1 And Not Processing Then
        myConnection.Close
        myConnection.Open
        isDBconnected = True
    Else
        isDBconnected = False
    End If
    mLocal = Format(WorkStationName, ">")
    tempCommand = Blowfish.DecryptString(myCommand, myKey, True)
    If InStr(1, tempCommand, "|") > 0 Then
        ErrorLog tempCommand
        WebSocketSend tempCommand
        arrCommand = Split(tempCommand, "|")
        If UBound(arrCommand) >= 2 Then
        mSender = Format(arrCommand(1), ">")
        mReceiver = Format(arrCommand(2), ">")
        If mSender <> mLocal And (mLocal = mReceiver Or mReceiver = "SERVER" Or mReceiver = "ALL") Then
            Select Case arrCommand(0)
                Case "NEWIRESULT"
                    If Not Processing Then
                        Processing = True
                        ProcData.StartProcess
                        Processing = False
                    End If
                Case "MESS"
                    displayresults arrCommand(6) & vbCrLf & vbCrLf & "MESSAGE FROM " & arrCommand(4)
                Case "ONLINE"
                    SetWSStatus arrCommand(1), "1"
                    'If msfgNotification.Visible Then SendWSRequest "NOTIFY|" & WorkStationName & "|ALL"
                Case "LOGINCHKIN"
                    If UBound(arrCommand) > 3 Then
                        SetWSStatus arrCommand(1), "1", arrCommand(4)
                    Else
                        SetWSStatus arrCommand(1), "1"
                    End If
                Case "OFFLINE"
                    If UBound(arrCommand) > 3 Then
                        SetWSStatus arrCommand(1), "0", arrCommand(4)
                    Else
                        SetWSStatus arrCommand(1), "0"
                    End If
                Case "LOGINCHKOUT"
                    If UBound(arrCommand) > 3 Then
                        SetWSStatus arrCommand(1), "1", arrCommand(4)
                    Else
                        SetWSStatus arrCommand(1), "1"
                    End If
                Case "RFSSRC2"
                    If arrCommand(2) = "LOCATION" Then
                    Else
                        If AutoRunPdfPrint Then
                            If Not IsAppRunning("PDFPRINT.EXE") Then
                                Shell app.Path & "\PDFPrint.exe connect=" & DBServer & "," & DBUserName & "," & DBPassword & "," & DBDatabase & "," & DBSSPI & "," & DBPROVIDER, vbNormalFocus
                                Shell app.Path & "\PDFPrint.exe HWNDSOURCE=" & txtPDFPrintResponse.hWnd
                            End If
                            Shell app.Path & "\PDFPrint.exe PROCESS=ALL", vbNormalFocus
                        End If
                    End If
                Case "TRNSHIS"
                    If UBound(arrCommand) >= 7 And Val(GetSetting("LMSDirector", "ResultMonitor", "SaveFile", "0")) > 0 Then
                        If (Trim(arrCommand(6)) = "5" Or Trim(arrCommand(6)) = "6") And (Trim(arrCommand(7)) = "X" Or Trim(arrCommand(7)) = "0") Then
                            displayresults "[" & Format(Now, "yyyy-mm-dd HH:mm:ss") & "] " & arrCommand(1) & " > SEND TO HIS: " & arrCommand(5)
                            WriteToFile arrCommand(5), GetSetting("LMSDirector", "ResultMonitor", "Directory", "\"), arrCommand(1) & "-" & arrCommand(5) & ".txt"
                            tempStr = Dir(GetSetting("LMSDirector", "ResultMonitor", "Directory", "\") & arrCommand(1) & "-" & arrCommand(5) & ".txt")
                            If Val(GetSetting("LMSDirector", "ResultMonitor", "UpdateExportTable", "0")) = 1 Then
                                myConnection.Execute "sp_PatientResultToExport_insert '" & arrCommand(5) & "'"
                                InsertData = True
                            End If
                            If InsertData And Len(Trim(tempStr)) > 0 Then
                                SendWSRequest "TRNSHISOK" & "|" & wsMain.LocalHostName & "|" & arrCommand(1) & "|" & arrCommand(5) & "|" & "TRUE"
                                hisTrnsOK = True
                            ElseIf InsertData And Len(Trim(tempStr)) = 0 Then
                                SendWSRequest "TRNSHISOK" & "|" & wsMain.LocalHostName & "|" & arrCommand(1) & "||" & "TRUE"
                                hisTrnsOK = True
                            ElseIf Not InsertData And Len(Trim(tempStr)) > 0 Then
                                SendWSRequest "TRNSHISOK" & "|" & wsMain.LocalHostName & "|" & arrCommand(1) & "|" & arrCommand(5) & "|" & "FALSE"
                                hisTrnsOK = True
                            Else
                                SendWSRequest "TRNSHISOK" & "|" & wsMain.LocalHostName & "|" & arrCommand(1) & "||" & "FALSE"
                            End If
                            If hisTrnsOK Then
                                If UBound(arrCommand) >= 7 Then
                                    strCmd = "INSERT INTO tbLabSpecimenLog (SampleID,Trans,TransDate,Location,UserID,PeriodRun,Supplementary,Remarks ) " & _
                                        "values ('" & arrCommand(5) & "','HISTRNS' ,getdate(),'" & arrCommand(1) & "'," & arrCommand(8) & ",'0','',''  );"
                                Else
                                    strCmd = "INSERT INTO tbLabSpecimenLog (SampleID,Trans,TransDate,Location,UserID,PeriodRun,Supplementary,Remarks ) " & _
                                        "values ('" & arrCommand(5) & "','HISTRNS' ,getdate(),'" & arrCommand(1) & "','0','0','',''  );"
                                End If
                                myConnection.Execute strCmd
                                If AutoRunPdfPrint Then
                                    If Not IsAppRunning("PDFPRINT.EXE") Then
                                        Shell app.Path & "\PDFPrint.exe connect=" & DBServer & "," & DBUserName & "," & DBPassword & "," & DBDatabase & "," & DBSSPI & "," & DBPROVIDER, vbNormalFocus
                                        Shell app.Path & "\PDFPrint.exe HWNDSOURCE=" & txtPDFPrintResponse.hWnd
                                    End If
                                    Shell app.Path & "\PDFPrint.exe SAMPLEID=H" & arrCommand(5), vbNormalFocus
                                    Shell app.Path & "\PDFPrint.exe SAMPLEID=L" & arrCommand(5), vbNormalFocus
                                End If
                            End If
                        End If
                    End If
                Case "QLAB"
                    If arrCommand(3) = "CALL" Then
                        qlabloc = Trim(GetSetting("LMSDirector", "QLAB", "FolderLocation", ".\"))
                        If Right(qlabloc, 1) <> "\" Then
                            qlabloc = qlabloc & "\"
                        End If
                        For ctr = 0 To 9
                            WriteToFile arrCommand(4), qlabloc & "Screen" & String(2 - Len(Trim(CStr(ctr))), "0") & ctr, "file.txt"
                        Next ctr
                    End If
                Case Else
            End Select
        End If
        End If
    End If
Else
    myConnection.Close
    myConnection.Open
End If
errFound:
    If Err.Number <> 0 Then
        If Err.Number = -2147467259 Then
            If UBound(arrCommand) > 5 Then
                displayresults "Duplicate Sample Number: " & arrCommand(5)
            Else
                displayresults Err.Number & ": " & Err.Description
            End If
        Else
            displayresults Err.Number & ": " & Err.Description
        End If
        Err.Clear
        Resume Next
    End If
End Sub

Private Sub OpenConnection()
On Error GoTo errFound
    GetDBSettings2
    myConnection.ConnectionString = DBConnectionString
    myConnection.ConnectionTimeout = 5
    myConnection.CursorLocation = adUseClient
    myConnection.Open
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                displayresults "Unable to connect to server. Please check database settings.", , "ERROR:>"
            Case Else
                displayresults Err.Description & ". Please Contact your Systems Administrator.", , "ERROR:>"
        End Select
        isDBconnected = False
    Else
        isDBconnected = True
    End If
End Sub

Private Sub GetDBSettings()
Dim tempStr As String
tempStr = GetSetting("LMS", "DBSettings", "ServerType", Blowfish.EncryptString("LOCAL DATABASE", myKey, True))
If Len(Trim(tempStr)) > 0 Then
    DBServerType = Blowfish.DecryptString(tempStr, myKey, True)
Else
    DBServerType = "LOCAL DATABASE"
End If
Select Case DBServerType
    Case "LOCAL DATABASE"
        tempStr = GetSetting("LMS", "LOCAL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then '
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        '~~~~~~~~~~~~~~~~~~
        tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
        If Len(Trim(tempStr)) < 1 Then
            SaveSetting "LMS", "LOCAL", "DATABASE", Blowfish.EncryptString(app.Path & "\Data\Laboratory.mdb", myKey, True)
            SaveSetting "LMS", "LOCAL", "DATABASEPASSWORD", Blowfish.EncryptString("msg", myKey, True)
        End If
        '~~~~~~~~~~~~~~~~~~
        tempStr = GetSetting("LMS", "LOCAL", "DATABASEPASSWORD", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        DBServer = "MS Access Database"
        DBConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DBDatabase & ";User Id=" & DBUserName & ";Password=;" & "Jet OLEDB:Database Password=" & DBPassword & ";"
    Case "MSSQL SERVER"
        tempStr = GetSetting("LMS", "MSSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If
        'DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";Integrated Security=SSPI;User Id=" & DBUserName & ";Password=" & DBPassword
        If Val(Blowfish.DecryptString(GetSetting("LMS", "MSSQL", "SSPI", Blowfish.EncryptString("0", myKey, True)), myKey, True)) = 1 Then
            'DBConnectionString = "Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";Integrated Security=SSPI;"
            DBSSPI = "TRUE"
            DBConnectionString = "Provider=sqloledb;Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
        Else
            DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
            DBSSPI = "FALSE"
        End If
    Case "MYSQL SERVER"
        tempStr = GetSetting("LMS", "MYSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If
        DBConnectionString = "Driver={MySQL ODBC 3.51 Driver};Port=3306;Server=" & DBServer & ";Database=" & DBDatabase & ";User=" & DBUserName & ";Password=" & DBPassword & ";Option=3;"
        '"Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";Integrated Security=SSPI;User Id=" & DBUserName & ";Password=" & DBPassword
    Case "ORACLE"
        tempStr = GetSetting("LMS", "ORACLE", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Schema", "")
        If Len(Trim(tempStr)) > 0 Then
            DBSchema = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBSchema = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If
        DBConnectionString = "Provider=MSDAORA;Data Source=" & DBServer & ";Data Source=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
End Select
End Sub

Public Sub CloseConnection()
If isDBconnected = True Then
    myConnection.Close
    isDBconnected = False
End If
End Sub

Public Sub ProcData_OnProcess(myMessage As String)
    displayresults "Process Start: " & Format(Now, "MM/dd/yyyy HH:mm:ss AMPM")
    displayresults myMessage
    displayresults "Process End: " & Format(Now, "MM/dd/yyyy HH:mm:ss AMPM")
End Sub

Public Sub ProcData_SendRefMsg(myMessage As String, myInstrumentID As String)
Dim tempMessage As String
    If Len(Trim(myMessage)) > 0 Then
        tempMessage = "RFSSRC2|" & wsMain.LocalHostName & "|ALL|" & myInstrumentID & "|SERVER|" & myMessage
        SendWSRequest tempMessage
    End If
End Sub

Public Sub LMSWS_ProcessPost(mTrans As String, myMessage As String, mIndex As Integer)
Dim arrPosts() As String
Dim ctr As Integer
Dim mValue As String
Dim FileLocation As String
Dim SyncTime As Long
DoEvents
If Len(Trim(myMessage)) > 0 And InStr(1, myMessage, "=") > 0 Then
    arrPosts = Split(myMessage, ",")
    For ctr = 0 To UBound(arrPosts)
        Select Case mTrans
            Case "MAKEPDF"
                If UCase(Left(Trim(myMessage), 8)) = "SAMPLEID" And InStr(1, myMessage, "=") > 0 Then
                    mValue = Mid(myMessage, InStr(1, myMessage, "=") + 1)
                    FileLocation = GetResultFileLocation(mValue)
                    If AutoRunPdfPrint And Len(Trim(FileLocation)) = 0 Then
                        AsyncWait(mIndex) = True
                        Debug.Print "-------------PDF PRINT RAISE EVENT-------------"
                        Debug.Print "AsyncWait = " & AsyncWait(mIndex)
                        Debug.Print "-------------PDF PRINT RAISE EVENT-------------"
                        If Not IsAppRunning("PDFPRINT.EXE") Then
                            Shell app.Path & "\PDFPrint.exe connect=" & DBServer & "," & DBUserName & "," & DBPassword & "," & DBDatabase & "," & DBSSPI & "," & DBPROVIDER, vbNormalFocus
                            Shell app.Path & "\PDFPrint.exe HWNDSOURCE=" & txtPDFPrintResponse.hWnd
                        End If
                        Shell app.Path & "\PDFPrint.exe SAMPLEID=L" & mValue & "~" & mIndex, vbNormalFocus
                        SyncTime = Timer
                        Do While Timer - SyncTime < 15
                            If Len(GetResultFileLocation(mValue)) > 0 Then Exit Do
                        Loop
                        If Len(GetResultFileLocation(mValue)) = 0 Then
                            AsyncWait(mIndex) = False
                        End If
                    End If
                End If
        End Select
    Next ctr
End If
End Sub

Public Function getIP()
Dim tempStr As String
Dim WMI     As Object
Dim qryWMI  As Object
Dim Item    As Variant
    tempStr = ""
    Set WMI = GetObject("winmgmts:\\.\root\cimv2")

    Set qryWMI = WMI.ExecQuery("SELECT * FROM Win32_NetworkAdapterConfiguration " & _
                               "WHERE IPEnabled = True")

    For Each Item In qryWMI
        If Len(tempStr) = 0 Then
            tempStr = Item.IPAddress(0) & vbCrLf
        Else
            tempStr = tempStr & Item.IPAddress(0) & vbCrLf
        End If
    Next

    Set WMI = Nothing
    Set qryWMI = Nothing
    getIP = tempStr
End Function

Private Sub LoadWS(Optional PingWS As Boolean = False)
Dim rstTemp As ADODB.Recordset
With msfgWS
    Set rstTemp = myConnection.Execute("sp_Workstations_Select")
    If rstTemp.RecordCount > 0 Then
        Set .DataSource = rstTemp
        .Visible = True
        setWSGrid
        setWSValues
        setWSIcons PingWS
    Else
        .Visible = False
    End If
    Set rstTemp = Nothing
End With
End Sub

Private Sub setWSGrid()
With msfgWS
    .RowHeightMin = 350
    .ColWidth(0) = .Width * 0.03 'ICON
    .ColWidth(1) = .Width * 0.12 'LABSTATION
    .ColWidth(2) = .Width * 0.1  'IP ADDRESS
    .ColWidth(3) = .Width * 0.05 'HOST ID
    .ColWidth(4) = .Width * 0.09 'LOCATION
    .ColWidth(5) = .Width * 0.08 'MODE
    .ColWidth(6) = .Width * 0.06 'RECEPTION
    .ColWidth(7) = 0 'WSID
    .ColWidth(8) = .Width * 0.15  'USER
    .ColWidth(9) = .Width * 0.06   'BC PRINT
    .ColWidth(10) = .Width * 0.15   'BAND VERSION
    .ColWidth(11) = .Width * 0.09   'OS
    .BackColorUnpopulated = Me.BackColor
End With
End Sub

Private Sub setWSValues()
Dim ctr As Integer
Dim mrow As Integer
With msfgWS
    mrow = .Row
    .HighLight = flexHighlightNever
    For ctr = 1 To .Rows - 1
        If .TextMatrix(ctr, 5) = "0" Then
            .TextMatrix(ctr, 5) = ""
        ElseIf .TextMatrix(ctr, 5) = "1" Then
            .TextMatrix(ctr, 5) = "Enabled"
        ElseIf .TextMatrix(ctr, 5) = "2" Then
            .TextMatrix(ctr, 5) = "Instrument"
        ElseIf .TextMatrix(ctr, 5) = "3" Then
            .TextMatrix(ctr, 5) = "Maintenance"
        End If
    
        If .TextMatrix(ctr, 6) = "1" Then
            .TextMatrix(ctr, 6) = "Enabled"
        Else
            .TextMatrix(ctr, 6) = ""
        End If
    
        If .TextMatrix(ctr, 9) = "1" Then
            .TextMatrix(ctr, 9) = "Section"
        ElseIf .TextMatrix(ctr, 9) = "2" Then
            .TextMatrix(ctr, 9) = "Workstation"
        Else
            .TextMatrix(ctr, 9) = "Disabled"
        End If
    Next ctr
    .Row = mrow
    .HighLight = flexHighlightAlways
    .ColSel = 11
End With
End Sub

Private Sub setWSIcons(Optional PingWS As Boolean = False)
Dim ctr As Integer
Dim mrow As Integer
With msfgWS
    mrow = .Row
    .HighLight = flexHighlightNever
    For ctr = 1 To .Rows - 1
        .Col = 0
        .Row = ctr
        If Trim(.TextMatrix(ctr, 0)) = "1" Then
            Set .CellPicture = imgLMS.Picture
        Else
            If PingWS Then
                If WSPing(.TextMatrix(.Row, 2)) = "Success!" Then
                    Set .CellPicture = imgOnline.Picture
                Else
                    Set .CellPicture = imgOffline.Picture
                End If
            Else
                Set .CellPicture = imgOffline.Picture
            End If
        End If
    Next ctr
    .Row = mrow
    .HighLight = flexHighlightAlways
    .ColSel = 11
End With
End Sub

Private Sub SetWSStatus(wsName As String, wsStatus As String, Optional wsUser As String = "")
Dim ctr As Integer
Dim mrow As Integer
With msfgWS
    mrow = .Row
    .HighLight = flexHighlightNever
    For ctr = 1 To .Rows - 1
        If .TextMatrix(ctr, 1) = Format(wsName, ">") Then
            .TextMatrix(ctr, 0) = String(9, " ") & wsStatus
            .Col = 0
            .Row = ctr
            If Trim(.TextMatrix(ctr, 0)) = "1" Then
                Set .CellPicture = imgLMS.Picture
            Else
                Set .CellPicture = imgOnline.Picture
            End If
            .TextMatrix(ctr, 8) = wsUser
        Else
            If Len(wsUser) > 0 Then
                If .TextMatrix(ctr, 8) = wsUser Then .TextMatrix(ctr, 8) = ""
            End If
        End If
    Next ctr
    .Row = mrow
    .HighLight = flexHighlightAlways
    .ColSel = 11
End With
End Sub

Private Sub NMClear()
    dtStart.Value = Now
    dtEnd.Value = DateAdd("D", 1, Now)
    txtReceiver.Text = "ALL"
    txtSubject.Text = ""
    txtMessage.Text = ""
    txtNotificationID.Text = ""
    cmdCancel.Visible = False
    msfgNotification.Enabled = True
    tmrNotify.Enabled = True
    NMsetGrid
End Sub

Private Function NMCanSave() As Boolean
If Len(Trim(txtReceiver.Text)) > 0 And Len(Trim(txtSubject.Text)) > 0 And Len(Trim(txtMessage.Text)) > 0 Then
    NMCanSave = True
Else
    NMCanSave = False
End If
End Function

Private Sub NMLoadLists()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_Notification_Select '1'")
If rstTemp.RecordCount > 0 Then
    Set msfgNotification.DataSource = rstTemp
    msfgNotification.Visible = True
    msfgNotification.ColSel = 7
    tmrNotify.Enabled = True
Else
    msfgNotification.Visible = False
    tmrNotify.Enabled = False
End If
SendWSRequest "NOTIFY|" & WorkStationName & "|ALL"
Set rstTemp = Nothing
End Sub

Private Sub NMLoadArchive()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("sp_Notification_Select '0'")
If rstTemp.RecordCount > 0 Then
    Set msfgArchive.DataSource = rstTemp
    msfgArchive.Visible = True
Else
    msfgArchive.Visible = False
End If
Set rstTemp = Nothing
End Sub

Private Sub cmdSaveN_Click()
myConnection.Execute "sp_Notification_Save '" & dtStart.Value & _
    "','" & txtReceiver.Text & "','" & txtSubject.Text & "','" & txtMessage.Text & _
    "','" & dtEnd.Value & "','1','" & txtNotificationID.Text & "'"
NMClear
NMLoadLists
NMLoadArchive
End Sub

Private Sub NMsetGrid()
With msfgNotification
    .ColWidth(0) = 0
    .ColWidth(1) = .Width * 0.2
    .ColWidth(2) = .Width * 0.2
    .ColWidth(3) = .Width * 0.3
    .ColWidth(4) = 0
    .ColWidth(5) = .Width * 0.2
    .ColWidth(6) = 0
    .ColWidth(7) = .Width * 0.1
End With
With msfgArchive
    .ColWidth(0) = 0
    .ColWidth(1) = .Width * 0.2
    .ColWidth(2) = .Width * 0.2
    .ColWidth(3) = .Width * 0.3
    .ColWidth(4) = .Width * 0.3
    .ColWidth(5) = .Width * 0.2
    .ColWidth(6) = 0
    .ColWidth(7) = 0
End With
End Sub

Private Function TimerCountDown(timeBase As String, Optional timeMax As String = "") As String
Dim timeH As String, timeM As String, timeS As String
Dim mTimeBase As String
Dim mtimeMax As String
On Error Resume Next
mTimeBase = timeBase
If Len(Trim(timeMax)) > 0 Then
    mtimeMax = Format(timeMax, "dd-MMM-YY HH:mm:ss")
Else
    mtimeMax = Format(Now, "dd-MMM-YY HH:mm:ss")
End If
If CDate(timeBase) < CDate(mtimeMax) Then
    TimerCountDown = "00:00:00"
Else
    timeH = DateDiff("h", Format(mtimeMax, "dd-MMM-YY HH:mm:ss"), mTimeBase)
    timeM = DateDiff("n", Format(mtimeMax, "dd-MMM-YY HH:mm:ss"), mTimeBase)
    timeS = DateDiff("s", Format(mtimeMax, "dd-MMM-YY HH:mm:ss"), mTimeBase)
    TimerCountDown = SetElapseTime(timeH, timeM, timeS)
End If
End Function

Private Sub tmrNotify_Timer()
Dim ctr As Integer
Dim HasArchive As Boolean
CreateLogDir
HasArchive = False
If msfgNotification.Visible Then
    With msfgNotification
        For ctr = 1 To .Rows - 1
            .TextMatrix(ctr, 7) = TimerCountDown(Format(.TextMatrix(ctr, 5), "MM/dd/yyyy HH:nn:ss"))
            If .TextMatrix(ctr, 7) = "00:00:00" Then
                myConnection.Execute "sp_Notification_Archive '" & .TextMatrix(ctr, 0) & "'"
                HasArchive = True
            End If
        Next ctr
        If HasArchive Then
            NMClear
            NMLoadLists
            NMLoadArchive
        End If
    End With
End If
End Sub

Private Sub msfgNotification_DblClick()
    LoadNotifyEdit
End Sub

Private Sub LoadNotifyEdit()
With msfgNotification
    .Enabled = False
    tmrNotify.Enabled = False
    cmdCancel.Visible = True
    txtNotificationID.Text = .TextMatrix(.Row, 0)
    dtStart.Value = .TextMatrix(.Row, 1)
    dtEnd.Value = .TextMatrix(.Row, 5)
    txtReceiver.Text = .TextMatrix(.Row, 2)
    txtSubject.Text = .TextMatrix(.Row, 3)
    txtMessage.Text = .TextMatrix(.Row, 4)
End With
End Sub

Private Sub cmdCancel_Click()
    NMClear
End Sub

Private Function getServerLogin() As String
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("SELECT login_time FROM master.dbo.sysprocesses WHERE spid = 1")
If rstTemp.RecordCount > 0 Then
    getServerLogin = rstTemp.Fields("login_time").Value & ""
Else
    getServerLogin = Format(Now, "mm/dd/yyyy h:nn:ss AMPM")
End If
Set rstTemp = Nothing
End Function

Private Sub SetUptime()
    lblUptime.Caption = SetLapTime(DateDiff("s", ServerLoginTime, Now))
End Sub

Private Sub SaveWebServicesSettings()
    SaveSetting "iResultMon", "WebServices", "MaxConnection", txtMaxConnection.Text
    SaveSetting "iResultMon", "WebServices", "Port", txtPort.Text
    SaveSetting "iResultMon", "WebServices", "HomeDir", txtHomeDirectory.Text
    SaveSetting "iResultMon", "WebServices", "AutoStart", Val(chkWebAutoStart.Value)
    SaveSetting "iResultMon", "WebServices", "DefaultLWP", cboLWP.Text
    SaveSetting "iResultMon", "WebServices", "ServerFooter", rtbFooter.Text
    MsgBox "Web Services Settings Saved Successfully.", vbInformation + vbOKOnly, "Web Services"
End Sub

Private Sub LoadWebServicesSettings()
    txtMaxConnection.Text = GetSetting("iResultMon", "WebServices", "MaxConnection", "150")
    txtPort.Text = GetSetting("iResultMon", "WebServices", "Port", "80")
    txtHomeDirectory.Text = GetSetting("iResultMon", "WebServices", "HomeDir", app.Path & "\")
    chkWebAutoStart.Value = GetSetting("iResultMon", "WebServices", "AutoStart", "0")
    findCboIndex cboLWP, GetSetting("iResultMon", "WebServices", "DefaultLWP", "")
    rtbFooter.Text = GetSetting("iResultMon", "WebServices", "ServerFooter", "<footer></footer>")
    mMaxCurrentProcesses = Val(txtMaxConnection.Text)
    mPort = Val(GetSetting("iResultMon", "WebServices", "Port", "80")) 'Val(txtPort.Text)
    If chkWebAutoStart.Value = 1 Then
        StartWebService
    End If
End Sub

Private Sub SaveWebsockSettings()
    SaveSetting "iResultMon", "WebSocketServices", "Port", txtWebsockPort.Text
    SaveSetting "iResultMon", "WebSocketServices", "Autostart", Val(chkWebSockAutostart.Value)
    SaveSetting "iResultMon", "WebSocketMsgMask", "MessageMask", Val(chkWebSockMsgMask.Value)
    MsgBox "Web Socket Settings Saved Successfully.", vbInformation + vbOKOnly, "Web Socket"
End Sub

Private Sub LoadWebsockSettings()
    txtWebsockPort.Text = GetSetting("iResultMon", "WebSocketServices", "Port", "9998")
    chkWebSockAutostart.Value = Val(GetSetting("iResultMon", "WebSocketServices", "Autostart", "0"))
    chkWebSockMsgMask.Value = Val(GetSetting("iResultMon", "WebSocketMsgMask", "MessageMask", "0"))
    cmdWebsockStart.Enabled = True
    cmdWebsockStop.Enabled = False
    If chkWebSockAutostart.Value = 1 Then
        cmdWebsockStart_Click
    End If
End Sub

Private Sub InitializeWSValues(Clear As Boolean)
Dim ctr As Integer
If Clear Then
    For ctr = 1 To mMaxCurrentProcesses
        Unload wscSender(ctr)
        Unload wscWebsockSender(ctr)
        ReceivedString(ctr) = ""
    Next ctr
    ReDim PostWait(0) As Boolean
    ReDim AsyncRequest(0) As String
    ReDim AsyncWait(0) As Boolean
Else
    For ctr = 1 To mMaxCurrentProcesses
        Load wscSender(ctr)
        Load wscWebsockSender(ctr)
    Next ctr
    ReDim AsyncRequest(mMaxCurrentProcesses) As String
    ReDim AsyncWait(mMaxCurrentProcesses) As Boolean
    ReDim PostWait(mMaxCurrentProcesses) As Boolean
    ReceivedString = Split(String(Val(mMaxCurrentProcesses), "|"), "|")
End If
End Sub

Private Function LoadBinary(ByVal strFileName As String, Optional IsFile As Boolean = True) As String
Dim ff As Integer
If IsFile Then
    ff = FreeFile
    Open strFileName For Binary As #ff
        LoadBinary = Input(FileLen(strFileName), #ff)
    Close #ff
Else
    LoadBinary = strFileName
End If
End Function

Private Function StartWebService() As Boolean
Dim mStarted As Boolean
Dim ctr As Integer
mStarted = False
On Error GoTo ERR_Catcher
'    wscDistributer.Bind GetSetting("iResultMon", "WebServices", "Port", "80"), GetSetting("iResultMon", "Communication", "LOCALIP", wsMain.LocalIP)
    InitializeWSValues False
    wscDistributer.LocalPort = mPort
    wscDistributer.Listen
    lstHistory.Clear
    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & "WebServer started (Local: http://" & _
          wscDistributer.LocalIP & ":" & wscDistributer.LocalPort & _
          "  /  http://" & wscDistributer.LocalHostName & ":" & _
          wscDistributer.LocalPort & ")"
    
    lstHistory.ListIndex = lstHistory.ListCount - 1
    If lstHistory.ListCount > 50 Then
        lstHistory.RemoveItem 0
    End If
    cmdStartWebService.Enabled = False
    cmdStopWebService.Enabled = True
    WebServicesSettings.Enabled = False
    LMSWS.wLocalIP = wscDistributer.LocalIP
    LMSWS.DefaultProfile = GetSetting("iResultMon", "WebServices", "DefaultLWP", "")
    LMSWS.ConnectionString = DBConnectionString
    mStarted = True
    For ctr = 0 To UBound(PostWait)
        PostWait(ctr) = False
    Next ctr
  Exit Function
ERR_Catcher:
  MsgBox "An error happened" & vbCrLf & _
        "Another webserver is probably active and runs on port " & mPort & " listens." & _
        vbCrLf & "Check this and try again later... ", vbCritical
        wscDistributer.Close
        Err.Clear
        mStarted = False
End Function

Private Sub StopWebService()
    InitializeWSValues True
    wscDistributer.Close
    wscWebsock.Close
    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " WebServer stopped"
    lstHistory.ListIndex = lstHistory.ListCount - 1
    If lstHistory.ListCount > 50 Then
        lstHistory.RemoveItem 0
    End If
    cmdStartWebService.Enabled = True
    cmdStopWebService.Enabled = False
    WebServicesSettings.Enabled = True
    LMSWS.CloseSourceDB
End Sub

Private Sub StartWebsocketService()
On Error GoTo errFound
'    wscWebsock.Bind GetSetting("iResultMon", "WebSocketServices", "Port", "9998"), GetSetting("iResultMon", "Communication", "LOCALIP", wsMain.LocalIP)
    wscWebsock.LocalPort = GetSetting("iResultMon", "WebSocketServices", "Port", "9998")
    wscWebsock.Listen
    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & "WebSocket Service started (Local: ws://" & _
          wscWebsock.LocalIP & ":" & wscWebsock.LocalPort & _
          "  /  ws://" & wscWebsock.LocalHostName & ":" & _
          wscWebsock.LocalPort & ")"
    lstHistory.ListIndex = lstHistory.ListCount - 1
    If lstHistory.ListCount > 50 Then
        lstHistory.RemoveItem 0
    End If
    cmdWebsockStart.Enabled = False
    cmdWebsockStop.Enabled = True
    txtWebsockPort.Enabled = False
    chkWebSockAutostart.Enabled = False
    cmdWebsockSave.Enabled = False
    chkWebSockMsgMask.Enabled = False
    LMSWS.wWebsocketPort = wscWebsock.LocalPort
errFound:
    If Err.Number <> 0 Then
        MsgBox "An error happened" & vbCrLf & _
              "Another application is probably active and runs on port " & GetSetting("iResultMon", "WebSocketServices", "Port", "9998") & " listens." & _
              vbCrLf & "Check this and try again later... ", vbCritical
              wscWebsock.Close
    End If
End Sub

Private Sub StopWebsocketService()
    wscWebsock.Close
    lstHistory.AddItem Format(Now, "yyyymmddHHmmss") & " " & "WebSocket Stopped (Local: ws://" & _
          wscWebsock.LocalIP & ":" & wscWebsock.LocalPort & _
          "  /  ws://" & wscWebsock.LocalHostName & ":" & _
          wscWebsock.LocalPort & ")"
    lstHistory.ListIndex = lstHistory.ListCount - 1
    If lstHistory.ListCount > 50 Then
        lstHistory.RemoveItem 0
    End If
    cmdWebsockStart.Enabled = True
    cmdWebsockStop.Enabled = False
    txtWebsockPort.Enabled = True
    chkWebSockAutostart.Enabled = True
    cmdWebsockSave.Enabled = True
    chkWebSockMsgMask.Enabled = True
End Sub

Private Function AddServerFooter(mRequestPage As String) As String
Dim strTemp As String
Dim strFooter As String
strFooter = GetSetting("iResultMon", "WebServices", "ServerFooter", "<footer></footer>")
strTemp = InsertString(mRequestPage, "</BODY>", strFooter, True)
AddServerFooter = strTemp
End Function

Private Sub LoadLWP(mLWP As String)
Dim arrTemp() As String
Dim ctr As Integer
If Len(Trim(mLWP)) > 0 Then
    arrTemp = Split(mLWP, "^")
    With cboLWP
        .AddItem ""
        For ctr = 0 To UBound(arrTemp)
            .AddItem arrTemp(ctr)
        Next ctr
    End With
End If
End Sub

Private Function BrowseForFolder(ByVal lngHwnd As Long, ByVal strPrompt As String) As String

    On Error GoTo ehBrowseForFolder 'Trap for errors

    Dim intNull As Integer
    Dim lngIDList As Long, lngResult As Long
    Dim strPath As String
    Dim udtBI As BrowseInfo

    'Set API properties (housed in a UDT)
    With udtBI
        .lngHwnd = lngHwnd
        .lpszTitle = lstrcat(strPrompt, "")
        .ulFlags = BIF_RETURNONLYFSDIRS
    End With

    'Display the browse folder...
    lngIDList = SHBrowseForFolder(udtBI)

    If lngIDList <> 0 Then
        'Create string of nulls so it will fill in with the path
        strPath = String(MAX_PATH, 0)

        'Retrieves the path selected, places in the null
         'character filled string
        lngResult = SHGetPathFromIDList(lngIDList, strPath)

        'Frees memory
        Call CoTaskMemFree(lngIDList)

        'Find the first instance of a null character,
         'so we can get just the path
        intNull = InStr(strPath, vbNullChar)
        'Greater than 0 means the path exists...
        If intNull > 0 Then
            'Set the value
            strPath = Left(strPath, intNull - 1)
        End If
    End If

    'Return the path name
    BrowseForFolder = strPath
    Exit Function 'Abort

ehBrowseForFolder:

    'Return no value
    BrowseForFolder = Empty

End Function

Private Function GetDBVersion() As String
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tbVersion")
If rstTemp.RecordCount > 0 Then
    GetDBVersion = rstTemp.Fields("Major").Value & "." & rstTemp.Fields("Minor").Value & ""
Else
    GetDBVersion = "Undetermined"
End If
Set rstTemp = Nothing
End Function

Private Function ShowHelp() As String
Dim tempStr As String
tempStr = "BIND        Bind Port to IP" & vbCrLf
tempStr = tempStr & "DB          Display Database Information" & vbCrLf
tempStr = tempStr & "DC          Disconnect from Database" & vbCrLf
tempStr = tempStr & "IPLIST      View IP Address(es) assigned to the Workstation" & vbCrLf
tempStr = tempStr & "LOCALIP     View IP Address used by the application" & vbCrLf
tempStr = tempStr & "LOCALPORT   View Port used by the application" & vbCrLf
tempStr = tempStr & "MESS        Send Message" & vbCrLf
tempStr = tempStr & "OPENDB      Open Database" & vbCrLf
tempStr = tempStr & "PROCESS     Process pending instrument results" & vbCrLf
tempStr = tempStr & "QUIT        Close LMS Director" & vbCrLf
tempStr = tempStr & "VIEWLOG     View Transaction Logs" & vbCrLf
tempStr = tempStr & "PORTSCAN    View Used Ports" & vbCrLf
ShowHelp = tempStr
End Function

Private Sub InitPlugins()
On Error GoTo errFound
    Set LMSWS = CreateObject("LMSwebservices.Parser")
    LMSWS.LWPLocation = app.Path & "\"
    With LMSWS
        Set .Receiver = Me
        .ObjName = "LMSWS"
    End With
errFound:
    If Err.Number = 429 Then
        displayresults "Unable to Initialize LMSwebservices.dll..."
    Else
        displayresults "LMSwebservices.dll Initialization OK..."
    End If
End Sub

Private Function SectionCodeExists(mSection As String) As Boolean
Dim tempStr As String
Dim ctr As Integer
Dim mBool As Boolean
mBool = False
tempStr = UCase(mSection)
'Case "HEMA", "CHEM", "COAG", "MCBO", "MCRO", "BBNK", "HPLC", "PLMO", "IMMU", "HPTH", "CYTO"
With msfgSection
    For ctr = 1 To .Rows - 1
        If .TextMatrix(ctr, 1) = tempStr Then
            mBool = True
            Exit For
        End If
    Next ctr
End With
SectionCodeExists = mBool
End Function

Private Sub TerminateProcess(app_exe As String)
    Dim Process As Object
    For Each Process In GetObject("winmgmts:").ExecQuery("Select Name from Win32_Process Where Name = '" & app_exe & "'")
        Process.Terminate
    Next
End Sub

Private Function IsAppRunning(app_exe As String) As Boolean
    Dim Process As Object
    Dim appRunning As Boolean
    appRunning = False
    For Each Process In GetObject("winmgmts:").ExecQuery("Select Name from Win32_Process Where Name = '" & app_exe & "'")
        If Not appRunning Then
            appRunning = True
        End If
    Next

    IsAppRunning = appRunning
End Function

Public Sub GetDBSettings2()
Dim ProfileNames As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
Dim mDefaultProfile As String
If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
    ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", ""), myKey, True)
Else
    ProfileNames = ""
End If
If Len(Trim(GetSetting("LMS", "DBSettings", "DefaultProfile", ""))) > 0 Then
    mDefaultProfile = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", ""), myKey, True)
Else
    mDefaultProfile = "AUTOSERVER"
End If

If Len(Trim(ProfileNames)) > 0 Then
    arrProfile = Split(ProfileNames, "|")
    For ctr = 0 To UBound(arrProfile)
        If InStr(1, arrProfile(ctr), "^") > 0 Then
            arrProfileVal = Split(arrProfile(ctr), "^")
            If Trim(arrProfileVal(0)) = Trim(mDefaultProfile) Then
                DBServer = arrProfileVal(1)
                DBUserName = arrProfileVal(2)
                DBPassword = arrProfileVal(3)
                DBDatabase = arrProfileVal(4)
                DBServerType = "MSSQL SERVER"
                DBSSPI = arrProfileVal(6)
                If Val(arrProfileVal(6)) = 1 Then
                    Select Case arrProfileVal(8)
                        Case "SQLNCLI11.1"
                            DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;"
                            DBPROVIDER = "SQLNCLI11.1"
                        Case "SQLOLEDB"
                            DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                            DBPROVIDER = "SQLOLEDB"
                        Case Else
                            DBConnectionString = "Provider=SQLOLEDB;Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                            DBPROVIDER = "SQLOLEDB"
                    End Select
                Else
                    DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
                    DBPROVIDER = "SQLOLEDB"
                End If

                SaveSetting "LMS", "DBSettings", "ServerType", Blowfish.EncryptString("MSSQL SERVER", myKey, True)
                If Len(Trim(DBUserName)) > 0 Then SaveSetting "LMS", "MSSQL", "UserName", Blowfish.EncryptString(DBUserName, myKey, True) Else SaveSetting "LMS", "MSSQL", "UserName", ""
                If Len(Trim(DBPassword)) > 0 Then SaveSetting "LMS", "MSSQL", "Password", Blowfish.EncryptString(DBPassword, myKey, True) Else SaveSetting "LMS", "MSSQL", "Password", ""
                If Len(Trim(DBDatabase)) > 0 Then SaveSetting "LMS", "MSSQL", "Database", Blowfish.EncryptString(DBDatabase, myKey, True) Else SaveSetting "LMS", "MSSQL", "Database", ""
                If Len(Trim(DBServer)) > 0 Then SaveSetting "LMS", "MSSQL", "Server", Blowfish.EncryptString(DBServer, myKey, True) Else SaveSetting "LMS", "MSSQL", "Server", ""
                If Len(Trim(DBSSPI)) > 0 Then SaveSetting "LMS", "MSSQL", "SSPI", Blowfish.EncryptString(DBSSPI, myKey, True) Else SaveSetting "LMS", "MSSQL", "SSPI", "0"
                
                Exit For
            End If
        End If
    Next ctr
End If
End Sub

