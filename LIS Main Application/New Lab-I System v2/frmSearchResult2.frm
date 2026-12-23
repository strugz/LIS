VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSearchResult2 
   Appearance      =   0  'Flat
   BackColor       =   &H00404040&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Search Result"
   ClientHeight    =   8565
   ClientLeft      =   465
   ClientTop       =   2070
   ClientWidth     =   19110
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   8565
   ScaleWidth      =   19110
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox cmdReTranmit 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   555
      Left            =   4260
      ScaleHeight     =   555
      ScaleWidth      =   525
      TabIndex        =   75
      ToolTipText     =   "Send Result to HIS"
      Top             =   2760
      Width           =   525
      Begin VB.Image imgTransHis 
         Height          =   465
         Left            =   30
         Picture         =   "frmSearchResult2.frx":0000
         Stretch         =   -1  'True
         ToolTipText     =   "Send Result to HIS"
         Top             =   30
         Width           =   420
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   435
      Left            =   1230
      ScaleHeight     =   405
      ScaleWidth      =   2865
      TabIndex        =   35
      Top             =   1170
      Visible         =   0   'False
      Width           =   2895
      Begin VB.PictureBox Picture2 
         Height          =   345
         Left            =   0
         ScaleHeight     =   285
         ScaleWidth      =   2235
         TabIndex        =   36
         Top             =   0
         Width           =   2295
      End
   End
   Begin VB.PictureBox tempPic 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   345
      Left            =   90
      ScaleHeight     =   345
      ScaleWidth      =   435
      TabIndex        =   34
      Top             =   480
      Visible         =   0   'False
      Width           =   435
   End
   Begin MSComctlLib.ImageList imgImages3 
      Left            =   480
      Top             =   1890
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   15
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1002
            Key             =   "newrequest"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1CDC
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":29B6
            Key             =   "ongoing"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":3690
            Key             =   "ready"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":436A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":5044
            Key             =   "checkin"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":5D1E
            Key             =   "printed"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":69F8
            Key             =   "saved"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":76D2
            Key             =   "unapprove"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":83AC
            Key             =   "cancel"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":8746
            Key             =   "canceloverlay"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":9420
            Key             =   "supp1"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":A0FA
            Key             =   "supp2"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":ADD4
            Key             =   "supp3"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":BAAE
            Key             =   "checkinloc"
         EndProperty
      EndProperty
   End
   Begin VB.Timer tmrHighlight 
      Interval        =   350
      Left            =   480
      Top             =   30
   End
   Begin VB.PictureBox picPopup 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3195
      Left            =   1830
      ScaleHeight     =   3195
      ScaleWidth      =   2865
      TabIndex        =   20
      Top             =   5070
      Visible         =   0   'False
      Width           =   2865
      Begin VB.Frame fraPopupMenu 
         BorderStyle     =   0  'None
         Height          =   3195
         Left            =   -90
         TabIndex        =   21
         Top             =   0
         Width           =   2925
         Begin VB.Image imgIcons 
            Height          =   270
            Index           =   9
            Left            =   120
            Picture         =   "frmSearchResult2.frx":C788
            Stretch         =   -1  'True
            Top             =   2820
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   2
            Left            =   120
            Picture         =   "frmSearchResult2.frx":EAFA
            Stretch         =   -1  'True
            Top             =   630
            Width           =   240
         End
         Begin VB.Line Line1 
            BorderColor     =   &H8000000A&
            X1              =   420
            X2              =   420
            Y1              =   -30
            Y2              =   3210
         End
         Begin VB.Shape shpBorder 
            BackColor       =   &H8000000A&
            BorderColor     =   &H8000000A&
            Height          =   3195
            Left            =   90
            Top             =   0
            Width           =   2865
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   1
            Left            =   120
            Picture         =   "frmSearchResult2.frx":EE3C
            Top             =   330
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   3
            Left            =   120
            Picture         =   "frmSearchResult2.frx":F250
            Stretch         =   -1  'True
            Top             =   900
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   0
            Left            =   120
            Picture         =   "frmSearchResult2.frx":F5EA
            Top             =   60
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   4
            Left            =   120
            Picture         =   "frmSearchResult2.frx":F9DC
            Top             =   1200
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   5
            Left            =   120
            Picture         =   "frmSearchResult2.frx":FF66
            Top             =   1500
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   7
            Left            =   120
            Picture         =   "frmSearchResult2.frx":10968
            Stretch         =   -1  'True
            Top             =   2100
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   6
            Left            =   120
            Picture         =   "frmSearchResult2.frx":10D3C
            Stretch         =   -1  'True
            Top             =   1800
            Width           =   240
         End
         Begin VB.Image imgIcons 
            Height          =   240
            Index           =   8
            Left            =   120
            Picture         =   "frmSearchResult2.frx":1112E
            Top             =   2490
            Width           =   240
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "          Open Request"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   285
            Index           =   0
            Left            =   30
            TabIndex        =   29
            Top             =   60
            Width           =   2865
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "          Check - In"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   1
            Left            =   30
            TabIndex        =   28
            Top             =   300
            Width           =   2895
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "          Print Label"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   3
            Left            =   30
            TabIndex        =   27
            Top             =   870
            Width           =   2925
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "          Print Preview"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   4
            Left            =   30
            TabIndex        =   25
            Top             =   1170
            Width           =   2895
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "          Print Form"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   5
            Left            =   30
            TabIndex        =   26
            Top             =   1470
            Width           =   2895
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "           Edit Request"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   6
            Left            =   0
            TabIndex        =   23
            Top             =   1770
            Width           =   2925
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "           Run / Rerun Test"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   7
            Left            =   0
            TabIndex        =   24
            Top             =   2070
            Width           =   2925
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "           Check - Out Result"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   8
            Left            =   0
            TabIndex        =   22
            Top             =   2460
            Width           =   2925
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "           Check - In Specimen"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   2
            Left            =   -30
            TabIndex        =   32
            Top             =   600
            Width           =   2985
         End
         Begin VB.Label lblMenu 
            Appearance      =   0  'Flat
            Caption         =   "           Print Consolidated Result"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   315
            Index           =   9
            Left            =   0
            TabIndex        =   76
            Top             =   2850
            Width           =   2925
         End
      End
   End
   Begin VB.Frame fraPopUp 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2595
      Left            =   11130
      TabIndex        =   8
      Top             =   1830
      Visible         =   0   'False
      Width           =   2415
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   375
         Left            =   3300
         TabIndex        =   3
         Top             =   1200
         Width           =   1725
      End
      Begin VB.CommandButton cmdOpen 
         Caption         =   "Edit [Enter]"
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
         Left            =   3300
         Picture         =   "frmSearchResult2.frx":11B30
         TabIndex        =   0
         Top             =   30
         Width           =   1725
      End
      Begin VB.CommandButton cmdPreview 
         Caption         =   "Preview [F5]"
         Height          =   375
         Left            =   3300
         TabIndex        =   1
         Top             =   420
         Width           =   1725
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print [F6]"
         Height          =   375
         Left            =   3300
         TabIndex        =   2
         Top             =   810
         Width           =   1725
      End
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Cancel [Esc]"
         Height          =   375
         Left            =   3300
         TabIndex        =   4
         Top             =   1530
         Width           =   1725
      End
      Begin VB.Image Image8 
         Height          =   240
         Left            =   120
         Picture         =   "frmSearchResult2.frx":11ED9
         Stretch         =   -1  'True
         Top             =   390
         Width           =   270
      End
      Begin VB.Label lblMerge 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [F9] - Merge"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   60
         TabIndex        =   17
         Top             =   390
         Width           =   2295
      End
      Begin VB.Image Image7 
         Height          =   240
         Left            =   150
         Picture         =   "frmSearchResult2.frx":1231B
         Top             =   750
         Width           =   240
      End
      Begin VB.Label lblUpload 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [F8] - Upload"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   60
         TabIndex        =   16
         Top             =   750
         Width           =   2295
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FF8B22&
         Caption         =   "lblSample"
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   420
         TabIndex        =   15
         Top             =   4620
         Width           =   2895
      End
      Begin VB.Image Image6 
         Height          =   240
         Left            =   150
         Picture         =   "frmSearchResult2.frx":128A5
         Top             =   2190
         Width           =   240
      End
      Begin VB.Image Image5 
         Height          =   240
         Left            =   3330
         Picture         =   "frmSearchResult2.frx":132A7
         Top             =   2070
         Width           =   240
      End
      Begin VB.Image Image4 
         Height          =   240
         Left            =   150
         Picture         =   "frmSearchResult2.frx":13CA9
         Top             =   1800
         Width           =   240
      End
      Begin VB.Image Image3 
         Height          =   405
         Left            =   90
         Picture         =   "frmSearchResult2.frx":146AB
         Stretch         =   -1  'True
         Top             =   1380
         Width           =   345
      End
      Begin VB.Image Image2 
         Height          =   240
         Left            =   120
         Picture         =   "frmSearchResult2.frx":14BB2
         Top             =   60
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Left            =   180
         Picture         =   "frmSearchResult2.frx":155B4
         Top             =   1110
         Width           =   240
      End
      Begin VB.Label lblArchive 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Archive / Delete"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   3240
         TabIndex        =   14
         Top             =   2010
         Width           =   1755
      End
      Begin VB.Label lblCancel 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           Cancel Menu"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   60
         TabIndex        =   13
         Top             =   2160
         Width           =   2295
      End
      Begin VB.Label lblDelete 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [Shift+ Del] - Delete"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   60
         TabIndex        =   12
         Top             =   1800
         Width           =   2295
      End
      Begin VB.Label lblPrint 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [F6] - Print"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   60
         TabIndex        =   11
         Top             =   1440
         Width           =   2295
      End
      Begin VB.Label lblPreview 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [F5] - Preview"
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   60
         TabIndex        =   10
         Top             =   1110
         Width           =   2295
      End
      Begin VB.Label lblEdit 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          [Enter] - Edit"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   60
         TabIndex        =   9
         Top             =   60
         Width           =   2295
      End
   End
   Begin VB.Timer tmrLoad 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   30
      Top             =   30
   End
   Begin MSComctlLib.ImageList imgImages2 
      Left            =   330
      Top             =   2640
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16777215
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   21
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":15B3E
            Key             =   "newrequest"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":15F38
            Key             =   "checkin"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1635C
            Key             =   "ongoing"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":16781
            Key             =   "ready"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":16B85
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":16F8D
            Key             =   "new"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":17389
            Key             =   "printed"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":177A8
            Key             =   "saved"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":17BBB
            Key             =   "unapprove"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":17FAD
            Key             =   "cancel"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":18347
            Key             =   "canceloverlay"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":186E1
            Key             =   "supp1"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":18A7B
            Key             =   "supp2"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":18E15
            Key             =   "supp3"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":191AF
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":19549
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":198E3
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":19C7D
            Key             =   "checkinloc"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":19FCF
            Key             =   "hold"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1A369
            Key             =   "folder"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1A722
            Key             =   "folderopen"
         EndProperty
      EndProperty
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   180
      TabIndex        =   6
      Top             =   4260
      Visible         =   0   'False
      Width           =   4815
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search Result"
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
         TabIndex        =   7
         Top             =   150
         Width           =   1350
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   495
      Index           =   0
      Left            =   10350
      TabIndex        =   5
      Top             =   6330
      Visible         =   0   'False
      Width           =   2955
   End
   Begin MSComctlLib.ImageList imlImages 
      Left            =   1200
      Top             =   2670
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1AAEF
            Key             =   "saved"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1B501
            Key             =   "printed"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult2.frx":1BA9B
            Key             =   "new"
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picPopupShadow 
      BackColor       =   &H80000015&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   3255
      Left            =   1830
      ScaleHeight     =   3255
      ScaleWidth      =   2895
      TabIndex        =   30
      Top             =   5070
      Visible         =   0   'False
      Width           =   2895
   End
   Begin TabDlg.SSTab tabSection 
      Height          =   6915
      Left            =   5970
      TabIndex        =   18
      Top             =   150
      Visible         =   0   'False
      Width           =   12825
      _ExtentX        =   22622
      _ExtentY        =   12197
      _Version        =   393216
      Style           =   1
      Tabs            =   1
      TabsPerRow      =   9
      TabHeight       =   1235
      ShowFocusRect   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "NO DEFINED SECTION"
      TabPicture(0)   =   "frmSearchResult2.frx":1C4AD
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblWidthTest"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "picTabBG(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "msfgResult(0)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "vscGrid(0)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdFilter"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "HTOP(0)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "HBOT(0)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "HLFT(0)"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "HRGT(0)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "HSBOT(0)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "HSTOP(0)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "HSRGT(0)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "HVTOP(0)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "HVBOT(0)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "HVRGT(0)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "HVLFT(0)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "picTools"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "tmrAnimate"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "tmrAnimateDown"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "picTransfer(0)"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).ControlCount=   20
      Begin VB.PictureBox picTransfer 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   400
         Index           =   0
         Left            =   2640
         ScaleHeight     =   405
         ScaleWidth      =   405
         TabIndex        =   53
         Top             =   4200
         Visible         =   0   'False
         Width           =   400
         Begin VB.Image imgTransfer 
            Height          =   405
            Index           =   0
            Left            =   0
            Picture         =   "frmSearchResult2.frx":1C4C9
            Stretch         =   -1  'True
            Top             =   60
            Width           =   420
         End
      End
      Begin VB.Timer tmrAnimateDown 
         Enabled         =   0   'False
         Interval        =   1
         Left            =   1380
         Top             =   3990
      End
      Begin VB.Timer tmrAnimate 
         Enabled         =   0   'False
         Interval        =   1
         Left            =   780
         Top             =   3990
      End
      Begin VB.PictureBox picTools 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000D&
         FillStyle       =   0  'Solid
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   270
         Picture         =   "frmSearchResult2.frx":1C853
         ScaleHeight     =   465
         ScaleWidth      =   18885
         TabIndex        =   52
         Top             =   5100
         Width           =   18915
         Begin VB.PictureBox picMenu 
            Appearance      =   0  'Flat
            BackColor       =   &H00404040&
            ForeColor       =   &H80000008&
            Height          =   465
            Left            =   2610
            ScaleHeight     =   435
            ScaleWidth      =   18555
            TabIndex        =   64
            Top             =   0
            Width           =   18585
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   1
               Left            =   1980
               Picture         =   "frmSearchResult2.frx":1CB95
               Top             =   60
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   2
               Left            =   3930
               Picture         =   "frmSearchResult2.frx":1CFA9
               Stretch         =   -1  'True
               Top             =   60
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   3
               Left            =   5880
               Picture         =   "frmSearchResult2.frx":1D2EB
               Stretch         =   -1  'True
               Top             =   60
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   4
               Left            =   7860
               Picture         =   "frmSearchResult2.frx":1D685
               Top             =   60
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   5
               Left            =   9780
               Picture         =   "frmSearchResult2.frx":1DC0F
               Top             =   90
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   6
               Left            =   11730
               Picture         =   "frmSearchResult2.frx":1E611
               Stretch         =   -1  'True
               Top             =   60
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   7
               Left            =   14010
               Picture         =   "frmSearchResult2.frx":1EA03
               Stretch         =   -1  'True
               Top             =   60
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   8
               Left            =   16350
               Picture         =   "frmSearchResult2.frx":1EDD7
               Top             =   120
               Width           =   240
            End
            Begin VB.Image imgVIcons 
               Height          =   240
               Index           =   0
               Left            =   45
               Picture         =   "frmSearchResult2.frx":1F7D9
               Top             =   60
               Width           =   240
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Open Request"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   0
               Left            =   30
               TabIndex        =   65
               Top             =   30
               Width           =   1890
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Check - In"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   1
               Left            =   1950
               TabIndex        =   72
               Top             =   30
               Width           =   1935
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Check-In Specimen"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   2
               Left            =   3900
               TabIndex        =   73
               Top             =   30
               Width           =   1935
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Barcode Print"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   3
               Left            =   5850
               TabIndex        =   71
               Top             =   30
               Width           =   1935
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Preview Form"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   4
               Left            =   7800
               TabIndex        =   70
               Top             =   30
               Width           =   1935
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Print Form"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   5
               Left            =   9750
               TabIndex        =   69
               Top             =   30
               Width           =   1935
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Edit Request"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   6
               Left            =   11700
               TabIndex        =   68
               Top             =   30
               Width           =   2265
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Caption         =   "      Run / Rerun Test"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   375
               Index           =   7
               Left            =   13980
               TabIndex        =   67
               Top             =   30
               Width           =   2265
            End
            Begin VB.Label lblVMenu 
               Appearance      =   0  'Flat
               Caption         =   "      Check - Out Result"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   255
               Index           =   8
               Left            =   16260
               TabIndex        =   66
               Top             =   90
               Width           =   2265
            End
         End
         Begin VB.PictureBox picProgress 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   495
            Left            =   420
            ScaleHeight     =   495
            ScaleWidth      =   2205
            TabIndex        =   56
            Top             =   0
            Width           =   2205
            Begin VB.PictureBox shProgress 
               Appearance      =   0  'Flat
               BackColor       =   &H0000C000&
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   90
               ScaleHeight     =   255
               ScaleWidth      =   825
               TabIndex        =   58
               Top             =   90
               Width           =   855
               Begin VB.Label lblProgressStatus2 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  Caption         =   "New Request"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00404000&
                  Height          =   255
                  Left            =   60
                  TabIndex        =   59
                  Top             =   0
                  Width           =   1545
               End
            End
            Begin VB.PictureBox shProgress2 
               Appearance      =   0  'Flat
               BackColor       =   &H80000015&
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   120
               ScaleHeight     =   255
               ScaleMode       =   0  'User
               ScaleWidth      =   1605
               TabIndex        =   60
               Top             =   90
               Width           =   1515
               Begin VB.Label lblProgressStatus1 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  Caption         =   "New Request"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00E0E0E0&
                  Height          =   345
                  Left            =   -150
                  TabIndex        =   61
                  Top             =   0
                  Width           =   1935
               End
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               Caption         =   "Done by AAA"
               ForeColor       =   &H8000000E&
               Height          =   225
               Left            =   2250
               TabIndex        =   63
               Top             =   240
               Width           =   3045
            End
            Begin VB.Label lblLastTransLn1 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               Caption         =   "Approved and Released"
               ForeColor       =   &H8000000E&
               Height          =   225
               Left            =   2250
               TabIndex        =   62
               Top             =   30
               Width           =   3045
            End
            Begin VB.Label lblProgressStatusPercent 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "80%"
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
               Height          =   195
               Left            =   1770
               TabIndex        =   57
               Top             =   90
               Width           =   345
            End
            Begin VB.Shape shProgressBorder 
               BackColor       =   &H000080FF&
               BorderColor     =   &H8000000E&
               BorderWidth     =   2
               Height          =   345
               Left            =   60
               Top             =   60
               Width           =   2100
            End
            Begin VB.Shape Shape10 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   1  'Opaque
               BorderColor     =   &H80000015&
               BorderStyle     =   0  'Transparent
               BorderWidth     =   6
               Height          =   345
               Left            =   1740
               Top             =   60
               Width           =   420
            End
            Begin VB.Shape shProgressBG 
               BackColor       =   &H80000015&
               BackStyle       =   1  'Opaque
               BorderColor     =   &H00000000&
               BorderStyle     =   0  'Transparent
               Height          =   465
               Left            =   0
               Top             =   15
               Width           =   5385
            End
         End
         Begin VB.PictureBox picHideTool 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   465
            Left            =   0
            ScaleHeight     =   465
            ScaleWidth      =   555
            TabIndex        =   54
            Top             =   0
            Width           =   555
            Begin VB.Label lbtnHide 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               Caption         =   "^"
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   18
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   405
               Left            =   90
               TabIndex        =   55
               Top             =   90
               Width           =   285
            End
         End
      End
      Begin VB.PictureBox HVLFT 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   345
         Index           =   0
         Left            =   540
         ScaleHeight     =   345
         ScaleWidth      =   15
         TabIndex        =   51
         Top             =   5940
         Visible         =   0   'False
         Width           =   15
      End
      Begin VB.PictureBox HVRGT 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   345
         Index           =   0
         Left            =   480
         ScaleHeight     =   345
         ScaleWidth      =   15
         TabIndex        =   50
         Top             =   5940
         Visible         =   0   'False
         Width           =   15
      End
      Begin VB.PictureBox HVBOT 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   15
         Index           =   0
         Left            =   120
         ScaleHeight     =   15
         ScaleWidth      =   2895
         TabIndex        =   49
         Top             =   6690
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.PictureBox HVTOP 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   15
         Index           =   0
         Left            =   120
         ScaleHeight     =   15
         ScaleWidth      =   2895
         TabIndex        =   48
         Top             =   6750
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.PictureBox HSRGT 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   345
         Index           =   0
         Left            =   330
         ScaleHeight     =   345
         ScaleWidth      =   15
         TabIndex        =   47
         Top             =   5940
         Visible         =   0   'False
         Width           =   15
      End
      Begin VB.PictureBox HSTOP 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   15
         Index           =   0
         Left            =   120
         ScaleHeight     =   15
         ScaleWidth      =   2895
         TabIndex        =   46
         Top             =   6480
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.PictureBox HSBOT 
         BackColor       =   &H80000010&
         BorderStyle     =   0  'None
         Height          =   15
         Index           =   0
         Left            =   120
         ScaleHeight     =   15
         ScaleWidth      =   2895
         TabIndex        =   45
         Top             =   6540
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.PictureBox HRGT 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         Height          =   345
         Index           =   0
         Left            =   210
         ScaleHeight     =   345
         ScaleWidth      =   15
         TabIndex        =   44
         Top             =   5940
         Visible         =   0   'False
         Width           =   15
      End
      Begin VB.PictureBox HLFT 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         Height          =   345
         Index           =   0
         Left            =   150
         ScaleHeight     =   345
         ScaleWidth      =   15
         TabIndex        =   43
         Top             =   5940
         Visible         =   0   'False
         Width           =   15
      End
      Begin VB.PictureBox HBOT 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         Height          =   15
         Index           =   0
         Left            =   120
         ScaleHeight     =   15
         ScaleWidth      =   2895
         TabIndex        =   42
         Top             =   6390
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.PictureBox HTOP 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         Height          =   15
         Index           =   0
         Left            =   120
         ScaleHeight     =   15
         ScaleWidth      =   2895
         TabIndex        =   41
         Top             =   6330
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.CommandButton cmdFilter 
         Height          =   315
         Left            =   3450
         Picture         =   "frmSearchResult2.frx":1FBCB
         TabIndex        =   33
         Top             =   4200
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.VScrollBar vscGrid 
         Height          =   2385
         Index           =   0
         Left            =   4140
         Min             =   1
         TabIndex        =   19
         Top             =   1140
         Value           =   1
         Width           =   285
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   2685
         Index           =   0
         Left            =   780
         TabIndex        =   31
         Top             =   1110
         Visible         =   0   'False
         Width           =   4665
         _ExtentX        =   8229
         _ExtentY        =   4736
         _Version        =   393216
         BackColor       =   16777215
         Cols            =   16
         RowHeightMin    =   450
         BackColorFixed  =   10906411
         ForeColorFixed  =   16777215
         GridColor       =   -2147483648
         AllowBigSelection=   0   'False
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
         AllowUserResizing=   1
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
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   16
         _Band(0).GridLinesBand=   0
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
      Begin VB.PictureBox picTabBG 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2685
         Index           =   0
         Left            =   30
         ScaleHeight     =   2685
         ScaleWidth      =   705
         TabIndex        =   38
         Top             =   1110
         Visible         =   0   'False
         Width           =   705
         Begin VB.Label lblStatus 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Status"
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
            Height          =   330
            Index           =   0
            Left            =   0
            TabIndex        =   40
            Top             =   0
            Width           =   615
         End
      End
      Begin VB.Label lblWidthTest 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Width Tester"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   960
         TabIndex        =   74
         Top             =   5700
         Visible         =   0   'False
         Width           =   1065
      End
   End
   Begin VB.PictureBox picTab 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H0085141D&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   2310
      ScaleHeight     =   615
      ScaleWidth      =   1515
      TabIndex        =   37
      Top             =   2820
      Visible         =   0   'False
      Width           =   1545
      Begin VB.Label lblTab 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tab Label"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   60
         TabIndex        =   39
         Top             =   330
         Visible         =   0   'False
         Width           =   1290
      End
   End
   Begin VB.Shape Shape9 
      FillColor       =   &H000080FF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   1950
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape8 
      FillColor       =   &H00C0C0FF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   4860
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape7 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   4500
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape6 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   4140
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape5 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   3780
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape4 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   3420
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   2340
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape2 
      FillColor       =   &H00C0FFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   2700
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Shape Shape3 
      FillColor       =   &H00C0E0FF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   3060
      Top             =   2130
      Visible         =   0   'False
      Width           =   375
   End
End
Attribute VB_Name = "frmSearchResult2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private cForms As New ClassForms
Private eConnection As New adodb.Connection
Private rstSections As New adodb.Recordset
Private rstResults As New adodb.Recordset
Private mSortAsc As Boolean
Private yTrans As String

Private arrPatientName As String
Private arrResultDate As String
Private arrSequenceNum As String

Private arrSampleDetails As String
Private MyToolTip As cTooltip

Private mMouseClick As Byte
Private cMouseRow As Long

Private mQuery As String
Private SectionIDTab() As String
Private DefaultInstrument() As String
Private suppCol As Integer
Private SpecimenProperties As String
Private Forecolor2 As Long
Private Forecolor3 As Long
Private Forecolor4 As Long
Private Forecolor5 As Long
Private Forecolor6 As Long
Private Forecolor7 As Long
Private Forecolor9 As Long

Private Declare Function CreateRectRgn Lib "gdi32" (ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
Private Declare Function CreateEllipticRgn Lib "gdi32" (ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
Private Declare Function CombineRgn Lib "gdi32" (ByVal hDestRgn As Long, ByVal hSrcRgn1 As Long, ByVal hSrcRgn2 As Long, ByVal nCombineMode As Long) As Long
Private Declare Function SetWindowRgn Lib "user32" (ByVal hwnd As Long, ByVal hRgn As Long, ByVal bRedraw As Long) As Long

Private LostFocus As Boolean
Private LoadingSection As Boolean
Const FormParam As String = "<REQUESTID>|<SAMPLEID>|<USERID>|"
Private FormValue As String

Private Sub cmdCancel_Click()
    picPopup.Visible = False
    picPopupShadow.Visible = False
    fraBody(0).Enabled = True
End Sub

Private Sub cmdDelete_Click()
Dim ctrStart As Integer
    ctrStart = IIf(msfgResult(tabSection.Tab).Row > msfgResult(tabSection.Tab).RowSel, msfgResult(tabSection.Tab).RowSel, msfgResult(tabSection.Tab).Row)
    picPopup.Visible = False
    picPopupShadow.Visible = False
    fraBody(0).Enabled = True
    If msfgResult(tabSection.Tab).Row = msfgResult(tabSection.Tab).RowSel Then
        If MsgBox("Are you sure you want to delete this item?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
            DeleteResults
            setIcons2 tabSection.Tab, msfgResult(tabSection.Tab).TopRow
        Else
            msfgResult(tabSection.Tab).SetFocus
        End If
    Else
        If MsgBox("Are you sure you want to delete these items?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
            DoEvents
            DeleteResults
            setIcons2 tabSection.Tab, msfgResult(tabSection.Tab).TopRow
        Else
            msfgResult(tabSection.Tab).SetFocus
        End If
    End If
    If msfgResult(tabSection.Tab).Rows <= ctrStart Then
        msfgResult(tabSection.Tab).Row = msfgResult(tabSection.Tab).Rows - 1
        If UserRights = "4" Or UserRights = "5" Then msfgResult(tabSection.Tab).ColSel = 13 Else msfgResult(tabSection.Tab).ColSel = 15
    Else
        msfgResult(tabSection.Tab).Row = ctrStart
        If UserRights = "4" Or UserRights = "5" Then msfgResult(tabSection.Tab).ColSel = 13 Else msfgResult(tabSection.Tab).ColSel = 15
    End If
End Sub

Private Sub cmdOpen_Click()
    picPopup.Visible = False
    picPopupShadow.Visible = False
    fraBody(0).Enabled = True
    msfgResult_DblClick tabSection.Tab
End Sub

Private Sub ShowPrintPreview(mIndex As Integer, Optional ShowPrintButton As Boolean = True)
Dim ctrStart As Long
Dim ctrLast As Long
'Dim rstDefaultReport As ADODB.Recordset
Dim tempReport As String
    ctrStart = msfgResult(mIndex).Row
    ctrLast = msfgResult(mIndex).RowSel
    picPopup.Visible = False
    picPopupShadow.Visible = False
    fraBody(0).Enabled = True
    If Len(Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4))) > 0 Then
        tempReport = getDefaultSectionReport(True)
        Me.MousePointer = 11
        If msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5) = "7" Then
            HostSA.PrintCancelledReport Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 10)) & "_CANCELLED_REPORT", False, ShowPrintButton, Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4)), UserID, msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5)
        Else
            HostSA.showResultPrintPreview Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4)), ShowPrintButton, tempReport, , , UserID, msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5)
        End If
        Me.MousePointer = 0
    Else
        If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
            With msfgResult(mIndex)
                HostSA.showResultAutoPrint GetSetting("LMS", "Settings", "ProfileID", "1"), InstrumentID, .TextMatrix(.Row, 3), .TextMatrix(.Row, 6), .TextMatrix(.Row, 1)
            End With
        End If
    End If
End Sub

Private Sub cmdPreview_Click()
    Select Case UserRights
        Case "1", "2"
            ShowPrintPreview tabSection.Tab
        Case "3", "4", "5"
            If GetUserAllowPrint(UserID) = "1" Then
                ShowPrintPreview tabSection.Tab, True
            Else
                ShowPrintPreview tabSection.Tab, False
            End If
    End Select
End Sub

Private Sub cmdPrint_Click()
Dim ctrStart As Integer
Dim ctrLast As Integer
    ctrStart = msfgResult(tabSection.Tab).Row
    ctrLast = msfgResult(tabSection.Tab).RowSel
    picPopup.Visible = False
    picPopupShadow.Visible = False
    fraBody(0).Enabled = True
    If MsgBox("Are you sure you want to Print the selected item(s)?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
        PrintResults
    End If
    msfgResult(tabSection.Tab).Row = ctrStart
    msfgResult(tabSection.Tab).RowSel = ctrLast
    If UserRights = "4" Or UserRights = "5" Then msfgResult(tabSection.Tab).ColSel = 13 Else msfgResult(tabSection.Tab).ColSel = 15
End Sub

Private Sub Form_Deactivate()
    picPopup.Visible = False
    picPopupShadow.Visible = False
    fraBody(0).Enabled = True
End Sub
'

Private Sub LoadSections()
Dim ctr As Integer
Dim cCount As Integer
Dim mSection As String
Dim mIDefault As String
Dim myTab As MSComctlLib.Tab
Dim LoadError As String
On Error GoTo errFound
frmSearch.cmdSearch.Enabled = False
frmLoading.Show
frmLoading.Left = (Me.Left + (Me.Width / 2)) - (frmLoading.Width / 2)
frmLoading.Top = (Me.Top + (Me.Height / 2)) - (frmLoading.Height / 2)
frmLoading.ProgressBar.Value = frmLoading.ProgressBar.Value + 1
frmLoading.lblStatus.Caption = "LOADING SECTION..."
DoEvents
mSection = ""
LoadError = ""
tabSection.Left = Me.ScaleLeft
tabSection.Top = Me.ScaleTop
tabSection.Width = Me.ScaleWidth
tabSection.Height = Me.ScaleHeight

Select Case UserRights
    Case 1, 2, 3
        suppCol = 11
        Set rstSections = eConnection.Execute("sp_GetUserSection '" & UserID & "'")
        If rstSections.RecordCount > 0 Then
            LoadingSection = True
            rstSections.MoveFirst
            tabSection.Tabs = rstSections.RecordCount
            For ctr = 1 To rstSections.RecordCount
                frmLoading.ProgressBar.Value = frmLoading.ProgressBar.Value + Int(99 / rstSections.RecordCount)
                frmLoading.lblStatus.Caption = "LOADING " & rstSections.Fields("SECTIONNAME").Value & "..."
'                DoEvents
                cCount = ctr - 1
                tabSection.Tab = cCount
                If cCount > 0 Then
                    Load picTabBG(cCount)
                    Load HTOP(cCount)
                    Load HLFT(cCount)
                    Load HBOT(cCount)
                    Load HRGT(cCount)
                    Load HSTOP(cCount)
                    Load HSBOT(cCount)
                    Load HSRGT(cCount)
                    Load HVTOP(cCount)
                    Load HVBOT(cCount)
                    Load HVLFT(cCount)
                    Load HVRGT(cCount)
                    Load msfgResult(cCount)
                    Load vscGrid(cCount)
                    Load lblStatus(cCount)
                    Load picTransfer(cCount)
                    Load imgTransfer(cCount)
                    Set picTabBG(cCount).Container = tabSection
                    Set msfgResult(cCount).Container = tabSection
                    Set vscGrid(cCount).Container = tabSection
                    Set HTOP(cCount).Container = tabSection
                    Set HLFT(cCount).Container = tabSection
                    Set HRGT(cCount).Container = tabSection
                    Set HBOT(cCount).Container = tabSection
                    Set HSBOT(cCount).Container = tabSection
                    Set HSTOP(cCount).Container = tabSection
                    Set HSRGT(cCount).Container = tabSection
                    Set HVBOT(cCount).Container = tabSection
                    Set HVTOP(cCount).Container = tabSection
                    Set HVRGT(cCount).Container = tabSection
                    Set HVRGT(cCount).Container = tabSection
                    Set lblStatus(cCount).Container = picTabBG(cCount)
                    Set imgTransfer(cCount).Container = picTransfer(cCount)
                    Set picTransfer(cCount).Container = tabSection
                    lblStatus(cCount).Visible = True
                    vscGrid(cCount).Visible = True
                    mSection = mSection & "|" & rstSections.Fields("SectionID").Value
                    mIDefault = mIDefault & "|" & rstSections.Fields("InstrumentTemplate").Value
                Else
                    mSection = rstSections.Fields("SectionID").Value & ""
                    mIDefault = rstSections.Fields("InstrumentTemplate").Value & ""
                    Set picTabBG(0).Container = tabSection
                    Set msfgResult(0).Container = tabSection
                    Set vscGrid(0).Container = tabSection
                    Set HTOP(0).Container = tabSection
                    Set HLFT(0).Container = tabSection
                    Set HBOT(0).Container = tabSection
                    Set HRGT(0).Container = tabSection
                    Set HSBOT(0).Container = tabSection
                    Set HSTOP(0).Container = tabSection
                    Set HSRGT(0).Container = tabSection
                    Set HVBOT(0).Container = tabSection
                    Set HVTOP(0).Container = tabSection
                    Set HVRGT(0).Container = tabSection
                    Set HVRGT(0).Container = tabSection
                    Set lblStatus(0).Container = picTabBG(0)
                    Set picTransfer(cCount).Container = tabSection
                    lblStatus(0).Visible = True
                    lblStatus(cCount).Top = picTabBG(cCount).Height - lblStatus(cCount).Height
                    lblStatus(cCount).Left = 0
                    lblStatus(cCount).ZOrder 1
                End If
                SectionIDTab = Split(mSection, "|")
                DefaultInstrument = Split(mIDefault, "|")
                Set rstResults = eConnection.Execute(Replace(mQuery, "<SECTIONID>", rstSections.Fields("SECTIONID").Value & ""))
                If LoadError = "QUERYERROR" Then
                    msfgResult(cCount).Visible = False
                    lblStatus(cCount).Visible = True
                    tabSection.TabCaption(cCount) = ""
                    SaveSectionTab rstSections.Fields("SECTIONNAME").Value, rstSections.Fields("SECTIONID").Value, "TIMEOUT", True
                    tabSection.TabPicture(cCount) = LoadPicture(Environ$("TEMP") & "\" & rstSections.Fields("SECTIONID").Value & "_C.jpg")
                    lblStatus(cCount).Caption = "QUERY TIMEOUT"
                    vscGrid(cCount).Visible = False
                    LoadError = ""
                Else
                    If rstResults.RecordCount > 0 Then
                        Set msfgResult(cCount).DataSource = rstResults
                        setIcons2 cCount, msfgResult(cCount).TopRow
                        tabSection.TabCaption(cCount) = ""
                        SaveSectionTab rstSections.Fields("SECTIONNAME").Value, rstSections.Fields("SECTIONID").Value, rstResults.RecordCount
                        tabSection.TabPicture(cCount) = LoadPicture(Environ$("TEMP") & "\" & rstSections.Fields("SECTIONID").Value & "_C.jpg")
                        msfgResult(cCount).Visible = True
                        lblStatus(cCount).Visible = True
                        picTabBG(cCount).Visible = True
                        lblStatus(cCount).Caption = ""
                        msfgResult(cCount).Row = 1
                        msfgResult_SelChange cCount
                        vscGrid(cCount).Visible = True
                        If rstResults.RecordCount > 32000 Then
                            vscGrid(cCount).Max = 32000
                        Else
                            vscGrid(cCount).Max = rstResults.RecordCount
                        End If
                    Else
                        If Trim(rstSections.Fields("SECTIONID").Value & "") <> "" Then
                            msfgResult(cCount).Visible = False
                            lblStatus(cCount).Visible = True
                            tabSection.TabCaption(cCount) = ""
                            SaveSectionTab rstSections.Fields("SECTIONNAME").Value, rstSections.Fields("SECTIONID").Value, rstResults.RecordCount
                            tabSection.TabPicture(cCount) = LoadPicture(Environ$("TEMP") & "\" & rstSections.Fields("SECTIONID").Value & "_C.jpg")
                            lblStatus(cCount).Caption = "NO RECORD FOUND."
                            vscGrid(cCount).Visible = False
                        Else
                            msfgResult(cCount).Visible = False
                            lblStatus(cCount).Visible = True
                            tabSection.TabCaption(cCount) = "TEMPLATE NOT DEFINED."
                            lblStatus(cCount).Caption = "NO RECORD FOUND."
                            vscGrid(cCount).Visible = False
                        End If
                    End If
                End If
                msfgResult(cCount).Top = 0
                msfgResult(cCount).Left = 0
                vscGrid(cCount).Top = msfgResult(cCount).Top
                vscGrid(cCount).Left = msfgResult(cCount).Left + msfgResult(cCount).Width - 500
                vscGrid(cCount).Height = msfgResult(cCount).Height
                picTabBG(cCount).Visible = True
                picTabBG(cCount).Width = tabSection.Width
                picTabBG(cCount).Height = tabSection.Height + 20 - tabSection.TabHeight
                picTabBG(cCount).Left = 0
                picTabBG(cCount).Top = tabSection.TabHeight - 20
                picTabBG(cCount).BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
                lblStatus(cCount).Visible = True
                lblStatus(cCount).BackColor = vbBlue
                lblStatus(cCount).Top = 0 'picTabBG(cCount).Height - lblStatus(cCount).Height
                lblStatus(cCount).Left = 0
                lblStatus(cCount).ZOrder 1
                If msfgResult(cCount).Cols > 0 And msfgResult(0).Visible Then msfgResult(cCount).ColSel = msfgResult(cCount).Cols - 1
                If UserRights = "4" Or UserRights = "5" Then msfgResult(cCount).ColSel = 13 Else msfgResult(cCount).ColSel = 15
                rstSections.MoveNext
            Next ctr
            LoadingSection = False
        End If
    Case 4, 5
        suppCol = 11
        Set rstResults = eConnection.Execute(Replace(mQuery, "<SECTIONID>", "1"))
        If LoadError = "QUERYERROR" Then
            msfgResult(0).Visible = False
            lblStatus(0).Visible = True
            tabSection.TabCaption(0) = ""
            SaveSectionTab "ALL SECTION", "AS", "TIMEOUT", True
            tabSection.TabPicture(0) = Nothing
            tabSection.TabPicture(0) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
            lblStatus(0).Caption = "QUERY TIMEOUT"
            vscGrid(0).Visible = False
            LoadError = ""
        Else
            tabSection.TabCaption(0) = ""
            If rstResults.RecordCount > 0 Then
                frmLoading.ProgressBar.Value = frmLoading.ProgressBar.Value + 1
                frmLoading.lblStatus.Caption = "LOADING ALL SECTION..."
                DoEvents
                msfgResult(0).Visible = True
                Set msfgResult(0).DataSource = rstResults
                setIcons2 cCount, msfgResult(0).TopRow
                SaveSectionTab "ALL SECTION", "AS", rstResults.RecordCount
                tabSection.TabPicture(0) = Nothing
                tabSection.TabPicture(0) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
                lblStatus(0).Left = 0
                lblStatus(0).Top = msfgResult(0).Top + msfgResult(0).Height
                lblStatus(0).Visible = True
                msfgResult_SelChange 0
'                tabSection.TabPicture(0) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
            Else
                msfgResult(0).Visible = False
                SaveSectionTab "ALL SECTION", "AS", 0
                tabSection.TabPicture(0) = Nothing
                tabSection.TabPicture(0) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
                lblStatus(0).Caption = "NO RECORD FOUND."
            End If
        End If
        If Mid(frmSearch.cboStatus.Text, 1, 7) = "SECTION" And frmSearch.Visible Then
            SaveSectionTab Trim(Mid(frmSearch.cboStatus.Text, 11)), "AS", rstResults.RecordCount
            tabSection.TabPicture(0) = Nothing
            tabSection.TabPicture(0) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
        End If
        picTabBG(0).Visible = True
        picTabBG(0).Width = tabSection.Width
        picTabBG(0).Height = tabSection.Height + 20 - tabSection.TabHeight
        picTabBG(0).Left = 0
        picTabBG(0).Top = tabSection.TabHeight - 20
        picTabBG(0).BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
        If msfgResult(0).Cols > 0 And msfgResult(0).Visible Then msfgResult(0).ColSel = msfgResult(0).Cols - 1
End Select
SearchRequest = ""
tabSection.Visible = True
Unload frmLoading
frmSearch.cmdSearch.Enabled = True
frmSearch.cmdClear.Enabled = True
frmSearch.cmdNew.Enabled = True
errFound:
    If Err.Number <> 0 Then
        If Err.Number = -2147217871 Then
            LoadError = "QUERYERROR"
            Err.Clear
            Resume Next
        End If
    End If
End Sub

Private Sub Form_GotFocus()
    LostFocus = False
End Sub

Private Sub Form_Load()
LostFocus = False
LoadingSection = False
setFormColors Me
HighLightVisible False, 0
ShowReTransmit False, "", True
msfgResult(0).BackColorFixed = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
msfgResult(0).ForeColorFixed = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
If Val(GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)) < 3000 Then
    msfgResult(0).BackColorBkg = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01) '+ 3000
Else
    msfgResult(0).BackColorBkg = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01) '- 3000
End If
Shape2.FillColor = GetSetting("LMS", "FormColors", "SavedDocCol", Shape2.FillColor)
Shape3.FillColor = GetSetting("LMS", "FormColors", "PrintedDocCol", Shape3.FillColor)
Shape4.FillColor = GetSetting("LMS", "FormColors", "CheckedInCol", Shape4.FillColor)
Shape5.FillColor = GetSetting("LMS", "FormColors", "OnGoingCol", Shape5.FillColor)
Shape6.FillColor = GetSetting("LMS", "FormColors", "CancelledCol", Shape6.FillColor)
Shape7.FillColor = GetSetting("LMS", "FormColors", "ReadyCol", Shape7.FillColor)
Shape9.FillColor = GetSetting("LMS", "FormColors", "UnapprovedCol", Shape9.FillColor)

Forecolor2 = Val(GetSetting("LMS", "FormColors", "SavedDocColText", &H80000008))
Forecolor3 = Val(GetSetting("LMS", "FormColors", "PrintedDocColText", &H80000008))
Forecolor4 = Val(GetSetting("LMS", "FormColors", "CheckedInColText", &H80000008))
Forecolor5 = Val(GetSetting("LMS", "FormColors", "OnGoingColText", &H80000008))
Forecolor6 = Val(GetSetting("LMS", "FormColors", "CancelledColText", &H80000008))
Forecolor7 = Val(GetSetting("LMS", "FormColors", "ReadyColText", &H80000008))
Forecolor9 = Val(GetSetting("LMS", "FormColors", "UnapprovedColText", &H80000008))

On Error GoTo errFound
    frmSearchResult2.Top = 1
    If mdiMain.Height > 800 Then frmSearchResult2.Height = mdiMain.ScaleHeight - frmSearchResult2.Top  'mdiMain.Height - 800
    If mdiMain.Width > 5100 Then frmSearchResult2.Width = mdiMain.ScaleWidth - frmSearch.Width   'mdiMain.Width - 5100
    frmSearchResult2.Left = frmSearch.Width  '4815 + 80
    OpenLocalConnection
    tmrLoad.Interval = 100
    tmrLoad.Enabled = True
    Err.Number = 0
    If Val(GetSetting("LMS", "Settings", "SearchCount", "300")) > 0 Then
        Me.Caption = "Search Result - Display is limited to " & Val(GetSetting("LMS", "Settings", "SearchCount", "300")) & " Record(s)."
    Else
        Me.Caption = "Search Result"
    End If
    isResultVisible = True
    Call WheelHook(Me.hwnd)
errFound:
    If Err.Number = 30022 Then
        Unload Me
    ElseIf Err.Number = 0 Then
    Else
        MsgBox Err.Number & ": " & Err.Description, , App.ProductName
    End If
End Sub

Private Sub Form_LostFocus()
    LostFocus = True
End Sub

Private Sub Form_Resize()
Dim ctr As Integer
Dim ctr2 As Integer
On Error Resume Next
For ctr = 0 To tabSection.Tabs - 1
    If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
        msfgResult(ctr).RowHeightMin = 385
        msfgResult(ctr).RowHeightMin = 500
    Else
        msfgResult(ctr).RowHeightMin = 600
    End If
    'msfgResult(ctr).RowHeightMin = 385
    fraTitle.Width = Me.Width - 10
    fraBody(0).Width = Me.Width - 10
    fraBody(0).Height = Me.Height - 300 '(fraTitle.Height - 180)
    msfgResult(ctr).Width = Me.Width - 500 'fraBody(0).Width - 250
    msfgResult(ctr).Left = 250
    If tabSection.Rows > 1 Then
        msfgResult(ctr).Height = Me.Height - (1000 + (tabSection.Rows * 295)) - (tabSection.Height - 200)
        msfgResult(ctr).Top = (tabSection.Rows * tabSection.TabHeight) + 100   '400 + (tabSection.Rows * 295)
        msfgResult(ctr).Width = tabSection.Width - (tabSection.Rows * 295)
        lblStatus(ctr).Top = picTabBG(ctr).Height - lblStatus(ctr).Height
        lblStatus(ctr).Left = msfgResult(ctr).Left
'        lblStatus(ctr).Left = msfgResult(ctr).Left
'        lblStatus(ctr).Top = Me.Height - 750
    Else
        msfgResult(ctr).Height = Me.Height - 1200 - (tabSection.TabHeight - 200)
        msfgResult(ctr).Top = tabSection.TabHeight + 100
        msfgResult(ctr).Width = tabSection.Width - (tabSection.Rows * 295)
        lblStatus(ctr).Top = picTabBG(ctr).Height - lblStatus(ctr).Height
        lblStatus(ctr).Left = msfgResult(ctr).Left
'        lblStatus(ctr).Left = msfgResult(ctr).Left
'        lblStatus(ctr).Top = Me.Height - 750
    End If
    With msfgResult(ctr)
        If UserRights = "4" Or UserRights = "5" Then
            .ColWidth(0) = .Width * 0.05 - (25 * 3)
            .ColWidth(1) = .Width * 0.15 - (15 * 3)
            .ColWidth(2) = .Width * 0.13 - (15 * 3)
            .ColWidth(3) = .Width * 0.3 - (45 * 3)
            .ColWidth(4) = .Width * 0.1 - (20 * 3)
            .ColWidth(10) = .Width * 0.15 - (20 * 3)
            .ColWidth(13) = .Width * 0.125 - (0.2 * 3)
        Else
            .ColWidth(0) = .Width * 0.05 - (25 * 3)
            .ColWidth(1) = .Width * 0.15 - (15 * 3)
            .ColWidth(2) = .Width * 0.15 - (15 * 3)
            .ColWidth(3) = .Width * 0.3 - (45 * 3)
            .ColWidth(4) = .Width * 0.125 - (20 * 3)
            .ColWidth(10) = 0
            .ColWidth(13) = .Width * 0.125 - (1 * 3)
            .ColWidth(15) = .Width * 0.1 - (1 * 3)
        End If
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
        .ColWidth(11) = 0
        .ColWidth(12) = 0
        .ColWidth(14) = 0
'        .ColWidth(15) = 0
        .ColWidth(16) = 0
'        .TextMatrix(0, 1) = "Request Date"
        .TextMatrix(0, 2) = "Patient ID"
        .TextMatrix(0, 3) = "Patient Name"
        .TextMatrix(0, 4) = "Sample ID"
        .TextMatrix(0, 10) = "Section"
    End With
    vscGrid(ctr).Top = msfgResult(ctr).Top
    vscGrid(ctr).Left = (msfgResult(ctr).Left + msfgResult(ctr).Width) - 295
    vscGrid(ctr).Height = msfgResult(ctr).Height
    vscGrid(ctr).ZOrder 2
    For ctr2 = 1 To msfgResult(ctr).Rows
        If Not msfgResult(ctr).RowIsVisible(ctr2) Then Exit For
    Next ctr2
    If msfgResult(ctr).Rows > ctr2 Then
        vscGrid(ctr).Max = msfgResult(ctr).Rows - vscGrid(ctr)
        vscGrid(ctr).Enabled = True
    Else
        vscGrid(ctr).Value = 1
        vscGrid(ctr).Enabled = False
    End If
'    vscGrid(ctr).Visible = msfgResult(ctr).Visible
Next ctr
End Sub

Private Sub Form_Unload(Cancel As Integer)
    tmrLoad.Enabled = False
    If tabSection.Visible And Len(Trim(UserID)) > 0 Then SaveSetting "LMS", "SEARCHRESULT", UserID, tabSection.Tab
    isResultVisible = False
    Call WheelUnHook(Me.hwnd)
End Sub

Private Sub imgTransHis_Click()
    cmdReTranmit_Click
End Sub

Private Sub imgVIcons_Click(Index As Integer)
lblVMenu_Click Index
End Sub

Public Sub lblMenu_Click(Index As Integer)
Dim rstTemp As adodb.Recordset
Dim ArrValues() As String
Dim arrSection As String
Dim SampleDetails As String
Dim ctr As Long, ctrS As Integer, ctrE As Integer
Dim myMsg As String
Dim arrTemp() As String
Dim tempStr As String
Me.MousePointer = 11
Select Case Index
    Case 0
        picPopup.Visible = False
        picPopupShadow.Visible = False
        cmdOpen_Click
    Case 1
        If lblMenu(1).ForeColor <> vbGrayText Then
            picPopup.Visible = False
            picPopupShadow.Visible = False
            With msfgResult(tabSection.Tab)
                If .Row < .RowSel Then
                    ctrE = .Row
                    ctrS = .RowSel
                ElseIf .RowSel < .Row Then
                    ctrE = .RowSel
                    ctrS = .Row
                ElseIf .Row = .RowSel Then
                    ctrE = .RowSel
                    ctrS = .Row
                End If
                For ctr = ctrS To ctrE Step -1
                    If Len(Trim(.TextMatrix(ctr, 4))) = 0 Then
                        HostRE.CheckInSample .TextMatrix(ctr, 6), .TextMatrix(ctr, 9), .TextMatrix(ctr, 8), UserID
                        'SaveRequestToSpooler
                        Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & .TextMatrix(ctr, 6) & "','" & .TextMatrix(ctr, 8) & "','" & .TextMatrix(ctr, 9) & "'")
                        If rstTemp.RecordCount > 0 Then
                            rstTemp.MoveFirst
                            SampleDetails = rstTemp.Fields("SampleDetails").Value & ""
                            If InStr(1, SampleDetails, "^") > 0 Then
                                ArrValues = Split(SampleDetails, "^")
                                .TextMatrix(ctr, 5) = ArrValues(1)
                                .TextMatrix(ctr, 4) = ArrValues(3)
                                setIcons2 tabSection.Tab, ctr
                                SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstrumentID & "||" & ArrValues(3) & "|" & ArrValues(1) & "|" & ArrValues(7)
                            End If
                        End If
                        SendWSRequest "NEWREQ|" & WorkStationName & "|ALL"
'                        SaveRequestToSpooler
                    End If
                Next ctr
            End With
        End If
    Case 2
        With msfgResult(tabSection.Tab)
            picPopup.Visible = False
            picPopupShadow.Visible = False
            myMsg = ProcessSampleID(.TextMatrix(.Row, 4), "CHECKIN")
            If Right(myMsg, 12) = "succesfully." Then
                Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & .TextMatrix(.Row, 6) & "','" & .TextMatrix(.Row, 8) & "','" & .TextMatrix(.Row, 9) & "'")
                If rstTemp.RecordCount > 0 Then
                    rstTemp.MoveFirst
                    SampleDetails = rstTemp.Fields("SampleDetails").Value & ""
                    If InStr(1, SampleDetails, "^") > 0 Then
                        ArrValues = Split(SampleDetails, "^")
                        .TextMatrix(.Row, 12) = ArrValues(6)
                        .Redraw = False
                        setIcons2 tabSection.Tab, .Row
                        .Redraw = True
                        SendWSRequest "RFSSRC2|" & WorkStationName & "|LOCATION|" & InstrumentID & "|" & WorkStationLocation & "|" & ArrValues(3) & "|" & ArrValues(1) & "|" & ArrValues(7)
                    End If
                End If
                If Val(GetSetting("LMS", "Settings", "CheckInAutoPrintBC", "0")) = 1 Then
                    HostRE.PrintBarcode HostSA.showselectsampleid(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 4), UserID, WorkStationLocation), "1"
                End If
                SaveRequestToSpooler
            End If
'            MsgBox myMsg
        End With
    Case 3
        If lblMenu(Index).ForeColor <> vbGrayText Then
            picPopup.Visible = False
            picPopupShadow.Visible = False
            HostRE.PrintBarcode HostSA.showselectsampleid(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 4), UserID, WorkStationLocation), "1"
        End If
    Case 4
        If lblMenu(Index).ForeColor <> vbGrayText Then
            cmdPreview_Click
        End If
    Case 5
        If lblMenu(Index).ForeColor <> vbGrayText Then
            cmdPrint_Click
        End If
    Case 6
        picPopup.Visible = False
        picPopupShadow.Visible = False
        setSelectedItems2 tabSection.Tab
        ArrValues = Split(arrSampleDetails, "^")
        HostRE.EditRequest ArrValues(4), ArrValues(0), SectionIDTab(tabSection.Tab), ArrValues(2), ArrValues(3), UserID, getUserDisplayName
        With msfgResult(tabSection.Tab)
            .Redraw = False
            Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & .TextMatrix(.Row, 6) & "','" & .TextMatrix(.Row, 8) & "','" & .TextMatrix(.Row, 9) & "'")
            If rstTemp.RecordCount > 0 Then
                rstTemp.MoveFirst
                SampleDetails = rstTemp.Fields("SampleDetails").Value & ""
                If InStr(1, SampleDetails, "^") > 0 Then
                    ArrValues = Split(SampleDetails, "^")
                    .TextMatrix(.Row, 5) = ArrValues(1)
                    .TextMatrix(.Row, 4) = ArrValues(3)
                    If ArrValues(8) = "1" Then
                        .TextMatrix(.Row, 15) = "STAT"
                    Else
                        .TextMatrix(.Row, 15) = "ROUTINE"
                    End If
                    setIcons2 tabSection.Tab, .Row
                    SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & ArrValues(3) & "|" & ArrValues(1) & "|" & ArrValues(7)
                End If
            End If
            .Redraw = True
'            SaveRequestToSpooler
        End With
    Case 7
        picPopup.Visible = False
        picPopupShadow.Visible = False
        tempStr = cForms.ShowInstrument(getSectionCode(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 9)))
        If InStr(1, tempStr, "|") Then
            arrTemp = Split(tempStr, "|")
        Else
            arrTemp = Split(tempStr & "|", "|")
        End If
        cForms.showInstrumentRun msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 4), arrTemp(0), arrTemp(1), msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 8)
        With msfgResult(tabSection.Tab)
            Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & .TextMatrix(.Row, 6) & "','" & .TextMatrix(.Row, 8) & "','" & .TextMatrix(.Row, 9) & "'")
            If rstTemp.RecordCount > 0 Then
                .Redraw = False
                rstTemp.MoveFirst
                SampleDetails = rstTemp.Fields("SampleDetails").Value & ""
                If InStr(1, SampleDetails, "^") > 0 Then
                    ArrValues = Split(SampleDetails, "^")
                    .TextMatrix(.Row, 5) = ArrValues(1)
                    .TextMatrix(.Row, 4) = ArrValues(3)
                    setIcons2 tabSection.Tab, .Row
                    SendWSRequest "RFSSRC2|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & ArrValues(3) & "|" & ArrValues(1) & "|" & ArrValues(7)
                    SaveRequestToSpooler ArrValues(3)
                End If
                .Redraw = True
            End If
            SaveRequestToSpooler
        End With
        'SaveRequestToSpooler
    Case 8
        picPopup.Visible = False
        picPopupShadow.Visible = False
        cmdCancel_Click
    Case 9
        picPopup.Visible = False
        picPopupShadow.Visible = False
End Select
Me.MousePointer = 0
End Sub

Private Sub lblMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
Dim ctr
    Select Case Index
        Case 1
            If Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5)) = "0" Or Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5)) = "" Then
                HighlightOver lblMenu(Index)
            Else
                HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End If
           If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then
               If HasNewRecord(tabSection.Tab) Then
                  HighlightOver lblMenu(Index)
               Else
                  HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
               End If
           End If
           If msfgResult(tabSection.Tab).ToolTipText = "No Test Requested." Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
        Case 3
            Select Case Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5))
                Case "1", "2", "3", "4", "6"
                    HighlightOver lblMenu(Index)
                Case "5", "0", ""
                   HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
        Case 4
            Select Case Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5))
                Case "4", "5", "6", "7"
                    HighlightOver lblMenu(Index)
                Case "", "0", "1", "2", "3"
                   HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
        Case 5
            Select Case Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5))
                Case "5", "7"
                    HighlightOver lblMenu(Index)
                Case "", "0", "1", "2", "3", "4", "6"
                   HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then HighlightOver lblMenu(Index)
        Case Else
            HighlightOver lblMenu(Index)
    End Select
End Sub

Private Sub setSelectedItems(mIndex As Integer)
Dim ctr As Integer
Dim startRow As Integer
Dim lastRow As Integer
    arrPatientName = ""
    arrResultDate = ""
    arrSequenceNum = ""
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then
        If msfgResult(mIndex).Row > msfgResult(mIndex).RowSel Then
            startRow = msfgResult(mIndex).RowSel
            lastRow = msfgResult(mIndex).Row
        Else
            startRow = msfgResult(mIndex).Row
            lastRow = msfgResult(mIndex).RowSel
        End If
        For ctr = startRow To lastRow
            If ctr <> lastRow Then
                arrPatientName = arrPatientName & msfgResult(mIndex).TextMatrix(ctr, 6) & "|"
                arrResultDate = arrResultDate & msfgResult(mIndex).TextMatrix(ctr, 1) & "|"
                arrSequenceNum = arrSequenceNum & msfgResult(mIndex).TextMatrix(ctr, 3) & "|"
            Else
                arrPatientName = arrPatientName & msfgResult(mIndex).TextMatrix(ctr, 6)
                arrResultDate = arrResultDate & msfgResult(mIndex).TextMatrix(ctr, 1)
                arrSequenceNum = arrSequenceNum & msfgResult(mIndex).TextMatrix(ctr, 3)
            End If
        Next ctr
    Else
        arrPatientName = arrPatientName & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6)
        arrResultDate = arrResultDate & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 1)
        arrSequenceNum = arrSequenceNum & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 3)
    End If
End Sub

Private Sub setSelectedItems2(mIndex As Integer)
Dim ctr As Integer
Dim startRow As Integer
Dim lastRow As Integer
    arrSampleDetails = ""
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then
        If msfgResult(mIndex).Row > msfgResult(mIndex).RowSel Then
            startRow = msfgResult(mIndex).RowSel
            lastRow = msfgResult(mIndex).Row
        Else
            startRow = msfgResult(mIndex).Row
            lastRow = msfgResult(mIndex).RowSel
        End If
        For ctr = startRow To lastRow
            If ctr <> lastRow Then
                If Len(Trim(msfgResult(mIndex).TextMatrix(ctr, 6))) > 0 Then
                    arrSampleDetails = arrSampleDetails & msfgResult(mIndex).TextMatrix(ctr, 6) & "^" & msfgResult(mIndex).TextMatrix(ctr, 5) & "^" & msfgResult(mIndex).TextMatrix(ctr, 8) & "^" & msfgResult(mIndex).TextMatrix(ctr, 4) & "^" & msfgResult(mIndex).TextMatrix(ctr, 2) & "^" & msfgResult(mIndex).TextMatrix(ctr, suppCol) & "^" & msfgResult(mIndex).TextMatrix(ctr, 12) & "^" & msfgResult(mIndex).TextMatrix(ctr, 14) & "^" & msfgResult(mIndex).TextMatrix(ctr, 15) & "|"
                Else
                    arrSampleDetails = arrSampleDetails & msfgResult(mIndex).TextMatrix(ctr, 6) & "^0^" & msfgResult(mIndex).TextMatrix(ctr, 8) & "^" & msfgResult(mIndex).TextMatrix(ctr, 4) & "^" & msfgResult(mIndex).TextMatrix(ctr, 2) & "^" & msfgResult(mIndex).TextMatrix(ctr, suppCol) & "^" & msfgResult(mIndex).TextMatrix(ctr, 12) & "^" & msfgResult(mIndex).TextMatrix(ctr, 14) & "^" & msfgResult(mIndex).TextMatrix(ctr, 15) & "|"
                End If
            Else
                If Len(Trim(msfgResult(mIndex).TextMatrix(ctr, 6))) > 0 Then
                    arrSampleDetails = arrSampleDetails & msfgResult(mIndex).TextMatrix(ctr, 6) & "^" & msfgResult(mIndex).TextMatrix(ctr, 5) & "^" & msfgResult(mIndex).TextMatrix(ctr, 8) & "^" & msfgResult(mIndex).TextMatrix(ctr, 4) & "^" & msfgResult(mIndex).TextMatrix(ctr, 2) & "^" & msfgResult(mIndex).TextMatrix(ctr, suppCol) & "^" & msfgResult(mIndex).TextMatrix(ctr, 12) & "^" & msfgResult(mIndex).TextMatrix(ctr, 14) & "^" & msfgResult(mIndex).TextMatrix(ctr, 15)
                Else
                    arrSampleDetails = arrSampleDetails & msfgResult(mIndex).TextMatrix(ctr, 6) & "^0^" & msfgResult(mIndex).TextMatrix(ctr, 8) & "^" & msfgResult(mIndex).TextMatrix(ctr, 4) & "^" & msfgResult(mIndex).TextMatrix(ctr, 2) & "^" & msfgResult(mIndex).TextMatrix(ctr, suppCol) & "^" & msfgResult(mIndex).TextMatrix(ctr, 12) & "^" & msfgResult(mIndex).TextMatrix(ctr, 14) & "^" & msfgResult(mIndex).TextMatrix(ctr, 15)
                End If
            End If
        Next ctr
    Else
        If Len(Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6))) > 0 Then
            arrSampleDetails = arrSampleDetails & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 8) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 2) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, suppCol) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 12) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 14) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 15)
        Else
            arrSampleDetails = arrSampleDetails & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6) & "^0^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 8) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 2) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, suppCol) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 12) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 14) & "^" & msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 15)
        End If
    End If
End Sub

Private Sub DeleteResults()
Dim ctr As Integer
Dim temprow As Integer
Screen.MousePointer = 11
myConnection.BeginTrans
With msfgResult(tabSection.Tab)
    temprow = .Row
    If .Row <= .RowSel Then
        For ctr = .Row To .RowSel
            If Len(Trim(.TextMatrix(ctr, 5) & "")) > 0 Then
                myConnection.Execute "Delete from tblabinstrumentRValues where resultid = (select distinct top 1 resultid from tblabinstrumentResults where refnum = '" & .TextMatrix(ctr, 5) & "')"
                myConnection.Execute "Delete from tbPatientValues where refnum = '" & .TextMatrix(ctr, 5) & "'"
                myConnection.Execute "Delete from tbPatientMaster where refnum = '" & .TextMatrix(ctr, 5) & "'"
                myConnection.Execute "Delete from tbLabInstrumentResults where refnum = '" & .TextMatrix(ctr, 5) & "'"
            Else
'                lblStatus.Caption = "Deleting Record: " & .TextMatrix(ctr, 2)
                If DBServerType = "MSSQL SERVER" Then
                    myConnection.Execute "Delete tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and convert(varchar(10),ResultDate,101) = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'"
                ElseIf DBServerType = "ORACLE" Then
                    If Len(.TextMatrix(ctr, 3)) > 0 Then
                        myConnection.Execute Replace("Delete from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'", "<schema>", DBSchema)
                    Else
                        myConnection.Execute Replace("Delete from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum is null and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'", "<schema>", DBSchema)
                    End If
                Else
                    If Trim(Len(.TextMatrix(.Row, 5))) < 1 Then
                        myConnection.Execute "Delete from tblabInstrumentRValues where Resultid = (Select distinct top 1 Resultid from tblabinstrumentresults where PatientName = '" & Replace(.TextMatrix(ctr, 6), "'", "''") & "' and Accessionnum = '" & Replace(.TextMatrix(ctr, 3), "'", "''") & "' and format(ResultDate,""mm/dd/yyyy HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "')"
                        myConnection.Execute "Delete from tblabinstrumentresults where PatientName = '" & Replace(.TextMatrix(ctr, 6), "'", "''") & "' and Accessionnum = '" & Replace(.TextMatrix(ctr, 3), "'", "''") & "' and format(ResultDate,""mm/dd/yyyy HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'"
                    End If
                End If
            End If
        Next ctr
    Else
        For ctr = .RowSel To .Row
'            lblStatus.Caption = "Deleting Record: " & .TextMatrix(ctr, 2)
            If DBServerType = "MSSQL SERVER" Then
                myConnection.Execute "Delete tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and convert(varchar(10),ResultDate,101) = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'"
            ElseIf DBServerType = "ORACLE" Then
                If Len(.TextMatrix(ctr, 3)) > 0 Then
                    myConnection.Execute Replace("Delete from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'", "<schema>", DBSchema)
                Else
                    myConnection.Execute Replace("Delete from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum is null and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'", "<schema>", DBSchema)
                End If
            Else
                myConnection.Execute "Delete from tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and format(ResultDate,""mm/dd/yyyy HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'"
            End If
'            myConnection.Execute "Delete tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and convert(varchar(10),ResultDate,101) = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'"
            myConnection.Execute "Delete from tblabinstrumentresults where PatientName = '" & Replace(.TextMatrix(ctr, 2), "'", "''") & "' and Accessionnum = '" & Replace(.TextMatrix(ctr, 3), "'", "''") & "' and format(ResultDate,""mm/dd/yyyy HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'"
        Next ctr
    End If
'lblStatus.Caption = ""
rstResult.Requery
If rstResult.RecordCount = 0 Then
    frmSearchResult2.Hide
Else
    Set msfgResult(tabSection.Tab).DataSource = rstResult
    If temprow > .Rows - 1 Then .Row = .Rows - 1 Else .Row = temprow
    If UserRights = "4" Or UserRights = "5" Then .ColSel = 13 Else .ColSel = 15
    lblTitle.Caption = "Search Result - [" & msfgResult(tabSection.Tab).Rows - 1 & " Record(s) Found" & "]"
    msfgResult(tabSection.Tab).SetFocus
End If
End With
myConnection.CommitTrans
Screen.MousePointer = 0
End Sub

Private Sub OpenLocalConnection()
    Set eConnection = myConnection
End Sub

Private Sub setIcons2(mIndex As Integer, CurrentRow As Long, Optional setRow As Boolean = True)
Dim ctr As Long
Dim cRow As Long
Dim cCol As Long
Dim cSel As Integer
Dim iconH As Single
Dim iconW As Single
Dim iconX As Single
Dim iconY As Single
Dim mBColor As Long
Dim mFColor As Long
With msfgResult(mIndex)
cRow = .Row
cSel = .RowSel
cCol = .Col
'.Redraw = False
tempPic.AutoRedraw = True
iconX = 0
iconY = 0
For ctr = CurrentRow To .Rows - 1
    iconW = .RowHeight(ctr) * 0.79
    iconH = .RowHeight(ctr)
    tempPic.Height = iconH
    tempPic.Width = iconW
    tempPic = Nothing
    .Row = ctr
    .Col = 0
    .CellBackColor = Shape1.FillColor
    .CellPictureAlignment = 3
    Select Case Trim(.TextMatrix(ctr, 5))
        Case "0", ""
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                tempPic.PaintPicture imgImages2.Overlay("new", 6), 0, iconY, iconW, iconW
            Else
                tempPic.PaintPicture imgImages3.Overlay("new", 6), 0, iconY, iconW, iconW
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape1.FillColor
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape1.FillColor
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape1.FillColor
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape1.FillColor
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape1.FillColor
            .CellFontBold = False
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape1.FillColor
            End If
        Case "1"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                If WorkStationLocation = .TextMatrix(ctr, 12) And Len(WorkStationLocation) > 0 Then
                    tempPic.PaintPicture imgImages2.Overlay("checkin", getSuppOverlay(.TextMatrix(.Row, suppCol), "checkinloc")), 0, iconY, iconW, iconW
                Else
                    tempPic.PaintPicture imgImages2.Overlay("checkin", getSuppOverlay(.TextMatrix(.Row, suppCol), "checkin")), 0, iconY, iconW, iconW
                End If
            Else
                If WorkStationLocation = .TextMatrix(ctr, 12) And Len(WorkStationLocation) > 0 Then
                    tempPic.PaintPicture imgImages3.Overlay("checkin", getSuppOverlay(.TextMatrix(.Row, suppCol), "checkinloc")), 0, iconY, iconW, iconW
                Else
                    tempPic.PaintPicture imgImages3.Overlay("checkin", getSuppOverlay(.TextMatrix(.Row, suppCol), "checkin")), 0, iconY, iconW, iconW
                End If
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape4.FillColor
            .CellForeColor = Forecolor4
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape4.FillColor
            .CellForeColor = Forecolor4
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape4.FillColor
            .CellForeColor = Forecolor4
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape4.FillColor
            .CellForeColor = Forecolor4
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape4.FillColor
            .CellForeColor = Forecolor4
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 15
            .CellBackColor = Shape4.FillColor
            .CellForeColor = Forecolor4
            .CellFontBold = False
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape4.FillColor
                .CellForeColor = Forecolor4
            End If
        Case "2"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                tempPic.PaintPicture imgImages2.Overlay("ongoing", 3), 0, iconY, iconW, iconW
                MaskImage imgImages2.Overlay("ongoing", 3), 0, 0
            Else
                tempPic.PaintPicture imgImages3.Overlay("ongoing", 3), 0, iconY, iconW, iconW
                MaskImage imgImages3.Overlay("ongoing", 3), 0, 0
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape5.FillColor
            .CellForeColor = Forecolor5
            .CellFontBold = False
            .CellFontItalic = True
            .Col = 2
            .CellBackColor = Shape5.FillColor
            .CellForeColor = Forecolor5
            .CellFontBold = False
            .CellFontItalic = True
            .Col = 3
            .CellBackColor = Shape5.FillColor
            .CellForeColor = Forecolor5
            .CellFontBold = False
            .CellFontItalic = True
            .Col = 4
            .CellBackColor = Shape5.FillColor
            .CellForeColor = Forecolor5
            .CellFontBold = False
            .CellFontItalic = True
            .Col = 13
            .CellBackColor = Shape5.FillColor
            .CellForeColor = Forecolor5
            .CellFontBold = False
            .CellFontItalic = True
            .Col = 15
            .CellBackColor = Shape5.FillColor
            .CellForeColor = Forecolor5
            .CellFontBold = False
            .CellFontItalic = True
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape5.FillColor
                .CellForeColor = Forecolor5
            End If
        Case "3"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                tempPic.PaintPicture imgImages2.Overlay("ready", getSuppOverlay(.TextMatrix(.Row, suppCol), "ready")), 0, iconY, iconW, iconW
            Else
                tempPic.PaintPicture imgImages3.Overlay("ready", getSuppOverlay(.TextMatrix(.Row, suppCol), "ready")), 0, iconY, iconW, iconW
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape7.FillColor
            .CellForeColor = Forecolor7
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape7.FillColor
            .CellForeColor = Forecolor7
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape7.FillColor
            .CellForeColor = Forecolor7
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape7.FillColor
            .CellForeColor = Forecolor7
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape7.FillColor
            .CellForeColor = Forecolor7
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 15
            .CellBackColor = Shape7.FillColor
            .CellForeColor = Forecolor7
            .CellFontBold = False
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape7.FillColor
                .CellForeColor = Forecolor7
            End If
        Case "4"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                tempPic.PaintPicture imgImages2.Overlay("saved", getSuppOverlay(.TextMatrix(.Row, suppCol), "saved")), 0, iconY, iconW, iconW
            Else
                tempPic.PaintPicture imgImages3.Overlay("saved", getSuppOverlay(.TextMatrix(.Row, suppCol), "saved")), 0, iconY, iconW, iconW
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape2.FillColor
            .CellForeColor = Forecolor2
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape2.FillColor
            .CellForeColor = Forecolor2
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape2.FillColor
            .CellForeColor = Forecolor2
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape2.FillColor
            .CellForeColor = Forecolor2
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape2.FillColor
            .CellForeColor = Forecolor2
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 15
            .CellBackColor = Shape2.FillColor
            .CellForeColor = Forecolor2
            .CellFontBold = False
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape2.FillColor
                .CellForeColor = Forecolor2
            End If
        Case "5"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                If .Cols > 14 Then
                    If Trim(.TextMatrix(ctr, 14)) = "1" Then
                        tempPic.PaintPicture imgImages2.Overlay("printed", "hold"), 0, iconY, iconW, iconW
                    Else
                        tempPic.PaintPicture imgImages2.Overlay("printed", getSuppOverlay(.TextMatrix(.Row, suppCol), "printed")), 0, iconY, iconW, iconW
                        'tempPic.PaintPicture LoadPicture("C:\TEMP\print.bmp"), 0, iconY, iconW, iconW
                    End If
                Else
                    tempPic.PaintPicture imgImages2.Overlay("printed", getSuppOverlay(.TextMatrix(.Row, suppCol), "printed")), 0, iconY, iconW, iconW
                End If
            Else
                tempPic.PaintPicture imgImages3.Overlay("printed", getSuppOverlay(.TextMatrix(.Row, suppCol), "printed")), 0, iconY, iconW, iconW
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape3.FillColor
            .CellForeColor = Forecolor3
            .CellFontBold = True
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape3.FillColor
            .CellForeColor = Forecolor3
            .CellFontBold = True
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape3.FillColor
            .CellForeColor = Forecolor3
            .CellFontBold = True
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape3.FillColor
            .CellForeColor = Forecolor3
            .CellFontBold = True
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape3.FillColor
            .CellForeColor = Forecolor3
            .CellFontBold = True
            .CellFontItalic = False
            .Col = 15
            .CellBackColor = Shape3.FillColor
            .CellForeColor = Forecolor3
            .CellFontBold = True
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape3.FillColor
                .CellForeColor = Forecolor3
            End If
        Case "6"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                tempPic.PaintPicture imgImages2.Overlay("unapprove", getSuppOverlay(.TextMatrix(.Row, suppCol), "unapprove")), 0, iconY, iconW, iconW
            Else
                tempPic.PaintPicture imgImages3.Overlay("unapprove", getSuppOverlay(.TextMatrix(.Row, suppCol), "unapprove")), 0, iconY, iconW, iconW
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape9.FillColor
            .CellForeColor = Forecolor9
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape9.FillColor
            .CellForeColor = Forecolor9
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape9.FillColor
            .CellForeColor = Forecolor9
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape9.FillColor
            .CellForeColor = Forecolor9
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape9.FillColor
            .CellForeColor = Forecolor9
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 15
            .CellBackColor = Shape9.FillColor
            .CellForeColor = Forecolor9
            .CellFontBold = False
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape9.FillColor
                .CellForeColor = Forecolor9
            End If
        Case "7"
            If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
                If WorkStationLocation = .TextMatrix(ctr, 12) And Len(WorkStationLocation) > 0 Then
                    tempPic.PaintPicture imgImages2.Overlay("checkinloc", "canceloverlay"), 0, iconY, iconW, iconW
                    
                Else
                    tempPic.PaintPicture imgImages2.Overlay("checkin", "canceloverlay"), 0, iconY, iconW, iconW
                End If
            Else
                If WorkStationLocation = .TextMatrix(ctr, 12) And Len(WorkStationLocation) > 0 Then
                    tempPic.PaintPicture imgImages3.Overlay("checkinloc", "canceloverlay"), 0, iconY, iconW, iconW
                Else
                    tempPic.PaintPicture imgImages3.Overlay("checkin", "canceloverlay"), 0, iconY, iconW, iconW
                End If
            End If
            Set .CellPicture = tempPic.Image
            .Col = 1
            .CellBackColor = Shape6.FillColor
            .CellForeColor = Forecolor6
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 2
            .CellBackColor = Shape6.FillColor
            .CellForeColor = Forecolor6
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 3
            .CellBackColor = Shape6.FillColor
            .CellForeColor = Forecolor6
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 4
            .CellBackColor = Shape6.FillColor
            .CellForeColor = Forecolor6
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 13
            .CellBackColor = Shape6.FillColor
            .CellForeColor = Forecolor6
            .CellFontBold = False
            .CellFontItalic = False
            .Col = 15
            .CellBackColor = Shape6.FillColor
            .CellForeColor = Forecolor6
            .CellFontBold = False
            .CellFontItalic = False
            If UserRights = "4" Or UserRights = "5" Then
                .Col = 10
                .CellBackColor = Shape6.FillColor
                .CellForeColor = Forecolor6
            End If
    End Select
    If Not .RowIsVisible(ctr) Then Exit For
Next ctr
If setRow Then
    .Row = CurrentRow
    .Col = 1
Else
    .Row = cRow
    .RowSel = cSel
    .Col = cCol
End If
If UserRights = "4" Or UserRights = "5" Then .ColSel = 13 Else .ColSel = 15
'.Redraw = True
End With
tempPic.AutoRedraw = False
End Sub

Private Sub cmdReTranmit_Click()
Dim tempStr As String
Dim mIndex As Integer
Dim tDetails As String
Dim arrTemp() As String
Dim TransData As String
mIndex = tabSection.Tab
With msfgResult(mIndex)
    tDetails = "NAME: " & msfgResult(mIndex).TextMatrix(.Row, 3) & vbCrLf & "HIS LINK: " & msfgResult(mIndex).TextMatrix(.Row, 13) & vbCrLf & "SID: " & msfgResult(mIndex).TextMatrix(.Row, 4)
    tempStr = msfgResult(mIndex).TextMatrix(.Row, 6) & "^" & msfgResult(mIndex).TextMatrix(.Row, 5) & "^" & msfgResult(mIndex).TextMatrix(.Row, 8) & "^" & msfgResult(mIndex).TextMatrix(.Row, 4) & "^" & msfgResult(mIndex).TextMatrix(.Row, 2) & "^" & msfgResult(mIndex).TextMatrix(.Row, suppCol) & "^" & msfgResult(mIndex).TextMatrix(.Row, 12) & "^" & msfgResult(mIndex).TextMatrix(.Row, 14)
    arrTemp = Split(tempStr, "^")
    TransData = "TRNSHIS|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & GetSampleIDFromDetails(tempStr) & "|" & arrTemp(1) & "|" & arrTemp(7) & "|" & UserID
    cForms.ShowHSendWait tDetails, TransData
End With
End Sub

Private Sub lblTransmit1_Click()
cmdReTranmit_Click
End Sub

Private Sub lblTransmit2_Click()
cmdReTranmit_Click
End Sub

Private Sub lblMenu_MouseUp(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
If Index = 9 And Shift = 3 Then
    HostSA.ShowMiscReportSettings Me.Name, lblMenu(Index).Name & "(" & Index & ")", UserID, FormParam
ElseIf Index = 9 And Shift = 0 Then
    HostSA.ShowMiscReport Me.Name, Me.lblMenu(Index).Name & "(" & Index & ")", FormParam, FormValue
End If
End Sub

Private Sub lblVMenu_Click(Index As Integer)
Dim cRow As Integer
With msfgResult(tabSection.Tab)
    mMouseClick = 2
    HighLightVisible False, tabSection.Tab
    lblMenu_Click Index
End With
HighLightVisible True, tabSection.Tab
mMouseClick = 0
End Sub

Private Sub lblVMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
Dim ctr
    Select Case Index
        Case 1
            If Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5)) = "0" Or Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5)) = "" Then
                HighlightOver lblVMenu(Index)
            Else
                HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
            End If
           If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then
               If HasNewRecord(tabSection.Tab) Then
                  HighlightOver lblVMenu(Index)
               Else
                  HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
               End If
           End If
           If msfgResult(tabSection.Tab).ToolTipText = "No Test Requested." Then HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
        Case 3
            Select Case Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5))
                Case "1", "2", "3", "4", "6"
                    HighlightOver lblVMenu(Index)
                Case "5", "0", ""
                   HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
        Case 4
            Select Case Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5))
                Case "4", "5", "6", "7"
                    HighlightOver lblVMenu(Index)
                Case "", "0", "1", "2", "3"
                   HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
        Case 5
            Select Case Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5))
                Case "5", "7"
                    HighlightOver lblVMenu(Index)
                Case "", "0", "1", "2", "3", "4", "6"
                   HighlightOver lblVMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult(tabSection.Tab).RowSel <> msfgResult(tabSection.Tab).Row Then HighlightOver lblVMenu(Index)
        Case Else
            HighlightOver lblVMenu(Index)
    End Select
End Sub

Private Sub lbtnHide_Click()
    tmrAnimateDown.Enabled = True
End Sub

Private Sub msfgResult_Click(Index As Integer)
If msfgResult(Index).MouseRow = 0 Then
    msfgResult(Index).Redraw = False
    msfgResult(Index).Row = 1
    setIcons2 Index, msfgResult(Index).TopRow
    msfgResult(Index).TextMatrix(0, 2) = "Patient ID"
    msfgResult(Index).TextMatrix(0, 3) = "Patient Name"
    msfgResult(Index).TextMatrix(0, 4) = "Sample ID"
    HighLightVisible True, Index
    HighlightBox Index
    If UserRights = "4" Or UserRights = "5" Then msfgResult(Index).ColSel = 13 Else msfgResult(Index).ColSel = 15
    msfgResult(Index).Redraw = True
    If Val(GetSetting("LMS", "SearchResult", "DisableAnimation", "1")) = 1 Then
        GenerateToolTip Index, SpecimenProperties, Trim(msfgResult(Index).TextMatrix(msfgResult(tabSection.Tab).Row, 3)) & " - " & Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4))
    End If
End If
If Val(GetSetting("LMS", "SearchResult", "DisableAnimatio   n", "1")) = 1 Then
    GenerateToolTip Index, SpecimenProperties, Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 3)) & " - " & Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4))
End If
End Sub

Private Sub msfgResult_DblClick(Index As Integer)
Dim rstTemp As adodb.Recordset
Dim ctrStart As Long
Dim ctrLast As Long
Dim ctr As Long
Dim tempStr As String
Dim myArray() As String
Dim arrDetails() As String
Dim arrPrevDet() As String
Dim LogCount As Integer
Dim LogCountPrev As Integer
On Error GoTo errFound
With msfgResult(Index)
.Redraw = False
If .Row > 0 Then
    If DBServerType = "LOCAL DATABASE" Or DBServerType = "MSSQL SERVER" Then
        With msfgResult(Index)
            If .Row >= .RowSel Then
                ctrStart = .RowSel
                ctrLast = .Row
            Else
                ctrStart = .Row
                ctrLast = .RowSel
            End If
            setSelectedItems2 Index
            If UserRights = "4" Or UserRights = "5" Then
                If .Row = .RowSel Then
                    myArray = Split(arrSampleDetails, "^")
                    If .ToolTipText = "No Test Requested." Then
                        HostRE.EditRequest myArray(4), myArray(0), getSectionID(.TextMatrix(.Row, 10), True), myArray(2), myArray(3), UserID, getUserDisplayName
                    Else
                        Select Case Trim(myArray(1))
                            Case "0"
                                If UserRights = "5" Then
                                    MsgBox "Result not yet approved.", vbOKOnly + vbInformation, "Sample Status"
                                Else
                                    HostRE.EditRequest myArray(4), myArray(0), getSectionID(.TextMatrix(.Row, 10), True), myArray(2), myArray(3), UserID, getUserDisplayName
                                End If
                            Case "1"
                                If UserRights = "5" Then
                                    MsgBox "Result not yet approved.", vbOKOnly + vbInformation, "Sample Status"
                                Else
                                    HostRE.EditRequest myArray(4), myArray(0), getSectionID(.TextMatrix(.Row, 10), True), myArray(2), myArray(3), UserID, getUserDisplayName
                                End If
                            Case "2"
                                If UserRights = "5" Then
                                    MsgBox "Result not yet approved.", vbOKOnly + vbInformation, "Sample Status"
                                Else
                                    HostRE.EditRequest myArray(4), myArray(0), getSectionID(.TextMatrix(.Row, 10), True), myArray(2), myArray(3), UserID, getUserDisplayName
                                End If
                            Case "3"
                                If UserRights = "5" Then
                                    MsgBox "Result not yet approved.", vbOKOnly + vbInformation, "Sample Status"
                                Else
                                    HostRE.EditRequest myArray(4), myArray(0), getSectionID(.TextMatrix(.Row, 10), True), myArray(2), myArray(3), UserID, getUserDisplayName
                                End If
                            Case "4"
                                'HostRE.EditRequest myArray(4), myArray(0), getSectionID(.TextMatrix(.Row, 10), True), myArray(2), myArray(3), UserID, getUserDisplayName
                                MsgBox "Result not yet approved.", vbOKOnly + vbInformation, "Sample Status"
                            Case "5"
                                cmdPreview_Click
                                'ShowPrintPreview 0, False
                            Case "6"
                                MsgBox "Result has been unapproved.", vbOKOnly + vbInformation, "Sample Status"
                            Case "7"
                                cmdPreview_Click
                        End Select
                    End If
                End If
            Else
                If .ToolTipText = "No Test Requested." Then
                    MsgBox .ToolTipText, vbOKOnly + vbInformation, "Sample Status"
                Else
                    arrPrevDet = Split(arrSampleDetails, "^")
                    Set rstTemp = myConnection.Execute("sp_specimentracking '" & arrPrevDet(3) & "'")
                    LogCountPrev = rstTemp.RecordCount
                    tempStr = HostSA.showResultEntry2(DefaultInstrument(Index), SectionIDTab(Index), UserID, getUserDisplayName(True), UserRights, arrSampleDetails, mdiMain.Top + 1900, mdiMain.Left + 5100, Me.Height - 150, Me.Width - 150)
                    Set rstTemp = myConnection.Execute("sp_specimentracking '" & arrPrevDet(3) & "'")
                    LogCount = rstTemp.RecordCount
                    Set rstTemp = Nothing
                    If isFormVisible("frmSearchResult2") Then
                        UpdateSelectedItems Index, tempStr
                    End If
                    If Len(Trim(tempStr)) > 0 Then
                        arrDetails = Split(tempStr, "^")
                        If arrPrevDet(1) <> arrDetails(1) Then
                            If (arrDetails(1) = "5" Or arrDetails(1) = "6") And Len(Trim(.TextMatrix(.Row, 13))) > 0 Then
                                SendWSRequest "TRNSHIS|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & GetSampleIDFromDetails(tempStr) & "|" & arrDetails(1) & "|" & arrDetails(7) & "|" & UserID
                                ShowReTransmit True, GetSampleIDFromDetails(tempStr), arrDetails(7)
                            Else
                                If Val(FindSetting("LMS", "SearchResult", "ShowHisTrans", "0")) = 1 Then
                                    SendWSRequest "TRNSHIS|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & GetSampleIDFromDetails(tempStr) & "|" & arrDetails(1) & "|" & arrDetails(7) & "|" & UserID
                                End If
                                ShowReTransmit False, GetSampleIDFromDetails(tempStr), arrDetails(7)
                            End If
                        Else
                            If LogCount > LogCountPrev And (arrDetails(1) = "5" Or arrDetails(1) = "6") And Len(Trim(.TextMatrix(.Row, 13))) > 0 Then
                                SendWSRequest "TRNSHIS|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & GetSampleIDFromDetails(tempStr) & "|" & arrDetails(1) & "|" & arrDetails(7) & "|" & UserID
                                ShowReTransmit True, GetSampleIDFromDetails(tempStr), arrDetails(7)
                            Else
                                If Val(FindSetting("LMS", "SearchResult", "ShowHisTrans", "0")) = 1 Then
                                    SendWSRequest "TRNSHIS|" & WorkStationName & "|ALL|" & InstrumentID & "|" & WorkStationLocation & "|" & GetSampleIDFromDetails(tempStr) & "|" & arrDetails(1) & "|" & arrDetails(7) & "|" & UserID
                                End If
                                ShowReTransmit False, GetSampleIDFromDetails(tempStr), arrDetails(7)
                            End If
                        End If
                    End If
                End If
            End If
        End With
    End If
    If rstResult.State = 1 Then
        If rstResult.RecordCount = 0 Then
            frmSearchResult2.Hide
        Else
            If Val(GetSetting("HostForms2_SA", "Settings", "UpdateSearchResult", "0")) = 1 Then
                rstResult.Requery
                Set .DataSource = rstResult
                .TextMatrix(0, 1) = "Request Date"
                .TextMatrix(0, 2) = "Patient ID"
                .TextMatrix(0, 3) = "Patient Name"
                .TextMatrix(0, 4) = "Sample ID"
            End If

            If Val(GetSetting("LMS", "Settings", "SearchCount", "300")) = msfgResult(Index).Rows - 1 Then
                lblTitle.Caption = "Truncated Search Result - [Showing " & msfgResult(Index).Rows - 1 & " Records" & "]"
            Else
                lblTitle.Caption = "Search Result - [" & msfgResult(Index).Rows - 1 & " Record(s) Found" & "]"
            End If

            .SetFocus
            setIcons2 Index, .TopRow
            .Row = ctrStart
            .RowSel = ctrLast
            If UserRights = "4" Or UserRights = "5" Then .ColSel = 13 Else .ColSel = 15
        End If
    End If
End If
If isFormVisible("frmSearchResult2") Then .Redraw = True
End With
errFound:
If Err.Number <> 0 Then
    
End If
End Sub

Private Sub msfgResult_EnterCell(Index As Integer)
    picPopup.Visible = False
    picPopupShadow.Visible = False
    msfgResult(Index).Redraw = False
    If msfgResult(Index).Visible And msfgResult(Index).Enabled Then msfgResult(Index).SetFocus
    msfgResult(Index).Redraw = True
    HighLightVisible True, Index
    HighlightBox Index
    HoverBoxVisible Index, False
End Sub

Private Sub msfgResult_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
Dim tempno As String
If KeyCode = vbKeyReturn Then
    msfgResult_DblClick Index
End If
If KeyCode = vbKeyLeft Then
    If tabSection.Tab <> 0 Then
        tabSection.Tab = tabSection.Tab - 1
    Else
        tabSection.Tab = tabSection.Tabs - 1
    End If
End If
If KeyCode = vbKeyRight Then
    If tabSection.Tab < tabSection.Tabs - 1 Then
        tabSection.Tab = tabSection.Tab + 1
    Else
        tabSection.Tab = 0
    End If
End If

If KeyCode = vbKeyF1 Then
    If Len(Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4))) > 0 And Len(SpecimenProperties) > 0 Then
        cForms.ShowSpecimenTrack SpecimenProperties
    End If
End If
'If KeyCode = vbKeyF8 Then
'    If msfgResult.Row = msfgResult.RowSel Then
'        If MsgBox("Are you sure you want to transfer this item?", vbYesNo + vbQuestion + vbDefaultButton2, "Transfer Item") = vbYes Then
'            TransferResults
'        Else
'            msfgResult.SetFocus
'        End If
'    Else
'        If MsgBox("Are you sure you want to transfer these items?", vbYesNo + vbQuestion + vbDefaultButton2, "Transfer Items") = vbYes Then
'            TransferResults
'        Else
'            msfgResult.SetFocus
'        End If
'    End If
'End If

If KeyCode = 8 Or KeyCode = vbKeyEscape Then
    Unload Me
End If
If KeyCode = vbKeyF6 Then
    Select Case Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 5))
        Case "5"
            cmdPreview_Click
    End Select
End If
If KeyCode = vbKeyEscape Then
    isResultVisible = False
    Unload frmSearchResult2
End If
If KeyCode = vbKeyA And Shift = 1 Then
    msfgResult(Index).Row = 1
    msfgResult(Index).RowSel = msfgResult(Index).Rows - 1
    If UserRights = "4" Or UserRights = "5" Then msfgResult(Index).ColSel = 13 Else msfgResult(Index).ColSel = 15
End If
End Sub

Private Function getDefaultSectionReport(Optional GetSampleIDReport As Boolean = False) As String
Dim rstReport As adodb.Recordset
Dim tempStr As String
tempStr = ""
If GetSampleIDReport Then
    Set rstReport = myConnection.Execute("sp_GetDefaultReport '" & msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 4) & "'")
    If rstReport.RecordCount > 0 Then
        rstReport.MoveFirst
        tempStr = rstReport.Fields("DefaultReport").Value & ""
    Else
        tempStr = GetSetting("HostForms2_SA", "Settings", "ReportForm", "")
    End If
End If
If Len(Trim(tempStr)) = 0 Then
    Set rstReport = myConnection.Execute("Select * from tblabinstruments where InstrumentID = '" & InstrumentID & "' and SectionCode = '" & SectionCode & "'")
    If rstReport.RecordCount > 0 Then
        rstReport.MoveFirst
        tempStr = rstReport.Fields("Defaultreport").Value & ""
    End If
    If Len(Trim(tempStr)) = 0 Then
        tempStr = GetSetting("HostForms2_SA", "Settings", "ReportForm", "")
    End If
End If
getDefaultSectionReport = tempStr
Set rstReport = Nothing
End Function

Private Sub PrintResults(Optional directprint As Boolean = True)
Dim ctrStart As Integer
Dim ctrLast As Integer
Dim ctr As Integer
With msfgResult(tabSection.Tab)
.Enabled = False
If .MouseRow > 0 Then
    If DBServerType = "MSSQL SERVER" Then
        With msfgResult(tabSection.Tab)
            If .Row >= .RowSel Then
                ctrStart = .RowSel
                ctrLast = .Row
            Else
                ctrStart = .Row
                ctrLast = .RowSel
            End If
            ctr = ctrStart
            Do While ctr >= ctrStart And ctr <= ctrLast
                If Len(Trim(.TextMatrix(ctr, 4))) > 0 Then
                    If directprint Then
                        If Trim(.TextMatrix(ctr, 5)) = "5" Then
                            HostSA.ResultPrint Trim(.TextMatrix(ctr, 4)), , , True, UserID
                            lblStatus(tabSection.Tab).Caption = "Printing: " & Trim(.TextMatrix(ctr, 3))
                        ElseIf Trim(.TextMatrix(ctr, 5)) = "7" Then
                            HostSA.ResultPrint Trim(.TextMatrix(ctr, 4)), , "7", , UserID
                            lblStatus(tabSection.Tab).Caption = "Printing: " & Trim(.TextMatrix(ctr, 3))
                        End If
                    Else
                        HostSA.showResultPrintPreview Trim(.TextMatrix(ctr, 4))
                        lblStatus(tabSection.Tab).Caption = "Previewing: " & .TextMatrix(ctr, 2)
                    End If
                Else
                    If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
                        With msfgResult(tabSection.Tab)
                            HostSA.ResultAutoPrint GetSetting("LMS", "Settings", "ProfileID", "1"), InstrumentID, .TextMatrix(.Row, 3), .TextMatrix(.Row, 6), .TextMatrix(.Row, 1)
                        End With
                    End If
                End If
                ctr = ctr + 1
            Loop
        End With
    End If
End If
.Enabled = True
End With
msfgResult_SelChange tabSection.Tab
End Sub

Private Sub msfgResult_MouseDown(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
mMouseClick = Button
If Button = vbKeyRButton And msfgResult(Index).Row > 0 Then
Else
    msfgResult(Index).Highlight = flexHighlightNever
    picTransfer(Index).Visible = False
End If
End Sub

Private Sub msfgResult_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
    With msfgResult(Index)
        If Val(GetSetting("LMS", "SearchResult", "DisableAnimation", "1")) = 0 Then
            If .MouseRow = .Row And picTools.Height < 450 Then
                tmrAnimate.Enabled = True
            ElseIf .MouseRow <> .Row And picTools.Height > 0 Then
                tmrAnimateDown.Enabled = True
                tmrAnimate.Enabled = False
            End If
        End If
        If .MouseRow > 0 Then
            If .MouseRow <> .Row Then
                HoverBoxVisible Index, True
                HoverBox Index, .MouseRow
            Else
                HoverBoxVisible Index, False
            End If
        End If
    cMouseRow = .MouseRow
    End With
End Sub

Private Sub msfgResult_MouseUp(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
Dim OffsetX As Integer
Dim OffsetY As Integer
If msfgResult(Index).Row = 0 Then Exit Sub
OffsetX = 300
OffsetY = 400
Set picPopupShadow.Container = tabSection
Set picPopup.Container = tabSection
If tabSection.Rows > 1 Then
    OffsetY = 350 + (295 * (tabSection.Rows - 1))
    OffsetX = 250
End If
msfgResult(Index).Redraw = False
If Button = vbKeyRButton And (UserRights <> "4" Or UserRights <> "5") And msfgResult(Index).Row = msfgResult(Index).MouseRow Then
    setPopup Index
    If x + OffsetX + picPopup.Width > msfgResult(Index).Width Then
        picPopup.Left = x + OffsetX - picPopup.Width
    Else
        picPopup.Left = x + OffsetX
    End If
    If y + OffsetY + picPopup.Height > msfgResult(Index).Height Then
        picPopup.Top = y + OffsetY - picPopup.Height
    Else
        picPopup.Top = y + OffsetY
    End If
    picPopupShadow.Height = picPopup.Height
    picPopupShadow.Width = picPopup.Width
    picPopupShadow.Top = picPopup.Top + 20
    picPopupShadow.Left = picPopup.Left + 20
    picPopupShadow.Visible = True
    picPopup.Visible = True
ElseIf Button = vbKeyRButton And (UserRights = "4" Or UserRights = "5") And msfgResult(Index).Row = msfgResult(Index).MouseRow Then
    setPopup Index
    If x + OffsetX + picPopup.Width > msfgResult(Index).Width Then
        picPopup.Left = x + OffsetX - picPopup.Width
    Else
        picPopup.Left = x + OffsetX
    End If
    If y + OffsetY + picPopup.Height > msfgResult(Index).Height Then
        picPopup.Top = y + OffsetY - picPopup.Height
    Else
        picPopup.Top = y + OffsetY
    End If
    picPopupShadow.Height = picPopup.Height
    picPopupShadow.Width = picPopup.Width
    picPopupShadow.Top = picPopup.Top + 20
    picPopupShadow.Left = picPopup.Left + 20
    picPopupShadow.Visible = True
    picPopup.Visible = True
Else
    picPopup.Visible = False
    picPopupShadow.Visible = False
    msfgResult(Index).Highlight = flexHighlightAlways
End If
If UserRights = "4" Or UserRights = "5" Then msfgResult(Index).ColSel = 13 Else msfgResult(Index).ColSel = 15
msfgResult(Index).Redraw = True
End Sub

Private Sub HighlightOver(ByRef obj As Object, Optional bgColor As Long = vbWhite, _
    Optional ForeColor As Long = vbBlack, _
    Optional IsOn As Boolean = True)
    Dim ctl As Control
    With obj
        If IsOn Then
            If (.Name <> "lblTitle" And .Name <> "lblStatus" And .Name <> "lblProgressStatus1" And .Name <> "lblProgressStatus2" And .Name <> "lbtnHide") Then
                .BackColor = bgColor
                .ForeColor = ForeColor
            End If
            For Each ctl In Me
                With ctl
                    If (TypeOf ctl Is Label) Then
                        If .Caption <> obj.Caption Then
                            If (.Name <> "lblTitle" And .Name <> "lblStatus" And .Name <> "lblProgressStatus1" And .Name <> "lblProgressStatus2" And .Name <> "lbtnHide") Then
                                .BackColor = vbButtonFace
                                .ForeColor = vbNormal
                            End If
                        Else
                            If (.Name <> "lblTitle" And .Name <> "lblStatus" And .Name <> "lblProgressStatus1" And .Name <> "lblProgressStatus2" And .Name <> "lbtnHide") Then
                                .BackColor = bgColor
                                .ForeColor = ForeColor
                            End If
                        End If
                    End If
                End With
            Next ctl
        Else
            For Each ctl In Me
                With ctl
                    If (.Name <> "lblTitle" And .Name <> "lblStatus" And .Name <> "lblProgressStatus1" And .Name <> "lblProgressStatus2" And .Name <> "lbtnHide") Then
                        .BackColor = vbButtonFace
                        .ForeColor = vbNormal
                    End If
                End With
            Next ctl
        End If
    End With
EXIT_HIGHLIGHT:
    Exit Sub
ERR_HIGHLIGHT:
    If Err.Number = 438 Then
        Resume Next
    End If
End Sub

Private Sub UpdateSelectedItems(mIndex As Integer, mySampleDetails As String)
Dim ctr As Long
Dim ctr2 As Integer
Dim startRow As Integer
Dim lastRow As Integer
Dim tStatus As String, tSampleid As String, tReqID As String, tSpecimen As String, tSupplementary As String
Dim arrTemp() As String
Dim arrSamDet() As String
Dim dtlCount As Integer
Dim rstWS As adodb.Recordset
Dim tReleaseStatus As String
Dim tPriority As String
    arrSampleDetails = ""
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then
        If msfgResult(mIndex).Row > msfgResult(mIndex).RowSel Then
            startRow = msfgResult(mIndex).RowSel
            lastRow = msfgResult(mIndex).Row
        Else
            startRow = msfgResult(mIndex).Row
            lastRow = msfgResult(mIndex).RowSel
        End If
        If InStr(1, mySampleDetails, "|") > 0 Then
            arrSamDet = Split(mySampleDetails, "|")
            dtlCount = UBound(arrSamDet) + 1
        Else
            dtlCount = 1
        End If
        If (lastRow - startRow + 1) = dtlCount Then
            ctr2 = 0
            For ctr = startRow To lastRow
                arrTemp = Split(arrSamDet(ctr2), "^")
                If UBound(arrTemp) > 0 Then
                    tReqID = arrTemp(0)
                    tStatus = arrTemp(1)
                    tSpecimen = arrTemp(2)
                    tSampleid = arrTemp(3)
                    tSupplementary = arrTemp(5)
                    tReleaseStatus = arrTemp(7)
                    tPriority = arrTemp(8)
                End If
                If msfgResult(mIndex).TextMatrix(ctr, 6) = tReqID And msfgResult(mIndex).TextMatrix(ctr, 8) = tSpecimen Then
                    msfgResult(mIndex).TextMatrix(ctr, 5) = tStatus
                    msfgResult(mIndex).TextMatrix(ctr, 4) = tSampleid
                    msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 14) = tReleaseStatus
                    msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 15) = tPriority
                    msfgResult(mIndex).TextMatrix(ctr, suppCol) = tSupplementary
                End If
                ctr2 = ctr2 + 1
            Next ctr
            setIcons2 mIndex, Val(startRow), False
        End If
    Else
        arrTemp = Split(mySampleDetails, "^")
        If UBound(arrTemp) > 0 Then
            tReqID = arrTemp(0)
            tStatus = arrTemp(1)
            tSpecimen = arrTemp(2)
            tSampleid = arrTemp(3)
            tSupplementary = arrTemp(5)
            tReleaseStatus = arrTemp(7)
            tPriority = arrTemp(8)
        End If
        If msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6) = tReqID And msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 8) = tSpecimen Then
            msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5) = tStatus
            msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4) = tSampleid
            msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, suppCol) = tSupplementary
            msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 14) = tReleaseStatus
            msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 15) = tPriority
            setIcons2 mIndex, msfgResult(mIndex).Row
        End If
    End If
End Sub

Public Sub RefreshSearchResult(mySampleDetails As String)
Dim ctr As Long
Dim ctr2 As Integer
Dim startRow As Integer
Dim lastRow As Integer
Dim tStatus As String, tSampleid As String, tReqID As String, tSpecimen As String, tSupplementary As String
Dim tCheckInLocation As String
Dim arrTemp() As String
Dim arrSamDet() As String
Dim dtlCount As Integer
Dim CurrentRow As Long
Dim tSampleDetails As String
Dim IndexCtr As Integer
If Len(Trim(mySampleDetails)) > 0 Then
    tSampleDetails = Blowfish.DecryptString(mySampleDetails, myKey, True)
    arrSampleDetails = ""
    If InStr(1, tSampleDetails, "|") > 0 Then
        arrSamDet = Split(tSampleDetails, "|")
    Else
        arrSamDet = Split(tSampleDetails, "|")
    End If
    For IndexCtr = 0 To tabSection.Tabs - 1
        With msfgResult(IndexCtr)
            If .Visible Then
                msfgResult(IndexCtr).Redraw = False
                For ctr = 1 To .Rows - 1
                    For ctr2 = 0 To UBound(arrSamDet)
                        arrTemp = Split(arrSamDet(ctr2), "^")
                        If UBound(arrTemp) >= 3 Then
                            tReqID = arrTemp(0)
                            tStatus = arrTemp(1)
                            tSpecimen = arrTemp(2)
                            tSampleid = arrTemp(3)
                            If UBound(arrTemp) >= 5 Then
                                tSupplementary = arrTemp(5)
                            End If
                            If UBound(arrTemp) >= 6 Then
                                If Len(Trim(arrTemp(6))) > 0 Then
                                    tCheckInLocation = arrTemp(6)
                                Else
                                    tCheckInLocation = ""
                                End If
                            End If
                        End If
                        If .TextMatrix(ctr, 6) = tReqID And .TextMatrix(ctr, 8) = tSpecimen And (.TextMatrix(ctr, 4) = tSampleid Or Len(Trim(.TextMatrix(ctr, 4))) = 0) Then
                            .TextMatrix(ctr, 5) = tStatus
                            .TextMatrix(ctr, 4) = tSampleid
                            .TextMatrix(ctr, suppCol) = tSupplementary
                            .TextMatrix(ctr, 12) = tCheckInLocation
                        End If
                    Next ctr2
                Next ctr
                setIcons2 IndexCtr, .TopRow, False
                msfgResult(IndexCtr).Redraw = True
            End If
        End With
    Next IndexCtr
End If
End Sub

Private Sub setVPopup(cIndex As Integer)
Dim ctr As Integer
Dim mLeft As Integer
Dim mWidth As Integer
Dim mGap As Integer
Dim tempStr As String
Dim tempBool As Boolean
On Error Resume Next
mLeft = 30
mWidth = 1760
mGap = 20
picMenu.Width = mLeft + (mGap * 2)
tempStr = mGetMenu(cIndex)
For ctr = 0 To Len(tempStr)
    lblWidthTest.Caption = lblVMenu(ctr).Caption
    mWidth = lblWidthTest.Width + 100
    lblVMenu(ctr).Width = mWidth
    If Mid(tempStr, ctr + 1, 1) = "1" Then
        tempBool = True
    Else
        tempBool = False
    End If
    If ctr = 8 Then
        lblVMenu(ctr).Visible = False
        imgVIcons(ctr).Visible = False
        tempBool = False
    Else
        lblVMenu(ctr).Visible = tempBool
        imgVIcons(ctr).Visible = tempBool
    End If
    lblVMenu(ctr).Left = mLeft
    imgVIcons(ctr).Left = mLeft + mGap
    If tempBool = True Then
        picMenu.Width = picMenu.Width + mWidth + mGap
        mLeft = mLeft + mWidth + mGap
    End If
Next ctr
If UserRights = "4" Or UserRights = "5" Then
    lblVMenu(0).Caption = String(7, " ") & "Open Request"
    imgVIcons(5).Top = imgVIcons(0).Top
    imgVIcons(0).Visible = True
    imgVIcons(5).Visible = True
Else
    lblVMenu(0).Caption = String(7, " ") & "Edit Result(s)"
End If
End Sub

Private Sub setPopup(cIndex As Integer)
Dim ctr As Integer
Dim mTop As Integer
Dim tempStr As String
Dim tempBool As Boolean
On Error Resume Next
mTop = 20
tempStr = mGetMenu(cIndex)
picPopup.Height = 3200
For ctr = 0 To Len(tempStr) - 1
    If Mid(tempStr, ctr + 1, 1) = "1" Then
        tempBool = True
    Else
        tempBool = False
    End If
    lblMenu(ctr).Visible = tempBool
    imgIcons(ctr).Visible = tempBool
    lblMenu(ctr).Top = mTop
    imgIcons(ctr).Top = mTop + 20
    If tempBool = True Then
        mTop = mTop + 315
    Else
        picPopup.Height = picPopup.Height - 315
    End If
Next ctr
If UserRights = "4" Or UserRights = "5" Then
    lblMenu(0).Caption = String(10, " ") & "Open Request"
    imgIcons(5).Top = imgIcons(0).Top
    imgIcons(0).Visible = False
    imgIcons(5).Visible = True
Else
    lblMenu(0).Caption = String(10, " ") & "Edit Result(s)"
End If
fraPopupMenu.Height = picPopup.Height
shpBorder.Height = picPopup.Height
End Sub

Private Function mGetMenu(mIndex As Integer) As String
Dim tempStr As String
Dim mStatus As String
Dim rstTemp As adodb.Recordset
tempStr = ""
mStatus = "0"
'Menu Item 0
If UserRights = "4" Or UserRights = "5" Then
    Select Case Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5))
        Case "5"
            mStatus = "0"
        Case "", "0", "1", "2", "3", "4", "6"
           mStatus = "1"
    End Select
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = "0"
Else
    mStatus = "1"
End If
tempStr = tempStr & mStatus
'Menu Item 1
If Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5)) = "0" Or Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5)) = "" Then
    mStatus = "1"
Else
    mStatus = "0"
End If
If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then
    If HasNewRecord(mIndex) Then
        mStatus = "1"
    Else
        mStatus = "0"
    End If
End If
If msfgResult(mIndex).ToolTipText = "No Test Requested." Then mStatus = "0"
tempStr = tempStr & mStatus
'Menu Item 2
If msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 12) <> WorkStationLocation And (Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5)) = "1" Or Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5)) = "3") Then
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = 0 Else mStatus = "1"
Else
    mStatus = "0"
End If
tempStr = tempStr & mStatus
'Menu Item 3
Select Case Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5))
    Case "1", "2", "3", "4", "6"
        mStatus = "1"
    Case "5", "0", ""
       mStatus = "0"
End Select
If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = "0"
tempStr = tempStr & mStatus
'Menu Item 4
Select Case Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5))
    Case "5"
        If Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 14)) = "1" Then
            mStatus = "0"
        Else
            mStatus = "1"
        End If
    Case 7
        mStatus = "1"
    Case "", "0", "1", "2", "3", "6", "4"
       mStatus = "0"
End Select
If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = 0
tempStr = tempStr & mStatus
'Menu Item 5
If UserRights = "4" Or UserRights = "5" Then
    mStatus = "0"
Else
    Select Case Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5))
        Case "5"
            If Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 14)) = "1" Then
                mStatus = "0"
            Else
                mStatus = "1"
            End If
        Case "", "0", "1", "2", "3", "4", "6", "7"
           mStatus = "0"
    End Select
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = "1"
End If
tempStr = tempStr & mStatus
'Menu Item 6
If UserRights <> "4" And UserRights <> "5" Then
    Select Case Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5))
        Case "5"
            mStatus = "0"
        Case "", "0", "1", "2", "3", "4", "6"
           mStatus = "1"
    End Select
Else
    mStatus = "0"
End If
If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = 0
tempStr = tempStr & mStatus
'Menu Item 7
If UserRights <> "4" And UserRights <> "5" Then
    Select Case Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 5))
        Case "5"
            mStatus = "0"
        Case "1", "2", "3", "4", "6"
           mStatus = "1"
    End Select
    If msfgResult(mIndex).RowSel <> msfgResult(mIndex).Row Then mStatus = "0"
Else
    mStatus = "0"
End If
tempStr = tempStr & mStatus
'Menu Item 8
tempStr = tempStr & "0"
'Menu Item 9
Set rstTemp = myConnection.Execute("sp_GetReportAvailable '" & Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6)) & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    If CInt("0" & rstTemp.Fields("TOTALREQUEST").Value) > 1 And rstTemp.Fields("TOTALREQUEST").Value = rstTemp.Fields("APPROVED").Value Then
        mStatus = "1"
        SetFormValue Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 6)), Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 4)), UserID
    Else
        mStatus = "0"
    End If
Else
    mStatus = "0"
End If
tempStr = tempStr & mStatus
Set rstTemp = Nothing
mGetMenu = tempStr
End Function

Private Function HasNewRecord(mIndex As Integer) As Boolean
Dim ctrStart As Integer, ctrEnd As Integer, ctr As Integer
HasNewRecord = False
With msfgResult(mIndex)
    If .RowSel > .Row Then
        ctrStart = .Row
        ctrEnd = .RowSel
    ElseIf .Row > .RowSel Then
        ctrStart = .RowSel
        ctrEnd = .Row
    End If
    For ctr = ctrStart To ctrEnd
        If .TextMatrix(ctr, 5) = "" Or .TextMatrix(ctr, 5) = "0" Then
            HasNewRecord = True
            Exit For
        End If
    Next ctr
End With
End Function

Private Function GenerateToolTip(mIndex As Integer, mText As String, Optional mName As String = "")
'On Error GoTo CreateError
    Set MyToolTip = New cTooltip

    With MyToolTip
        .HwndParentControl = msfgResult(mIndex).hwnd
        .Text = mText
        .Style = TTBalloon
        If Len(Trim(mName)) > 0 Then .Title = mName
        Call .Create
    End With
CreateExit:
    On Error Resume Next
    Exit Function
CreateError:
    Call MsgBox(Err.Number & ":" & Err.Description, vbCritical, "Create()")
    Resume CreateExit
End Function

Private Sub msfgResult_Scroll(Index As Integer)
Dim temprow As Long
On Error Resume Next
msfgResult(Index).Redraw = False
picPopup.Visible = False
picPopupShadow.Visible = False
    temprow = msfgResult(Index).Row
    setIcons2 Index, msfgResult(Index).TopRow
    msfgResult(Index).Row = temprow
    If UserRights = "4" Or UserRights = "5" Then msfgResult(Index).ColSel = 13 Else msfgResult(Index).ColSel = 15
    vscGrid(Index).Value = msfgResult(Index).TopRow
If msfgResult(Index).RowIsVisible(msfgResult(Index).Row) Then
    If msfgResult(Index).RowIsVisible(msfgResult(Index).Row + 1) Then
        HighLightVisible True, Index
        HighlightBox Index
        ShowReTransmit True, msfgResult(Index).TextMatrix(msfgResult(Index).Row, 13), msfgResult(Index).TextMatrix(msfgResult(Index).Row, 14)
    Else
        HighLightVisible False, Index
        cmdReTranmit.Visible = False
        ShowReTransmit False, msfgResult(Index).TextMatrix(msfgResult(Index).Row, 13), msfgResult(Index).TextMatrix(msfgResult(Index).Row, 14)
    End If
Else
    HighLightVisible False, Index
    ShowReTransmit False, msfgResult(Index).TextMatrix(msfgResult(Index).Row, 13), msfgResult(Index).TextMatrix(msfgResult(Index).Row, 14)
End If
msfgResult(Index).Redraw = True
End Sub

Private Sub msfgResult_SelChange(Index As Integer)
Dim ctr As Integer
Dim rstTemp As adodb.Recordset
Dim rstTemp2 As adodb.Recordset
Dim mSection As String
Dim tempStr As String
Dim tempStr2 As String
'On Error Resume Next
'DoEvents
If Not LoadingSection Then
    tempStr = ""
    tempStr2 = ""
    mSection = ""
    picPopup.Visible = False
    picPopupShadow.Visible = False
    If msfgResult(Index).Visible And LostFocus = False Then msfgResult(Index).SetFocus
        msfgResult(Index).RowSel = msfgResult(Index).Row
        Set rstTemp = myConnection.Execute("sp_DisplayRequestExam '" & msfgResult(Index).TextMatrix(msfgResult(Index).Row, 6) & "','" & msfgResult(Index).TextMatrix(msfgResult(Index).Row, 9) & "','" & msfgResult(Index).TextMatrix(msfgResult(Index).Row, 8) & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            ctr = 1
            Do While Not rstTemp.EOF
                tempStr = tempStr & rstTemp.Fields("TestName").Value & ", "
                tempStr2 = tempStr2 & "  " & ctr & ". " & rstTemp.Fields("TestName").Value & vbCrLf
                ctr = ctr + 1
                rstTemp.MoveNext
            Loop
            If Len(Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4))) > 0 Then
                tempStr2 = tempStr2 & TrackSpecimen(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4))
            End If
            Set rstTemp2 = myConnection.Execute("sp_DisplayRequestExam_Others '" & msfgResult(Index).TextMatrix(msfgResult(Index).Row, 6) & "','" & msfgResult(Index).TextMatrix(msfgResult(Index).Row, 9) & "','" & msfgResult(Index).TextMatrix(msfgResult(Index).Row, 8) & "'")
            If rstTemp2.RecordCount > 0 Then
                rstTemp2.MoveFirst
                tempStr2 = tempStr2 & vbCrLf & String(50, "_") & vbCrLf
                tempStr2 = tempStr2 & "OTHER REQUESTS" & vbCrLf
                Do While Not rstTemp2.EOF
                    If mSection <> rstTemp2.Fields("SECTIONNAME").Value & "" Then
                        mSection = rstTemp2.Fields("SECTIONNAME").Value
                        tempStr2 = tempStr2 & "     " & rstTemp2.Fields("SECTIONNAME").Value & " - " & rstTemp2.Fields("RVSAMPLEID").Value & vbCrLf
                        ctr = 1
                    End If
                    tempStr2 = tempStr2 & "          " & "- " & rstTemp2.Fields("TestName").Value & vbCrLf
                    ctr = ctr + 1
                    rstTemp2.MoveNext
                Loop
            End If
            tempStr = Left(tempStr, Len(tempStr) - 2)
            If Len(Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4))) > 0 Then
                SpecimenProperties = String(50, "_") & vbCrLf & tempStr2 & GetSID2(Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4)))
                SpecimenProperties = Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 3)) & " - " & Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 4)) & vbCrLf & SpecimenProperties
            Else
                SpecimenProperties = String(50, "_") & vbCrLf & tempStr2
                SpecimenProperties = Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 3)) & " - " & "NOT YET CHECKED-IN" & vbCrLf & SpecimenProperties
            End If
            lblStatus(Index).Caption = Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 3)) & ":  " & tempStr
            lblStatus(Index).Caption = Replace(lblStatus(Index).Caption, "&", "&&")
            msfgResult(Index).ToolTipText = ""
        Else
            SpecimenProperties = String(50, "_") & vbCrLf & "NO TEST REQUEST..."
            SpecimenProperties = Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 3)) & vbCrLf & SpecimenProperties
            msfgResult(Index).ToolTipText = "No Test Requested."
            lblStatus(Index).Caption = Trim(msfgResult(Index).TextMatrix(msfgResult(Index).Row, 3)) & ": No Test Requested... "
        End If
End If
End Sub

Private Sub picTabBG_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
HoverBoxVisible Index, False
End Sub

Private Sub picTools_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
If picTools.Height < 450 Then
    tmrAnimate.Enabled = True
End If
End Sub

Private Sub tabSection_Click(PreviousTab As Integer)
Dim ctr As Integer
picPopup.Visible = False
picPopupShadow.Visible = False
lblStatus(PreviousTab).Visible = False
On Error Resume Next
lblStatus(tabSection.Tab).Visible = True
For ctr = 0 To tabSection.Tabs - 1
    If ctr = tabSection.Tab Then
        If lblStatus(ctr).Caption = "NO RECORD FOUND." Or lblStatus(ctr).Caption = "QUERY TIMEOUT" Then
            msfgResult(ctr).Visible = False
            HighLightVisible False, ctr
            picTransfer(ctr).Visible = False
        Else
            msfgResult(ctr).Visible = True
            msfgResult(ctr).ColSel = msfgResult(ctr).Cols - 1
            HighLightVisible True, ctr
            HighlightBox ctr
            HighlightBox ctr
        End If
    Else
        msfgResult(ctr).Visible = False
        HighLightVisible False, ctr
    End If
Next ctr
Select Case UserRights
    Case 1, 2, 3
        tabSection.TabPicture(tabSection.Tab) = LoadPicture(Environ$("TEMP") & "\" & SectionIDTab(tabSection.Tab) & "_O.jpg")
        tabSection.TabPicture(PreviousTab) = LoadPicture(Environ$("TEMP") & "\" & SectionIDTab(PreviousTab) & "_C.jpg")
    Case 4, 5
        tabSection.TabPicture(0) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
        tabSection.TabPicture(PreviousTab) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_C.jpg")
        'tabSection.TabPicture(PreviousTab) = LoadPicture(Environ$("TEMP") & "\" & SectionIDTab(PreviousTab) & "_C.jpg")
End Select

If msfgResult(tabSection.Tab).Visible Then
    msfgResult(tabSection.Tab).SetFocus
    msfgResult_SelChange tabSection.Tab
    HighLightVisible True, tabSection.Tab
Else
    ShowReTransmit False, msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 13), msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 14)
End If

End Sub

Private Sub tabSection_GotFocus()
On Error Resume Next
If msfgResult(tabSection.Tab).Visible Then
    msfgResult(tabSection.Tab).SetFocus
End If
End Sub

Private Sub tabSection_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
    isResultVisible = False
    Unload frmSearchResult2
End If
End Sub

Private Sub tmrAnimate_Timer()
picTools.Height = picTools.Height + 50
If picTools.Height >= 500 Then
    tmrAnimate.Enabled = False
    msfgResult_SelChange tabSection.Tab
    GenerateToolTip tabSection.Tab, SpecimenProperties, Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 3)) & " - " & Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 4))
End If
End Sub

Private Sub tmrAnimateDown_Timer()
If picTools.Height > 15 Then
    picTools.Height = picTools.Height - 50
'    tmrAnimateDown.Enabled = False
Else
    tmrAnimateDown.Enabled = False
    SpecimenProperties = ""
    GenerateToolTip tabSection.Tab, SpecimenProperties, Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 3)) & " - " & Trim(msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 4))
End If
End Sub

Private Function GetPointerColor(mIndex As Integer, CurrentRow As Long) As Long
Dim tempColor As Long
With msfgResult(mIndex)
    Select Case Trim(.TextMatrix(CurrentRow, 5))
        Case "0", ""
            tempColor = Shape1.FillColor
        Case "1"
            tempColor = Shape4.FillColor
        Case "2"
            tempColor = Shape5.FillColor
        Case "3"
            tempColor = Shape7.FillColor
        Case "4"
            tempColor = Shape2.FillColor
        Case "5"
            tempColor = Shape3.FillColor
        Case "6"
            tempColor = Shape9.FillColor
        Case "7"
            tempColor = Shape6.FillColor
        End Select
End With
GetPointerColor = tempColor
End Function

Private Sub tmrLoad_Timer()
tmrLoad.Enabled = False
If Len(Trim(mQuery)) > 0 Then
    LoadSections
    Form_Resize
    On Error Resume Next
    If tabSection.Visible Then
        Select Case UserRights
            Case 1, 2, 3
                tabSection.Tab = Val(GetSetting("LMS", "SEARCHRESULT", UserID, "0"))
                tabSection.TabPicture(tabSection.Tab) = LoadPicture(Environ$("TEMP") & "\" & SectionIDTab(tabSection.Tab) & "_O.jpg")
            Case 4, 5
                tabSection.Tab = 0
                tabSection.TabPicture(tabSection.Tab) = LoadPicture(Environ$("TEMP") & "\" & "AS" & "_O.jpg")
        End Select
    End If
End If
End Sub

Public Property Let wSearchQuery(ByVal vNewValue As String)
    mQuery = vNewValue
End Property

Private Function GetSID2(mSampleNumber As String) As String
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select distinct SID2 from tbLabInstrumentRequest2 where SampleNumber ='" & mSampleNumber & "' and LEN(ISNULL(SID2,'')) > 0")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    GetSID2 = String(50, "_") & vbCrLf & rstTemp.Fields("SID2").Value & " INTEGRATED SAMPLE NUMBER (BARCODE)" & vbCrLf
Else
    GetSID2 = ""
End If
End Function

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
  Dim ctl As Control
  
  For Each ctl In Me.Controls
    If TypeOf ctl Is MSHFlexGrid Then
      If IsOver(ctl.hwnd, Xpos, Ypos) Then FlexGridScroll ctl, MouseKeys, Rotation, Xpos, Ypos
    End If
  Next ctl
End Sub

Private Sub vscGrid_Change(Index As Integer)
    msfgResult(Index).TopRow = vscGrid(Index).Value
End Sub

Private Sub vscGrid_Scroll(Index As Integer)
On Error GoTo errFound
With msfgResult(Index)
    .TopRow = vscGrid(Index).Value + 1
End With
errFound:
    If Err.Number = 30009 Then
        vscGrid(Index).Max = msfgResult(Index).TopRow
        vscGrid(Index).Value = msfgResult(Index).TopRow
    End If
End Sub

Private Function getSuppOverlay(mSuppVal As String, mDefaultValue As String) As String
Dim strTemp As String
Select Case Val(mSuppVal)
    Case 1
        strTemp = "supp1"
    Case 2
        strTemp = "supp2"
    Case 3
        strTemp = "supp3"
    Case Else
        strTemp = mDefaultValue
End Select
getSuppOverlay = strTemp
End Function

Private Function TrackSpecimen(mySampleID As String) As String
Dim rstTemp As adodb.Recordset
Dim tempStr As String
Dim tempDate As String
Dim timeH As String, timeM As String, timeS As String, timeDiff As String
tempStr = ""
tempDate = ""
If Len(Trim(mySampleID)) > 0 Then
    Set rstTemp = myConnection.Execute("sp_specimentracking '" & Replace(mySampleID, "'", "''") & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If Len(Trim(tempDate)) = 0 Then
                tempDate = Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss")
                timeDiff = "--:--:--"
            Else
                timeH = DateDiff("h", tempDate, Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss"))
                timeM = DateDiff("n", tempDate, Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss"))
                timeS = DateDiff("s", tempDate, Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss"))
                timeDiff = SetElapseTime(timeH, timeM, timeS)
                tempDate = Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss")
            End If
            Select Case rstTemp.Fields("Transaction").Value & ""
                Case "BARCODE"
                   tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                       "Barcode Printed by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                Case "REQUESTED", "BARCODED"
                    tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                        "Request Generated by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                Case "LOADED"
                    If Len(Trim(rstTemp.Fields("USER").Value & "")) > 0 Then
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Sample Run by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    Else
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Sample Run." & rstTemp.Fields("USER").Value & vbCrLf
                    End If
                Case "APPROVED"
                    If rstTemp.Fields("Supplementary").Value & "" = "0" Or rstTemp.Fields("Supplementary").Value & "" = "" Then
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Verified and Approved by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    Else
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Initial Result by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    End If
                Case "RELEASED"
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Result Released by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                Case "PRINT", "FINALPRINT"
                    If rstTemp.Fields("Supplementary").Value & "" = "0" Or rstTemp.Fields("Supplementary").Value & "" = "" Then
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Result printed by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    Else
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Initial Result printed by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    End If
                Case "INITPRINT"
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Initial Result printed by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                Case "SUPLPRINT"
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Supplementary Result printed by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                Case "CHECKIN"
                    If rstTemp.Fields("transdate").Value & "" <> 0 Or Len(Trim(rstTemp.Fields("transdate").Value & "")) = 0 Then
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Specimen " & mySampleID & "-" & rstTemp.Fields("PeriodRun").Value & " Checked-In at " & rstTemp.Fields("LOCATION").Value & " by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    Else
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Specimen Checked-In at " & rstTemp.Fields("LOCATION").Value & " by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                    End If
                Case "CHECKOUT"
                    If rstTemp.Fields("transdate").Value & "" <> 0 Or Len(Trim(rstTemp.Fields("transdate").Value & "")) = 0 Then
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Result Checkout at " & rstTemp.Fields("LOCATION").Value & " by " & rstTemp.Fields("USER").Value & "." & vbCrLf & _
                            IIf(Len(Trim(rstTemp.Fields("REMARKS").Value & "")) = 0, "", String(Len(Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": "), " ") & "CHECK OUT REMARKS: " & rstTemp.Fields("REMARKS").Value & "" & vbCrLf)
                    Else
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Result Checkout at " & rstTemp.Fields("LOCATION").Value & " by " & rstTemp.Fields("USER").Value & "." & vbCrLf & _
                            IIf(Len(Trim(rstTemp.Fields("REMARKS").Value & "")) = 0, "", String(Len(Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": "), " ") & "CHECK OUT REMARKS: " & rstTemp.Fields("REMARKS").Value & "" & vbCrLf)
                    End If
                Case "UNAPPROVED"
                    tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                        "Result Unapproved by " & rstTemp.Fields("USER").Value & "." & vbCrLf
                Case "CANCELLED"
                    tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                        "Specimen Cancelled by " & rstTemp.Fields("USER").Value & "." & vbCrLf & _
                        IIf(Len(Trim(rstTemp.Fields("REMARKS").Value & "")) = 0, "", String(Len(Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": "), " ") & "NOTE: " & rstTemp.Fields("REMARKS").Value & "" & vbCrLf)
                Case "HISTRNS"
                    If Len(Trim(rstTemp.Fields("USER").Value & "")) = 0 Then
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Transmit to HIS by Unknown User(OLD Ver.). from " & rstTemp.Fields("location").Value & vbCrLf
                    Else
                        tempStr = tempStr & Format(rstTemp.Fields("transdate").Value & "", "dd-MMM-YY HH:mm:ss") & "(" & timeDiff & ")" & ": " & _
                            "Transmit to HIS by " & rstTemp.Fields("USER").Value & ". from " & rstTemp.Fields("location").Value & vbCrLf
                    End If
            End Select
            rstTemp.MoveNext
        Loop
    End If
End If
If Len(Trim(tempStr)) > 0 Then
    tempStr = String(50, "-") & vbCrLf & tempStr & String(50, "-") & vbCrLf
    TrackSpecimen = tempStr
End If
End Function

Private Function GetSampleIDFromDetails(mSampleDeTails As String) As String
Dim arrSampleM() As String
Dim arrSampleD() As String
Dim ctr1 As Integer
Dim tempStr As String
tempStr = ""
arrSampleM = Split(mSampleDeTails, "|")
For ctr1 = 0 To UBound(arrSampleM)
    arrSampleD = Split(arrSampleM(ctr1), "^")
        If UBound(arrSampleD) >= 3 Then
            If Len(Trim(tempStr)) = 0 Then
                tempStr = arrSampleD(3)
            Else
                tempStr = tempStr & "^" & arrSampleD(3)
            End If
        End If
Next ctr1
If Len(Trim(tempStr)) > 0 Then
    GetSampleIDFromDetails = tempStr
Else
    GetSampleIDFromDetails = mSampleDeTails
End If
End Function

Private Sub HighlightBox(mIndex As Integer, Optional mBorderLen As Integer = 40)
Dim mWidth As Integer
Dim mBackColor As Long
Dim pbWidth As Integer
mBackColor = vbHighlight
pbWidth = 1635
With msfgResult(mIndex)
    If .Visible Then
        If .RowIsVisible(.Row) Then
            HTOP(mIndex).BackColor = mBackColor
            HBOT(mIndex).BackColor = mBackColor
            HLFT(mIndex).BackColor = mBackColor
            HRGT(mIndex).BackColor = mBackColor
            If UserRights = "4" Or UserRights = "5" Then
                mWidth = .ColWidth(0) + .ColWidth(1) + .ColWidth(2) + .ColWidth(3) + .ColWidth(4) + .ColWidth(10) + .ColWidth(13)
            Else
                mWidth = .ColWidth(0) + .ColWidth(1) + .ColWidth(2) + .ColWidth(3) + .ColWidth(4) + .ColWidth(13) + .ColWidth(15)
            End If
            HTOP(mIndex).Height = mBorderLen
            HTOP(mIndex).Top = .CellTop + .Top - HBOT(mIndex).Height
            HTOP(mIndex).Width = mWidth
            HTOP(mIndex).Left = .Left
            HBOT(mIndex).Height = mBorderLen
            HBOT(mIndex).Top = (.CellTop + .Top + .RowHeightMin) - HBOT(mIndex).Height
            HBOT(mIndex).Width = mWidth
            HBOT(mIndex).Left = .Left
            HLFT(mIndex).Width = mBorderLen * 0.75
            HLFT(mIndex).Left = .Left
            HLFT(mIndex).Top = HTOP(mIndex).Top
            HLFT(mIndex).Height = .CellHeight + mBorderLen
            HRGT(mIndex).Width = mBorderLen
            HRGT(mIndex).Left = .Left + mWidth + HSRGT(mIndex).Width - mBorderLen
            HRGT(mIndex).Top = HTOP(mIndex).Top
            HRGT(mIndex).Height = .CellHeight + mBorderLen
        
            HSTOP(mIndex).BackColor = vbWhite
            HSTOP(mIndex).Top = .CellTop + .Top - HBOT(mIndex).Height + HTOP(mIndex).Height
            HSTOP(mIndex).Width = mWidth - (mBorderLen * 2)
            HSTOP(mIndex).Left = .Left + mBorderLen
            
            HSBOT(mIndex).BackColor = vbWhite
            HSBOT(mIndex).Top = (.CellTop + .Top + .RowHeightMin) - HBOT(mIndex).Height - HSBOT(mIndex).Height
            HSBOT(mIndex).Width = mWidth - (mBorderLen * 2)
            HSBOT(mIndex).Left = .Left + mBorderLen
        
            HSRGT(mIndex).BackColor = vbWhite
            HSRGT(mIndex).Top = .CellTop + .Top
            HSRGT(mIndex).Height = .CellHeight + (HSTOP(mIndex).Height * 2) - mBorderLen
            HSRGT(mIndex).Left = .Left + mBorderLen + mWidth - (mBorderLen * 2) - (HSRGT(mIndex) * 2)
            
            cmdReTranmit.Height = HSRGT(mIndex).Height
            cmdReTranmit.Width = cmdReTranmit.Height
            cmdReTranmit.Top = .CellTop + .Top - HBOT(mIndex).Height + HTOP(mIndex).Height
            cmdReTranmit.Left = HRGT(mIndex).Left - cmdReTranmit.Width
            ShowReTransmit True, .TextMatrix(msfgResult(mIndex).Row, 13), .TextMatrix(msfgResult(mIndex).Row, 14)
            
            picTools.Height = 0
            picTools.Visible = True
            picTools.Top = HBOT(mIndex).Top
            picTools.Left = HLFT(mIndex).Left
            picTools.Width = mWidth
            shProgressBG.BackColor = vb3DDKShadow
            shProgress2.BackColor = vb3DDKShadow
            lblProgressStatus1.ForeColor = vbHighlightText
            Set picTransfer(mIndex).Container = tabSection
            picTransfer(mIndex).Visible = False
            picTransfer(mIndex).Width = 400
            picTransfer(mIndex).Top = HTOP(mIndex).Top + mBorderLen + ((.CellHeight / 2) - (picTransfer(mIndex).Height / 2))
            picTransfer(mIndex).Left = HRGT(mIndex).Left - picTransfer(mIndex).Width - mBorderLen
            picMenu.BackColor = .CellBackColor
            Select Case Trim(.TextMatrix(.Row, 5))
                Case "0", ""
                    shProgress.BackColor = &H80FFFF
                    lblProgressStatus2.ForeColor = &H404000
                    shProgress.Width = 0
                    lblProgressStatusPercent.Caption = "0%"
                    lblProgressStatus1.Caption = "New Request"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption
                Case "1"
                    shProgress.BackColor = &H80FFFF
                    lblProgressStatus2.ForeColor = &H404000
                    shProgress.Width = pbWidth * 0.1
                    lblProgressStatusPercent.Caption = "10%"
                    lblProgressStatus1.Caption = "Request Received"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption
                Case "2"
                    shProgress.BackColor = &H80FFFF
                    lblProgressStatus2.ForeColor = &H404000
                    shProgress.Width = pbWidth * 0.3
                    lblProgressStatusPercent.Caption = "30%"
                    lblProgressStatus1.Caption = "Running"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption
                Case "3"
                    shProgress.BackColor = &H80FFFF
                    lblProgressStatus2.ForeColor = &H404000
                    shProgress.Width = pbWidth * 0.5
                    lblProgressStatusPercent.Caption = "50%"
                    lblProgressStatus1.Caption = "Instrument Result"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption
                Case "4"
                    shProgress.BackColor = &H80FF80
                    lblProgressStatus2.ForeColor = &H404000
                    shProgress.Width = pbWidth * 0.75
                    lblProgressStatusPercent.Caption = "75%"
                    lblProgressStatus1.Caption = "Edited"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption

                Case "5"
                    If .Cols > 14 Then
                        If Trim(.TextMatrix(.Row, 14)) = "1" Then
                            shProgress.BackColor = &H80FF80
                            lblProgressStatus2.ForeColor = &H404000
                            shProgress.Width = pbWidth * 0.9
                            lblProgressStatusPercent.Caption = "90%"
                            lblProgressStatus1.Caption = "Unreleased"
                            lblProgressStatus2.Caption = lblProgressStatus1.Caption
                        Else
                            shProgress.BackColor = &HC000&
                            lblProgressStatus2.ForeColor = &H404000
                            shProgress.Width = pbWidth
                            lblProgressStatusPercent.Caption = "100%"
                            lblProgressStatus1.Caption = "Completed"
                            lblProgressStatus2.Caption = lblProgressStatus1.Caption
                        End If
                    Else
                        shProgress.BackColor = &HC000&
                        lblProgressStatus2.ForeColor = &H404000
                        shProgress.Width = pbWidth
                        lblProgressStatusPercent.Caption = "100%"
                        lblProgressStatus1.Caption = "Completed"
                        lblProgressStatus2.Caption = lblProgressStatus1.Caption
                    End If
                Case "6"
                    shProgress.BackColor = &H80FF80
                    lblProgressStatus2.ForeColor = &H404000
                    shProgress.Width = pbWidth * 0.8
                    lblProgressStatusPercent.Caption = "80%"
                    lblProgressStatus1.Caption = "Unapproved"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption
                Case "7"
                    shProgress.BackColor = vbRed
                    lblProgressStatus2.ForeColor = vbWhite
                    shProgress.Width = pbWidth * 1
                    lblProgressStatusPercent.Caption = "0%"
                    lblProgressStatus1.Caption = "Cancelled"
                    lblProgressStatus2.Caption = lblProgressStatus1.Caption
            End Select
        Else
            HighLightVisible False, mIndex
            ShowReTransmit False, .TextMatrix(msfgResult(mIndex).Row, 13), .TextMatrix(msfgResult(mIndex).Row, 14)
        End If
    End If
End With
End Sub

Private Sub SaveSectionTab(mSectionName As String, mSectionID As String, mCount As String, Optional mAlert As Boolean = False)
Dim ctrStart As Integer
Dim ctrEnd As Integer
Dim ctr As Integer
Dim ctrCount As Integer
picTab.Cls
If mAlert Then
    picTab.BackColor = vbRed
    picTab.ForeColor = vbWhite
Else
    picTab.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    picTab.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
End If
picTab.Font.Name = "Courier New"
picTab.Font.Size = 10
picTab.Font.Bold = True
lblTab.Font = picTab.Font
lblTab.Caption = "W"
picTab.Width = lblTab.Width * (Len(mSectionName) + 3)
picTab.CurrentY = 0
picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * ((Len(mSectionName)) / 2))
picTab.Print mSectionName
ctrStart = picTab.Height / 2 - 100
ctrEnd = picTab.Height
picTab.DrawWidth = 1
ctrCount = 1
For ctr = ctrStart To ctrEnd
    picTab.Line (0, ctr)-(picTab.Width, ctr), GetSetting("LMS", "FormColors", "Accent", &H271A01) '&H6B4B01
    ctr = ctr + 1
    ctrCount = ctrCount + 1
Next ctr

picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * Len(CStr(mCount)) / 2)
picTab.CurrentY = (picTab.Height / 2) - 50
If IsNumeric(mCount) Then
    If mCount = 0 Then
        picTab.Font.Size = 10
        picTab.ForeColor = &HFFFFFF
        picTab.Font.Name = "Courier New"
        lblTab.Font = picTab.Font
        picTab.CurrentX = (picTab.Width / 2) - (105 * 2)
        picTab.CurrentY = (picTab.Height / 2) - 10
        picTab.Print "NONE"
    Else
        picTab.Font.Size = 10
        picTab.ForeColor = &HFFFFFF
        picTab.Font.Name = "Courier New"
        lblTab.Font = picTab.Font
        picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * Len(CStr(mCount)) / 2)
        picTab.Print CStr(mCount)
    End If
Else
    picTab.Font.Size = 10
    picTab.ForeColor = &HFFFFFF
    picTab.Font.Name = "Courier New"
    lblTab.Font = picTab.Font
    picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * Len(CStr(mCount)) / 2)
    picTab.Print mCount
End If
picTab.Picture = picTab.Image
SavePicture picTab.Picture, Environ$("temp") & "\" & mSectionID & "_C.jpg"

picTab.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
picTab.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
picTab.Font.Name = "Arial Unicode MS"
picTab.Font.Size = 8
lblTab.Font = picTab.Font
ctrCount = 1
For ctr = ctrStart To ctrEnd
    picTab.Line (0, ctr)-(picTab.Width, ctr), GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    ctr = ctr + 1
    ctrCount = ctrCount + 1
Next ctr

picTab.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * Len(CStr(mCount)) / 2)
picTab.CurrentY = (picTab.Height / 2) - 50
If IsNumeric(mCount) Then
    If mCount = 0 Then
        picTab.Font.Size = 10
        picTab.Font.Name = "Courier New"
        lblTab.Font = picTab.Font
        picTab.CurrentX = (picTab.Width / 2) - (105 * 2)
        picTab.CurrentY = (picTab.Height / 2) - 10
        picTab.Print "NONE"
    Else
        picTab.Font.Size = 14
        picTab.Font.Name = "Courier New"
        lblTab.Font = picTab.Font
        picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * Len(CStr(mCount)) / 2)
        picTab.Print CStr(mCount)
    End If
Else
    picTab.Font.Size = 14
    picTab.Font.Name = "Courier New"
    lblTab.Font = picTab.Font
    picTab.CurrentX = (picTab.Width / 2) - (lblTab.Width * Len(CStr(mCount)) / 2) - (105 * 2)
    picTab.Print mCount
End If
picTab.Picture = picTab.Image
SavePicture picTab.Picture, Environ$("temp") & "\" & mSectionID & "_O.jpg"
picTab.Picture = Nothing
End Sub

Private Sub HighLightVisible(IsVisible As Boolean, mIndex As Integer)
    HTOP(mIndex).Visible = IsVisible
    HBOT(mIndex).Visible = IsVisible
    HLFT(mIndex).Visible = IsVisible
    HRGT(mIndex).Visible = IsVisible
    HSTOP(mIndex).Visible = IsVisible
    HSBOT(mIndex).Visible = IsVisible
    HSRGT(mIndex).Visible = IsVisible
    picTools.Height = 0
    picTools.Visible = IsVisible
    If Len(Trim(msfgResult(mIndex).TextMatrix(msfgResult(mIndex).Row, 13))) > 0 Then
'        picTransfer(mIndex).Visible = IsVisible
'        imgTransfer(mIndex).Visible = IsVisible
    Else
'        picTransfer(mIndex).Visible = False
'        imgTransfer(mIndex).Visible = False
    End If
    If IsVisible Then
        Set picTools.Container = tabSection
        setVPopup mIndex
    End If
End Sub


Private Sub HoverBox(mIndex As Integer, hRow As Long)
Dim mWidth As Integer
Dim mBackColor As Long
Dim mBorderLen As Integer
mBorderLen = 10
With msfgResult(mIndex)
    If UserRights = "4" Or UserRights = "5" Then
        mWidth = .ColWidth(0) + .ColWidth(1) + .ColWidth(2) + .ColWidth(3) + .ColWidth(4) + .ColWidth(10) + .ColWidth(13)
    Else
        mWidth = .ColWidth(0) + .ColWidth(1) + .ColWidth(2) + .ColWidth(3) + .ColWidth(4) + .ColWidth(13) + .ColWidth(15)
    End If
    If GetPointerColor(mIndex, hRow) = vbWhite Then mBackColor = vbButtonShadow Else mBackColor = vbWhite
    HVTOP(mIndex).BackColor = mBackColor
    HVTOP(mIndex).Height = mBorderLen
    HVTOP(mIndex).Top = .RowPos(hRow) + .Top - HVBOT(mIndex).Height
    HVTOP(mIndex).Width = mWidth
    HVTOP(mIndex).Left = .Left
    HVBOT(mIndex).BackColor = mBackColor
    HVBOT(mIndex).Height = mBorderLen
    HVBOT(mIndex).Top = (.RowPos(hRow) + .Top + .RowHeightMin) - HVBOT(mIndex).Height
    HVBOT(mIndex).Width = mWidth
    HVBOT(mIndex).Left = .Left
End With
End Sub

Private Sub HoverBoxVisible(mIndex As Integer, IsVisible As Boolean)
    HVTOP(mIndex).Visible = IsVisible
    If HVBOT(mIndex).Top > (msfgResult(mIndex).Top + msfgResult(mIndex).Height) Then HVBOT(mIndex).Visible = False Else HVBOT(mIndex).Visible = IsVisible
    HVLFT(mIndex).Visible = False
    HVRGT(mIndex).Visible = False
End Sub

Private Sub ShowReTransmit(mShow As Boolean, mSampleID As String, mOnHold As String)
If Len(Trim(mSampleID)) > 0 And Not mOnHold = "1" And (msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5) = "5" Or msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5) = "6") Then
    If mShow Then
        cmdReTranmit.Visible = True
    Else
        cmdReTranmit.Visible = False
    End If
Else
    If Val(FindSetting("LMS", "SearchResult", "ShowHisTrans", "0")) = 1 And Not mOnHold = "1" And (msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5) = "5" Or msfgResult(tabSection.Tab).TextMatrix(msfgResult(tabSection.Tab).Row, 5) = "6") Then
        cmdReTranmit.Visible = True
    Else
        cmdReTranmit.Visible = False
    End If
End If
End Sub

Private Sub SetFormValue(mRequestID As String, mSampleID As String, mUserid As String)
Dim tempStr As String
tempStr = FormParam
tempStr = Replace(tempStr, "<REQUESTID>", mRequestID)
tempStr = Replace(tempStr, "<SAMPLEID>", mSampleID)
tempStr = Replace(tempStr, "<USERID>", mUserid)
FormValue = tempStr
End Sub
