VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmSearchResult 
   Appearance      =   0  'Flat
   BackColor       =   &H00404040&
   BorderStyle     =   0  'None
   Caption         =   "Search Result"
   ClientHeight    =   7890
   ClientLeft      =   4215
   ClientTop       =   3930
   ClientWidth     =   14190
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7890
   ScaleWidth      =   14190
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraPopupMenu 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Height          =   2505
      Left            =   9330
      TabIndex        =   20
      Top             =   300
      Visible         =   0   'False
      Width           =   2325
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   7
         Left            =   60
         Picture         =   "frmSearchResult.frx":0000
         Top             =   2190
         Width           =   240
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           Cancel Menu"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Index           =   7
         Left            =   30
         TabIndex        =   28
         Top             =   2160
         Width           =   2265
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   5
         Left            =   90
         Picture         =   "frmSearchResult.frx":0A02
         Stretch         =   -1  'True
         Top             =   1560
         Width           =   240
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           Edit Request"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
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
         TabIndex        =   27
         Top             =   1560
         Width           =   2265
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   6
         Left            =   90
         Picture         =   "frmSearchResult.frx":0E44
         Stretch         =   -1  'True
         Top             =   1890
         Width           =   240
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   4
         Left            =   60
         Picture         =   "frmSearchResult.frx":1286
         Top             =   1260
         Width           =   240
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   3
         Left            =   90
         Picture         =   "frmSearchResult.frx":1C88
         Top             =   960
         Width           =   240
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           Run / Rerun Test"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Index           =   6
         Left            =   30
         TabIndex        =   26
         Top             =   1860
         Width           =   2265
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Print Preview"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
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
         TabIndex        =   25
         Top             =   960
         Width           =   2265
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Print Result"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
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
         TabIndex        =   24
         Top             =   1260
         Width           =   2265
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   0
         Left            =   60
         Picture         =   "frmSearchResult.frx":2212
         Top             =   60
         Width           =   240
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   2
         Left            =   60
         Picture         =   "frmSearchResult.frx":2C14
         Stretch         =   -1  'True
         Top             =   660
         Width           =   240
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Print Label"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Index           =   2
         Left            =   30
         TabIndex        =   23
         Top             =   660
         Width           =   2265
      End
      Begin VB.Image imgIcons 
         Height          =   240
         Index           =   1
         Left            =   60
         Picture         =   "frmSearchResult.frx":3056
         Top             =   360
         Width           =   240
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Check - In"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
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
         TabIndex        =   22
         Top             =   360
         Width           =   2265
      End
      Begin VB.Label lblMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Open Request"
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
         Height          =   315
         Index           =   0
         Left            =   30
         TabIndex        =   21
         Top             =   60
         Width           =   2265
      End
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
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":346A
            Key             =   "newrequest"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":3864
            Key             =   "checkin"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":3C88
            Key             =   "ongoing"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":40AD
            Key             =   "ready"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":44B1
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":48B9
            Key             =   "new"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":4CB5
            Key             =   "printed"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":50D4
            Key             =   "saved"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":54E7
            Key             =   "unapprove"
         EndProperty
      EndProperty
   End
   Begin VB.Frame fraPopUp 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2595
      Left            =   6870
      TabIndex        =   8
      Top             =   300
      Visible         =   0   'False
      Width           =   2415
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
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
         TabIndex        =   0
         Top             =   30
         Width           =   1725
      End
      Begin VB.CommandButton cmdPreview 
         Caption         =   "Preview [F5]"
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
         Left            =   3300
         TabIndex        =   1
         Top             =   420
         Width           =   1725
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print [F6]"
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
         Left            =   3300
         TabIndex        =   2
         Top             =   810
         Width           =   1725
      End
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Cancel [Esc]"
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
         Left            =   3300
         TabIndex        =   4
         Top             =   1530
         Width           =   1725
      End
      Begin VB.Image Image8 
         Height          =   240
         Left            =   120
         Picture         =   "frmSearchResult.frx":58D9
         Stretch         =   -1  'True
         Top             =   390
         Width           =   270
      End
      Begin VB.Label lblMerge 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [F9] - Merge"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         Picture         =   "frmSearchResult.frx":5D1B
         Top             =   750
         Width           =   240
      End
      Begin VB.Label lblUpload 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "           [F8] - Upload"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         Picture         =   "frmSearchResult.frx":62A5
         Top             =   2190
         Width           =   240
      End
      Begin VB.Image Image5 
         Height          =   240
         Left            =   3330
         Picture         =   "frmSearchResult.frx":6CA7
         Top             =   2070
         Width           =   240
      End
      Begin VB.Image Image4 
         Height          =   240
         Left            =   150
         Picture         =   "frmSearchResult.frx":76A9
         Top             =   1800
         Width           =   240
      End
      Begin VB.Image Image3 
         Height          =   240
         Left            =   150
         Picture         =   "frmSearchResult.frx":80AB
         Top             =   1440
         Width           =   240
      End
      Begin VB.Image Image2 
         Height          =   240
         Left            =   120
         Picture         =   "frmSearchResult.frx":8AAD
         Top             =   60
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Left            =   180
         Picture         =   "frmSearchResult.frx":94AF
         Top             =   1110
         Width           =   240
      End
      Begin VB.Label lblArchive 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "          Archive / Delete"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         TabIndex        =   7
         Top             =   150
         Width           =   1350
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   2025
      Index           =   0
      Left            =   5250
      TabIndex        =   5
      Top             =   2850
      Visible         =   0   'False
      Width           =   2955
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   1785
      Left            =   1140
      TabIndex        =   18
      Top             =   60
      Width           =   4545
      _ExtentX        =   8017
      _ExtentY        =   3149
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   450
      BackColorFixed  =   10906411
      ForeColorFixed  =   16777215
      BackColorBkg    =   12632256
      GridColor       =   -2147483648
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).GridLinesBand=   2
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin MSComctlLib.ImageList imlImages 
      Left            =   1140
      Top             =   2640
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
            Picture         =   "frmSearchResult.frx":9A39
            Key             =   "saved"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":A44B
            Key             =   "printed"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSearchResult.frx":A9E5
            Key             =   "new"
         EndProperty
      EndProperty
   End
   Begin VB.Shape Shape7 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   4500
      Top             =   2130
      Width           =   375
   End
   Begin VB.Shape Shape6 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   4140
      Top             =   2130
      Width           =   375
   End
   Begin VB.Shape Shape5 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   3780
      Top             =   2130
      Width           =   375
   End
   Begin VB.Shape Shape4 
      FillColor       =   &H00FFFFFF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   3420
      Top             =   2130
      Width           =   375
   End
   Begin VB.Label lblStatus 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   90
      TabIndex        =   19
      Top             =   2310
      Width           =   765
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
      Width           =   375
   End
   Begin VB.Shape Shape3 
      FillColor       =   &H00C0E0FF&
      FillStyle       =   0  'Solid
      Height          =   315
      Left            =   3060
      Top             =   2130
      Width           =   375
   End
End
Attribute VB_Name = "frmSearchResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private cForms As New ClassForms
Private eConnection As New ADODB.Connection
Private mSortAsc As Boolean
Private yTrans As String

Private arrPatientName As String
Private arrResultDate As String
Private arrSequenceNum As String

Private arrSampleDetails As String
Private MyToolTip As cTooltip

Private Sub cmdCancel_Click()
    fraPopupMenu.Visible = False
    fraBody(0).Enabled = True
End Sub

Private Sub cmdDelete_Click()
Dim ctrStart As Integer
    ctrStart = IIf(msfgResult.Row > msfgResult.RowSel, msfgResult.RowSel, msfgResult.Row)
    fraPopupMenu.Visible = False
    fraBody(0).Enabled = True
    If msfgResult.Row = msfgResult.RowSel Then
        If MsgBox("Are you sure you want to delete this item?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
            DeleteResults
            setIcons2 msfgResult.TopRow
        Else
            msfgResult.SetFocus
        End If
    Else
        If MsgBox("Are you sure you want to delete these items?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
            DoEvents
            DeleteResults
            setIcons2 msfgResult.TopRow
        Else
            msfgResult.SetFocus
        End If
    End If
    If msfgResult.Rows <= ctrStart Then
        msfgResult.Row = msfgResult.Rows - 1
        If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
    Else
        msfgResult.Row = ctrStart
        If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
    End If
End Sub

Private Sub cmdOpen_Click()
    fraPopupMenu.Visible = False
    fraBody(0).Enabled = True
    msfgResult_DblClick
End Sub

Private Sub ShowPrintPreview(Optional ShowPrintButton As Boolean = True)
Dim ctrStart As Long
Dim ctrLast As Long
Dim rstDefaultReport As ADODB.Recordset
Dim tempReport As String
    ctrStart = msfgResult.Row
    ctrLast = msfgResult.RowSel
    fraPopupMenu.Visible = False
    fraBody(0).Enabled = True
    If Len(Trim(msfgResult.TextMatrix(msfgResult.Row, 4))) > 0 Then
'        msfgResult.RowSel = msfgResult.Row
        Set rstDefaultReport = myConnection.Execute("sp_GetDefaultReport '" & Trim(msfgResult.TextMatrix(msfgResult.Row, 4)) & "'")
        If rstDefaultReport.RecordCount > 0 Then
            rstDefaultReport.MoveFirst
            tempReport = rstDefaultReport.Fields("DefaultReport").Value & ""
        Else
            tempReport = ""
        End If
        Me.MousePointer = 11
        HostSA.showResultPrintPreview Trim(msfgResult.TextMatrix(msfgResult.Row, 4)), ShowPrintButton, tempReport
        Me.MousePointer = 0
        rstResult.Requery
        If rstResult.RecordCount = 0 Then
            frmSearchResult.Hide
        Else
'            Set msfgResult.DataSource = rstResult
'            lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
            msfgResult.SetFocus
            setIcons2 msfgResult.TopRow
            msfgResult.Row = ctrStart
            msfgResult.RowSel = ctrLast
            If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
'            msfgResult.RowSel = msfgResult.Row
            msfgResult.Redraw = False
            msfgResult.Redraw = True
        End If
    Else
        If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
            With msfgResult
                HostSA.showResultAutoPrint GetSetting("LMS", "Settings", "ProfileID", "1"), InstrumentID, .TextMatrix(.Row, 3), .TextMatrix(.Row, 6), .TextMatrix(.Row, 1)
            End With
        End If
    End If
End Sub

Private Sub cmdPreview_Click()
    ShowPrintPreview
End Sub

Private Sub cmdPrint_Click()
Dim ctrStart As Integer
Dim ctrLast As Integer
    ctrStart = msfgResult.Row
    ctrLast = msfgResult.RowSel
    fraPopupMenu.Visible = False
    fraBody(0).Enabled = True
    If MsgBox("Are you sure you want to Print the selected item(s)?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
        PrintResults
    End If
    msfgResult.Row = ctrStart
    msfgResult.RowSel = ctrLast
    If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
End Sub

Private Sub Form_Deactivate()
    fraPopupMenu.Visible = False
    fraBody(0).Enabled = True
End Sub

Private Sub Form_Load()
Me.MousePointer = 11
setFormColors Me
Shape2.FillColor = GetSetting("LMS", "FormColors", "SavedDocCol", Shape2.FillColor)
Shape3.FillColor = GetSetting("LMS", "FormColors", "PrintedDocCol", Shape3.FillColor)
Shape4.FillColor = GetSetting("LMS", "FormColors", "CheckedInCol", Shape4.BackColor)
Shape5.FillColor = GetSetting("LMS", "FormColors", "OnGoingCol", Shape5.BackColor)
Shape6.FillColor = GetSetting("LMS", "FormColors", "CancelledCol", Shape6.BackColor)
Shape7.FillColor = GetSetting("LMS", "FormColors", "ReadyCol", Shape7.BackColor)
On Error GoTo errFound
    OpenLocalConnection
    frmSearchResult.Top = 1
    If mdiMain.Height > 800 Then frmSearchResult.Height = mdiMain.ScaleHeight  'mdiMain.Height - 800
    If mdiMain.Width > 5100 Then frmSearchResult.Width = mdiMain.ScaleWidth - frmSearch.Width   'mdiMain.Width - 5100
    frmSearchResult.Left = frmSearch.Width  '4815 + 80
    Set msfgResult.DataSource = rstResult
    If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
    lblStatus.Caption = ""
    If Val(GetSetting("LMS", "Settings", "SearchCount", "0")) = msfgResult.Rows - 1 Then
        lblTitle.Caption = "Truncated Search Result - [Showing " & msfgResult.Rows - 1 & " Records" & "]"
    Else
        lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
    End If
    mSortAsc = True
    setIcons2 msfgResult.TopRow
    If rstResult.RecordCount > 0 Then
        msfgResult_SelChange
    End If
    Call WheelHook(Me.hwnd)
errFound:
    If Err.Number = 30022 Then
        Me.MousePointer = 0
        Unload Me
        Me.MousePointer = 0
    ElseIf Err.Number = 0 Then
    Else
        Me.MousePointer = 0
        MsgBox Err.Number & ": " & Err.Description, , App.ProductName
    End If
End Sub

Private Sub Form_Resize()
On Error Resume Next
    If Val(GetSetting("LMS", "SearchResult", "LargeIconSize", "0")) = 0 Then
        msfgResult.RowHeightMin = 330
    Else
        msfgResult.RowHeightMin = 600
    End If
    fraTitle.Width = Me.Width - 10
    fraBody(0).Width = Me.Width - 10
    fraBody(0).Height = Me.Height - 300 '(fraTitle.Height - 180)
    msfgResult.Width = fraBody(0).Width - 250
    msfgResult.Height = Me.Height - 1000
    lblStatus.Top = Me.Height - 750
    With msfgResult
        If UserRights = "4" Then
            .ColWidth(0) = .Width * 0.05 - (30 * 3)
            .ColWidth(1) = .Width * 0.15 - (15 * 3)
            .ColWidth(2) = .Width * 0.13 - (15 * 3)
            .ColWidth(3) = .Width * 0.35 - (50 * 3)
            .ColWidth(4) = .Width * 0.175 - (20 * 3)
            .ColWidth(10) = .Width * 0.15 - (20 * 3)
        Else
            .ColWidth(0) = .Width * 0.05 - (30 * 3)
            .ColWidth(1) = .Width * 0.15 - (15 * 3)
            .ColWidth(2) = .Width * 0.15 - (15 * 3)
            .ColWidth(3) = .Width * 0.45 - (50 * 3)
            .ColWidth(4) = .Width * 0.205 - (20 * 3)
            .ColWidth(10) = 0
        End If
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
        .ColWidth(11) = 0
        .ColWidth(12) = 0
        .ColWidth(13) = 0
        .ColWidth(14) = 0
        .ColWidth(15) = 0
        .TextMatrix(0, 1) = "Request Date"
        .TextMatrix(0, 2) = "Patient ID"
        .TextMatrix(0, 3) = "Patient Name"
        .TextMatrix(0, 4) = "Sample ID"
        .TextMatrix(0, 10) = "Section"
    End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    isResultVisible = False
    Call WheelUnHook(Me.hwnd)
'    eConnection.Close
End Sub

Private Sub Image1_Click()
lblPreview_Click
End Sub

Private Sub Image2_Click()
lblEdit_Click
End Sub

Private Sub Image3_Click()
lblPrint_Click
End Sub

Private Sub Image4_Click()
lblDelete_Click
End Sub

Private Sub Image5_Click()
lblArchive_Click
End Sub

Private Sub Image6_Click()
lblCancel_Click
End Sub

Private Sub Image7_Click()
lblUpload_Click
End Sub

Private Sub Image8_Click()
lblMerge_Click
End Sub


Private Sub lblArchive_Click()
'    fraPopUp.Visible = False
'    fraBody(0).Enabled = True
'    If msfgResult.Row = msfgResult.RowSel Then
'        If MsgBox("Are you sure you want to Archive this item?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
'            DeleteResults
'            setIcons msfgResult.Row
'        Else
'            msfgResult.SetFocus
'        End If
'    Else
'        If MsgBox("Are you sure you want to Archive these items?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
'            DeleteResults
'            setIcons msfgResult.Row
'        Else
'            msfgResult.SetFocus
'        End If
'    End If
End Sub

Private Sub lblArchive_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
HighlightOver lblArchive
End Sub

Private Sub lblCancel_Click()
fraPopupMenu.Visible = False
cmdCancel_Click
End Sub

Private Sub lblCancel_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
HighlightOver lblCancel
End Sub

Private Sub lblDelete_Click()
fraPopupMenu.Visible = False
cmdDelete_Click
End Sub

Private Sub lblDelete_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
HighlightOver lblDelete
End Sub

Private Sub lblEdit_Click()
fraPopupMenu.Visible = False
cmdOpen_Click
End Sub

Private Sub lblEdit_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    HighlightOver lblEdit
End Sub

Private Sub lblMenu_Click(Index As Integer)
Dim rstTemp As ADODB.Recordset
Dim arrValues() As String
Dim SampleDetails As String
Me.MousePointer = 11
Select Case Index
    Case 0
        fraPopupMenu.Visible = False
        cmdOpen_Click
    Case 1
        If lblMenu(1).ForeColor <> vbGrayText Then
            fraPopupMenu.Visible = False
            With msfgResult
                If Len(Trim(.TextMatrix(.Row, 4))) = 0 Then
                    HostRE.CheckInSample .TextMatrix(.Row, 6), .TextMatrix(.Row, 9), .TextMatrix(.Row, 8), UserID
                    'SaveRequestToSpooler
                    Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & .TextMatrix(.Row, 6) & "','" & .TextMatrix(.Row, 8) & "','" & .TextMatrix(.Row, 9) & "'")
                    If rstTemp.RecordCount > 0 Then
                        rstTemp.MoveFirst
                        SampleDetails = rstTemp.Fields("SampleDetails").Value & ""
                        If InStr(1, SampleDetails, "^") > 0 Then
                            arrValues = Split(SampleDetails, "^")
                            .TextMatrix(.Row, 5) = arrValues(1)
                            .TextMatrix(.Row, 4) = arrValues(3)
                            setIcons2 .Row
                            SendWSRequest "RFSSRC|" & WorkStationName & "|ALL|" & InstrumentID & "|" & Blowfish.EncryptString(SampleDetails, myKey, True)
                        End If
                    End If
                    SendWSRequest "NEWREQ|" & WorkStationName & "|ALL"
                    'SaveRequestToSpooler
'                    Set rstTemp = myConnection.Execute("sp_WSRequests '" & Trim(arrValues(0)) & "','" & WorkStationName & "'")
'                    If rstTemp.RecordCount > 0 Then
'                        rstTemp.MoveFirst
'                        Do While Not rstTemp.EOF
'                            SendWSRequest "NEWREQ|" & WorkStationName & "|" & rstTemp.Fields("WSNAME").Value & "|" & rstTemp.Fields("RVSAMPLEID").Value
'                            rstTemp.MoveNext
'                        Loop
'                    End If
                End If
            End With
        End If
    Case 2
        If lblMenu(2).ForeColor <> vbGrayText Then
            fraPopupMenu.Visible = False
            HostRE.PrintBarcode msfgResult.TextMatrix(msfgResult.Row, 4)
        End If
    Case 3
        If lblMenu(3).ForeColor <> vbGrayText Then
            cmdPreview_Click
        End If
    Case 4
        If lblMenu(4).ForeColor <> vbGrayText Then
            cmdPrint_Click
        End If
    Case 5
        fraPopupMenu.Visible = False
        setSelectedItems2
        arrValues = Split(arrSampleDetails, "^")
        HostRE.EditRequest arrValues(4), arrValues(0), getSectionID(SectionCode), arrValues(2), arrValues(3), UserID, getUserDisplayName
    Case 6
        fraPopupMenu.Visible = False
        cForms.showInstrumentRun msfgResult.TextMatrix(msfgResult.Row, 4), InstrumentID, WorkstationHostID, msfgResult.TextMatrix(msfgResult.Row, 8)
        'SaveRequestToSpooler
    Case 7
        fraPopupMenu.Visible = False
        cmdCancel_Click
End Select
Me.MousePointer = 0
End Sub

Private Function getSectionID(mSectionCode As String) As String
Dim rstTemp As ADODB.Recordset
If UserRights = "4" Then
    getSectionID = msfgResult.TextMatrix(msfgResult.Row, 9)
Else
    Set rstTemp = myConnection.Execute("Select SectionID from tbLabSection where sectioncode = '" & mSectionCode & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        getSectionID = rstTemp.Fields("SectionID").Value & ""
    Else
        getSectionID = ""
    End If
    Set rstTemp = Nothing
End If
End Function

Private Sub lblMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
Dim ctr
    Select Case Index
        Case 1
            If Trim(msfgResult.TextMatrix(msfgResult.Row, 5)) = "0" Or Trim(msfgResult.TextMatrix(msfgResult.Row, 5)) = "" Then
                HighlightOver lblMenu(Index)
            Else
                HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End If
           If msfgResult.RowSel <> msfgResult.Row Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
           If msfgResult.ToolTipText = "No Test Requested." Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
        Case 2
            Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
                Case "1", "2", "3", "4"
                    HighlightOver lblMenu(Index)
                Case "5", "6", "0", ""
                   HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult.RowSel <> msfgResult.Row Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
        Case 3
            Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
                Case "4", "5", "6"
                    HighlightOver lblMenu(Index)
                Case "", "0", "1", "2", "3"
                   HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult.RowSel <> msfgResult.Row Then HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
        Case 4
            Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
                Case "5"
                    HighlightOver lblMenu(Index)
                Case "", "0", "1", "2", "3", "4", "6"
                   HighlightOver lblMenu(Index), vbButtonFace, vbGrayText, True
            End Select
            If msfgResult.RowSel <> msfgResult.Row Then HighlightOver lblMenu(Index)
        Case Else
            HighlightOver lblMenu(Index)
    End Select
End Sub



Private Sub lblMerge_Click()
Dim mRow As Integer
With msfgResult
    If CanMerge Then
        If .Row > .RowSel Then mRow = .RowSel Else mRow = .Row
        fraPopupMenu.Visible = False
        If MsgBox("Are you sure you want to merge results?", vbYesNo + vbQuestion + vbDefaultButton2) = vbYes Then
            MergeResults GetResultID
            rstResult.Requery
            Set .DataSource = rstResult
            setIcons2 .TopRow
            .Row = mRow
            If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
        End If
    End If
End With
End Sub

Private Sub lblMerge_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CanMerge Then HighlightOver lblMerge Else HighlightOver lblMerge, vbButtonFace, vbGrayText
End Sub

Private Sub lblPreview_Click()
If lblPreview.BackColor <> vbButtonFace Then
    fraPopupMenu.Visible = False
    cmdPreview_Click
End If
End Sub

Private Sub lblPreview_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
If msfgResult.RowSel = msfgResult.Row Then HighlightOver lblPreview Else HighlightOver lblPreview, vbButtonFace, vbGrayText
End Sub

Private Sub lblPrint_Click()
fraPopupMenu.Visible = False
cmdPrint_Click
End Sub

Private Sub lblPrint_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
HighlightOver lblPrint
End Sub

Private Sub lblStatus_Click()
'Dim ctr, ctr1 As Integer
'Screen.MousePointer = 11
'For ctr = 1 To 100
'    myConnection.Execute "Insert into hr.labm_results (id,record_no,cs_no,exam_code,reslt_no,specimen_no) values (" & 1000 + ctr & "," & 1000 + ctr & "," & 1000 + ctr & "," & 1002 & "," & ctr & "," & 100 + ctr & ")"
''    For ctr1 = 1 To 13
''        If ctr1 >= 9 Then
''            myConnection.Execute "Insert into hr.labd_results (reslt_no, reslt_seq, reslt_code) values (" & ctr & "," & ctr1 & "," & ctr1 + 16 & ")"
''        Else
''            myConnection.Execute "Insert into hr.labd_results (reslt_no, reslt_seq, reslt_code) values (" & ctr & "," & ctr1 & "," & ctr1 + 13 & ")"
''        End If
''    Next ctr1
'Next ctr
'Screen.MousePointer = 0
End Sub

Private Sub lblTitle_Change()
    Me.Caption = lblTitle.Caption
End Sub

Private Sub lblUpload_Click()
Dim rstTemp As ADODB.Recordset
Dim tHeader As String
Dim tDetails As String
Dim tResultID As String
Dim ctr As Integer
If EnableDTP = 1 And msfgResult.RowSel = msfgResult.Row And Len(Trim(msfgResult.TextMatrix(msfgResult.Row, 5))) = 0 Then
    With msfgResult
    fraPopupMenu.Visible = False
    Set rstTemp = myConnection.Execute("Select * from tblabinstrumentresults where instrumentid = '" & InstrumentID & "' and PatientName = '" & .TextMatrix(.Row, 6) & "' and ResultDate = #" & .TextMatrix(.Row, 1) & "# and AccessionNumOrg = '" & .TextMatrix(.Row, 3) & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        If Len(Trim(rstTemp.Fields("PatientName").Value & "")) > 0 Then
            tHeader = "|" & rstTemp.Fields("AccessionNumOrg").Value & "|" & rstTemp.Fields("NewPatientName").Value & "|" & rstTemp.Fields("ResultDate").Value
        Else
            tHeader = "|" & rstTemp.Fields("AccessionNumOrg").Value & "|" & rstTemp.Fields("PatientName").Value & "|" & rstTemp.Fields("ResultDate").Value
        End If
        tResultID = rstTemp.Fields("ResultID").Value
    End If
    Set rstTemp = myConnection.Execute("Select * from tblabinstrumentrValues where resultID ='" & tResultID & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        tDetails = ""
        For ctr = 1 To rstTemp.RecordCount
            tDetails = tDetails & rstTemp("ExamName").Value & "|" & rstTemp("Result").Value & vbCrLf
            rstTemp.MoveNext
        Next ctr
    End If
    ObjDTP.UploadResults tHeader, tDetails
    Set rstTemp = Nothing
    End With
End If
End Sub

Private Sub lblUpload_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
If EnableDTP = 1 And msfgResult.RowSel = msfgResult.Row And Len(Trim(msfgResult.TextMatrix(msfgResult.Row, 5))) = 0 Then HighlightOver lblUpload Else HighlightOver lblUpload, vbButtonFace, vbGrayText
End Sub

Private Sub msfgResult_Click()
If msfgResult.MouseRow = 0 Then
    If mSortAsc = True Then mSortAsc = False Else mSortAsc = True
    Select Case msfgResult.MouseCol
        Case 0
             Set rstResult = myConnection.Execute(frmSearch.getSearchString(0, mSortAsc))
             Set msfgResult.DataSource = rstResult
        Case 1
             Set rstResult = myConnection.Execute(frmSearch.getSearchString(1, mSortAsc))
             Set msfgResult.DataSource = rstResult
        Case 2
             Set rstResult = myConnection.Execute(frmSearch.getSearchString(2, mSortAsc))
             Set msfgResult.DataSource = rstResult
        Case 3
             Set rstResult = myConnection.Execute(frmSearch.getSearchString(3, mSortAsc))
             Set msfgResult.DataSource = rstResult
        Case 4
             Set rstResult = myConnection.Execute(frmSearch.getSearchString(4, mSortAsc))
             Set msfgResult.DataSource = rstResult
    End Select
    msfgResult.Row = 1
    If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
    setIcons2 msfgResult.TopRow
    msfgResult.TextMatrix(0, 1) = "Request Date"
    msfgResult.TextMatrix(0, 2) = "Patient ID"
    msfgResult.TextMatrix(0, 3) = "Patient Name"
    msfgResult.TextMatrix(0, 4) = "Sample ID"
End If
End Sub

Private Sub setSelectedItems()
Dim ctr As Integer
Dim startRow As Integer
Dim lastRow As Integer
    arrPatientName = ""
    arrResultDate = ""
    arrSequenceNum = ""
    If msfgResult.RowSel <> msfgResult.Row Then
        If msfgResult.Row > msfgResult.RowSel Then
            startRow = msfgResult.RowSel
            lastRow = msfgResult.Row
        Else
            startRow = msfgResult.Row
            lastRow = msfgResult.RowSel
        End If
        For ctr = startRow To lastRow
            If ctr <> lastRow Then
                arrPatientName = arrPatientName & msfgResult.TextMatrix(ctr, 6) & "|"
                arrResultDate = arrResultDate & msfgResult.TextMatrix(ctr, 1) & "|"
                arrSequenceNum = arrSequenceNum & msfgResult.TextMatrix(ctr, 3) & "|"
            Else
                arrPatientName = arrPatientName & msfgResult.TextMatrix(ctr, 6)
                arrResultDate = arrResultDate & msfgResult.TextMatrix(ctr, 1)
                arrSequenceNum = arrSequenceNum & msfgResult.TextMatrix(ctr, 3)
            End If
        Next ctr
    Else
        arrPatientName = arrPatientName & msfgResult.TextMatrix(msfgResult.Row, 6)
        arrResultDate = arrResultDate & msfgResult.TextMatrix(msfgResult.Row, 1)
        arrSequenceNum = arrSequenceNum & msfgResult.TextMatrix(msfgResult.Row, 3)
    End If
End Sub

Private Sub setSelectedItems2()
Dim ctr As Integer
Dim startRow As Integer
Dim lastRow As Integer
    arrSampleDetails = ""
    If msfgResult.RowSel <> msfgResult.Row Then
        If msfgResult.Row > msfgResult.RowSel Then
            startRow = msfgResult.RowSel
            lastRow = msfgResult.Row
        Else
            startRow = msfgResult.Row
            lastRow = msfgResult.RowSel
        End If
        For ctr = startRow To lastRow
            If ctr <> lastRow Then
                If Len(Trim(msfgResult.TextMatrix(ctr, 6))) > 0 Then
                    arrSampleDetails = arrSampleDetails & msfgResult.TextMatrix(ctr, 6) & "^" & msfgResult.TextMatrix(ctr, 5) & "^" & msfgResult.TextMatrix(ctr, 8) & "^" & msfgResult.TextMatrix(ctr, 4) & "^" & msfgResult.TextMatrix(msfgResult.Row, 2) & "|"
                Else
                    arrSampleDetails = arrSampleDetails & msfgResult.TextMatrix(ctr, 6) & "^0^" & msfgResult.TextMatrix(ctr, 8) & "^" & msfgResult.TextMatrix(ctr, 4) & "^" & msfgResult.TextMatrix(msfgResult.Row, 2) & "|"
                End If
            Else
                If Len(Trim(msfgResult.TextMatrix(ctr, 6))) > 0 Then
                    arrSampleDetails = arrSampleDetails & msfgResult.TextMatrix(ctr, 6) & "^" & msfgResult.TextMatrix(ctr, 5) & "^" & msfgResult.TextMatrix(ctr, 8) & "^" & msfgResult.TextMatrix(ctr, 4) & "^" & msfgResult.TextMatrix(msfgResult.Row, 2)
                Else
                    arrSampleDetails = arrSampleDetails & msfgResult.TextMatrix(ctr, 6) & "^0^" & msfgResult.TextMatrix(ctr, 8) & "^" & msfgResult.TextMatrix(ctr, 4) & "^" & msfgResult.TextMatrix(msfgResult.Row, 2)
                End If
            End If
        Next ctr
    Else
        If Len(Trim(msfgResult.TextMatrix(msfgResult.Row, 6))) > 0 Then
            arrSampleDetails = arrSampleDetails & msfgResult.TextMatrix(msfgResult.Row, 6) & "^" & msfgResult.TextMatrix(msfgResult.Row, 5) & "^" & msfgResult.TextMatrix(msfgResult.Row, 8) & "^" & msfgResult.TextMatrix(msfgResult.Row, 4) & "^" & msfgResult.TextMatrix(msfgResult.Row, 2)
        Else
            arrSampleDetails = arrSampleDetails & msfgResult.TextMatrix(msfgResult.Row, 6) & "^0^" & msfgResult.TextMatrix(msfgResult.Row, 8) & "^" & msfgResult.TextMatrix(msfgResult.Row, 4) & "^" & msfgResult.TextMatrix(msfgResult.Row, 2)
        End If
    End If
End Sub

Private Sub msfgResult_DblClick()
Dim rstTemp As ADODB.Recordset
Dim ctrStart As Long
Dim ctrLast As Long
Dim ctr As Long
Dim tempStr As String
Dim myArray() As String
'MakeTransparent mdiMain.hWnd, 240
With msfgResult
.Redraw = False
If .MouseRow > 0 Then
    If DBServerType = "LOCAL DATABASE" Or DBServerType = "MSSQL SERVER" Then
        With msfgResult
            If .Row >= .RowSel Then
                ctrStart = .RowSel
                ctrLast = .Row
            Else
                ctrStart = .Row
                ctrLast = .RowSel
            End If
            setSelectedItems2
            If UserRights = "4" Then
                If .Row = .RowSel Then
                    myArray = Split(arrSampleDetails, "^")
                    If .ToolTipText = "No Test Requested." Then
                        HostRE.EditRequest myArray(4), myArray(0), getSectionID(SectionCode), myArray(2), myArray(3), UserID, getUserDisplayName
                    Else
                    
                        Select Case Trim(myArray(1))
                            Case "0"
                                HostRE.EditRequest myArray(4), myArray(0), getSectionID(SectionCode), myArray(2), myArray(3), UserID, getUserDisplayName
                            Case "1"
                                HostRE.EditRequest myArray(4), myArray(0), getSectionID(SectionCode), myArray(2), myArray(3), UserID, getUserDisplayName
                            Case "2"
                                HostRE.EditRequest myArray(4), myArray(0), getSectionID(SectionCode), myArray(2), myArray(3), UserID, getUserDisplayName
                            Case "3"
                                HostRE.EditRequest myArray(4), myArray(0), getSectionID(SectionCode), myArray(2), myArray(3), UserID, getUserDisplayName
                            Case "4"
                                MsgBox "Result not yet verified.", vbOKOnly + vbInformation, "Sample Status"
                            Case "5"
                                ShowPrintPreview False
                            Case "6"
                                MsgBox "Result has been unapproved.", vbOKOnly + vbInformation, "Sample Status"
                        End Select
                    End If
                End If
            Else
                If .ToolTipText = "No Test Requested." Then
                    MsgBox .ToolTipText, vbOKOnly + vbInformation, "Sample Status"
                Else
                    tempStr = HostSA.showResultEntry2(UserID, getUserDisplayName, UserRights, arrSampleDetails, mdiMain.Top + 1900, mdiMain.Left + 5100, Me.Height - 150, Me.Width - 150)
                    If isFormVisible("frmSearchResult") Then
                        UpdateSelectedItems tempStr
                        SendWSRequest "RFSSRC|" & WorkStationName & "|ALL|" & InstrumentID & "|" & Blowfish.EncryptString(tempStr, myKey, True)
                    End If
                End If
            End If
        End With
    ElseIf DBServerType = "MYSQL SERVER" Then
        With msfgResult
            If .Row >= .RowSel Then
                ctrStart = .RowSel
                ctrLast = .Row
            Else
                ctrStart = .Row
                ctrLast = .RowSel
            End If
            If .ToolTipText = "No Test Requested." Then
                MsgBox .ToolTipText, vbOKOnly + vbInformation, "Sample Status"
            Else
                setSelectedItems
                tempStr = HostSA.showResultEntry2(InstrumentID, arrPatientName, arrResultDate, arrSequenceNum, ctrStart, ctrLast, ctrStart)
                myArray = Split(tempStr, "|")
            End If
        End With
    Else
'        cForms.ShowResultViewer InstrumentID, .TextMatrix(.Row, 2), .TextMatrix(.Row, 1)
    End If
    If rstResult.State = 1 Then
        If rstResult.RecordCount = 0 Then
            frmSearchResult.Hide
        Else
            If Val(GetSetting("HostForms2_SA", "Settings", "UpdateSearchResult", "0")) = 1 Then
                rstResult.Requery
                Set .DataSource = rstResult
                .TextMatrix(0, 1) = "Request Date"
                .TextMatrix(0, 2) = "Patient ID"
                .TextMatrix(0, 3) = "Patient Name"
                .TextMatrix(0, 4) = "Sample ID"
            End If
            
            If Val(GetSetting("LMS", "Settings", "SearchCount", "0")) = msfgResult.Rows - 1 Then
                lblTitle.Caption = "Truncated Search Result - [Showing " & msfgResult.Rows - 1 & " Records" & "]"
            Else
                lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
            End If
                
            .SetFocus
            setIcons2 .TopRow
            .Row = ctrStart
            .RowSel = ctrLast
            If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
        End If
    End If
End If
If isFormVisible("frmSearchResult") Then .Redraw = True
End With
End Sub

Private Sub msfgResult_EnterCell()
    fraPopupMenu.Visible = False
    msfgResult.Redraw = False
    If msfgResult.Visible And msfgResult.Enabled Then msfgResult.SetFocus
    msfgResult.Redraw = True
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
Dim tempno As String
If KeyCode = vbKeyReturn Then
    msfgResult_DblClick
End If
If KeyCode = vbKeyDelete And Shift = 1 Then
'    If msfgResult.Row = msfgResult.RowSel Then
'        If MsgBox("Are you sure you want to delete this item?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
'            DeleteResults
'            setIcons2 msfgResult.TopRow
'        Else
'            msfgResult.SetFocus
'        End If
'    Else
'        If MsgBox("Are you sure you want to delete these items?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
'            DeleteResults
'            setIcons2 msfgResult.TopRow
'        Else
'            msfgResult.SetFocus
'        End If
'    End If
End If
'If KeyCode = vbKeyF1 Then
'    cForms.ShowResultViewer InstrumentID, msfgResult.TextMatrix(msfgResult.Row, 2), msfgResult.TextMatrix(msfgResult.Row, 1)
'End If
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
If KeyCode = vbKeyF6 Then
'    If MsgBox("Are you sure you want to Print the selected item(s)?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
        cmdPrint_Click
        'PrintResults
'    End If
End If
If KeyCode = vbKeyF2 Then
    MsgBox "Enter Starting Number for the Accession Number?", vbOKOnly + vbInformation, App.ProductName
    tempno = cForms.showInputBox("Batch Update - Accession Number", , , , 8, True)
    If IsNumeric(tempno) And Val(tempno) >= 0 And Len(tempno) > 0 Then
        UpdateAccNum tempno
    Else
        MsgBox "Invalid Accession Number!", vbInformation + vbOKOnly, App.ProductName
    End If
End If
If KeyCode = 8 Or KeyCode = vbKeyEscape Then
    Unload Me
End If
If KeyCode = vbKeyF5 Then
    If Len(Trim(msfgResult.TextMatrix(msfgResult.Row, 5))) > 0 Then
'        msfgResult.RowSel = msfgResult.Row
        Me.MousePointer = 11
        HostSA.showResultPrintPreview Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
        Me.MousePointer = 0
        rstResult.Requery
        If rstResult.RecordCount = 0 Then
            frmSearchResult.Hide
        Else
            Set msfgResult.DataSource = rstResult
            
            If Val(GetSetting("LMS", "Settings", "SearchCount", "0")) = msfgResult.Rows - 1 Then
                lblTitle.Caption = "Truncated Search Result - [Showing " & msfgResult.Rows - 1 & " Records" & "]"
            Else
                lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
            End If
            
            msfgResult.SetFocus
            setIcons2 msfgResult.TopRow
            msfgResult.RowSel = msfgResult.Row
            msfgResult.Redraw = False
            msfgResult.Redraw = True
        End If
    End If
End If
If KeyCode = vbKeyEscape Then
    isResultVisible = False
    Unload frmSearchResult
End If
If KeyCode = vbKeyA And Shift = 1 Then
    msfgResult.Row = 1
    msfgResult.RowSel = msfgResult.Rows - 1
'    msfgResult.Col = 1
    If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
End If
If KeyCode = vbKeyF8 Then
    lblUpload_Click
End If
If KeyCode = vbKeyF9 Then
    lblMerge_Click
End If
End Sub

Private Sub UpdateAccNum(myStartNum As String)
Dim ctr As Long
Dim temprow As Long
Dim tempnum As Long
Dim tempCount As Long
tempnum = Val(myStartNum)
tempCount = 0
Screen.MousePointer = 11
With msfgResult
    temprow = .Row
    If .Row <= .RowSel Then
        For ctr = .Row To .RowSel
            lblStatus.Caption = "Updating Record: " & .TextMatrix(ctr, 2)
            If DBServerType = "MSSQL SERVER" Then
                myConnection.Execute "Update tbLabInstrumentResults set Accessionnum = '" & tempnum + tempCount & "' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and convert(varchar(16),resultdate,120) = '" & Format(.TextMatrix(ctr, 1), "yyyy-mm-dd HH:mm") & "'"
            ElseIf DBServerType = "ORACLE" Then
                myConnection.Execute Replace("Update <schema>tbLabInstrumentResults set Accessionnum = '" & tempnum + tempCount & "' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'", "<schema>", DBSchema)
            Else
                If myStartNum = 0 Then
                    myConnection.Execute "Update tbLabInstrumentResults set Accessionnum = '' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and format(resultdate,""yyyy-mm-dd HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "yyyy-mm-dd HH:mm") & "'"
                Else
                    myConnection.Execute "Update tbLabInstrumentResults set Accessionnum = '" & tempnum + tempCount & "' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and format(resultdate,""yyyy-mm-dd HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "yyyy-mm-dd HH:mm") & "'"
                End If
            End If
            tempCount = tempCount + 1
        Next ctr
    Else
        For ctr = .RowSel To .Row
            lblStatus.Caption = "Updating Record: " & .TextMatrix(ctr, 2)
            If DBServerType = "MSSQL SERVER" Then
                myConnection.Execute "Update tbLabInstrumentResults set Accessionnum = '" & tempnum + tempCount & "' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and convert(varchar(16),resultdate,120) = '" & Format(.TextMatrix(ctr, 1), "yyyy-mm-dd HH:mm") & "'"
            ElseIf DBServerType = "ORACLE" Then
                myConnection.Execute Replace("Update <schema>tbLabInstrumentResults set Accessionnum = '" & tempnum + tempCount & "' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'", "<schema>", DBSchema)
            Else
                If myStartNum = 0 Then
                    myConnection.Execute "Update tbLabInstrumentResults set Accessionnum = '' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and format(resultdate,""yyyy-mm-dd HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "yyyy-mm-dd HH:mm") & "'"
                Else
                    myConnection.Execute "Update tbLabInstrumentResults set Accessionnum = '" & tempnum + tempCount & "' where Instrumentid = '" & InstrumentID & "' and Patientname = '" & .TextMatrix(ctr, 2) & "' and format(resultdate,""yyyy-mm-dd HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "yyyy-mm-dd HH:mm") & "'"
                End If
            End If
            tempCount = tempCount + 1
        Next ctr
    End If
lblStatus.Caption = ""
rstResult.Requery
If rstResult.RecordCount = 0 Then
    frmSearchResult.Hide
Else
    Set msfgResult.DataSource = rstResult
    If temprow > .Rows - 1 Then .Row = .Rows - 1 Else .Row = temprow
    If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
    lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
    msfgResult.SetFocus
End If
End With
Screen.MousePointer = 0
End Sub

Private Sub DeleteResults()
Dim ctr As Integer
Dim temprow As Integer
Screen.MousePointer = 11
myConnection.BeginTrans
With msfgResult
    temprow = .Row
    If .Row <= .RowSel Then
        For ctr = .Row To .RowSel
            If Len(Trim(.TextMatrix(ctr, 5) & "")) > 0 Then
                myConnection.Execute "Delete from tblabinstrumentRValues where resultid = (select distinct top 1 resultid from tblabinstrumentResults where refnum = '" & .TextMatrix(ctr, 5) & "')"
                myConnection.Execute "Delete from tbPatientValues where refnum = '" & .TextMatrix(ctr, 5) & "'"
                myConnection.Execute "Delete from tbPatientMaster where refnum = '" & .TextMatrix(ctr, 5) & "'"
                myConnection.Execute "Delete from tbLabInstrumentResults where refnum = '" & .TextMatrix(ctr, 5) & "'"
            Else
                lblStatus.Caption = "Deleting Record: " & .TextMatrix(ctr, 2)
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
            lblStatus.Caption = "Deleting Record: " & .TextMatrix(ctr, 2)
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
lblStatus.Caption = ""
rstResult.Requery
If rstResult.RecordCount = 0 Then
    frmSearchResult.Hide
Else
    Set msfgResult.DataSource = rstResult
    If temprow > .Rows - 1 Then .Row = .Rows - 1 Else .Row = temprow
    If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
    lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
    msfgResult.SetFocus
End If
End With
myConnection.CommitTrans
Screen.MousePointer = 0
End Sub

Private Sub ArchiveResults()
Dim ctr As Integer
Dim temprow As Integer
Screen.MousePointer = 11
With msfgResult
    temprow = .Row
    If .Row <= .RowSel Then
        For ctr = .Row To .RowSel
            If Len(Trim(.TextMatrix(ctr, 5) & "")) > 0 Then
                If MsgBox("Result of Patient: " & .TextMatrix(ctr, 2) & " has already been saved." & vbCrLf & _
                    "Are you sure you want to delete this record?", vbQuestion + vbYesNo + vbDefaultButton2, App.ProductName) = vbYes Then
                    myConnection.Execute "Delete from tbLabInstrumentResults where refnum = '" & .TextMatrix(ctr, 5) & "'"
                End If
            Else
                lblStatus.Caption = "Deleting Record: " & .TextMatrix(ctr, 2)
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
                        myConnection.Execute "Delete from tblabinstrumentresults where PatientName = '" & Replace(.TextMatrix(ctr, 2), "'", "''") & "' and Accessionnum = '" & Replace(.TextMatrix(ctr, 3), "'", "''") & "' and format(ResultDate,""mm/dd/yyyy HH:mm"") = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "'"
                    End If
                End If
            End If
        Next ctr
    Else
        For ctr = .RowSel To .Row
            lblStatus.Caption = "Deleting Record: " & .TextMatrix(ctr, 2)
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
lblStatus.Caption = ""
rstResult.Requery
If rstResult.RecordCount = 0 Then
    frmSearchResult.Hide
Else
    Set msfgResult.DataSource = rstResult
    If temprow > .Rows - 1 Then .Row = .Rows - 1 Else .Row = temprow
    If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
    lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
    msfgResult.SetFocus
End If
End With
Screen.MousePointer = 0
End Sub

Private Sub msfgResult_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
If Button = vbKeyRButton Then
    msfgResult.Redraw = False
    fraPopupMenu.Visible = False
    If msfgResult.Row = msfgResult.RowSel Then
        msfgResult.Row = msfgResult.MouseRow
        If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
    End If
    msfgResult_Click
    msfgResult_SelChange
    msfgResult.Redraw = True
End If
End Sub

Private Sub msfgResult_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'Dim C, R As Long
'Dim H1, H2, W1, W2 As Long
'On Error Resume Next
'For R = 0 To msfgResult.Rows - 1
'    H1 = msfgResult.RowPos(R)
'    H2 = msfgResult.RowHeight(R)
'    If y >= H1 And y <= (H1 + H2) Then
'        Exit For
'    End If
'Next R
''For C = 0 To msfgResult.Cols - 1
''    W1 = msfgResult.ColPos(C)
''    W2 = msfgResult.ColWidth(C)
''    If x >= W1 And x <= (W1 + W2) Then
''        MyColName = " Col = " & C
''        Exit For
''    End If
''Next C
'msfgResult.Row = R
'msfgResult_EnterCell
''msfgResult.Col = 1
''msfgResult.ColSel = msfgResult.Cols - 1
End Sub

Private Sub msfgResult_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
msfgResult.Redraw = False
If Button = vbKeyRButton And UserRights <> "4" Then
    setPopup
    If x + 100 + fraPopupMenu.Width > msfgResult.Width Then
        fraPopupMenu.Left = x + 100 - fraPopupMenu.Width
    Else
        fraPopupMenu.Left = x + 100
    End If
    If y + 100 + fraPopupMenu.Height > msfgResult.Height Then
        fraPopupMenu.Top = y + 100 - fraPopupMenu.Height
    Else
        fraPopupMenu.Top = y + 100
    End If
    fraPopupMenu.Visible = True
ElseIf Button = vbKeyRButton And UserRights = "4" Then
    setPopup
    If x + 100 + fraPopupMenu.Width > msfgResult.Width Then
        fraPopupMenu.Left = x + 100 - fraPopupMenu.Width
    Else
        fraPopupMenu.Left = x + 100
    End If
    If y + 100 + fraPopupMenu.Height > msfgResult.Height Then
        fraPopupMenu.Top = y + 100 - fraPopupMenu.Height
    Else
        fraPopupMenu.Top = y + 100
    End If
    fraPopupMenu.Visible = True
Else
    fraPopupMenu.Visible = False
End If
'msfgResult.Row = msfgResult.MouseRow
If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
msfgResult.Redraw = True
End Sub

Private Sub msfgResult_Scroll()
Dim temprow As Long
fraPopupMenu.Visible = False
    temprow = msfgResult.Row
    setIcons2 msfgResult.TopRow
    msfgResult.Row = temprow
    If UserRights = "4" Then msfgResult.ColSel = 10 Else msfgResult.ColSel = 4
End Sub

Private Sub msfgResult_SelChange()
Dim ctr As Integer
Dim rstTemp As ADODB.Recordset
Dim rstTemp2 As ADODB.Recordset
Dim mSection As String
Dim tempStr As String
Dim tempStr2 As String
    tempStr = ""
    tempStr2 = ""
    mSection = ""
    fraPopupMenu.Visible = False
    If msfgResult.Visible Then msfgResult.SetFocus
    If msfgResult.Row < msfgResult.RowSel Then
        lblStatus.Caption = (msfgResult.RowSel - msfgResult.Row) + 1 & " Records selected."
        For ctr = msfgResult.Row To msfgResult.RowSel
            tempStr = tempStr & Trim(msfgResult.TextMatrix(ctr, 4)) & " - " & Trim(msfgResult.TextMatrix(ctr, 3)) & vbCrLf
            If ctr > 25 Then
                tempStr = tempStr & "..."
                Exit For
            End If
        Next ctr
        GenerateToolTip String(30, "-") & vbCrLf & tempStr, (msfgResult.RowSel - msfgResult.Row) + 1 & " Records selected."
    ElseIf msfgResult.Row > msfgResult.RowSel Then
        lblStatus.Caption = (msfgResult.Row - msfgResult.RowSel) + 1 & " Records selected."
        For ctr = msfgResult.RowSel To msfgResult.Row
            tempStr = tempStr & Trim(msfgResult.TextMatrix(ctr, 4)) & " - " & Trim(msfgResult.TextMatrix(ctr, 3)) & vbCrLf
            If Len(tempStr) > 500 Then
                tempStr = tempStr & "..."
                Exit For
            End If
        Next ctr
        GenerateToolTip String(30, "-") & vbCrLf & tempStr, (msfgResult.Row - msfgResult.RowSel) + 1 & " Records selected."
    Else
        lblStatus.Caption = "1 Record selected. "
        Set rstTemp = myConnection.Execute("sp_DisplayRequestExam '" & msfgResult.TextMatrix(msfgResult.Row, 6) & "','" & msfgResult.TextMatrix(msfgResult.Row, 9) & "','" & msfgResult.TextMatrix(msfgResult.Row, 8) & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            ctr = 1
            Do While Not rstTemp.EOF
                tempStr = tempStr & rstTemp.Fields("TestName").Value & ", "
                tempStr2 = tempStr2 & "  " & ctr & ". " & rstTemp.Fields("TestName").Value & vbCrLf
                ctr = ctr + 1
                rstTemp.MoveNext
            Loop
            Set rstTemp2 = myConnection.Execute("sp_DisplayRequestExam_Others '" & msfgResult.TextMatrix(msfgResult.Row, 6) & "','" & msfgResult.TextMatrix(msfgResult.Row, 9) & "','" & msfgResult.TextMatrix(msfgResult.Row, 8) & "'")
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
            If Len(Trim(msfgResult.TextMatrix(msfgResult.Row, 4))) > 0 Then
                GenerateToolTip String(50, "_") & vbCrLf & tempStr2, Trim(msfgResult.TextMatrix(msfgResult.Row, 3)) & " - " & Trim(msfgResult.TextMatrix(msfgResult.Row, 4))
            Else
                GenerateToolTip String(50, "_") & vbCrLf & tempStr2, Trim(msfgResult.TextMatrix(msfgResult.Row, 3)) & " - " & "NOT YET CHECKED-IN"
            End If
            lblStatus.Caption = Trim(msfgResult.TextMatrix(msfgResult.Row, 3)) & ":  " & tempStr
        Else
            GenerateToolTip String(50, "_") & vbCrLf & "NO TEST REQUEST...", Trim(msfgResult.TextMatrix(msfgResult.Row, 3))
'            msfgResult.ToolTipText = "No Test Requested."
            lblStatus.Caption = Trim(msfgResult.TextMatrix(msfgResult.Row, 3)) & ": No Test Requested... "
        End If
    
    End If
End Sub

Private Sub TransferResults()
Dim temps As String
Dim ctr As Integer
Dim temprow As Integer
Dim rstDump As ADODB.Recordset
Dim rstCount As ADODB.Recordset
Dim rstExams As ADODB.Recordset
Dim rstSearch As ADODB.Recordset
Screen.MousePointer = 11
Set rstExams = eConnection.Execute("qrySelectActiveExam")
With msfgResult
    temprow = .Row
    rstExams.MoveFirst
    If rstExams.RecordCount > 0 Then
        If .Row <= .RowSel Then
            For ctr = .Row To .RowSel
                lblStatus.Caption = "Transfering Record: " & .TextMatrix(ctr, 2)
                If DBServerType = "MSSQL SERVER" Then
                    If Len(Trim(.TextMatrix(ctr, 3))) > 0 Then
                        Do While Not rstExams.EOF
                            Set rstCount = myConnection.Execute("select reslt_no from labm_results where specimen_no = " & .TextMatrix(ctr, 3) & " and convert(varchar(10),reslt_date,101) = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'")
                            MsgBox rstCount.RecordCount
                            rstExams.MoveNext
                        Loop
                    End If
                ElseIf DBServerType = "ORACLE" Then
                    If Len(Trim(.TextMatrix(ctr, 3))) > 0 Then
                        Do While Not rstExams.EOF
                            Set rstCount = myConnection.Execute(Replace("select reslt_no from <schema>labm_results where specimen_no = " & .TextMatrix(ctr, 3) & " and to_char(date_received,'mm/dd/yyyy') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'", "<schema>", DBSchema))
                            If rstCount.RecordCount = 1 Then
                                temps = "Select * from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "' and EXAMNAME = '" & rstExams.Fields("InstExamName").Value & "'"
                                Set rstDump = myConnection.Execute(Replace(temps, "<schema>", DBSchema))
                                
                                Set rstSearch = myConnection.Execute(Replace("Select * from <schema>LABM_RESULTS where EXAM_CODE = '" & rstExams.Fields("HisExamCode").Value & "' and SPECIMEN_NO = '" & .TextMatrix(ctr, 3) & "' and TO_CHAR(DATE_RECEIVED,'MM/DD/YYYY') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'", "<schema>", DBSchema))
                                If rstDump.RecordCount = 1 And rstSearch.RecordCount = 1 Then
                                    temps = "Update <schema>LABD_RESULTS set RESLT_VALUE = " & rstDump.Fields("RESULT").Value & " where RESLT_NO = " & rstSearch.Fields("RESLT_NO").Value & " and RESLT_CODE = " & rstExams.Fields("HisResultCode").Value & " and RESLT_VALUE is null"
                                    myConnection.Execute Replace(temps, "<schema>", DBSchema)
                                    
                                    temps = "Delete from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "' and EXAMNAME = '" & rstExams.Fields("InstExamName").Value & "'"
                                    myConnection.Execute Replace(temps, "<schema>", DBSchema)
                                End If
                            End If
                            rstExams.MoveNext
                        Loop
                        rstExams.MoveFirst
                    Else
                        MsgBox "Unable to transfer result. Click ok to continue", vbOKOnly + vbInformation, App.ProductName
                    End If
                Else
                    MsgBox "Unable to transfer result. Please check database settings. Click ok to continue", vbOKOnly + vbInformation, App.ProductName
                End If
            Next ctr
        Else
            For ctr = .RowSel To .Row
                lblStatus.Caption = "Transfering Record: " & .TextMatrix(ctr, 2)
                If DBServerType = "MSSQL SERVER" Then
    '                myConnection.Execute "Delete tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and convert(varchar(10),ResultDate,101) = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'"
                ElseIf DBServerType = "ORACLE" Then
                    If Len(Trim(.TextMatrix(ctr, 3))) > 0 Then
                        Do While Not rstExams.EOF
                            Set rstCount = myConnection.Execute(Replace("select reslt_no from <schema>labm_results where specimen_no = " & .TextMatrix(ctr, 3) & " and to_char(date_received,'mm/dd/yyyy') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'", "<schema>", DBSchema))
                            If rstCount.RecordCount = 1 Then
                                temps = "Select * from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "' and EXAMNAME = '" & rstExams.Fields("InstExamName").Value & "'"
                                Set rstDump = myConnection.Execute(Replace(temps, "<schema>", DBSchema))
                                
                                Set rstSearch = myConnection.Execute(Replace("Select * from <schema>LABM_RESULTS where EXAM_CODE = '" & rstExams.Fields("HisExamCode").Value & "' and SPECIMEN_NO = '" & .TextMatrix(ctr, 3) & "' and TO_CHAR(DATE_RECEIVED,'MM/DD/YYYY') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy") & "'", "<schema>", DBSchema))
                                If rstDump.RecordCount = 1 And rstSearch.RecordCount = 1 Then
                                    temps = "Update <schema>LABD_RESULTS set RESLT_VALUE = " & rstDump.Fields("RESULT").Value & " where RESLT_NO = " & rstSearch.Fields("RESLT_NO").Value & " and RESLT_CODE = " & rstExams.Fields("HisResultCode").Value & " and RESLT_VALUE is null"
                                    myConnection.Execute Replace(temps, "<schema>", DBSchema)
                                    
                                    temps = "Delete from <schema>tblabinstrumentresults where PatientName = '" & .TextMatrix(ctr, 2) & "' and Accessionnum = '" & .TextMatrix(ctr, 3) & "' and to_char(ResultDate,'MM/DD/YYYY HH24:MI') = '" & Format(.TextMatrix(ctr, 1), "mm/dd/yyyy HH:mm") & "' and EXAMNAME = '" & rstExams.Fields("InstExamName").Value & "'"
                                    myConnection.Execute Replace(temps, "<schema>", DBSchema)
                                End If
                            End If
                            rstExams.MoveNext
                        Loop
                        rstExams.MoveFirst
                    Else
                        MsgBox "Unable to transfer result. Click ok to continue", vbOKOnly + vbInformation, App.ProductName
                    End If
                Else
                    MsgBox "Unable to transfer result. Please check database settings. Click ok to continue", vbOKOnly + vbInformation, App.ProductName
                End If
            Next ctr
        End If
    Else
        MsgBox "No Exam to Transfer. Click ok to continue", vbOKOnly + vbInformation, App.ProductName
    End If
lblStatus.Caption = ""
rstResult.Requery
If rstResult.RecordCount = 0 Then
    frmSearchResult.Hide
Else
    Set msfgResult.DataSource = rstResult
    If temprow > .Rows - 1 Then .Row = .Rows - 1 Else .Row = temprow
    If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
    lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
    msfgResult.SetFocus
End If
End With
Screen.MousePointer = 0
End Sub

Private Sub OpenLocalConnection()
    Set eConnection = myConnection
End Sub

Private Function getConStr() As String
Dim tempStr As String
Dim mUserName As String
Dim mDatabase As String
Dim mPassword  As String
    tempStr = GetSetting("LMS", "LOCAL", "UserName", "")
    If Len(Trim(tempStr)) > 0 Then
        mUserName = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mUserName = ""
    End If
    tempStr = GetSetting("LMS", "LOCAL", "DATABASEPASSWORD", "")
    If Len(Trim(tempStr)) > 0 Then
        mPassword = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mPassword = ""
    End If
    tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
    If Len(Trim(tempStr)) > 0 Then
        mDatabase = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mDatabase = ""
    End If
    getConStr = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & mDatabase & ";User Id=" & mUserName & ";Password=;" & "Jet OLEDB:Database Password=" & mPassword & ";"
End Function

Public Property Let wTrans(ByVal vNewValue As String)
    yTrans = vNewValue
End Property

Private Function findRecorsetData(rstTemp As ADODB.Recordset, findString As String) As String
With rstTemp
    .MoveFirst
    .Find "[sequence #] = '" & findString & "'"
    If Not .EOF Then
        findRecorsetData = .Fields(1).Value
    Else
        findRecorsetData = ""
    End If
End With
End Function

Private Sub setIcons2(CurrentRow As Long, Optional setRow As Boolean = True)
Dim ctr As Long
Dim cRow As Long
Dim cCol As Long
Dim cSel As Integer
With msfgResult
cRow = .Row
cSel = .RowSel
cCol = .Col
.Redraw = False
For ctr = CurrentRow To .Rows - 1
    .Row = ctr
    .Col = 0
    .CellBackColor = Shape1.FillColor
    .CellPictureAlignment = 3
    Select Case Trim(.TextMatrix(ctr, 5))
        Case "0", ""
            Set .CellPicture = imgImages2.Overlay("new", 6)
            .Col = 1
            .CellBackColor = Shape1.FillColor
            .Col = 2
            .CellBackColor = Shape1.FillColor
            .Col = 3
            .CellBackColor = Shape1.FillColor
            .Col = 4
            .CellBackColor = Shape1.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape1.FillColor
            End If
        Case "1"
            Set .CellPicture = imgImages2.Overlay("checkin", 2)
            .Col = 1
            .CellBackColor = Shape4.FillColor
            .Col = 2
            .CellBackColor = Shape4.FillColor
            .Col = 3
            .CellBackColor = Shape4.FillColor
            .Col = 4
            .CellBackColor = Shape4.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape4.FillColor
            End If
        Case "2"
            Set .CellPicture = imgImages2.Overlay("ongoing", 3)
            .Col = 1
            .CellBackColor = Shape5.FillColor
            .Col = 2
            .CellBackColor = Shape5.FillColor
            .Col = 3
            .CellBackColor = Shape5.FillColor
            .Col = 4
            .CellBackColor = Shape5.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape5.FillColor
            End If
        Case "3"
            Set .CellPicture = imgImages2.Overlay("ready", 4)
            .Col = 1
            .CellBackColor = Shape7.FillColor
            .Col = 2
            .CellBackColor = Shape7.FillColor
            .Col = 3
            .CellBackColor = Shape7.FillColor
            .Col = 4
            .CellBackColor = Shape7.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape7.FillColor
            End If
        Case "4"
            Set .CellPicture = imgImages2.Overlay("saved", 8)
            .Col = 1
            .CellBackColor = Shape2.FillColor
            .Col = 2
            .CellBackColor = Shape2.FillColor
            .Col = 3
            .CellBackColor = Shape2.FillColor
            .Col = 4
            .CellBackColor = Shape2.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape2.FillColor
            End If
        Case "5"
            Set .CellPicture = imgImages2.Overlay("printed", 7)
            .Col = 1
            .CellBackColor = Shape3.FillColor
            .Col = 2
            .CellBackColor = Shape3.FillColor
            .Col = 3
            .CellBackColor = Shape3.FillColor
            .Col = 4
            .CellBackColor = Shape3.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape3.FillColor
            End If
        Case "6"
            Set .CellPicture = imgImages2.Overlay("unapprove", 9)
            .Col = 1
            .CellBackColor = Shape6.FillColor
            .Col = 2
            .CellBackColor = Shape6.FillColor
            .Col = 3
            .CellBackColor = Shape6.FillColor
            .Col = 4
            .CellBackColor = Shape6.FillColor
            If UserRights = "4" Then
                .Col = 10
                .CellBackColor = Shape6.FillColor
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
If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
.Redraw = True
End With
End Sub

Private Sub setIcons(CurrentRow As Long)
Dim ctr As Long
With msfgResult
.Redraw = False
For ctr = CurrentRow To .Rows - 1
    .Row = ctr
    .Col = 0
    .CellBackColor = Shape1.FillColor
    .CellPictureAlignment = 3
    If Len(Trim(.TextMatrix(ctr, 5))) > 0 Then
'        If Format(.TextMatrix(ctr, 8), ">") = "TRUE" Then
'            If Right(.TextMatrix(ctr, 5), 1) = "N" Then
'                Set .CellPicture = imlImages.Overlay("new", 3)
'            Else
'                Set .CellPicture = imlImages.Overlay("printed", 2)
'            End If
'            .Col = 1
'            .CellBackColor = Shape3.FillColor
'            .Col = 2
'            .CellBackColor = Shape3.FillColor
'            .Col = 3
'            .CellBackColor = Shape3.FillColor
'        Else
            If Right(.TextMatrix(ctr, 5), 1) = "N" Then
                Set .CellPicture = imlImages.Overlay("new", 3)
            Else
                Set .CellPicture = imlImages.Overlay("saved", 1)
            End If
            .Col = 1
            .CellBackColor = Shape2.FillColor
            .Col = 2
            .CellBackColor = Shape2.FillColor
            .Col = 3
            .CellBackColor = Shape2.FillColor
'        End If
    Else
'        Set .CellPicture = imlImages.Overlay(1, 2)
    End If
    If Len(Trim(.TextMatrix(ctr, 7))) > 0 Then
        .TextMatrix(ctr, 2) = .TextMatrix(ctr, 7)
    End If
    If Not .RowIsVisible(ctr) Then Exit For
Next ctr
.Row = CurrentRow
.Col = 1
If UserRights = "4" Then .ColSel = 10 Else .ColSel = 4
.Redraw = True
End With
End Sub

Private Sub PrintResults(Optional directprint As Boolean = True)
Dim ctrStart As Integer
Dim ctrLast As Integer
Dim ctr As Integer
With msfgResult
.Enabled = False
If .MouseRow > 0 Then
    If DBServerType = "LOCAL DATABASE" Then
        With msfgResult
            If .Row >= .RowSel Then
                ctrStart = .RowSel
                ctrLast = .Row
            Else
                ctrStart = .Row
                ctrLast = .RowSel
            End If
            ctr = ctrStart
            Do While ctr >= ctrStart And ctr <= ctrLast
                If Len(Trim(.TextMatrix(ctr, 5))) > 0 Then
                    If directprint Then
                        HostSA.ResultPrint Trim(.TextMatrix(ctr, 5))
                        lblStatus.Caption = "Printing: " & .TextMatrix(ctr, 2)
                    Else
                        HostSA.showResultPrintPreview Trim(.TextMatrix(ctr, 5))
                        lblStatus.Caption = "Previewing: " & .TextMatrix(ctr, 2)
                    End If
                Else
                    If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
                        With msfgResult
                            HostSA.ResultAutoPrint GetSetting("LMS", "Settings", "ProfileID", "1"), InstrumentID, .TextMatrix(.Row, 3), .TextMatrix(.Row, 6), .TextMatrix(.Row, 1)
                        End With
                    End If
                End If
                ctr = ctr + 1
            Loop
        End With
    ElseIf DBServerType = "MSSQL SERVER" Then
        With msfgResult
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
                            HostSA.ResultPrint Trim(.TextMatrix(ctr, 4))
                            lblStatus.Caption = "Printing: " & Trim(.TextMatrix(ctr, 3))
                        End If
                    Else
                        HostSA.showResultPrintPreview Trim(.TextMatrix(ctr, 4))
                        lblStatus.Caption = "Previewing: " & .TextMatrix(ctr, 2)
                    End If
                Else
                    If Val(GetSetting("LMS", "Settings", "Autoprocess", "0")) = 1 Then
                        With msfgResult
                            HostSA.ResultAutoPrint GetSetting("LMS", "Settings", "ProfileID", "1"), InstrumentID, .TextMatrix(.Row, 3), .TextMatrix(.Row, 6), .TextMatrix(.Row, 1)
                        End With
                    End If
                End If
                ctr = ctr + 1
            Loop
        End With
    End If
    rstResult.Requery
    If rstResult.RecordCount = 0 Then
        frmSearchResult.Hide
    Else
        Set .DataSource = rstResult
        lblTitle.Caption = "Search Result - [" & msfgResult.Rows - 1 & " Record(s) Found" & "]"
        If .Enabled Then .SetFocus
        setIcons2 .TopRow ' ctrStart
        .RowSel = ctrLast
        .Redraw = False
        .Redraw = True
    End If
End If
.Enabled = True
End With
msfgResult_SelChange
End Sub

Private Sub MergeResults(myStr As String)
Dim ctr As Integer
Dim myResID As String
Dim arrResultID() As String
If InStr(1, myStr, "|") > 0 Then
    arrResultID = Split(myStr, "|")
    myResID = arrResultID(0)
    For ctr = 1 To UBound(arrResultID)
        If ctr > 1 Then
            myConnection.Execute "Update tbLabInstrumentRValues set ResultID = '" & myResID & "' where resultid = '" & arrResultID(ctr - 1) & "'"
            myConnection.Execute "Delete from tbLabInstrumentResults where resultid = '" & arrResultID(ctr - 1) & "'"
        End If
    Next ctr
End If
End Sub

Private Sub HighlightOver(ByRef obj As Object, Optional bgColor As Long = vbHighlight, _
    Optional ForeColor As Long = vbHighlightText, _
    Optional IsOn As Boolean = True)
    On Error GoTo ERR_HIGHLIGHT
    Dim ctl As Control
    With obj
        If IsOn Then
            If (.Name <> "lblTitle" And .Name <> "lblStatus") Then
                .BackColor = bgColor
                .ForeColor = ForeColor
            End If
            For Each ctl In Me
                With ctl
                    If (TypeOf ctl Is Label) Then
                        If .Caption <> obj.Caption Then
                            If (.Name <> "lblTitle" And .Name <> "lblStatus") Then
                                .BackColor = vbButtonFace
                                .ForeColor = vbNormal
                            End If
                        Else
                            If (.Name <> "lblTitle" And .Name <> "lblStatus") Then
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
                    If (.Name <> "lblTitle" And .Name <> "lblStatus") Then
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

Private Function GetResultID() As String
Dim ctr, RowStart, RowEnd As Integer
Dim tempStr As String
tempStr = ""
With msfgResult
    If .Row <> .RowSel Then
        If .Row > .RowSel Then
            RowStart = .RowSel
            RowEnd = .Row
        ElseIf .Row < .RowSel Then
            RowStart = .Row
            RowEnd = .RowSel
        Else
            GetResultID = "FAIL"
            Exit Function
        End If
    End If
    For ctr = RowStart To RowEnd
        tempStr = tempStr & .TextMatrix(ctr, 10) & "|"
    Next ctr
    GetResultID = tempStr
End With
End Function

Private Function CanMerge() As Boolean
Dim ctr, RowStart, RowEnd As Integer
Dim pName, pSequence As String
CanMerge = True
With msfgResult
    If .Row <> .RowSel Then
        If .Row > .RowSel Then
            RowStart = .RowSel
            RowEnd = .Row
        ElseIf .Row < .RowSel Then
            RowStart = .Row
            RowEnd = .RowSel
        Else
            CanMerge = False
            Exit Function
        End If
    Else
            CanMerge = False
            Exit Function
    End If
    pName = .TextMatrix(RowStart, 2)
    pSequence = .TextMatrix(RowStart, 3)
    For ctr = RowStart To RowEnd
        If ctr > RowStart Then
            If Trim(.TextMatrix(ctr, 2)) <> Trim(pName) Then
                CanMerge = False
                Exit Function
            End If
            If Trim(.TextMatrix(ctr, 3)) <> Trim(pSequence) Then
                CanMerge = False
                Exit Function
            End If
        End If
    Next ctr
End With
End Function

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
  Dim ctl As Control
  
  For Each ctl In Me.Controls
    If TypeOf ctl Is MSHFlexGrid Then
      If IsOver(ctl.hwnd, Xpos, Ypos) Then FlexGridScroll ctl, MouseKeys, Rotation, Xpos, Ypos
    End If
  Next ctl
End Sub

Private Sub UpdateSelectedItems(mySampleDetails As String)
Dim ctr As Long
Dim ctr2 As Integer
Dim startRow As Integer
Dim lastRow As Integer
Dim tStatus, tSampleid, tReqID, tSpecimen As String
Dim arrTemp() As String
Dim arrSamDet() As String
Dim dtlCount As Integer
Dim rstWS As ADODB.Recordset
    arrSampleDetails = ""
    If msfgResult.RowSel <> msfgResult.Row Then
        If msfgResult.Row > msfgResult.RowSel Then
            startRow = msfgResult.RowSel
            lastRow = msfgResult.Row
        Else
            startRow = msfgResult.Row
            lastRow = msfgResult.RowSel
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
                End If
                If msfgResult.TextMatrix(ctr, 6) = tReqID And msfgResult.TextMatrix(ctr, 8) = tSpecimen Then
                    msfgResult.TextMatrix(ctr, 5) = tStatus
                    msfgResult.TextMatrix(ctr, 4) = tSampleid
                End If
                ctr2 = ctr2 + 1
            Next ctr
            setIcons2 Val(startRow), False
        End If
    Else
        arrTemp = Split(mySampleDetails, "^")
        If UBound(arrTemp) > 0 Then
            tReqID = arrTemp(0)
            tStatus = arrTemp(1)
            tSpecimen = arrTemp(2)
            tSampleid = arrTemp(3)
        End If
        If msfgResult.TextMatrix(msfgResult.Row, 6) = tReqID And msfgResult.TextMatrix(msfgResult.Row, 8) = tSpecimen Then
            msfgResult.TextMatrix(msfgResult.Row, 5) = tStatus
            msfgResult.TextMatrix(msfgResult.Row, 4) = tSampleid
            setIcons2 msfgResult.Row
        End If
    End If
End Sub

Public Sub RefreshSearchResult(mySampleDetails As String)
Dim ctr As Long
Dim ctr2 As Integer
Dim startRow As Integer
Dim lastRow As Integer
Dim tStatus, tSampleid, tReqID, tSpecimen As String
Dim arrTemp() As String
Dim arrSamDet() As String
Dim dtlCount As Integer
Dim CurrentRow As Long
Dim tSampleDetails As String
    tSampleDetails = Blowfish.DecryptString(mySampleDetails, myKey, True)
    arrSampleDetails = ""
    If InStr(1, tSampleDetails, "|") > 0 Then
        arrSamDet = Split(tSampleDetails, "|")
    Else
        arrSamDet = Split(tSampleDetails, "|")
    End If
    With msfgResult
        For ctr = 1 To .Rows - 1
            For ctr2 = 0 To UBound(arrSamDet)
                arrTemp = Split(arrSamDet(ctr2), "^")
                If UBound(arrTemp) >= 3 Then
                    tReqID = arrTemp(0)
                    tStatus = arrTemp(1)
                    tSpecimen = arrTemp(2)
                    tSampleid = arrTemp(3)
                End If
                If msfgResult.TextMatrix(ctr, 6) = tReqID And msfgResult.TextMatrix(ctr, 8) = tSpecimen Then
                    msfgResult.TextMatrix(ctr, 5) = tStatus
                    msfgResult.TextMatrix(ctr, 4) = tSampleid
                End If
            Next ctr2
        Next ctr
        setIcons2 .TopRow, False
    End With
End Sub

Private Sub setPopup()
Dim ctr As Integer
Dim mTop As Integer
Dim tempStr As String
Dim tempBool As Boolean
mTop = 60
tempStr = getMenu
fraPopupMenu.Height = 2535
For ctr = 0 To Len(tempStr) - 1
    If Mid(tempStr, ctr + 1, 1) = "1" Then
        tempBool = True
    Else
        tempBool = False
    End If
    lblMenu(ctr).Visible = tempBool
    imgIcons(ctr).Visible = tempBool
    lblMenu(ctr).Top = mTop
    imgIcons(ctr).Top = mTop
    If tempBool = True Then
        mTop = mTop + 300
    Else
        fraPopupMenu.Height = fraPopupMenu.Height - 300
    End If
Next ctr
If UserRights = "4" Then
    lblMenu(0).Caption = String(10, " ") & "Open Request"
    imgIcons(5).Top = imgIcons(0).Top
    imgIcons(0).Visible = False
    imgIcons(5).Visible = True
    If msfgResult.RowSel <> msfgResult.Row Then imgIcons(5).Visible = False
Else
    lblMenu(0).Caption = String(10, " ") & "Edit Result(s)"
End If
End Sub

Private Function getMenu() As String
Dim tempStr As String
Dim mStatus As String
tempStr = ""
mStatus = "0"
'Menu Item 0
If UserRights = "4" Then
    Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
        Case "5"
            mStatus = "0"
        Case "", "0", "1", "2", "3", "4", "6"
           mStatus = "1"
    End Select
    If msfgResult.RowSel <> msfgResult.Row Then mStatus = "0"
Else
    mStatus = "1"
End If
tempStr = tempStr & mStatus
'Menu Item 1
If Trim(msfgResult.TextMatrix(msfgResult.Row, 5)) = "0" Or Trim(msfgResult.TextMatrix(msfgResult.Row, 5)) = "" Then
    mStatus = "1"
Else
    mStatus = "0"
End If
If msfgResult.RowSel <> msfgResult.Row Then mStatus = "0"
If msfgResult.ToolTipText = "No Test Requested." Then mStatus = "0"
tempStr = tempStr & mStatus
'Menu Item 2
Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
    Case "1", "2", "3", "4"
        mStatus = "1"
    Case "5", "6", "0", ""
       mStatus = "0"
End Select
If msfgResult.RowSel <> msfgResult.Row Then mStatus = "0"
tempStr = tempStr & mStatus
'Menu Item 3
Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
    Case "4", "5", "6"
        mStatus = "1"
    Case "", "0", "1", "2", "3"
       mStatus = "0"
End Select
If msfgResult.RowSel <> msfgResult.Row Then mStatus = 0
tempStr = tempStr & mStatus
'Menu Item 4
If UserRights = "4" Then
    mStatus = "0"
Else
    Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
        Case "5"
            mStatus = "1"
        Case "", "0", "1", "2", "3", "4", "6"
           mStatus = "0"
    End Select
    If msfgResult.RowSel <> msfgResult.Row Then mStatus = "1"
End If
tempStr = tempStr & mStatus
'Menu Item 5
If UserRights <> "4" Then
    Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
        Case "5"
            mStatus = "0"
        Case "", "0", "1", "2", "3", "4", "6"
           mStatus = "1"
    End Select
Else
    mStatus = "0"
End If
If msfgResult.RowSel <> msfgResult.Row Then mStatus = 0
tempStr = tempStr & mStatus
'Menu Item 6
If UserRights <> "4" Then
    Select Case Trim(msfgResult.TextMatrix(msfgResult.Row, 5))
        Case "5", "6"
            mStatus = "0"
        Case "1", "2", "3", "4"
           mStatus = "1"
    End Select
    If msfgResult.RowSel <> msfgResult.Row Then mStatus = "0"
Else
    mStatus = "0"
End If
tempStr = tempStr & mStatus
'Menu Item 7
tempStr = tempStr & "1"
getMenu = tempStr
End Function

Private Function GenerateToolTip(mText As String, Optional mName As String = "")
    On Error GoTo CreateError
    Set MyToolTip = New cTooltip

    With MyToolTip
        .HwndParentControl = msfgResult.hwnd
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


