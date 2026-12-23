VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmLabExam 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Exams"
   ClientHeight    =   9315
   ClientLeft      =   1815
   ClientTop       =   2085
   ClientWidth     =   12525
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9315
   ScaleWidth      =   12525
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H00C0C0C0&
      Height          =   9345
      Index           =   0
      Left            =   30
      TabIndex        =   34
      Top             =   -60
      Width           =   3765
      Begin VB.CommandButton cmdChangeInstrumentID 
         Caption         =   "..."
         Height          =   315
         Left            =   3270
         TabIndex        =   64
         Top             =   180
         Width           =   315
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
         Left            =   3300
         TabIndex        =   63
         Top             =   5610
         Width           =   315
      End
      Begin VB.ComboBox cboGroup 
         Height          =   330
         ItemData        =   "frmLabExam.frx":0000
         Left            =   1830
         List            =   "frmLabExam.frx":0002
         TabIndex        =   22
         Top             =   8100
         Width           =   1815
      End
      Begin VB.ComboBox cboHandler 
         Appearance      =   0  'Flat
         Height          =   330
         ItemData        =   "frmLabExam.frx":0004
         Left            =   1830
         List            =   "frmLabExam.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   2550
         Width           =   1755
      End
      Begin VB.TextBox txtLinkID 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   20
         TabIndex        =   21
         Top             =   7770
         Width           =   1815
      End
      Begin VB.ComboBox cboSupplementary 
         Appearance      =   0  'Flat
         Height          =   330
         ItemData        =   "frmLabExam.frx":0008
         Left            =   1830
         List            =   "frmLabExam.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   2190
         Width           =   1755
      End
      Begin VB.ComboBox cboMachineRun 
         Appearance      =   0  'Flat
         Height          =   330
         ItemData        =   "frmLabExam.frx":000C
         Left            =   1830
         List            =   "frmLabExam.frx":000E
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1830
         Width           =   1755
      End
      Begin VB.TextBox txtSIformat 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   8
         TabIndex        =   19
         Top             =   6630
         Width           =   1815
      End
      Begin VB.TextBox txtGblExam 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         TabIndex        =   12
         Top             =   4260
         Width           =   1785
      End
      Begin VB.TextBox txtPeriodRun 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         TabIndex        =   11
         Top             =   3930
         Width           =   1785
      End
      Begin VB.TextBox txtDefaultFormat 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         TabIndex        =   10
         Top             =   3600
         Width           =   1785
      End
      Begin VB.TextBox txtDefaultFactor 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         TabIndex        =   9
         Top             =   3270
         Width           =   1785
      End
      Begin VB.ComboBox cboMVfield 
         Enabled         =   0   'False
         Height          =   330
         ItemData        =   "frmLabExam.frx":0010
         Left            =   1830
         List            =   "frmLabExam.frx":001D
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   5610
         Width           =   1455
      End
      Begin VB.ComboBox cboResultType 
         Height          =   330
         ItemData        =   "frmLabExam.frx":002D
         Left            =   1830
         List            =   "frmLabExam.frx":0043
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   5250
         Width           =   1785
      End
      Begin RichTextLib.RichTextBox txtExamNotes 
         Height          =   795
         Left            =   1830
         TabIndex        =   20
         Top             =   6960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1402
         _Version        =   393217
         Enabled         =   -1  'True
         MaxLength       =   255
         Appearance      =   0
         TextRTF         =   $"frmLabExam.frx":005F
      End
      Begin VB.TextBox txtHiloFlags 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         TabIndex        =   14
         Top             =   4920
         Width           =   1785
      End
      Begin VB.TextBox txtFormula 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         TabIndex        =   13
         Top             =   4590
         Width           =   1785
      End
      Begin VB.TextBox txtDilution 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   8
         TabIndex        =   17
         Top             =   5970
         Width           =   1815
      End
      Begin VB.TextBox txtFactorOP 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   8
         TabIndex        =   18
         Top             =   6300
         Width           =   1815
      End
      Begin VB.ComboBox cboDiff 
         Height          =   330
         ItemData        =   "frmLabExam.frx":00E1
         Left            =   1830
         List            =   "frmLabExam.frx":00EB
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   2910
         Width           =   1755
      End
      Begin VB.TextBox txtUnit 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   8
         TabIndex        =   4
         Top             =   1500
         Width           =   1755
      End
      Begin VB.CommandButton cmdCancel 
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
         Left            =   630
         TabIndex        =   24
         Top             =   8880
         Visible         =   0   'False
         Width           =   1485
      End
      Begin VB.CommandButton cmdAddSave 
         Caption         =   "&Add"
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
         Left            =   2160
         TabIndex        =   25
         Top             =   8880
         Width           =   1485
      End
      Begin VB.TextBox txtInstrumentExamName 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   15
         TabIndex        =   2
         Top             =   840
         Width           =   1755
      End
      Begin VB.TextBox txtDisplayName 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         MaxLength       =   60
         TabIndex        =   3
         Top             =   1170
         Width           =   1755
      End
      Begin VB.TextBox txtRefNum 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1830
         Locked          =   -1  'True
         MaxLength       =   8
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   510
         Width           =   1755
      End
      Begin VB.TextBox txtInstrumentID 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   315
         Left            =   1830
         MaxLength       =   15
         TabIndex        =   0
         TabStop         =   0   'False
         Text            =   "HMX"
         Top             =   180
         Width           =   1425
      End
      Begin VB.ComboBox cboActive 
         Height          =   330
         ItemData        =   "frmLabExam.frx":00FC
         Left            =   1830
         List            =   "frmLabExam.frx":0106
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   8460
         Width           =   1815
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Exam Group:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   23
         Left            =   870
         TabIndex        =   62
         Top             =   8160
         Width           =   930
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Supplementary Handler:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   22
         Left            =   60
         TabIndex        =   61
         Top             =   2580
         Width           =   1725
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Host Link ID:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   21
         Left            =   930
         TabIndex        =   60
         Top             =   7800
         Width           =   885
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Result 2 Format:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   20
         Left            =   630
         TabIndex        =   57
         Top             =   6660
         Width           =   1170
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Global Exam Code:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   19
         Left            =   420
         TabIndex        =   56
         Top             =   4290
         Width           =   1350
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Period Run:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   18
         Left            =   930
         TabIndex        =   55
         Top             =   3960
         Width           =   825
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Default Format:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   17
         Left            =   660
         TabIndex        =   54
         Top             =   3630
         Width           =   1095
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Default Factor:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   16
         Left            =   690
         TabIndex        =   53
         Top             =   3330
         Width           =   1065
      End
      Begin VB.Label lblText 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "MV Field:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   15
         Left            =   150
         TabIndex        =   52
         Top             =   5670
         Width           =   1620
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Result Type:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   14
         Left            =   870
         TabIndex        =   51
         Top             =   5340
         Width           =   900
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Exam Notes:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   13
         Left            =   870
         TabIndex        =   50
         Top             =   7200
         Width           =   900
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Result Status Flags:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   12
         Left            =   330
         TabIndex        =   49
         Top             =   4980
         Width           =   1440
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Formula:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   11
         Left            =   1140
         TabIndex        =   48
         Top             =   4650
         Width           =   615
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Result 2 Factor:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   9
         Left            =   660
         TabIndex        =   47
         Top             =   6030
         Width           =   1140
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Result Operator:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   10
         Left            =   600
         TabIndex        =   46
         Top             =   6330
         Width           =   1185
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Diff Count:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   8
         Left            =   990
         TabIndex        =   45
         Top             =   2940
         Width           =   765
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Unit:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   1470
         TabIndex        =   42
         Top             =   1560
         Width           =   315
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Supplementary Result:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   6
         Left            =   150
         TabIndex        =   41
         Top             =   2250
         Width           =   1620
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Enable:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   7
         Left            =   1260
         TabIndex        =   40
         Top             =   8520
         Width           =   525
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument Run:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   5
         Left            =   630
         TabIndex        =   39
         Top             =   1890
         Width           =   1125
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Display Name:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   4
         Left            =   750
         TabIndex        =   38
         Top             =   1200
         Width           =   1020
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument Exam Name:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   90
         TabIndex        =   37
         Top             =   870
         Width           =   1680
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument Exam Code:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   120
         TabIndex        =   36
         Top             =   540
         Width           =   1650
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument ID:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   780
         TabIndex        =   35
         Top             =   210
         Width           =   975
      End
   End
   Begin VB.TextBox txtResultCode 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   12000
      MaxLength       =   20
      TabIndex        =   59
      Top             =   870
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.TextBox txtLISExamCode 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   12000
      MaxLength       =   20
      TabIndex        =   58
      Top             =   540
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.CommandButton cmdUp 
      Caption         =   "5"
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   14.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1200
      Left            =   12000
      Picture         =   "frmLabExam.frx":0117
      TabIndex        =   27
      Top             =   2850
      Width           =   435
   End
   Begin VB.CommandButton cmdDown 
      Caption         =   "6"
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   14.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1200
      Left            =   12000
      Picture         =   "frmLabExam.frx":0B19
      TabIndex        =   28
      Top             =   4110
      Width           =   435
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   12690
      TabIndex        =   32
      Top             =   1440
      Width           =   3015
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Laboratory Exam]"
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
         TabIndex        =   33
         Top             =   150
         Width           =   2850
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   9345
      Index           =   1
      Left            =   3810
      TabIndex        =   43
      Top             =   -60
      Width           =   8715
      Begin VB.CommandButton Command2 
         Caption         =   "Save Sort Order"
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
         Left            =   5160
         TabIndex        =   30
         Top             =   8610
         Width           =   1395
      End
      Begin VB.CommandButton cmdGenerateSort 
         Caption         =   "Generate Sort Order"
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
         Left            =   3390
         TabIndex        =   29
         Top             =   8610
         Visible         =   0   'False
         Width           =   1725
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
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
         Left            =   6630
         TabIndex        =   31
         Top             =   8610
         Width           =   1395
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   8325
         Left            =   90
         TabIndex        =   26
         Top             =   240
         Width           =   7995
         _ExtentX        =   14102
         _ExtentY        =   14684
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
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
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label lblStatus 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Double Click an Item to Edit."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   240
         TabIndex        =   44
         Top             =   8730
         Width           =   2280
      End
   End
End
Attribute VB_Name = "frmLabExam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstExams As ADODB.Recordset
Private AddMode As Boolean
Private mHISexamcode As String
Private mHISresultcode As String
Private mInstrumentID As String
Private mForms As New ClassForms
Private xSectionCode As String
Private mUserID As String
Private mFTValue As String

Private Sub cboActive_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub cboMachineRun_Change()
    cboMachineRun_Click
End Sub

Private Sub cboMachineRun_Click()
If cboMachineRun.text = "YES" Then
    txtLISExamCode.text = mHISexamcode
    txtResultCode.text = mHISresultcode
    txtFormula.enabled = False
Else
    txtLISExamCode.text = "0"
    txtResultCode.text = "0"
    txtFormula.enabled = True
End If
End Sub


Private Sub cboMVfield_Change()
    cboMVfield_Click
End Sub

Private Sub cboMVfield_Click()
If cboMVfield.text = "<LIST>" Then
    cboMVfield.enabled = True
    cboMVfield.Width = 1455
    cmdSettings.Visible = True
Else
    If cboResultType.text = "CF" Or cboResultType.text = "FT" Then
        cboMVfield.enabled = True
        cboMVfield.Width = 1455
        cmdSettings.Visible = True
    Else
        cboMVfield.enabled = True
        cboMVfield.Width = 1785
        cmdSettings.Visible = False
    End If
End If
End Sub

Private Sub cboResultType_Click()
        If cboResultType.ListIndex = 0 Then
            cboMVfield.enabled = False
            cboMVfield.Width = 1785
            cmdSettings.Visible = False
            cboResultType.ToolTipText = "Numeric Value Field"
        ElseIf cboResultType.ListIndex = 1 Then
            cboMVfield.enabled = False
            cboMVfield.Width = 1785
            cmdSettings.Visible = False
            cboResultType.ToolTipText = "String Value Field"
        ElseIf cboResultType.ListIndex = 2 Then
            cboMVfield.enabled = True
            cboMVfield.Width = 1785
            cmdSettings.Visible = False
            fillCboMVfield
            lblText(15).Caption = "MV Field:"
            cboResultType.ToolTipText = "Single Selection Field"
        ElseIf cboResultType.ListIndex = 3 Then
            cboMVfield.enabled = True
            cboMVfield.Width = 1455
            cmdSettings.Visible = True
            fillCboMVfield True, True
            lblText(15).Caption = "Template:"
            cboResultType.ToolTipText = "Free Text Field"
        ElseIf cboResultType.ListIndex = 4 Then
            cboMVfield.enabled = True
            cboMVfield.Width = 1455
            cmdSettings.Visible = True
            fillCboMVPlugin True
            lblText(15).Caption = " Plugins:"
            cboResultType.ToolTipText = "Custom Forms Field"
        ElseIf cboResultType.ListIndex = 5 Then
            cboMVfield.enabled = True
            cboMVfield.Width = 1785
            cmdSettings.Visible = False
            fillCboMVfield
            lblText(15).Caption = "CV Field:"
            cboResultType.ToolTipText = "Multiple Value Field"
        Else
            cboMVfield.enabled = False
            cboMVfield.Width = 1785
            cmdSettings.Visible = False
            cboMVfield.Clear
            lblText(15).Caption = "N/A:"
        End If
End Sub

Private Sub cboSupplementary_Change()
    cboSupplementary_Click
End Sub

Private Sub cboSupplementary_Click()
    If Val(cboSupplementary.text) > 0 Then
        cboHandler.enabled = True
    Else
        If cboHandler.ListCount > 0 Then cboHandler.ListIndex = 0
        cboHandler.enabled = False
    End If
End Sub

Private Sub cmdAddSave_Click()
Dim rstCheck As ADODB.Recordset
Dim rstSaveData As ADODB.Recordset

If AddMode Then
    If Len(txtResultCode.text) = 0 Or Len(txtInstrumentExamName.text) = 0 Or Len(txtLISExamCode.text) = 0 Then
        MsgBox "Unable to save data.", vbOKOnly + vbInformation, "Data Check"
        txtInstrumentExamName.SetFocus
    Else
        Set rstCheck = myConnection.Execute("qryCheckExam2 '" & txtInstrumentID.text & "','" & txtInstrumentExamName.text & "','" & txtLISExamCode.text & "','" & txtResultCode.text & "'")
        If Len(Trim(txtDilution.text)) = 0 Then txtDilution.text = 1
        If rstCheck.RecordCount = 0 Then
            Set rstSaveData = myConnection.Execute("qryInsertExam '" & txtInstrumentID.text & "','" & txtRefNum.text & _
                "','" & txtInstrumentExamName.text & "','" & txtLISExamCode.text & "','" & _
                Replace(txtDisplayName.text, "'", "''") & "'," & cboActive.text & ",'" & txtResultCode.text & "','" & _
                txtUnit.text & "'," & cboDiff.text & ",'" & txtDilution.text & "','" & txtFactorOP.text & "','" & _
                txtFormula.text & "','" & txtHiloFlags.text & "','" & txtExamNotes.text & "','" & cboResultType.text & _
                "','" & cboMVfield.text & "'," & Val(txtDefaultFactor.text) & ",'" & txtDefaultFormat.text & "','" & _
                txtPeriodRun.text & "'," & IIf(Len(Trim(txtGblExam.text)) > 0, "'" & txtGblExam.text & "'", "NULL") & _
                ",'" & txtSIformat.text & "','" & cboSupplementary.text & "','" & txtLinkID.text & "','" & Replace(cboGroup.text, "'", "''") & _
                "','" & GetSupplementaryHandler(cboHandler.text) & "','" & mUserID & "'")
            ClearValues
            txtInstrumentExamName.SetFocus
            msfgResult.Refresh
        Else
            If txtLISExamCode.text = "0" And txtResultCode.text = "0" Then
                Set rstSaveData = myConnection.Execute("qryInsertExam '" & txtInstrumentID.text & "','" & txtRefNum.text & _
                    "','" & txtInstrumentExamName.text & "','" & txtLISExamCode.text & "','" & _
                    Replace(txtDisplayName.text, "'", "''") & "'," & cboActive.text & ",'" & txtResultCode.text & "','" & _
                    txtUnit.text & "'," & cboDiff.text & ",'" & txtDilution.text & "','" & txtFactorOP.text & "','" & _
                    txtFormula.text & "','" & txtHiloFlags.text & "','" & txtExamNotes.text & "','" & cboResultType.text & _
                    "','" & cboMVfield.text & "'," & Val(txtDefaultFactor.text) & ",'" & txtDefaultFormat.text & "','" & _
                    txtPeriodRun.text & "'," & IIf(Len(Trim(txtGblExam.text)) > 0, "'" & txtGblExam.text & "'", "NULL") & _
                    ",'" & txtSIformat.text & "','" & cboSupplementary.text & "','" & txtLinkID.text & "','" & Replace(cboGroup.text, "'", "''") & _
                "','" & GetSupplementaryHandler(cboHandler.text) & "','" & mUserID & "'")
                ClearValues
                txtInstrumentExamName.SetFocus
                msfgResult.Refresh
            Else
                MsgBox "Record Already Exists.", vbOKOnly + vbInformation, "Record Check"
            End If
        End If
    End If
Else
    Set rstCheck = myConnection.Execute("qryCheckExam2 '" & txtInstrumentID.text & "','" & txtRefNum.text & "','" & txtLISExamCode.text & "','" & txtResultCode.text & "'")
    If Len(Trim(txtDilution.text)) = 0 Then txtDilution.text = 1
    If rstCheck.RecordCount = 0 Then
        Set rstSaveData = myConnection.Execute("qryUpdateExam '" & txtInstrumentID.text & "','" & txtRefNum.text & "','" & _
            txtInstrumentExamName.text & "','" & txtLISExamCode.text & "','" & Replace(txtDisplayName.text, "'", "''") & "'," & _
            IIf(cboActive.text = "TRUE", "1", "0") & ",'" & txtResultCode.text & "','" & txtUnit.text & "'," & _
            IIf(cboDiff.text = "TRUE", "1", "0") & ",'" & txtDilution.text & "','" & txtFactorOP.text & "','" & _
            txtFormula.text & "','" & txtHiloFlags.text & "','" & txtExamNotes.text & "','" & cboResultType.text & _
            "','" & cboMVfield.text & "','" & txtDefaultFactor.text & "','" & txtDefaultFormat.text & "','" & _
            txtPeriodRun.text & "'," & IIf(Len(Trim(txtGblExam.text)) > 0, "'" & txtGblExam.text & "'", "NULL") & _
            ",'" & txtSIformat.text & "','" & cboSupplementary.text & "','" & txtLinkID.text & "','" & Replace(cboGroup.text, "'", "''") & _
                "','" & GetSupplementaryHandler(cboHandler.text) & "','" & mUserID & "'")
        cmdCancel.Visible = False
        cmdAddSave.Caption = "Add"
        AddMode = True
        msfgResult.enabled = True
        ClearValues
        cmdClose.Cancel = True
        lblStatus.Caption = "Double Click an Item to Edit."
    Else
        If txtLISExamCode.text = "0" And txtResultCode.text = "0" Then
            Set rstSaveData = myConnection.Execute("qryUpdateExam '" & txtInstrumentID.text & "','" & txtRefNum.text & _
                "','" & txtInstrumentExamName.text & "','" & txtLISExamCode.text & _
                "','" & Replace(txtDisplayName.text, "'", "''") & "'," & cboActive.text & ",'" & txtResultCode.text & _
                "','" & txtUnit.text & "'," & cboDiff.text & ",'" & txtDilution.text & "','" & txtFactorOP.text & "','" & _
                txtFormula.text & "','" & txtHiloFlags.text & "','" & txtExamNotes.text & "','" & cboResultType.text & _
                "','" & cboMVfield.text & "'," & IIf(Len(txtDefaultFactor.text) > 0, Val(txtDefaultFactor.text), "NULL") & _
                ",'" & txtDefaultFormat.text & "','" & txtPeriodRun.text & "'," & IIf(Len(Trim(txtGblExam.text)) > 0, "'" & _
                txtGblExam.text & "'", "NULL") & ",'" & txtSIformat.text & "','" & cboSupplementary.text & "','" & txtLinkID.text & "','" & Replace(cboGroup.text, "'", "''") & _
                "','" & GetSupplementaryHandler(cboHandler.text) & "','" & mUserID & "'")
            cmdCancel.Visible = False
            cmdAddSave.Caption = "Add"
            AddMode = True
            msfgResult.enabled = True
            ClearValues
            cmdClose.Cancel = True
            lblStatus.Caption = "Double Click an Item to Edit."
        Else
            MsgBox "Record Already Exists.", vbOKOnly + vbInformation, "Record Check"
        End If
    End If
End If
FillExamGroup
SetValues
cmdGenerateSort_Click
End Sub

Private Sub cmdCancel_Click()
cmdCancel.Visible = False
cmdAddSave.Caption = "Add"
AddMode = True
msfgResult.enabled = True
ClearValues
cmdClose.Cancel = True
lblStatus.Caption = "Double Click an Item to Edit."
SetValues
End Sub

Private Sub cmdChangeInstrumentID_Click()
mInstrumentID = mForms.SelectInstrument
LoadExams
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDown_Click()
Dim ctr As Integer
Dim tempStr(17) As String
With msfgResult
    For ctr = 0 To UBound(tempStr) - 1
        tempStr(ctr) = .TextMatrix(.row, ctr)
    Next ctr
    For ctr = 0 To UBound(tempStr) - 1
        .TextMatrix(.row, ctr) = .TextMatrix(.row + 1, ctr)
    Next ctr
    For ctr = 0 To UBound(tempStr) - 1
        .TextMatrix(.row + 1, ctr) = tempStr(ctr)
    Next ctr
    .row = .row + 1
    .ColSel = 13
    msfgResult_EnterCell
End With
cmdGenerateSort_Click
End Sub

Private Sub cmdGenerateSort_Click()
Dim ctr As Integer
With msfgResult
    If .Cols = 12 Then .Cols = 14
    For ctr = 1 To .Rows - 1
        .TextMatrix(ctr, 13) = ctr
    Next ctr
End With
End Sub

Private Sub cmdSettings_Click()
Dim tDef As Object
On Error GoTo errNum
If cboMVfield.text = "<LIST>" And Len(Trim(txtRefNum.text)) > 0 Then
    mForms.showSelectionLists "ERL_" & txtRefNum.text
ElseIf cboResultType.text = "FT" Then
    mForms.FreeTextFormat txtRefNum.text, txtDisplayName.text
Else
    Set tDef = CreateObject(Replace(Format(cboMVfield.text, ">"), ".DLL", ".ClassForms"))
    tDef.SetConnString = DBConnectionString
    CFSettings "SET", txtRefNum.text, tDef.showSettings(txtRefNum.text, CFSettings("GET", txtRefNum.text))
End If
errNum:
If Err.Number = 438 Then
    MsgBox "Not Supported", vbOKOnly + vbInformation, cboMVfield.text
End If
End Sub

Private Sub cmdUp_Click()
Dim ctr As Integer
Dim tempStr(17) As String
With msfgResult
    For ctr = 0 To UBound(tempStr) - 1
        tempStr(ctr) = .TextMatrix(.row, ctr)
    Next ctr
    For ctr = 0 To UBound(tempStr) - 1
        .TextMatrix(.row, ctr) = .TextMatrix(.row - 1, ctr)
    Next ctr
    For ctr = 0 To UBound(tempStr) - 1
        .TextMatrix(.row - 1, ctr) = tempStr(ctr)
    Next ctr
    .row = .row - 1
    .ColSel = 13
    msfgResult_EnterCell
End With
cmdGenerateSort_Click
End Sub

Private Sub Command2_Click()
Dim ctr As Integer
With msfgResult
    For ctr = 1 To .Rows - 1
        myConnection.Execute "update tbcolabexam set defaultsortnum = " & .TextMatrix(ctr, 13) & " where instrumentid = '" & mInstrumentID & "' and examid = '" & .TextMatrix(ctr, 0) & "'"
    Next ctr
End With
MsgBox "Sort Order Saved.", vbOKOnly + vbInformation
End Sub

Private Sub Form_Activate()
If Len(Trim(mInstrumentID)) = 0 Then
    Unload Me
End If
End Sub

Private Sub Form_Load()
mInstrumentID = mForms.SelectInstrument
LoadExams
mFTValue = "0|TIMES NEW ROMAN|12|"
If HasComputationSettings Then
    txtFormula.Locked = True
    txtFormula.BackColor = vbButtonFace
    txtFormula.ToolTipText = "Change this in Program Setup, Computation Settings."
End If
End Sub

Private Sub LoadExams()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select SectionCode from tbLabInstruments where InstrumentID = '" & mInstrumentID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    xSectionCode = rstTemp.Fields("SectionCode").Value
Else
    xSectionCode = sectionCode
End If
Set rstTemp = myConnection.Execute("Select SectionCode from tbLabSection where Sectioncode = '" & mInstrumentID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    xSectionCode = rstTemp.Fields("SectionCode").Value
End If
Set rstTemp = Nothing
setFormColors Me
    With cboSupplementary
        .Clear
        .AddItem "0"
        .AddItem "1"
        .AddItem "2"
        .AddItem "3"
        .ListIndex = 0
    End With
    With cboMachineRun
        .Clear
        .AddItem "YES"
        .AddItem "NO"
        .ListIndex = 0
    End With
    With cboHandler
        .Clear
        .AddItem "NONE"
        .AddItem "COPY"
        .AddItem "COPY & LOCK"
    End With
    FillExamGroup
    SetValues
    AddMode = True
    cmdGenerateSort_Click
If xSectionCode = mInstrumentID Then
    cboMachineRun.ListIndex = 1
    cboMachineRun.enabled = False
Else
    cboMachineRun.enabled = True
End If
End Sub

Private Function getRefNum() As String
Dim rstData As ADODB.Recordset
    If DBServerType = "LOCAL DATABASE" Then
        Set rstData = myConnection.Execute("Select max(cint(ExamID)) as refnum from tbCoLabExam")
    ElseIf DBServerType = "MYSQL SERVER" Then
        Set rstData = myConnection.Execute("Select max(cast(ExamID as signed)) ""refnum"" from tbCoLabExam")
    ElseIf DBServerType = "MSSQL SERVER" Then
        Set rstData = myConnection.Execute("Select max(cast(ExamID as int)) ""refnum"" from tbCoLabExam")
    End If
    If rstData.State = 1 Then
        If rstData.RecordCount > 0 Then
            getRefNum = IIf(IsNull(rstData!refnum), "0", rstData!refnum)
            getRefNum = Val(getRefNum) + 1
        Else
            getRefNum = "1"
        End If
    End If
End Function

Private Sub SetValues()
Dim rstHIScodes As ADODB.Recordset
Dim rstHIScodes2 As ADODB.Recordset
    If DBServerType = "LOCAL DATABASE" Then
        Set rstHIScodes = myConnection.Execute("Select max(int('0' + HisExamCode)) as ExamCode, max(int(HisResultCode)) as ResultCode from tbCoLabExam where instrumentid = '" & mInstrumentID & "'")
    ElseIf DBServerType = "MYSQL SERVER" Then
        Set rstHIScodes = myConnection.Execute("Select max(cast(HisExamCode as signed)) ""ExamCode"", max(cast(HisResultCode as signed)) ""ResultCode"" from tbCoLabExam where instrumentid = '" & mInstrumentID & "' order by defaultsortnum")
    ElseIf DBServerType = "MSSQL SERVER" Then
        Set rstHIScodes = myConnection.Execute("Select max(cast(HisExamCode as int)) ""ExamCode"", max(cast(HisResultCode as int)) ""ResultCode"" from tbCoLabExam where instrumentid = '" & mInstrumentID & "' and ISNUMERIC(HisExamCode) =1 and isnumeric(HisResultCode) = 1")
    End If
    If Len(Trim(rstHIScodes.Fields("ExamCode").Value) & "") > 0 Then
        mHISexamcode = Trim(rstHIScodes.Fields("ExamCode").Value) & ""
        If Val(mHISexamcode) = 0 Then
            mHISexamcode = "1"
        End If
    Else
        Set rstHIScodes2 = myConnection.Execute("Select max(HisExamCode) as ExamCode from tbCoLabExam")
        mHISexamcode = Trim(Str(Val(Trim(rstHIScodes2.Fields("ExamCode").Value) & "") + 1))
    End If
    
    If Len(Trim(rstHIScodes.Fields("ResultCode").Value) & "") > 0 Then
        mHISresultcode = Trim(Str(Val(Trim(rstHIScodes.Fields("ResultCode").Value)) + 1))
    Else
        mHISresultcode = "1"
    End If

    txtInstrumentID.text = mInstrumentID
    txtRefNum.text = getRefNum
    txtLISExamCode.text = mHISexamcode
    txtResultCode.text = mHISresultcode
    cboActive.ListIndex = 0
    cboDiff.ListIndex = 1
    cboResultType.ListIndex = 0
    txtPeriodRun.text = "0"
    txtSIformat.text = "0.00"
    txtDilution = "1"
    txtDefaultFactor.text = "1"
    If DBServerType = "LOCAL DATABASE" Then
        Set rstExams = myConnection.Execute("qrySelectExams '" & txtInstrumentID.text & "'")
    ElseIf DBServerType = "MYSQL SERVER" Then
        Set rstExams = myConnection.Execute("call qrySelectExams ('" & txtInstrumentID.text & "');")
    ElseIf DBServerType = "MSSQL SERVER" Then
        Set rstExams = myConnection.Execute("exec qrySelectExams '" & txtInstrumentID.text & "';")
    End If
    If rstExams.RecordCount > 0 Then
        SetGrid False
        Set msfgResult.Recordset = rstExams
    Else
        SetGrid
    End If
    cboSupplementary.ListIndex = 0
    cboHandler.ListIndex = 0
    If xSectionCode = mInstrumentID Then
        txtLISExamCode.text = "0"
        txtResultCode.text = "0"
        cboMachineRun.ListIndex = 1
        cboMachineRun.enabled = False
    Else
        txtLISExamCode.text = mHISexamcode
        txtResultCode.text = mHISresultcode
        cboMachineRun.enabled = True
        cboMachineRun.enabled = True
    End If
End Sub

Private Sub setItems(ItemId As String)
Dim rstItems As New ADODB.Recordset
If Len(Trim(ItemId)) > 0 Then
    Set rstItems = myConnection.Execute("qryGetExamItem " & ItemId)
    With rstItems
        txtRefNum.text = !ExamID
        txtInstrumentExamName.text = !InstExamName & ""
        txtDisplayName.text = !DisplayName & ""
        If Len(Trim(!HisExamCode & "")) > 0 Then
            txtLISExamCode.text = !HisExamCode & ""
            If Trim(txtLISExamCode.text) <> "0" Then mHISexamcode = txtLISExamCode.text
        Else
            txtLISExamCode.text = mHISexamcode
        End If
        
        If Len(Trim(!HISresultcode & "")) > 0 Then
            txtResultCode.text = !HISresultcode & ""
            If Trim(txtResultCode.text) <> "0" Then mHISresultcode = txtResultCode.text
        Else
            txtResultCode.text = mHISresultcode
        End If
        txtUnit.text = !Unit & ""
        If !Active Then cboActive.ListIndex = 0 Else cboActive.ListIndex = 1
        If !DiffCount Then cboDiff.ListIndex = 0 Else cboDiff.ListIndex = 1
        txtDilution.text = rstItems.Fields("Dilution").Value & ""
        txtFactorOP.text = rstItems.Fields("FactorOP").Value & ""
        txtFormula.text = rstItems.Fields("Formula").Value & ""
        txtHiloFlags.text = rstItems.Fields("HiloFlags").Value & ""
        If Trim(txtLISExamCode.text) <> "0" And Trim(txtResultCode.text) <> "0" Then
            txtFormula.enabled = False
        Else
            txtFormula.enabled = True
        End If
        txtExamNotes.text = rstItems.Fields("ExamNotes").Value & ""
        If !ExamType = "NV" Then
            cboResultType.ListIndex = 0
        ElseIf !ExamType = "SV" Then
            cboResultType.ListIndex = 1
        ElseIf !ExamType = "MV" Then
            cboResultType.ListIndex = 2
        ElseIf !ExamType = "FT" Then
            cboResultType.ListIndex = 3
        ElseIf !ExamType = "CF" Then
            cboResultType.ListIndex = 4
        ElseIf !ExamType = "CV" Then
            cboResultType.ListIndex = 5
        End If
        If cboResultType.ListIndex = 2 Then
            cboMVfield.enabled = True
            fillCboMVfield
            cboMVfield.ListIndex = findCboIndex(cboMVfield, !ExamTypeValues)
            lblText(15).Caption = "MV Field:"
        ElseIf cboResultType.ListIndex = 3 Then
            cboMVfield.enabled = True
            fillCboMVfield True, True
            cboMVfield.ListIndex = findCboIndex(cboMVfield, !ExamTypeValues)
            lblText(15).Caption = "Template:"
        ElseIf cboResultType.ListIndex = 4 Then
            cboMVfield.enabled = True
            fillCboMVPlugin True
            cboMVfield.ListIndex = findCboIndex(cboMVfield, !ExamTypeValues)
            lblText(15).Caption = "Plugins:"
        ElseIf cboResultType.ListIndex = 5 Then
            cboMVfield.enabled = True
            fillCboMVfield
            cboMVfield.ListIndex = findCboIndex(cboMVfield, !ExamTypeValues)
            lblText(15).Caption = "CV Field:"
        Else
            cboMVfield.enabled = False
            cboMVfield.Clear
            lblText(15).Caption = "MV Field:"
        End If
        txtDefaultFactor.text = rstItems.Fields("DefaultFactor").Value & ""
        txtDefaultFormat.text = rstItems.Fields("DefaultDataFormat").Value & ""
        txtPeriodRun.text = rstItems.Fields("PeriodRun").Value & ""
        txtGblExam.text = rstItems.Fields("GlobalExamCode").Value & ""
        txtSIformat.text = rstItems.Fields("SIformat").Value & ""
        txtLinkID.text = rstItems.Fields("LinkID").Value & ""
        cboGroup.text = rstItems.Fields("GroupName").Value & ""
        If Len(Trim(rstItems.Fields("Supplementary").Value & "")) > 0 Then
            findCboIndex cboSupplementary, Trim(rstItems.Fields("Supplementary").Value & "")
        Else
            cboSupplementary.ListIndex = 0
        End If
        findCboIndex cboHandler, GetSupplementaryHandler(Trim(rstItems.Fields("SupplementaryHandler").Value & ""))
    End With
End If
End Sub

Private Sub fillCboMVfield(Optional AddBlank As Boolean = False, Optional NoCustomList As Boolean = False)
Dim rstTypes As ADODB.Recordset
Set rstTypes = myConnection.Execute("Select * from tbSelectionType where status = '1' and SELTYPE like 'TST_%'")
If rstTypes.RecordCount > 0 Then
    rstTypes.MoveFirst
    cboMVfield.Clear
    If AddBlank Then cboMVfield.AddItem ""
    If NoCustomList = False Then cboMVfield.AddItem "<LIST>"
    Do While Not rstTypes.EOF
        cboMVfield.AddItem rstTypes.Fields("SelType").Value
        rstTypes.MoveNext
    Loop
End If
End Sub

Private Sub fillCboMVPlugin(Optional AddBlank As Boolean = False)
Dim mFileName As String
With cboMVfield
    .Clear
    If AddBlank Then .AddItem ""
    mFileName = Dir(App.Path & "\Plugins\CF_*.dll")
    Do While mFileName > ""
      .AddItem mFileName
      mFileName = Dir()
    Loop
End With
End Sub

Private Sub ClearValues()
    txtRefNum.text = getRefNum
    txtInstrumentExamName.text = ""
    txtDisplayName.text = ""
    txtUnit.text = ""
    txtDilution.text = ""
    txtFactorOP.text = ""
    cboActive.ListIndex = 0
    cboDiff.ListIndex = 1
    txtFormula.text = ""
    txtHiloFlags.text = ""
    txtExamNotes.text = ""
    cboResultType.ListIndex = 0
    txtDefaultFactor.text = ""
    txtDefaultFormat.text = ""
    txtPeriodRun.text = "0"
    txtGblExam.text = ""
    txtSIformat.text = "0.00"
    cboSupplementary.ListIndex = 0
    txtLinkID.text = ""
    cboGroup.text = ""
    If xSectionCode = mInstrumentID Then
        txtLISExamCode.text = "0"
        txtResultCode.text = "0"
        cboMachineRun.ListIndex = 1
        cboMachineRun.enabled = False
    Else
        txtLISExamCode.text = mHISexamcode
        txtResultCode.text = mHISresultcode
        cboMachineRun.enabled = True
        cboMachineRun.enabled = True
        cboMachineRun.ListIndex = 0
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set rstExams = Nothing
End Sub

Private Sub lblText_DblClick(Index As Integer)
If Index = 5 Then
    cboMachineRun.enabled = Not cboMachineRun.enabled
End If
End Sub

Private Sub msfgResult_Click()
Dim numSort As Integer

If msfgResult.MouseRow = 0 Then
    msfgResult.Col = msfgResult.MouseCol
    
    If numSort Then
        msfgResult.Sort = flexSortGenericDescending
    Else
        msfgResult.Sort = flexSortGenericAscending
    End If
End If
End Sub

Private Sub msfgResult_DblClick()
With msfgResult
    If Len(Trim(.TextMatrix(.row, 0))) > 0 Then
        setItems .TextMatrix(.row, 0)
        If Trim(txtLISExamCode.text) <> "0" And Trim(txtResultCode.text) <> "0" Then
            cboMachineRun.ListIndex = 0
        Else
            cboMachineRun.ListIndex = 1
        End If
        AddMode = False
        cmdAddSave.Caption = "Update"
        cmdCancel.Visible = True
        msfgResult.enabled = False
        cmdCancel.Cancel = True
        txtInstrumentExamName.SetFocus
        lblStatus.Caption = "Editing Instrument Exam Number: " & .TextMatrix(.row, 0)
    End If
End With
End Sub

Private Sub msfgResult_EnterCell()
If msfgResult.row = 1 Then
    cmdUp.enabled = False
    cmdDown.enabled = True
ElseIf msfgResult.row = msfgResult.Rows - 1 Then
    cmdUp.enabled = True
    cmdDown.enabled = False
Else
    cmdUp.enabled = True
    cmdDown.enabled = True
End If
End Sub

Private Sub txtDisplayName_GotFocus()
highLight
End Sub

Private Sub txtDisplayName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtInstrumentExamName_GotFocus()
highLight
End Sub

Private Sub txtInstrumentExamName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtLISExamCode_GotFocus()
highLight
End Sub

Private Sub txtLISExamCode_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub SetGrid(Optional isclear As Boolean = True)
With msfgResult
If isclear Then
    .Clear
    .Cols = 7
    .Rows = 2
    .TextMatrix(0, 0) = "Code"
    .TextMatrix(0, 1) = "Exam"
    .TextMatrix(0, 2) = "Instrument Exam"
    .TextMatrix(0, 3) = "Exam Code"
    .TextMatrix(0, 4) = "Result Code"
    .TextMatrix(0, 5) = "Active"
    .TextMatrix(0, 6) = "Diff"
Else

End If
    .ColWidth(0) = 500
    .ColWidth(1) = 2400
    .ColWidth(2) = 1300
    .ColWidth(3) = 1000
    .ColWidth(4) = 1000
    .ColWidth(5) = 800
    .ColWidth(6) = 600
    .ColWidth(7) = 1000
    .ColWidth(8) = 1000
    .ColWidth(9) = 1000
    .ColWidth(10) = 1000
    .ColWidth(11) = 1000
End With
End Sub

Private Sub txtResultCode_GotFocus()
    highLight
End Sub

Private Sub txtResultCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtUnit_GotFocus()
    highLight
End Sub

Private Sub txtUnit_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Private Sub FillExamGroup()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
With cboGroup
    Set rstTemp = myConnection.Execute("Select Distinct GroupName from tbCoLabExam where Active = 1 and InstrumentID = '" & mInstrumentID & "' and isnull(GroupName,'') <> '' order by GroupName")
    .Clear
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        For ctr = 1 To rstTemp.RecordCount
            If Len(Trim(rstTemp.Fields("GroupName").Value & "")) > 0 Then
                .AddItem Trim(rstTemp.Fields("GroupName").Value & "")
            End If
            rstTemp.MoveNext
        Next ctr
    End If
    .text = ""
End With
End Sub

Private Function GetSupplementaryHandler(myValue As String) As String
If IsNumeric(myValue) Then
    Select Case Trim(myValue)
        Case "1", ""
            GetSupplementaryHandler = "NONE"
        Case "2"
            GetSupplementaryHandler = "COPY"
        Case "3"
            GetSupplementaryHandler = "COPY & LOCK"
    End Select
Else
    Select Case Trim(myValue)
        Case "NONE", ""
            GetSupplementaryHandler = "1"
        Case "COPY"
            GetSupplementaryHandler = "2"
        Case "COPY & LOCK"
            GetSupplementaryHandler = "3"
    End Select
End If
End Function

Public Property Let wUserID(ByVal vNewValue As String)
    mUserID = vNewValue
End Property
