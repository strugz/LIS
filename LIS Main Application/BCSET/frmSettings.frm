VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.Ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Barcode Settings"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   14610
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   14610
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdReset 
      Caption         =   "Reset Printer"
      Height          =   405
      Left            =   30
      TabIndex        =   86
      Top             =   3840
      Width           =   1485
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Set Default"
      Height          =   405
      Left            =   30
      TabIndex        =   85
      Top             =   3390
      Width           =   1485
   End
   Begin VB.CommandButton cmdDensity 
      Caption         =   "Density[1-15]"
      Height          =   405
      Left            =   30
      TabIndex        =   84
      Top             =   2940
      Width           =   1485
   End
   Begin VB.CheckBox chkShowCopy 
      Caption         =   "Show Print Copy"
      Height          =   285
      Left            =   1710
      TabIndex        =   83
      Top             =   2490
      Width           =   2145
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   7
      Left            =   870
      TabIndex        =   82
      Text            =   """SERUM"""
      Top             =   2100
      Width           =   3045
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   81
      Text            =   "N"
      ToolTipText     =   "Reverse Image (N=normal, R=reverse image)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   80
      Text            =   "1"
      ToolTipText     =   "Vertical Multiplier (1--9)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   79
      Text            =   "1"
      ToolTipText     =   "Horizontal multiplier. (1-6,8)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   78
      Text            =   "1"
      ToolTipText     =   "Font Selection (1-5, A-Z for stored fonts)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   77
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   76
      Text            =   "30"
      ToolTipText     =   "Horizontal start position (y)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.TextBox txtsp 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   75
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   2100
      Width           =   465
   End
   Begin VB.CommandButton cmdTestEpl 
      Caption         =   "Test Print EPL"
      Height          =   375
      Left            =   4350
      TabIndex        =   73
      Top             =   5400
      Width           =   3675
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   405
      Left            =   12630
      TabIndex        =   72
      Top             =   5850
      Width           =   1905
   End
   Begin VB.Frame fraBody 
      Caption         =   "Frame1"
      Height          =   315
      Index           =   0
      Left            =   6720
      TabIndex        =   71
      Top             =   6750
      Width           =   2385
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   150
      TabIndex        =   69
      Top             =   6570
      Width           =   6135
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Classifications]"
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
         TabIndex        =   70
         Top             =   150
         Width           =   2565
      End
   End
   Begin VB.TextBox txtPrinterID 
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
      Height          =   285
      Left            =   3570
      Locked          =   -1  'True
      TabIndex        =   68
      Top             =   5670
      Width           =   675
   End
   Begin VB.TextBox txtPaperSize 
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
      Height          =   285
      Left            =   1920
      TabIndex        =   67
      Top             =   6000
      Width           =   2325
   End
   Begin VB.CommandButton cmdSaveDB 
      Caption         =   "Save to Database"
      Height          =   405
      Left            =   4350
      TabIndex        =   65
      Top             =   5850
      Width           =   3675
   End
   Begin VB.TextBox txtPrinterName 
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
      Height          =   285
      Left            =   1200
      TabIndex        =   64
      Top             =   5670
      Width           =   2325
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   7
      Left            =   7530
      TabIndex        =   62
      Text            =   "B"
      ToolTipText     =   "Print Human Readable code (N=No, B=Yes)"
      Top             =   120
      Width           =   465
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Test Print"
      Height          =   405
      Left            =   6000
      TabIndex        =   51
      Top             =   2460
      Width           =   1485
   End
   Begin VB.TextBox txtPrinter 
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
      Height          =   285
      Left            =   1200
      TabIndex        =   50
      Top             =   5340
      Width           =   3045
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   8
      Left            =   870
      TabIndex        =   49
      Text            =   """12345678901"""
      Top             =   120
      Width           =   3045
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   7
      Left            =   870
      TabIndex        =   48
      Text            =   """1000025"""
      Top             =   450
      Width           =   3045
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   7
      Left            =   870
      TabIndex        =   47
      Text            =   """FABROA, WILLIE R."""
      Top             =   780
      Width           =   3045
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   7
      Left            =   870
      TabIndex        =   46
      Text            =   """SECTION"""
      Top             =   1110
      Width           =   3045
   End
   Begin VB.TextBox txtCopies 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   870
      TabIndex        =   45
      Text            =   "1"
      Top             =   2490
      Width           =   825
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   44
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   43
      Text            =   "30"
      ToolTipText     =   "Vertical start position (y)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   42
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   41
      Text            =   "1"
      ToolTipText     =   "Font Selection (1-5, A-Z for stored fonts)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   40
      Text            =   "1"
      ToolTipText     =   "Horizontal multiplier. (1-6,8)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   39
      Text            =   "1"
      ToolTipText     =   "Vertical Multiplier (1--9)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtID 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   38
      Text            =   "N"
      ToolTipText     =   "Reverse Image (N=normal, R=reverse image)"
      Top             =   450
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   37
      Text            =   "N"
      ToolTipText     =   "Reverse Image (N=normal, R=reverse image)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   36
      Text            =   "1"
      ToolTipText     =   "Vertical Multiplier (1--9)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   35
      Text            =   "1"
      ToolTipText     =   "Horizontal multiplier. (1-6,8)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   34
      Text            =   "1"
      ToolTipText     =   "Font Selection (1-5, A-Z for stored fonts)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   33
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   32
      Text            =   "30"
      ToolTipText     =   "Vertical start position (y)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtNM 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   31
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   780
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   30
      Text            =   "N"
      ToolTipText     =   "Reverse Image (N=normal, R=reverse image)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   29
      Text            =   "1"
      ToolTipText     =   "Vertical Multiplier (1--9)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   28
      Text            =   "1"
      ToolTipText     =   "Horizontal multiplier. (1-6,8)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   27
      Text            =   "1"
      ToolTipText     =   "Font Selection (1-5, A-Z for stored fonts)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   26
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   25
      Text            =   "30"
      ToolTipText     =   "Vertical start position (y)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtse 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   24
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   1110
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   23
      Text            =   "N"
      ToolTipText     =   "Reverse Image (N=normal, R=reverse image)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   22
      Text            =   "1"
      ToolTipText     =   "Vertical Multiplier (1--9)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   21
      Text            =   "1"
      ToolTipText     =   "Horizontal multiplier. (1-6,8)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   20
      Text            =   "1"
      ToolTipText     =   "Font Selection (1-5, A-Z for stored fonts)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   19
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   18
      Text            =   "30"
      ToolTipText     =   "Vertical start position (y)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   17
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   1770
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   16
      Text            =   "80"
      ToolTipText     =   "Barcode Height in dots."
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   15
      Text            =   "3"
      ToolTipText     =   "Wide bar width (code 39-Y, w/check digit-N)"
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   14
      Text            =   "1"
      ToolTipText     =   "Narrow bar width (1-10)"
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   13
      Text            =   "3"
      ToolTipText     =   "Barcode Selection (3-Code 39, 3C-w/ check digit )"
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   12
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   11
      Text            =   "50"
      ToolTipText     =   "Vertical start position (y)"
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtbc 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   10
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   120
      Width           =   465
   End
   Begin VB.TextBox txtdt 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   7
      Left            =   870
      TabIndex        =   9
      Text            =   """06/19/2012 11:20 AM"""
      Top             =   1770
      Width           =   3045
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   0
      Left            =   3960
      TabIndex        =   8
      Text            =   "260"
      ToolTipText     =   "Horizontal start position (x)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   1
      Left            =   4470
      TabIndex        =   7
      Text            =   "30"
      ToolTipText     =   "Vertical start position (y)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   2
      Left            =   4980
      TabIndex        =   6
      Text            =   "0"
      ToolTipText     =   "Rotation(0-normal, 1-90, 2-180, 3-270)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   3
      Left            =   5490
      TabIndex        =   5
      Text            =   "1"
      ToolTipText     =   "Font Selection (1-5, A-Z for stored fonts)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   4
      Left            =   6000
      TabIndex        =   4
      Text            =   "1"
      ToolTipText     =   "Horizontal multiplier. (1-6,8)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   5
      Left            =   6510
      TabIndex        =   3
      Text            =   "1"
      ToolTipText     =   "Vertical Multiplier (1--9)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   6
      Left            =   7020
      TabIndex        =   2
      Text            =   "N"
      ToolTipText     =   "Reverse Image (N=normal, R=reverse image)"
      Top             =   1440
      Width           =   465
   End
   Begin VB.TextBox txtse1 
      Appearance      =   0  'Flat
      Height          =   285
      Index           =   7
      Left            =   870
      TabIndex        =   1
      Text            =   """SEQUENCE"""
      Top             =   1440
      Width           =   3045
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Generate EPL"
      Height          =   405
      Left            =   3960
      TabIndex        =   0
      Top             =   2460
      Width           =   1965
   End
   Begin RichTextLib.RichTextBox txtEPL 
      Height          =   2385
      Left            =   1530
      TabIndex        =   52
      Top             =   2910
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   4207
      _Version        =   393217
      Appearance      =   0
      TextRTF         =   $"frmSettings.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   5715
      Left            =   8130
      TabIndex        =   61
      Top             =   90
      Width           =   6405
      _ExtentX        =   11298
      _ExtentY        =   10081
      _Version        =   393216
      FixedCols       =   0
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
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
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Specimen:"
      Height          =   195
      Index           =   10
      Left            =   60
      TabIndex        =   74
      Top             =   2160
      Width           =   750
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Paper Size Description:"
      Height          =   195
      Index           =   9
      Left            =   210
      TabIndex        =   66
      Top             =   6030
      Width           =   1650
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Printer Name:"
      Height          =   195
      Index           =   8
      Left            =   210
      TabIndex        =   63
      Top             =   5700
      Width           =   960
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bar Code"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   60
      Top             =   150
      Width           =   660
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Name:"
      Height          =   195
      Index           =   2
      Left            =   330
      TabIndex        =   59
      Top             =   810
      Width           =   465
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Section:"
      Height          =   195
      Index           =   3
      Left            =   180
      TabIndex        =   58
      Top             =   1110
      Width           =   585
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PatientID:"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   57
      Top             =   480
      Width           =   705
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date:"
      Height          =   195
      Index           =   5
      Left            =   390
      TabIndex        =   56
      Top             =   1770
      Width           =   390
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Printer:"
      Height          =   195
      Index           =   6
      Left            =   630
      TabIndex        =   55
      Top             =   5340
      Width           =   495
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Copies:"
      Height          =   195
      Index           =   7
      Left            =   210
      TabIndex        =   54
      Top             =   2520
      Width           =   525
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sequence:"
      Height          =   195
      Index           =   4
      Left            =   150
      TabIndex        =   53
      Top             =   1440
      Width           =   780
   End
   Begin VB.Menu mnuFldEx 
      Caption         =   "Field Explorer"
      Visible         =   0   'False
      Begin VB.Menu mnuFld 
         Caption         =   "<FIELD00> - PID"
         Index           =   0
      End
   End
   Begin VB.Menu mnuDensityMenu 
      Caption         =   "Density"
      Visible         =   0   'False
      Begin VB.Menu mnuDensity 
         Caption         =   "Set Density = 1"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstPrinters As ADODB.Recordset
Const FieldNames  As String = "PID,HOSTPID,LNAME,FNAME,MNAME,DISPLAYNAME,GENDER,PDOB,RequestID,RequestDate,RequestTime,Location,HospReqID,Ward,Room,Age,Priority,PType,Reserve1,Reserve2,Reserve3,Reserve4,Reserve5,PhysicianID,ExamRateClassID,Bed,Comment,SampleID,Sequence,ConcatTestReq,Specimen,SectionCode,SectionName,SID2"

Private Sub chkShowCopy_Click()
SaveSetting "LMS", "Barcode", "ShowPrintCopy", chkShowCopy.Value
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDensity_Click()
    PopupMenu mnuDensityMenu
End Sub

Private Sub cmdPrint_Click()
    saveValues
    PrintBarcode
End Sub

Private Sub cmdReset_Click()
If MsgBox("This will reset the printer. Do you wish to continue?", vbYesNo + vbQuestion + vbDefaultButton2, "Reset") = vbYes Then
    SendToPrinter "^@" & vbCrLf
End If
End Sub

Private Sub cmdSave_Click()
Dim ctr As Integer
Dim tempStr As String
Dim tempEPL As String
tempEPL = "N" & vbCrLf
tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtID(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<PID>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "A" & tempStr
tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtNM(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<PNM>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "A" & tempStr
tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtse(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<SEC>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "A" & tempStr
tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtse1(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<SEQ>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "A" & tempStr
tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtdt(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<RDT>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "A" & tempStr
tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtsp(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<SPC>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "A" & tempStr
tempStr = ""
For ctr = 0 To 7
    tempStr = tempStr & txtbc(ctr).Text & ","
Next ctr
tempStr = tempStr & Chr(34) & "<SID>" & Chr(34) & vbCrLf
tempEPL = tempEPL & "B" & tempStr
tempEPL = tempEPL & "P" & "<COPY>" & vbCrLf
txtEPL.Text = tempEPL
txtEPL.SaveFile App.Path & "\bclbl.epl", 1
End Sub

Private Sub cmdSaveDB_Click()
Dim rstTemp As ADODB.Recordset
If Len(Trim(txtPrinterID.Text)) = 0 Then
    With myConnection
        Set rstTemp = .Execute("Select * from tblabprinters where printername = '" & txtPrinterName.Text & "'")
    End With
    If rstTemp.RecordCount > 0 Then
        With comBarcode
            .CommandText = "sp_BarCodePrinter_Update"
            .Parameters("@PrinterID") = ""
            .Parameters("@PrinterName") = txtPrinterName.Text
            .Parameters("@PrinterShareName") = txtPrinter.Text
            .Parameters("@PrinterCommand") = txtEPL.Text
            .Parameters("@PrinterPaperSize") = txtPaperSize.Text
            .Execute
        End With
        MsgBox "Settings has been successfully updated.", vbInformation + vbOKOnly, "Barcode Settings"
    Else
        With comBarcode
            .CommandText = "sp_BarCodePrinter_Insert"
            .Parameters("@PrinterName") = txtPrinterName.Text
            .Parameters("@PrinterShareName") = txtPrinter.Text
            .Parameters("@PrinterCommand") = txtEPL.Text
            .Parameters("@PrinterPaperSize") = txtPaperSize.Text
            .Execute
        End With
        MsgBox "Settings has been successfully added.", vbInformation + vbOKOnly, "Barcode Settings"
    End If
    Set rstTemp = Nothing
Else
    With comBarcode
        .CommandText = "sp_BarCodePrinter_Update"
        .Parameters("@PrinterID") = Trim(txtPrinterID.Text)
        .Parameters("@PrinterName") = txtPrinterName.Text
        .Parameters("@PrinterShareName") = txtPrinter.Text
        .Parameters("@PrinterCommand") = txtEPL.Text
        .Parameters("@PrinterPaperSize") = txtPaperSize.Text
        .Execute
    End With
    txtPrinterID.Text = ""
    MsgBox "Settings has been successfully updated.", vbInformation + vbOKOnly, "Barcode Settings"
End If
rstPrinters.Requery
Set msfgResult.DataSource = rstPrinters
setGrid
End Sub

Private Sub cmdTestEpl_Click()
    PrintEPL
End Sub

Private Sub Command1_Click()
    If MsgBox("This will set the printer to default setting. Do you wish to continue?", vbYesNo + vbQuestion + vbDefaultButton2, "Set Printer Default.") = vbYes Then
        SendToPrinter "^default"
    End If
End Sub

Private Sub Form_Load()
    setFormColors Me
    loadValues
    setGrid
    txtPrinterID.Text = ""
    If Len(Trim(txtEPL.Text)) = 0 Then cmdSaveDB.Enabled = False Else cmdSaveDB.Enabled = True
End Sub

Private Sub setGrid()
    With msfgResult
        .ColWidth(0) = 1000
        .ColWidth(1) = 1750
        .ColWidth(2) = 1750
        .ColWidth(3) = 0
        .ColWidth(4) = 0
        .ColWidth(5) = 1500
    End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    saveValues
End Sub

Private Sub PrintBarcode()
On Error Resume Next
Open txtPrinter.Text For Output As #1
Print #1, generateEpl
Close #1
End Sub

Private Sub PrintEPL()
Dim tempStr As String
On Error Resume Next
tempStr = txtEPL.Text

tempStr = Replace(tempStr, "<PID>", Replace(txtID(7).Text, """", ""))
tempStr = Replace(tempStr, "<PNM>", Replace(txtNM(7).Text, """", ""))
tempStr = Replace(tempStr, "<SEQ>", Replace(txtse1(7).Text, """", ""))
tempStr = Replace(tempStr, "<SEC>", Replace(txtse(7).Text, """", ""))
tempStr = Replace(tempStr, "<SPC>", Replace(txtsp(7).Text, """", ""))
tempStr = Replace(tempStr, "<RDT>", Replace(txtdt(7).Text, """", ""))
tempStr = Replace(tempStr, "<SID>", Replace(txtbc(8).Text, """", ""))
tempStr = Replace(tempStr, "<COPY>", Replace(txtCopies.Text, """", ""))

Open txtPrinter.Text For Output As #1
Print #1, tempStr
Close #1
End Sub

Private Sub SendToPrinter(mCommand As String)
Dim tempStr As String
On Error Resume Next
tempStr = mCommand
Open txtPrinter.Text For Output As #1
Print #1, tempStr
Close #1
MsgBox "Command send completed.", vbOKOnly + vbInformation, "Command Send"
End Sub

Private Function generateEpl() As String
Dim tempStr As String
tempStr = "N" & vbCrLf
tempStr = tempStr & "A" & Trim(GetSetting("LMS", "Barcode", "ID", "260,30,0,1,1,1,N,""ID""")) & vbCrLf
tempStr = tempStr & "A" & Trim(GetSetting("LMS", "Barcode", "Name", "260,30,0,1,1,1,N,""Name""")) & vbCrLf
tempStr = tempStr & "A" & Trim(GetSetting("LMS", "Barcode", "Section", "260,30,0,1,1,1,N,""Section""")) & vbCrLf
tempStr = tempStr & "A" & Trim(GetSetting("LMS", "Barcode", "Section2", "260,30,0,1,1,1,N,""Section""")) & vbCrLf
tempStr = tempStr & "A" & Trim(GetSetting("LMS", "Barcode", "Date", "260,30,0,1,1,1,N,""Date""")) & vbCrLf
tempStr = tempStr & "A" & Trim(GetSetting("LMS", "Barcode", "Specimen", "260,30,0,1,1,1,N,""Specimen""")) & vbCrLf
tempStr = tempStr & "B" & Trim(GetSetting("LMS", "Barcode", "Barcode", "260,50,0,3,1,3,80,B,""Barcode""")) & vbCrLf
tempStr = tempStr & "P" & Trim(GetSetting("LMS", "Barcode", "Copy", "1")) & vbCrLf
generateEpl = tempStr
End Function

Private Sub loadValues()
Dim ctr As Integer
Dim arrTemp() As String
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
Dim arrFields() As String

tempStr = Replace(GetSetting("LMS", "Barcode", "ID", "260,30,0,1,1,1,N,""ID"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 7
    txtID(ctr).Text = arrTemp(ctr)
Next ctr

tempStr = Replace(GetSetting("LMS", "Barcode", "Name", "260,30,0,1,1,1,N,""Name"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 7
    txtNM(ctr).Text = arrTemp(ctr)
Next ctr

tempStr = Replace(GetSetting("LMS", "Barcode", "Section", "260,30,0,1,1,1,N,""Section"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 7
    txtse(ctr).Text = arrTemp(ctr)
Next ctr

tempStr = Replace(GetSetting("LMS", "Barcode", "Section2", "260,30,0,1,1,1,N,""Section2"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 7
    txtse1(ctr).Text = arrTemp(ctr)
Next ctr

tempStr = Replace(GetSetting("LMS", "Barcode", "Specimen", "260,30,0,1,1,1,N,""Specimen"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 7
    txtsp(ctr).Text = arrTemp(ctr)
Next ctr

tempStr = Replace(GetSetting("LMS", "Barcode", "Date", "260,30,0,1,1,1,N,""Date"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 7
    txtdt(ctr).Text = arrTemp(ctr)
Next ctr

tempStr = Replace(GetSetting("LMS", "Barcode", "Barcode", "260,50,0,3,1,3,80,B,""Barcode"""), vbCrLf, "")
arrTemp = Split(tempStr, ",")
For ctr = 0 To 8
    txtbc(ctr).Text = arrTemp(ctr)
Next ctr

txtPrinter.Text = GetSetting("LMS", "Barcode", "Printer", "\\D-canayre\ZebraTLP")
txtCopies.Text = GetSetting("LMS", "Barcode", "Copy", "1")
txtPrinterName.Text = GetSetting("LMS", "Barcode", "PrinterName", ComputerName())
txtPaperSize.Text = GetSetting("LMS", "Barcode", "papersize", "5cm x 2cm")
Set rstPrinters = myConnection.Execute("Select * from tbLabPrinters where printertype = 'Barcode'")
Set msfgResult.DataSource = rstPrinters
arrFields = Split(FieldNames, ",")
For ctr = 0 To UBound(arrFields)
    If ctr > 0 Then
        Load mnuFld(ctr)
    End If
    mnuFld(ctr).Caption = "<FIELD" & String(2 - Len(Trim(CStr(ctr))), "0") & ctr & "> - " & arrFields(ctr)
    mnuFld(ctr).Tag = "<FIELD" & String(2 - Len(Trim(CStr(ctr))), "0") & ctr & ">"
    mnuFld(ctr).Visible = True
Next ctr
chkShowCopy.Value = Val(GetSetting("LMS", "Barcode", "ShowPrintCopy", "0"))
mnuDensity(0).Caption = "Set Density = 1"
mnuDensity(0).Tag = 1
mnuDensity(0).Visible = True
For ctr = 1 To 14
    If ctr > 0 Then
        Load mnuDensity(ctr)
    End If
    mnuDensity(ctr).Caption = "Set Density = " & ctr + 1
    mnuDensity(ctr).Tag = ctr + 1
    mnuDensity(ctr).Visible = True
Next ctr
End Sub


Private Sub saveValues()
Dim ctr As Integer
Dim tempStr As String

tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtID(ctr).Text & ","
Next ctr
tempStr = tempStr & txtID(7).Text
SaveSetting "LMS", "Barcode", "ID", tempStr

tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtNM(ctr).Text & ","
Next ctr
tempStr = tempStr & txtNM(7).Text
SaveSetting "LMS", "Barcode", "Name", tempStr

tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtse(ctr).Text & ","
Next ctr
tempStr = tempStr & txtse(7).Text
SaveSetting "LMS", "Barcode", "Section", tempStr

tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtse1(ctr).Text & ","
Next ctr
tempStr = tempStr & txtse1(7).Text
SaveSetting "LMS", "Barcode", "Section2", tempStr

tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtsp(ctr).Text & ","
Next ctr
tempStr = tempStr & txtsp(7).Text
SaveSetting "LMS", "Barcode", "Specimen", tempStr

tempStr = ""
For ctr = 0 To 6
    tempStr = tempStr & txtdt(ctr).Text & ","
Next ctr
tempStr = tempStr & txtdt(7)
SaveSetting "LMS", "Barcode", "Date", tempStr

tempStr = ""
For ctr = 0 To 7
    tempStr = tempStr & txtbc(ctr).Text & ","
Next ctr
tempStr = tempStr & txtbc(8).Text
SaveSetting "LMS", "Barcode", "Barcode", tempStr


SaveSetting "LMS", "Barcode", "Printer", txtPrinter.Text
SaveSetting "LMS", "Barcode", "Copy", txtCopies.Text
SaveSetting "LMS", "Barcode", "PrinterName", txtPrinterName.Text
SaveSetting "LMS", "Barcode", "PaperSize", txtPaperSize.Text
End Sub

Private Sub mnuDensity_Click(Index As Integer)
If MsgBox("This will set the print density of the printer. Do you wish to continue?", vbYesNo + vbQuestion + vbDefaultButton2, "Density") = vbYes Then
    SendToPrinter "D" & mnuDensity(Index).Tag
End If
End Sub

Private Sub mnuFld_Click(Index As Integer)
    txtEPL.SelText = mnuFld(Index).Tag
    If txtEPL.Enabled Then txtEPL.SetFocus
End Sub

Private Sub msfgResult_DblClick()
    With msfgResult
        txtPrinterName.Text = .TextMatrix(.Row, 1)
        txtPrinter.Text = .TextMatrix(.Row, 2)
        txtPaperSize.Text = .TextMatrix(.Row, 5)
        txtEPL.Text = .TextMatrix(.Row, 4)
        txtPrinterID.Text = .TextMatrix(.Row, 0)
    End With
End Sub

Private Sub txtEPL_Change()
If Len(Trim(txtEPL.Text)) = 0 Then cmdSaveDB.Enabled = False Else cmdSaveDB.Enabled = True
End Sub

Private Sub txtEPL_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbRightButton Then
        PopupMenu mnuFldEx
    End If
End Sub
