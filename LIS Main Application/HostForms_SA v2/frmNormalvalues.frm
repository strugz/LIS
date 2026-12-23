VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmNormalValues 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Normal Values"
   ClientHeight    =   8325
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11730
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8325
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   12720
      TabIndex        =   12
      Top             =   1410
      Width           =   3345
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Normal Values]"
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
         TabIndex        =   13
         Top             =   150
         Width           =   2565
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   1185
      Index           =   0
      Left            =   30
      TabIndex        =   14
      Top             =   60
      Width           =   3465
      Begin VB.ComboBox cboClassID 
         Height          =   315
         Left            =   1260
         Style           =   2  'Dropdown List
         TabIndex        =   43
         Top             =   270
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.ComboBox cboClass 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   570
         Style           =   2  'Dropdown List
         TabIndex        =   42
         Top             =   660
         Width           =   2445
      End
      Begin VB.CommandButton cmdOpenClass 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3030
         TabIndex        =   41
         Top             =   690
         Width           =   345
      End
      Begin VB.CommandButton Command1 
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
         Height          =   255
         Left            =   3030
         TabIndex        =   40
         Top             =   300
         Width           =   345
      End
      Begin VB.TextBox txtClassID 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1260
         MaxLength       =   8
         TabIndex        =   0
         Top             =   660
         Visible         =   0   'False
         Width           =   555
      End
      Begin VB.TextBox txtInstrumentID 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1080
         Locked          =   -1  'True
         MaxLength       =   8
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   270
         Width           =   1935
      End
      Begin VB.Label txtClassName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   1830
         TabIndex        =   25
         Top             =   660
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Class:"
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
         Height          =   210
         Index           =   1
         Left            =   90
         TabIndex        =   19
         Top             =   690
         Width           =   450
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Instrument ID:"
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
         Height          =   210
         Index           =   0
         Left            =   90
         TabIndex        =   18
         Top             =   330
         Width           =   975
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7005
      Index           =   1
      Left            =   30
      TabIndex        =   15
      Top             =   1290
      Width           =   3465
      Begin VB.TextBox Text2 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   46
         Top             =   4080
         Width           =   2145
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   45
         Top             =   3750
         Width           =   2145
      End
      Begin VB.TextBox txtCriticalHigh 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   39
         Top             =   3420
         Width           =   2145
      End
      Begin VB.TextBox txtCriticalLow 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   38
         Top             =   3090
         Width           =   2145
      End
      Begin RichTextLib.RichTextBox txtDisplayName 
         Height          =   300
         Left            =   1230
         TabIndex        =   5
         Top             =   1440
         Width           =   2145
         _ExtentX        =   3784
         _ExtentY        =   529
         _Version        =   393217
         Appearance      =   0
         TextRTF         =   $"frmNormalvalues.frx":0000
      End
      Begin VB.CommandButton cmdDeleteItems 
         Caption         =   "Delete Items..."
         Height          =   375
         Left            =   120
         TabIndex        =   35
         Top             =   5820
         Width           =   3225
      End
      Begin VB.CommandButton cmdCopyFrom 
         Caption         =   "Copy normal values from class..."
         Height          =   375
         Left            =   120
         TabIndex        =   34
         Top             =   5400
         Width           =   3225
      End
      Begin VB.TextBox txtHighRangeSI 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   7
         Top             =   2100
         Width           =   2145
      End
      Begin VB.TextBox txtLowRangeSI 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   6
         Top             =   1770
         Width           =   2145
      End
      Begin VB.TextBox txtUnitSI 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   8
         Top             =   2430
         Width           =   2145
      End
      Begin VB.TextBox txtDisplayNameSI 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   9
         Top             =   2760
         Width           =   2145
      End
      Begin VB.CommandButton cmdAddSave 
         Caption         =   "Add"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   2100
         TabIndex        =   10
         Top             =   6420
         Width           =   1215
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
         Height          =   435
         Left            =   810
         TabIndex        =   11
         Top             =   6420
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtUnit 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   4
         Top             =   1110
         Width           =   2145
      End
      Begin VB.TextBox txtLowRange 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   2
         Top             =   450
         Width           =   2145
      End
      Begin VB.TextBox txtExamID 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         MaxLength       =   8
         TabIndex        =   1
         Top             =   120
         Width           =   555
      End
      Begin VB.TextBox txtHighRange 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1230
         TabIndex        =   3
         Top             =   780
         Width           =   2145
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Delta (H):"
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
         Height          =   210
         Index           =   14
         Left            =   540
         TabIndex        =   47
         Top             =   4110
         Width           =   675
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Delta (L):"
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
         Height          =   210
         Index           =   13
         Left            =   540
         TabIndex        =   44
         Top             =   3780
         Width           =   660
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Critical (H):"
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
         Height          =   210
         Index           =   12
         Left            =   390
         TabIndex        =   37
         Top             =   3450
         Width           =   795
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Critical (L):"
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
         Height          =   210
         Index           =   11
         Left            =   390
         TabIndex        =   36
         Top             =   3120
         Width           =   780
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Range SI (H):"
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
         Height          =   210
         Index           =   8
         Left            =   240
         TabIndex        =   33
         Top             =   2130
         Width           =   960
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Range SI (L):"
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
         Height          =   210
         Index           =   7
         Left            =   240
         TabIndex        =   32
         Top             =   1830
         Width           =   945
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Unit SI:"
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
         Height          =   210
         Index           =   9
         Left            =   690
         TabIndex        =   31
         Top             =   2460
         Width           =   495
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Display SI:"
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
         Height          =   210
         Index           =   10
         Left            =   450
         TabIndex        =   30
         Top             =   2790
         Width           =   750
      End
      Begin VB.Label txtExamName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   1800
         TabIndex        =   26
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Display:"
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
         Height          =   210
         Index           =   6
         Left            =   630
         TabIndex        =   24
         Top             =   1470
         Width           =   570
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Unit:"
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
         Height          =   210
         Index           =   5
         Left            =   870
         TabIndex        =   23
         Top             =   1140
         Width           =   315
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Range (L):"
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
         Height          =   210
         Index           =   3
         Left            =   420
         TabIndex        =   22
         Top             =   480
         Width           =   765
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Range (H):"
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
         Height          =   210
         Index           =   4
         Left            =   420
         TabIndex        =   21
         Top             =   810
         Width           =   780
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Exam Name:"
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
         Height          =   210
         Index           =   2
         Left            =   300
         TabIndex        =   20
         Top             =   150
         Width           =   885
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   2
      Left            =   3570
      TabIndex        =   16
      Top             =   60
      Width           =   8115
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   6975
         Left            =   60
         TabIndex        =   51
         Top             =   120
         Visible         =   0   'False
         Width           =   7995
         _ExtentX        =   14102
         _ExtentY        =   12303
         _Version        =   393216
         BackColor       =   16777215
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         BackColorBkg    =   12632256
         ScrollTrack     =   -1  'True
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
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Shift+Insert = Enable; Shift+Delete = Disable"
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
         Left            =   90
         TabIndex        =   49
         Top             =   7410
         Width           =   3540
      End
      Begin VB.Label lblStatus 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Double Click to Edit."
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
         Left            =   90
         TabIndex        =   48
         Top             =   7200
         Visible         =   0   'False
         Width           =   1620
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   615
      Index           =   3
      Left            =   3570
      TabIndex        =   27
      Top             =   7680
      Width           =   8115
      Begin VB.CommandButton cmdMiscPrint 
         Caption         =   "Ê"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   15.75
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   60
         TabIndex        =   50
         Top             =   150
         Width           =   420
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Print..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5460
         TabIndex        =   29
         Top             =   180
         Visible         =   0   'False
         Width           =   1275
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
         Height          =   345
         Left            =   6780
         TabIndex        =   28
         Top             =   180
         Width           =   1275
      End
   End
End
Attribute VB_Name = "frmNormalValues"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Const FormParam As String = "<USERID>|<CLASSID>|<INSTRUMENTID>|"
Dim FormValue As String
Dim yClassForms As New ClassForms
Dim yUserID As String
Dim rstData As ADODB.Recordset
Dim mInstrumentID As String

Private Sub SetFormValue()
Dim tempStr As String
tempStr = FormParam
tempStr = Replace(tempStr, "<USERID>", yUserID)
tempStr = Replace(tempStr, "<CLASSID>", txtClassID.text)
tempStr = Replace(tempStr, "<INSTRUMENTID>", mInstrumentID)
FormValue = tempStr
End Sub

Private Sub cboClass_Change()
    cboClass_Click
End Sub

Private Sub cboClass_Click()
    cboClassID.ListIndex = cboClass.ListIndex
End Sub

Private Sub cboClassID_Change()
    cboClassID_Click
End Sub

Private Sub cboClassID_Click()
    txtClassID.text = cboClassID.text
    txtClassID_KeyDown vbKeyReturn, 0
End Sub

Private Sub cmdAddSave_Click()
If Len(Trim(txtLowRange.text)) = 0 Then txtLowRange.text = "0"
If Len(Trim(txtHighRange.text)) = 0 Then txtHighRange.text = "0"
If Len(Trim(txtLowRangeSI.text)) = 0 Then txtLowRangeSI.text = "0"
If Len(Trim(txtHighRangeSI.text)) = 0 Then txtHighRangeSI.text = "0"
If Len(Trim(txtCriticalLow.text)) = 0 Then txtCriticalLow.text = "0"
If Len(Trim(txtCriticalHigh.text)) = 0 Then txtCriticalHigh.text = "0"
If cmdAddSave.Caption = "Add" Then
    If Trim(txtHighRange.text) = "" Or Trim(txtLowRange) = "" Or Not IsNumeric(txtLowRange.text) Or Not IsNumeric(txtHighRange.text) Then
        MsgBox "Please check the values", vbOKOnly + vbInformation, "Normal Values"
        txtHighRange.SetFocus
        highLight
    Else
    myConnection.Execute ("sp_LabClassValues_Insert '" & yUserID & "','" & mInstrumentID & "','" & _
            Replace(txtClassID.text, "'", "''") & "','" & txtExamID.text & "'," & _
            txtHighRange.text & "," & txtLowRange.text & ",'" & _
            Replace(txtUnit.text, "'", "''") & "','" & _
            Replace(txtDisplayName.text, "'", "''") & "',1," & _
            txtHighRangeSI.text & "," & txtLowRangeSI.text & ",'" & _
            Replace(txtUnitSI.text, "'", "''") & "','" & _
            Replace(txtDisplayNameSI.text, "'", "''") & "'," & txtCriticalLow.text & _
            "," & txtCriticalHigh.text)
        displayExams
        ClearItems
'        txtClassID.SetFocus
    End If
Else
    myConnection.Execute ("sp_LabClassValues_Update '" & yUserID & "','" & mInstrumentID & "','" & _
            Replace(txtClassID.text, "'", "''") & "','" & txtExamID.text & "'," & _
            txtHighRange.text & "," & txtLowRange.text & ",'" & _
            Replace(txtUnit.text, "'", "''") & "','" & _
            Replace(txtDisplayName.text, "'", "''") & "',1," & _
            txtHighRangeSI.text & "," & txtLowRangeSI.text & ",'" & _
            Replace(txtUnitSI.text, "'", "''") & "','" & _
            Replace(txtDisplayNameSI.text, "'", "''") & "'," & txtCriticalLow.text & _
            "," & txtCriticalHigh.text)
    fraBody(0).enabled = True
    fraBody(2).enabled = True
    fraBody(1).enabled = True
    cmdAddSave.Caption = "Add"
    cmdCancel.Visible = False
    txtExamID.Locked = False
    displayExams
    ClearItems
End If
End Sub

Private Sub cmdCancel_Click()
    fraBody(0).enabled = True
    fraBody(2).enabled = True
    fraBody(1).enabled = True
    cmdAddSave.Caption = "Add"
    cmdCancel.Visible = False
    txtExamID.SetFocus
    ClearItems
    txtExamID.Locked = False
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdCopyFrom_Click()
Dim ctr As Integer
Dim totalcount As Integer
Dim rstCopy As ADODB.Recordset
Dim rstTrans As ADODB.Recordset
yClassForms.showSearchCode 2, "", , "Select Classification to copy from...", , , mInstrumentID
Set rstCopy = myConnection.Execute("Select * from tbLabClassExams where classid = '" & yClassForms.LastsearchID & "' and InstrumentID = '" & mInstrumentID & "'")
If rstCopy.RecordCount > 0 Then
    rstCopy.MoveFirst
    For ctr = 1 To rstCopy.RecordCount
        Set rstTrans = myConnection.Execute("Select * from tbLabClassExams where ClassID = '" & txtClassID.text & "' and InstrumentID = '" & mInstrumentID & "' and ExamID = '" & rstCopy.Fields("ExamID").Value & "'")
        If rstTrans.RecordCount = 0 Then
            myConnection.Execute "Insert into tblabclassexams (InstrumentID, ClassID, ExamID, RangeUp, RangeDown, RangeUnit, Display, Active, RangeUpSI, RangeDownSI, RangeUnitSI, DisplaySI )" & _
                        "Select '" & mInstrumentID & "','" & txtClassID.text & "','" & rstCopy.Fields("ExamID").Value & "'," & rstCopy.Fields("RangeUP").Value & "," & rstCopy.Fields("RangeDown").Value & ",'" & rstCopy.Fields("RangeUnit").Value & "','" & rstCopy.Fields("Display").Value & "'," & IIf(rstCopy.Fields("Active").Value = True, "1", "0") & "," & rstCopy.Fields("RangeUPSI").Value & "," & rstCopy.Fields("RangeDownSI").Value & ",'" & rstCopy.Fields("RangeUnitSI").Value & "','" & rstCopy.Fields("DisplaySI").Value & "'"
                        '"Select '" & InstrumentID & "','" & txtClassID.Text & "','" & txtExamID.Text & "'," & txtHighRange.Text & "," & txtLowRange.Text & ",'" & txtUnit.Text & "','" & txtDisplayName.Text & "',TRUE," & txtHighRangeSI.Text & "," & txtLowRangeSI.Text & ",'" & txtUnitSI.Text & "','" & txtDisplayNameSI.Text & "'")
        End If
        rstCopy.MoveNext
    Next ctr
    txtClassName_Change
Else
    MsgBox "No record to copy...", , App.ProductName
End If
End Sub

Private Sub cmdDeleteItems_Click()
If MsgBox("Are you sure you want to delete all items in this classification?", vbYesNo + vbQuestion + vbDefaultButton2, App.ProductName) = vbYes Then
    myConnection.Execute "sp_LabClassValues_Delete '" & yUserID & "','" & mInstrumentID & "','" & txtClassID.text & "'"
    txtClassName_Change
    displayExams
End If
End Sub

Private Sub cmdMiscPrint_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Shift = 3 Then
        yClassForms.ShowMiscReportSettings Me.name, Me.cmdMiscPrint.name, yUserID, FormParam
    ElseIf Shift = 0 Then
        yClassForms.ShowMiscReport Me.name, Me.cmdMiscPrint.name, FormParam, FormValue
    End If
End Sub

Private Sub cmdOpenClass_Click()
    yClassForms.showClassifications mInstrumentID, yUserID
    FillCboClassName
End Sub

Private Sub cmdPrint_Click()
    If Len(Trim(txtClassName.Caption)) > 0 Then
        OpenMainReport App.Path & "\reports\normalvalues_01.rpt", mInstrumentID, txtClassID.text, txtClassName.Caption
        'ShowReportViewer False, "Result Print Preview", False
    End If
End Sub

Private Sub Command1_Click()
    mInstrumentID = yClassForms.SelectInstrument
    txtInstrumentID.text = mInstrumentID
    FillCboClassName
End Sub



Private Sub Form_Activate()
If Len(Trim(mInstrumentID)) = 0 Then
    Unload Me
End If
End Sub

Private Sub Form_Load()
setFormColors Me
    mInstrumentID = yClassForms.SelectInstrument
    txtInstrumentID.text = mInstrumentID
    FillCboClassName
    cmdMiscPrint.enabled = msfgResult.Visible
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set rstData = rstData
End Sub

Private Sub msfgResult_DblClick()
    fraBody(0).enabled = False
    fraBody(2).enabled = False
    fraBody(1).enabled = True
    txtExamID.SetFocus
    cmdAddSave.Caption = "Update"
    cmdCancel.Visible = True
    SetDetails
    txtExamID.Locked = True
    cmdAddSave.enabled = True
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete And Shift = 1 Then
    myConnection.Execute ("Update tbLabClassExams set Active = 0 where InstrumentID = '" & mInstrumentID & "' and ClassID = '" & txtClassID.text & "' and ExamID = '" & msfgResult.TextMatrix(msfgResult.row, 11) & "'")
    displayExams
    SetEnabledItems msfgResult.row
End If
If KeyCode = vbKeyInsert And Shift = 1 Then
    myConnection.Execute ("Update tbLabClassExams set Active = 1 where InstrumentID = '" & mInstrumentID & "' and ClassID = '" & txtClassID.text & "' and ExamID = '" & msfgResult.TextMatrix(msfgResult.row, 11) & "'")
    displayExams
    SetEnabledItems msfgResult.row
End If
End Sub

Private Sub txtClassID_Change()
    txtClassName.Caption = ""
    fraBody(1).enabled = False
    msfgResult.Visible = False
    lblStatus.Visible = False
    ClearItems
End Sub

Private Sub txtClassID_GotFocus()
    highLight
End Sub

Private Sub txtClassID_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    yClassForms.showSearchCode 2, txtClassID.text, , , , , mInstrumentID
    txtClassID.text = yClassForms.LastsearchID
    txtClassName.Caption = yClassForms.LastSearchName
    If Len(Trim(txtClassName.Caption)) > 0 Then
        displayExams
'        cmdAddSave.Enabled = True
    Else
'        cmdAddSave.Enabled = False
    End If
End If
End Sub

Private Sub txtClassID_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtClassName_Change()
    If Len(Trim(txtClassName.Caption)) > 0 Then
        displayExams
'        cmdAddSave.Enabled = True
        fraBody(1).enabled = True
    Else
'        cmdAddSave.Enabled = False
        fraBody(1).enabled = False
    End If
End Sub

Private Sub txtDisplayName_GotFocus()
    highLight
End Sub

Private Sub txtDisplayName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtDisplayNameSI_GotFocus()
    highLight
End Sub

Private Sub txtDisplayNameSI_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtExamID_Change()
    txtExamName.Caption = ""
    cmdAddSave.enabled = False
    txtHighRange.text = ""
    txtLowRange.text = ""
    txtUnit.text = ""
    txtDisplayName.text = ""
    txtCriticalLow.text = ""
    txtCriticalHigh.text = ""
End Sub

Private Sub txtExamID_GotFocus()
highLight
End Sub

Private Sub txtExamID_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    yClassForms.showSearchCode 3, txtExamID.text, , , , , mInstrumentID
    txtExamID.text = yClassForms.LastsearchID
    txtExamName.Caption = yClassForms.LastSearchName
End If
End Sub

Private Sub txtExamID_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtExamName_Change()
If cmdAddSave.Caption = "Add" Then
    If rstData.RecordCount > 0 Then
        rstData.MoveFirst
        rstData.Find "ExamID = '" & txtExamID.text & "'"
        If rstData.EOF Then
            cmdAddSave.enabled = True
        Else
            MsgBox "Exam Already exists!", vbOKOnly + vbInformation, "Exam Check"
            txtExamID.SetFocus
            highLight
            cmdAddSave.enabled = False
        End If
    Else
        cmdAddSave.enabled = True
    End If
'    If Len(Trim(cmdAddSave.Caption)) = 0 Then cmdAddSave.Enabled = False
End If
End Sub

Private Sub txtHighRange_Change()
    txtDisplayName.text = (txtLowRange.text & " - " & txtHighRange.text)
End Sub

Private Sub txtHighRange_GotFocus()
    highLight
End Sub

Private Sub txtHighRange_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtHighRange_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If InStr(1, "1234567890-.", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtHighRangeSI_Change()
    txtDisplayNameSI.text = txtLowRangeSI.text & " - " & txtHighRangeSI.text
End Sub

Private Sub txtHighRangeSI_GotFocus()
    highLight
End Sub

Private Sub txtHighRangeSI_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtHighRangeSI_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If InStr(1, "1234567890-.", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub


Private Sub txtInstrumentID_Change()
    txtClassID.text = ""
End Sub

Private Sub txtLowRange_Change()
     txtDisplayName.text = txtLowRange.text & " - " & txtHighRange.text
End Sub

Private Sub txtLowRange_GotFocus()
    highLight
End Sub

Private Sub txtLowRange_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtLowRange_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If InStr(1, "1234567890-.", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtLowRangeSI_Change()
    txtDisplayNameSI.text = txtLowRangeSI.text & " - " & txtHighRangeSI.text
End Sub

Private Sub txtLowRangeSI_GotFocus()
    highLight
End Sub

Private Sub txtLowRangeSI_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtLowRangeSI_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If InStr(1, "1234567890-.", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtUnit_Change()
    'txtDisplayName.Text = txtLowRange.Text & " - " & txtHighRange.Text & " " & txtUnit.Text
End Sub

Private Sub txtUnit_GotFocus()
    highLight
End Sub

Private Sub txtUnit_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub ClearItems()
txtExamID.text = ""
txtHighRange.text = ""
txtLowRange.text = ""
txtUnit.text = ""
txtDisplayName.text = ""
txtHighRangeSI.text = ""
txtLowRangeSI.text = ""
txtUnitSI.text = ""
txtDisplayNameSI.text = ""
txtCriticalLow.text = ""
txtCriticalHigh.text = ""
End Sub

Private Sub displayExams()
SetGrid
With msfgResult
    Set rstData = myConnection.Execute("sp_DisplayClassItems '" & mInstrumentID & "','" & txtClassID.text & "'")
    If rstData.RecordCount > 0 Then
        Set .DataSource = rstData
        lblStatus.Visible = True
        .Visible = True
        SetEnabledItems .row
    Else
        lblStatus.Visible = False
        .Visible = False
    End If
End With
cmdMiscPrint.enabled = msfgResult.Visible
SetFormValue
End Sub

Private Sub SetEnabledItems(mCurrentRow As Integer)
Dim ctr As Integer
Dim ctr2 As Integer
With msfgResult
.Redraw = False
    For ctr = 1 To .Rows - 1
        .row = ctr
        For ctr2 = 1 To .Cols - 1
            .Col = ctr2
            If .TextMatrix(ctr, 10) = "True" Then
                .CellBackColor = vbWhite
                .CellForeColor = vbBlack
            Else
                .CellBackColor = &HC0C0C0
                .CellForeColor = vbBlack
            End If
        Next ctr2
    Next ctr
.row = mCurrentRow
.Redraw = True
End With
End Sub

Private Sub SetGrid()
With msfgResult
    .ColWidth(0) = .Width * 0.05 - (5 * 3)
    .ColWidth(1) = .Width * 0.25 - (25 * 3)
    .ColWidth(2) = .Width * 0.15 - (20 * 3)
    .ColWidth(3) = .Width * 0.15 - (20 * 3)
    .ColWidth(4) = .Width * 0.1 - (15 * 3)
    .ColWidth(5) = .Width * 0.1 - (15 * 3)
    .ColWidth(6) = .Width * 0.2 - (20 * 3)
    .ColWidth(7) = .Width * 0.2 - (20 * 3)
    .ColWidth(8) = .Width * 0.15 - (15 * 3)
    .ColWidth(9) = .Width * 0.15 - (15 * 3)
    .ColWidth(10) = .Width * 0.1 - (15 * 3)

'    .ColWidth(7) = 0
'    .ColWidth(8) = 0
'    .ColWidth(9) = 0
'    .ColWidth(10) = 0
End With
End Sub

Private Sub SetDetails()
With msfgResult
    txtExamID.text = .TextMatrix(.row, 11)
    txtHighRange.text = Trim(.TextMatrix(.row, 3))
    txtLowRange.text = Trim(.TextMatrix(.row, 2))
    txtUnit.text = Trim(.TextMatrix(.row, 4))
    txtDisplayName.text = Trim(.TextMatrix(.row, 5))
    
    txtHighRangeSI.text = Trim(.TextMatrix(.row, 7))
    txtLowRangeSI.text = Trim(.TextMatrix(.row, 6))
    txtUnitSI.text = Trim(.TextMatrix(.row, 8))
    txtDisplayNameSI.text = Trim(.TextMatrix(.row, 9))
    If .Cols > 13 Then
        txtCriticalLow.text = Trim(.TextMatrix(.row, 13))
        txtCriticalHigh.text = Trim(.TextMatrix(.row, 14))
    End If
    txtExamName.Caption = yClassForms.showSearchCode(3, txtExamID.text, , , , , mInstrumentID)
    
End With
End Sub

Private Sub txtUnitSI_GotFocus()
    highLight
End Sub

Private Sub txtUnitSI_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub FillCboClassName()
Dim rstTemp As ADODB.Recordset
cboClass.Clear
cboClassID.Clear
Set rstTemp = myConnection.Execute("sp_GetNValuesClass '" & mInstrumentID & "'")
With rstTemp
    If .RecordCount > 0 Then
        .MoveFirst
        Do While Not .EOF
            cboClass.AddItem rstTemp.Fields("ClassName").Value & ""
            cboClassID.AddItem rstTemp.Fields("ClassID").Value & ""
            .MoveNext
        Loop
    End If
End With
End Sub

Public Property Let wUserID(ByVal vNewValue As String)
    yUserID = vNewValue
End Property
