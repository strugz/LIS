VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmResultEntry2 
   BackColor       =   &H00404040&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Result Entry and Verification"
   ClientHeight    =   10890
   ClientLeft      =   1080
   ClientTop       =   480
   ClientWidth     =   18285
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10890
   ScaleWidth      =   18285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ListView lvwCheckValues 
      Height          =   1125
      Left            =   5340
      TabIndex        =   65
      Top             =   6660
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   1984
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      HideColumnHeaders=   -1  'True
      Checkboxes      =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   12640511
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.PictureBox picCustomForms 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   765
      Left            =   7740
      ScaleHeight     =   765
      ScaleWidth      =   6975
      TabIndex        =   59
      Top             =   6630
      Visible         =   0   'False
      Width           =   6975
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BorderStyle     =   0  'None
         FillColor       =   &H8000000F&
         ForeColor       =   &H8000000F&
         Height          =   500
         Left            =   0
         Picture         =   "frmResultEntry2.frx":0000
         ScaleHeight     =   495
         ScaleMode       =   0  'User
         ScaleWidth      =   412.5
         TabIndex        =   64
         Top             =   0
         Width           =   500
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BorderStyle     =   0  'None
         FillColor       =   &H8000000F&
         ForeColor       =   &H8000000F&
         Height          =   500
         Left            =   480
         Picture         =   "frmResultEntry2.frx":05EA
         ScaleHeight     =   495
         ScaleMode       =   0  'User
         ScaleWidth      =   412.5
         TabIndex        =   63
         Top             =   0
         Width           =   500
      End
      Begin VB.CommandButton cmdCF 
         Caption         =   "EDIT DATA ENTRY"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   1140
         TabIndex        =   62
         Top             =   120
         Visible         =   0   'False
         Width           =   2265
      End
      Begin VB.CommandButton cmdDeleteCF 
         Caption         =   "CLEAR DATA ENTRY"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   3870
         MaskColor       =   &H8000000F&
         TabIndex        =   61
         Top             =   60
         Width           =   2385
      End
      Begin VB.Label lblCFcaption 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FORM BUILDER"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   100
         TabIndex        =   60
         Top             =   270
         Width           =   1665
      End
   End
   Begin VB.ComboBox cboPathologist2 
      Height          =   330
      Left            =   750
      Style           =   2  'Dropdown List
      TabIndex        =   53
      Top             =   3120
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.ListBox lstTemplate 
      Height          =   270
      Left            =   5070
      TabIndex        =   51
      Top             =   3360
      Visible         =   0   'False
      Width           =   1785
   End
   Begin VB.PictureBox picLock 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      ForeColor       =   &H80000008&
      Height          =   825
      Left            =   10200
      ScaleHeight     =   795
      ScaleWidth      =   3375
      TabIndex        =   17
      Top             =   9600
      Visible         =   0   'False
      Width           =   3405
      Begin VB.Label lblLock 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Locked. Sample is already opened by another user."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2190
         TabIndex        =   18
         Top             =   180
         Width           =   11505
      End
   End
   Begin VB.TextBox HighlightArrow 
      Alignment       =   2  'Center
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   12
         Charset         =   2
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      Locked          =   -1  'True
      MousePointer    =   1  'Arrow
      TabIndex        =   50
      Text            =   "4"
      Top             =   1350
      Visible         =   0   'False
      Width           =   885
   End
   Begin VB.VScrollBar VScroll 
      Enabled         =   0   'False
      Height          =   2115
      Left            =   10830
      TabIndex        =   49
      Top             =   3420
      Width           =   315
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResultOrg 
      Height          =   1425
      Left            =   5430
      TabIndex        =   48
      Top             =   4290
      Visible         =   0   'False
      Width           =   1485
      _ExtentX        =   2619
      _ExtentY        =   2514
      _Version        =   393216
      FixedCols       =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin RichTextLib.RichTextBox txtEntryStrSmall 
      Height          =   285
      Left            =   5520
      TabIndex        =   47
      Top             =   5940
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
      _ExtentY        =   503
      _Version        =   393217
      BackColor       =   12640511
      BorderStyle     =   0
      Enabled         =   -1  'True
      ScrollBars      =   2
      MaxLength       =   50
      Appearance      =   0
      TextRTF         =   $"frmResultEntry2.frx":0BD8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame ftContainer 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      Height          =   3525
      Left            =   7140
      TabIndex        =   40
      Top             =   1440
      Visible         =   0   'False
      Width           =   8865
      Begin MSComctlLib.Toolbar tbrEdit 
         Height          =   330
         Left            =   30
         TabIndex        =   66
         Top             =   420
         Visible         =   0   'False
         Width           =   4965
         _ExtentX        =   8758
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
         ToolTips        =   0   'False
         AllowCustomize  =   0   'False
         Wrappable       =   0   'False
         Appearance      =   1
         Style           =   1
         ImageList       =   "imlToolbarIcons"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   13
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.Visible         =   0   'False
               Key             =   "Save"
               Object.ToolTipText     =   "Save"
               ImageKey        =   "Save"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.Visible         =   0   'False
               Style           =   3
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.Visible         =   0   'False
               Key             =   "Redo"
               Object.ToolTipText     =   "Redo"
               ImageKey        =   "Redo"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.Visible         =   0   'False
               Key             =   "Undo"
               Object.ToolTipText     =   "Undo"
               ImageKey        =   "Undo"
            EndProperty
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Object.Visible         =   0   'False
               Style           =   3
            EndProperty
            BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "Bold"
               Object.ToolTipText     =   "Bold"
               ImageKey        =   "Bold"
            EndProperty
            BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "Italic"
               Object.ToolTipText     =   "Italic"
               ImageKey        =   "Italic"
            EndProperty
            BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "Underline"
               Object.ToolTipText     =   "Underline"
               ImageKey        =   "Underline"
            EndProperty
            BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
            BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "Align Left"
               Object.ToolTipText     =   "Align Left"
               ImageKey        =   "Align Left"
            EndProperty
            BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "Center"
               Object.ToolTipText     =   "Center"
               ImageKey        =   "Center"
            EndProperty
            BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "Align Right"
               Object.ToolTipText     =   "Align Right"
               ImageKey        =   "Align Right"
            EndProperty
            BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Style           =   3
            EndProperty
         EndProperty
      End
      Begin RichTextLib.RichTextBox txtEntryStrOrg 
         Height          =   945
         Left            =   4110
         TabIndex        =   46
         Top             =   1590
         Visible         =   0   'False
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   1667
         _Version        =   393217
         Enabled         =   -1  'True
         Appearance      =   0
         TextRTF         =   $"frmResultEntry2.frx":0C4F
      End
      Begin VB.CommandButton cmdResize 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   12
            Charset         =   2
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   60
         TabIndex        =   44
         Top             =   3150
         Width           =   345
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         Height          =   345
         Left            =   3390
         TabIndex        =   43
         Top             =   3150
         Width           =   1185
      End
      Begin VB.CommandButton cmdDone 
         Caption         =   "Done"
         Height          =   345
         Left            =   4620
         TabIndex        =   42
         Top             =   3150
         Width           =   1185
      End
      Begin RichTextLib.RichTextBox txtEntryStr 
         Height          =   1545
         Left            =   120
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   810
         Visible         =   0   'False
         Width           =   5745
         _ExtentX        =   10134
         _ExtentY        =   2725
         _Version        =   393217
         BackColor       =   16777215
         BorderStyle     =   0
         ScrollBars      =   2
         Appearance      =   0
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"frmResultEntry2.frx":0CD1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         Caption         =   "Title"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   30
         TabIndex        =   45
         Top             =   30
         Visible         =   0   'False
         Width           =   5775
      End
   End
   Begin MSComCtl2.DTPicker dtpDateSelection 
      Height          =   345
      Left            =   4170
      TabIndex        =   36
      Top             =   10470
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   609
      _Version        =   393216
      CheckBox        =   -1  'True
      Format          =   137560065
      CurrentDate     =   41928
   End
   Begin VB.TextBox txtString 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      Height          =   300
      Left            =   1500
      MaxLength       =   50
      TabIndex        =   39
      Top             =   10950
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.ComboBox cboSelection 
      Height          =   330
      Left            =   1500
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   10590
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.ComboBox cboUsers 
      Height          =   330
      Left            =   1470
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Top             =   10230
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.TextBox txtSpecimenRemarks 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      Height          =   300
      Left            =   420
      MaxLength       =   255
      TabIndex        =   35
      Top             =   9360
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboSpecimenStatus 
      Height          =   330
      ItemData        =   "frmResultEntry2.frx":0D55
      Left            =   990
      List            =   "frmResultEntry2.frx":0D5F
      Style           =   2  'Dropdown List
      TabIndex        =   33
      Top             =   4830
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.PictureBox picSupplementaryNavi 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   380
      Left            =   960
      ScaleHeight     =   345
      ScaleWidth      =   4815
      TabIndex        =   26
      Top             =   1470
      Visible         =   0   'False
      Width           =   4845
      Begin VB.CommandButton cmdResultForward 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   12
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4200
         TabIndex        =   32
         Top             =   0
         Width           =   600
      End
      Begin VB.CommandButton cmdResultBack 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Webdings"
            Size            =   12
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   0
         TabIndex        =   31
         Top             =   0
         Width           =   600
      End
      Begin VB.Label lblRow 
         Caption         =   "0"
         Height          =   225
         Left            =   660
         TabIndex        =   52
         Top             =   60
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblSupplementary 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Final Result"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   0
         Left            =   60
         TabIndex        =   27
         Top             =   30
         Width           =   4725
      End
   End
   Begin VB.TextBox Text1 
      Height          =   345
      Left            =   5010
      MultiLine       =   -1  'True
      TabIndex        =   24
      Top             =   3750
      Visible         =   0   'False
      Width           =   1665
   End
   Begin VB.ComboBox cboNormalValues 
      Height          =   315
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   23
      Top             =   4410
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.Frame fraPrevious 
      BorderStyle     =   0  'None
      Caption         =   "PREVIOUS RESULT(S)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   8400
      TabIndex        =   19
      Top             =   5370
      Visible         =   0   'False
      Width           =   8535
      Begin HostForms2_SA.Graph gphPrevious 
         Height          =   2325
         Left            =   1110
         TabIndex        =   67
         Top             =   600
         Width           =   5805
         _ExtentX        =   10239
         _ExtentY        =   4101
         State           =   "frmResultEntry2.frx":0D73
      End
      Begin VB.TextBox txtExamID 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   330
         Locked          =   -1  'True
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1890
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.CommandButton cmdHidePrevious 
         Caption         =   "Hide Previous Result"
         Height          =   345
         Left            =   120
         TabIndex        =   20
         Top             =   1020
         Visible         =   0   'False
         Width           =   2025
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgPrevious 
         Height          =   1395
         Left            =   1920
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   660
         Visible         =   0   'False
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   2461
         _Version        =   393216
         BackColor       =   16777215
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
      Begin VB.PictureBox picHeader 
         Appearance      =   0  'Flat
         BackColor       =   &H00404040&
         ForeColor       =   &H80000008&
         Height          =   555
         Left            =   0
         ScaleHeight     =   525
         ScaleWidth      =   4665
         TabIndex        =   57
         Top             =   0
         Width           =   4695
         Begin VB.Label lblPreviousTitle 
            BackColor       =   &H00808080&
            BackStyle       =   0  'Transparent
            Caption         =   "PREVIOUS RESULT"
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
            Height          =   300
            Left            =   120
            TabIndex        =   58
            Top             =   120
            Width           =   3375
         End
      End
   End
   Begin VB.ComboBox cboPathologist 
      Height          =   345
      Left            =   930
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   3990
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.TextBox txtClassID 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5460
      MaxLength       =   8
      TabIndex        =   14
      Top             =   9900
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   525
      Left            =   180
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   9960
      Width           =   1245
   End
   Begin VB.CommandButton cmdStringValue 
      Caption         =   "Enter Result..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4950
      TabIndex        =   12
      Top             =   2910
      Visible         =   0   'False
      Width           =   2025
   End
   Begin MSComctlLib.ImageList imgList 
      Left            =   60
      Top             =   1200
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
            Picture         =   "frmResultEntry2.frx":0E1F
            Key             =   "checkin"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":1210
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":161C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":1A2F
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":1E33
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":21FB
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":264D
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":2A1A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":2DB1
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":3147
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":3514
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":3922
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":3CDB
            Key             =   "preview"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":40BA
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":44BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":4868
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":4C58
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":6932
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":6CCC
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":701E
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":73F0
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbrCommands 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   18285
      _ExtentX        =   32253
      _ExtentY        =   1058
      ButtonWidth     =   2725
      ButtonHeight    =   1005
      ToolTips        =   0   'False
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imgList"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   17
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Check-In"
            Key             =   "checkin"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   ".                             ."
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print Label"
            Key             =   "barcode"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Instrument Result"
            Key             =   "autoresult"
            ImageIndex      =   14
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Enabled         =   0   'False
                  Object.Visible         =   0   'False
                  Text            =   "Manual iResult"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Save"
            Key             =   "save"
            ImageIndex      =   2
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "savepreview"
                  Text            =   "Save / Preview"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print Preview"
            Key             =   "preview"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "print"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Approve and Print"
            Key             =   "approve"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Release Result"
            Key             =   "release"
            ImageIndex      =   21
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Unapprove Result"
            Key             =   "unapprove"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Cancel Specimen"
            Key             =   "cancel"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "close"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sep01"
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&First"
            Key             =   "first"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Previous"
            Key             =   "previous"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Next"
            Key             =   "next"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Last"
            Key             =   "last"
            ImageIndex      =   10
         EndProperty
      EndProperty
      Begin VB.PictureBox PicStatus 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         ForeColor       =   &H80000008&
         Height          =   555
         Left            =   0
         ScaleHeight     =   525
         ScaleWidth      =   1485
         TabIndex        =   54
         Top             =   0
         Width           =   1515
         Begin VB.PictureBox tempPic 
            AutoRedraw      =   -1  'True
            BackColor       =   &H0080FFFF&
            BorderStyle     =   0  'None
            Height          =   465
            Left            =   30
            ScaleHeight     =   465
            ScaleWidth      =   465
            TabIndex        =   56
            Top             =   30
            Width           =   465
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Status"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   510
            TabIndex        =   55
            Top             =   150
            Width           =   1095
            WordWrap        =   -1  'True
         End
      End
   End
   Begin VB.Frame fraBody 
      Caption         =   "Frame1"
      Height          =   2475
      Index           =   0
      Left            =   19920
      TabIndex        =   4
      Top             =   1350
      Visible         =   0   'False
      Width           =   1605
      Begin VB.Label lblText 
         Caption         =   "lblText"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   525
      End
      Begin VB.Label Label1 
         Caption         =   "lblTitle"
         Height          =   240
         Left            =   390
         TabIndex        =   10
         Top             =   1170
         Width           =   885
      End
   End
   Begin VB.Frame fraTitle 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   19890
      TabIndex        =   3
      Top             =   900
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtEntry 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4950
      MaxLength       =   25
      TabIndex        =   1
      Top             =   2580
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboResult 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   4950
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   2250
      Visible         =   0   'False
      Width           =   2055
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   7725
      Left            =   4950
      TabIndex        =   2
      Top             =   690
      Width           =   13035
      _ExtentX        =   22992
      _ExtentY        =   13626
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   10
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      GridColor       =   12632256
      WordWrap        =   -1  'True
      FocusRect       =   0
      HighLight       =   0
      GridLinesFixed  =   1
      SelectionMode   =   1
      MergeCells      =   1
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   10
   End
   Begin RichTextLib.RichTextBox txtRemarks 
      Height          =   645
      Left            =   7650
      TabIndex        =   6
      Top             =   8730
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   1138
      _Version        =   393217
      ScrollBars      =   2
      Appearance      =   0
      TextRTF         =   $"frmResultEntry2.frx":778A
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgSampleDetails 
      Height          =   1275
      Left            =   30
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   7800
      Width           =   4845
      _ExtentX        =   8546
      _ExtentY        =   2249
      _Version        =   393216
      Rows            =   5
      Cols            =   3
      FixedRows       =   0
      FixedCols       =   0
      BackColorFixed  =   12615680
      GridColor       =   12632256
      FocusRect       =   0
      HighLight       =   0
      GridLines       =   0
      GridLinesFixed  =   0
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
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.PictureBox picPatientDemo 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7095
      Left            =   0
      ScaleHeight     =   7095
      ScaleWidth      =   4905
      TabIndex        =   28
      Top             =   660
      Width           =   4905
      Begin MSComctlLib.ImageList imgImages2 
         Left            =   90
         Top             =   1380
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   16777215
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   19
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":7801
               Key             =   "newrequest"
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":7BFB
               Key             =   "checkin"
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":801F
               Key             =   "ongoing"
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":8444
               Key             =   "ready"
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":8848
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":8C50
               Key             =   "new"
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":904C
               Key             =   "printed"
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":946B
               Key             =   "saved"
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":987E
               Key             =   "unapprove"
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":9C70
               Key             =   "cancel"
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":A00A
               Key             =   "canceloverlay"
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":A3A4
               Key             =   "supp1"
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":A73E
               Key             =   "supp2"
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":AAD8
               Key             =   "supp3"
            EndProperty
            BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":AE72
               Key             =   ""
            EndProperty
            BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":B20C
               Key             =   ""
            EndProperty
            BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":B5A6
               Key             =   ""
            EndProperty
            BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":B940
               Key             =   "checkinloc"
            EndProperty
            BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmResultEntry2.frx":BC92
               Key             =   "hold"
            EndProperty
         EndProperty
      End
      Begin VB.TextBox txtSampleID 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Height          =   300
         Left            =   1290
         Locked          =   -1  'True
         MaxLength       =   15
         TabIndex        =   34
         Top             =   2820
         Visible         =   0   'False
         Width           =   2025
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgPatientInfo 
         Height          =   6495
         Left            =   30
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   300
         Width           =   4845
         _ExtentX        =   8546
         _ExtentY        =   11456
         _Version        =   393216
         BackColor       =   -2147483633
         FixedRows       =   0
         FixedCols       =   0
         BackColorFixed  =   12615680
         GridColor       =   12632256
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         HighLight       =   0
         GridLines       =   0
         GridLinesFixed  =   1
         ScrollBars      =   2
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
      Begin VB.VScrollBar vscPDemoScroll 
         Height          =   7035
         Left            =   30
         Max             =   0
         TabIndex        =   29
         Top             =   30
         Width           =   4845
      End
   End
   Begin MSComctlLib.ImageList imlToolbarIcons 
      Left            =   8535
      Top             =   5205
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C02C
            Key             =   "Save"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C13E
            Key             =   "Redo"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C250
            Key             =   "Undo"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C362
            Key             =   "Bold"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C474
            Key             =   "Italic"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C586
            Key             =   "Underline"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C698
            Key             =   "Align Left"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C7AA
            Key             =   "Center"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmResultEntry2.frx":C8BC
            Key             =   "Align Right"
         EndProperty
      EndProperty
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H0080FF80&
      FillStyle       =   0  'Solid
      Height          =   405
      Left            =   3750
      Top             =   9510
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label lblClassName 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   315
      Left            =   5940
      TabIndex        =   15
      Top             =   9900
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Label lblRemarks 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "REMARKS:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   7650
      TabIndex        =   9
      Top             =   8430
      Width           =   10275
   End
   Begin VB.Label lblTextDiff 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H000000C0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Differential Count Total:"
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
      Height          =   300
      Left            =   4890
      TabIndex        =   8
      Top             =   8430
      Width           =   2745
   End
   Begin VB.Label lblDiff 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   570
      Left            =   4890
      TabIndex        =   7
      Top             =   8730
      Width           =   2745
   End
   Begin VB.Menu mnuFile 
      Caption         =   "Commands"
      Begin VB.Menu mnuCheckIn 
         Caption         =   "Check-In"
         Shortcut        =   ^I
      End
      Begin VB.Menu mnuPrintLabel 
         Caption         =   "Print Label"
         Shortcut        =   ^B
      End
      Begin VB.Menu mnuInstrumentResult 
         Caption         =   "Instrument Result"
         Shortcut        =   ^R
      End
      Begin VB.Menu mnuSave 
         Caption         =   "Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuSavePreview 
         Caption         =   "Save / Preview"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPreview 
         Caption         =   "Print Preview"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuPrint 
         Caption         =   "Print Report"
         Shortcut        =   ^T
      End
      Begin VB.Menu mnuApprove 
         Caption         =   "Approve and Print"
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuUnapprove 
         Caption         =   "Unapprove"
         Shortcut        =   ^U
      End
      Begin VB.Menu mnuSep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuTestRequest 
         Caption         =   "View Test Request"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuEditReq 
         Caption         =   "Edit Request"
         Shortcut        =   ^E
      End
      Begin VB.Menu mnuSep02 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "Close"
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu mnuStatus 
      Caption         =   "Status Menu"
      Begin VB.Menu mnuStatus1 
         Caption         =   "View Request Status"
         Shortcut        =   {F1}
      End
   End
End
Attribute VB_Name = "frmResultEntry2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstPatient As ADODB.Recordset
Dim rstSettings As ADODB.Recordset
Dim rstADFsettings As ADODB.Recordset
Dim rstSetReq As ADODB.Recordset
Dim rstClass As ADODB.Recordset
Dim yUserID As String
Dim yUserName As String
Dim yUserRights As String
Dim ySampleDetails As String
Dim ySpecimen As String
Dim ySectionID As String
Dim ySampleID As String
Dim yInstrumentID As String
Dim ySectionCode As String
Dim ySupplementary As String
Dim arrSampleDetails() As String
Dim arrSampleDetails2() As String
Dim SampleCount As Long
Dim CurrentCount As Long
Dim yClassForms As New ClassForms
Dim OpenResult As Boolean
Dim InstrumentResultsUsed As String
Dim myReport As String
Dim mShowSI As String
Dim MouseX As Integer
Dim MouseY As Integer
Private ShowPrintCopy As Boolean
Private LoadOnce As Boolean
Private PrevRow As Integer
Private CurrRow As Integer
Private AutoUnload As Boolean
Private CapIresult As String
Private CapApprove As String
Private CapRelease As String
Private cboStopLoad As Boolean
Private BypassFocus As Boolean
Private CbDropdown As Boolean
Dim ArrGrid() As String
Dim HighLighting As Boolean
Dim freeDelete As Boolean
Dim AutoRelease As String
Private CustomForms As Object
Private ftxFormatted As Boolean
Private HighlightBack As Long
Private HighlightText As Long

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    On Error Resume Next
    Select Case Button.Key
        Case "Save"
            'ToDo: Add 'Save' button code.
            MsgBox "Add 'Save' button code."
        Case "Redo"
            'ToDo: Add 'Redo' button code.
            MsgBox "Add 'Redo' button code."
        Case "Undo"
            'ToDo: Add 'Undo' button code.
            MsgBox "Add 'Undo' button code."
        Case "Bold"
            'ToDo: Add 'Bold' button code.
            MsgBox "Add 'Bold' button code."
        Case "Italic"
            'ToDo: Add 'Italic' button code.
            MsgBox "Add 'Italic' button code."
        Case "Underline"
            'ToDo: Add 'Underline' button code.
            MsgBox "Add 'Underline' button code."
        Case "Align Left"
            'ToDo: Add 'Align Left' button code.
            MsgBox "Add 'Align Left' button code."
        Case "Center"
            'ToDo: Add 'Center' button code.
            MsgBox "Add 'Center' button code."
        Case "Align Right"
            'ToDo: Add 'Align Right' button code.
            MsgBox "Add 'Align Right' button code."
    End Select
End Sub


Private Function getDefaultSectionReport(Optional GetSampleIDReport As Boolean = False) As String
Dim rstReport As ADODB.Recordset
Dim tempStr As String
tempStr = ""
If GetSampleIDReport Then
    Set rstReport = myConnection.Execute("sp_GetDefaultReport '" & msfgPatientInfo.TextMatrix(2, 1) & "'")
    If rstReport.RecordCount > 0 Then
        rstReport.MoveFirst
        tempStr = rstReport.Fields("DefaultReport").Value & ""
    Else
        tempStr = GetSetting("HostForms2_SA", "Settings", "ReportForm", "")
    End If
End If
If Len(Trim(tempStr)) = 0 Then
    Set rstReport = myConnection.Execute("Select * from tblabinstruments where InstrumentID = '" & yInstrumentID & "' and SectionCode = '" & ySectionCode & "'")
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

Private Sub cboNormalValues_Change()
    cboNormalValues_Click
End Sub

Private Sub cboNormalValues_Click()
If Not cboStopLoad Then
    msfgSampleDetails.TextMatrix(3, 1) = cboNormalValues.text
    msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgSampleDetails.TextMatrix(3, 1), "1")
    setComputedValue
    setSIvalues
    Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgSampleDetails.TextMatrix(3, 2) & "'")
    setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
    If fraPrevious.Visible Then
        SetGraphData Val(txtEntry.text), msfgResult.TextMatrix(CurrRow, 4)
    End If
End If
End Sub

Private Sub cboNormalValues_LostFocus()
    cboNormalValues.Visible = False
End Sub

Private Sub cboPathologist_Change()
    msfgSampleDetails.TextMatrix(4, 1) = cboPathologist.text
End Sub

Private Sub cboPathologist_Click()
    msfgSampleDetails.TextMatrix(4, 1) = cboPathologist.text
End Sub

Private Sub cboPathologist_LostFocus()
    cboPathologist.Visible = False
End Sub

Private Sub cboPathologist2_Change()
    cboPathologist2_Click
End Sub

Private Sub cboPathologist2_Click()
    msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = cboPathologist2.text
End Sub

Private Sub cboResult_Change()
    With msfgResult
          .TextMatrix(Val(lblRow.Caption), 3) = cboResult.text
    End With
End Sub

Private Sub cboResult_Click()
    cboResult_Change
End Sub

Private Sub cboResult_DropDown()
    CbDropdown = True
End Sub

Private Sub cboResult_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
If KeyCode = vbKeyReturn Then
    CbDropdown = False
    If Shift = 1 Then
            If .row = .Rows - 1 Then
                .row = .row
            Else
                .row = .row - 1
                msfgResult_EnterCell
            End If
    Else
            If .row = .Rows - 1 Then
                .row = .row
                If txtRemarks.Visible Then txtRemarks.SetFocus
                cboResult.Visible = False
                If fraPrevious.Visible Then fraPrevious.Visible = False
            Else
                .row = .row + 1
                msfgResult_EnterCell
            End If
    End If
    highLight
End If
'If KeyCode = vbKeyF3 Then
'        .TextMatrix(.Row, 0) = yClassForms.showInputBox(.TextMatrix(.Row, 1) & " - String Value", , , .TextMatrix(.Row, 0), 50, , , True)
'        If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then
'            .Col = 0
'            .CellBackColor = .CellForeColor
'        Else
'            .Col = 0
'            .CellBackColor = .BackColorFixed
'        End If
'        .Visible = False
'        .Visible = True
'End If
If Not CbDropdown Then
    If KeyCode = vbKeyDown And Shift = 0 Then
        KeyCode = 0
        If .row = .Rows - 1 Then
            .row = .row
    '        If txtRemarks.Visible Then txtRemarks.SetFocus
    '        txtEntry.Visible = False
        Else
            .row = .row + 1
            msfgResult_EnterCell
        End If
    End If
    If KeyCode = vbKeyUp And Shift = 0 Then
        KeyCode = 0
                If .row = 1 Then
                    .row = .row
                ElseIf .row = .Rows - 1 And .row > 1 Then
                    .row = .row - 1
                    msfgResult_EnterCell
                Else
                    .row = .row - 1
                    msfgResult_EnterCell
                End If
    End If
End If
If KeyCode = vbKeyDelete Then
    cboResult.ListIndex = 0
End If

'If KeyCode = vbKeyLeft And Shift = 1 Then
'    KeyCode = 0
'    If cboResult.ListIndex = 0 Then
'        cboResult.ListIndex = cboResult.ListCount - 1
'    Else
'        cboResult.ListIndex = cboResult.ListIndex - 1
'    End If
'End If
If KeyCode = vbKeyRight And Shift = 2 Then
    If cboResult.text <> .TextMatrix(.row, 3) Then findCboIndex cboResult, .TextMatrix(.row, 3)
    OpenPrevious True
    KeyCode = 0
    Shift = 0
End If
If KeyCode = vbKeyLeft And Shift = 2 Then
    OpenPrevious False
    KeyCode = 0
    Shift = 0
End If
.Col = 3
End With
End Sub

Private Sub cboResult_LostFocus()
'    cboResult.Top = -1000
'    cboResult.Left = -1000
End Sub

Private Sub cboSelection_Change()
    cboSelection_Click
End Sub

Private Sub cboSelection_Click()
    msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = cboSelection.text
End Sub

Private Sub cboSpecimenStatus_Change()
    cboSpecimenStatus_Click
End Sub

Private Sub cboSpecimenStatus_Click()
msfgSampleDetails.TextMatrix(1, 1) = cboSpecimenStatus.text
If msfgSampleDetails.TextMatrix(1, 1) = "CANCEL" And Val(msfgSampleDetails.TextMatrix(0, 1)) = 0 Then
    cmdResultForward.enabled = False
    setCommands arrSampleDetails2(1), True
    mnuApprove.enabled = False
    txtEntry.Visible = False
    txtEntryStr.Visible = False
    HideFreeText
    txtEntryStrSmall.Visible = False
    cmdStringValue.Visible = False
    cboResult.Visible = False
    HighLightRow CurrRow, False
    txtRemarks.enabled = False
'    txtSpecimenRemarks.Visible = True
'    msfgSampleDetails.Col = 1
'    msfgSampleDetails.row = 2
'    txtSpecimenRemarks.Width = msfgSampleDetails.CellWidth
'    txtSpecimenRemarks.Height = msfgSampleDetails.CellHeight
'    txtSpecimenRemarks.Top = msfgSampleDetails.CellTop + msfgSampleDetails.Top
'    txtSpecimenRemarks.Left = msfgSampleDetails.CellLeft + msfgSampleDetails.Left
'    txtSpecimenRemarks.SetFocus
    If Len(msfgSampleDetails.TextMatrix(2, 1)) = 0 Then
        tbrCommands.Buttons("cancel").enabled = False
    Else
        tbrCommands.Buttons("cancel").enabled = True
    End If
Else
    If GetSupplementary > 0 Then cmdResultForward.enabled = True
    setCommands arrSampleDetails2(1), False
    setRights arrSampleDetails2(1)
    txtRemarks.enabled = True
End If
End Sub

Private Sub cboSpecimenStatus_LostFocus()
    cboSpecimenStatus.Visible = False
End Sub

Private Sub cboUsers_Change()
    cboUsers_Click
End Sub

Private Sub cboUsers_Click()
    msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = cboUsers.text
End Sub

Private Sub cmdCancel_Click()
txtEntryStr.text = txtEntryStrOrg.text
HideFreeText
msfgResult.enabled = True
End Sub

Private Sub cmdCF_Click()
Dim ctr As Integer
Dim myStr As String
Dim mRow As Integer

On Error GoTo errFound
msfgResult.Redraw = False
    mRow = lblRow.Caption
    myStr = CustomForms.ShowFormBuilder(msfgResult.TextMatrix(lblRow.Caption, 9), , msfgResult.TextMatrix(lblRow.Caption, 21), CFSettings("GET", msfgResult.TextMatrix(lblRow.Caption, 9)), msfgResult.TextMatrix(lblRow.Caption, 24))
    If Len(Trim(msfgResult.TextMatrix(mRow, 21))) > 0 Then
        If Trim(msfgResult.TextMatrix(mRow, 21)) <> Trim(myStr) Then
            RemoveCustomForm msfgResult.TextMatrix(mRow, 21), msfgResult.row
            msfgResult.TextMatrix(mRow, 21) = myStr
            SetCustomForm myStr, mRow
        End If
    Else
        msfgResult.TextMatrix(mRow, 21) = myStr
        SetCustomForm myStr, mRow
    End If
    If Len(Trim(msfgResult.TextMatrix(mRow, 21))) > 0 Then
        cmdDeleteCF.enabled = True
        SetSavedResults
    Else
        cmdDeleteCF.enabled = False
    End If
    msfgResult.row = mRow
errFound:
    If Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description, vbInformation + vbOKOnly, "CF Plugins Error"
    End If
msfgResult.Redraw = True
msfgResult_Click
End Sub

Private Sub LoadSavedCF()
Dim ctr As Integer
Dim mExamNotes As String
Dim mResult As String
Dim rstTemp As ADODB.Recordset
Dim HasCF As Boolean
HasCF = False
With msfgResult
    ctr = 1
    .Redraw = False
    Do While ctr < .Rows
        If .TextMatrix(ctr, 22) = "CF" Then
            If Not HasCF Then HasCF = True
            Set rstTemp = myConnection.Execute("Select ResultText from tbPatientValuesCF where ExamID = '" & .TextMatrix(ctr, 9) & "' and SampleID = '" & msfgPatientInfo.TextMatrix(2, 1) & "'")
            If rstTemp.RecordCount > 0 Then
                mExamNotes = rstTemp.Fields("ResultText").Value & ""
            Else
                mExamNotes = ""
            End If
            If Len(mExamNotes) > 0 Then
                .TextMatrix(ctr, 21) = mExamNotes
                SetCustomForm mExamNotes, ctr
            End If
        End If
        ctr = ctr + 1
    Loop
    .Redraw = True
End With
If HasCF Then
    SetSavedResults
End If
End Sub

Private Sub LoadSavedCV()
Dim ctr As Integer
Dim rstTemp As ADODB.Recordset
Dim mExamNotes As String
With msfgResult
    ctr = 1
    .Redraw = False
    Do While ctr < .Rows
        If .TextMatrix(ctr, 22) = "CV" Then
            Set rstTemp = myConnection.Execute("Select ResultText from tbPatientValuesCF where ExamID = '" & .TextMatrix(ctr, 9) & "' and SampleID = '" & msfgPatientInfo.TextMatrix(2, 1) & "'")
            If rstTemp.RecordCount > 0 Then
                mExamNotes = rstTemp.Fields("ResultText").Value & ""
            Else
                mExamNotes = ""
            End If
            If Len(mExamNotes) > 0 Then
                .TextMatrix(ctr, 21) = mExamNotes
                SetSavedCV mExamNotes, ctr
            End If
        End If
        ctr = ctr + 1
    Loop
    .Redraw = True
End With
End Sub

Private Sub SetSavedCV(mResult As String, mRow)
Dim arrTemp() As String
Dim ctr As Integer
Dim tempvalue As String
tempvalue = ""
If Len(Trim(mResult)) > 0 Then
With msfgResult
    arrTemp = Split(mResult, "|")
    For ctr = 0 To UBound(arrTemp)
        If Left(arrTemp(ctr), 1) = "1" Then
            If Len(Trim(tempvalue)) = 0 Then
                tempvalue = Mid(arrTemp(ctr), 3)
            Else
                tempvalue = tempvalue & ", " & Mid(arrTemp(ctr), 3)
            End If
        End If
    Next ctr
    For ctr = 3 To 8
        .TextMatrix(mRow, ctr) = tempvalue
    Next ctr
    For ctr = 10 To 16
        .TextMatrix(mRow, ctr) = tempvalue
    Next ctr
End With
End If
End Sub

Private Sub SetCustomForm(mForm As String, CurrentRow As Integer)
Dim mStr As String
Dim arrStr1() As String
Dim arrStr2() As String
Dim ArrCount As Integer
Dim ctr As Integer
Dim ctr2 As Integer
Dim StartRow As Integer
Dim LastRow As Integer
Dim profile As String
mStr = mForm
StartRow = CurrentRow + 1
LastRow = msfgResult.Rows

msfgResult.Col = 3
msfgResult.row = CurrentRow
msfgResult.CellFontSize = 8
msfgResult.CellFontBold = False
msfgResult.CellBackColor = vbWhite
msfgResult.CellForeColor = vbBlack

If Len(mStr) > 0 And InStr(1, mStr, "|") Then
'    msfgResult.TextMatrix(CurrentRow, 3) = msfgResult.TextMatrix(CurrentRow, 1)
    If InStr(1, mStr, vbCr) > 0 Then
        arrStr1 = Split(mStr, vbCr)
        ArrCount = UBound(arrStr1)
    Else
        ArrCount = 1
    End If
    msfgResult.Rows = msfgResult.Rows + ArrCount + 1
    msfgResultOrg.Rows = msfgResult.Rows + ArrCount + 1
    For ctr = 0 To ArrCount
        If ArrCount = 0 Then
            arrStr2 = Split(mStr, "|")
        Else
            arrStr2 = Split(arrStr1(ctr), "|")
        End If
        InsertRow msfgResult, CurrentRow + ctr + 1
        With msfgResult
            For ctr2 = 0 To UBound(arrStr2)
                If ctr2 = 3 Then
                    .Col = ctr2
                    .row = CurrentRow + ctr + 1
                    .CellAlignment = 1
                End If
                If ctr2 = 0 Then
                    .TextMatrix(CurrentRow + ctr + 1, ctr2 + 1) = String(5, " ") & Trim(arrStr2(ctr2))
                Else
                    .TextMatrix(CurrentRow + ctr + 1, ctr2 + 1) = Trim(arrStr2(ctr2))
                End If

            Next ctr2


            If .TextMatrix(CurrentRow + ctr + 1, 22) = "SV" Then
                .RowHeight(CurrentRow + ctr + 1) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "SVHEIGHT", "3"))
            ElseIf .TextMatrix(CurrentRow + ctr + 1, 22) = "FT" Then
                .RowHeight(CurrentRow + ctr + 1) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "FTHEIGHT", "5"))
                .MergeRow(CurrentRow + ctr + 1) = True
            ElseIf .TextMatrix(CurrentRow + ctr + 1, 22) = "CV" Then
                .RowHeight(CurrentRow + ctr + 1) = 0
                .MergeRow(CurrentRow + ctr + 1) = True
            Else
                .RowHeight(CurrentRow + ctr + 1) = 315
                If Trim(.TextMatrix(CurrentRow + ctr + 1, 1)) = .TextMatrix(CurrentRow + ctr + 1, 2) And .row <> .Rows - 1 Then
                    .TextMatrix(CurrentRow + ctr + 1, 1) = Trim(.TextMatrix(CurrentRow + ctr + 1, 1))
                    .MergeRow(CurrentRow + ctr + 1) = True
                Else
                    .MergeRow(CurrentRow + ctr + 1) = False
                End If
            End If
            .row = CurrentRow
        End With
    Next ctr
    '-------------------------------
    profile = ""
    ctr = 0
    Do While ctr < ArrCount
        With msfgResult
            If Trim(.TextMatrix(CurrentRow + ctr + 1, 18)) <> profile And Trim(.TextMatrix(CurrentRow + ctr + 1, 18)) <> "99999" Then
                profile = Trim(.TextMatrix(CurrentRow + ctr + 1, 18))
                .Rows = .Rows + 1
                InsertRow msfgResult, CurrentRow + ctr + 1
                ArrCount = ArrCount + 1
                .MergeRow(CurrentRow + ctr + 1) = True
                .RowHeight(CurrentRow + ctr + 1) = 315
                For ctr2 = 1 To .Cols - 1
                    .Col = ctr2
                    .TextMatrix(CurrentRow + ctr + 1, ctr2) = profile
                    .CellFontBold = True
                    .CellFontSize = 8
                    .CellAlignment = 1
                Next ctr2
            End If
        End With
        ctr = ctr + 1
    Loop
End If
msfgResult.Redraw = False
For ctr = 1 To msfgResult.Rows - 1
    If msfgResult.TextMatrix(ctr, 22) = "CF" Then
        msfgResult.row = ctr
        msfgResult.Col = 3
        msfgResult.CellFontSize = 12
        msfgResult.CellFontBold = True
        msfgResult.CellBackColor = vbButtonFace
        msfgResult.CellForeColor = vbButtonText
    End If
Next ctr
msfgResult.row = CurrentRow
msfgResult.Redraw = True
End Sub

Private Sub RemoveCustomForm(mForm As String, CurrentRow As Integer)
Dim mStr As String
Dim arrStr1() As String
Dim arrStr2() As String
Dim ArrCount As Integer
Dim ctr As Integer
Dim ctr2 As Integer
Dim StartRow As Integer
Dim LastRow As Integer
Dim mBackColor As Long
Dim mForeColor As Long
Dim mAllign As Integer
Dim mFontSize As Integer
Dim mFontBold As Integer
Dim mProfile As String
Dim mProfileCount As Integer
mStr = mForm
mProfile = ""
mProfileCount = 0
StartRow = CurrentRow + 1
LastRow = msfgResult.Rows
If Len(mStr) > 0 And InStr(1, mStr, "|") Then
    If InStr(1, mStr, vbCr) > 0 Then
        arrStr1 = Split(mStr, vbCr)
        ArrCount = UBound(arrStr1) + 1
    Else
        arrStr1 = Split(mStr, vbCr)
        ArrCount = 1
    End If
    For ctr = 0 To UBound(arrStr1) - 1
        If Len(Trim(arrStr1(ctr))) > 0 Then
            arrStr2 = Split(arrStr1(ctr), "|")
            If Trim(mProfile) <> Trim(arrStr2(17)) And Trim(arrStr2(17)) <> "99999" Then
                mProfile = Trim(arrStr2(17))
                mProfileCount = mProfileCount + 1
            End If
        End If
    Next ctr
    LastRow = ArrCount + StartRow + mProfileCount
    Do While LastRow < msfgResult.Rows
        With msfgResult
            .row = StartRow
            .Col = 1
            .CellBackColor = .BackColorFixed
            .CellForeColor = .ForeColorFixed
            .Col = 2
            .CellBackColor = .BackColorFixed
            .CellForeColor = .ForeColorFixed
            For ctr = 0 To .Cols - 1
                .Col = ctr
                .row = LastRow
                mBackColor = .CellBackColor
                mForeColor = .CellForeColor
                mAllign = .CellAlignment
                mFontSize = .CellFontSize
                mFontBold = .CellFontBold
                .row = StartRow
                If ctr > 1 Then
                    .CellBackColor = vbWhite
                    .CellForeColor = vbBlack
                Else
                    .CellBackColor = mBackColor
                    .CellForeColor = mForeColor
                End If
                .CellAlignment = mAllign
                .CellFontSize = mFontSize
                .CellFontBold = mFontBold
                .TextMatrix(StartRow, ctr) = .TextMatrix(LastRow, ctr)
            Next ctr
        End With
        msfgResult.RowHeight(StartRow) = msfgResult.RowHeight(LastRow)
        msfgResult.MergeRow(StartRow) = msfgResult.MergeRow(LastRow)
        StartRow = StartRow + 1
        LastRow = LastRow + 1
    Loop
    msfgResult.Rows = msfgResult.Rows - (ArrCount + mProfileCount)
    msfgResult.TextMatrix(CurrentRow, 21) = ""
'    msfgResult.TextMatrix(CurrentRow, 3) = ""
    msfgResult.row = CurrentRow
End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDeleteCF_Click()
Dim mRow As Integer
Dim ctr As Integer
    If MsgBox("Are you sure you want to clear " & msfgResult.TextMatrix(msfgResult.row, 1) & " data entry", vbYesNo + vbQuestion + vbDefaultButton2, "Clear Custom Fields") = vbYes Then
        msfgResult.Redraw = False
        mRow = msfgResult.row
        RemoveCustomForm msfgResult.TextMatrix(msfgResult.row, 21), msfgResult.row
        If Len(Trim(msfgResult.TextMatrix(mRow, 21))) > 0 Then
            cmdDeleteCF.enabled = True
        Else
            cmdDeleteCF.enabled = False
        End If
        For ctr = 1 To msfgResult.Rows - 1
            If msfgResult.TextMatrix(ctr, 22) = "CF" Then
                msfgResult.row = ctr
                msfgResult.Col = 3
                msfgResult.CellFontSize = 12
                msfgResult.CellFontBold = True
                msfgResult.CellBackColor = vbButtonFace
                msfgResult.CellForeColor = vbButtonText
            End If
        Next ctr
        msfgResult.Redraw = True
    End If
msfgResult.row = mRow
msfgResult_Click
End Sub

Private Sub cmdDone_Click()
Dim ctr As Integer
With msfgResult
    If Len(txtEntryStr.text) > 0 Then
        .WordWrap = True
        .TextMatrix(Val(lblRow.Caption), .Col) = txtEntryStr.text
        .TextMatrix(Val(lblRow.Caption), 29) = txtEntryStr.TextRTF
        .Col = 0
        .CellForeColor = .BackColorFixed
        .Col = 3
    Else
        .TextMatrix(Val(lblRow.Caption), .Col) = ""
        .TextMatrix(Val(lblRow.Caption), 29) = ""
    End If
'    .TextMatrix(.row, 0) = txtEntryStr.Text
    txtEntryStrOrg.text = txtEntryStr.text
    If .TextMatrix(Val(lblRow.Caption), 22) = "FT" Then
        .TextMatrix(Val(lblRow.Caption), 3) = .TextMatrix(Val(lblRow.Caption), 3) & " "
        For ctr = 3 To 8
            .TextMatrix(Val(lblRow.Caption), ctr) = .TextMatrix(Val(lblRow.Caption), 3)
        Next ctr
        For ctr = 10 To 16
            .TextMatrix(Val(lblRow.Caption), ctr) = .TextMatrix(Val(lblRow.Caption), 3)
        Next ctr
    End If
    .enabled = True
End With
HideFreeText
End Sub

Private Sub cmdHidePrevious_Click()
    fraPrevious.Visible = False
End Sub

Private Sub cmdResize_Click()
If cmdResize.Caption = "2" Then
    cmdResize.Caption = "1"
    With msfgResult
        .Col = 3
        ResizeFreeText .CellTop + .Top, .CellLeft + .Left, .CellHeight, .CellWidth, ""
    End With
'    txtEntryStr.BackColor = &HC0E0FF
    HighlightArrow.Visible = True
Else
    cmdResize.Caption = "2"
    With msfgResult
        If VScroll.Visible Then
            ResizeFreeText .Top, .Left, .height, .Width - VScroll.Width, .TextMatrix(.row, 1)
        Else
            ResizeFreeText .Top, .Left, .height, .Width, .TextMatrix(.row, 1)
        End If
    End With
    HighlightArrow.Visible = False
End If
End Sub

Private Sub cmdResultBack_Click()
Dim Continue As Boolean
If HasModifiedResult Then
    If MsgBox("Are you sure you want switch without saving the " & lblSupplementary(0).Caption & "?", vbQuestion + vbYesNo, "Result Editing") = vbYes Then
        Continue = True
    Else
        Continue = False
    End If
Else
    Continue = True
End If

If Continue Then
    Me.MousePointer = 11
    cboSpecimenStatus.Visible = False
    With msfgSampleDetails
        .TextMatrix(0, 1) = Val(.TextMatrix(0, 1)) - 1
        If .TextMatrix(0, 1) = .TextMatrix(0, 2) Then cmdResultForward.enabled = False Else cmdResultForward.enabled = True
        If .TextMatrix(0, 1) = "0" Then cmdResultBack.enabled = False Else cmdResultBack.enabled = True
        If Val(.TextMatrix(0, 1)) > 0 Then
            lblSupplementary(0).Caption = "Preliminary Report " & .TextMatrix(0, 1)
        Else
            lblSupplementary(0).Caption = "Main Report"
        End If
    SetPatientDetails .TextMatrix(0, 1)
    HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
    End With
    Me.MousePointer = 0
    SetResultOrg
End If
End Sub

Private Sub cmdResultForward_Click()
Dim tempArray() As String
Dim Continue As Boolean
If HasModifiedResult Then
    If MsgBox("Are you sure you want switch without saving the " & lblSupplementary(0).Caption & "?", vbQuestion + vbYesNo, "Result Editing") = vbYes Then
        Continue = True
    Else
        Continue = False
    End If
Else
    Continue = True
End If

If Continue Then
    Me.MousePointer = 11
    cboSpecimenStatus.Visible = False
    With msfgSampleDetails
        .TextMatrix(0, 1) = Val(.TextMatrix(0, 1)) + 1
        If InStr(1, .TextMatrix(0, 2), "|") > 0 Then
            tempArray = Split(.TextMatrix(0, 2), "|")
            If .TextMatrix(0, 1) = tempArray(1) Then cmdResultForward.enabled = False Else cmdResultForward.enabled = True
        Else
            If .TextMatrix(0, 1) = .TextMatrix(0, 2) Then cmdResultForward.enabled = False Else cmdResultForward.enabled = True
        End If
        If .TextMatrix(0, 1) = "0" Then cmdResultBack.enabled = False Else cmdResultBack.enabled = True
        If Val(.TextMatrix(0, 1)) > 0 Then
            lblSupplementary(0).Caption = "Preliminary Report " & .TextMatrix(0, 1)
        Else
            lblSupplementary(0).Caption = "Main Report"
        End If
        txtEntry.Visible = False
        cmdStringValue.Visible = False
        cboResult.Visible = False
        txtEntryStr.Visible = False
        txtEntryStrSmall.Visible = False
        HideFreeText
    SetPatientDetails .TextMatrix(0, 1)
    'If lblSupplementary(0).Caption = "Final Result" Then
    HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
    End With
    Me.MousePointer = 0
    SetResultOrg
End If
End Sub

Private Sub cmdStringValue_Click()
Dim tempStr As String
With msfgResult
        tempStr = yClassForms.showInputBox(Trim(.TextMatrix(.row, 1)) & " - String Value", , , .TextMatrix(.row, 0), 254, , , True)
        If Len(Trim(tempStr)) > 0 Then
            .TextMatrix(.row, 0) = tempStr
        Else
            If .TextMatrix(.row, 0) <> tempStr Then
                .TextMatrix(.row, 0) = tempStr
            End If
        End If
        If Len(Trim(.TextMatrix(.row, 0))) > 0 Then
            .Col = 0
            .CellBackColor = .CellForeColor
            .Col = 3
'            .CellBackColor = &H8000000F
'            .CellForeColor = &H8000000F
            .CellForeColor = vbButtonText
            .TextMatrix(.row, 3) = IIf(Len(Trim(.TextMatrix(.row, 0))) > 12, Mid(.TextMatrix(.row, 0), 1, 12) & "...", .TextMatrix(.row, 0))
        Else
            .Col = 0
            .CellBackColor = .BackColorFixed
'            .CellBackColor = vbWindowBackground
'            .CellForeColor = vbButtonText
            .TextMatrix(.row, 3) = ""
        End If
        .Visible = False
        .Visible = True
End With
End Sub

Private Sub cmdStringValue_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
    If KeyCode = vbKeyUp And .row <> 1 Then
        .row = .row - 1
        msfgResult_EnterCell
        .SetFocus
    End If
    If KeyCode = vbKeyDown And .row <> .Rows - 1 Then
        .row = .row + 1
        msfgResult_EnterCell
        .SetFocus
    End If
End With
End Sub

Private Sub dtpDateSelection_Change()
    dtpDateSelection_Click
End Sub

Private Sub dtpDateSelection_Click()
    If IsNull(dtpDateSelection.Value) = True Then
        msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = ""
    Else
        If msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = "" Then
            msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = setDateTimeText(Now, msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 2))
        Else
            msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = setDateTimeText(dtpDateSelection.Value, msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 2))
        End If
    End If
End Sub

Private Sub dtpDateSelection_GotFocus()
dtpDateSelection_Click
End Sub

Private Sub Form_Activate()
If msfgResult.Visible Then
'    msfgResult.SetFocus
    If msfgResult.Rows > 0 Then msfgResult.row = 1
End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
If txtEntry.Visible = False And cmdStringValue.Visible = False And cboResult.Visible = False And ftContainer.Visible = False And txtEntryStrSmall.Visible = False Then
    If KeyCode = vbKeyF4 Then
        If msfgResult.Visible Then hideBlankInstrumentResults True
    End If
End If
If KeyCode = vbKeyF6 And tbrCommands.Buttons("preview").enabled Then
    mnuSavePreview_Click
End If
End Sub

Private Sub Form_Load()
    LoadOnce = False
    AutoUnload = False
    BypassFocus = False
    CbDropdown = False
    HighLighting = False
    freeDelete = False
    InstrumentResultsUsed = ""
    lblTextDiff.height = 300
    lblRemarks.height = 300
'GetSetting("LMS", "FormColors", "HighlightText", &H800000)
'GetSetting("LMS", "FormColors", "Highlight", &HC0E0FF)
    HighlightBack = Val(GetSetting("LMS", "FormColors", "Highlight", &HC0E0FF))
    HighlightText = Val(GetSetting("LMS", "FormColors", "HighlightText", &H800000))
    Set rstSettings = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    Set rstSetReq = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    Set rstADFsettings = myConnection.Execute("sp_LoadCatSetting '" & "ALL" & "','RESFRM'")
    ShowPrintCopy = Val(GetSetting("HostForms2_SA", "Settings", "ShowPrintCopy", "0"))
    If Screen.Width < Me.Width Then
        Me.Width = Screen.Width
        CapIresult = "iResult"
        CapApprove = "Approve"
        CapRelease = "Release"
    Else
        CapIresult = "iResult"
        If Val(GetSetting("HostForms2_SA", "ResultEntry", "AutoPrintApprove", "1")) = 0 Then
            CapApprove = "Approve"
            CapRelease = "Release"
        Else
            CapApprove = "Approve && Print"
            CapRelease = "Release && Print"
            If Val(FindSettings("ALL", "RESFRM", "ENABLEPRINTINITIAL", "0")) = 1 And _
                Val(FindSettings("ALL", "RESFRM", "PRINTINITIAL", "0")) = 0 And _
                FindSettings("ALL", "RESFRM", "AUTORELEASE", "ALL") <> "ALL" Then
                CapApprove = "Approve"
            End If
        End If
    End If
    tbrCommands.Buttons("autoresult").Caption = CapIresult
    tbrCommands.Buttons("approve").Caption = CapApprove
    tbrCommands.Buttons("release").Caption = CapRelease
    mnuApprove.Caption = CapApprove
    If ScaleHeight < Me.height Then
        Me.height = ScaleHeight - (Me.height - ScaleHeight)
    End If
    If Val(GetSetting("HostForms2_SA", "Settings", "AutoResize", "0")) = 1 Then
        Me.Top = 1
        Me.Left = 1
        Me.height = Screen.height
        Me.Width = Screen.Width
    Else
        Me.Left = 0
        Me.Width = Screen.Width
    End If
    picLock.Visible = False
    GblSampleDetails = ""
    cmdClose.Top = 0 - cmdClose.height
    cmdClose.Left = 0 - cmdClose.Width
    PrevRow = 0
    CurrRow = 0
    CurrentCount = 0
    getSectionCode
    setFormColors Me
    txtRemarks_Change
    setGridItems
    FillCboPathologist
    FillCboNormalValues
    processSampleID
    SetPatientDetails
    SetGridSampleDetails
    LoadSavedAdditional
    LoadSavedCF
    LoadSavedCV
    cboStopLoad = False
    myReport = getDefaultSectionReport(True)
    CheckInstrumentResult
    HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
'    Call WheelHook(msfgPatientInfo.hWnd)
    AutoRelease = FindSettings("ALL", "RESFRM", "AUTORELEASE", "ALL")
End Sub

Private Sub setRights(mStatus As String)
With tbrCommands
    If .Buttons(1).enabled = True Then
        .Buttons(5).enabled = False
        .Buttons("approve").enabled = False
        mnuPreview.enabled = False
        mnuApprove.enabled = False
    Else
        Select Case Trim(yUserRights)
            Case "1", "2"
                If mStatus = "5" Then
                    .Buttons("approve").enabled = True
                    .Buttons("approve").Visible = False
                    .Buttons("unapprove").enabled = ResultUnLock(msfgPatientInfo.TextMatrix(2, 1))
                    .Buttons("unapprove").Visible = True
                    mnuApprove.enabled = False
                    mnuUnapprove.enabled = .Buttons("unapprove").enabled
                ElseIf mStatus = "6" Then
                    .Buttons("approve").enabled = True
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.enabled = True
                    mnuUnapprove.enabled = False
                ElseIf mStatus = "2" Then
                    .Buttons("approve").enabled = False
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.enabled = False
                    mnuUnapprove.enabled = False
                Else
                    .Buttons("approve").enabled = True
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").enabled = True
                    .Buttons("unapprove").Visible = False
                    mnuApprove.enabled = True
                    mnuUnapprove.enabled = False
                End If
            Case "3"
                If mStatus = "5" Then
                    .Buttons("approve").enabled = False
                    .Buttons("approve").Visible = False
                    .Buttons("unapprove").enabled = False
                    .Buttons("unapprove").Visible = True
                    mnuApprove.enabled = False
                    mnuUnapprove.enabled = True
                ElseIf mStatus = "6" Then
                    .Buttons("approve").enabled = False
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.enabled = True
                    mnuUnapprove.enabled = False
                Else
                    .Buttons("approve").enabled = False
                    .Buttons("approve").Visible = True
                    .Buttons("unapprove").enabled = False
                    .Buttons("unapprove").Visible = False
                    mnuApprove.enabled = True
                    mnuUnapprove.enabled = False
                End If
        End Select
    End If
End With
End Sub

Private Sub processSampleID()
Dim arrSample() As String
If InStr(1, ySampleDetails, "|") > 0 Then
    arrSampleDetails = Split(ySampleDetails, "|")
    SampleCount = UBound(arrSampleDetails) + 1
Else
    If InStr(1, ySampleDetails, "^") > 0 Then
        arrSample = Split(ySampleDetails, "^")
        SampleCount = 1
    End If
End If
End Sub

Private Sub SetPatientDetails(Optional mSupplementary As String = "0")
Dim rstTemp As ADODB.Recordset
Dim tempSID As String
Dim tempStatus As String
Dim tempSample() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim tempStatusForNV As String
Dim mSuppStatus As String
If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        tempSample = Split(ySampleDetails, "^")
        tempSID = tempSample(0) & ""
        tempStatus = tempSample(1) & ""
        ySpecimen = tempSample(2) & ""
        ySampleID = tempSample(3) & ""
        ySupplementary = mSupplementary
        arrSampleDetails2() = tempSample
    End If
ElseIf SampleCount > 1 Then
    If CurrentCount >= 0 And CurrentCount <= SampleCount - 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
            tempSID = tempSample(0) & ""
            tempStatus = tempSample(1) & ""
            ySpecimen = tempSample(2) & ""
            ySampleID = tempSample(3) & ""
            ySupplementary = mSupplementary
            arrSampleDetails2() = tempSample
        End If
    Else
        If CurrentCount > SampleCount - 1 Then
            CurrentCount = SampleCount - 1
        End If
    End If
End If

Set rstTemp = myConnection.Execute("sp_RequestDemo_Select2 '" & tempSID & "','" & ySpecimen & "','" & ySectionID & "','" & ySampleID & "','" & ySupplementary & "'")
If rstTemp.RecordCount > 0 Then
    With msfgPatientInfo
        .TextMatrix(0, 1) = rstTemp.Fields("PID").Value & ""
        .TextMatrix(1, 1) = rstTemp.Fields("RequestId").Value & ""
        .TextMatrix(2, 1) = rstTemp.Fields("RVSampleID").Value & ""
        .TextMatrix(3, 1) = rstTemp.Fields("PLNAME").Value & ""
        .TextMatrix(4, 1) = rstTemp.Fields("PFNAME").Value & ""
        .TextMatrix(5, 1) = rstTemp.Fields("PMNAME").Value & ""
        .TextMatrix(6, 1) = rstTemp.Fields("PGENDER").Value & ""
        .TextMatrix(7, 1) = rstTemp.Fields("PDOB").Value & ""
        .TextMatrix(8, 1) = rstTemp.Fields("REQUESTAGE").Value & ""
        .TextMatrix(9, 1) = rstTemp.Fields("PCIVILSTATUS").Value & ""
        .TextMatrix(10, 1) = rstTemp.Fields("PPHICID").Value & ""
        .TextMatrix(11, 1) = rstTemp.Fields("PADDRESS1").Value & ""
        .TextMatrix(12, 1) = rstTemp.Fields("PADDRESS2").Value & ""
        .TextMatrix(13, 1) = rstTemp.Fields("PEMAIL").Value & ""
        .TextMatrix(14, 1) = rstTemp.Fields("PPHONE").Value & ""

        .TextMatrix(15, 1) = rstTemp.Fields("REQUESTROOM").Value & ""
        .TextMatrix(16, 1) = rstTemp.Fields("REQUESTWARD").Value & ""
        .TextMatrix(17, 1) = rstTemp.Fields("REQUESTPTYPE").Value & ""
        .TextMatrix(18, 1) = rstTemp.Fields("REQUESTPRIORITY").Value & ""
        .TextMatrix(19, 1) = rstTemp.Fields("REQUESTDATE").Value & ""
        
        .TextMatrix(20, 1) = rstTemp.Fields("PHOSTPID").Value & ""
        .TextMatrix(21, 1) = rstTemp.Fields("RequestHospReqID").Value & ""
        
        .TextMatrix(22, 1) = rstTemp.Fields("RequestExamRateClassID").Value & ""
        
        .TextMatrix(23, 1) = CodeLookUp("PHYSICIAN", rstTemp.Fields("REQUESTPHYSICIANID").Value & "")
        .TextMatrix(24, 1) = CodeLookUp("USER", rstTemp.Fields("REQUESTBY").Value & "")

        .TextMatrix(25, 1) = rstTemp.Fields("RESERVE1").Value & ""
        .TextMatrix(26, 1) = rstTemp.Fields("RESERVE2").Value & ""
        .TextMatrix(27, 1) = rstTemp.Fields("RESERVE3").Value & ""
        .TextMatrix(28, 1) = rstTemp.Fields("RESERVE4").Value & ""
        .TextMatrix(29, 1) = rstTemp.Fields("RESERVE5").Value & ""
        .TextMatrix(30, 1) = rstTemp.Fields("RequestComment").Value & ""
        Select Case tempStatus
            Case "", "0", "1", "2", "3"
                msfgSampleDetails.TextMatrix(4, 1) = CboPathologistDefault
            Case "4", "5", "6", "7"
                msfgSampleDetails.TextMatrix(4, 1) = rstTemp.Fields("PATHOLOGIST").Value & ""
                msfgSampleDetails.TextMatrix(3, 1) = getNVclass(rstTemp.Fields("NORMALRANGE").Value & "", 3)
                msfgSampleDetails.TextMatrix(3, 2) = rstTemp.Fields("NORMALRANGE").Value & ""
                
        End Select
        txtRemarks.text = rstTemp.Fields("Remarks").Value & ""
    End With
End If
'------------------------------------------
If ySupplementary = "0" Then
    setNavigation
    setCommands tempStatus
    setRights tempStatus
    setExamEntry tempSID, ySpecimen, mSupplementary
    Select Case tempStatus
        Case "", "0", "1", "2"
            If Val(GetSetting("HostForms2_SA", "Settings", "DetectNV", "0")) = 1 Then
                If Len(Trim(msfgPatientInfo.TextMatrix(6, 1))) > 0 Then
                    msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                    msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                    setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
                    Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgSampleDetails.TextMatrix(3, 2) & "'")
                End If
            Else
                msfgPatientInfo.TextMatrix(29, 1) = GetSetting("LMS", "Settings", "ClassID", "")
            End If
            lblDiff.Caption = vbCrLf & getTotalDiff
        Case "3"
            InstrumentResultsUsed = ""
            If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then setAutoInstResult yClassForms.showInstrumentResults(yInstrumentID, msfgPatientInfo.TextMatrix(2, 1), msfgPatientInfo.TextMatrix(1, 1), ySpecimen, InstrumentResultsUsed, False, yUserID)
            If Val(GetSetting("HostForms2_SA", "Settings", "DetectNV", "0")) = 1 Then
                If Len(Trim(msfgPatientInfo.TextMatrix(6, 1))) > 0 Then
                    msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1))
                    msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                    Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgSampleDetails.TextMatrix(3, 2) & "'")
                    setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
                End If
            Else
                msfgSampleDetails.TextMatrix(3, 2) = GetSetting("LMS", "Settings", "ClassID", "")
            End If
            lblDiff.Caption = vbCrLf & getTotalDiff
        Case "4", "5", "6"
            SetSavedResults
            lblDiff.Caption = vbCrLf & getTotalDiff
'            msfgSampleDetails.TextMatrix(4, 1) = rsttemp.Fields("PATHOLOGIST").Value & ""
'            msfgSampleDetails.TextMatrix(3, 1) = rsttemp.Fields("NormalRange").Value & ""
'            msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1))
            Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgSampleDetails.TextMatrix(3, 2) & "'")
            If (tempStatus = "6" Or tempStatus = "4") And Val(GetSetting("HostForms2_SA", "Settings", "DetectNV", "0")) = 1 Then
                If Len(Trim(msfgSampleDetails.TextMatrix(3, 2))) > 0 Then
                    msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgSampleDetails.TextMatrix(3, 2), "3")
                    setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
                Else
                    If Len(Trim(GetSetting("LMS", "Settings", "ClassID", ""))) > 0 Then
                        msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                        msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                    Else
                        msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                        msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                    End If
                End If
'            Else
'                If Len(Trim(msfgPatientInfo.TextMatrix(28, 1))) > 0 Then
'                    msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgSampleDetails.TextMatrix(3, 2), "3")
'                Else
'                    msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
'                    msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
'                End If
            End If
    End Select
Else
    setNavigation
    mSuppStatus = getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), tempStatus)
    setCommands mSuppStatus
    setRights mSuppStatus
    If mSuppStatus = "5" And mSuppStatus = tempStatus Then
        tbrCommands.Buttons("unapprove").enabled = False
        mnuUnapprove.enabled = False
    End If
    setExamEntry tempSID, ySpecimen, mSupplementary
    SetSavedResults ySupplementary
    lblDiff.Caption = vbCrLf & getTotalDiff
    msfgSampleDetails.TextMatrix(4, 1) = rstTemp.Fields("PATHOLOGIST").Value & ""
    msfgSampleDetails.TextMatrix(3, 1) = rstTemp.Fields("NormalRange").Value & ""
    Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgSampleDetails.TextMatrix(3, 2) & "'")
    tempStatusForNV = getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), tempStatus)
    If (tempStatusForNV = "6" Or tempStatusForNV = "4") And Val(GetSetting("HostForms2_SA", "Settings", "DetectNV", "0")) = 1 Then
        If Len(Trim(msfgSampleDetails.TextMatrix(3, 2))) > 0 Then
            msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgSampleDetails.TextMatrix(3, 2), "3")
            setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
        Else
            If Len(Trim(GetSetting("LMS", "Settings", "ClassID", ""))) > 0 Then
                msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
            Else
                msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
                msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
            End If
        End If
    ElseIf tempStatusForNV = "3" Then
        InstrumentResultsUsed = ""
        If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then setAutoInstResult yClassForms.showInstrumentResults(yInstrumentID, msfgPatientInfo.TextMatrix(2, 1), msfgPatientInfo.TextMatrix(1, 1), ySpecimen, InstrumentResultsUsed, False, yUserID)
        If Val(GetSetting("HostForms2_SA", "Settings", "DetectNV", "0")) = 1 Then
            If Len(Trim(msfgPatientInfo.TextMatrix(6, 1))) > 0 Then
                msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1))
                msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
                Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgSampleDetails.TextMatrix(3, 2) & "'")
                setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
            End If
        Else
            msfgSampleDetails.TextMatrix(3, 2) = GetSetting("LMS", "Settings", "ClassID", "")
        End If
        lblDiff.Caption = vbCrLf & getTotalDiff
    Else
        If Len(Trim(msfgPatientInfo.TextMatrix(28, 1))) > 0 Then
            msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgSampleDetails.TextMatrix(3, 2), "3")
        Else
            msfgSampleDetails.TextMatrix(3, 2) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "1")
            msfgSampleDetails.TextMatrix(3, 1) = getNVclass(msfgPatientInfo.TextMatrix(6, 1), "2")
        End If
    End If
End If
With msfgResult
    For ctr = 1 To .Rows - 1
        If .TextMatrix(ctr, 22) = "FT" Or .TextMatrix(ctr, 22) = "CF" Or .TextMatrix(ctr, 22) = "CV" Then
            If Len(Trim(.TextMatrix(ctr, 3))) = 0 Then .TextMatrix(ctr, 3) = Trim(.TextMatrix(ctr, 3)) & " "
            For ctr2 = 3 To 8
                .TextMatrix(ctr, ctr2) = .TextMatrix(ctr, 3)
            Next ctr2
            For ctr2 = 10 To 16
                .TextMatrix(ctr, ctr2) = .TextMatrix(ctr, 3)
            Next ctr2
        End If
    Next ctr
End With

If msfgResult.Visible Then
    If Trim(tempStatus) = "0" Or Trim(tempStatus) = "5" Then
        txtEntry.Visible = False
        txtEntryStr.Visible = False
        txtEntryStrSmall.Visible = False
    Else
        If msfgResult.Rows > 1 Then
            msfgResult.row = 1
            msfgResult.Col = 3
            txtEntry.Visible = True
            If txtEntry.Visible Then msfgResult_EnterCell
        End If
    End If
Else
    txtEntry.Visible = msfgResult.Visible
End If
If IsRequestLocked(tempSID, ySpecimen, tempStatus) Then
    setCommands "LOCKED"
    ShowLockInfo
Else
    picLock.Visible = False
    ShowLockInfo False
    If InStr(1, ySampleDetails, "^") > 0 Then
        CheckDuplicatePID tempSample(4)
    End If
End If
setStatus
End Sub

Private Sub setGridItems()
Dim ctr As Integer
Dim countVis As Integer
With msfgPatientInfo
'    .Top = 690 + msfgSampleDetails.Height + 10
    .BackColorFixed = msfgResult.BackColorFixed
    .ForeColorFixed = msfgResult.ForeColorFixed
    .BackColorBkg = Me.BackColor
    .Rows = 31
    .height = 315 * 28
    countVis = .Rows
    .TextMatrix(0, 0) = FindSetting("DEMO", "PID", "PATIENT ID")
    .TextMatrix(1, 0) = FindSetting("REQ", "ID", "ID")
    .RowHeight(1) = IIf(Val(FindSetting("REQ", "VIS_ID", "0")) = 0, 0, 315)
    .TextMatrix(2, 0) = "SAMPLE ID"
    .TextMatrix(3, 0) = FindSetting("DEMO", "LASTNAME", "LAST NAME")
    .TextMatrix(4, 0) = FindSetting("DEMO", "NAME", "FIRST NAME")
    .TextMatrix(5, 0) = FindSetting("DEMO", "MIDDLENAME", "MIDDLE NAME")
    .TextMatrix(6, 0) = FindSetting("DEMO", "GENDER", "GENDER")
    .RowHeight(6) = IIf(Val(FindSetting("DEMO", "ENA_GENDER", "0")) = 0, 0, 315)
    .TextMatrix(7, 0) = FindSetting("DEMO", "DATEOFBIRTH", "DATE OF BIRTH")
    .RowHeight(7) = IIf(Val(FindSetting("DEMO", "ENA_DOB", "0")) = 0, 0, 315)
    .TextMatrix(8, 0) = FindSetting("REQ", "AGE", "AGE")
    .RowHeight(8) = IIf(Val(FindSetting("REQ", "VIS_AGE", "0")) = 0, 0, 315)
    .TextMatrix(9, 0) = FindSetting("DEMO", "CIVILSTATUS", "CIVIL STATUS")
    .TextMatrix(10, 0) = FindSetting("DEMO", "PHILHEALTHID", "PHIC #")

    .TextMatrix(11, 0) = FindSetting("DEMO", "ADDRESS", "ADDRESS")
    .RowHeight(11) = IIf(Val(FindSetting("DEMO", "ENA_ADDRESS", "0")) = 0, 0, 315)
    .TextMatrix(12, 0) = FindSetting("DEMO", "ADDRESS2", "")
    .RowHeight(12) = IIf(Val(FindSetting("DEMO", "ENA_ADDRESS2", "0")) = 0, 0, 315)
    .TextMatrix(13, 0) = FindSetting("DEMO", "EMAIL", "E-MAIL")
    .RowHeight(13) = IIf(Val(FindSetting("DEMO", "ENA_EMAIL", "0")) = 0, 0, 315)
    .TextMatrix(14, 0) = FindSetting("DEMO", "PHONE", "PHONE#")
    .RowHeight(14) = IIf(Val(FindSetting("DEMO", "ENA_PHONE", "0")) = 0, 0, 315)
    
    .TextMatrix(15, 0) = FindSetting("REQ", "ROOM", "ROOM")
    .RowHeight(15) = IIf(Val(FindSetting("REQ", "VIS_ROOM", "0")) = 0, 0, 315)
    .TextMatrix(16, 0) = FindSetting("REQ", "WARD", "WARD")
    .RowHeight(16) = IIf(Val(FindSetting("REQ", "VIS_WARD", "0")) = 0, 0, 315)
    .TextMatrix(17, 0) = FindSetting("REQ", "PTYPE", "TYPE")
    .RowHeight(17) = IIf(Val(FindSetting("REQ", "VIS_PTYPE", "0")) = 0, 0, 315)
    .TextMatrix(18, 0) = FindSetting("REQ", "PRIORITY", "PRIORITY")
    .RowHeight(18) = IIf(Val(FindSetting("REQ", "VIS_PRIORITY", "0")) = 0, 0, 315)
    .TextMatrix(19, 0) = FindSetting("REQ", "DATE", "DATE")
    .RowHeight(19) = IIf(Val(FindSetting("REQ", "VIS_DATE", "0")) = 0, 0, 315)
    
    .TextMatrix(20, 0) = FindSetting("REQ", "HospitalID", "HOSPITAL ID")
    .RowHeight(20) = IIf(Val(FindSetting("REQ", "VIS_HospitalID", "0")) = 0, 0, 315)
    .TextMatrix(21, 0) = "HOSTLINKID"
    .RowHeight(21) = 315
    
    .TextMatrix(22, 0) = FindSetting("REQ", "REQRATE", "CLASSIFICATION")
    .RowHeight(22) = IIf(Val(FindSetting("REQ", "VIS_REQRATE", "0")) = 0, 0, 315)
    
    
    .TextMatrix(23, 0) = FindSetting("REQ", "PHYSICIANID", "PHYSICIAN")
    .RowHeight(23) = IIf(Val(FindSetting("REQ", "VIS_PHYSICIANID", "0")) = 0, 0, 315)
    .TextMatrix(24, 0) = FindSetting("REQ", "BY", "REQUESTED BY")
    .RowHeight(24) = IIf(Val(FindSetting("REQ", "VIS_BY", "0")) = 0, 0, 315)
    
    .TextMatrix(25, 0) = FindSetting("REQ", "RES1", "RESERVE")
    .RowHeight(25) = IIf(Val(FindSetting("REQ", "VIS_RES1", "0")) = 0, 0, 315)
    .TextMatrix(26, 0) = FindSetting("REQ", "RES2", "RESERVE")
    .RowHeight(26) = IIf(Val(FindSetting("REQ", "VIS_RES2", "0")) = 0, 0, 315)
    .TextMatrix(27, 0) = FindSetting("REQ", "RES3", "RESERVE")
    .RowHeight(27) = IIf(Val(FindSetting("REQ", "VIS_RES3", "0")) = 0, 0, 315)
    .TextMatrix(28, 0) = FindSetting("REQ", "RES4", "RESERVE")
    .RowHeight(28) = IIf(Val(FindSetting("REQ", "VIS_RES4", "0")) = 0, 0, 315)
    .TextMatrix(29, 0) = FindSetting("REQ", "RES5", "RESERVE")
    .RowHeight(29) = IIf(Val(FindSetting("REQ", "VIS_RES5", "0")) = 0, 0, 315)
    .TextMatrix(30, 0) = FindSetting("REQ", "Comment", "NOTE")
    .RowHeight(30) = IIf(Val(FindSetting("REQ", "VIS_Comment", "0")) = 0, 0, 315)
    .ColWidth(0) = (.Width * 0.4) - 100
    .ColWidth(1) = (.Width * 0.6) + 100
    For ctr = 0 To .Rows - 1
        .Col = 0
        .row = ctr
        .CellBackColor = msfgResult.BackColorFixed
        .CellForeColor = msfgResult.ForeColorFixed
        If .RowHeight(ctr) = 0 Then countVis = countVis - 1 Else .RowHeight(ctr) = 315
    Next ctr
    .ColAlignment(1) = 1
    countVis = .Rows - countVis
    .Rows = .Rows + countVis
    For ctr = .Rows - countVis To .Rows - 1
        .RowHeight(ctr) = 315
        .Col = 0
        .row = ctr
        .CellBackColor = msfgResult.BackColorFixed
        .CellForeColor = msfgResult.ForeColorFixed
    Next ctr
End With
End Sub

Private Sub SetGridSampleDetails()
Dim ctr As Integer
Dim tempHeight As Integer
Dim arrSupplementary() As String
With msfgSampleDetails
    .ColWidth(0) = (.Width * 0.4) - 100
    .ColWidth(1) = (.Width * 0.6) + 100
    .Top = 690
    .Rows = 10
    For ctr = 0 To 9
        .row = ctr
        .Col = 0
        .RowHeight(ctr) = 315
        .CellBackColor = .BackColorFixed
        .CellForeColor = msfgResult.ForeColorFixed
    Next ctr
    .height = 315 * 10
    .TextMatrix(0, 0) = "SUPPLEMENTARY"
    .TextMatrix(1, 0) = "SPECIMEN STATUS"
    .TextMatrix(1, 1) = "ACCEPT"
    .TextMatrix(2, 0) = "SPECIMEN REMARKS"
    .TextMatrix(3, 0) = "NORMAL VALUES"
    .TextMatrix(4, 0) = "PATHOLOGIST"
    .TextMatrix(0, 2) = GetSupplementary
    .TextMatrix(0, 1) = "0"
    
    For ctr = 0 To 4
        If Val(FindSettings("ALL", "RESFRM", "EN_ADDFIELD" & ctr + 1, "0")) = 1 Then
            .TextMatrix(5 + ctr, 0) = FindSettings("ALL", "RESFRM", "TX_ADDFIELD" & ctr + 1, "")
            .TextMatrix(5 + ctr, 2) = FindSettings("ALL", "RESFRM", "SET_ADDFIELD" & ctr + 1, "STRING||0")
            .RowHeight(5 + ctr) = 315
        Else
            .RowHeight(5 + ctr) = 0
        End If
    Next ctr
    
    lblSupplementary_Change 0
    cmdResultBack.enabled = False
    cmdResultForward.enabled = True
    picSupplementaryNavi.Visible = True
    .Col = 0
    .row = 0
    picSupplementaryNavi.Top = tbrCommands.Top + tbrCommands.height + 10
    picSupplementaryNavi.Left = .CellLeft + .Left
    picSupplementaryNavi.Width = .Width
    .RowHeight(0) = 315
    If Val(.TextMatrix(0, 2)) > 0 Then
        cmdResultBack.enabled = False
        cmdResultForward.enabled = True
        cmdResultForward.Visible = True
        cmdResultBack.Visible = True
    Else
        cmdResultBack.enabled = False
        cmdResultForward.enabled = False
        cmdResultForward.Visible = False
        cmdResultBack.Visible = False

    End If
    If Val(.TextMatrix(0, 1)) > 0 Then
        lblSupplementary(0).Caption = "Preliminary Report " & .TextMatrix(0, 1)
    Else
        lblSupplementary(0).Caption = "Main Report"
    End If
    tempHeight = 0
    For ctr = 0 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 0))) > 0 And .RowHeight(ctr) > 0 Then
            tempHeight = tempHeight + 315
        End If
    Next ctr
    .height = tempHeight
End With
picPatientDemo.Top = tbrCommands.height + msfgSampleDetails.height + 100
picPatientDemo.height = Me.ScaleHeight - (msfgSampleDetails.height + tbrCommands.height + 100)
vscPDemoScroll.height = picPatientDemo.height - 50
msfgPatientInfo.height = vscPDemoScroll.height - (270 * 2)
msfgPatientInfo.Width = picPatientDemo.Width + 270
vscPDemoScroll.Max = msfgPatientInfo.Rows
For ctr = 0 To msfgPatientInfo.Rows - 1
    If Not msfgPatientInfo.RowIsVisible(ctr) Then
        If vscPDemoScroll.Max > ctr Then vscPDemoScroll.Max = vscPDemoScroll.Max - ctr
        vscPDemoScroll.enabled = True
        Exit For
    Else
        vscPDemoScroll.enabled = False
    End If
Next ctr
msfgSampleDetails.TextMatrix(2, 1) = GetRequestLogRem(arrSampleDetails2(3))
msfgSampleDetails.TextMatrix(2, 2) = msfgSampleDetails.TextMatrix(2, 1)
If arrSampleDetails2(1) = "7" Then
    cboSpecimenStatus.Visible = False
    msfgSampleDetails.TextMatrix(1, 1) = "CANCEL"
    cmdResultForward.enabled = False
    setCommands arrSampleDetails2(1), True
    mnuApprove.enabled = False
    txtEntry.Visible = False
    txtEntryStr.Visible = False
    txtEntryStrSmall.Visible = False
    cmdStringValue.Visible = False
    cboResult.Visible = False
    HighLightRow CurrRow, False
    txtRemarks.enabled = False
    tbrCommands.Buttons("cancel").Caption = "Update Remarks"
    tbrCommands.Buttons("cancel").enabled = False
    tbrCommands.Buttons("print").enabled = True
    ShowLockInfo True, "CANCELLED: " & msfgSampleDetails.TextMatrix(2, 1), vbRed, vbWhite
ElseIf arrSampleDetails2(1) = "5" Then 'Or arrSampleDetails2(1) = "4" Then
    cboSpecimenStatus.Visible = False
    msfgSampleDetails.TextMatrix(0, 2) = getSavedSupplementary(msfgPatientInfo.TextMatrix(2, 1))
    msfgSampleDetails.TextMatrix(2, 1) = ""
    If InStr(1, msfgSampleDetails.TextMatrix(0, 2), "|") Then
        arrSupplementary = Split(msfgSampleDetails.TextMatrix(0, 2), "|")
        If Val(arrSupplementary(1)) = 0 Then
            cmdResultForward.enabled = False
            cmdResultForward.Visible = False
            cmdResultBack.Visible = False
        Else
            cmdResultForward.enabled = True
            cmdResultForward.Visible = True
            cmdResultBack.Visible = True
        End If
    End If
Else
    tbrCommands.Buttons("cancel").Caption = "Cancel Specimen"
End If
Do While msfgPatientInfo.height > (VisibleRows * 315)
    msfgPatientInfo.Rows = msfgPatientInfo.Rows + 1
    msfgPatientInfo.Col = 0
    msfgPatientInfo.row = msfgPatientInfo.Rows - 1
    msfgPatientInfo.RowHeight(msfgPatientInfo.Rows - 1) = 315
    msfgPatientInfo.CellBackColor = msfgResult.BackColorFixed
    msfgPatientInfo.CellForeColor = msfgResult.ForeColorFixed
Loop
End Sub
Public Property Let wUserID(ByVal vNewValue As String)
    yUserID = vNewValue
End Property

Public Property Let wUSERNAME(ByVal vNewValue As String)
    yUserName = vNewValue
End Property

Public Property Let wUserRights(ByVal vNewValue As String)
    yUserRights = vNewValue
End Property

Public Property Let wSAMPLEDETAILS(ByVal vNewValue As String)
    ySampleDetails = vNewValue
End Property

Public Property Let wInstrumentID(ByVal vNewValue As String)
    yInstrumentID = vNewValue
End Property

Public Property Let wSECTIONID(ByVal vNewValue As String)
    ySectionID = vNewValue
End Property

Private Sub hideBlankInstrumentResults(Optional hideCurrentRow As Boolean = False)
Dim ctr As Integer
Dim myrow As Integer
With msfgResult
'    .Redraw = False
    myrow = .row
    For ctr = 1 To .Rows - 1
        If ctr <> myrow Then
            If Len(Trim(.TextMatrix(ctr, 3))) = 0 And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                If .RowHeight(ctr) = 0 Then
                    If .TextMatrix(ctr, 22) = "SV" Then
                        .RowHeight(ctr) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "SVHEIGHT", "3"))
                    ElseIf .TextMatrix(ctr, 22) = "FT" Then
                        .RowHeight(ctr) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "FTHEIGHT", "5"))
                        .MergeRow(ctr) = True
                    Else
                        .RowHeight(ctr) = 315
                    End If
'                    .RowHeight(ctr) = 315
                    .row = 1
                Else
                    .RowHeight(ctr) = 0
                End If
            End If
        Else
            If hideCurrentRow Then
                If Len(Trim(.TextMatrix(ctr, 3))) = 0 Then
                    If .RowHeight(ctr) = 0 Then
                        If .TextMatrix(ctr, 22) = "SV" Then
                            .RowHeight(ctr) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "SVHEIGHT", "3"))
                        ElseIf .TextMatrix(ctr, 22) = "FT" Then
                            .RowHeight(ctr) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "FTHEIGHT", "5"))
                            .MergeRow(ctr) = True
                        Else
                            .RowHeight(ctr) = 315
                        End If
        '                    .RowHeight(ctr) = 315
                        .row = 1
                    Else
                        .RowHeight(ctr) = 0
                    End If
                End If
            End If
        End If
    Next ctr
'    .Redraw = True
End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
If HasModifiedResult Then
    If Not AutoUnload Then
        If MsgBox("Are you sure you want close without saving?", vbQuestion + vbYesNo, "Result Editing") = vbYes Then
            RemoveRequestLock
            setGBLValues
        Else
            Cancel = 1
        End If
    End If
Else
    RemoveRequestLock
    setGBLValues
End If
'Call WheelUnHook(msfgPatientInfo.hWnd)
End Sub

Private Sub setGBLValues()
Dim tempStr As String
Dim ctr As Integer
Dim arrSample() As String
Dim rstTemp As ADODB.Recordset
Dim mPriority As String
Dim ctr2 As Integer
Dim tempStr2 As String
If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        arrSample = Split(ySampleDetails, "^")
        Set rstTemp = myConnection.Execute("select max(RVPriority) as [Priority] from tbLabRequestValues where RVSampleID = '" & arrSample(3) & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            If rstTemp.Fields("Priority").Value & "" = "1" Then
                mPriority = "STAT"
            Else
                mPriority = "ROUTINE"
            End If
        End If
        For ctr2 = 0 To UBound(arrSample)
            If ctr2 = 0 Then
                tempStr2 = arrSample(ctr2)
            Else
                If ctr2 = 8 Then
                    tempStr2 = tempStr2 & "^" & mPriority
                Else
                    tempStr2 = tempStr2 & "^" & arrSample(ctr2)
                End If
            End If
        Next ctr2
    End If
    tempStr = tempStr2
Else
    For ctr = 0 To SampleCount - 1
        If InStr(1, arrSampleDetails(ctr), "^") > 0 Then
            arrSample = Split(arrSampleDetails(ctr), "^")
            Set rstTemp = myConnection.Execute("select max(RVPriority) as [Priority] from tbLabRequestValues where RVSampleID = '" & arrSample(3) & "'")
            If rstTemp.RecordCount > 0 Then
                rstTemp.MoveFirst
                If rstTemp.Fields("Priority").Value & "" = "1" Then
                    mPriority = "STAT"
                Else
                    mPriority = "ROUTINE"
                End If
            End If
            For ctr2 = 0 To UBound(arrSample)
                If ctr2 = 0 Then
                    tempStr2 = arrSample(ctr2)
                Else
                    If ctr2 = 8 Then
                        tempStr2 = tempStr2 & "^" & mPriority
                    Else
                        tempStr2 = tempStr2 & "^" & arrSample(ctr2)
                    End If
                End If
            Next ctr2
            
            If ctr = 0 Then
                tempStr = tempStr2
            Else
                tempStr = tempStr & "|" & tempStr2
            End If
        End If
    Next ctr
End If
GblSampleDetails = tempStr
Set rstTemp = Nothing
End Sub

Private Sub fraPrevious_DblClick()
    fraPrevious.Visible = False
End Sub



Private Sub lblDiff_Change()
If CheckDiffTotal Then
    lblTextDiff.BackStyle = 1
    lblTextDiff.BorderStyle = 1
    lblTextDiff.BackColor = &H80000005
    lblTextDiff.ForeColor = &H0&
Else
    lblTextDiff.BackStyle = 1
    lblTextDiff.BorderStyle = 1
    lblTextDiff.BackColor = &HC0&
    lblTextDiff.ForeColor = &HFFFFFF
End If
End Sub

Private Sub lblSupplementary_Change(Index As Integer)
    If Val(msfgSampleDetails.TextMatrix(0, 1)) > 0 Then
        If getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), arrSampleDetails2(1)) = "5" Then
            picSupplementaryNavi.BackColor = &H80FF80
            lblSupplementary(0).ForeColor = &H0&
            msfgResult.BackColorFixed = &H80FF80
            msfgResult.ForeColorFixed = &H0&
            lblRemarks.BackColor = &H80FF80
            lblRemarks.ForeColor = &H0&
        ElseIf getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), arrSampleDetails2(1)) = "4" Then
            picSupplementaryNavi.BackColor = &H80FFFF
            lblSupplementary(0).ForeColor = &H80000012
            msfgResult.BackColorFixed = &H80FFFF
            msfgResult.ForeColorFixed = &H80000012
            lblRemarks.BackColor = &H80FFFF
            lblRemarks.ForeColor = &H80000012
        Else
            picSupplementaryNavi.BackColor = &H404040
            lblSupplementary(0).ForeColor = &HFFFFFF
            msfgResult.BackColorFixed = &H404040
            msfgResult.ForeColorFixed = &HFFFFFF
            lblRemarks.BackColor = &H404040
            lblRemarks.ForeColor = &HFFFFFF
        End If
    Else
        picSupplementaryNavi.BackColor = msfgPatientInfo.BackColorFixed
        lblSupplementary(0).ForeColor = msfgPatientInfo.ForeColorFixed
        msfgResult.BackColorFixed = msfgPatientInfo.BackColorFixed
        msfgResult.ForeColorFixed = msfgPatientInfo.ForeColorFixed
        lblRemarks.BackColor = msfgPatientInfo.BackColorFixed
        lblRemarks.ForeColor = msfgPatientInfo.ForeColorFixed
    End If
End Sub

Private Sub lvwCheckValues_ItemCheck(ByVal Item As MSComctlLib.ListItem)
Dim tempStr As String
Dim tempStr2 As String
Dim ctr As Integer
Dim isChecked As Integer
tempStr = ""
tempStr2 = ""
For ctr = 1 To lvwCheckValues.ListItems.Count
    If lvwCheckValues.ListItems.Item(ctr).Checked Then
        isChecked = 1
        If Len(Trim(tempStr)) = 0 Then
            tempStr = lvwCheckValues.ListItems.Item(ctr).text
        Else
            tempStr = tempStr & ", " & lvwCheckValues.ListItems.Item(ctr)
        End If
    Else
        isChecked = 0
    End If
    If Len(Trim(tempStr2)) = 0 Then
        tempStr2 = isChecked & "-" & lvwCheckValues.ListItems.Item(ctr).text
    Else
        tempStr2 = tempStr2 & "|" & isChecked & "-" & lvwCheckValues.ListItems.Item(ctr)
    End If
Next ctr
With msfgResult
    .TextMatrix(Val(lblRow.Caption), 3) = tempStr
    msfgResult.TextMatrix(Val(lblRow.Caption), 21) = tempStr2
    If .TextMatrix(Val(lblRow.Caption), 22) = "CV" Then
        .TextMatrix(Val(lblRow.Caption), 3) = .TextMatrix(Val(lblRow.Caption), 3) & " "
        For ctr = 3 To 8
            .TextMatrix(Val(lblRow.Caption), ctr) = .TextMatrix(Val(lblRow.Caption), 3)
        Next ctr
        For ctr = 10 To 16
            .TextMatrix(Val(lblRow.Caption), ctr) = .TextMatrix(Val(lblRow.Caption), 3)
        Next ctr
    End If
End With
End Sub

Private Sub FillCheckValues(mStr As String)
Dim arr1() As String
Dim checkVal As String
Dim ctr As Integer
Dim isChecked As Boolean
Dim ctr2 As Integer
Dim resVal As String
If Len(Trim(mStr)) > 0 Then
    arr1 = Split(mStr, "|")
    For ctr = 0 To UBound(arr1)
        resVal = Mid(arr1(ctr), 3)
        checkVal = Left(arr1(ctr), 1)
        If checkVal = "0" Then
            isChecked = False
        Else
            isChecked = True
        End If
        For ctr2 = 1 To lvwCheckValues.ListItems.Count
            If Trim(lvwCheckValues.ListItems.Item(ctr2).text) = Trim(resVal) And checkVal = "1" Then
                lvwCheckValues.ListItems.Item(ctr2).Checked = True
                Exit For
            End If
        Next ctr2
    Next ctr
End If
End Sub

Private Sub mnuApprove_Click()
Dim tempStr As String
Dim myArray() As String
Dim ctr As Integer
Dim Approved As Boolean
Dim ReloadExamEntry As Boolean
Dim tFolder As String
Dim tFilename As String
Dim OrgCol As Integer
Dim OrgRow As Integer
tFolder = ""
tFilename = ""
    Approved = False
    If SaveResultItems(False, True, True) Then
            If Len(Trim(msfgPatientInfo.TextMatrix(20, 1))) > 0 Then
                tFilename = Trim(msfgPatientInfo.TextMatrix(20, 1)) & "-" & msfgPatientInfo.TextMatrix(2, 1) & "-" & msfgPatientInfo.TextMatrix(3, 1) & "," & msfgPatientInfo.TextMatrix(4, 1) & " " & msfgPatientInfo.TextMatrix(5, 1)
            Else
                tFilename = msfgPatientInfo.TextMatrix(2, 1) & "-" & msfgPatientInfo.TextMatrix(3, 1) & "," & msfgPatientInfo.TextMatrix(4, 1) & " " & msfgPatientInfo.TextMatrix(5, 1)
            End If
            tFolder = Format(getVerifyDate(msfgPatientInfo.TextMatrix(2, 1)), "yyyymmdd")
        ReloadExamEntry = True
        Approved = True
        If ShowPrintCopy Then
            If HoldResult(GetAllResultStatus, True) = 0 Then
                VSinitialize "APPROVE"
                tempStr = yClassForms.showPrintCopies
                myArray = Split(tempStr, "|")
                If Val(myArray(0)) > 0 Then
                    For ctr = 1 To Val(myArray(0))
                        If OpenMainReport(App.Path & "\reports\" & DBServerType & "\" & setSupplementary(myReport, msfgSampleDetails.TextMatrix(0, 1)), msfgPatientInfo.TextMatrix(2, 1) & "", "") <> "Error" Then
'                            ShowReportViewer False, "Result Print Preview", True, msfgPatientInfo.TextMatrix(2, 1), , , , , tFolder, tFilename
                        End If
                    Next ctr
                    myConnection.Execute "sp_RequestLog_Update 'PRINT','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & yUserID & "'"
                End If
            End If
        Else
            If HoldResult(GetAllResultStatus, True) = 0 Then
                VSinitialize "APPROVE"
                If Val(GetSetting("HostForms2_SA", "ResultEntry", "AutoPrintApprove", "1")) = 1 Then
                    OrgCol = msfgResult.Col
                    OrgRow = msfgResult.row
                    yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), , , yUserID, tFolder, tFilename
                    msfgResult.Col = OrgCol
                    msfgResult.row = OrgRow
                    myConnection.Execute "sp_RequestLog_Update 'PRINT','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & yUserID & "'"
                End If
            Else
                If Val(FindSettings("ALL", "RESFRM", "ENABLEPRINTINITIAL", "0")) = 1 And _
                    Val(FindSettings("ALL", "RESFRM", "PRINTINITIAL", "0")) = 1 Then
                        OrgCol = msfgResult.Col
                        OrgRow = msfgResult.row
                        yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), , , yUserID, , , True
                        msfgResult.Col = OrgCol
                        msfgResult.row = OrgRow
                        myConnection.Execute "sp_RequestLog_Update 'PRINT','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & yUserID & "'"
                End If
            End If
        End If
        RefreshSample
    Else
        ReloadExamEntry = False
        Approved = False
    End If
    If SampleCount = 1 Then
        If Val(GetSetting("HostForms2_SA", "Settings", "ByPassDiff", "0")) = 0 Then
            If CheckDiffTotal Then AutoUnload = True
        Else
            If Approved Then AutoUnload = True
        End If
    ElseIf SampleCount > 1 Then
        If tbrCommands.Buttons("last").enabled = True Then
            CurrentCount = CurrentCount + 1
        Else
            If Val(GetSetting("HostForms2_SA", "Settings", "ByPassDiff", "0")) = 0 Then
                If CheckDiffTotal Then AutoUnload = True
            Else
                AutoUnload = True
            End If
        End If
    End If
    If Not AutoUnload Then
        If ReloadExamEntry Then SetPatientDetails
    Else
        Unload Me
    End If
End Sub

Private Sub mnuCheckIn_Click()
    HostRE.CheckInSample msfgPatientInfo.TextMatrix(1, 1), ySectionID, ySpecimen, yUserID
    RefreshSample
    SetPatientDetails
End Sub

Private Sub mnuClose_Click()
AutoUnload = True
If AutoUnload Then Unload Me
End Sub

Private Sub mnuEditReq_Click()
Dim tempSample() As String
If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        tempSample = Split(ySampleDetails, "^")
        RemoveRequestLock
        HostRE.EditRequest tempSample(4), tempSample(0), ySectionID, tempSample(2), tempSample(3), yUserID, yUserName
        IsRequestLocked tempSample(0), tempSample(2), tempSample(1)
        SetPatientDetails
        SetGridSampleDetails
        SetResultOrg
    End If
ElseIf SampleCount > 1 Then
    If CurrentCount >= 0 And CurrentCount <= SampleCount - 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
            RemoveRequestLock
            HostRE.EditRequest tempSample(4), tempSample(0), ySectionID, tempSample(2), tempSample(3), yUserID, yUserName
            IsRequestLocked tempSample(0), tempSample(2), tempSample(1)
            SetPatientDetails
            SetGridSampleDetails
            SetResultOrg
        End If
    End If
End If
End Sub

Private Sub mnuInstrumentResult_Click()
Dim arrDetails() As String
Dim tempStatus As String
    If InStr(1, ySampleDetails, "^") > 0 Then
        arrDetails = Split(ySampleDetails, "^")
        tempStatus = arrDetails(1)
    Else
        tempStatus = "0"
    End If
    If tempStatus = "5" Then
        yClassForms.showIresultViewer msfgPatientInfo.TextMatrix(2, 1), arrDetails(0), yInstrumentID, arrDetails(2)
    Else
        If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then
            setAutoInstResult yClassForms.showInstrumentResults(yInstrumentID, msfgPatientInfo.TextMatrix(2, 1), msfgPatientInfo.TextMatrix(1, 1), ySpecimen, InstrumentResultsUsed, , yUserID)
            msfgResult_Click
        End If
        InDiffIresult
    End If
End Sub

Private Sub mnuPreview_Click()
    mnuSavePreview_Click
    msfgResult.Col = 3
End Sub

Private Sub mnuPrint_Click()
Dim tempStr As String
Dim myArray() As String
Dim ctr As Integer
    Me.MousePointer = 11
    If ShowPrintCopy Then
        tempStr = yClassForms.showPrintCopies
        myArray = Split(tempStr, "|")
        If Val(myArray(0)) > 0 And arrSampleDetails2(1) <> "7" Then
            For ctr = 1 To Val(myArray(0))
                yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), , , yUserID
            Next ctr
        Else
            yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), "7", , yUserID
        End If
    Else
        If arrSampleDetails2(1) = "7" Then
            yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), "7", , yUserID
        ElseIf arrSampleDetails2(1) = "5" Then
            yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), "5", , yUserID
        Else
            If SaveResultItems(True) Then
                yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), "1", , True, yUserID
                RefreshSample
                SetPatientDetails
            End If
        End If
    End If
    RefreshSample
    Me.MousePointer = 0
End Sub

Private Sub mnuPrintLabel_Click()
    HostRE.PrintBarCode yClassForms.ShowSelectSampleID(msfgPatientInfo.TextMatrix(2, 1), yUserID, getWSLocation(WorkStationID))
End Sub

Private Sub mnuSave_Click()
Dim tempSample() As String
    If SampleCount = 1 Then
        If InStr(1, ySampleDetails, "^") > 0 Then
            tempSample = Split(ySampleDetails, "^")
        End If
    ElseIf SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
        End If
    End If
    If tempSample(1) = "6" Then
        SaveResultItems True, False, False, "6"
    Else
        SaveResultItems True
    End If
    RefreshSample
    If SampleCount = 1 Then
        If hasResultValues Then AutoUnload = True Else AutoUnload = False
    ElseIf SampleCount > 1 Then
        If tbrCommands.Buttons("last").enabled = True Then
            CurrentCount = CurrentCount + 1
            SetPatientDetails
        Else
            If hasResultValues Then AutoUnload = True Else AutoUnload = False
        End If
    End If
If AutoUnload Then Unload Me
End Sub

Private Sub mnuSavePreview_Click()
Dim tempSample() As String
Dim mSaved As Boolean
Dim SendApprove As Boolean
Dim xRow As Integer
xRow = msfgResult.row
SendApprove = False
mSaved = False
    If SampleCount = 1 Then
        If InStr(1, ySampleDetails, "^") > 0 Then
            tempSample = Split(ySampleDetails, "^")
        End If
    ElseIf SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
        End If
    End If
    If tempSample(1) = "6" Then
        mSaved = SaveResultItems(True, False, False, "6")
    ElseIf tempSample(1) = "5" Then
        If tempSample(7) = "1" Then
            SendApprove = yClassForms.showResultPrintPreview(msfgPatientInfo.TextMatrix(2, 1), False, , msfgSampleDetails.TextMatrix(0, 1), , yUserID, , True)
        Else
            yClassForms.showResultPrintPreview msfgPatientInfo.TextMatrix(2, 1), , , msfgSampleDetails.TextMatrix(0, 1), , yUserID
        End If
        mSaved = False
    Else
        If tempSample(1) = "1" Or tempSample(1) = "4" Or tempSample(1) = "3" Then
            mSaved = SaveResultItems(True, , , tempSample(1))
        Else
            mSaved = SaveResultItems(True, , , tempSample(1))
        End If
    End If
    If mSaved Then
        Me.MousePointer = 11
            If Trim(yUserRights) = "1" Or Trim(yUserRights) = "2" Then
                If getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), tempSample(1)) = "5" Then
                    If msfgSampleDetails.TextMatrix(0, 1) = "0" Then
                        SendApprove = yClassForms.showResultPrintPreview(msfgPatientInfo.TextMatrix(2, 1), , , msfgSampleDetails.TextMatrix(0, 1), , yUserID, tempSample(1))
                    Else
                        SendApprove = yClassForms.showResultPrintPreview(msfgPatientInfo.TextMatrix(2, 1), , , msfgSampleDetails.TextMatrix(0, 1), , yUserID, getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), tempSample(1)))
                    End If
                Else
                    If msfgSampleDetails.TextMatrix(0, 1) = "0" Then
                        SendApprove = yClassForms.showResultPrintPreview(msfgPatientInfo.TextMatrix(2, 1), , , msfgSampleDetails.TextMatrix(0, 1), True, yUserID, tempSample(1))
                    Else
                        SendApprove = yClassForms.showResultPrintPreview(msfgPatientInfo.TextMatrix(2, 1), , , msfgSampleDetails.TextMatrix(0, 1), True, yUserID, getSupplementaryStatus(msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), tempSample(1)))
                    End If
                End If
            Else
                SendApprove = yClassForms.showResultPrintPreview(msfgPatientInfo.TextMatrix(2, 1), , , msfgSampleDetails.TextMatrix(0, 1), False, yUserID, tempSample(1))
            End If
        Me.MousePointer = 0
    End If
    If SampleCount = 1 Then
        If hasResultValues Then AutoUnload = True Else AutoUnload = False
    ElseIf SampleCount > 1 Then
        If tbrCommands.Buttons("last").enabled = True Then
'            CurrentCount = CurrentCount + 1
'            SetPatientDetails
        Else
            If hasResultValues Then AutoUnload = True Else AutoUnload = False
        End If
    End If
    If SendApprove And (tempSample(7) = "0" Or tempSample(7) = "X") Then
        mnuApprove_Click
    ElseIf SendApprove And tempSample(7) = "1" Then
        ReleaseResult
    End If
    If PrintSent Then
        PrintSent = False
    End If
    HideFreeText
    txtEntry.Visible = False
    cboResult.Visible = False
    txtEntryStrSmall.Visible = False
    msfgResult.row = xRow
    RefreshSample
    setStatus
End Sub

Private Sub mnuStatus1_Click()
    tempPic_DblClick
End Sub

Private Sub mnuUnapprove_Click()
    UnApprove
    RefreshSample
    Set rstSettings = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    Set rstSetReq = myConnection.Execute("sp_LoadCatSetting '" & "All" & "','RE_REQ'")
    SetPatientDetails msfgSampleDetails.TextMatrix(0, 1)
    lblSupplementary_Change 0
    HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
    setNValues
    LoadSavedCF
    setGBLValues
End Sub

Private Sub msfgPatientInfo_DblClick()
With msfgPatientInfo
    If Len(Trim(.TextMatrix(.row, 1))) > 0 Then
        .Col = 1
        txtSampleID.Visible = True
        txtSampleID.SetFocus
        txtSampleID.text = .TextMatrix(.row, 1)
        txtSampleID.Width = .CellWidth
        txtSampleID.height = .CellHeight
        txtSampleID.Top = .CellTop + .Top
        txtSampleID.Left = .CellLeft + .Left
    Else
        txtSampleID.Visible = False
    End If
End With
End Sub

Private Sub msfgPrevious_Click()
    msfgPrevious.ToolTipText = msfgPrevious.TextMatrix(msfgPrevious.row, 2)
End Sub

Private Sub msfgPrevious_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim C, R As Long
Dim H1, H2, W1, W2 As Long
Dim MyRowName, MyColName As String
For R = 0 To msfgPrevious.Rows - 1
    H1 = msfgPrevious.RowPos(R)
    H2 = msfgPrevious.RowHeight(R)
    If Y >= H1 And Y <= (H1 + H2) Then
        MyRowName = " Row = " & R
        If R > 0 Then
            msfgPrevious.row = R
            msfgPrevious.ToolTipText = msfgPrevious.TextMatrix(msfgPrevious.row, 2)
        End If
        Exit For
    End If
Next R
For C = 0 To msfgPrevious.Cols - 1
    W1 = msfgPrevious.ColPos(C)
    W2 = msfgPrevious.ColWidth(C)
    If X >= W1 And X <= (W1 + W2) Then
        MyColName = " Col = " & C
        Exit For
    End If
Next C
msfgPrevious.ColSel = 7
End Sub

Private Sub msfgResult_Click()
Dim ctr As Integer
Dim mLine As String
On Error GoTo errFound
mLine = ""
If Not HighLighting Then
With msfgResult
    .Redraw = False
    Do While .TextMatrix(.row, 1) = .TextMatrix(.row, 2)
        If .TextMatrix(.row, 1) = "---END OF REPORT---" Then
            .row = .row - 1
            Exit Do
        Else
            .row = .row + 1
        End If
    Loop
    CurrRow = .row
    lblRow.Caption = .row
    If Not OpenResult Or msfgSampleDetails.TextMatrix(1, 1) = "CANCEL" Then
        txtEntry.Visible = False
        HideFreeText
        cmdStringValue.Visible = False
        cboResult.Visible = False
        HighlightArrow.Visible = False
        lvwCheckValues.Visible = False
    Else
        .Col = 3
        If .Col > 0 Then
'            If Val(GetSetting("HostForms2_SA", "Settings", "HighLightRow", "0")) = 1 Then
            If CurrRow <> PrevRow Then
                HighLighting = True
                HighLightRow PrevRow, False
                HighLightRow CurrRow, True
                HighLighting = False
                PrevRow = CurrRow
            End If
'            End If
            If .TextMatrix(Val(lblRow.Caption), 22) = "NV" Or Len(Trim(.TextMatrix(Val(lblRow.Caption), 22))) = 0 Then
                .Col = 3
                If .RowHeight(.row) <= 0 Then txtEntry.Visible = False Else txtEntry.Visible = True
                cmdStringValue.Visible = False
                cboResult.Visible = False
                HideFreeText
                picCustomForms.Visible = False
                txtEntryStrSmall.Visible = False
                lvwCheckValues.Visible = False
                If txtEntry.Visible Then
                    .Col = 3
                    txtEntry.SetFocus
                    txtEntry.text = .TextMatrix(Val(lblRow.Caption), 3)
                    txtEntry.Width = .CellWidth
                    txtEntry.height = .CellHeight
                    txtEntry.Top = .CellTop + .Top
                    txtEntry.Left = .CellLeft + .Left
                End If
                If Len(Trim(.TextMatrix(Val(lblRow.Caption), 19))) = 0 Then
                    txtEntry.Locked = False
                    'txtEntry.BackColor = &HC0E0FF
                    txtEntry.BackColor = HighlightBack
                    txtEntry.ForeColor = HighlightText
                Else
                    txtEntry.Locked = True
                    txtEntry.BackColor = &H80000005
                    txtEntry.ForeColor = vbBlack
                End If
                Set CustomForms = Nothing
            ElseIf .TextMatrix(Val(lblRow.Caption), 22) = "SV" Then
                .Col = 3
                lblRow.Caption = .row
                txtEntry.Visible = False
                cmdStringValue.Visible = False
                cboResult.Visible = False
                picCustomForms.Visible = False
                HideFreeText
                If Not .CellHeight = -15 Then
                    txtEntryStrSmall.Visible = True
                Else
                    txtEntryStrSmall.Visible = False
                End If
                lvwCheckValues.Visible = False
                cmdStringValue.Width = .CellWidth
                If Not .CellHeight = -15 Then cmdStringValue.height = .CellHeight
                cmdStringValue.Top = .CellTop + .Top
                cmdStringValue.Left = .CellLeft + .Left
                If txtEntryStrSmall.Visible Then
                    txtEntryStrSmall.SetFocus
                    txtEntryStrSmall.text = .TextMatrix(.row, 3)
                    txtEntryStrSmall.Width = .CellWidth
                    If Not .CellHeight = -15 Then txtEntryStrSmall.height = .CellHeight
                    txtEntryStrSmall.Top = .CellTop + .Top
                    txtEntryStrSmall.Left = .CellLeft + .Left
                    txtEntryStrSmall.MaxLength = 50
                    txtEntryStrSmall.SelStart = 0
                    txtEntryStrSmall.SelLength = Len(txtEntryStrSmall.text)
                End If
                'cmdStringValue.SetFocus
                Set CustomForms = Nothing
            ElseIf .TextMatrix(.row, 22) = "FT" Then
                .Col = 3
                lblRow.Caption = .row
                txtEntry.Visible = False
                cmdStringValue.Visible = False
                cboResult.Visible = False
                txtEntryStr.Visible = True
                txtEntryStrSmall.Visible = False
                picCustomForms.Visible = False
                lvwCheckValues.Visible = False
                ShowFreeText .CellTop + .Top, .CellLeft + .Left, .CellHeight, .CellWidth, RTrim(.TextMatrix(.row, 3)), .TextMatrix(.row, 9), .TextMatrix(.row, 29)
                FillLSTTemplate .TextMatrix(.row, 23)
                Set CustomForms = Nothing
            ElseIf .TextMatrix(Val(lblRow.Caption), 22) = "MV" Then
                .Col = 3
                lblRow.Caption = .row
                txtEntry.Visible = False
                cmdStringValue.Visible = False
                cboResult.Visible = True
                txtEntryStr.Visible = False
                txtEntryStrSmall.Visible = False
                HideFreeText
                picCustomForms.Visible = False
                lvwCheckValues.Visible = False
                cboResult.Width = .CellWidth
                cboResult.Top = .CellTop + .Top
                cboResult.Left = .CellLeft + .Left
                CbDropdown = False
                If .TextMatrix(Val(lblRow.Caption), 23) = "<LIST>" Then
                    FillCBOResult "ERL_"
                Else
                    FillCBOResult .TextMatrix(Val(lblRow.Caption), 23)
                End If
                findCboIndex cboResult, .TextMatrix(Val(lblRow.Caption), 3), True
                If Len(Trim(.TextMatrix(Val(lblRow.Caption), 19))) = 0 Then
                    cboResult.enabled = True
                    cboResult.BackColor = &HC0E0FF
                Else
                    cboResult.enabled = False
                    cboResult.BackColor = &H80000005
                End If
                Set CustomForms = Nothing
            ElseIf .TextMatrix(Val(lblRow.Caption), 22) = "CF" Then
                .Col = 3
                lblRow.Caption = .row
                .CellForeColor = vbButtonText
                .CellBackColor = vbButtonFace
'                .CellAlignment = 4
                lblRow.Caption = .row
                txtEntry.Visible = False
                cmdStringValue.Visible = False
                cboResult.Visible = False
                txtEntryStr.Visible = False
                txtEntryStrSmall.Visible = False
                HideFreeText
                cmdCF.Visible = True
                lvwCheckValues.Visible = False
                cmdCF.Top = 15
                cmdDeleteCF.Top = 15
                picCustomForms.Width = .CellWidth
                picCustomForms.Top = .CellTop + .Top
                picCustomForms.Left = .CellLeft + .Left
                picCustomForms.height = .CellHeight
                lblCFcaption.Top = (picCustomForms.height / 2) - (lblCFcaption.height / 2)
                cmdCF.Width = (picCustomForms.Width - lblCFcaption.Width - 500) / 2
                cmdDeleteCF.Width = (picCustomForms.Width - lblCFcaption.Width - 500) / 2
                cmdCF.Left = 100 + lblCFcaption.Width + 400
                cmdDeleteCF.Left = cmdCF.Left + cmdCF.Width + 10
                MakeGraphicalOutOfStandardButton cmdDeleteCF, Picture1, BS_LEFT
                AlignButtonText cmdDeleteCF, BS_CENTER
                MakeGraphicalOutOfStandardButton cmdCF, Picture2, BS_LEFT
                AlignButtonText cmdCF, BS_CENTER
                picCustomForms.Visible = True
                If Len(Trim(msfgResult.TextMatrix(msfgResult.row, 21))) > 0 Then
                    cmdDeleteCF.enabled = True
                Else
                    cmdDeleteCF.enabled = False
                End If
                Set CustomForms = CreateObject(Replace(Format(.TextMatrix(Val(lblRow.Caption), 23), ">"), ".DLL", ".ClassForms"))
                mLine = "INITCUSTOM"
                If CustomForms.SetConnString <> "SUPPORTED" Then
                    CustomForms.SetConnString = DBConnectionString
                End If
                mLine = ""
            ElseIf .TextMatrix(Val(lblRow.Caption), 22) = "CV" Then
                .Col = 3
                lblRow.Caption = .row
                txtEntry.Visible = False
                cmdStringValue.Visible = False
                cboResult.Visible = False
                txtEntryStr.Visible = False
                txtEntryStrSmall.Visible = False
                HideFreeText
                picCustomForms.Visible = False
                lvwCheckValues.Visible = True
                lvwCheckValues.Width = .CellWidth
                lvwCheckValues.Top = .CellTop + .Top
                lvwCheckValues.Left = .CellLeft + .Left
                lvwCheckValues.height = .CellHeight
                If lvwCheckValues.ColumnHeaders.Count < 1 Then
                    lvwCheckValues.ColumnHeaders.Add 1
                End If
                lvwCheckValues.ColumnHeaders(1).Width = .CellWidth - 300
                FillCheckList .TextMatrix(Val(lblRow.Caption), 23)
                FillCheckValues Trim(.TextMatrix(Val(lblRow.Caption), 21))
            End If
            If .TextMatrix(Val(lblRow.Caption), 22) = "NV" Then setSIvalues
            .Col = 0
            lblRow.Caption = .row
            If .TextMatrix(Val(lblRow.Caption), 1) <> .TextMatrix(Val(lblRow.Caption), 2) Then
                HighlightArrow.Visible = True
                HighlightArrow.Width = .CellWidth
                HighlightArrow.Top = (.CellTop + .Top) + ((.CellHeight / 2) - (HighlightArrow.height / 2))
                HighlightArrow.Left = .CellLeft + .Left
                .row = 0
                HighlightArrow.BackColor = .CellBackColor
                HighlightArrow.ForeColor = .CellForeColor
                .row = CurrRow
            Else
                HighlightArrow.Visible = False
            End If
'            .Col = 3
        Else
'            PopupMenu mnuStatus
        End If
    End If
    .Redraw = True
End With
End If
errFound:
If Err.Number <> 0 Then
    If mLine = "INITCUSTOM" Then
        Resume Next
    Else
        MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbInformation, "Error"
    End If
End If
End Sub

Private Sub msfgResult_EnterCell()
    msfgResult_Click
    With msfgResult
        If .TextMatrix(Val(lblRow.Caption), 22) = "FT" Then
            If fraPrevious.Visible Then OpenPrevious False
        Else
            If fraPrevious.Visible Then OpenPrevious True, Val(msfgResult.TextMatrix(CurrRow, 3)), msfgResult.TextMatrix(CurrRow, 4)
        End If
    End With
End Sub

Private Sub msfgResult_GotFocus()
    If BypassFocus Then
        BypassFocus = False
    Else
        msfgResult_Click
    End If
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
    If KeyCode = vbKeyUp And .row <> 1 Then
        .row = .row - 1
        msfgResult_EnterCell
        .SetFocus
    End If
    If KeyCode = vbKeyDown And .row <> .Rows - 1 Then
        .row = .row + 1
        msfgResult_EnterCell
        .SetFocus
    End If
End With
End Sub

Private Sub msfgResult_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'Dim C, R As Long
'Dim H1, H2, W1, W2 As Long
'On Error Resume Next
'
'If MouseX <> x And MouseY <> y Then
'    MouseX = x
'    MouseY = y
'    For R = 0 To msfgResult.Rows - 1
'        H1 = msfgResult.RowPos(R)
'        H2 = msfgResult.RowHeight(R)
'        If y >= H1 And y <= (H1 + H2) Then
'            Exit For
'        End If
'    Next R
'    'For C = 0 To msfgResult.Cols - 1
'    '    W1 = msfgResult.ColPos(C)
'    '    W2 = msfgResult.ColWidth(C)
'    '    If x >= W1 And x <= (W1 + W2) Then
'    '        MyColName = " Col = " & C
'    '        Exit For
'    '    End If
'    'Next C
'    If msfgResult.Row = 0 Then
'        msfgResult.Row = 1
'    Else
'        msfgResult.Row = R
'    End If
'    msfgResult_EnterCell
'    'msfgResult.Col = 1
'    'msfgResult.ColSel = msfgResult.Cols - 1
'    highLight
'End If
End Sub

Private Sub msfgResult_Scroll()
With msfgResult
        If .RowIsVisible(.row) Then
            If Val(GetSetting("HostForms2_SA", "Settings", "Remarks", "1")) = 1 Then
                If .row - .TopRow = 13 Then
                    txtEntry.Visible = False
                    cmdStringValue.Visible = False
                    cboResult.Visible = False
                    txtEntryStr.Visible = False
                    txtEntryStrSmall.Visible = False
                    HighlightArrow.Visible = False
                    HideFreeText
                    picCustomForms.Visible = False
                    lvwCheckValues.Visible = False
                Else
                    msfgResult_Click
                End If
            Else
                If .row - .TopRow = 15 Then
                    txtEntry.Visible = False
                    cmdStringValue.Visible = False
                    cboResult.Visible = False
                    txtEntryStr.Visible = False
                    txtEntryStrSmall.Visible = False
                    HighlightArrow.Visible = False
                    picCustomForms.Visible = False
                    HideFreeText
                    lvwCheckValues.Visible = False
                Else
                    msfgResult_Click
                End If
            End If
        Else
            BypassFocus = True
            txtEntry.Visible = False
            cmdStringValue.Visible = False
            cboResult.Visible = False
            txtEntryStr.Visible = False
            txtEntryStrSmall.Visible = False
            HideFreeText
            HighlightArrow.Visible = False
            picCustomForms.Visible = False
            lvwCheckValues.Visible = False
        End If
End With
End Sub

Private Sub msfgSampleDetails_Click()
If OpenResult Then
    With msfgSampleDetails
    If .row < 5 Then
        txtString.Visible = False
        dtpDateSelection.Visible = False
        cboSelection.Visible = False
        
        cboNormalValues.Visible = False
        cboPathologist.Visible = False
        cboSpecimenStatus.Visible = False
        cboPathologist2.Visible = False
        
        Select Case .TextMatrix(.row, 0)
            Case "PATHOLOGIST"
                If msfgSampleDetails.TextMatrix(1, 1) = "ACCEPT" Then
                    cboNormalValues.Visible = False
                    cboPathologist.Visible = True
                    cboSpecimenStatus.Visible = False
                    cboPathologist.ListIndex = findCboIndex(cboPathologist, .TextMatrix(.row, 1))
                    .Col = 1
                    cboPathologist.Top = .CellTop + .Top
                    cboPathologist.Left = .CellLeft + .Left
                    cboPathologist.Width = .CellWidth
                End If
            Case "NORMAL VALUES"
                If msfgSampleDetails.TextMatrix(1, 1) = "ACCEPT" Then
                    cboPathologist.Visible = False
                    cboSpecimenStatus.Visible = False
                    cboStopLoad = True
                    If cboNormalValues.ListCount > 0 Then
                        cboNormalValues.ListIndex = findCboIndex(cboNormalValues, .TextMatrix(.row, 1))
                        cboNormalValues.Visible = True
                    End If
                    cboStopLoad = False
                    .Col = 1
                    cboNormalValues.Top = .CellTop + .Top
                    cboNormalValues.Left = .CellLeft + .Left
                    cboNormalValues.Width = .CellWidth
                End If
            Case "SPECIMEN STATUS"
                If Val(.TextMatrix(0, 1)) = 0 Then
                    cboNormalValues.Visible = False
                    cboPathologist.Visible = False
                    cboSpecimenStatus.Visible = True
                    cboSpecimenStatus.ListIndex = findCboIndex(cboSpecimenStatus, .TextMatrix(.row, 1))
                    .Col = 1
                    cboSpecimenStatus.Top = .CellTop + .Top
                    cboSpecimenStatus.Left = .CellLeft + .Left
                    cboSpecimenStatus.Width = .CellWidth
                End If
            Case "SPECIMEN REMARKS"
                If .TextMatrix(1, 1) = "CANCEL" And .Visible Then
                    txtSpecimenRemarks.Visible = True
                    .Col = 1
                    txtSpecimenRemarks.Width = .CellWidth
                    txtSpecimenRemarks.height = .CellHeight
                    txtSpecimenRemarks.Top = .CellTop + .Top
                    txtSpecimenRemarks.Left = .CellLeft + .Left
                    txtSpecimenRemarks.SetFocus
                End If
            Case ""
                cboPathologist.Visible = False
                cboNormalValues.Visible = False
                cboSpecimenStatus.Visible = False
            Case Else
                cboPathologist.Visible = False
                cboNormalValues.Visible = False
                cboSpecimenStatus.Visible = False
        End Select
    Else
        cboNormalValues.Visible = False
        cboPathologist.Visible = False
        cboSpecimenStatus.Visible = False
        cboPathologist2.Visible = False
        
        cboPathologist.Visible = False
        cboNormalValues.Visible = False
        cboSpecimenStatus.Visible = False
        .Col = 1
        Select Case SetControl(.TextMatrix(.row, 2))
            Case "STRING"
                txtString.Visible = True
                txtString.SetFocus
                dtpDateSelection.Visible = False
                cboSelection.Visible = False
                cboPathologist2.Visible = False
                .Col = 1
                txtString.Top = .CellTop + .Top
                txtString.Left = .CellLeft + .Left
                txtString.Width = .CellWidth
                If Len(Trim(.TextMatrix(.row, 1))) > 0 Then txtString = .TextMatrix(.row, 1)
            Case "DATE/TIME"
                txtString.Visible = False
                dtpDateSelection.Visible = True
                dtpDateSelection.SetFocus
                cboSelection.Visible = False
                cboPathologist2.Visible = False
                .Col = 1
                dtpDateSelection.Top = .CellTop + .Top
                dtpDateSelection.Left = .CellLeft + .Left
                dtpDateSelection.Width = .CellWidth
                If Len(msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1)) > 0 Then
                    dtpDateSelection.Value = msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1)
                Else
                    dtpDateSelection.Value = Now
                End If
            Case "USER"
                txtString.Visible = False
                dtpDateSelection.Visible = False
                cboSelection.Visible = True
                cboPathologist2.Visible = False
                cboSelection.SetFocus
                .Col = 1
                cboSelection.Top = .CellTop + .Top
                cboSelection.Left = .CellLeft + .Left
                cboSelection.Width = .CellWidth
                If Len(Trim(.TextMatrix(.row, 1))) > 0 Then cboSelection.ListIndex = findCboIndex(cboSelection, .TextMatrix(.row, 1))
            Case "SELECTION"
                txtString.Visible = False
                dtpDateSelection.Visible = False
                cboSelection.Visible = True
                cboPathologist2.Visible = False
                .Col = 1
                cboSelection.Top = .CellTop + .Top
                cboSelection.Left = .CellLeft + .Left
                cboSelection.Width = .CellWidth
                If Len(Trim(.TextMatrix(.row, 1))) > 0 Then cboSelection.ListIndex = findCboIndex(cboSelection, .TextMatrix(.row, 1))
            Case "PATHOLOGIST"
                txtString.Visible = False
                dtpDateSelection.Visible = False
                cboSelection.Visible = False
                cboPathologist2.Visible = True
                .Col = 1
                cboPathologist2.Top = .CellTop + .Top
                cboPathologist2.Left = .CellLeft + .Left
                cboPathologist2.Width = .CellWidth
                If Len(Trim(.TextMatrix(.row, 1))) > 0 Then cboPathologist2.ListIndex = findCboIndex(cboPathologist2, .TextMatrix(.row, 1))
            Case Else
                txtString.Visible = False
                dtpDateSelection.Visible = False
                cboSelection.Visible = False
                cboPathologist2.Visible = False
        End Select
    End If
    End With
Else
    With msfgSampleDetails
        If .TextMatrix(.row, 0) = "SPECIMEN REMARKS" Then
            If .TextMatrix(1, 1) = "CANCEL" Then
                txtSpecimenRemarks.text = .TextMatrix(2, 1)
                txtSpecimenRemarks.Visible = True
                txtSpecimenRemarks.SetFocus
                .Col = 1
                txtSpecimenRemarks.Width = .CellWidth
                txtSpecimenRemarks.height = .CellHeight
                txtSpecimenRemarks.Top = .CellTop + .Top
                txtSpecimenRemarks.Left = .CellLeft + .Left
            End If
        End If
    End With
End If

End Sub

Private Sub tbrCommands_ButtonClick(ByVal Button As MSComctlLib.Button)
'DoEvents
AutoUnload = False
Select Case Button.Key
    Case "checkin"
        Me.MousePointer = 11
        mnuCheckIn_Click
        Me.MousePointer = 0
    Case "barcode"
        Me.MousePointer = 11
        mnuPrintLabel_Click
        Me.MousePointer = 0
    Case "save"
        Me.MousePointer = 11
        mnuSave_Click
        Me.MousePointer = 0
    Case "approve"
        Me.MousePointer = 11
        tbrCommands.Buttons("approve").enabled = False
        mnuApprove_Click
        tbrCommands.Buttons("approve").enabled = True
        Me.MousePointer = 0
    Case "print"
        Me.MousePointer = 11
        mnuPrint_Click
        Me.MousePointer = 0
    Case "preview"
        Me.MousePointer = 11
        mnuSavePreview_Click
        Me.MousePointer = 0
    Case "release"
        Me.MousePointer = 11
        ReleaseResult
        Me.MousePointer = 0
    Case "unapprove"
        Me.MousePointer = 11
        mnuUnapprove_Click
        Me.MousePointer = 0
    Case "autoresult"
        Me.MousePointer = 11
        mnuInstrumentResult_Click
        Me.MousePointer = 0
    Case "cancel"
        Me.MousePointer = 11
        CancelSpecimen tbrCommands.Buttons("cancel").Caption
        Me.MousePointer = 0
    Case "close"
        mnuClose_Click
    Case "first"
        Me.MousePointer = 11
        RemoveRequestLock
        CurrentCount = 0
        processSampleID
        msfgSampleDetails.TextMatrix(0, 1) = "0"
        SetPatientDetails
        SetGridSampleDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
        CheckInstrumentResult
        HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
        Me.MousePointer = 0
    Case "previous"
        Me.MousePointer = 11
        RemoveRequestLock
        CurrentCount = CurrentCount - 1
        processSampleID
        msfgSampleDetails.TextMatrix(0, 1) = "0"
        SetPatientDetails
        SetGridSampleDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
        CheckInstrumentResult
        HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
        Me.MousePointer = 0
    Case "next"
        Me.MousePointer = 11
        RemoveRequestLock
        CurrentCount = CurrentCount + 1
        processSampleID
        msfgSampleDetails.TextMatrix(0, 1) = "0"
        SetPatientDetails
        SetGridSampleDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
        CheckInstrumentResult
        HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
        Me.MousePointer = 0
    Case "last"
        Me.MousePointer = 11
        RemoveRequestLock
        CurrentCount = SampleCount - 1
        processSampleID
        msfgSampleDetails.TextMatrix(0, 1) = "0"
        SetPatientDetails
        SetGridSampleDetails
        InstrumentResultsUsed = ""
        txtRemarks_Change
        CheckInstrumentResult
        HandleSupplementaryResult msfgPatientInfo.TextMatrix(2, 1)
        Me.MousePointer = 0
End Select
End Sub

Private Sub setNavigation()
Me.Caption = "Result Entry and Verification - [" & CurrentCount + 1 & " of " & SampleCount & "]"
If SampleCount = 1 Then
    tbrCommands.Buttons("first").enabled = False
    tbrCommands.Buttons("previous").enabled = False
    tbrCommands.Buttons("next").enabled = False
    tbrCommands.Buttons("last").enabled = False
    tbrCommands.Buttons("first").Visible = False
    tbrCommands.Buttons("previous").Visible = False
    tbrCommands.Buttons("next").Visible = False
    tbrCommands.Buttons("last").Visible = False
    tbrCommands.Buttons("sep01").Visible = False
    Me.Caption = "Result Entry and Verification - [1 of 1]"
ElseIf CurrentCount >= SampleCount - 1 Then
    CurrentCount = SampleCount - 1
    tbrCommands.Buttons("first").enabled = True
    tbrCommands.Buttons("previous").enabled = True
    tbrCommands.Buttons("next").enabled = False
    tbrCommands.Buttons("last").enabled = False
ElseIf CurrentCount <= 0 Then
    CurrentCount = 0
    tbrCommands.Buttons("first").enabled = False
    tbrCommands.Buttons("previous").enabled = False
    tbrCommands.Buttons("next").enabled = True
    tbrCommands.Buttons("last").enabled = True
Else
    tbrCommands.Buttons("first").enabled = True
    tbrCommands.Buttons("previous").enabled = True
    tbrCommands.Buttons("next").enabled = True
    tbrCommands.Buttons("last").enabled = True
End If
End Sub

Private Sub setCommands(myStatus As String, Optional mShowCancel As Boolean = False)
Dim hasIresult As Boolean
Dim IresCount As Integer
Dim arrTemp() As String
arrTemp = Split(ySampleDetails, "^")
hasIresult = False
IresCount = 0
tbrCommands.Buttons("print").Caption = "Print"
mnuPrint.Caption = "Print"
Select Case Trim(myStatus)
    Case "0"
       tbrCommands.Buttons("checkin").enabled = True
       tbrCommands.Buttons("barcode").enabled = False
       tbrCommands.Buttons("autoresult").enabled = False
       tbrCommands.Buttons("save").enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       tbrCommands.Buttons("unapprove").enabled = False
       tbrCommands.Buttons("preview").enabled = False
       tbrCommands.Buttons("print").enabled = False
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = True
       mnuPrintLabel.enabled = False
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = False
       mnuSavePreview.enabled = False
       mnuUnapprove.enabled = False
       mnuPreview.enabled = False
       mnuPrint.enabled = False
       mnuEditReq.enabled = True
       OpenResult = False
    Case "1"
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = True
       tbrCommands.Buttons("autoresult").enabled = False
       tbrCommands.Buttons("save").enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = True
       tbrCommands.Buttons("preview").enabled = True
       tbrCommands.Buttons("print").enabled = True
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = True
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = True
       mnuSavePreview.enabled = True
       mnuPreview.enabled = True
       mnuPrint.enabled = False
       mnuEditReq.enabled = True
       OpenResult = True
       mnuPrint.Caption = "Initial Print"
       tbrCommands.Buttons("print").Caption = "Initial Print"
'       Me.Icon = imgList.Overlay("checkin", 1)
    Case "2"
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = True
       tbrCommands.Buttons("autoresult").enabled = False
       tbrCommands.Buttons("save").enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       tbrCommands.Buttons("preview").enabled = False
       tbrCommands.Buttons("print").enabled = False
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = True
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = False
       mnuSavePreview.enabled = False
       mnuPreview.enabled = False
       mnuPrint.enabled = False
       mnuEditReq.enabled = False
       OpenResult = False
    Case "3"
       IresCount = hasInstrumentResult
       If IresCount > 0 Then
           hasIresult = True
           tbrCommands.Buttons("autoresult").Caption = CapIresult & " (" & IresCount & ")"
        Else
           tbrCommands.Buttons("autoresult").Caption = CapIresult
       End If
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = True
       tbrCommands.Buttons("autoresult").enabled = hasIresult
       tbrCommands.Buttons("save").enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = True
       tbrCommands.Buttons("preview").enabled = True
       tbrCommands.Buttons("print").enabled = True
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = True
       mnuInstrumentResult.enabled = True
       mnuSave.enabled = True
       mnuSavePreview.enabled = True
       mnuPreview.enabled = True
       mnuPrint.enabled = False
       mnuEditReq.enabled = True
       OpenResult = True
       mnuPrint.Caption = "Initial Print"
       tbrCommands.Buttons("print").Caption = "Initial Print"
    Case "4"
       IresCount = hasInstrumentResult
       If IresCount > 0 Then
           hasIresult = True
           tbrCommands.Buttons("autoresult").Caption = CapIresult & " (" & IresCount & ")"
        Else
           tbrCommands.Buttons("autoresult").Caption = CapIresult
       End If
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = True
       tbrCommands.Buttons("autoresult").enabled = hasIresult
       tbrCommands.Buttons("save").enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = True
       tbrCommands.Buttons("preview").enabled = True
       tbrCommands.Buttons("print").enabled = True
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = True
       mnuInstrumentResult.enabled = hasIresult
       mnuSave.enabled = True
       mnuSavePreview.enabled = True
       mnuPreview.enabled = True
       mnuPrint.enabled = True
       mnuEditReq.enabled = True
       OpenResult = True
       mnuPrint.Caption = "Initial Print"
       tbrCommands.Buttons("print").Caption = "Initial Print"
    Case "5"
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = False
       IresCount = hasInstrumentResult
       If IresCount > 0 Then
           hasIresult = True
           tbrCommands.Buttons("autoresult").Caption = CapIresult & " (" & IresCount & ")"
        Else
           tbrCommands.Buttons("autoresult").Caption = CapIresult
       End If
       tbrCommands.Buttons("autoresult").enabled = hasIresult
       tbrCommands.Buttons("save").enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       If arrTemp(7) = "1" Then
        tbrCommands.Buttons("preview").enabled = True
        tbrCommands.Buttons("print").Caption = "Initial Printout"
        If Val(FindSettings("ALL", "RESFRM", "ENABLEPRINTINITIAL", "0")) = 1 Then
            tbrCommands.Buttons("print").enabled = True
        Else
            tbrCommands.Buttons("print").enabled = False
        End If
        tbrCommands.Buttons("release").Visible = True
       Else
        tbrCommands.Buttons("preview").enabled = True
        tbrCommands.Buttons("print").enabled = True
        tbrCommands.Buttons("release").Visible = False
       End If
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = False
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = False
       mnuSavePreview.enabled = False
       mnuPreview.enabled = True
       mnuPrint.enabled = True
       mnuEditReq.enabled = False
       OpenResult = False
    Case "6"
       IresCount = hasInstrumentResult
       If IresCount > 0 Then
           hasIresult = True
           tbrCommands.Buttons("autoresult").Caption = CapIresult & " (" & IresCount & ")"
        Else
           tbrCommands.Buttons("autoresult").Caption = CapIresult
       End If
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = True
       tbrCommands.Buttons("autoresult").enabled = hasIresult
       tbrCommands.Buttons("save").enabled = True
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       tbrCommands.Buttons("preview").enabled = True
       tbrCommands.Buttons("print").enabled = False
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = True
       mnuInstrumentResult.enabled = hasIresult
       mnuSave.enabled = True
       mnuSavePreview.enabled = False
       mnuPreview.enabled = True
       mnuPrint.enabled = False
       mnuEditReq.enabled = True
       OpenResult = True
    Case "7"
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = False
       tbrCommands.Buttons("autoresult").enabled = False
       tbrCommands.Buttons("save").enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       tbrCommands.Buttons("preview").enabled = False
       tbrCommands.Buttons("print").enabled = False
       tbrCommands.Buttons("unapprove").enabled = False
       tbrCommands.Buttons("approve").enabled = False
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = False
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = False
       mnuSavePreview.enabled = False
       mnuUnapprove.enabled = False
       mnuPreview.enabled = False
       mnuPrint.enabled = False
       mnuEditReq.enabled = False
       OpenResult = False
    Case "LOCKED"
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = False
       tbrCommands.Buttons("autoresult").enabled = False
       tbrCommands.Buttons("save").enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       tbrCommands.Buttons("preview").enabled = False
       tbrCommands.Buttons("print").enabled = False
       tbrCommands.Buttons("unapprove").enabled = False
       tbrCommands.Buttons("approve").enabled = False
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = False
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = False
       mnuSavePreview.enabled = False
       mnuUnapprove.enabled = False
       mnuPreview.enabled = False
       mnuPrint.enabled = False
       mnuEditReq.enabled = False
       OpenResult = False
End Select
If mShowCancel Then
    tbrCommands.Buttons("cancel").Visible = True
       tbrCommands.Buttons("checkin").enabled = False
       tbrCommands.Buttons("barcode").enabled = False
       tbrCommands.Buttons("autoresult").enabled = False
       tbrCommands.Buttons("save").enabled = False
       tbrCommands.Buttons("save").ButtonMenus("savepreview").enabled = False
       tbrCommands.Buttons("preview").enabled = False
       tbrCommands.Buttons("print").enabled = False
       tbrCommands.Buttons("unapprove").enabled = False
       tbrCommands.Buttons("approve").enabled = False
       tbrCommands.Buttons("release").Visible = False
       mnuCheckIn.enabled = False
       mnuPrintLabel.enabled = False
       mnuInstrumentResult.enabled = False
       mnuSave.enabled = False
       mnuSavePreview.enabled = False
       mnuUnapprove.enabled = False
       mnuPreview.enabled = False
       mnuPrint.enabled = False
       tbrCommands.Buttons("unapprove").Visible = False
       tbrCommands.Buttons("approve").Visible = False
Else
    tbrCommands.Buttons("cancel").Visible = False
End If
End Sub

Private Sub setExamEntry(mRID As String, mSpecimen As String, Optional mSupplementary As String = "0")
Dim rstTemp As ADODB.Recordset
If Trim(Len(mSupplementary)) = 0 Then mSupplementary = "0"
'msfgResult.Redraw = False
If mSupplementary = "0" Then
    Set rstTemp = myConnection.Execute("sp_DisplayResultEntry2 '" & mRID & "','" & ySectionCode & "','" & mSpecimen & "'")
Else
    Set rstTemp = myConnection.Execute("sp_DisplayResultEntrySupplementary '" & mRID & "','" & ySectionCode & "','" & mSpecimen & "','" & mSupplementary & "'")
End If
If rstTemp.RecordCount > 0 Then
    Set msfgResult.DataSource = rstTemp
    AssignToArray rstTemp
    msfgResult.Visible = True
    SetGrid
    AutoResizeRow
'        SetSavedResults
'        lblDiff.Caption = getTotalDiff
Else
    msfgResult.Visible = False
End If
'msfgResult.Redraw = True
End Sub

Private Sub AssignToArray(rstTemp As ADODB.Recordset)
Dim ctr As Integer
Dim FldCount As Integer
With rstTemp
    If .RecordCount > 0 Then
        ReDim ArrGrid(.RecordCount, .Fields.Count) As String
        FldCount = .Fields.Count - 1
        .MoveFirst
        Do While Not .EOF
            For ctr = 0 To FldCount
                ArrGrid(.AbsolutePosition - 1, ctr) = .Fields(ctr).Value & ""
            Next ctr
        .MoveNext
        Loop
    End If
End With
End Sub

Private Sub SetGrid()
Dim ctr As Integer
Dim ctr2 As Integer
Dim totalHeight As Long
Dim mAddHeight As Boolean
Dim PrevGroupRow As Long
Dim PrevGroupRow2 As Long
Dim TestSingle As String
Dim TestGroup As String
Dim TestGroup2 As String
TestGroup = ""
TestGroup2 = ""
TestSingle = ""
With msfgResult
    .Redraw = False
    .Top = tbrCommands.Top + tbrCommands.height + 10
    .Left = picPatientDemo.Left + picPatientDemo.Width
    .height = Me.ScaleHeight - tbrCommands.height - 1500
    .Width = (Me.ScaleWidth - picPatientDemo.Width) '- 100
    Select Case ySectionCode
        Case "CHEM", "PLMO", "PULMO"
            If mShowSI = "1" Then
                .ColWidth(0) = .Width * 0.03 - (3 * 3) 'Fixed
                .ColWidth(1) = .Width * 0.15 - (15 * 3) 'ExamName
                .ColWidth(2) = .Width * 0.15 - (15 * 3) 'Original Result
                .ColWidth(3) = .Width * 0.15 - (15 * 3) 'Edited Result
                .ColWidth(4) = .Width * 0.15 - (15 * 3)  'Normal Values
                .ColWidth(5) = .Width * 0.07 - (7 * 3)  'Status
                .ColWidth(15) = .Width * 0.14 - (14 * 3) '
                .ColWidth(16) = .Width * 0.14 - (14 * 3) '
                .ColWidth(17) = 0   'DilutionSI
                .ColWidth(18) = 0   'Additional Profile
                .ColWidth(19) = 0 'Formula
                .ColWidth(20) = 0 'High - Low Flags
                .ColWidth(21) = 0   'Exam Notes
                .ColWidth(22) = 0   'Exam Type
                .ColWidth(23) = 0   'Exam Type Values
                .ColWidth(24) = 0
                .ColWidth(25) = 0
                .ColWidth(26) = 0
                .ColWidth(27) = 0
                .ColWidth(28) = 0
                .ColWidth(29) = 0
                .ColWidth(30) = 0
            Else
                .ColWidth(0) = .Width * 0.05 - (30 * 3)
                .ColWidth(1) = .Width * 0.25 - (30 * 3)
                .ColWidth(2) = .Width * 0.15 - (20 * 3)
                .ColWidth(3) = .Width * 0.15 - (10 * 3)
                .ColWidth(4) = .Width * 0.2 - (10 * 3)
                .ColWidth(5) = .Width * 0.2 - (10 * 3)
                .ColWidth(15) = 0
                .ColWidth(16) = 0
                .ColWidth(17) = 0   'DilutionSI
                .ColWidth(18) = 0   'Additional Profile
                .ColWidth(19) = 0 'Formula
                .ColWidth(20) = 0 'High - Low Flags
                .ColWidth(21) = 0   'Exam Notes
                .ColWidth(22) = 0   'Exam Type
                .ColWidth(23) = 0   'Exam Type Values
                .ColWidth(24) = 0
                .ColWidth(25) = 0
                .ColWidth(26) = 0
                .ColWidth(27) = 0
                .ColWidth(28) = 0
                .ColWidth(29) = 0
                .ColWidth(30) = 0
            End If
            .ColWidth(6) = 0 'Instrument Exam Name
            .ColWidth(7) = 0 'Dilution
            .ColWidth(8) = 0 'Data Format
            .ColWidth(9) = 0 'Exam ID
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0
            .ColWidth(13) = 0   'FactorOP
            .ColWidth(14) = 0   'UnitSI
            .ColWidth(17) = 0   'DilutionSI
            .ColWidth(18) = 0   'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Type
            .ColWidth(23) = 0
            .ColWidth(24) = 0
            .ColWidth(25) = 0
            .ColWidth(26) = 0
            .ColWidth(27) = 0
            .ColWidth(28) = 0
            .ColWidth(29) = 0
            .ColWidth(30) = 0
        Case "HEMA", "MCRO", "MICRO"
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(8) = 0
            .ColWidth(9) = 0
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0 'Unit
            .ColWidth(13) = 0 'FactorOP
            .ColWidth(14) = 0 'UnitSI
            .ColWidth(17) = 0 'DilutionSI
            .ColWidth(18) = 0 'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Type
            .ColWidth(23) = 0   'Exam Type Values
            .ColWidth(24) = 0
            .ColWidth(25) = 0
            .ColWidth(26) = 0
            .ColWidth(27) = 0
            .ColWidth(28) = 0
            .ColWidth(29) = 0
            .ColWidth(30) = 0
            If mShowSI Then
                .ColWidth(0) = .Width * 0.03 - (3 * 3) 'Fixed
                .ColWidth(1) = .Width * 0.15 - (15 * 3) 'ExamName
                .ColWidth(2) = .Width * 0.15 - (15 * 3) 'Original Result
                .ColWidth(3) = .Width * 0.15 - (15 * 3) 'Edited Result
                .ColWidth(4) = .Width * 0.15 - (15 * 3)  'Normal Values
                .ColWidth(5) = .Width * 0.07 - (7 * 3)  'Status
                .ColWidth(15) = .Width * 0.14 - (14 * 3)
                .ColWidth(16) = .Width * 0.14 - (14 * 3)
            Else
                .ColWidth(0) = .Width * 0.05 - (30 * 3)
                .ColWidth(1) = .Width * 0.25 - (30 * 3)
                .ColWidth(2) = .Width * 0.15 - (20 * 3)
                .ColWidth(3) = .Width * 0.15 - (10 * 3)
                .ColWidth(4) = .Width * 0.2 - (10 * 3)
                .ColWidth(5) = .Width * 0.2 - (10 * 3)
                .ColWidth(15) = 0 'ResultSI
                .ColWidth(16) = 0 'NVSI
            End If
        Case "IMMU"
            .ColWidth(0) = .Width * 0.05 - (30 * 3)
            .ColWidth(1) = .Width * 0.25 - (30 * 3)
            .ColWidth(2) = .Width * 0.15 - (20 * 3)
            .ColWidth(3) = .Width * 0.15 - (10 * 3)
            .ColWidth(4) = .Width * 0.2 - (10 * 3)
            .ColWidth(5) = .Width * 0.2 - (10 * 3)
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(8) = 0
            .ColWidth(9) = 0
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0 'Unit
            .ColWidth(13) = 0 'FactorOP
            .ColWidth(14) = 0 'UnitSI
            .ColWidth(15) = 0 'ResultSI
            .ColWidth(16) = 0 'NVSI
            .ColWidth(17) = 0 'DilutionSI
            .ColWidth(18) = 0 'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Notes
            .ColWidth(23) = 0   'Exam Type Values
            .ColWidth(24) = 0
            .ColWidth(25) = 0
            .ColWidth(26) = 0
            .ColWidth(27) = 0
            .ColWidth(28) = 0
            .ColWidth(29) = 0
            .ColWidth(30) = 0
        Case Else
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(8) = 0
            .ColWidth(9) = 0
            .ColWidth(10) = 0
            .ColWidth(11) = 0
            .ColWidth(12) = 0 'Unit
            .ColWidth(13) = 0 'FactorOP
            .ColWidth(14) = 0 'UnitSI
            .ColWidth(17) = 0 'DilutionSI
            .ColWidth(18) = 0 'Additional Profile
            .ColWidth(19) = 0 'Formula
            .ColWidth(20) = 0 'High - Low Flags
            .ColWidth(21) = 0   'Exam Notes
            .ColWidth(22) = 0   'Exam Type
            .ColWidth(23) = 0   'Exam Type Values
            .ColWidth(24) = 0
            .ColWidth(25) = 0
            .ColWidth(26) = 0
            .ColWidth(27) = 0
            .ColWidth(28) = 0
            .ColWidth(29) = 0
            .ColWidth(30) = 0
            If mShowSI Then
                .ColWidth(0) = .Width * 0.03 - (3 * 3) 'Fixed
                .ColWidth(1) = .Width * 0.15 - (15 * 3) 'ExamName
                .ColWidth(2) = .Width * 0.15 - (15 * 3) 'Original Result
                .ColWidth(3) = .Width * 0.15 - (15 * 3) 'Edited Result
                .ColWidth(4) = .Width * 0.15 - (15 * 3)  'Normal Values
                .ColWidth(5) = .Width * 0.07 - (7 * 3)  'Status
                .ColWidth(15) = .Width * 0.14 - (14 * 3)
                .ColWidth(16) = .Width * 0.14 - (14 * 3)
            Else
                .ColWidth(0) = .Width * 0.05 - (30 * 3)
                .ColWidth(1) = .Width * 0.25 - (30 * 3)
                .ColWidth(2) = .Width * 0.15 - (20 * 3)
                .ColWidth(3) = .Width * 0.15 - (10 * 3)
                .ColWidth(4) = .Width * 0.2 - (10 * 3)
                .ColWidth(5) = .Width * 0.2 - (10 * 3)
                .ColWidth(15) = 0 'ResultSI
                .ColWidth(16) = 0 'NVSI
            End If
    End Select
    .ColWidth(27) = 0 'Supplementary
    If mShowSI Then
        If Val(GetSetting("HostForms2_SA", "Settings", "ReverseSI", "0")) = 1 Then
            .TextMatrix(0, 3) = "Result"
            .TextMatrix(0, 4) = "Range"
            .TextMatrix(0, 15) = "Result(D)"
            .TextMatrix(0, 16) = "Range(D)"
        Else
            .TextMatrix(0, 3) = "Result"
            .TextMatrix(0, 4) = "Range"
            .TextMatrix(0, 15) = "Result(D)"
            .TextMatrix(0, 16) = "Range(D)"
        End If
    End If
    If Val(GetSetting("HostForms2_SA", "Settings", "Remarks", "1")) = 1 Then
        lblRemarks.Visible = True
        txtRemarks.Visible = True
        lblRemarks.Top = .Top + .height + 10
        txtRemarks.Top = lblRemarks.Top + lblRemarks.height
        txtRemarks.height = Me.ScaleHeight - .height - lblRemarks.height - tbrCommands.height
        lblTextDiff.Top = lblRemarks.Top
        lblDiff.Top = lblTextDiff.Top + lblTextDiff.height
        lblDiff.height = Me.height - lblDiff.Top - 100
        If OpenResult Then txtRemarks.enabled = True Else txtRemarks.enabled = False
        If .Visible Then
            If Not hasDiff Then
                txtRemarks.Width = msfgResult.Width
                lblRemarks.Width = msfgResult.Width
                lblRemarks.Left = msfgResult.Left
                txtRemarks.Left = msfgResult.Left
            Else
                lblRemarks.Width = (.Width - (lblTextDiff.Width))
                txtRemarks.Width = lblRemarks.Width
                lblRemarks.Left = lblTextDiff.Left + lblTextDiff.Width
                txtRemarks.Left = lblTextDiff.Left + lblTextDiff.Width
            End If
        Else
            lblRemarks.Visible = False
            txtRemarks.Visible = False
        End If
    Else
        lblRemarks.Visible = False
        txtRemarks.Visible = False
    End If
    totalHeight = .RowHeight(0)
    mAddHeight = True
    ctr = 1
    Do While ctr < .Rows
'-------------------------------------------
    If Trim(.TextMatrix(ctr, 18)) <> "99999" Then
        TestSingle = ""
        If Trim(TestGroup) <> Trim(.TextMatrix(ctr, 28)) Then
            TestGroup = .TextMatrix(ctr, 28)
            .Rows = .Rows + 1
            InsertRow msfgResult, ctr
            .row = ctr
            .MergeRow(ctr) = True
            For ctr2 = 1 To .Cols - 1
                .TextMatrix(ctr, ctr2) = TestGroup
                .Col = ctr2
                .CellBackColor = .BackColorFixed
                .CellForeColor = .ForeColorFixed
                .CellFontBold = True
                .CellFontSize = 12
                .CellAlignment = 4
            Next ctr2
            ctr = ctr + 1
        End If
        'If Len(Trim(TestGroup2)) = 0 And Len(Trim(.TextMatrix(ctr, 18))) > 0 Then
        If (Trim(TestGroup2) <> Trim(.TextMatrix(ctr, 18))) Or (Len(Trim(TestGroup2)) = 0 And Len(Trim(.TextMatrix(ctr, 18))) > 0) Then
            If Len(.TextMatrix(ctr, 18)) > 0 Then
                TestGroup2 = .TextMatrix(ctr, 18)
                .Rows = .Rows + 1
                InsertRow msfgResult, ctr
                .row = ctr
                .MergeRow(ctr) = True
                For ctr2 = 1 To .Cols - 1
                    .TextMatrix(ctr, ctr2) = TestGroup2
                    .Col = ctr2
                    .CellBackColor = .BackColorFixed
                    .CellForeColor = .ForeColorFixed
                    .CellFontBold = True
                    .CellFontSize = 8
                    .CellAlignment = 1
                Next ctr2
                ctr = ctr + 1
            End If
        End If
    Else
        If Len(Trim(TestGroup)) >= 0 And Len(Trim(TestSingle)) = 0 Then
            TestGroup = ""
            TestSingle = Trim(.TextMatrix(ctr, 28))
            PrevGroupRow = ctr
            .Rows = .Rows + 1
            InsertRow msfgResult, ctr
            .row = ctr
            .MergeRow(ctr) = True
            For ctr2 = 1 To .Cols - 1
                .TextMatrix(PrevGroupRow, ctr2) = TestSingle
                .Col = ctr2
                .CellBackColor = .BackColorFixed
                .CellForeColor = .ForeColorFixed
                .CellFontBold = True
                .CellFontSize = 9
                .CellAlignment = 4
            Next ctr2
            ctr = ctr + 1
        ElseIf Len(Trim(TestGroup)) = 0 And Len(Trim(TestSingle)) > 0 Then
            TestSingle = TestSingle & ", " & .TextMatrix(ctr, 1)
            For ctr2 = 1 To .Cols - 1
                .TextMatrix(PrevGroupRow, ctr2) = TestSingle
                .Col = ctr2
                .CellBackColor = .BackColorFixed
                .CellForeColor = .ForeColorFixed
                .CellFontBold = True
                .CellFontSize = 9
                .CellAlignment = 4
            Next ctr2
        End If
    End If
'-------------------------------------------
        ctr = ctr + 1
    Loop
    For ctr = 1 To .Rows - 1
        .row = ctr
        If .TextMatrix(ctr, 22) = "SV" Then
            .RowHeight(ctr) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "SVHEIGHT", "3"))
        ElseIf .TextMatrix(ctr, 22) = "FT" Then
            .RowHeight(ctr) = 315 * Val(GetSetting("HostForms2_SA", "ResultEntry", "FTHEIGHT", "5"))
            .MergeRow(ctr) = True
        ElseIf .TextMatrix(ctr, 22) = "CF" Then
            .RowHeight(ctr) = 315 * 2
            .TextMatrix(ctr, 3) = .TextMatrix(ctr, 1)
            .MergeRow(ctr) = True
            .Col = 3
            .row = ctr
            .CellFontSize = 12
            .CellFontBold = True
            .CellBackColor = vbButtonFace
            .CellForeColor = vbButtonText
        ElseIf .TextMatrix(ctr, 22) = "CV" Then
            .RowHeight(ctr) = 315 * 6
            .MergeRow(ctr) = True
            .Col = 3
            .row = ctr
            .CellFontSize = 12
            .CellFontBold = True
            .CellBackColor = vbButtonFace
            .CellForeColor = vbButtonText
        Else
            .RowHeight(ctr) = 315
        End If
        totalHeight = totalHeight + .RowHeight(ctr)
        If totalHeight > .height And mAddHeight Then
            .height = (totalHeight - 315) - 20
            mAddHeight = False
        End If
        .Col = 1
        .CellBackColor = .BackColorFixed
        .CellForeColor = .ForeColorFixed
        .Col = 2
        .CellBackColor = .BackColorFixed
        .CellForeColor = .ForeColorFixed
'        If .TextMatrix(ctr, 22) = "CF" Then
'            .Col = 3
'            .CellFontBold = True
'            .CellFontSize = 10
'            .CellAlignment = 4
'        End If
    Next ctr
    If totalHeight > .height Then
        VScroll.Visible = False
    Else
        VScroll.Width = 280
        VScroll.Move (.Left + .Width) - (VScroll.Width), .Top + 10, VScroll.Width, .height - 30
        VScroll.Visible = True
    End If
    If AllFreeText Then
        .MergeRow(0) = True
        For ctr = 4 To 16
            .TextMatrix(0, ctr) = .TextMatrix(0, 3)
        Next ctr
    Else
        If Len(Trim(lblClassName.Caption)) > 0 And .Visible Then
           .TextMatrix(0, 4) = "Normal Values - " & lblClassName.Caption
        End If
    End If
    If hasInstrumentResult = 0 Then
        .ColWidth(3) = .ColWidth(3) + .ColWidth(2)
        .ColWidth(2) = 0
    End If
    If .Visible Then
        If .Rows > 1 Then
            .Col = 3
            txtEntry.text = .TextMatrix(.row, 3)
            txtEntry.Width = .CellWidth
            txtEntry.height = .CellHeight
            txtEntry.Top = .CellTop + .Top
            txtEntry.Left = .CellLeft + .Left
        End If
    End If
'-------------------------------------------
    .Rows = .Rows + 1
    .row = .Rows - 1
    .MergeRow(.row) = True
    For ctr2 = 0 To .Cols - 1
        If ctr2 > 0 Then
            .TextMatrix(.row, ctr2) = "---END OF REPORT---"
            .Col = ctr2
            .CellBackColor = vbRed
            .CellForeColor = vbWhite
            .CellFontBold = True
            .CellFontSize = 8.25
            .CellAlignment = 4
        Else
            .Col = ctr2
            .CellBackColor = vbRed
            .CellForeColor = vbWhite
        End If
    Next ctr2
'-------------------------------------------
    TestGroup = ""
    TestGroup2 = ""
    TestSingle = ""
    For ctr = 1 To .Rows - 1
        If .TextMatrix(ctr, 1) = .TextMatrix(ctr, 2) And Len(Trim(TestGroup)) = 0 Then
            TestGroup = .TextMatrix(ctr, 1)
            PrevGroupRow = ctr
            TestGroup2 = ""
            TestSingle = ""
        ElseIf .TextMatrix(ctr, 1) = .TextMatrix(ctr, 2) And Len(Trim(TestGroup)) <> 0 And TestSingle = "ONE" Then
            If PrevGroupRow2 > 0 And PrevGroupRow > 0 Then
                .row = PrevGroupRow
                For ctr2 = 1 To .Cols - 1
                    .TextMatrix(PrevGroupRow, ctr2) = .TextMatrix(PrevGroupRow, ctr2) & ", " & .TextMatrix(PrevGroupRow2, ctr2)
                    .TextMatrix(PrevGroupRow2, ctr2) = ""
                    .Col = ctr2
                    .CellFontBold = True
                    .CellFontSize = 9
                    .CellAlignment = 4
                Next ctr2
                TestGroup = .TextMatrix(PrevGroupRow, 1)
                .RowHeight(PrevGroupRow2) = 0
                PrevGroupRow2 = ctr
                TestSingle = ""
            Else
                TestSingle = ""
                PrevGroupRow2 = ctr
                TestGroup2 = .TextMatrix(ctr, 1)
            End If
        ElseIf .TextMatrix(ctr, 1) <> .TextMatrix(ctr, 2) And TestSingle = "" Then
            TestSingle = "ONE"
        ElseIf .TextMatrix(ctr, 1) <> .TextMatrix(ctr, 2) And TestSingle = "" Then
            TestSingle = "ONE"
        ElseIf .TextMatrix(ctr, 1) <> .TextMatrix(ctr, 2) And (TestSingle = "ONE" Or TestSingle <> "") Then
            TestSingle = "MULTIPLE"
            TestGroup = ""
            TestGroup2 = ""
            PrevGroupRow = 0
            PrevGroupRow2 = 0
        ElseIf .TextMatrix(ctr, 1) <> .TextMatrix(ctr, 2) And .TextMatrix(ctr, 1) = .TextMatrix(PrevGroupRow, 1) And TestSingle = "ONE" Then
        End If
    Next ctr
.Redraw = True
End With
End Sub

Public Sub InsertRow(msf As MSHFlexGrid, row As Integer)
    Dim intRow As Integer
    Dim intCol As Integer
    Dim mBackColor As Long
    Dim mForeColor As Long
    Dim mAllign As Integer
    Dim mFontSize As Integer
    Dim mFontBold As Integer
    Dim pBackColor As Long
    Dim pForeColor As Long
    Dim pAllign As Integer
    Dim pFontSize As Integer
    Dim pFontBold As Integer
    msf.row = msf.Rows - 1
    msf.Col = 1
    
    msf.CellBackColor = msf.BackColorFixed
    msf.CellForeColor = msf.ForeColorFixed
    msf.Col = 2
    msf.CellBackColor = msf.BackColorFixed
    msf.CellForeColor = msf.ForeColorFixed
    For intRow = msf.Rows - 1 To row Step -1
        For intCol = 0 To msf.Cols - 1
            
            msf.row = intRow - 1
            msf.Col = intCol
            mBackColor = msf.CellBackColor
            mForeColor = msf.CellForeColor
            mAllign = msf.CellAlignment
            mFontSize = msf.CellFontSize
            mFontBold = msf.CellFontBold
            
            msf.row = intRow
            pBackColor = msf.CellBackColor
            pForeColor = msf.CellForeColor
            If intRow = msf.Rows - 1 Then
                pAllign = msf.CellAlignment
                pFontSize = msf.CellFontSize
                pFontBold = msf.CellFontBold
            Else
                pAllign = 1
                pFontSize = 8.25
                pFontBold = False
            End If
            
            If intCol > 1 Then
                msf.CellBackColor = vbWhite
                msf.CellForeColor = vbBlack
            Else
                msf.CellBackColor = mBackColor
                msf.CellForeColor = mForeColor
            End If
            msf.CellAlignment = mAllign
            msf.CellFontSize = mFontSize
            msf.CellFontBold = mFontBold
            
            msf.row = intRow
            
            msf.TextMatrix(intRow, intCol) = msf.TextMatrix(intRow - 1, intCol)
        Next
        msf.MergeRow(intRow) = msf.MergeRow(intRow - 1)
        msf.RowHeight(intRow) = msf.RowHeight(intRow - 1)
'        msf.row = row
'        msf.CellAlignment = pAllign
'        msf.CellFontSize = pFontSize
'        msf.CellFontBold = pFontBold
   
    Next
    For intCol = 0 To msf.Cols - 1
        msf.TextMatrix(row, intCol) = ""
    Next
End Sub

Private Function FindVisibleRows(myGrid As MSHFlexGrid, Optional mDefault As Integer = 28) As Integer
Dim ctr As Integer
With myGrid
    For ctr = 1 To .Rows - 1
        If Not .RowIsVisible(ctr) Then
            ctr = ctr - 2
            Exit For
        End If
    Next ctr
End With
If ctr > mDefault Then
    FindVisibleRows = mDefault
Else
    FindVisibleRows = mDefault
End If
End Function

Private Sub FillCheckList(myStr As String)
Dim rstSelection As ADODB.Recordset
Set rstSelection = myConnection.Execute("Select SelValues from tbSelectionValues where SelType = '" & myStr & "' order by SelSortOrder")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    lvwCheckValues.ListItems.Clear
    Do While Not rstSelection.EOF
        lvwCheckValues.ListItems.Add , , rstSelection.Fields("SelValues").Value & ""
        rstSelection.MoveNext
    Loop
End If
End Sub


Private Sub FillCBOResult(myStr As String)
Dim rstSelection As ADODB.Recordset
Set rstSelection = myConnection.Execute("Select SelValues from tbSelectionValues where SelType = '" & myStr & "' order by SelSortOrder")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    cboResult.Clear
    cboResult.AddItem ""
    Do While Not rstSelection.EOF
        cboResult.AddItem rstSelection.Fields("SelValues").Value
        rstSelection.MoveNext
    Loop
End If
End Sub

Private Sub FillLSTTemplate(myStr As String)
Dim rstSelection As ADODB.Recordset
Set rstSelection = myConnection.Execute("Select SelValues from tbSelectionValues where SelType = '" & myStr & "' order by SelSortOrder")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    lstTemplate.Clear
    Do While Not rstSelection.EOF
        lstTemplate.AddItem rstSelection.Fields("SelValues").Value
        rstSelection.MoveNext
    Loop
End If
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String, Optional mSetFocus As Boolean = False) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            If mSetFocus Then
                If cboTemp.Visible And cboTemp.enabled Then cboTemp.SetFocus
            End If
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
    If mSetFocus Then cboTemp.SetFocus
End With
End Function

Private Sub tbrCommands_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
Select Case ButtonMenu.Key
    Case "savepreview"
        mnuSavePreview_Click
End Select
End Sub

Private Sub tbrEdit_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
        Case "Save"
        Case "Copy"
        Case "Paste"
        Case "Cut"
        Case "Bold"
            If txtEntryStr.SelBold Then txtEntryStr.SelBold = False Else txtEntryStr.SelBold = True
        Case "Italic"
            If txtEntryStr.SelItalic Then txtEntryStr.SelItalic = False Else txtEntryStr.SelItalic = True
        Case "Underline"
            If txtEntryStr.SelUnderline Then txtEntryStr.SelUnderline = False Else txtEntryStr.SelUnderline = True
        Case "Align Left"
            txtEntryStr.SelAlignment = rtfLeft
        Case "Center"
            txtEntryStr.SelAlignment = rtfCenter
        Case "Align Right"
            txtEntryStr.SelAlignment = rtfRight
'        Case "Undo"
'            txtEntryStr
'        Case "Redo"
'            txtEntryStr.Redo
    End Select
End Sub

Private Sub tempPic_DblClick()
    ShowSpecimenTrack TrackSpecimen(msfgPatientInfo.TextMatrix(2, 1))
End Sub

Private Sub txtClassID_Change()
    lblClassName.Caption = ""
End Sub

Private Sub txtClassID_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then
    yClassForms.showSearchCode 8, txtClassID
    txtClassID.text = yClassForms.LastsearchID
    lblClassName.Caption = yClassForms.LastSearchName
End If
End Sub

Private Sub txtEntry_Change()
With msfgResult
'    .Redraw = False
    If Val(lblRow.Caption) < .Rows Then
        .TextMatrix(Val(lblRow.Caption), 3) = txtEntry.text
    End If
    setComputedValue
    setComputedValue
    setSIvalues
    setNValuesItem Val(lblRow.Caption)
    lblDiff.Caption = vbCrLf & getTotalDiff
    If fraPrevious.Visible Then
        SetGraphData Val(msfgResult.TextMatrix(CurrRow, 3)), msfgResult.TextMatrix(CurrRow, 4)
    End If
'    .Redraw = True
End With
End Sub

Private Sub txtEntry_GotFocus()
    With msfgResult
'        If Val(GetSetting("HostForms2_SA", "Settings", "HighLightRow", "0")) = 1 Then
'            HighLightRow msfgResult.Row, True
'        End If
        If Len(Trim(.TextMatrix(.row, 19))) = 0 Then
            txtEntry.Locked = False
'            txtEntry.BackColor = &HC0E0FF
            txtEntry.BackColor = HighlightBack
            txtEntry.ForeColor = HighlightText
        Else
            txtEntry.Locked = True
            txtEntry.BackColor = &H80000005
            txtEntry.ForeColor = vbBlack
        End If
'        txtEntry.Text = .TextMatrix(.row, 3)
    End With
    highLight
    highLight_bg
End Sub

Private Sub txtEntry_KeyDown(KeyCode As Integer, Shift As Integer)
Dim LastRow As Integer
With msfgResult
If KeyCode = vbKeyReturn Then
        If .row = .Rows - 1 Then
            .row = .row
            If txtRemarks.Visible Then txtRemarks.SetFocus
            txtEntry.Visible = False
            If fraPrevious.Visible Then fraPrevious.Visible = False
        Else
            LastRow = .row
            .row = .row + 1
            Do While Trim(.TextMatrix(.row, 1)) = Trim(.TextMatrix(.row, 2))
                If Trim(.TextMatrix(.row, 2)) = "---END OF REPORT---" Then
                    .row = LastRow
                    If txtRemarks.Visible Then
                        HighLightRow LastRow, False
                        BypassFocus = True
                        txtEntry.Visible = False
                        txtEntry_LostFocus
                        txtRemarks.SetFocus
                        Exit Sub
                    Else
                        LastRow = .row
                    End If
                End If
                .row = .row + 1
            Loop
            msfgResult_EnterCell
        End If
        highLight
End If
'If KeyCode = vbKeyRight And (txtEntry.SelStart = Len(txtEntry.Text) Or txtEntry.SelLength = Len(txtEntry.Text)) And .Col <> .Cols - 1 Then
'    .SetFocus
'    .Col = .Col + 1
'    msfgResult_EnterCell
'End If
'If KeyCode = vbKeyLeft And .Col <> 1 And txtEntry.SelStart = 0 Then
'    .SetFocus
'    .Col = .Col - 1
'    msfgResult_EnterCell
'End If
If KeyCode = vbKeyUp And .row > 1 Then
    If .TopRow = .row And .TopRow >= 1 Then
        .TopRow = .TopRow - 1
    End If
    LastRow = .row
    .row = .row - 1
    Do While Trim(.TextMatrix(.row, 1)) = Trim(.TextMatrix(.row, 2))
        .row = .row - 1
        If .row = 0 Then
            .row = LastRow
            Exit Do
        End If
    Loop
'    If .Visible Then .SetFocus
    msfgResult_EnterCell
End If
If KeyCode = vbKeyDown And .row <> .Rows - 1 Then
    .row = .row + 1
    LastRow = .row
    Do While Trim(.TextMatrix(.row, 1)) = Trim(.TextMatrix(.row, 2))
        If Trim(.TextMatrix(.row, 2)) = "---END OF REPORT---" Then
            .row = LastRow
            If txtRemarks.Visible Then
                txtRemarks.SetFocus
            End If
            Exit Do
        End If
        .row = .row + 1
    Loop
'    If .Visible Then .SetFocus
    msfgResult_EnterCell
End If
'If KeyCode = vbKeyF3 Then
'        .TextMatrix(.Row, 0) = yClassForms.showInputBox(.TextMatrix(.Row, 1) & " - String Value", , , .TextMatrix(.Row, 0), 50, , , True)
'        If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then
'            .Col = 0
'            .CellBackColor = .CellForeColor
'        Else
'            .Col = 0
'            .CellBackColor = .BackColorFixed
'        End If
'        .Visible = False
'        .Visible = True
'End If
If KeyCode = vbKeyF2 Then
    If IsNumeric(.TextMatrix(.row, 2)) Then txtEntry.text = Val(.TextMatrix(.row, 2) * Val(.TextMatrix(.row, 7)))
    txtEntry.text = Format(txtEntry.text, IIf((Len(Trim(.TextMatrix(.row, 8))) > 0), .TextMatrix(.row, 8), ""))
    'If txtEntry.SelLength > 0 Then txtEntry.SelStart = 0
End If
If KeyCode = vbKeyF10 Then
    If Len(Trim(.TextMatrix(.row, 21))) > 0 Then
        MsgBox .TextMatrix(.row, 21), vbOKOnly, "Details"
    End If
End If
If KeyCode = vbKeyF4 Then
    hideBlankInstrumentResults
    If .RowHeight(.row) <= 0 Then
        txtEntry.Visible = False
        If .RowIsVisible(.row) Then
            .row = .Rows - 1
        End If
    End If
    msfgResult_EnterCell
End If

If KeyCode = vbKeyRight And Shift = 2 Then
    OpenPrevious True, Val(txtEntry.text), .TextMatrix(.row, 4)
    KeyCode = 0
    Shift = 0
End If
If KeyCode = vbKeyLeft And Shift = 2 Then
    OpenPrevious False
    KeyCode = 0
    Shift = 0
End If
.Col = 3
End With
End Sub

Private Sub OpenPrevious(Optional mOpen As Boolean = True, Optional currentValue As Long = 0, Optional CurrentNV As String = "")
Dim rstPrev As ADODB.Recordset
Dim ctr As Integer
DoEvents
With msfgResult
If mOpen Then
    txtExamID.text = .TextMatrix(.row, 9)
    Set rstPrev = myConnection.Execute("sp_PreviousResult '" & msfgPatientInfo.TextMatrix(0, 1) & "','" & .TextMatrix(.row, 9) & "'")
    .Col = 4
    fraPrevious.Visible = True
    fraPrevious.Top = .Top
    fraPrevious.Left = .CellLeft + .Left
    fraPrevious.height = .height
    fraPrevious.BackColor = fraBody(0).BackColor
    fraPrevious.ForeColor = lblText(0).ForeColor
    lblPreviousTitle.Width = fraPrevious.Width
    msfgPrevious.Left = 10
    msfgPrevious.Top = picHeader.Top + picHeader.height + gphPrevious.height
    If rstPrev.RecordCount > 0 Then
        SetupGraph -20, 50
        SetupDatasets
        fraPrevious.Caption = "Previous Result(s) - " & Trim(.TextMatrix(.row, 1))
        lblPreviousTitle.Caption = fraPrevious.Caption
        msfgPrevious.Visible = True
        gphPrevious.Visible = True
        Set msfgPrevious.DataSource = rstPrev
        msfgPrevious.ColWidth(7) = 0
        msfgPrevious.ColWidth(8) = 0
        msfgPrevious.TextMatrix(0, 0) = "Date"
        msfgPrevious.WordWrap = True
        For ctr = 1 To msfgPrevious.Rows - 1
            If Len(Trim(msfgPrevious.TextMatrix(ctr, 7))) > 0 Then
                msfgPrevious.RowHeight(ctr) = 315 * 3
                msfgPrevious.TextMatrix(ctr, 2) = msfgPrevious.TextMatrix(ctr, 7)
            Else
                msfgPrevious.RowHeight(ctr) = 315
                msfgPrevious.TextMatrix(ctr, 2) = msfgPrevious.TextMatrix(ctr, 2)
            End If
        Next ctr
        If Val(GetSetting("HostForms2_SA", "Settings", "ReverseSI", "0")) = 1 Then
            msfgPrevious.TextMatrix(0, 2) = "Result(SI)"
            msfgPrevious.TextMatrix(0, 3) = "Range(SI)"
            msfgPrevious.TextMatrix(0, 4) = "Result(C)"
            msfgPrevious.TextMatrix(0, 5) = "Range(C)"
        Else
            msfgPrevious.TextMatrix(0, 2) = "Result(C)"
            msfgPrevious.TextMatrix(0, 3) = "Range(C)"
            msfgPrevious.TextMatrix(0, 4) = "Result(SI)"
            msfgPrevious.TextMatrix(0, 5) = "Range(SI)"
        End If
        msfgPrevious.TextMatrix(0, 6) = "Status"
        If mShowSI = 1 Then
            fraPrevious.Width = (.ColWidth(4) + .ColWidth(5) + .ColWidth(15) + .ColWidth(16))
            msfgPrevious.Width = fraPrevious.Width - 50
            msfgPrevious.height = fraPrevious.height - gphPrevious.height - picHeader.height '- 850
            msfgPrevious.ColWidth(0) = msfgPrevious.Width * 0.25 '- (30 * 3)
            msfgPrevious.ColWidth(1) = 0
            msfgPrevious.ColWidth(2) = msfgPrevious.Width * 0.15 '- (30 * 3)
            msfgPrevious.ColWidth(3) = msfgPrevious.Width * 0.15 '- (20 * 3)
            msfgPrevious.ColWidth(4) = msfgPrevious.Width * 0.15 '- (20 * 3)
            msfgPrevious.ColWidth(5) = msfgPrevious.Width * 0.15 '- (20 * 3)
            msfgPrevious.ColWidth(6) = msfgPrevious.Width * 0.15 '- (10 * 3)
            msfgPrevious.ColWidth(7) = 0
            msfgPrevious.ColWidth(8) = 0
        Else
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5)
            msfgPrevious.Width = fraPrevious.Width - 50
            msfgPrevious.height = fraPrevious.height - gphPrevious.height - picHeader.height  '- 850
            msfgPrevious.ColWidth(0) = msfgPrevious.Width * 0.3 '- (30 * 3)
            msfgPrevious.ColWidth(1) = 0
            msfgPrevious.ColWidth(2) = msfgPrevious.Width * 0.25 '- (30 * 3)
            msfgPrevious.ColWidth(3) = msfgPrevious.Width * 0.25 '- (20 * 3)
            msfgPrevious.ColWidth(4) = 0
            msfgPrevious.ColWidth(5) = 0
            msfgPrevious.ColWidth(6) = msfgPrevious.Width * 0.2 '- (10 * 3)
            msfgPrevious.ColWidth(7) = 0
            msfgPrevious.ColWidth(8) = 0
            msfgPrevious.TextMatrix(0, 2) = "Result"
            msfgPrevious.TextMatrix(0, 3) = "Range"
        End If
        msfgPrevious.ColSel = 7
        gphPrevious.Top = picHeader.Top + picHeader.height
        gphPrevious.Width = msfgPrevious.Width
        SetGraphData currentValue, CurrentNV
    Else
        fraPrevious.Caption = "No Previous Result for " & Trim(.TextMatrix(.row, 1))
        lblPreviousTitle.Caption = fraPrevious.Caption
        msfgPrevious.Visible = False
        gphPrevious.Visible = False
        If mShowSI = 1 Then
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5) + .ColWidth(15) + .ColWidth(16)
        Else
            fraPrevious.Width = .ColWidth(4) + .ColWidth(5)
        End If
    End If
    cmdHidePrevious.Left = fraPrevious.Width - cmdHidePrevious.Width - 100
    cmdHidePrevious.Top = fraPrevious.height - cmdHidePrevious.height - 100
Else
    If fraPrevious.Visible Then
        fraPrevious.Visible = False
    End If
End If
picHeader.Width = fraPrevious.Width
End With
End Sub

Private Sub SetupGraph(MinVal As Long, MaxVal As Long)
    With gphPrevious
        .BarWidth = 0.8
        .FixedPoints = 0
        .MaxValue = MaxVal
        .MinValue = MinVal
        .XGridInc = 1
        .YGridInc = 10
        .ShowAxis = True
        .ShowGrid = False
        .FadeIn = False
        .BackColor = RGB(255, 255, 255)
        .GridColor = RGB(200, 200, 200)
    End With
End Sub

Private Sub SetupDatasets()
Dim objDataset  As Dataset
    Set objDataset = gphPrevious.Datasets.Add
    With objDataset
        .ShowPoints = True
        .ShowLines = True
        .ShowBars = False
        .ShowCaps = True
        .LineColor = RGB(0, 0, 255)
        .PointColor = RGB(150, 150, 255)
    End With
    Set objDataset = gphPrevious.Datasets.Add
    With objDataset
        .Visible = True
        .ShowPoints = False
        .ShowLines = True
        .ShowBars = False
        .ShowCaps = False
        .LineColor = RGB(255, 0, 0)
        .PointColor = RGB(255, 150, 150)
    End With
    Set objDataset = gphPrevious.Datasets.Add
    With objDataset
        .Visible = True
        .ShowPoints = False
        .ShowLines = True
        .ShowBars = False
        .ShowCaps = False
        .LineColor = RGB(255, 0, 0)
        .PointColor = RGB(255, 150, 150)
    End With
End Sub

Private Sub SetGraphData(Optional mLatestValue As Long = 0, Optional mLatestNV As String = "")
Dim lngValue As Long
Dim ctr As Integer
Dim mLow As Long
Dim mHigh As Long
Dim tStr As String
Dim arrTemp() As String
Dim mLowest As Long
Dim mHighest As Long
If msfgPrevious.Cols > 2 Then
mLow = 0
mHigh = 0
mLowest = 0
mHighest = 0
    With gphPrevious
        .Redraw = False
        .Datasets.Item(1).Points.Clear
        .Datasets.Item(2).Points.Clear
        .Datasets.Item(3).Points.Clear
        For ctr = msfgPrevious.Rows - 1 To 1 Step -1
            tStr = msfgPrevious.TextMatrix(ctr, 3)
            If InStr(1, tStr, "-") Then
                arrTemp = Split(tStr, "-")
                If IsNumeric(arrTemp(0)) Then mLow = arrTemp(0) Else mLow = 0
                If IsNumeric(arrTemp(1)) Then mHigh = arrTemp(1) Else mHigh = 0
            End If
            
            If IsNumeric(msfgPrevious.TextMatrix(ctr, 2)) Then
                .Datasets.Item(1).Points.Add CLng(msfgPrevious.TextMatrix(ctr, 2))
                If mHighest < CLng(msfgPrevious.TextMatrix(ctr, 2)) Then mHighest = CLng(msfgPrevious.TextMatrix(ctr, 2))
                If mLowest > CLng(msfgPrevious.TextMatrix(ctr, 2)) Then mLowest = CLng(msfgPrevious.TextMatrix(ctr, 2))
            Else
                .Datasets.Item(1).Points.Add 0
            End If
            
            If mHighest < mHigh Then mHighest = mHigh
            If mLowest > mLow Then mLowest = mLow
            
            .Datasets.Item(2).Points.Add mLow
            .Datasets.Item(3).Points.Add mHigh

        Next ctr
        
        
        
        If IsNumeric(mLatestValue) Then
            .Datasets.Item(1).Points.Add mLatestValue
            If mHighest < mLatestValue Then mHighest = mLatestValue
            If mLowest > mLatestValue Then mLowest = mLatestValue
        Else
            .Datasets.Item(1).Points.Add 0
        End If
        
        
        tStr = Format(mLatestNV & "", ">")
        If InStr(1, tStr, "-") Then
            arrTemp = Split(tStr, "-")
            If IsNumeric(arrTemp(0)) Then mLow = arrTemp(0) Else mLow = 0
            If IsNumeric(arrTemp(1)) Then mHigh = arrTemp(1) Else mHigh = 0
        End If
        
        If mHighest < mHigh Then mHighest = mHigh
        If mLowest > mLow Then mLowest = mLow
        
        .Datasets.Item(2).Points.Add mLow
        .Datasets.Item(3).Points.Add mHigh
        
        If Int(mLowest) = 0 Then .MinValue = -10 Else .MinValue = mLowest * 1.1
        If Int(mHighest) = 0 Then .MaxValue = 10 Else .MaxValue = mHighest * 1.1
                
        
        .Redraw = True
    End With
End If
End Sub

Private Sub txtEntry_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtEntry_LostFocus()
If Val(GetSetting("HostForms2_SA", "Settings", "HighLightRow", "0")) = 0 Then
    txtEntry.BackColor = &H80000005
    txtEntry.ForeColor = vbBlack
End If
'        If Val(GetSetting("HostForms2_SA", "Settings", "HighLightRow", "0")) = 1 Then
'            HighLightRow msfgResult.Row, False
'        End If
'        Debug.Print Now & "/GF/" & txtEntry.Top & "/" & txtEntry.Left & "/" & txtEntry.Visible & "/" & msfgResult.Col
End Sub

Private Sub setComputedValue()
Dim tempStr As String
Dim ctr As Integer
On Error Resume Next
With msfgResult
'    .Redraw = False
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 19))) > 0 And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            tempStr = ""    'a formula that fails must not keep the value of the previous computed exam
            Err.Clear       'or make the formulas after it blank
            If IsNumeric(.TextMatrix(ctr, 19)) Then
                tempStr = .TextMatrix(ctr, 19)
            Else
                tempStr = FormulaGetValues(.TextMatrix(ctr, 19))
            End If
            If Len(Trim(.TextMatrix(ctr, 8))) > 0 Then
                .TextMatrix(ctr, 3) = Format(tempStr, .TextMatrix(ctr, 8))
            Else
                .TextMatrix(ctr, 3) = tempStr
            End If
            setNValuesItem ctr
        End If
    Next ctr
'    .Redraw = True
End With
End Sub

Private Sub setSIvalues()
Dim ctr As Integer
On Error Resume Next
With msfgResult
'.Redraw = False
For ctr = 1 To .Rows - 1
If .TextMatrix(ctr, 22) <> "FT" Then
        If Len(Trim(.TextMatrix(ctr, 3))) = 0 Then
            .TextMatrix(ctr, 15) = ""
        Else
            If IsNumeric(.TextMatrix(ctr, 3)) Then
                If .TextMatrix(ctr, 13) = "/" Then
                    .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) / Val(.TextMatrix(ctr, 17))
                    .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), IIf(Len(Trim(.TextMatrix(ctr, 26))) > 0, .TextMatrix(ctr, 26), "0.00"))
                ElseIf .TextMatrix(ctr, 13) = "+" Then
                    .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) + Val(.TextMatrix(ctr, 17))
                    .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), IIf(Len(Trim(.TextMatrix(ctr, 26))) > 0, .TextMatrix(ctr, 26), "0.00"))
                ElseIf .TextMatrix(ctr, 13) = "-" Then
                    .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) - Val(.TextMatrix(ctr, 17))
                    .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), IIf(Len(Trim(.TextMatrix(ctr, 26))) > 0, .TextMatrix(ctr, 26), "0.00"))
                Else
                    .TextMatrix(ctr, 15) = Val(.TextMatrix(ctr, 3)) * Val(.TextMatrix(ctr, 17))
                    .TextMatrix(ctr, 15) = Format(.TextMatrix(ctr, 15), IIf(Len(Trim(.TextMatrix(ctr, 26))) > 0, .TextMatrix(ctr, 26), "0.00"))
                End If
            Else
                If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                    .TextMatrix(ctr, 15) = ""
                End If
            End If
        End If
End If
Next ctr
'.Redraw = True
End With
End Sub

Private Function getTotalDiff() As String
Dim ctr As Integer
Dim tempInt As Double
'If msfgResult.Visible Then
    If hasDiff Then
        lblTextDiff.Visible = True
        lblDiff.Visible = True
'        lblTextDiff.Left = msfgResult.Left
'        lblDiff.Left = msfgResult.Left
'        lblTextDiff.Top = msfgResult.Top + msfgResult.Height
'        lblDiff.Top = msfgResult.Top + msfgResult.Height + lblTextDiff.Height
        
        tempInt = 0
        With msfgResult
            For ctr = 1 To .Rows - 1
                If Format(.TextMatrix(ctr, 11), ">") = "TRUE" Then
                    tempInt = tempInt + Val(.TextMatrix(ctr, 3))
                End If
            Next ctr
        End With
        getTotalDiff = Format(Trim(tempInt), GetSetting("LMS", "Settings", "DiffCountFormat", "0"))
    Else
        lblTextDiff.Visible = False
        lblDiff.Visible = False
    End If
'End If
End Function

Private Function FormulaGetValues(mFormula As String) As String
Dim BaseValue As String
Dim GetField As String
Dim mCode As String
Dim mValue As String
Dim tempArr() As String
Dim tempStr As String
Dim mCalc As Object
Dim ctr As Integer
Dim arrTFormula() As String
Dim arrFormula() As Variant
If IsEGFRFormula(mFormula) Then
    FormulaGetValues = getEGFRValue(mFormula)
    Exit Function
End If
If hasMissingResult(mFormula) Then Exit Function
Set mCalc = CreateObject("HostCal.Calc")
BaseValue = mFormula
GetField = ""
Do While InStr(1, BaseValue, "<") > 0 And InStr(1, BaseValue, ">") > 0
    GetField = Mid(BaseValue, InStr(1, BaseValue, "<"), InStr(1, BaseValue, ">") - (InStr(1, BaseValue, "<") - 1))
    If GetField = "<$SEX>" Then
        mValue = msfgPatientInfo.TextMatrix(6, 1)
        BaseValue = Replace(BaseValue, GetField, mValue)
    ElseIf GetField = "<$AGE>" Then
        mValue = AgeInYears(msfgPatientInfo.TextMatrix(8, 1))
        BaseValue = Replace(BaseValue, GetField, mValue)
    ElseIf GetField = "<$SID>" Then
        mValue = Val(msfgPatientInfo.TextMatrix(2, 1))
        BaseValue = Replace(BaseValue, GetField, mValue)
    ElseIf GetField = "<$DOB>" Then
        mValue = Val(msfgPatientInfo.TextMatrix(7, 1))
        BaseValue = Replace(BaseValue, GetField, mValue)
    Else
        mCode = Replace(Replace(GetField, "<", ""), ">", "")
        mValue = getResultValue(mCode)
    End If
    If Len(Trim(mValue)) > 0 Then
        BaseValue = Replace(BaseValue, GetField, mValue)
    Else
        BaseValue = Replace(BaseValue, GetField, "")
'        Exit Do
    End If
Loop
Do While InStr(1, BaseValue, "FORMULA(") > 0
    GetField = Mid(BaseValue, InStr(1, BaseValue, "FORMULA(") + 8, (InStr(InStr(1, BaseValue, "FORMULA(") + 8, BaseValue, ")")) - (InStr(1, BaseValue, "FORMULA(") + 8))
    If Len(GetField) > 0 Then
        arrTFormula = Split(GetField, ",")
        ReDim arrFormula(UBound(arrTFormula)) As Variant
        For ctr = 0 To UBound(arrTFormula)
            If IsNumeric(arrTFormula(ctr)) Then
                arrFormula(ctr) = Val(arrTFormula(ctr))
            Else
                arrFormula(ctr) = arrTFormula(ctr)
            End If
        Next ctr
'        arrFormula = Split(GetField, ",")
        BaseValue = Replace(BaseValue, "FORMULA(" & GetField & ")", mCalc.Compute(arrFormula))
    End If
Loop

If Len(Trim(BaseValue)) > 0 Then
    FormulaGetValues = Parse(BaseValue)
Else
    FormulaGetValues = ""
End If
errFound:
    If Err.Number <> 0 Then
        FormulaGetValues = ""
    End If
    Set mCalc = Nothing
End Function

' Ages under 1 year are written like "20 DAYS" or "6 MONTHS". They count as 0, not as 20 or 6 years.
Private Function AgeInYears(ByVal mAge As String) As Double
If IsNumeric(mAge) Or InStr(1, Replace(UCase(mAge), "DAY", ""), "Y") > 0 Then AgeInYears = Val(mAge)
End Function

' True when an exam in the formula has no result. HostCAL decides that for the exams inside FORMULA().
Private Function hasMissingResult(ByVal mFormula As String) As Boolean
Dim mStart As Integer
Dim mEnd As Integer
Dim mCode As String
mStart = InStr(1, mFormula, "FORMULA(")
Do While mStart > 0
    mEnd = InStr(mStart, mFormula, ")")
    If mEnd = 0 Then Exit Do
    mFormula = Left(mFormula, mStart - 1) & Mid(mFormula, mEnd + 1)
    mStart = InStr(1, mFormula, "FORMULA(")
Loop
mStart = InStr(1, mFormula, "<")
Do While mStart > 0
    mEnd = InStr(mStart, mFormula, ">")
    If mEnd = 0 Then Exit Do
    mCode = Mid(mFormula, mStart + 1, mEnd - mStart - 1)
    If Left(mCode, 1) <> "$" Then
        If Len(Trim(getResultValue(mCode))) = 0 Then
            hasMissingResult = True
            Exit Function
        End If
    End If
    mStart = InStr(mEnd, mFormula, "<")
Loop
End Function

Private Function getEGFRValue(mFormula As String) As String
Dim ctr As Integer
Dim creatinineID As String
Dim birthDate As String
Dim requestDate As Date
creatinineID = EGFRCreatinineID(mFormula)
If IsDate(msfgPatientInfo.TextMatrix(19, 1)) Then
    requestDate = CDate(msfgPatientInfo.TextMatrix(19, 1))
    birthDate = msfgPatientInfo.TextMatrix(7, 1)
End If
With msfgResult
    For ctr = 1 To .Rows - 1
        If Trim(.TextMatrix(ctr, 9)) = creatinineID Then
            getEGFRValue = EGFR2021(.TextMatrix(ctr, 3), .TextMatrix(ctr, 12), EGFRAge(birthDate, requestDate, msfgPatientInfo.TextMatrix(8, 1)), msfgPatientInfo.TextMatrix(6, 1), EGFRCutoff(mFormula))
            Exit For
        End If
    Next ctr
End With
End Function

Private Function FormulaValue(mFormula As String) As String
Dim ctr As Integer
Dim tempFormula As String
Dim tempvalue As String
Dim value1, value2 As Double
Dim getValue As Boolean
Dim valueCount As Integer
Dim tempFunction As String
Dim myValue As Double
Dim isConstant As Boolean
Dim hasBlank As Boolean
Dim tempResultValue As String
hasBlank = False
value1 = 0
value2 = 0
tempvalue = ""
valueCount = 0
getValue = False
isConstant = False
myValue = 0
If InStr(1, mFormula, "|") Then

Else
    For ctr = 1 To Len(Trim(mFormula))
        Select Case Mid(mFormula, ctr, 1)
            Case "<"
                getValue = True
                valueCount = valueCount + 1
            Case ">"
                If getValue Then
                    getValue = False
                    If valueCount = 2 Then
                        tempResultValue = getResultValue(tempvalue)
                        If Len(Trim(tempResultValue)) = 0 Then hasBlank = True
                        value2 = Val(tempResultValue)
                        Select Case tempFunction
                            Case "+"
                                myValue = value1 + value2
                            Case "-"
                                myValue = value1 - value2
                            Case "*"
                                myValue = value1 * value2
                            Case "/"
                                If value1 = 0 Or value2 = 0 Then
                                    myValue = 0
                                Else
                                    myValue = value1 / value2
                                End If
                        End Select
                        valueCount = 1
                        value1 = myValue
                        tempFunction = ""
                        tempvalue = ""
                    Else
                        tempResultValue = getResultValue(tempvalue)
                        If Len(Trim(tempResultValue)) = 0 Then hasBlank = True
                        value1 = Val(tempResultValue)
                        tempvalue = ""
                    End If
                End If
            Case "("
            
            Case ")"
            Case "-", "+", "/", "*", "^"
                tempFunction = Mid(mFormula, ctr, 1)
            Case " "
                If IsNumeric(tempvalue) And Not getValue Then
                    If valueCount = 1 Then
                        value2 = Val(tempvalue)
                        Select Case tempFunction
                            Case "+"
                                myValue = value1 + value2
                            Case "-"
                                myValue = CDec(value1) - CDec(value2)
                            Case "*"
                                myValue = value1 * value2
                            Case "/"
                                If value1 = 0 Or value2 = 0 Then
                                    myValue = 0
                                Else
                                    myValue = value1 / value2
                                End If
                        End Select
                        valueCount = 1
                        value1 = myValue
                        tempFunction = ""
                    Else
                        tempResultValue = getResultValue(tempvalue)
                        If Len(Trim(tempResultValue)) = 0 Then hasBlank = True
                        value1 = Val(tempResultValue)
                        tempvalue = ""
                    End If
                End If
            Case Else
                tempvalue = tempvalue & Mid(mFormula, ctr, 1)
                If IsNumeric(tempvalue) And Not getValue And ctr = Len(mFormula) Then
                    If valueCount = 1 Then
                        value2 = Val(tempvalue)
                        Select Case tempFunction
                            Case "+"
                                myValue = value1 + value2
                            Case "-"
                                myValue = value1 - value2
                            Case "*"
                                myValue = value1 * value2
                            Case "/"
                                If value1 = 0 Or value2 = 0 Then
                                    myValue = 0
                                Else
                                    myValue = value1 / value2
                                End If
                        End Select
                        valueCount = 0
                        value1 = myValue
                        tempFunction = ""
                    Else
                        value1 = Val(tempvalue)
                        tempvalue = ""
                    End If
                End If
        End Select
'        tempFormula = Mid(mFormula, ctr, 1)
    Next ctr
End If
If hasBlank Then
    FormulaValue = ""
Else
    If InStr(1, mFormula, "+") > 0 Or InStr(1, mFormula, "-") > 0 Or InStr(1, mFormula, "*") > 0 Or InStr(1, mFormula, "/") > 0 Or InStr(1, mFormula, "^") > 0 Then
        FormulaValue = myValue
    Else
        FormulaValue = value1 + value2
    End If
End If
End Function

Private Function hasDiff() As Boolean
Dim ctr As Integer
Dim tempBln As Boolean
On Error GoTo errFound
tempBln = False
With msfgResult
If .Cols > 5 Then
    For ctr = 1 To .Rows - 1
        If Format(.TextMatrix(ctr, 11), ">") = "TRUE" Then
            tempBln = True
            Exit For
        End If
    Next ctr
End If
End With
hasDiff = tempBln
errFound:
    If Err.Number <> 0 Then
        hasDiff = False
    End If
End Function

Private Function hasDiffValues() As Boolean
Dim ctr As Integer
Dim tempBln As Boolean
tempBln = False
With msfgResult
If .Cols > 5 Then
    For ctr = 1 To .Rows - 1
        If Format(.TextMatrix(ctr, 11), ">") = "TRUE" Then
            If IsNumeric(.TextMatrix(ctr, 3)) Then
                tempBln = True
                Exit For
            End If
        End If
    Next ctr
End If
End With
hasDiffValues = tempBln
End Function

Private Function getResultValue(mCode As String) As String
Dim ctr As Integer
getResultValue = "0"
With msfgResult
    For ctr = 1 To .Rows - 1
        If Trim(.TextMatrix(ctr, 9)) = Trim(mCode) Then
            getResultValue = .TextMatrix(ctr, 3)
            Exit For
        Else
            getResultValue = ""
        End If
    Next ctr
End With
End Function

Private Function CheckDiffTotal() As Boolean
    If hasDiff Then
            If Val(Format(TotalDiff, GetSetting("LMS", "Settings", "DiffCountFormat", "0"))) = Val(Format(getTotalDiff, GetSetting("LMS", "Settings", "DiffCountFormat", "0"))) Then
                CheckDiffTotal = True
            Else
                CheckDiffTotal = False
            End If
    Else
        CheckDiffTotal = True
    End If
End Function

Private Function validateDiff(Optional mSaveOnly As Boolean = True) As Boolean
Dim mUserID As String
If Val(GetSetting("HostForms2_SA", "Settings", "ByPassDiff", "0")) = 0 Then
    If hasDiff Then
            If Val(Format(TotalDiff, GetSetting("LMS", "Settings", "DiffCountFormat", "0"))) = Val(Format(getTotalDiff, GetSetting("LMS", "Settings", "DiffCountFormat", "0"))) Then
                validateDiff = True
            Else
                MsgBox "Differential count is not equal to " & TotalDiff & ". Press Ok to continue.", vbInformation + vbOKOnly, "Diff Error"
                validateDiff = False
            End If
    Else
        validateDiff = True
    End If
Else
    If mSaveOnly = False Then
        If hasDiff Then
            If Val(Format(TotalDiff, GetSetting("LMS", "Settings", "DiffCountFormat", "0"))) = Val(Format(getTotalDiff, GetSetting("LMS", "Settings", "DiffCountFormat", "0"))) Then
                validateDiff = True
            Else
                If hasDiffValues Then
                    mUserID = yClassForms.showLogin(True, "Diff count is not equal to " & TotalDiff & ". Login to Continue.", False, , False, yUserName)
                    If Len(Trim(mUserID)) > 0 Then
                        Select Case CodeLookUp("USER", mUserID, 3)
                            Case "1", "2"
                                If yUserID = mUserID Then
                                    validateDiff = True
                                Else
                                    MsgBox "Login Failed", vbInformation + vbOKOnly, "Login Error"
                                    validateDiff = False
                                End If
                            Case Else
                                MsgBox "User not Allowed.", vbInformation + vbOKOnly, "Login Error"
                                validateDiff = False
                        End Select
                    Else
                        validateDiff = False
                    End If
                Else
                    validateDiff = True
                End If
            End If
        Else
            validateDiff = True
        End If
    End If
End If
End Function

Private Function FindSetting(mTrans As String, mSetName As String, mDefault As String) As String
On Error GoTo errFound
    If rstSettings.RecordCount > 0 Or rstSetReq.RecordCount > 0 Then
        rstSettings.Filter = "SetName = '" & mSetName & "'"
        rstSetReq.Filter = "SetName = '" & mSetName & "'"
        If rstSettings.RecordCount > 0 Or rstSetReq.RecordCount > 0 Then
            If mTrans = "DEMO" Then
                FindSetting = rstSettings.Fields("SetValues").Value
            ElseIf mTrans = "REQ" Then
                FindSetting = rstSetReq.Fields("SetValues").Value
            Else
                FindSetting = mDefault
            End If
        Else
            FindSetting = mDefault
        End If
        rstSettings.Filter = ""
        rstSetReq.Filter = ""
    Else
        FindSetting = mDefault
    End If
errFound:
    If Err.Number = 3021 Then
        FindSetting = mDefault
    ElseIf Err.Number <> 0 Then
        FindSetting = mDefault
    End If
End Function

Private Sub RefreshSample()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
 Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & ySpecimen & "','" & ySectionID & "'")
 If rstTemp.RecordCount > 0 Then
    If SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            arrSampleDetails(CurrentCount) = rstTemp.Fields("SampleDetails").Value
            ySampleDetails = ""
            For ctr = 0 To SampleCount - 1
                If ctr = 0 Then
                    ySampleDetails = arrSampleDetails(ctr)
                Else
                    ySampleDetails = ySampleDetails & "|" & arrSampleDetails(ctr)
                End If
            Next ctr
        End If
    Else
        If Len(Trim(rstTemp.Fields("SampleDetails").Value & "")) > 0 Then
            ySampleDetails = rstTemp.Fields("SampleDetails").Value & ""
        End If
    End If
 End If
 setStatus
End Sub

Private Sub RefreshAllSample()
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim arrTemp() As String
If SampleCount > 1 Then
    For ctr = 0 To SampleCount - 1
        If InStr(1, arrSampleDetails(ctr), "^") > 0 Then
            arrTemp = Split(arrSampleDetails(ctr), "^")
            Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & arrTemp(0) & "','" & ySpecimen & "','" & ySectionID & "'")
            If rstTemp.RecordCount > 0 Then arrSampleDetails(ctr) = rstTemp.Fields("SampleDetails").Value
        End If
    Next ctr
Else
    Set rstTemp = myConnection.Execute("sp_ReqExamStatus_Select '" & msfgPatientInfo.TextMatrix(1, 1) & "','" & ySpecimen & "','" & ySectionID & "'")
    If rstTemp.RecordCount > 0 Then
        If Len(Trim(rstTemp.Fields("SampleDetails").Value & "")) > 0 Then
            ySampleDetails = rstTemp.Fields("SampleDetails").Value & ""
        End If
    End If
End If
setStatus
End Sub

Private Sub getSectionCode()
Dim rstTemp As ADODB.Recordset
ySectionCode = ""
Set rstTemp = myConnection.Execute("Select SectionCode, SectionShowSI from tbLabSection where sectionID = '" & ySectionID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    ySectionCode = rstTemp.Fields("SectionCode").Value & ""
    mShowSI = rstTemp.Fields("SectionShowSI").Value & ""
    If Len(Trim(mShowSI)) = 0 Then
        mShowSI = Val(GetSetting("HostForms2_SA", "Settings", "ShowSI", "1"))
    End If
End If
Set rstTemp = Nothing
End Sub

Private Function SaveResultItems(Optional SaveOnly As Boolean = True, Optional VerifySave As Boolean = False, Optional VerifyPrint As Boolean = False, Optional mStatus As String = "") As Boolean
Dim ctr As Integer
Dim tempStatus As String
Dim tempStr As String
Dim valDiff As Boolean
Dim tempBool As Boolean
Dim mTransLevel As Long
tempBool = False
mTransLevel = 0
valDiff = validateDiff(SaveOnly)
If hasResultValues And (valDiff Or SaveOnly) Then
    With msfgResult
        CboPathologistSetDefault msfgSampleDetails.TextMatrix(4, 1)
        If SaveOnly Then
            If Len(Trim(mStatus)) > 0 Then
                myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & mStatus & "','" & yUserID & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'")
                myConnection.Execute ("sp_RequestLog_Update 'SAVENV', '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgSampleDetails.TextMatrix(3, 2) & "'")
            Else
                myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','4','" & yUserID & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'")
                myConnection.Execute ("sp_RequestLog_Update 'SAVENV', '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgSampleDetails.TextMatrix(3, 2) & "'")
            End If
        ElseIf VerifySave Then
            myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','5','" & yUserID & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "','" & HoldResult(GetAllResultStatus) & "'")
            myConnection.Execute ("sp_RequestLog_Update 'SAVENV', '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgSampleDetails.TextMatrix(3, 2) & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'")
        End If
        SaveAdditional
        myConnection.Execute "sp_ResultValues_Delete '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgSampleDetails.TextMatrix(0, 1) & "','NV','" & yUserID & "'"
        myConnection.Execute "sp_ResultValues_Delete '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgSampleDetails.TextMatrix(0, 1) & "','FT','" & yUserID & "'"
        myConnection.Execute "sp_ResultValues_Delete '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & msfgSampleDetails.TextMatrix(0, 1) & "','CF','" & yUserID & "'"
        mTransLevel = myConnection.BeginTrans
        For ctr = 1 To .Rows - 1
            If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                If Len(Trim(.TextMatrix(ctr, 20))) > 0 Then
                    tempStatus = .TextMatrix(ctr, 5)
                Else
                    tempStatus = .TextMatrix(ctr, 5)
                End If
                If .TextMatrix(ctr, 22) = "FT" Then
                    tempStr = "sp_ResultValuesText_Insert '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & .TextMatrix(ctr, 9) & "','" & _
                        Replace(.TextMatrix(ctr, 3), "'", "''") & "','" & Replace(.TextMatrix(ctr, 1), "'", "''") & "'," & ctr & ",'" & .TextMatrix(ctr, 18) & "','" & .TextMatrix(ctr, 24) & "','" & msfgSampleDetails.TextMatrix(0, 1) & "','" & Replace(.TextMatrix(ctr, 29), "'", "''") & "'"
                ElseIf .TextMatrix(ctr, 22) = "CF" Or .TextMatrix(ctr, 22) = "CV" Then
                    tempStr = "sp_ResultValuesCF_Insert '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & .TextMatrix(ctr, 9) & "','" & _
                        Replace(.TextMatrix(ctr, 21), "'", "''") & "','" & Replace(.TextMatrix(ctr, 1), "'", "''") & "'," & ctr & ",'" & .TextMatrix(ctr, 18) & "','" & .TextMatrix(ctr, 24) & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'"
                Else
                    tempStr = "sp_ResultValues_Insert '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & .TextMatrix(ctr, 9) & "','" & Trim(Replace(.TextMatrix(ctr, 2), "'", "''")) & "','" & _
                        Replace(Left(.TextMatrix(ctr, 3), 50), "'", "''") & "','" & .TextMatrix(ctr, 4) & "','" & .TextMatrix(ctr, 12) & "','" & tempStatus & "','" & .TextMatrix(ctr, 0) & "','" & Replace(.TextMatrix(ctr, 1), "'", "''") & "'," & ctr & ",'" & .TextMatrix(ctr, 16) & "','" & .TextMatrix(ctr, 14) & "','" & .TextMatrix(ctr, 15) & "','" & .TextMatrix(ctr, 18) & "','" & .TextMatrix(ctr, 21) & "','" & .TextMatrix(ctr, 24) & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'"
                End If
                If Val(FindSettings("ALL", "RESFRM", "SaveBlankResult", "0")) = 1 Then
                    If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                        myConnection.Execute tempStr
                    End If
                Else
                    If Len(Trim(.TextMatrix(ctr, 3))) > 0 And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                        If .TextMatrix(ctr, 22) = "CF" Then
                            If Len(Trim(.TextMatrix(ctr, 21))) > 0 Then
                                myConnection.Execute tempStr
                            End If
                        Else
                            myConnection.Execute tempStr
                        End If
                    End If
                End If
            End If
        Next ctr
        myConnection.CommitTrans
        UpdateInstrumentResults
        myConnection.Execute "sp_RequestLog_Update 'SAVEREPORT','" & msfgPatientInfo.TextMatrix(2, 1) & "','','','" & IIf(Len(Trim(myReport)) > 0, myReport, GetSetting("HostForms2_SA", "Settings", "ReportForm", "")) & "'"
        tempBool = True
    End With
Else
    If hasResultValues Then
        tempBool = False
    Else
        MsgBox "No Result data to save.", vbInformation + vbOKOnly, "Result Data"
        tempBool = False
    End If
End If
SaveResultItems = tempBool
SetResultOrg
End Function

Private Sub UpdateInstrumentResults()
Dim ctr As Integer
Dim arrStr1() As String
Dim arrStr2() As String
If Len(Trim(InstrumentResultsUsed)) > 0 And InStr(1, InstrumentResultsUsed, "|") > 0 Then
    myConnection.Execute "sp_InstResult2Used_Update2 '1','" & msfgPatientInfo.TextMatrix(2, 1) & "',null,'','',''"
    arrStr1 = Split(InstrumentResultsUsed, vbCrLf)
    For ctr = 0 To UBound(arrStr1) - 1
        arrStr2 = Split(arrStr1(ctr), "|")
        myConnection.Execute "sp_InstResult2Used_Update2 '2','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & arrStr2(2) & "','" & arrStr2(4) & "','" & Trim(Mid(arrStr2(3), 1, InStr(1, arrStr2(3), "(") - 1)) & "','" & arrStr2(5) & "'"
    Next ctr
End If
InstrumentResultsUsed = ""
End Sub

Private Sub SetSavedResults(Optional mSupp As String = "0")
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim tempSID As String
Dim tempStatus As String
Dim tempSample() As String
If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        tempSample = Split(ySampleDetails, "^")
        tempSID = tempSample(0)
        tempStatus = tempSample(1)
        ySpecimen = tempSample(2)
        ySampleID = tempSample(3)
    End If
ElseIf SampleCount > 1 Then
    arrSampleDetails = Split(ySampleDetails, "|")
    If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
        tempSample = Split(arrSampleDetails(CurrentCount), "^")
        tempSID = tempSample(0)
        tempStatus = tempSample(1)
        ySpecimen = tempSample(2)
        ySampleID = tempSample(3)
    End If
End If
If mSupp = "0" Then
    Select Case Trim(tempStatus)
        Case "4", "5", "6"
            With msfgResult
                Set rstTemp = myConnection.Execute("sp_RequestValues_Select '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & mSupp & "'")
                If rstTemp.RecordCount > 0 Then
                    rstTemp.MoveFirst
                    Do While Not rstTemp.EOF
                        For ctr = 1 To .Rows - 1
                            If rstTemp.Fields("ExamID").Value = .TextMatrix(ctr, 9) Then
                                .TextMatrix(ctr, 3) = rstTemp.Fields("Result").Value
                                .TextMatrix(ctr, 2) = rstTemp.Fields("InstrumentResult").Value & " "
                                .TextMatrix(ctr, 5) = rstTemp.Fields("Status").Value
                                .TextMatrix(ctr, 15) = rstTemp.Fields("ResultSI").Value
                                .TextMatrix(ctr, 0) = rstTemp.Fields("Recheck").Value & ""
                                .TextMatrix(ctr, 16) = rstTemp.Fields("NValuesSIDisplay").Value
                                .TextMatrix(ctr, 4) = rstTemp.Fields("NValuesDisplay").Value
                                .TextMatrix(ctr, 12) = rstTemp.Fields("Unit").Value & ""
                                .TextMatrix(ctr, 14) = rstTemp.Fields("UnitSI").Value & ""
                                .TextMatrix(ctr, 21) = rstTemp.Fields("ExamNotes").Value & ""
                                .TextMatrix(ctr, 29) = rstTemp.Fields("ResultRTF").Value & ""
                                If Len(Trim(.TextMatrix(ctr, 0))) > 0 Then
                                    .Col = 0
                                    .row = ctr
                                    .CellForeColor = .CellBackColor
                                    .WordWrap = True
                                    .Col = 3
                                    .CellForeColor = vbButtonText
                                    .TextMatrix(.row, 3) = .TextMatrix(ctr, 0)
                                Else
                                    .row = ctr
                                    .Col = 0
                                    .CellBackColor = .BackColorFixed
                                    .CellForeColor = .CellBackColor
                                    .Col = 3
                                End If
                            End If
                        Next ctr
                        rstTemp.MoveNext
                    Loop
                End If
'                If Trim(tempStatus) = "5" Then hideBlankInstrumentResults
            End With
    End Select
Else
    With msfgResult
        Set rstTemp = myConnection.Execute("sp_RequestValues_Select '" & msfgPatientInfo.TextMatrix(2, 1) & "','" & mSupp & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            Do While Not rstTemp.EOF
                For ctr = 1 To .Rows - 1
                    If rstTemp.Fields("ExamID").Value = .TextMatrix(ctr, 9) Then
                        .TextMatrix(ctr, 3) = rstTemp.Fields("Result").Value
                        .TextMatrix(ctr, 2) = rstTemp.Fields("InstrumentResult").Value & " "
                        .TextMatrix(ctr, 5) = rstTemp.Fields("Status").Value
                        .TextMatrix(ctr, 15) = rstTemp.Fields("ResultSI").Value
                        .TextMatrix(ctr, 0) = rstTemp.Fields("Recheck").Value & ""
                        If Trim(tempStatus) <> "6" Then
                            .TextMatrix(ctr, 16) = rstTemp.Fields("NValuesSIDisplay").Value
                            .TextMatrix(ctr, 4) = rstTemp.Fields("NValuesDisplay").Value
                            .TextMatrix(ctr, 12) = rstTemp.Fields("Unit").Value & ""
                            .TextMatrix(ctr, 14) = rstTemp.Fields("UnitSI").Value & ""
                        End If
                        If Len(Trim(.TextMatrix(ctr, 0))) > 0 Then
                            .Col = 0
                            .row = ctr
                            .CellForeColor = .CellBackColor
                            .WordWrap = True
                            .Col = 3
                            .CellForeColor = vbButtonText
                            .TextMatrix(.row, 3) = .TextMatrix(ctr, 0)
                        Else
                            .row = ctr
                            .Col = 0
                            .CellBackColor = .BackColorFixed
                            .CellForeColor = .CellBackColor
                            .Col = 3
                        End If
                    End If
                Next ctr
                rstTemp.MoveNext
            Loop
        End If
        If Trim(tempStatus) = "5" Then hideBlankInstrumentResults
    End With
End If
End Sub

Private Function getNVclass(mSex As String, Optional mTrans As String = "1") As String
Dim rstTemp As ADODB.Recordset
Dim tSex As String
Select Case Trim(Format(mSex, ">"))
    Case "F", "FEMALE", "FEM"
        tSex = "FEMALE"
    Case "M", "MALE", "MAL"
        tSex = "MALE"
    Case Else
        tSex = mSex
End Select
If mTrans = "1" Or mTrans = "2" Then
    Set rstTemp = myConnection.Execute("Select * from tblabclassifications where instrumentid = '" & yInstrumentID & "' and classname = '" & tSex & "'")
ElseIf mTrans = "3" Then
    Set rstTemp = myConnection.Execute("Select * from tblabclassifications where instrumentid = '" & yInstrumentID & "' and classid = '" & mSex & "'")
End If
If rstTemp.RecordCount > 0 And Len(Trim(mSex)) > 0 Then
    rstTemp.MoveFirst
    Select Case mTrans
        Case "1"
            getNVclass = rstTemp.Fields("classid").Value
        Case "2"
            getNVclass = rstTemp.Fields("classname").Value
        Case "3"
            getNVclass = rstTemp.Fields("classname").Value
    End Select
End If
Set rstTemp = Nothing
End Function

Private Sub setNValues(Optional blankvalues As Boolean = False)
Dim ctr As Integer
If Not blankvalues Then
    With msfgResult
        For ctr = 1 To .Rows - 1
            If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                setNValuesItem ctr
            End If
        Next ctr
    End With
Else
    With msfgResult
        For ctr = 1 To .Rows - 1
            .TextMatrix(ctr, 4) = ""
            .TextMatrix(ctr, 5) = ""
            .TextMatrix(ctr, 16) = ""
        Next ctr
    End With
End If
End Sub

Private Sub setNValuesItem(mRow As Integer)
Dim mHigh As String
Dim mLow As String
Dim mNormal As String
Dim mArray() As String
On Error GoTo errFound
mHigh = "High"
mLow = "Low"
mNormal = ""
With msfgResult
'.Redraw = False
If .TextMatrix(mRow, 22) = "FT" Or .TextMatrix(mRow, 22) = "SV" Then
    .TextMatrix(mRow, 5) = ""
    Exit Sub
End If
If Len(Trim(.TextMatrix(mRow, 20))) > 0 Then
    If InStr(1, .TextMatrix(mRow, 20), "|") Then
        mArray = Split(.TextMatrix(mRow, 20), "|")
        If UBound(mArray) >= 2 Then
            mHigh = mArray(2)
            mLow = mArray(0)
            mNormal = mArray(1)
        End If
    End If
End If
'If Not HasRefNum Then
    If Not rstClass Is Nothing Then
    If rstClass.RecordCount > 0 Then
        rstClass.MoveFirst
        rstClass.Find "ExamID = '" & .TextMatrix(mRow, 9) & "'"
        If Not rstClass.EOF Then
            .TextMatrix(mRow, 5) = ""
            .TextMatrix(mRow, 4) = rstClass.Fields("Display").Value & ""
            .TextMatrix(mRow, 16) = rstClass.Fields("DisplaySI").Value & ""
            .TextMatrix(mRow, 12) = rstClass.Fields("RangeUnit").Value & ""
            .TextMatrix(mRow, 14) = rstClass.Fields("RangeUnitSI").Value & ""
            If Len(Trim(.TextMatrix(mRow, 3))) > 0 And IsNumeric(.TextMatrix(mRow, 3)) Then
                If CDbl(.TextMatrix(mRow, 3)) > Val(rstClass.Fields("RangeUp").Value) And CDbl(.TextMatrix(mRow, 3)) > Val(rstClass.Fields("RangeDown").Value) Then
                    .TextMatrix(mRow, 5) = mHigh
                ElseIf CDbl(.TextMatrix(mRow, 3)) < Val(rstClass.Fields("RangeDown").Value) And CDbl(.TextMatrix(mRow, 3)) < Val(rstClass.Fields("RangeUp").Value) Then
                    .TextMatrix(mRow, 5) = mLow
                Else
                    .TextMatrix(mRow, 5) = mNormal
                End If
                If Val(rstClass.Fields("CriticalUp").Value & "") <> Val(rstClass.Fields("CriticalDown").Value & "") Then
                    If CDbl(.TextMatrix(mRow, 3)) > Val(rstClass.Fields("CriticalUp").Value) And CDbl(.TextMatrix(mRow, 3)) > Val(rstClass.Fields("CriticalDown").Value) Then
                        .TextMatrix(mRow, 5) = "C. High"
                    ElseIf CDbl(.TextMatrix(mRow, 3)) < Val(rstClass.Fields("CriticalDown").Value) And CDbl(.TextMatrix(mRow, 3)) < Val(rstClass.Fields("CriticalUp").Value) Then
                        .TextMatrix(mRow, 5) = "C. Low"
                    End If
                End If
            ElseIf Len(Trim(.TextMatrix(mRow, 3))) > 0 And Not IsNumeric(.TextMatrix(mRow, 3)) Then
                If IsNumeric(ConvertToNumeric(.TextMatrix(mRow, 3))) Then
                    If CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) > Val(rstClass.Fields("RangeUp").Value) And CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) > Val(rstClass.Fields("RangeDown").Value) Then
                        .TextMatrix(mRow, 5) = mHigh
                    ElseIf CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) < Val(rstClass.Fields("RangeDown").Value) And CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) < Val(rstClass.Fields("RangeUp").Value) Then
                        .TextMatrix(mRow, 5) = mLow
                    Else
                        .TextMatrix(mRow, 5) = mNormal
                    End If
                    If Val(rstClass.Fields("CriticalUp").Value & "") <> Val(rstClass.Fields("CriticalDown").Value & "") Then
                        If CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) > Val(rstClass.Fields("CriticalUp").Value) And CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) > Val(rstClass.Fields("CriticalDown").Value) Then
                            .TextMatrix(mRow, 5) = "C. High"
                        ElseIf CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) < Val(rstClass.Fields("CriticalDown").Value) And CDbl(ConvertToNumeric(.TextMatrix(mRow, 3))) < Val(rstClass.Fields("CriticalUp").Value) Then
                            .TextMatrix(mRow, 5) = "C. Low"
                        End If
                    End If
                Else
                    .TextMatrix(mRow, 5) = ""
                End If
            Else
                .TextMatrix(mRow, 5) = ""
            End If
            If Len(Trim(.TextMatrix(mRow, 3))) = 0 Then
                .TextMatrix(mRow, 15) = ""
            Else
                If Len(Trim(.TextMatrix(mRow, 3))) = 0 Then
                    .TextMatrix(mRow, 15) = ""
                Else
                    If .TextMatrix(mRow, 13) = "/" Then
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) / Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
                    ElseIf .TextMatrix(mRow, 13) = "+" Then
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) + Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
                    ElseIf .TextMatrix(mRow, 13) = "-" Then
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) - Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
                    Else
                        .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) * Val(.TextMatrix(mRow, 17))
                        .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
                    End If
                End If
            End If
        End If
    Else
        If Len(Trim(.TextMatrix(mRow, 3))) = 0 Then
            .TextMatrix(mRow, 15) = ""
        Else
            If .TextMatrix(mRow, 13) = "/" Then
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) / Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
            ElseIf .TextMatrix(mRow, 13) = "+" Then
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) + Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
            ElseIf .TextMatrix(mRow, 13) = "-" Then
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) - Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
            Else
                .TextMatrix(mRow, 15) = Val(.TextMatrix(mRow, 3)) * Val(.TextMatrix(mRow, 17))
                .TextMatrix(mRow, 15) = Format(.TextMatrix(mRow, 15), IIf(Len(Trim(.TextMatrix(mRow, 26))) > 0, .TextMatrix(mRow, 26), "0.00"))
            End If
        End If
    End If
End If

End With
errFound:
    If Err.Number = 381 Then
    ElseIf Err.Number = 0 Then
    ElseIf Err.Number = 91 Then
        Err.Clear
        Resume Next
    ElseIf Err.Number = 3704 Or Err.Number = 3021 Then
        setNValuesNew msfgSampleDetails.TextMatrix(3, 2)
        Set rstClass = myConnection.Execute("Select * from tblabClassExams where Active = 1 and InstrumentID = '" & yInstrumentID & "' and ClassID ='" & msfgPatientInfo.TextMatrix(28, 1) & "'")
        Err.Clear
        Resume Next
    Else
        MsgBox Err.Number & ": " & Err.Description, vbExclamation, "MODULE: SETNVALUESITEM"
    End If
'    msfgResult.Redraw = True
End Sub

Private Function hasInstrumentResult() As Integer
Dim rstTemp As ADODB.Recordset
hasInstrumentResult = 0
If Len(Trim(msfgPatientInfo.TextMatrix(2, 1))) > 0 Then
    Set rstTemp = myConnection.Execute("sp_InstrumentResults_Select '" & msfgPatientInfo.TextMatrix(2, 1) & "'")
    hasInstrumentResult = rstTemp.RecordCount
End If
End Function

Private Function CodeLookUp(mTrans As String, mSearchID As String, Optional mReturnCol As Integer = 1) As String
Dim rstTemp As ADODB.Recordset
On Error GoTo errFound
Select Case mTrans
    Case "PHYSICIAN"
        Set rstTemp = myConnection.Execute("sp_SearchCodes 1,'" & mSearchID & "',''")
    Case "USER"
        Set rstTemp = myConnection.Execute("sp_SearchCodes 3,'" & mSearchID & "',''")
End Select
If rstTemp.RecordCount = 1 Then
    CodeLookUp = Trim(rstTemp.Fields(mReturnCol).Value & "")
Else
    CodeLookUp = ""
End If
errFound:
    If Err.Number <> 0 Then
        CodeLookUp = ""
    End If
End Function

Private Sub UnApprove()
Dim mUserID As String
mUserID = yClassForms.showLogin(True, "Security: Unapprove Result", False, , False)
Select Case CodeLookUp("USER", mUserID, 3)
    Case "1", "2"
        myConnection.Execute "sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','6','" & mUserID & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'"
        myConnection.Execute "sp_RequestLog_Update 'SAVEREPORT','" & msfgPatientInfo.TextMatrix(2, 1) & "','','','','" & msfgSampleDetails.TextMatrix(0, 1) & "'"
    Case ""
    Case Else
        MsgBox "User not allowed to unapprove result.", vbOKOnly + vbExclamation, "Security"
End Select
End Sub

Private Sub ReleaseResult()
Dim mUserID As String
Dim OrgCol As Integer
Dim OrgRow As Integer
Dim arrTemp() As String
Dim arrTemp2() As String
Dim tFilename As String
Dim tFolder As String
tFilename = ""
tFolder = ""
If GetUserCanRelease(yUserID) = "1" And yUserID <> GetLastUserApprove(msfgPatientInfo.TextMatrix(2, 1)) Then
    myConnection.Execute "sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','8','" & mUserID & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'"
    RefreshSample
    If InStr(1, ySampleDetails, "|") > 0 Then
        arrTemp2 = Split(ySampleDetails, "|")
        arrTemp = Split(arrTemp2(CurrentCount), "^")
    Else
        arrTemp = Split(ySampleDetails, "^")
    End If
    setCommands arrTemp(1)
    If Val(GetSetting("HostForms2_SA", "ResultEntry", "AutoPrintApprove", "1")) = 1 Then
        OrgCol = msfgResult.Col
        OrgRow = msfgResult.row
        yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), , , yUserID
        msfgResult.Col = OrgCol
        msfgResult.row = OrgRow
        myConnection.Execute "sp_RequestLog_Update 'PRINT','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & yUserID & "'"
    End If
    VSinitialize "APPROVE"
Else
    mUserID = yClassForms.showLogin(True, "Security: Release Result", False, , False, , True)
    If Len(mUserID) > 0 Then
        If Trim(mUserID) <> GetLastUserApprove(msfgPatientInfo.TextMatrix(2, 1)) Then
            myConnection.Execute "sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','8','" & mUserID & "','" & msfgSampleDetails.TextMatrix(4, 1) & "','" & Replace(txtRemarks.text, "'", "''") & "','" & msfgSampleDetails.TextMatrix(0, 1) & "'"
            RefreshSample
            If InStr(1, ySampleDetails, "|") > 0 Then
                arrTemp2 = Split(ySampleDetails, "|")
                arrTemp = Split(arrTemp2(CurrentCount), "^")
            Else
                arrTemp = Split(ySampleDetails, "^")
            End If
            setCommands arrTemp(1)
            If Val(GetSetting("HostForms2_SA", "ResultEntry", "AutoPrintApprove", "1")) = 1 Then
                If Len(Trim(msfgPatientInfo.TextMatrix(20, 1))) > 0 Then
                    tFilename = Trim(msfgPatientInfo.TextMatrix(20, 1)) & "-" & msfgPatientInfo.TextMatrix(2, 1) & "-" & msfgPatientInfo.TextMatrix(3, 1) & "," & msfgPatientInfo.TextMatrix(4, 1) & " " & msfgPatientInfo.TextMatrix(5, 1)
                Else
                    tFilename = msfgPatientInfo.TextMatrix(2, 1) & "-" & msfgPatientInfo.TextMatrix(3, 1) & "," & msfgPatientInfo.TextMatrix(4, 1) & " " & msfgPatientInfo.TextMatrix(5, 1)
                End If
                tFolder = Format(getVerifyDate(msfgPatientInfo.TextMatrix(2, 1)), "yyyymmdd")
                OrgCol = msfgResult.Col
                OrgRow = msfgResult.row
                yClassForms.ResultPrint msfgPatientInfo.TextMatrix(2, 1), msfgSampleDetails.TextMatrix(0, 1), , , yUserID, tFolder, tFilename
                msfgResult.Col = OrgCol
                msfgResult.row = OrgRow
                myConnection.Execute "sp_RequestLog_Update 'PRINT','" & msfgPatientInfo.TextMatrix(2, 1) & "','" & yUserID & "'"
            End If
            VSinitialize "APPROVE"
        Else
            MsgBox "Sorry, you cannot release results that you already approved.", vbOKOnly + vbInformation, "Security: Result Releasing"
        End If
    End If
End If
End Sub

Private Sub CancelSpecimen(mTrans As String)
Dim mUserID As String
If Len(Trim(msfgSampleDetails.TextMatrix(2, 1))) > 0 Then
    If MsgBox("WARNING: Specimen Cancelation cannot be undone." & vbCrLf & vbCrLf & "Are you sure you want to continue?", vbYesNo + vbExclamation + vbDefaultButton2, "WARNING") = vbYes Then
        If mTrans = "Cancel Specimen" Then
            mUserID = yClassForms.showLogin(True, "Security: Cancel Specimen", False, , False)
        Else
            mUserID = yClassForms.showLogin(True, "Security: " & mTrans, False, , False)
        End If
        Select Case CodeLookUp("USER", mUserID, 3)
            Case "1", "2"
                myConnection.Execute ("sp_RequestValues_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "','7','" & mUserID & "','','" & Replace(msfgSampleDetails.TextMatrix(2, 1), "'", "''") & "'")
                RefreshSample
                SetPatientDetails
                SetGridSampleDetails
                LoadSavedCF
                setGBLValues
            Case ""
            Case Else
                MsgBox "User not allowed to cancel specimen.", vbOKOnly + vbExclamation, "Security"
        End Select
    End If
Else
    MsgBox "Please Input Remarks...", vbOKOnly + vbExclamation, "Remarks"
End If
End Sub

Private Sub txtEntryStr_Change()
If ftxFormatted Then
    If txtEntryStr.TextRTF = txtEntryStrOrg.TextRTF Then
        cmdDone.enabled = False
        msfgResult.enabled = True
        cmdCancel.Visible = False
    Else
        cmdDone.enabled = True
        msfgResult.enabled = False
        cmdCancel.Visible = True
    End If
Else
    If txtEntryStr.text = txtEntryStrOrg.text Then
        cmdDone.enabled = False
        msfgResult.enabled = True
        cmdCancel.Visible = False
    Else
        cmdDone.enabled = True
        msfgResult.enabled = False
        cmdCancel.Visible = True
    End If
End If
End Sub

Private Function GetStrStart(mString As String, mSelStart As Integer) As String
Dim ctr As Integer
Dim ctrLen As Integer
Dim tempStr As String
If Len(mString) > 0 Then
    ctr = mSelStart
    tempStr = ""
    ctrLen = 1
    Do While ctr > 0
        If Mid(mString, ctr, 1) = " " Then
            'tempstr = Mid(mString, mSelStart, ctrLen)
            Exit Do
        Else
            tempStr = Mid(mString, ctr, 1) & tempStr
        End If
        ctr = ctr - 1
        ctrLen = ctrLen + 1
    Loop
    GetStrStart = tempStr
Else
    GetStrStart = ""
End If
End Function

Private Sub txtEntryStr_GotFocus()
    If fraPrevious.Visible Then fraPrevious.Visible = False
    If msfgResult.TextMatrix(msfgResult.row, 22) = "FT" Then
'        highLight_bg
    Else
        highLight
        highLight_bg
    End If
End Sub

Private Sub txtEntryStr_KeyDown(KeyCode As Integer, Shift As Integer)
Dim tempStr As String
Dim mRow As Integer
Dim pos As Long
With msfgResult
mRow = .row
If Shift = 2 Then
    If KeyCode = vbKeyReturn Then
            If .row = .Rows - 1 Then
                .row = .row
                If txtRemarks.Visible Then txtRemarks.SetFocus
                txtEntryStr.Visible = False
                If fraPrevious.Visible Then fraPrevious.Visible = False
            Else
                .row = .row + 1
                msfgResult_EnterCell
            End If
            highLight
    End If
    If KeyCode = vbKeyUp And .row <> 1 Then
        .SetFocus
        .row = .row - 1
        msfgResult_EnterCell
    End If
    If KeyCode = vbKeyDown And .row <> .Rows - 1 Then
        .row = .row + 1
        .SetFocus
        msfgResult_EnterCell
    End If
    If KeyCode = vbKeyB Then
        txtEntryStr.SelBold = True
    End If
    If KeyCode = vbKeyU Then
        txtEntryStr.SelUnderline = True
    End If
    If KeyCode = vbKeyI Then
        txtEntryStr.SelItalic = True
    End If
    freeDelete = False
Else
    Select Case KeyCode
'        Case vbKeyDelete
'            If txtEntryStr.SelLength <> 0 And _
'               txtEntryStr.SelStart <> 0 Then
'               txtEntryStr.SelText = ""
'               KeyCode = 0
'            End If
'            freeDelete = True
        Case vbKeyReturn
            'keybd_event VK_TAB, 0, 0, 0
            'freeDelete = False
        Case vbKeyF2
            If txtEntryStr.SelStart > 0 Then
                txtEntryStr.SelStart = txtEntryStr.SelStart - 1
                txtEntryStr.SelLength = 1
                tempStr = txtEntryStr.SelText
                If tempStr = Chr(13) Then
                    txtEntryStr.SelStart = txtEntryStr.SelStart + 1
                    tempStr = " "
                End If
            Else
                tempStr = ""
            End If
            If tempStr = " " Then tempStr = "%"
            .row = mRow
            yClassForms.showSearchCode 13, tempStr, False, , , True, .TextMatrix(Val(lblRow.Caption), 23)
            If Len(yClassForms.LastSearchName) > 0 Then
                If tempStr = "%" Then
                    txtEntryStr.SelText = " " & yClassForms.LastSearchName & " "
                Else
                    txtEntryStr.SelText = yClassForms.LastSearchName & " "
                End If
                txtEntryStr.SelStart = Len(txtEntryStr.text)
            End If
            .row = mRow
        Case vbKeyTab
            KeyCode = 0
            txtEntryStr.SelText = Chr(9)
            pos = txtEntryStr.SelStart
            txtEntryStr.TextRTF = VBA.Left$(txtEntryStr.text, pos) & Space(6) & VBA.Mid$(txtEntryStr.text, pos + 1)
            txtEntryStr.SelStart = pos + 6
        Case Else
            freeDelete = False
    End Select
End If
.Col = 3
End With
End Sub

Private Sub txtEntryStr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 9 Then
        If txtEntryStr.SelLength > 0 Then
            KeyAscii = 0
        End If
    End If
'Debug.Print KeyAscii
End Sub

Private Sub txtEntryStr_KeyUp(KeyCode As Integer, Shift As Integer)
Dim Location As Long
If (KeyCode >= 65 And KeyCode <= 90) Or (KeyCode >= 48 And KeyCode <= 56) Then
  lstTemplate.ListIndex = SendMessage(lstTemplate.hWnd, _
        LB_FINDSTRING, -1, ByVal CStr(GetStrStart(txtEntryStr.text, txtEntryStr.SelStart)))
  If Not freeDelete Then
    If lstTemplate.ListIndex <> -1 Then
      Location = txtEntryStr.SelStart
      txtEntryStr.text = lstTemplate.text
      txtEntryStr.SelStart = Location
      txtEntryStr.SelLength = Len(lstTemplate) - Location
    End If
  End If
End If

End Sub

Private Sub txtEntryStrSmall_Change()
With msfgResult
    If Len(txtEntryStrSmall.text) > 0 Then
        .TextMatrix(.row, 3) = txtEntryStrSmall.text
'        .TextMatrix(.Row, 0) = txtEntryStrSmall.Text
        .Col = 0
        .CellForeColor = .BackColorFixed
        .Col = 3
    Else
        .TextMatrix(.row, 3) = ""
'        .TextMatrix(.Row, 0) = ""
    End If
End With
End Sub

Private Sub txtEntryStrSmall_KeyDown(KeyCode As Integer, Shift As Integer)
With msfgResult
If KeyCode = vbKeyReturn Then
        If .row = .Rows - 1 Then
            .row = .row
            If txtRemarks.Visible Then txtRemarks.SetFocus
            txtEntryStrSmall.Visible = False
            If fraPrevious.Visible Then fraPrevious.Visible = False
        Else
            .row = .row + 1
            msfgResult_EnterCell
        End If
        highLight
End If
If KeyCode = vbKeyF4 Then
    hideBlankInstrumentResults
End If

End With
End Sub

Private Sub txtEntryStrSmall_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtRemarks_Change()
If Len(txtRemarks.text) > 0 Then
     lblRemarks.Caption = GetSetting("HostForms2_SA", "LabelSettings", "Remarks", "Remarks") & " (" & Len(txtRemarks.text) & ")"
Else
    lblRemarks.Caption = GetSetting("HostForms2_SA", "LabelSettings", "Remarks", "Remarks")
End If
End Sub

Private Sub txtRemarks_GotFocus()
    highLight_bg
End Sub

Private Function hasResultValues() As Boolean
Dim ctr As Integer
Dim HasValue As Boolean
HasValue = False
With msfgResult
    For ctr = 1 To .Rows - 1
        If Len(Trim(.TextMatrix(ctr, 3))) > 0 And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            HasValue = True
            Exit For
        End If
    Next ctr
End With
hasResultValues = HasValue
End Function

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
Dim tempStr As String
If KeyCode = vbKeyF2 Then
    If txtRemarks.SelStart > 0 Then
        txtRemarks.SelStart = txtRemarks.SelStart - 1
        txtRemarks.SelLength = 1
        tempStr = txtRemarks.SelText
    Else
        tempStr = ""
    End If
    If tempStr = " " Then tempStr = "%"
    yClassForms.showSearchCode 9, tempStr, False, , , True, yInstrumentID
    If Len(yClassForms.LastSearchName) > 0 Then
        If tempStr = "%" Then
            txtRemarks.SelText = " " & yClassForms.LastSearchName & " "
        Else
            txtRemarks.SelText = yClassForms.LastSearchName & " "
        End If
        txtRemarks.SelStart = Len(txtRemarks.text)
    End If
End If
End Sub

Private Sub txtRemarks_LostFocus()
    txtRemarks.BackColor = &H80000005
End Sub

Private Sub FillCboPathologist()
Dim rstTemp As ADODB.Recordset
On Error GoTo errFound
Set rstTemp = myConnection.Execute("sp_Pathologist_SelectAll '" & ySectionCode & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboPathologist.Clear
    cboPathologist2.Clear
    cboPathologist.AddItem ""
    cboPathologist2.AddItem ""
    Do While Not rstTemp.EOF
        cboPathologist.AddItem rstTemp.Fields("Pathologist").Value
        cboPathologist2.AddItem rstTemp.Fields("Pathologist").Value
        rstTemp.MoveNext
    Loop
End If
Set rstTemp = Nothing
errFound:
End Sub

Private Sub FillCboNormalValues()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tbLabClassifications where Instrumentid = '" & yInstrumentID & "' and Active = 1")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboNormalValues.Clear
    cboNormalValues.AddItem ""
    Do While Not rstTemp.EOF
        cboNormalValues.AddItem rstTemp.Fields("ClassName").Value
        rstTemp.MoveNext
    Loop
End If
Set rstTemp = Nothing
End Sub


Private Function CboPathologistDefault() As String
'Dim rstTemp As adodb.Recordset
'Set rstTemp = myConnection.Execute("sp_Pathologist_SelectDefault '" & ySectionID & "'")
'If rstTemp.RecordCount > 0 Then
'    rstTemp.MoveFirst
'    CboPathologistDefault = rstTemp.Fields("Pathologist")
'Else
'    CboPathologistDefault = ""
'End If
'Set rstTemp = Nothing
CboPathologistDefault = GetSetting("HostForms2_SA", "Settings", "Default" & ySectionCode & "Pathologist", "")
End Function

Private Sub CboPathologistSetDefault(mPathologist As String)
    SaveSetting "HostForms2_SA", "Settings", "Default" & ySectionCode & "Pathologist", mPathologist
    'myConnection.Execute ("sp_Pathologist_UpdateDefault '" & mPathologist & "','" & SectionCode & "'")
End Sub

Private Function IsRequestLocked(myRequestID As String, mySpecimen As String, myStatus As String) As Boolean
Dim rstTemp As ADODB.Recordset
Dim tempLock As Boolean
tempLock = False
Select Case myStatus
    Case "", "0", "1", "2", "3", "4", "6"
        Set rstTemp = myConnection.Execute("sp_LockRequest_Select '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
        If rstTemp.RecordCount = 0 Then
            myConnection.Execute ("sp_LockRequest_Insert '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
            tempLock = False
        Else
            If Trim(rstTemp.Fields("WSID").Value & "") = Trim(WorkStationID) Then
                myConnection.Execute ("sp_LockRequest_Update '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
                tempLock = False
            Else
                If Val(Trim(rstTemp.Fields("TimeElapse").Value & "")) <= 5 Then
                    tempLock = True
                Else
                    myConnection.Execute ("sp_LockRequest_Update '" & WorkStationID & "','" & myRequestID & "','" & mySpecimen & "'")
                    tempLock = False
                End If
            End If
        End If
    Case Else
        tempLock = False
End Select
IsRequestLocked = tempLock
'lblClassName_Change
End Function

Private Sub RemoveRequestLock()
    myConnection.Execute "sp_LockRequest_Delete '" & WorkStationID & "'"
End Sub

Private Sub ShowLockInfo(Optional isVisible = True, Optional mCaption As String = "Locked. Sample is already opened by another user.", Optional mBackColor As Long = &HFFFF&, Optional mForeColor As Long = &H0&)
With msfgResult
    If isVisible Then
        msfgResult.height = msfgResult.height - picLock.height
        VScroll.height = msfgResult.height
        If Val(GetSetting("HostForms2_SA", "Settings", "Remarks", "1")) = 1 Then
            lblRemarks.Visible = True
            txtRemarks.Visible = True
            lblRemarks.Top = .Top + .height + 10
            txtRemarks.Top = lblRemarks.Top + lblRemarks.height
            txtRemarks.height = Me.ScaleHeight - .height - picLock.height - lblRemarks.height - tbrCommands.height 'txtRemarks.Top - picLock.Height
            lblTextDiff.Top = lblRemarks.Top
            lblDiff.Top = lblTextDiff.Top + lblTextDiff.height
            lblDiff.height = txtRemarks.height
            If OpenResult Then
                txtRemarks.enabled = True
            Else
                txtRemarks.enabled = False
            End If
            If Not hasDiff Then
                txtRemarks.Width = msfgResult.Width
                lblRemarks.Width = msfgResult.Width
                lblRemarks.Left = msfgResult.Left
                txtRemarks.Left = msfgResult.Left
            Else
                lblRemarks.Width = (.Width - (lblTextDiff.Width))
                txtRemarks.Width = lblRemarks.Width
                lblRemarks.Left = lblTextDiff.Left + lblTextDiff.Width
                txtRemarks.Left = lblTextDiff.Left + lblTextDiff.Width
            End If
            picLock.Top = txtRemarks.Top + txtRemarks.height
            picLock.Visible = True
            picLock.Width = .Width
            picLock.Left = .Left
            lblLock.Width = picLock.Width
            lblLock.Left = 0
            picLock.BackColor = mBackColor
            lblLock.ForeColor = mForeColor
        Else
            lblRemarks.Visible = False
            txtRemarks.Visible = False
        End If
        lblLock.Caption = mCaption
    Else
        picLock.Visible = False
        If Val(GetSetting("HostForms2_SA", "Settings", "Remarks", "1")) = 1 Then
            lblRemarks.Visible = True
            txtRemarks.Visible = True
            lblRemarks.Top = .Top + .height + 10
            txtRemarks.Top = lblRemarks.Top + lblRemarks.height
            txtRemarks.height = Me.ScaleHeight - .height - lblRemarks.height - tbrCommands.height
            lblTextDiff.Top = lblRemarks.Top
            lblDiff.Top = lblTextDiff.Top + lblTextDiff.height
            lblDiff.height = Me.height - lblDiff.Top - 100
            If Not hasDiff Then
                txtRemarks.Width = msfgResult.Width
                lblRemarks.Width = msfgResult.Width
                lblRemarks.Left = msfgResult.Left
                txtRemarks.Left = msfgResult.Left
            Else
                lblRemarks.Width = (.Width - (lblTextDiff.Width))
                txtRemarks.Width = lblRemarks.Width
                lblRemarks.Left = lblTextDiff.Left + lblTextDiff.Width
                txtRemarks.Left = lblTextDiff.Left + lblTextDiff.Width
            End If
        End If
    End If
End With
End Sub

Private Sub setAutoInstResult(mValues As String)
Dim arrValues1() As String
Dim arrValues2() As String
Dim ctr, ctr2 As Integer
InstrumentResultsUsed = mValues
With msfgResult
    If InStr(1, mValues, "|") > 0 Then
        arrValues1 = Split(mValues, vbCrLf)
        For ctr = 1 To .Rows - 1
            If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                If Len(Trim(.TextMatrix(ctr, 2))) > 0 And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                    .TextMatrix(ctr, 3) = ""
                    .TextMatrix(ctr, 2) = ""
                End If
            End If
        Next ctr
        For ctr = 0 To UBound(arrValues1)
'            If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                If InStr(1, arrValues1(ctr), "|") > 0 Then
                    arrValues2 = Split(arrValues1(ctr), "|")
                    For ctr2 = 1 To .Rows - 1
                        If Len(Trim(txtRemarks.text)) = 0 And ctr2 = 1 Then
                            txtRemarks.text = Trim(arrValues2(6))
                        End If
                        If .TextMatrix(ctr2, 9) = arrValues2(0) And Len(Trim(.TextMatrix(ctr2, 19))) = 0 And Trim(.TextMatrix(ctr2, 1)) <> Trim(.TextMatrix(ctr2, 2)) Then
                            .TextMatrix(ctr2, 2) = arrValues2(1) & " "
                            If IsNumeric(Trim(.TextMatrix(ctr2, 2))) And Not hasAlpha(Trim(.TextMatrix(ctr2, 2))) Then
                                .TextMatrix(ctr2, 3) = Val(.TextMatrix(ctr2, 2) * Val(.TextMatrix(ctr2, 7)))
                                .TextMatrix(ctr2, 3) = Format(.TextMatrix(ctr2, 3), IIf((Len(Trim(.TextMatrix(ctr2, 8))) > 0), .TextMatrix(ctr2, 8), ""))
                            Else
                                .TextMatrix(ctr2, 3) = Trim(.TextMatrix(ctr2, 2))
                            End If
                            setSIvalues
                        End If
                    Next ctr2
                End If
'            End If
        Next ctr
    End If
End With
End Sub

Private Function hasAlpha(myString As String) As Boolean
Dim ctr As Integer
If Len(myString) > 0 Then
    For ctr = 1 To Len(myString)
        'If (Asc(Mid(myString, ctr, 1)) < 48 Or Asc(Mid(myString, ctr, 1)) > 57) And Mid(myString, ctr, 1) <> "." Then
        If InStr(1, "1234567890.", Mid(Trim(myString), ctr, 1)) = 0 Then
            hasAlpha = True
            Exit Function
        End If
    Next ctr
End If
hasAlpha = False
End Function

Private Sub HighLightRow(myrow As Integer, mHighlight As Boolean)
Dim ctr As Integer
On Error GoTo errFound
If myrow <> 0 Then
    With msfgResult
        .Redraw = False
        If .Rows > myrow And .TextMatrix(myrow, 1) <> .TextMatrix(myrow, 2) Then
            .row = myrow
            For ctr = 4 To .Cols - 1
                .Col = ctr
                If mHighlight Then
                    If ctr = 3 Then
                        .CellBackColor = txtEntry.BackColor
                        .CellForeColor = txtEntry.ForeColor
                    Else
                        If .TextMatrix(.row, 22) = "CF" Then
                            .CellBackColor = vbButtonFace
                            .CellForeColor = txtEntry.ForeColor
                        Else
'                            .CellBackColor = vbHighlight
'                            .CellForeColor = vbHighlightText
                            .CellBackColor = vbButtonFace
                            .CellForeColor = vbButtonText
                        End If
                    End If
                Else
                    If .Cols > 28 Then
                        If .TextMatrix(myrow, 28) = "5" Then
                            .CellBackColor = &H80FF80
                            .CellForeColor = &H0&
                        ElseIf .TextMatrix(myrow, 28) = "4" Then
                            .CellBackColor = &H80FFFF
                            .CellForeColor = &H80000012
                        Else
                            .CellBackColor = vbWindowBackground
                            .CellForeColor = vbButtonText
                        End If
                    Else
                        .CellBackColor = vbWindowBackground
                        .CellForeColor = vbButtonText
                    End If
                End If
            Next ctr
            .Col = 0
            HighlightArrow.Visible = True
            HighlightArrow.Width = .CellWidth
            HighlightArrow.Top = (.CellTop + .Top) + ((.CellHeight / 2) - (HighlightArrow.height / 2))
            HighlightArrow.Left = .CellLeft + .Left
            HighlightArrow.BackColor = .CellBackColor
            HighlightArrow.ForeColor = .CellForeColor
        End If
        .Redraw = True
    End With
End If
errFound:
    If Err.Number <> 0 Then
        Err.Clear
        Resume Next
    End If
End Sub

Private Sub setNValuesNew(mClassID As String)
Dim ctr As Integer
Dim rstNormalRange As ADODB.Recordset
Dim mHigh As String
Dim mLow As String
Dim mNormal As String
Dim mArray() As String
mHigh = "High"
mLow = "Low"
mNormal = ""

Set rstNormalRange = myConnection.Execute("sp_GetNvalues '" & yInstrumentID & "','" & mClassID & "'")
For ctr = 1 To msfgResult.Rows - 1
    If msfgResult.TextMatrix(ctr, 1) <> msfgResult.TextMatrix(ctr, 2) Then
        msfgResult.TextMatrix(ctr, 5) = ""
        msfgResult.TextMatrix(ctr, 4) = ""
        msfgResult.TextMatrix(ctr, 16) = ""
        msfgResult.TextMatrix(ctr, 12) = ""
        msfgResult.TextMatrix(ctr, 14) = ""
    End If
Next ctr
If rstNormalRange.RecordCount > 0 Then
    rstNormalRange.MoveFirst
    Do While Not rstNormalRange.EOF
    With msfgResult
        For ctr = 1 To .Rows - 1
            If Len(Trim(msfgResult.TextMatrix(ctr, 20))) > 0 Then
                If InStr(1, msfgResult.TextMatrix(ctr, 20), "|") Then
                    mArray = Split(msfgResult.TextMatrix(ctr, 20), "|")
                    If UBound(mArray) >= 2 Then
                        mHigh = mArray(2)
                        mLow = mArray(0)
                        mNormal = mArray(1)
                    End If
                End If
            Else
                mHigh = "High"
                mLow = "Low"
                mNormal = ""
            End If

            If .TextMatrix(ctr, 1) <> .TextMatrix(ctr, 2) And Trim(.TextMatrix(ctr, 9)) = Trim(rstNormalRange.Fields("ExamID").Value) Then
                .TextMatrix(ctr, 4) = rstNormalRange.Fields("Display").Value
                .TextMatrix(ctr, 16) = rstNormalRange.Fields("DisplaySI").Value
                .TextMatrix(ctr, 12) = rstNormalRange.Fields("RangeUnit").Value & ""
                .TextMatrix(ctr, 14) = rstNormalRange.Fields("RangeUnitSI").Value & ""
                If Len(Trim(.TextMatrix(ctr, 3))) > 0 And IsNumeric(.TextMatrix(ctr, 3)) Then
                    If CDbl(.TextMatrix(ctr, 3)) > Val(rstNormalRange.Fields("RangeUp").Value) And CDbl(.TextMatrix(ctr, 3)) > Val(rstNormalRange.Fields("RangeDown").Value) Then
                        .TextMatrix(ctr, 5) = mHigh
                    ElseIf CDbl(.TextMatrix(ctr, 3)) < Val(rstNormalRange.Fields("RangeDown").Value) And CDbl(.TextMatrix(ctr, 3)) < Val(rstNormalRange.Fields("RangeUp").Value) Then
                        .TextMatrix(ctr, 5) = mLow
                    Else
                        .TextMatrix(ctr, 5) = mNormal
                    End If
                Else
                    .TextMatrix(ctr, 5) = ""
                End If
                Exit For
            End If
        Next ctr
    End With
    rstNormalRange.MoveNext
    Loop
End If
End Sub

Private Function ResultUnLock(mSampleNumber As String) As Boolean
Dim rstTemp As ADODB.Recordset
Dim tempVerifyDate As String
ResultUnLock = True
If yUserRights <> "1" Then
    If Len(mSampleNumber) > 0 Then
        Set rstTemp = myConnection.Execute("Select top 1 VerifyDate from tbLabRequestLog where SampleID ='" & mSampleNumber & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            tempVerifyDate = rstTemp.Fields("VerifyDate").Value & ""
            If Len(tempVerifyDate) > 0 And IsDate(tempVerifyDate) Then
                If DateDiff("D", tempVerifyDate, Now) > 30 Then
                    ResultUnLock = False
                End If
            End If
        End If
    End If
End If
End Function

Private Function GetRequestLogRem(mSampleNumber As String) As String
Dim rstTemp As ADODB.Recordset
Dim tempRemarks As String
tempRemarks = ""
If Len(mSampleNumber) > 0 Then
    Set rstTemp = myConnection.Execute("Select top 1 CancelRemarks from tbLabRequestLog where SampleID ='" & mSampleNumber & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        tempRemarks = rstTemp.Fields("CancelRemarks").Value & ""
    End If
End If
GetRequestLogRem = tempRemarks
End Function

Private Sub AutoResizeRow()
    Dim ColLoop As Long
    Dim RowLoop As Long

'    msfgResult.Redraw = False
    
    For RowLoop = 1 To msfgResult.Rows - 1
       ReSizeCellHeight RowLoop, 1
    Next RowLoop

'    msfgResult.Redraw = True
End Sub

Public Sub ReSizeCellHeight(myrow As Long, MyCol As Long)
    Dim LinesOfText As Long
    Dim HeightOfLine As Long

    msfgResult.row = myrow
    msfgResult.Col = MyCol

    Text1.Width = msfgResult.ColWidth(MyCol)

    Text1.Font.name = msfgResult.Font.name
    Text1.Font.Size = msfgResult.Font.Size
    Text1.Font.Bold = msfgResult.Font.Bold
    Text1.Font.Italic = msfgResult.Font.Italic
    Text1.Font.Strikethrough = msfgResult.Font.Strikethrough
    Text1.Font.Underline = msfgResult.Font.Underline

    Me.Font.name = msfgResult.Font.name
    Me.Font.Size = msfgResult.Font.Size
    Me.Font.Bold = msfgResult.Font.Bold
    Me.Font.Italic = msfgResult.Font.Italic
    Me.Font.Strikethrough = msfgResult.Font.Strikethrough
    Me.Font.Underline = msfgResult.Font.Underline
    
    Text1.text = msfgResult.TextMatrix(myrow, MyCol)
    HeightOfLine = Me.TextHeight(Text1.text)
    LinesOfText = SendMessage(Text1.hWnd, &HBA, 0&, 0&)
    
    If msfgResult.RowHeight(myrow) < (LinesOfText * HeightOfLine) And msfgResult.RowHeight(myrow) > 0 Then
        If msfgResult.RowHeight(myrow) < LinesOfText * HeightOfLine Then
            msfgResult.RowHeight(myrow) = LinesOfText * HeightOfLine
        End If
    End If
End Sub

Private Function AllFreeText() As Boolean
Dim tempBool As Boolean
Dim ctr As Integer
tempBool = False
'If msfgResult.Visible Then
    With msfgResult
        For ctr = 1 To .Rows - 1
            If .TextMatrix(ctr, 22) = "FT" Then
                tempBool = True
            Else
                tempBool = False
                Exit For
            End If
        Next ctr
    End With
'End If
AllFreeText = tempBool
End Function

Private Function GetSupplementary() As Integer
Dim ctr As Integer
Dim tempSupplementary As Integer
tempSupplementary = 0
On Error GoTo errFound
With msfgResult
    For ctr = 1 To .Rows - 1
        If Val(.TextMatrix(ctr, 27)) > tempSupplementary And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            tempSupplementary = Val(.TextMatrix(ctr, 27))
        End If
    Next ctr
End With
GetSupplementary = tempSupplementary
errFound:
    If Err.Number = 381 Then
        GetSupplementary = 0
    End If
End Function


Private Sub txtSampleID_DblClick()
'ShowLockInfo True, "test"
End Sub

Private Sub txtSpecimenRemarks_GotFocus()
    highLight
End Sub

Private Sub txtSpecimenRemarks_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtSpecimenRemarks_Change()
With msfgSampleDetails
    .TextMatrix(2, 1) = txtSpecimenRemarks.text
    If .TextMatrix(2, 2) = .TextMatrix(2, 1) Or Len(Trim(.TextMatrix(2, 1))) = 0 Then
        tbrCommands.Buttons("cancel").enabled = False
    Else
        tbrCommands.Buttons("cancel").enabled = True
    End If
End With
End Sub

Private Sub txtSpecimenRemarks_LostFocus()
    txtSpecimenRemarks.Visible = False
End Sub

Private Sub txtString_Change()
    msfgSampleDetails.TextMatrix(msfgSampleDetails.row, 1) = txtString.text
End Sub

Private Sub txtString_KeyDown(KeyCode As Integer, Shift As Integer)
Select Case KeyCode
    Case vbKeyF1
        txtString.text = Format(Now, "MM/dd/yyyy HH:mm")
    Case vbKeyF2
        txtString.text = Format(Now, "MM/dd/yyyy")
    Case vbKeyF3
        txtString.text = Format(Now, "HH:mm")
End Select
End Sub

Private Sub vscPDemoScroll_Change()
    msfgPatientInfo.TopRow = vscPDemoScroll.Value
End Sub

Private Function getSavedSupplementary(mSampleNumber As String) As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
tempStr = mSampleNumber
Set rstTemp = myConnection.Execute("sp_Supplementary_Count '" & mSampleNumber & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        tempStr = tempStr & "|" & rstTemp.Fields("Supplementary").Value
        rstTemp.MoveNext
    Loop
Else
    tempStr = tempStr & "|0"
End If
getSavedSupplementary = tempStr
Set rstTemp = Nothing
End Function

Private Function getVerifyDate(mSampleNumber As String) As String
Dim strTemp As String
Dim rstTemp As ADODB.Recordset
strTemp = ""
Set rstTemp = myConnection.Execute("sp_RequestLog_Select '" & mSampleNumber & "'")
    If rstTemp.RecordCount > 0 Then
        strTemp = rstTemp.Fields("VerifyDate").Value & ""
    End If
getVerifyDate = strTemp
Set rstTemp = Nothing
End Function

Private Function getSupplementaryStatus(mSampleNumber As String, mSupplementary As String, mDefault As String) As String
Dim strTemp As String
Dim rstTemp As ADODB.Recordset
strTemp = ""
Set rstTemp = myConnection.Execute("sp_RequestLog_Select '" & mSampleNumber & "','" & mSupplementary & "'")
    If rstTemp.RecordCount > 0 Then
        If Len(Trim(rstTemp.Fields("VerifyDate").Value & "")) > 0 Then
            strTemp = "5"
        ElseIf Len(Trim(rstTemp.Fields("VerifyDate").Value & "")) = 0 And Len(Trim(rstTemp.Fields("SaveDate").Value & "")) > 0 Then
            strTemp = "4"
        Else
            strTemp = mDefault
        End If
    Else
        strTemp = mDefault
    End If
getSupplementaryStatus = strTemp
Set rstTemp = Nothing
End Function

Private Function setSupplementary(mReport As String, mSupplementary As String) As String
    If mSupplementary = "0" Then
        setSupplementary = mReport
    Else
        setSupplementary = Replace(Format(mReport, ">"), ".RPT", "_" & mSupplementary & ".RPT")
    End If
End Function

Private Function setSupplementaryBlank(mSupplementary As String) As String
    If mSupplementary = "0" Then
        setSupplementaryBlank = ""
    Else
        setSupplementaryBlank = mSupplementary
    End If
End Function


Private Function FindSettings(mSectionCode As String, mSetCategory As String, mSetName As String, mDefault As String) As String
On Error GoTo errFound
Dim rstTemp As ADODB.Recordset
    
    If rstADFsettings.RecordCount > 0 Then
        rstADFsettings.Filter = "SetName = '" & mSetName & "'"
        If rstADFsettings.RecordCount > 0 Then
            FindSettings = rstADFsettings.Fields("SetValues").Value
        Else
            FindSettings = mDefault
        End If
        rstSettings.Filter = ""
    Else
        FindSettings = mDefault
    End If
errFound:
    If Err.Number = 3021 Then
        FindSettings = mDefault
    ElseIf Err.Number <> 0 Then
        FindSettings = mDefault
    End If
End Function

Private Function SetControl(mSettings As String) As String
Dim arrSett() As String
arrSett = Split(mSettings, "|")
Select Case arrSett(0)
    Case "STRING"
    Case "DATE/TIME"
            If arrSett(1) = "DateTime Now" Then
                dtpDateSelection.UpDown = False
                dtpDateSelection.Format = dtpCustom
                dtpDateSelection.CustomFormat = "MM/dd/yyyy HH:mm"
                dtpDateSelection.Value = Now
            ElseIf arrSett(1) = "DateTime Now @ 0hr" Then
                dtpDateSelection.UpDown = False
                dtpDateSelection.Format = dtpCustom
                dtpDateSelection.CustomFormat = "MM/dd/yyyy 00:00"
                dtpDateSelection.Value = Now
            ElseIf arrSett(1) = "DateTime Now @ 23:59" Then
                dtpDateSelection.UpDown = False
                dtpDateSelection.Format = dtpCustom
                dtpDateSelection.CustomFormat = "MM/dd/yyyy 23:59"
                dtpDateSelection.Value = Now
            ElseIf arrSett(1) = "Date Now" Then
                dtpDateSelection.UpDown = False
                dtpDateSelection.Format = dtpCustom
                dtpDateSelection.CustomFormat = "MM/dd/yyyy"
                dtpDateSelection.Value = Now
            ElseIf arrSett(1) = "Time Now" Then
                dtpDateSelection.UpDown = True
                dtpDateSelection.Format = dtpCustom
                dtpDateSelection.CustomFormat = "HH:mm"
                dtpDateSelection.Value = Now
            Else
                dtpDateSelection.UpDown = False
                dtpDateSelection.Format = dtpCustom
                dtpDateSelection.CustomFormat = "MM/dd/yyyy HH:mm"
                dtpDateSelection.Value = Now
            End If
    Case "USER"
        FillCBOUsers arrSett(1), cboSelection
    Case "SELECTION"
        fillCboSelection arrSett(1), cboSelection
End Select
SetControl = arrSett(0)
End Function

Private Sub fillCboSelection(myStr As String, mComboBox As ComboBox)
Dim rstSelection As ADODB.Recordset
Set rstSelection = myConnection.Execute("Select SelValues from tbSelectionValues where SelType = '" & myStr & "' order by SelSortOrder")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    mComboBox.Clear
    mComboBox.AddItem ""
    Do While Not rstSelection.EOF
        mComboBox.AddItem rstSelection.Fields("SelValues").Value
        rstSelection.MoveNext
    Loop
End If
End Sub

Private Sub FillCBOUsers(myStr As String, mComboBox As ComboBox)
Dim rstSelection As ADODB.Recordset
Dim tempRights As String
Select Case myStr
    Case "ADMIN"
        tempRights = "1"
    Case "LAB ADMIN"
        tempRights = "2"
    Case "LAB USER"
        tempRights = "3"
    Case "RECEPTION"
        tempRights = "4"
End Select
Set rstSelection = myConnection.Execute("Select UserDisplay from tbLabUsers where UserRights = '" & tempRights & "' order by UserDisplay")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    mComboBox.Clear
    mComboBox.AddItem ""
    Do While Not rstSelection.EOF
        mComboBox.AddItem rstSelection.Fields("UserDisplay").Value
        rstSelection.MoveNext
    Loop
End If
Set rstSelection = Nothing
End Sub

Private Function GetLastUserApprove(mSampleID As String) As String
Dim rstSelection As ADODB.Recordset
Dim tempStr As String
tempStr = ""
Set rstSelection = myConnection.Execute("Select VerifyUser from tbLabRequestLog where SampleID = '" & mSampleID & "'")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    tempStr = rstSelection.Fields("VerifyUser").Value & ""
End If
GetLastUserApprove = tempStr
Set rstSelection = Nothing
End Function

Private Function GetUserCanRelease(mUserID As String) As String
Dim rstSelection As ADODB.Recordset
Dim tempStr As String
tempStr = "0"
Set rstSelection = myConnection.Execute("Select isNULL(UserCanRelease,'0') as usercanrelease from tbLabUsers where UserID = '" & mUserID & "'")
If rstSelection.RecordCount > 0 Then
    rstSelection.MoveFirst
    tempStr = rstSelection.Fields("UserCanRelease").Value & ""
End If
GetUserCanRelease = tempStr
Set rstSelection = Nothing
End Function

Private Sub setDateTimeDefault()
Dim mSettings As String
Dim Value As String
Dim ctr As Integer
Dim arrSett() As String
Value = ""
With msfgSampleDetails
    For ctr = 5 To 9
        If Len(Trim(.TextMatrix(ctr, 2))) > 0 Then
            arrSett = Split(.TextMatrix(ctr, 2), "|")
            If arrSett(0) = "DATE/TIME" Then
                mSettings = arrSett(1)
                If mSettings = "DateTime Now" Then
                    Value = Format(Now, "MM/dd/yyyy HH:mm")
                ElseIf mSettings = "DateTime Now @ 0hr" Then
                    Value = Format(Now, "MM/dd/yyyy 00:00")
                ElseIf mSettings = "DateTime Now @ 23:59" Then
                    Value = Format(Now, "MM/dd/yyyy 23:59")
                ElseIf mSettings = "Date Now" Then
                    Value = Format(Now, "MM/dd/yyyy")
                ElseIf mSettings = "Time Now" Then
                    Value = Format(Now, "HH:mm")
                End If
                .row = ctr
                .Col = 1
                .CellAlignment = flexAlignLeftCenter
            End If
            .TextMatrix(ctr, 1) = Value
            Value = ""
        Else
            .TextMatrix(ctr, 1) = ""
        End If
    Next ctr
End With
End Sub

Private Function setDateTimeText(mValues As String, mSettings As String) As String
Dim Value As String
Dim ctr As Integer
Dim arrSett() As String
Value = ""
If Len(Trim(mSettings)) > 0 Then
    arrSett = Split(mSettings, "|")
    If arrSett(0) = "DATE/TIME" Then
        mSettings = arrSett(1)
        If mSettings = "DateTime Now" Then
            Value = Format(mValues, "MM/dd/yyyy HH:mm")
        ElseIf mSettings = "DateTime Now @ 0hr" Then
            Value = Format(mValues, "MM/dd/yyyy 00:00")
        ElseIf mSettings = "DateTime Now @ 23:59" Then
            Value = Format(mValues, "MM/dd/yyyy 23:59")
        ElseIf mSettings = "Date Now" Then
            Value = Format(mValues, "MM/dd/yyyy")
        ElseIf mSettings = "Time Now" Then
            Value = Format(mValues, "HH:mm")
        Else
            Value = Format(mValues, "MM/dd/yyyy HH:mm")
        End If
    End If
    setDateTimeText = Value
    Value = ""
End If
End Function

Private Sub CheckInstrumentResult()
Dim tempSample() As String
    If SampleCount = 1 Then
        If InStr(1, ySampleDetails, "^") > 0 Then
            tempSample = Split(ySampleDetails, "^")
        Else
            tempSample = Split("^^^^^^", "^")
        End If
    ElseIf SampleCount > 1 Then
        If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
            tempSample = Split(arrSampleDetails(CurrentCount), "^")
        Else
            tempSample = Split("^^^^^^", "^")
        End If
    Else
        tempSample = Split("^^^^^^", "^")
    End If
    If tempSample(1) = "2" And hasInstrumentResult > 0 Then
        If MsgBox("Instrument Result Detected. Update Status?", vbYesNo + vbQuestion + vbDefaultButton2) = vbYes Then
            myConnection.Execute "sp_RequestValuesInst_Update '" & msfgPatientInfo.TextMatrix(2, 1) & "'"
            RefreshSample
            SetPatientDetails
        End If
    End If
End Sub

Private Sub SaveAdditional()
Dim ctr As Integer
Dim tempStr As String
Dim mSampleID As String
Dim mSupplementary As String
Dim hasData As Boolean
hasData = False
tempStr = ""
mSampleID = msfgPatientInfo.TextMatrix(2, 1)
mSupplementary = msfgSampleDetails.TextMatrix(0, 1)
With msfgSampleDetails
    For ctr = 5 To 9
        If Len(Trim(.TextMatrix(ctr, 0))) > 0 Or Len(Trim(.TextMatrix(ctr, 1))) > 0 Then
            hasData = True
            If Len(Trim(tempStr)) > 0 Then
                tempStr = tempStr & ",'" & Replace(.TextMatrix(ctr, 0), "'", "''") & "','" & Replace(.TextMatrix(ctr, 1), "'", "''") & "'"
            Else
                tempStr = "'" & Replace(.TextMatrix(ctr, 0), "'", "''") & "','" & Replace(.TextMatrix(ctr, 1), "'", "''") & "'"
            End If
        Else
            If Len(Trim(tempStr)) > 0 Then
                tempStr = tempStr & ",NULL,NULL"
            Else
                tempStr = "NULL,NULL"
            End If
        End If
        SaveSetting "HostForms2_SA", "RESFRM", "ADDFLD" & ctr - 4, .TextMatrix(ctr, 1)
    Next ctr
    If hasData Then
        myConnection.Execute "sp_ResultItemsAdditional_Insert '" & mSampleID & "','" & mSupplementary & "'," & tempStr
    End If
End With
End Sub

Private Sub LoadSavedAdditional()
Dim mSampleID As String
Dim mSupplementary As String
Dim rstTemp As ADODB.Recordset
Dim tempSample() As String
Dim arrSet() As String
Dim myStatus As String
Dim ctr As Integer
setDateTimeDefault

If SampleCount = 1 Then
    If InStr(1, ySampleDetails, "^") > 0 Then
        tempSample = Split(ySampleDetails, "^")
    Else
        tempSample = Split("^^^^^^", "^")
    End If
ElseIf SampleCount > 1 Then
    If InStr(1, arrSampleDetails(CurrentCount), "^") > 0 Then
        tempSample = Split(arrSampleDetails(CurrentCount), "^")
    Else
        tempSample = Split("^^^^^^", "^")
    End If
Else
    tempSample = Split("^^^^^^", "^")
End If
myStatus = tempSample(1)

mSampleID = msfgPatientInfo.TextMatrix(2, 1)
mSupplementary = msfgSampleDetails.TextMatrix(0, 1)
Set rstTemp = myConnection.Execute("sp_ResultItemsAdditional_Select '" & mSampleID & "','" & mSupplementary & "'")
If rstTemp.RecordCount > 0 Then
    If myStatus = 5 Then
        With msfgSampleDetails
            .TextMatrix(5, 0) = rstTemp.Fields("Reserve1Label").Value & ""
            .TextMatrix(6, 0) = rstTemp.Fields("Reserve2Label").Value & ""
            .TextMatrix(7, 0) = rstTemp.Fields("Reserve3Label").Value & ""
            .TextMatrix(8, 0) = rstTemp.Fields("Reserve4Label").Value & ""
            .TextMatrix(9, 0) = rstTemp.Fields("Reserve5Label").Value & ""
        
            .TextMatrix(5, 1) = rstTemp.Fields("Reserve1Value").Value & ""
            .TextMatrix(6, 1) = rstTemp.Fields("Reserve2Value").Value & ""
            .TextMatrix(7, 1) = rstTemp.Fields("Reserve3Value").Value & ""
            .TextMatrix(8, 1) = rstTemp.Fields("Reserve4Value").Value & ""
            .TextMatrix(9, 1) = rstTemp.Fields("Reserve5Value").Value & ""
        End With
    Else
        With msfgSampleDetails
            For ctr = 0 To 4
                If Val(FindSettings("ALL", "RESFRM", "EN_ADDFIELD" & ctr + 1, "0")) = 1 Then
                    .TextMatrix(5 + ctr, 0) = FindSettings("ALL", "RESFRM", "TX_ADDFIELD" & ctr + 1, "")
                    .TextMatrix(5 + ctr, 2) = FindSettings("ALL", "RESFRM", "SET_ADDFIELD" & ctr + 1, "STRING||0")
                    .RowHeight(5 + ctr) = 315
                Else
                    .RowHeight(5 + ctr) = 0
                End If
            Next ctr
            .TextMatrix(5, 1) = rstTemp.Fields("Reserve1Value").Value & ""
            .TextMatrix(6, 1) = rstTemp.Fields("Reserve2Value").Value & ""
            .TextMatrix(7, 1) = rstTemp.Fields("Reserve3Value").Value & ""
            .TextMatrix(8, 1) = rstTemp.Fields("Reserve4Value").Value & ""
            .TextMatrix(9, 1) = rstTemp.Fields("Reserve5Value").Value & ""
        End With
    End If
ElseIf rstTemp.RecordCount = 0 Then
    With msfgSampleDetails
        For ctr = 0 To 4
            If Val(FindSettings("ALL", "RESFRM", "EN_ADDFIELD" & ctr + 1, "0")) = 1 Then
                .TextMatrix(5 + ctr, 0) = FindSettings("ALL", "RESFRM", "TX_ADDFIELD" & ctr + 1, "")
                .TextMatrix(5 + ctr, 2) = FindSettings("ALL", "RESFRM", "SET_ADDFIELD" & ctr + 1, "STRING||0")
                .RowHeight(5 + ctr) = 315
            Else
                .RowHeight(5 + ctr) = 0
            End If
            If myStatus = "5" Then
                .TextMatrix(5 + ctr, 1) = ""
            Else
                If Len(.TextMatrix(5 + ctr, 2)) > 0 And InStr(1, .TextMatrix(5 + ctr, 2), "|") > 0 Then
                    arrSet = Split(.TextMatrix(5 + ctr, 2), "|")
                    If arrSet(2) = "1" Then
                        If arrSet(0) = "DATE/TIME" Then
                            If Len(Trim(.TextMatrix(5 + ctr, 1))) = 0 Then
                                .TextMatrix(5 + ctr, 1) = setDateTimeText(Now, .TextMatrix(5 + ctr, 2))
                            Else
                                .TextMatrix(5 + ctr, 1) = setDateTimeText(.TextMatrix(5 + ctr, 1), .TextMatrix(5 + ctr, 2))
                            End If
                        Else
                            .TextMatrix(5 + ctr, 1) = GetSetting("HostForms2_SA", "RESFRM", "ADDFLD" & ctr + 1, .TextMatrix(5 + ctr, 1))
                        End If
                    Else
                        If arrSet(0) = "DATE/TIME" Then
                            If arrSet(1) = "" Then
                                .TextMatrix(5 + ctr, 1) = ""
                            Else
                                If Len(Trim(.TextMatrix(5 + ctr, 1))) = 0 Then
                                    .TextMatrix(5 + ctr, 1) = setDateTimeText(Now, .TextMatrix(5 + ctr, 2))
                                Else
                                    .TextMatrix(5 + ctr, 1) = setDateTimeText(.TextMatrix(5 + ctr, 1), .TextMatrix(5 + ctr, 2))
                                End If
                            End If
                        Else
                            .TextMatrix(5 + ctr, 1) = ""
                        End If
                    End If
                Else
                    .TextMatrix(5 + ctr, 1) = ""
                End If
            End If
        Next ctr
    End With
End If
End Sub

Private Function ConvertToNumeric(mValue As String) As String
Dim tValue As String
Dim tNumeric As Double
Dim arrValue() As String
tValue = Format(mValue, ">")
tValue = Replace(tValue, "  ", " ")
tValue = Replace(tValue, "  ", " ")
tValue = Replace(tValue, "LESS THAN", "<")
tValue = Replace(tValue, "GREATER THAN", ">")
tValue = Replace(tValue, "MORE THAN", ">")
tValue = Replace(tValue, "<", "<|")
tValue = Replace(tValue, ">", ">|")
tValue = Replace(tValue, ">=", "=|")
If InStr(1, tValue, "|") > 0 Then
    arrValue = Split(tValue, "|")
    If Len(Trim(arrValue(0))) > 0 And Len(Trim(arrValue(1))) > 0 Then
        If IsNumeric(arrValue(1)) Then
            Select Case arrValue(0)
                Case ">"
                    tNumeric = CDbl(arrValue(1)) * 1.1
                    ConvertToNumeric = CStr(tNumeric)
                Case "<"
                    tNumeric = CDbl(arrValue(1)) / 1.1
                    ConvertToNumeric = CStr(tNumeric)
                Case "="
                    tNumeric = CDbl(arrValue(1))
                    ConvertToNumeric = CStr(tNumeric)
                Case Else
                    ConvertToNumeric = ""
            End Select
        Else
            ConvertToNumeric = ""
        End If
    Else
        ConvertToNumeric = ""
    End If
Else
    ConvertToNumeric = ""
End If
End Function

Private Sub ShowFreeText(mTop As Long, mLeft As Long, mHeight As Long, mWidth As Long, mText As String, mExamID As String, mRTF As String)
Dim rstFT As ADODB.Recordset
Dim mFont As String
Dim mFontSize As String
Dim mTemplate As String
ftxFormatted = False
With ftContainer
    .Visible = True
    .Top = mTop
    .Left = mLeft
    .height = mHeight
    .Width = mWidth
End With
Set rstFT = myConnection.Execute("sp_LabExamFT_Get '" & mExamID & "'")
If rstFT.RecordCount > 0 Then
    mFont = rstFT.Fields("FTXFONT").Value
    mFontSize = rstFT.Fields("FTXFONTSIZE").Value
    mTemplate = rstFT.Fields("FTXTEMPLATE").Value & ""
    If Trim(rstFT.Fields("FTXFORMATTED").Value) = "1" Then
        ftxFormatted = True
    End If
Else
    mFont = "TIMES NEW ROMAN"
    mFontSize = "12"
End If
With txtEntryStr
    .Font.name = mFont
    .Font.Size = Val(mFontSize)
    .MaxLength = 0
    .Visible = True
    .Width = ftContainer.Width - 100
    .Left = 50
    .Top = 50
    .height = ftContainer.height - cmdDone.height - 100
    .Visible = False
    If ftxFormatted Then
        txtEntryStrOrg.Font.name = .Font.name
        txtEntryStrOrg.Font.Size = .Font.Size
        If Len(mRTF) > 0 Then
            txtEntryStrOrg.TextRTF = mRTF
            .TextRTF = mRTF
        Else
            txtEntryStrOrg.TextRTF = mTemplate
            .TextRTF = mTemplate
        End If
    Else
        txtEntryStrOrg.text = mText
        .text = mText
    End If
    .Visible = True
    cmdDone.enabled = False
    cmdCancel.Visible = False
    cmdDone.Top = .height + 75
    cmdCancel.Top = .height + 75
    cmdResize.Top = .height + 75
    cmdDone.Left = (.Width + 50) - cmdDone.Width
    cmdCancel.Left = (.Width) - (cmdDone.Width + cmdCancel.Width)
    cmdResize.Left = .Left
    cmdResize.Caption = 1
    If .Visible Then .SetFocus
End With
End Sub

Private Sub HideFreeText()
    ftContainer.Visible = False
    msfgResult.enabled = True
    tbrEdit.Visible = False
End Sub

Private Sub ResizeFreeText(mTop As Long, mLeft As Long, mHeight As Long, mWidth As Long, mTitle As String)
With ftContainer
    .Visible = True
    .Top = mTop
    .Left = mLeft
    .height = mHeight
    .Width = mWidth
End With
With txtEntryStr
    .MaxLength = 0
    .Visible = True
    .Width = ftContainer.Width - 100
    .Left = 50
    .Top = 50
    .height = ftContainer.height - cmdDone.height - 100
    cmdDone.Top = .height + 75
    cmdCancel.Top = .height + 75
    cmdResize.Top = .height + 75
    cmdDone.Left = (.Width + 50) - cmdDone.Width
    cmdCancel.Left = (.Width) - (cmdDone.Width + cmdCancel.Width)
    cmdResize.Left = .Left
    If .Visible Then .SetFocus
End With
If Len(mTitle) > 0 Then
    lblTitle.Caption = mTitle
    lblTitle.Visible = True
    lblTitle.Width = txtEntryStr.Width
    lblTitle.Top = txtEntryStr.Top
    lblTitle.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    lblTitle.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    tbrEdit.Top = lblTitle.Top + lblTitle.height
    tbrEdit.Width = lblTitle.Width
    cmdCancel.Visible = True
    If ftxFormatted Then
        tbrEdit.Visible = True
        txtEntryStr.Top = txtEntryStr.Top + lblTitle.height + 50 + tbrEdit.height
        txtEntryStr.height = txtEntryStr.height - (lblTitle.height + 50) - tbrEdit.height
    Else
        tbrEdit.Visible = False
        txtEntryStr.Top = txtEntryStr.Top + lblTitle.height + 50
        txtEntryStr.height = txtEntryStr.height - (lblTitle.height + 50)
    End If
Else
    lblTitle.Visible = False
    cmdCancel.Visible = True
    tbrEdit.Visible = False
End If
End Sub

Private Sub HandleSupplementaryResult(mSampleID As String)
Dim rstTemp As ADODB.Recordset
Dim ctr As Integer
Dim ColCtr As Integer
Dim bColor As Long
Dim fColor As Long
Dim ResStatus As String
Dim ctr2 As Integer
Set rstTemp = myConnection.Execute("sp_GetSavedSupplementary '" & mSampleID & "','" & yInstrumentID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
    With msfgResult
'    .Redraw = False
        For ctr = 1 To .Rows - 1
            If Trim(.TextMatrix(ctr, 9)) = Trim(rstTemp.Fields("ExamID").Value & "") Then
                If .Cols <= 28 Then
                    .Cols = 29
                    .ColWidth(28) = 0
                End If
                ResStatus = getSupplementaryStatus(mSampleID, Trim(rstTemp.Fields("Supplementary").Value & ""), "4")
                If ResStatus = "5" Then
                    If Trim(rstTemp.Fields("Supplementary").Value & "") = msfgSampleDetails.TextMatrix(0, 1) Then
                        bColor = vbWindowBackground
                        fColor = vbButtonText
                    Else
                        bColor = &H80FF80
                        fColor = &H0&
                    End If
                ElseIf ResStatus = "4" Then
                    If Trim(rstTemp.Fields("Supplementary").Value & "") = msfgSampleDetails.TextMatrix(0, 1) Then
                        bColor = vbWindowBackground
                        fColor = vbButtonText
                    Else
                        bColor = &H80FFFF
                        fColor = &H80000012
                    End If
                Else
                    bColor = &H404040
                    fColor = &HFFFFFF
                End If
                .TextMatrix(ctr, 28) = ResStatus
                If Trim(rstTemp.Fields("SupplementaryHandler").Value & "") = 2 Then
                    If Len(Trim(.TextMatrix(ctr, 3))) = 0 Then
                        .TextMatrix(ctr, 3) = Trim(rstTemp.Fields("Result").Value & "")
                        .TextMatrix(ctr, 2) = ""
                    End If
                ElseIf Trim(rstTemp.Fields("SupplementaryHandler").Value & "") = 3 Then
                    If ResStatus = "5" Then
                        .TextMatrix(ctr, 3) = Trim(rstTemp.Fields("Result").Value & "")
                        .TextMatrix(ctr, 19) = Trim(rstTemp.Fields("Result").Value & "")
                        .TextMatrix(ctr, 2) = ""
                    Else
                        .TextMatrix(ctr, 3) = Trim(rstTemp.Fields("Result").Value & "")
                        .TextMatrix(ctr, 2) = ""
                    End If
                End If
                If .TextMatrix(ctr, 22) = "FT" Then
                    .TextMatrix(ctr, 3) = .TextMatrix(ctr, 3) & " "
                    For ctr2 = 3 To 8
                        .TextMatrix(ctr, ctr2) = .TextMatrix(ctr, 3)
                    Next ctr2
                    For ctr2 = 10 To 16
                        .TextMatrix(ctr, ctr2) = .TextMatrix(ctr, 3)
                    Next ctr2
                End If
                .row = ctr
                For ColCtr = 3 To .Cols - 1
                    .Col = ColCtr
                    .CellBackColor = bColor
                    .CellForeColor = fColor
                Next ColCtr
                .Col = 3
                .row = 1
            End If
        Next ctr
'    .Redraw = True
    End With
    rstTemp.MoveNext
    Loop
End If
SetResultOrg
End Sub

Private Sub SetResultOrg()
Dim ctr As Integer
With msfgResult
    msfgResultOrg.Rows = .Rows
    For ctr = 1 To .Rows - 1
        msfgResultOrg.TextMatrix(ctr, 0) = .TextMatrix(ctr, 3)
    Next ctr
End With
End Sub

Private Function HasModifiedResult() As Boolean
Dim ctr As Integer
Dim HasModified As Boolean
HasModified = False
With msfgResult
    For ctr = 1 To .Rows - 1
        If Trim(.TextMatrix(ctr, 3)) <> Trim(msfgResultOrg.TextMatrix(ctr, 0)) Then
            HasModified = True
            Exit For
        End If
    Next ctr
End With
HasModifiedResult = HasModified
End Function

Private Function VisibleRows() As Integer
Dim ctr As Integer
Dim mCount As Integer
mCount = 0
With msfgPatientInfo
    For ctr = 0 To .Rows - 1
        If .RowIsVisible(ctr) And .RowHeight(ctr) > 0 Then mCount = mCount + 1
    Next ctr
End With
VisibleRows = mCount
End Function

Private Sub InDiffIresult()
Dim ctr As Integer
With msfgResult
    For ctr = 1 To .Rows - 1
        If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            .TextMatrix(ctr, 2) = .TextMatrix(ctr, 2) & "  "
        End If
    Next ctr
End With
End Sub

Private Sub setStatus()
Dim arrTemp() As String
Dim arrTemp2() As String
If InStr(1, ySampleDetails, "|") > 0 Then
    arrTemp2 = Split(ySampleDetails, "|")
    arrTemp = Split(arrTemp2(CurrentCount), "^")
Else
    arrTemp = Split(ySampleDetails, "^")
End If
lblStatus.Caption = ""

Select Case Trim(arrTemp(1))
    Case "0", ""
        tempPic.PaintPicture imgImages2.Overlay("new", 6), 0, 0, tempPic.Width, tempPic.height
        picStatus.BackColor = vbWhite
        lblStatus.ForeColor = vbBlack
    Case "1"
        If Len(arrTemp(6)) > 0 Then
            tempPic.PaintPicture imgImages2.Overlay("checkin", getSuppOverlay(arrTemp(5), "checkinloc")), 0, 0, tempPic.Width, tempPic.height
            lblStatus.Caption = "Checked-In"
        Else
            tempPic.PaintPicture imgImages2.Overlay("checkin", getSuppOverlay(arrTemp(5), "checkin")), 0, 0, tempPic.Width, tempPic.height
            lblStatus.Caption = "Request"
        End If
        picStatus.BackColor = GetSetting("LMS", "FormColors", "CheckedInCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "CheckedInColText", vbBlack)
    Case "2"
        tempPic.PaintPicture imgImages2.Overlay("ongoing", 3), 0, 0, tempPic.Width, tempPic.height
        lblStatus.Caption = "On-Going"
        picStatus.BackColor = GetSetting("LMS", "FormColors", "OnGoingCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "OnGoingColText", vbBlack)
    Case "3"
        tempPic.PaintPicture imgImages2.Overlay("ready", getSuppOverlay(arrTemp(5), "ready")), 0, 0, tempPic.Width, tempPic.height
        lblStatus.Caption = "I.Result"
        picStatus.BackColor = GetSetting("LMS", "FormColors", "ReadyCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "ReadyColText", vbBlack)
    Case "4"
        tempPic.PaintPicture imgImages2.Overlay("saved", getSuppOverlay(arrTemp(5), "saved")), 0, 0, tempPic.Width, tempPic.height
        lblStatus.Caption = "Saved/Review"
        picStatus.BackColor = GetSetting("LMS", "FormColors", "SavedDocCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "SavedDocColText", vbBlack)
    Case "5"
        If Trim(arrTemp(7)) = "1" Then
            tempPic.PaintPicture imgImages2.Overlay("printed", "hold"), 0, 0, tempPic.Width, tempPic.height
            lblStatus.Caption = "For Validation"
        Else
            tempPic.PaintPicture imgImages2.Overlay("printed", getSuppOverlay(arrTemp(5), "printed")), 0, 0, tempPic.Width, tempPic.height
            lblStatus.Caption = "Approved"
        End If
        picStatus.BackColor = GetSetting("LMS", "FormColors", "PrintedDocCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "PrintedDocColText", vbBlack)
    Case "6"
        tempPic.PaintPicture imgImages2.Overlay("unapprove", getSuppOverlay(arrTemp(5), "unapprove")), 0, 0, tempPic.Width, tempPic.height
        lblStatus.Caption = "Unapproved"
        picStatus.BackColor = GetSetting("LMS", "FormColors", "UnapprovedCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "UnapprovedColText", vbBlack)
    Case "7"
        If arrTemp(7) = "1" Then
            tempPic.PaintPicture imgImages2.Overlay("checkinloc", "canceloverlay"), 0, 0, tempPic.Width, tempPic.height
        Else
            tempPic.PaintPicture imgImages2.Overlay("checkin", "canceloverlay"), 0, 0, tempPic.Width, tempPic.height
        End If
        lblStatus.Caption = "Cancelled"
        picStatus.BackColor = GetSetting("LMS", "FormColors", "CancelledCol", vbWhite)
        lblStatus.ForeColor = GetSetting("LMS", "FormColors", "CancelledColText", vbBlack)
End Select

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

Private Function HoldResult(mResultStatus As String, Optional ShowWarning As Boolean = False, Optional CustomMessage As String = "") As Integer
Dim DefaultValue As Integer
Set rstADFsettings = myConnection.Execute("sp_LoadCatSetting '" & "ALL" & "','RESFRM'")
Select Case AutoRelease
    Case "ALL"
        DefaultValue = 0
    Case "NONE"
        DefaultValue = 1
        If ShowWarning Then
            If Len(Trim(CustomMessage)) > 0 Then
                MsgBox CustomMessage, vbOKOnly + vbInformation, "Restriction"
            Else
                If Val(FindSettings("ALL", "RESFRM", "AUTORELEASEWARNING", "1")) = 1 Then
                    MsgBox "Due to restriction set on the system, all approved results is subject for verification.", vbOKOnly + vbInformation, "Restriction"
                End If
            End If
        End If
    Case "NORMAL"
        If mResultStatus = "NORMAL" Then
            DefaultValue = 0
        ElseIf mResultStatus = "ABNORMAL" Or mResultStatus = "CRITICAL" Then
            DefaultValue = 1
            If ShowWarning Then
                If Len(Trim(CustomMessage)) > 0 Then
                    MsgBox CustomMessage, vbOKOnly + vbInformation, "Restriction"
                Else
                    If Val(FindSettings("ALL", "RESFRM", "AUTORELEASEWARNING", "1")) = 1 Then
                        MsgBox "Abnormal or Critical values detected." & vbCrLf & "Due to restriction set on the system, results with abnormal or critical values is subject for verification.", vbOKOnly + vbInformation, "Restriction"
                    End If
                End If
            End If
        End If
    Case "NONCRITICAL"
        If mResultStatus = "CRITICAL" Then
            DefaultValue = 1
            If ShowWarning Then
                If Len(Trim(CustomMessage)) > 0 Then
                    MsgBox CustomMessage, vbOKOnly + vbInformation, "Restriction"
                Else
                    If Val(FindSettings("ALL", "RESFRM", "AUTORELEASEWARNING", "1")) = 1 Then
                        MsgBox "Critical values detected." & vbCrLf & "Due to restriction set on the system, results with critical values is subject for verification.", vbOKOnly + vbInformation, "Restriction"
                    End If
                End If
            End If
        End If
    Case Else
        DefaultValue = 0
End Select
HoldResult = DefaultValue
End Function

Private Function GetAllResultStatus() As String
Dim ctr As Integer
Dim mStatus As String
mStatus = "NORMAL"
With msfgResult
    For ctr = 1 To .Rows - 1
        If Trim(.TextMatrix(ctr, 5)) = "" And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            If mStatus = "NORMAL" Then mStatus = "NORMAL"
        ElseIf (Trim(.TextMatrix(ctr, 5)) = "High" Or Trim(.TextMatrix(ctr, 5)) = "Low") And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            If mStatus = "NORMAL" Then mStatus = "ABNORMAL"
        ElseIf (Trim(.TextMatrix(ctr, 5)) = "C. High" Or Trim(.TextMatrix(ctr, 5)) = "C. Low") And Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
            If mStatus = "NORMAL" Or mStatus = "ABNORMAL" Then
                mStatus = "CRITICAL"
                Exit For
            End If
        Else
            If mStatus = "NORMAL" Then mStatus = "NORMAL"
        End If
    Next ctr
End With
GetAllResultStatus = mStatus
End Function

Private Function TrackSpecimen(mySampleID As String) As String
Dim rstTemp As ADODB.Recordset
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
                Case "REQUEST"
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

Private Sub VSinitialize(mTrans As String)
Dim ctr As Integer
Dim strVerSaHdr As String
Dim strVerSaDtl As String
Dim tempStatus  As String
If EnableVSP Then
    strVerSaHdr = ""
    strVerSaDtl = ""
    With msfgResult
        strVerSaHdr = msfgPatientInfo.TextMatrix(2, 1) & "|" & yUserID & "|" & msfgSampleDetails.TextMatrix(4, 1) & "|" & txtRemarks.text & "|" & msfgSampleDetails.TextMatrix(0, 1)
        For ctr = 1 To .Rows - 1
            If Trim(.TextMatrix(ctr, 1)) <> Trim(.TextMatrix(ctr, 2)) Then
                If Len(Trim(.TextMatrix(ctr, 20))) > 0 Then
                    tempStatus = .TextMatrix(ctr, 5)
                Else
                    tempStatus = .TextMatrix(ctr, 5)
                End If
                If Val(FindSettings("ALL", "RESFRM", "SaveBlankResult", "0")) = 1 Then
                    strVerSaDtl = strVerSaDtl & msfgPatientInfo.TextMatrix(2, 1) & "|" & .TextMatrix(ctr, 9) & "|" & .TextMatrix(ctr, 2) & "|" & _
                         Replace(.TextMatrix(ctr, 3), "'", "''") & "|" & .TextMatrix(ctr, 4) & "|" & .TextMatrix(ctr, 12) & "|" & tempStatus & "|" & .TextMatrix(ctr, 0) & "|" & .TextMatrix(ctr, 1) & "|" & ctr & "|" & .TextMatrix(ctr, 16) & "|" & .TextMatrix(ctr, 14) & "|" & .TextMatrix(ctr, 15) & "|" & .TextMatrix(ctr, 18) & "|" & .TextMatrix(ctr, 21) & "|" & .TextMatrix(ctr, 6) & "<SP>"
                Else
                    strVerSaDtl = strVerSaDtl & msfgPatientInfo.TextMatrix(2, 1) & "|" & .TextMatrix(ctr, 9) & "|" & .TextMatrix(ctr, 2) & "|" & _
                         Replace(.TextMatrix(ctr, 3), "'", "''") & "|" & .TextMatrix(ctr, 4) & "|" & .TextMatrix(ctr, 12) & "|" & tempStatus & "|" & .TextMatrix(ctr, 0) & "|" & .TextMatrix(ctr, 1) & "|" & ctr & "|" & .TextMatrix(ctr, 16) & "|" & .TextMatrix(ctr, 14) & "|" & .TextMatrix(ctr, 15) & "|" & .TextMatrix(ctr, 18) & "|" & .TextMatrix(ctr, 21) & "|" & .TextMatrix(ctr, 6) & "<SP>"
                End If
            End If
        Next ctr
        If EnableVSP Then
            Select Case mTrans
                Case "APPROVE"
                    ObjVSP.ProcessVSP strVerSaHdr, strVerSaDtl
                Case "CANCEL"
                    ObjVSP.CancelVSP strVerSaHdr, strVerSaDtl
                Case "UNAPPROVE"
                    ObjVSP.UnapproveVSP strVerSaHdr, strVerSaDtl
            End Select
        End If
        strVerSaHdr = ""
        strVerSaDtl = ""
    End With
End If
End Sub

Private Sub CheckDuplicatePID(mPID As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("select  COUNT(PID) as PIDCount from tbPatientData where PID = '" & mPID & "' group by PID having COUNT(PID) > 1")
If rstTemp.RecordCount > 0 Then
    If Val(rstTemp.Fields("PIDCount").Value & "") > 1 Then
        ShowLockInfo True, "WARNING: Duplicate PID Detected."
    End If
End If
Set rstTemp = Nothing
End Sub

Private Sub SetSavedParam(mParamVal As String)
Dim arrParam1() As String
Dim arrParam2() As String
Dim ctr1 As Integer
Dim ctr2 As Integer
If Len(Trim(mParamVal)) > 0 Then
    arrParam1 = Split(mParamVal, vbCr)
    For ctr1 = 0 To UBound(arrParam1)
        arrParam2 = Split(arrParam1(ctr1), "|")
        
    Next ctr1
End If
End Sub

