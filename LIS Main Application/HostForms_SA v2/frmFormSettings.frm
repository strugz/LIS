VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmFormSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Form Settings"
   ClientHeight    =   7020
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7530
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7020
   ScaleWidth      =   7530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   7770
      TabIndex        =   97
      Top             =   1320
      Width           =   2295
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Form Settings"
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
         TabIndex        =   98
         Top             =   150
         Width           =   1335
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   7005
      Index           =   0
      Left            =   0
      TabIndex        =   99
      Top             =   0
      Width           =   7515
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save Settings"
         Height          =   435
         Left            =   4200
         TabIndex        =   25
         Top             =   6480
         Width           =   1485
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   6135
         Left            =   180
         TabIndex        =   100
         Top             =   180
         Width           =   7155
         _ExtentX        =   12621
         _ExtentY        =   10821
         _Version        =   393216
         Style           =   1
         TabHeight       =   520
         TabCaption(0)   =   "Result Entry (Global Settings)"
         TabPicture(0)   =   "frmFormSettings.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label20"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblReleaseTip"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Frame2"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Frame3"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "chkAddField(0)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "chkAddField(1)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "chkAddField(2)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "chkAddField(3)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "chkAddField(4)"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "txtField(0)"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "txtField(2)"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "txtField(3)"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtField(4)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "cboFieldType(0)"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "cboFieldType(1)"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "cboFieldType(2)"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "cboFieldType(3)"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "cboFieldType(4)"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "txtField(1)"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "cboSelection(0)"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "cboSelection(1)"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "cboSelection(2)"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "cboSelection(3)"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "cboSelection(4)"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "chkSaveValue(0)"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "chkSaveValue(1)"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "chkSaveValue(2)"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "chkSaveValue(3)"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "chkSaveValue(4)"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "cboAutoRelease"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "chkWarning"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "chkEnablePrint"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "chkPrintInitial"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).ControlCount=   33
         TabCaption(1)   =   "Result Entry (Part 1)"
         TabPicture(1)   =   "frmFormSettings.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame4"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Result Entry (Part 2)"
         TabPicture(2)   =   "frmFormSettings.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame6"
         Tab(2).Control(1)=   "Frame5"
         Tab(2).Control(2)=   "Frame1"
         Tab(2).ControlCount=   3
         Begin VB.CheckBox chkPrintInitial 
            Appearance      =   0  'Flat
            Caption         =   "Auto Print Initial Report"
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   1470
            TabIndex        =   134
            Top             =   5730
            Width           =   2805
         End
         Begin VB.CheckBox chkEnablePrint 
            Appearance      =   0  'Flat
            Caption         =   "Enable Print for Initial Approval"
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   1470
            TabIndex        =   133
            Top             =   5430
            Width           =   2805
         End
         Begin VB.CheckBox chkWarning 
            Appearance      =   0  'Flat
            Caption         =   "Prompt warning."
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   1470
            TabIndex        =   132
            Top             =   5130
            Width           =   2145
         End
         Begin VB.ComboBox cboAutoRelease 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1440
            Style           =   2  'Dropdown List
            TabIndex        =   130
            Top             =   4560
            Width           =   2175
         End
         Begin VB.CheckBox chkSaveValue 
            Appearance      =   0  'Flat
            Caption         =   "Save Value"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   210
            Index           =   4
            Left            =   3660
            TabIndex        =   23
            Top             =   3840
            Width           =   1185
         End
         Begin VB.CheckBox chkSaveValue 
            Appearance      =   0  'Flat
            Caption         =   "Save Value"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   210
            Index           =   3
            Left            =   3660
            TabIndex        =   18
            Top             =   3120
            Width           =   1185
         End
         Begin VB.CheckBox chkSaveValue 
            Appearance      =   0  'Flat
            Caption         =   "Save Value"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   210
            Index           =   2
            Left            =   3660
            TabIndex        =   13
            Top             =   2400
            Width           =   1185
         End
         Begin VB.CheckBox chkSaveValue 
            Appearance      =   0  'Flat
            Caption         =   "Save Value"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   210
            Index           =   1
            Left            =   3660
            TabIndex        =   8
            Top             =   1680
            Width           =   1185
         End
         Begin VB.CheckBox chkSaveValue 
            Appearance      =   0  'Flat
            Caption         =   "Save Value"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   210
            Index           =   0
            Left            =   3660
            TabIndex        =   3
            Top             =   960
            Width           =   1185
         End
         Begin VB.ComboBox cboSelection 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   3780
            Width           =   2175
         End
         Begin VB.ComboBox cboSelection 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   3060
            Width           =   2175
         End
         Begin VB.ComboBox cboSelection 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   2340
            Width           =   2175
         End
         Begin VB.ComboBox cboSelection 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   1620
            Width           =   2175
         End
         Begin VB.ComboBox cboSelection 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   900
            Width           =   2175
         End
         Begin VB.TextBox txtField 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   1
            Left            =   1800
            TabIndex        =   6
            Top             =   1260
            Width           =   3015
         End
         Begin VB.ComboBox cboFieldType 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   3420
            Width           =   2175
         End
         Begin VB.ComboBox cboFieldType 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   2700
            Width           =   2175
         End
         Begin VB.ComboBox cboFieldType 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   1980
            Width           =   2175
         End
         Begin VB.ComboBox cboFieldType 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1260
            Width           =   2175
         End
         Begin VB.ComboBox cboFieldType 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   540
            Width           =   2175
         End
         Begin VB.TextBox txtField 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   4
            Left            =   1800
            TabIndex        =   21
            Top             =   3420
            Width           =   3015
         End
         Begin VB.TextBox txtField 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   3
            Left            =   1800
            TabIndex        =   16
            Top             =   2700
            Width           =   3015
         End
         Begin VB.TextBox txtField 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   2
            Left            =   1800
            TabIndex        =   11
            Top             =   1980
            Width           =   3015
         End
         Begin VB.TextBox txtField 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   0
            Left            =   1800
            TabIndex        =   1
            Top             =   540
            Width           =   3015
         End
         Begin VB.CheckBox chkAddField 
            Appearance      =   0  'Flat
            Caption         =   "Additional Field 5"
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
            Height          =   210
            Index           =   4
            Left            =   120
            TabIndex        =   20
            Top             =   3480
            Width           =   2025
         End
         Begin VB.CheckBox chkAddField 
            Appearance      =   0  'Flat
            Caption         =   "Additional Field 4"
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
            Height          =   210
            Index           =   3
            Left            =   120
            TabIndex        =   15
            Top             =   2730
            Width           =   2025
         End
         Begin VB.CheckBox chkAddField 
            Appearance      =   0  'Flat
            Caption         =   "Additional Field 3"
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
            Height          =   210
            Index           =   2
            Left            =   120
            TabIndex        =   10
            Top             =   2040
            Width           =   2025
         End
         Begin VB.CheckBox chkAddField 
            Appearance      =   0  'Flat
            Caption         =   "Additional Field 2"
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
            Height          =   210
            Index           =   1
            Left            =   120
            TabIndex        =   5
            Top             =   1320
            Width           =   2025
         End
         Begin VB.CheckBox chkAddField 
            Appearance      =   0  'Flat
            Caption         =   "Additional Field 1"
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
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   0
            Top             =   600
            Width           =   2025
         End
         Begin VB.Frame Frame6 
            Appearance      =   0  'Flat
            Caption         =   "Initial Field Position"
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
            Height          =   3225
            Left            =   -71370
            TabIndex        =   124
            Top             =   2880
            Width           =   3405
            Begin VB.ComboBox cboFpos 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   240
               Style           =   2  'Dropdown List
               TabIndex        =   96
               Top             =   450
               Width           =   3015
            End
         End
         Begin VB.Frame Frame5 
            Appearance      =   0  'Flat
            Caption         =   "Mandatory Fields"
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
            Height          =   3225
            Left            =   -74910
            TabIndex        =   123
            Top             =   2880
            Width           =   3405
            Begin VB.CheckBox chkMan06 
               Appearance      =   0  'Flat
               Caption         =   "Specimen"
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
               Height          =   210
               Left            =   270
               TabIndex        =   94
               Top             =   1890
               Width           =   2175
            End
            Begin VB.CheckBox chkMan05 
               Appearance      =   0  'Flat
               Caption         =   "Civil Status"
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
               Height          =   210
               Left            =   270
               TabIndex        =   93
               Top             =   1560
               Width           =   2175
            End
            Begin VB.CheckBox chkMan07 
               Appearance      =   0  'Flat
               Caption         =   "Routine/Stat"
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
               Height          =   210
               Left            =   270
               TabIndex        =   95
               Top             =   2220
               Width           =   2175
            End
            Begin VB.CheckBox chkMan01 
               Appearance      =   0  'Flat
               Caption         =   "Patient ID"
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
               Height          =   210
               Left            =   270
               TabIndex        =   89
               Top             =   360
               Width           =   2025
            End
            Begin VB.CheckBox chkMan02 
               Appearance      =   0  'Flat
               Caption         =   "Specimen ID"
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
               Height          =   210
               Left            =   270
               TabIndex        =   90
               Top             =   660
               Width           =   2025
            End
            Begin VB.CheckBox chkMan03 
               Appearance      =   0  'Flat
               Caption         =   "Ward"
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
               Height          =   210
               Left            =   270
               TabIndex        =   91
               Top             =   960
               Width           =   2025
            End
            Begin VB.CheckBox chkMan04 
               Appearance      =   0  'Flat
               Caption         =   "Room"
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
               Height          =   210
               Left            =   270
               TabIndex        =   92
               Top             =   1260
               Width           =   2025
            End
         End
         Begin VB.Frame Frame1 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2505
            Left            =   -74910
            TabIndex        =   120
            Top             =   360
            Width           =   6975
            Begin VB.ComboBox Combo7 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   330
               Left            =   1590
               Style           =   2  'Dropdown List
               TabIndex        =   88
               Top             =   1980
               Width           =   2505
            End
            Begin VB.CheckBox chkRoutineStat 
               Appearance      =   0  'Flat
               Caption         =   "Routine/Stat"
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
               Height          =   210
               Left            =   240
               TabIndex        =   87
               Top             =   2010
               Width           =   1485
            End
            Begin VB.ComboBox Combo6 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   330
               Left            =   1590
               Style           =   2  'Dropdown List
               TabIndex        =   86
               Top             =   1620
               Width           =   2505
            End
            Begin VB.ComboBox Combo5 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   330
               Left            =   1590
               Style           =   2  'Dropdown List
               TabIndex        =   84
               Top             =   1260
               Width           =   2505
            End
            Begin VB.ComboBox Combo4 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   330
               Left            =   1590
               Style           =   2  'Dropdown List
               TabIndex        =   82
               Top             =   900
               Width           =   2505
            End
            Begin VB.ComboBox Combo3 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   330
               Left            =   1590
               Style           =   2  'Dropdown List
               TabIndex        =   80
               Top             =   540
               Width           =   2505
            End
            Begin VB.ComboBox Combo2 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   330
               Left            =   1590
               Style           =   2  'Dropdown List
               TabIndex        =   78
               Top             =   180
               Width           =   2505
            End
            Begin VB.CheckBox chkWard 
               Appearance      =   0  'Flat
               Caption         =   "Ward"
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
               Height          =   210
               Left            =   240
               TabIndex        =   77
               Top             =   210
               Width           =   1455
            End
            Begin VB.CheckBox chkRoom 
               Appearance      =   0  'Flat
               Caption         =   "Room"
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
               Height          =   210
               Left            =   240
               TabIndex        =   79
               Top             =   570
               Width           =   1455
            End
            Begin VB.CheckBox chkRemarks 
               Appearance      =   0  'Flat
               Caption         =   "Remarks"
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
               Height          =   210
               Left            =   240
               TabIndex        =   85
               Top             =   1650
               Width           =   1485
            End
            Begin VB.CheckBox chkSpecimen 
               Appearance      =   0  'Flat
               Caption         =   "Specimen"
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
               Height          =   210
               Left            =   240
               TabIndex        =   83
               Top             =   1290
               Width           =   1485
            End
            Begin VB.CheckBox chkCS 
               Appearance      =   0  'Flat
               Caption         =   "Civil Status"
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
               Height          =   210
               Left            =   240
               TabIndex        =   81
               Top             =   930
               Width           =   1485
            End
         End
         Begin VB.Frame Frame4 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   5445
            Left            =   -74850
            TabIndex        =   114
            Top             =   510
            Width           =   6795
            Begin VB.CheckBox Check32 
               Appearance      =   0  'Flat
               Caption         =   "Autoprint Verified Results"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   210
               TabIndex        =   128
               Top             =   4680
               Width           =   2415
            End
            Begin VB.TextBox txtSVheight 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1740
               MaxLength       =   5
               TabIndex        =   126
               Top             =   4290
               Width           =   585
            End
            Begin VB.CheckBox chkHighlight 
               Appearance      =   0  'Flat
               Caption         =   "Highlight Rows (Result Editing)"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   125
               Top             =   3180
               Visible         =   0   'False
               Width           =   3315
            End
            Begin VB.CheckBox Check31 
               Appearance      =   0  'Flat
               Caption         =   "Save Last Used MT/RT"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   2070
               TabIndex        =   71
               Top             =   1980
               Width           =   2295
            End
            Begin VB.CheckBox Check30 
               Appearance      =   0  'Flat
               Caption         =   "Use <NewPatientName> field in Result Entry "
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   74
               Top             =   2910
               Width           =   3705
            End
            Begin VB.CheckBox Check29 
               Appearance      =   0  'Flat
               Caption         =   "Search OBI"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   73
               Top             =   2610
               Width           =   1635
            End
            Begin VB.CheckBox Check27 
               Appearance      =   0  'Flat
               Caption         =   "Swap Values of Patient ID and SpecimenID (New && Unedited Only)"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   72
               Top             =   2310
               Width           =   5235
            End
            Begin VB.CheckBox Check25 
               Appearance      =   0  'Flat
               Caption         =   "Auto Resize Form"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   70
               Top             =   2010
               Width           =   1635
            End
            Begin VB.CheckBox Check24 
               Appearance      =   0  'Flat
               Caption         =   "Update Search Result Automatically"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   69
               Top             =   1710
               Width           =   2985
            End
            Begin VB.CheckBox Check23 
               Appearance      =   0  'Flat
               Caption         =   "Auto Detect Sex for Normal Values Classification"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   68
               Top             =   1410
               Width           =   4185
            End
            Begin VB.CheckBox Check22 
               Appearance      =   0  'Flat
               Caption         =   "Show Print Copies"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   66
               Top             =   780
               Width           =   1755
            End
            Begin VB.CheckBox Check21 
               Appearance      =   0  'Flat
               Caption         =   "Reverse SI  && Conventional Tag "
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   4890
               TabIndex        =   67
               Top             =   1320
               Visible         =   0   'False
               Width           =   2925
            End
            Begin VB.CheckBox Check20 
               Appearance      =   0  'Flat
               Caption         =   "Check ID from Patient Name"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   2070
               TabIndex        =   65
               Top             =   1140
               Width           =   2475
            End
            Begin VB.CheckBox Check19 
               Appearance      =   0  'Flat
               Caption         =   "Compute Age"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   64
               Top             =   480
               Width           =   1755
            End
            Begin VB.CheckBox Check17 
               Appearance      =   0  'Flat
               Caption         =   "Enable Patient ID Search"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   2070
               TabIndex        =   63
               Top             =   840
               Width           =   2475
            End
            Begin VB.CheckBox Check16 
               Appearance      =   0  'Flat
               Caption         =   "Save Blank Results (Global)"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   180
               TabIndex        =   62
               Top             =   180
               Width           =   2775
            End
            Begin VB.CheckBox Check15 
               Appearance      =   0  'Flat
               Caption         =   "Bypass Diff. Count Validation"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   2070
               TabIndex        =   61
               Top             =   540
               Width           =   2565
            End
            Begin VB.TextBox txtPIDSuffix 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1740
               MaxLength       =   5
               TabIndex        =   76
               Top             =   3900
               Width           =   585
            End
            Begin VB.TextBox txtSIDSuffix 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1740
               MaxLength       =   5
               TabIndex        =   75
               Top             =   3510
               Width           =   585
            End
            Begin VB.CheckBox chkShowSI 
               Appearance      =   0  'Flat
               Caption         =   "Show SI Results"
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   4920
               TabIndex        =   60
               Top             =   1710
               Visible         =   0   'False
               Width           =   1665
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "String Value Height:"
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
               Left            =   90
               TabIndex        =   127
               Top             =   4320
               Width           =   1620
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Patient ID Suffix:"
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
               Left            =   390
               TabIndex        =   116
               Top             =   3930
               Width           =   1320
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Specimen ID Suffix:"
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
               Left            =   150
               TabIndex        =   115
               Top             =   3540
               Width           =   1575
            End
         End
         Begin VB.Frame Frame3 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   225
            Left            =   2730
            TabIndex        =   102
            Top             =   270
            Visible         =   0   'False
            Width           =   4335
            Begin VB.TextBox Text16 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   55
               Top             =   3780
               Width           =   3015
            End
            Begin VB.TextBox Text15 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   59
               Top             =   5100
               Width           =   3015
            End
            Begin VB.TextBox Text12 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   56
               Top             =   4110
               Width           =   3015
            End
            Begin VB.TextBox Text13 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   57
               Top             =   4440
               Width           =   3015
            End
            Begin VB.TextBox Text14 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   58
               Top             =   4770
               Width           =   3015
            End
            Begin VB.TextBox Text11 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   54
               Top             =   3450
               Width           =   3015
            End
            Begin VB.TextBox Text10 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   53
               Top             =   3120
               Width           =   3015
            End
            Begin VB.TextBox Text9 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   52
               Top             =   2790
               Width           =   3015
            End
            Begin VB.TextBox Text8 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   51
               Top             =   2460
               Width           =   3015
            End
            Begin VB.TextBox Text7 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   50
               Top             =   2130
               Width           =   3015
            End
            Begin VB.TextBox Text6 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   49
               Top             =   1800
               Width           =   3015
            End
            Begin VB.TextBox Text5 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   48
               Top             =   1470
               Width           =   3015
            End
            Begin VB.TextBox Text4 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   47
               Top             =   1140
               Width           =   3015
            End
            Begin VB.TextBox Text3 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   46
               Top             =   810
               Width           =   3015
            End
            Begin VB.TextBox Text2 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   45
               Top             =   480
               Width           =   3015
            End
            Begin VB.TextBox Text1 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1230
               TabIndex        =   44
               Top             =   150
               Width           =   3015
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Remarks 2"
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
               Left            =   300
               TabIndex        =   122
               Top             =   3810
               Width           =   885
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Routine/Stat"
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
               Left            =   195
               TabIndex        =   121
               Top             =   5100
               Width           =   990
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Birth Date"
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
               Left            =   375
               TabIndex        =   119
               Top             =   4170
               Width           =   795
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Civil Status"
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
               Left            =   255
               TabIndex        =   118
               Top             =   4500
               Width           =   915
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Specimen"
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
               Left            =   345
               TabIndex        =   117
               Top             =   4800
               Width           =   825
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Remarks"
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
               Left            =   420
               TabIndex        =   113
               Top             =   3480
               Width           =   750
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Med. Tech."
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
               Left            =   270
               TabIndex        =   112
               Top             =   3180
               Width           =   900
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Physician"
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
               Left            =   390
               TabIndex        =   111
               Top             =   2850
               Width           =   780
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Request Date"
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
               Left            =   45
               TabIndex        =   110
               Top             =   2490
               Width           =   1095
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Result Date"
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
               Left            =   210
               TabIndex        =   109
               Top             =   2160
               Width           =   930
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Room"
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
               Left            =   660
               TabIndex        =   108
               Top             =   1830
               Width           =   480
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Ward"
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
               Left            =   705
               TabIndex        =   107
               Top             =   1530
               Width           =   420
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Sex"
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
               Left            =   840
               TabIndex        =   106
               Top             =   1140
               Width           =   300
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Age"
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
               Left            =   810
               TabIndex        =   105
               Top             =   840
               Width           =   330
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Specimen ID"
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
               Left            =   120
               TabIndex        =   104
               Top             =   540
               Width           =   1020
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Patient ID"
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
               Left            =   360
               TabIndex        =   103
               Top             =   210
               Width           =   765
            End
         End
         Begin VB.Frame Frame2 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   165
            Left            =   60
            TabIndex        =   101
            Top             =   270
            Visible         =   0   'False
            Width           =   2655
            Begin VB.CheckBox Check28 
               Appearance      =   0  'Flat
               Caption         =   "Enable Remarks 2"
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
               Height          =   210
               Left            =   90
               TabIndex        =   38
               Top             =   3810
               Width           =   2175
            End
            Begin VB.CheckBox Check26 
               Appearance      =   0  'Flat
               Caption         =   "Enable Routine/Stat"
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
               Height          =   210
               Left            =   90
               TabIndex        =   43
               Top             =   5460
               Width           =   2175
            End
            Begin VB.CheckBox Check18 
               Appearance      =   0  'Flat
               Caption         =   "Enable Middle Name"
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
               Height          =   210
               Left            =   90
               TabIndex        =   42
               Top             =   5130
               Width           =   2175
            End
            Begin VB.CheckBox Check12 
               Appearance      =   0  'Flat
               Caption         =   "Enable BirthDate"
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
               Height          =   210
               Left            =   90
               TabIndex        =   39
               Top             =   4170
               Width           =   2175
            End
            Begin VB.CheckBox Check13 
               Appearance      =   0  'Flat
               Caption         =   "Enable Civil Status"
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
               Height          =   210
               Left            =   90
               TabIndex        =   40
               Top             =   4500
               Width           =   2175
            End
            Begin VB.CheckBox Check14 
               Appearance      =   0  'Flat
               Caption         =   "Enable Specimen"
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
               Height          =   210
               Left            =   90
               TabIndex        =   41
               Top             =   4830
               Width           =   2175
            End
            Begin VB.CheckBox Check11 
               Appearance      =   0  'Flat
               Caption         =   "Enable Remarks"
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
               Height          =   210
               Left            =   90
               TabIndex        =   37
               Top             =   3480
               Width           =   2175
            End
            Begin VB.CheckBox Check10 
               Appearance      =   0  'Flat
               Caption         =   "Enable Med. Tech."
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
               Height          =   210
               Left            =   90
               TabIndex        =   36
               Top             =   3150
               Width           =   2175
            End
            Begin VB.CheckBox Check9 
               Appearance      =   0  'Flat
               Caption         =   "Enable Physician"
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
               Height          =   210
               Left            =   90
               TabIndex        =   35
               Top             =   2820
               Width           =   2175
            End
            Begin VB.CheckBox Check8 
               Appearance      =   0  'Flat
               Caption         =   "Enable Request Date"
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
               Height          =   210
               Left            =   90
               TabIndex        =   34
               Top             =   2490
               Width           =   2175
            End
            Begin VB.CheckBox Check7 
               Appearance      =   0  'Flat
               Caption         =   "Enable Result Date"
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
               Height          =   210
               Left            =   90
               TabIndex        =   33
               Top             =   2160
               Width           =   2175
            End
            Begin VB.CheckBox Check6 
               Appearance      =   0  'Flat
               Caption         =   "Enable Room"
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
               Height          =   210
               Left            =   90
               TabIndex        =   32
               Top             =   1830
               Width           =   2025
            End
            Begin VB.CheckBox Check5 
               Appearance      =   0  'Flat
               Caption         =   "Enable Ward"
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
               Height          =   210
               Left            =   90
               TabIndex        =   31
               Top             =   1530
               Width           =   2025
            End
            Begin VB.CheckBox Check4 
               Appearance      =   0  'Flat
               Caption         =   "Enable Sex"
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
               Height          =   210
               Left            =   90
               TabIndex        =   30
               Top             =   1200
               Width           =   2025
            End
            Begin VB.CheckBox Check3 
               Appearance      =   0  'Flat
               Caption         =   "Enable Age"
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
               Height          =   210
               Left            =   90
               TabIndex        =   29
               Top             =   870
               Width           =   2025
            End
            Begin VB.CheckBox Check2 
               Appearance      =   0  'Flat
               Caption         =   "Enable Specimen ID"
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
               Height          =   210
               Left            =   90
               TabIndex        =   28
               Top             =   540
               Width           =   2025
            End
            Begin VB.CheckBox Check1 
               Appearance      =   0  'Flat
               Caption         =   "Enable Patient ID"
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
               Height          =   210
               Left            =   90
               TabIndex        =   27
               Top             =   240
               Width           =   2025
            End
         End
         Begin VB.Label lblReleaseTip 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Auto Release all Sample."
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   1470
            TabIndex        =   131
            Top             =   4920
            Width           =   1785
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Auto Release:"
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
            Left            =   210
            TabIndex        =   129
            Top             =   4620
            Width           =   1140
         End
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   435
         Left            =   5790
         TabIndex        =   26
         Top             =   6480
         Width           =   1545
      End
   End
End
Attribute VB_Name = "frmFormSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstSettings As ADODB.Recordset

Private Sub cboAutoRelease_Click()
    Select Case cboAutoRelease.text
        Case "ALL"
            lblReleaseTip.Caption = "Verification is not required on all results."
        Case "NONE"
            lblReleaseTip.Caption = "All Result must be verified before releasing."
        Case "NORMAL"
            lblReleaseTip.Caption = "Critical or Abnormal Results must be verified."
        Case "NONCRITICAL"
            lblReleaseTip.Caption = "Results with Critical Values must be verified."
    End Select
End Sub

Private Sub cboFieldType_Click(Index As Integer)
    FillcboSelection2 Index, cboFieldType(Index).text
End Sub

Private Sub chkAddField_Click(Index As Integer)
    txtField(Index).enabled = chkAddField(Index).Value
    cboFieldType(Index).enabled = chkAddField(Index).Value
    chkSaveValue(Index).enabled = chkAddField(Index).Value
End Sub

Private Sub chkCS_Click()
    Combo4.enabled = chkCS.Value
End Sub

Private Sub chkEnablePrint_Click()
If chkEnablePrint.Value = 1 Then
    chkPrintInitial.enabled = True
Else
    chkPrintInitial.enabled = False
End If
End Sub

Private Sub chkRemarks_Click()
    Combo6.enabled = chkRemarks.Value
End Sub

Private Sub chkRoom_Click()
    Combo3.enabled = chkRoom.Value
End Sub

Private Sub chkRoutineStat_Click()
    Combo7.enabled = chkRoutineStat.Value
End Sub

Private Sub chkSpecimen_Click()
    Combo5.enabled = chkSpecimen.Value
End Sub

Private Sub chkWard_Click()
    Combo2.enabled = chkWard.Value
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
Dim ctr As Integer
    SaveSetting "HostForms2_SA", "Settings", "PatientID", Trim(Str(Check1.Value))
    SaveSetting "HostForms2_SA", "Settings", "MedTech", Trim(Str(Check10.Value))
    SaveSetting "HostForms2_SA", "Settings", "Remarks", Trim(Str(Check11.Value))
    SaveSetting "HostForms2_SA", "Settings", "Remarks2", Trim(Str(Check28.Value))
    SaveSetting "HostForms2_SA", "Settings", "AccNum", Trim(Str(Check2.Value))
    SaveSetting "HostForms2_SA", "Settings", "Age", Trim(Str(Check3.Value))
    SaveSetting "HostForms2_SA", "Settings", "Sex", Trim(Str(Check4.Value))
    SaveSetting "HostForms2_SA", "Settings", "Ward", Trim(Str(Check5.Value))
    SaveSetting "HostForms2_SA", "Settings", "Room", Trim(Str(Check6.Value))
    SaveSetting "HostForms2_SA", "Settings", "ResultDate", Trim(Str(Check7.Value))
    SaveSetting "HostForms2_SA", "Settings", "RequestDate", Trim(Str(Check8.Value))
    SaveSetting "HostForms2_SA", "Settings", "Physician", Trim(Str(Check9.Value))
    SaveSetting "HostForms2_SA", "Settings", "BirthDate", Trim(Str(Check12.Value))
    SaveSetting "HostForms2_SA", "Settings", "CivilStatus", Trim(Str(Check13.Value))
    SaveSetting "HostForms2_SA", "Settings", "Specimen", Trim(Str(Check14.Value))
    SaveSetting "HostForms2_SA", "Settings", "ByPassDiff", Trim(Str(Check15.Value))
    
    'SaveSetting "HostForms2_SA", "Settings", "SaveBlankResult", Trim(Str(Check16.Value))
    UpdateSettings "ALL", "RESFRM", "SaveBlankResult", Trim(Str(Check16.Value))
    
    SaveSetting "HostForms2_SA", "Settings", "SearchID", Trim(Str(Check17.Value))
    SaveSetting "HostForms2_SA", "Settings", "MiddleName", Trim(Str(Check18.Value))
    SaveSetting "HostForms2_SA", "Settings", "ComputeAge", Trim(Str(Check19.Value))
    SaveSetting "HostForms2_SA", "Settings", "CheckID", Trim(Str(Check20.Value))
'    SaveSetting "HostForms2_SA", "Settings", "ReverseSI", Trim(Str(Check21.Value))
    SaveSetting "HostForms2_SA", "Settings", "ShowPrintCopy", Trim(Str(Check22.Value))
    SaveSetting "HostForms2_SA", "Settings", "DetectNV", Trim(Str(Check23.Value))
    SaveSetting "HostForms2_SA", "Settings", "UpdateSearchResult", Trim(Str(Check24.Value))
    SaveSetting "HostForms2_SA", "Settings", "AutoResize", Trim(Str(Check25.Value))
    SaveSetting "HostForms2_SA", "Settings", "RoutineStat", Trim(Str(Check26.Value))
    SaveSetting "HostForms2_SA", "Settings", "SwapID", Trim(Str(Check27.Value))
    SaveSetting "HostForms2_SA", "Settings", "Search OBI", Trim(Str(Check29.Value))
    SaveSetting "HostForms2_SA", "Settings", "UseNewName", Trim(Str(Check30.Value))
    SaveSetting "HostForms2_SA", "Settings", "SaveDefaultMT", Trim(Str(Check31.Value))
    SaveSetting "HostForms2_SA", "Settings", "HighLightRow", Trim(Str(chkHighlight.Value))
    SaveSetting "HostForms2_SA", "LabelSettings", "PatientID", Text1.text
    SaveSetting "HostForms2_SA", "LabelSettings", "SpecimenID", Text2.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Age", Text3.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Sex", Text4.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Ward", Text5.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Room", Text6.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Resultdate", Text7.text
    SaveSetting "HostForms2_SA", "LabelSettings", "RequestDate", Text8.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Physician", Text9.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Medtech", Text10.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Remarks", Text11.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Remarks2", Text16.text
    SaveSetting "HostForms2_SA", "LabelSettings", "BirthDate", Text12.text
    SaveSetting "HostForms2_SA", "LabelSettings", "CivilStatus", Text13.text
    SaveSetting "HostForms2_SA", "LabelSettings", "Specimen", Text14.text
    SaveSetting "HostForms2_SA", "LabelSettings", "RoutineStat", Text15.text
    
    SaveSetting "HostForms2_SA", "Settings", "ShowSI", Trim(Str(chkShowSI.Value))
    SaveSetting "HostForms2_SA", "Settings", "SIDSuffix", txtSIDSuffix.text
    SaveSetting "HostForms2_SA", "Settings", "PIDSuffix", txtPIDSuffix.text

    SaveSetting "HostForms2_SA", "SelList", "Ward", Combo2.text
    SaveSetting "HostForms2_SA", "SelList", "Room", Combo3.text
    SaveSetting "HostForms2_SA", "SelList", "Civil Status", Combo4.text
    SaveSetting "HostForms2_SA", "SelList", "Specimen", Combo5.text
    SaveSetting "HostForms2_SA", "SelList", "Remarks", Combo6.text
    SaveSetting "HostForms2_SA", "SelList", "RoutineStat", Combo7.text

    SaveSetting "HostForms2_SA", "SelList", "cWard", chkWard.Value
    SaveSetting "HostForms2_SA", "SelList", "cRoom", chkRoom.Value
    SaveSetting "HostForms2_SA", "SelList", "cCivil Status", chkCS.Value
    SaveSetting "HostForms2_SA", "SelList", "cSpecimen", chkSpecimen.Value
    SaveSetting "HostForms2_SA", "SelList", "cRemarks", chkRemarks.Value
    SaveSetting "HostForms2_SA", "SelList", "cRoutineStat", chkRoutineStat.Value
    
    SaveSetting "HostForms2_SA", "Settings", "ManFld01", Trim(Str(chkMan01.Value))
    SaveSetting "HostForms2_SA", "Settings", "ManFld02", Trim(Str(chkMan02.Value))
    SaveSetting "HostForms2_SA", "Settings", "ManFld03", Trim(Str(chkMan03.Value))
    SaveSetting "HostForms2_SA", "Settings", "ManFld04", Trim(Str(chkMan04.Value))
    SaveSetting "HostForms2_SA", "Settings", "ManFld05", Trim(Str(chkMan05.Value))
    SaveSetting "HostForms2_SA", "Settings", "ManFld06", Trim(Str(chkMan06.Value))
    SaveSetting "HostForms2_SA", "Settings", "ManFld07", Trim(Str(chkMan07.Value))

    SaveSetting "HostForms2_SA", "Settings", "DefaultFieldPos", cboFpos.text
    SaveSetting "HostForms2_SA", "ResultEntry", "SVHEIGHT", txtSVheight.text
    SaveSetting "HostForms2_SA", "ResultEntry", "AutoPrintApprove", Check32.Value
    
    For ctr = 0 To 4
        UpdateSettings "ALL", "RESFRM", "EN_ADDFIELD" & ctr + 1, Trim(CStr(chkAddField(ctr).Value))
        UpdateSettings "ALL", "RESFRM", "TX_ADDFIELD" & ctr + 1, txtField(ctr).text
        UpdateSettings "ALL", "RESFRM", "SET_ADDFIELD" & ctr + 1, cboFieldType(ctr).text & "|" & cboSelection(ctr).text & "|" & chkSaveValue(ctr).Value
    Next ctr
    UpdateSettings "ALL", "RESFRM", "AUTORELEASE", Trim(cboAutoRelease.text)
    UpdateSettings "ALL", "RESFRM", "AUTORELEASEWARNING", chkWarning.Value
    UpdateSettings "ALL", "RESFRM", "ENABLEPRINTINITIAL", chkEnablePrint.Value
    UpdateSettings "ALL", "RESFRM", "PRINTINITIAL", chkPrintInitial.Value
    MsgBox "Settings Saved.", vbOKOnly + vbInformation, "Form Settings"
End Sub

Private Sub Form_Load()
Dim ctr As Integer
Dim arrSettings() As String
setFormColors Me
    On Error Resume Next
    FillCboFieldType
    cboAutoRelease.Clear
    cboAutoRelease.AddItem "ALL"
    cboAutoRelease.AddItem "NONE"
    cboAutoRelease.AddItem "NORMAL"
    cboAutoRelease.AddItem "NONCRITICAL"
    cboAutoRelease.ListIndex = 0
    Set rstSettings = myConnection.Execute("sp_LoadCatSetting '" & "ALL" & "','RESFRM'")
    Check1.Value = Val(GetSetting("HostForms2_SA", "Settings", "PatientID", "1"))
    Check2.Value = Val(GetSetting("HostForms2_SA", "Settings", "AccNum", "1"))
    Check3.Value = Val(GetSetting("HostForms2_SA", "Settings", "Age", "1"))
    Check4.Value = Val(GetSetting("HostForms2_SA", "Settings", "Sex", "1"))
    Check5.Value = Val(GetSetting("HostForms2_SA", "Settings", "Ward", "1"))
    Check6.Value = Val(GetSetting("HostForms2_SA", "Settings", "Room", "1"))
    Check7.Value = Val(GetSetting("HostForms2_SA", "Settings", "ResultDate", "1"))
    Check8.Value = Val(GetSetting("HostForms2_SA", "Settings", "RequestDate", "1"))
    Check9.Value = Val(GetSetting("HostForms2_SA", "Settings", "Physician", "1"))
    Check10.Value = Val(GetSetting("HostForms2_SA", "Settings", "MedTech", "1"))
    Check11.Value = Val(GetSetting("HostForms2_SA", "Settings", "Remarks", "1"))
    Check28.Value = Val(GetSetting("HostForms2_SA", "Settings", "Remarks2", "0"))
    Check12.Value = Val(GetSetting("HostForms2_SA", "Settings", "BirthDate", "1"))
    Check13.Value = Val(GetSetting("HostForms2_SA", "Settings", "CivilStatus", "1"))
    Check14.Value = Val(GetSetting("HostForms2_SA", "Settings", "Specimen", "1"))
    Check15.Value = Val(GetSetting("HostForms2_SA", "Settings", "ByPassDiff", "0"))
    
'    Check16.Value = Val(GetSetting("HostForms2_SA", "Settings", "SaveBlankResult", "1"))
    Check16.Value = Val(FindSettings("ALL", "RESFRM", "SaveBlankResult", "0"))
    
    Check17.Value = Val(GetSetting("HostForms2_SA", "Settings", "SearchID", "0"))
    Check18.Value = Val(GetSetting("HostForms2_SA", "Settings", "MiddleName", "1"))
    Check19.Value = Val(GetSetting("HostForms2_SA", "Settings", "ComputeAge", "1"))
    Check20.Value = Val(GetSetting("HostForms2_SA", "Settings", "CheckID", "0"))
'    Check21.Value = Val(GetSetting("HostForms2_SA", "Settings", "ReverseSI", "0"))
    Check22.Value = Val(GetSetting("HostForms2_SA", "Settings", "ShowPrintCopy", "0"))
    Check23.Value = Val(GetSetting("HostForms2_SA", "Settings", "DetectNV", "0"))
    Check24.Value = Val(GetSetting("HostForms2_SA", "Settings", "UpdateSearchResult", "0"))
    Check25.Value = Val(GetSetting("HostForms2_SA", "Settings", "AutoResize", "0"))
    Check26.Value = Val(GetSetting("HostForms2_SA", "Settings", "RoutineStat", "1"))
    Check27.Value = Val(GetSetting("HostForms2_SA", "Settings", "SwapID", "0"))
    Check29.Value = Val(GetSetting("HostForms2_SA", "Settings", "Search OBI", "0"))
    Check30.Value = Val(GetSetting("HostForms2_SA", "Settings", "UseNewName", "0"))
    Check31.Value = Val(GetSetting("HostForms2_SA", "Settings", "SaveDefaultMT", "0"))
    Check32.Value = Val(GetSetting("HostForms2_SA", "ResultEntry", "AutoPrintApprove", "1"))
    chkHighlight.Value = Val(GetSetting("HostForms2_SA", "Settings", "HighLightRow", "0"))
    
    chkShowSI.Value = Val(GetSetting("HostForms2_SA", "Settings", "ShowSI", "0"))
    Text1.text = GetSetting("HostForms2_SA", "LabelSettings", "PatientID", "Patient ID")
    Text2.text = GetSetting("HostForms2_SA", "LabelSettings", "SpecimenID", "Specimen ID")
    Text3.text = GetSetting("HostForms2_SA", "LabelSettings", "Age", "Age")
    Text4.text = GetSetting("HostForms2_SA", "LabelSettings", "Sex", "Sex")
    Text5.text = GetSetting("HostForms2_SA", "LabelSettings", "Ward", "Ward")
    Text6.text = GetSetting("HostForms2_SA", "LabelSettings", "Room", "Room")
    Text7.text = GetSetting("HostForms2_SA", "LabelSettings", "Resultdate", "Result Date")
    Text8.text = GetSetting("HostForms2_SA", "LabelSettings", "RequestDate", "Request Date")
    Text9.text = GetSetting("HostForms2_SA", "LabelSettings", "Physician", "Physician")
    Text10.text = GetSetting("HostForms2_SA", "LabelSettings", "Medtech", "Med. Tech.")
    Text11.text = GetSetting("HostForms2_SA", "LabelSettings", "Remarks", "Remarks")
    Text16.text = GetSetting("HostForms2_SA", "LabelSettings", "Remarks2", "Remarks2")
    Text12.text = GetSetting("HostForms2_SA", "LabelSettings", "BirthDate", "Birth Date")
    Text13.text = GetSetting("HostForms2_SA", "LabelSettings", "CivilStatus", "Civil Status")
    Text14.text = GetSetting("HostForms2_SA", "LabelSettings", "Specimen", "Specimen")
    Text15.text = GetSetting("HostForms2_SA", "LabelSettings", "RoutineStat", "Routine/Stat")
    
    txtSIDSuffix.text = GetSetting("HostForms2_SA", "Settings", "SIDSuffix", "")
    txtPIDSuffix.text = GetSetting("HostForms2_SA", "Settings", "PIDSuffix", "")

    chkWard.Value = GetSetting("HostForms2_SA", "SelList", "cWard", chkWard.Value)
    chkRoom.Value = GetSetting("HostForms2_SA", "SelList", "cRoom", chkRoom.Value)
    chkCS.Value = GetSetting("HostForms2_SA", "SelList", "cCivil Status", chkCS.Value)
    chkSpecimen.Value = GetSetting("HostForms2_SA", "SelList", "cSpecimen", chkSpecimen.Value)
    chkRemarks.Value = GetSetting("HostForms2_SA", "SelList", "cRemarks", chkRemarks.Value)
    chkRoutineStat.Value = GetSetting("HostForms2_SA", "SelList", "cRoutineStat", chkRoutineStat.Value)
    
    fillCboSelection
    Combo2.ListIndex = findCboIndex(Combo2, GetSetting("HostForms2_SA", "SelList", "Ward", "Wards"))
    Combo3.ListIndex = findCboIndex(Combo3, GetSetting("HostForms2_SA", "SelList", "Room", "Rooms"))
    Combo4.ListIndex = findCboIndex(Combo4, GetSetting("HostForms2_SA", "SelList", "Civil Status", "Civil Status"))
    Combo5.ListIndex = findCboIndex(Combo5, GetSetting("HostForms2_SA", "SelList", "Specimen", "Specimen"))
    Combo6.ListIndex = findCboIndex(Combo6, GetSetting("HostForms2_SA", "SelList", "Remarks", "Remarks"))
    Combo7.ListIndex = findCboIndex(Combo7, GetSetting("HostForms2_SA", "SelList", "RoutineStat", "Routine/Stat"))
    
    chkMan01.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld01", "0"))
    chkMan02.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld02", "0"))
    chkMan03.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld03", "0"))
    chkMan04.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld04", "0"))
    chkMan05.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld05", "0"))
    chkMan06.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld06", "0"))
    chkMan07.Value = Val(GetSetting("HostForms2_SA", "Settings", "ManFld07", "0"))
    
    With cboFpos
        .Clear
        .AddItem "Patient ID"
        .AddItem "Sample ID"
        .AddItem "Last Name"
        .AddItem "First Name"
    End With
    cboFpos.ListIndex = findCboIndex(cboFpos, GetSetting("HostForms2_SA", "Settings", "DefaultFieldPos", "Patient ID"))
    txtSVheight.text = GetSetting("HostForms2_SA", "ResultEntry", "SVHEIGHT", "3")
    
    For ctr = 0 To 4
        chkAddField(ctr).Value = Val(FindSettings("ALL", "RESFRM", "EN_ADDFIELD" & ctr + 1, "0"))
        txtField(ctr).enabled = chkAddField(ctr).Value
        cboFieldType(ctr).enabled = chkAddField(ctr).Value
        txtField(ctr).text = FindSettings("ALL", "RESFRM", "TX_ADDFIELD" & ctr + 1, "")
        If cboFieldType(ctr).enabled Then
            arrSettings = Split(FindSettings("ALL", "RESFRM", "SET_ADDFIELD" & ctr + 1, "STRING||0"), "|")
            findCboIndex cboFieldType(ctr), arrSettings(0)
            findCboIndex cboSelection(ctr), arrSettings(1)
            chkSaveValue(ctr).Value = Val(arrSettings(2))
        End If
    Next ctr
    cboAutoRelease.ListIndex = findCboIndex(cboAutoRelease, FindSettings("ALL", "RESFRM", "AUTORELEASE", "ALL"))
    chkWarning.Value = Val(FindSettings("ALL", "RESFRM", "AUTORELEASEWARNING", "1"))
    chkEnablePrint.Value = Val(FindSettings("ALL", "RESFRM", "ENABLEPRINTINITIAL", "0"))
    chkPrintInitial.Value = Val(FindSettings("ALL", "RESFRM", "PRINTINITIAL", "0"))
    If chkEnablePrint.Value = "1" Then chkPrintInitial.enabled = True Else chkPrintInitial.enabled = False
End Sub

Private Sub fillCboSelection()
Dim rstTypes As ADODB.Recordset
Set rstTypes = myConnection.Execute("Select * from tbSelectionType where status = '1'")
If rstTypes.RecordCount > 0 Then
    rstTypes.MoveFirst
    Do While Not rstTypes.EOF
        Combo2.AddItem rstTypes.Fields("SelType").Value
        Combo3.AddItem rstTypes.Fields("SelType").Value
        Combo4.AddItem rstTypes.Fields("SelType").Value
        Combo5.AddItem rstTypes.Fields("SelType").Value
        Combo6.AddItem rstTypes.Fields("SelType").Value
        Combo7.AddItem rstTypes.Fields("SelType").Value
        rstTypes.MoveNext
    Loop
End If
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
End With
End Function

Private Function FindSettings(mSectionCode As String, mSetCategory As String, mSetName As String, mDefault As String) As String
On Error GoTo errFound
    If rstSettings.RecordCount > 0 Then
        rstSettings.Filter = "SetName = '" & mSetName & "'"
        If rstSettings.RecordCount > 0 Then
            FindSettings = rstSettings.Fields("SetValues").Value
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

Public Sub UpdateSettings(mSectionCode As String, mSetCategory As String, mSetName As String, mSetValue As String)
    With rstSettings
        .Filter = "SetName = '" & mSetName & "'"
        If .RecordCount = 0 Then
            myConnection.Execute "Insert into tblabsettings (InstrumentID,SetName, SetValues, SetCategory) values ('" & mSectionCode & "','" & mSetName & "','" & mSetValue & "', '" & mSetCategory & "')"
        Else
            myConnection.Execute "Update tblabsettings SET SetValues = '" & mSetValue & "'" & _
                                    " WHERE InstrumentID = '" & mSectionCode & "' AND SetName = '" & mSetName & "' AND SetCategory = '" & mSetCategory & "'"
        End If
        rstSettings.Requery
    End With
End Sub

Private Sub FillCboFieldType()
Dim ctr As Integer
For ctr = 0 To 4
    cboFieldType(ctr).Clear
    cboFieldType(ctr).AddItem "STRING"
    cboFieldType(ctr).AddItem "SELECTION"
    cboFieldType(ctr).AddItem "DATE/TIME"
    cboFieldType(ctr).AddItem "USER"
    cboFieldType(ctr).AddItem "PATHOLOGIST"
Next ctr
End Sub

Private Sub FillcboSelection2(mIndex As Integer, mType As String)
With cboSelection(mIndex)
    Select Case mType
        Case "STRING"
            .enabled = False
            .Clear
        Case "SELECTION"
            .enabled = True
            fillCboSelValues cboSelection(mIndex)
        Case "DATE/TIME"
            .enabled = True
            .Clear
            .AddItem ""
            .AddItem "DateTime Now"
            .AddItem "DateTime Now @ 0hr"
            .AddItem "DateTime Now @ 23:59"
            .AddItem "Date Now"
            .AddItem "Time Now"
        Case "USER"
            .enabled = True
            .Clear
            .AddItem "ADMIN"
            .AddItem "LAB ADMIN"
            .AddItem "LAB USER"
            .AddItem "RECEPTION"
        Case "PATHOLOGIST"
            .enabled = False
            .Clear
    End Select
End With
End Sub

Private Sub fillCboSelValues(cboTemp As ComboBox)
Dim rstTypes As ADODB.Recordset
Set rstTypes = myConnection.Execute("Select * from tbSelectionType where status = '1' and SELTYPE like 'APD_%'")
If rstTypes.RecordCount > 0 Then
    rstTypes.MoveFirst
    cboTemp.Clear
    Do While Not rstTypes.EOF
        cboTemp.AddItem rstTypes.Fields("SelType").Value
        rstTypes.MoveNext
    Loop
End If
End Sub

