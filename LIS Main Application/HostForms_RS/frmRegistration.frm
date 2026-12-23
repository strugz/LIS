VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmRegistration 
   Caption         =   "Patient Demographics"
   ClientHeight    =   6060
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12345
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   6060
   ScaleWidth      =   12345
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   10620
      TabIndex        =   17
      Top             =   5550
      Width           =   1605
   End
   Begin VB.TextBox Text7 
      Height          =   285
      Left            =   1200
      TabIndex        =   15
      Top             =   1260
      Width           =   2835
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
      Height          =   3675
      Left            =   90
      TabIndex        =   14
      Top             =   1740
      Width           =   12135
      _ExtentX        =   21405
      _ExtentY        =   6482
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.TextBox Text6 
      Height          =   285
      Left            =   6570
      TabIndex        =   12
      Top             =   900
      Width           =   2835
   End
   Begin VB.TextBox Text5 
      Height          =   285
      Left            =   4080
      TabIndex        =   10
      Top             =   870
      Width           =   1275
   End
   Begin VB.TextBox Text4 
      Height          =   285
      Left            =   1230
      TabIndex        =   8
      Top             =   900
      Width           =   1635
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Left            =   9330
      TabIndex        =   6
      Top             =   570
      Width           =   2835
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   5190
      TabIndex        =   4
      Top             =   570
      Width           =   2835
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   1200
      TabIndex        =   3
      Top             =   540
      Width           =   2835
   End
   Begin VB.TextBox txtPatientID 
      Height          =   285
      Left            =   990
      TabIndex        =   1
      Top             =   180
      Width           =   3015
   End
   Begin VB.Label Label8 
      Caption         =   "Civil Status"
      Height          =   285
      Left            =   30
      TabIndex        =   16
      Top             =   1260
      Width           =   1185
   End
   Begin VB.Label Label7 
      Caption         =   "Sex"
      Height          =   285
      Left            =   5370
      TabIndex        =   13
      Top             =   900
      Width           =   1185
   End
   Begin VB.Label Label6 
      Caption         =   "Age"
      Height          =   285
      Left            =   2910
      TabIndex        =   11
      Top             =   900
      Width           =   1185
   End
   Begin VB.Label Label5 
      Caption         =   "Birth Date"
      Height          =   285
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   1185
   End
   Begin VB.Label Label4 
      Caption         =   "Middle Name"
      Height          =   285
      Left            =   8160
      TabIndex        =   7
      Top             =   570
      Width           =   1185
   End
   Begin VB.Label Label3 
      Caption         =   "Last Name"
      Height          =   285
      Left            =   4080
      TabIndex        =   5
      Top             =   570
      Width           =   1185
   End
   Begin VB.Label Label2 
      Caption         =   "First Name"
      Height          =   285
      Left            =   60
      TabIndex        =   2
      Top             =   540
      Width           =   1185
   End
   Begin VB.Label Label1 
      Caption         =   "Patient ID"
      Height          =   285
      Left            =   60
      TabIndex        =   0
      Top             =   180
      Width           =   885
   End
End
Attribute VB_Name = "frmRegistration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
