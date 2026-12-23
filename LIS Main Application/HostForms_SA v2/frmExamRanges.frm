VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmExamRanges 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Exam Ranges"
   ClientHeight    =   7800
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13365
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   13365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Height          =   7875
      Left            =   4650
      TabIndex        =   4
      Top             =   -90
      Width           =   8715
      Begin VB.Frame Frame3 
         Height          =   3705
         Left            =   120
         TabIndex        =   6
         Top             =   4050
         Width           =   8565
         Begin VB.TextBox txtDisplay 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1320
            TabIndex        =   22
            Top             =   2070
            Width           =   4425
         End
         Begin VB.ComboBox cboUnit 
            Height          =   330
            Left            =   900
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   1440
            Width           =   1665
         End
         Begin VB.TextBox txtCritical2 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   7530
            TabIndex        =   19
            Top             =   990
            Width           =   825
         End
         Begin VB.TextBox txtRange2 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5460
            TabIndex        =   18
            Top             =   990
            Width           =   825
         End
         Begin VB.TextBox txtRange1 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   3330
            TabIndex        =   17
            Top             =   960
            Width           =   825
         End
         Begin VB.TextBox txtCritical1 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1050
            TabIndex        =   16
            Top             =   930
            Width           =   825
         End
         Begin VB.ComboBox cboGender 
            Height          =   330
            Left            =   810
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   300
            Width           =   1665
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Unit"
            Height          =   210
            Left            =   420
            TabIndex        =   20
            Top             =   1560
            Width           =   270
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Critical High"
            Height          =   210
            Left            =   6570
            TabIndex        =   14
            Top             =   1050
            Width           =   840
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Critical Low"
            Height          =   210
            Left            =   120
            TabIndex        =   13
            Top             =   990
            Width           =   855
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Range Display"
            Height          =   210
            Left            =   180
            TabIndex        =   12
            Top             =   2100
            Width           =   1035
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Range High"
            Height          =   210
            Left            =   4500
            TabIndex        =   11
            Top             =   1020
            Width           =   825
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Range Low"
            Height          =   210
            Left            =   2160
            TabIndex        =   10
            Top             =   990
            Width           =   840
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Gender:"
            Height          =   210
            Left            =   180
            TabIndex        =   9
            Top             =   360
            Width           =   585
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Age End"
            Height          =   210
            Left            =   5580
            TabIndex        =   8
            Top             =   360
            Width           =   615
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Age Start"
            Height          =   210
            Left            =   2610
            TabIndex        =   7
            Top             =   360
            Width           =   690
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
         Height          =   3855
         Left            =   90
         TabIndex        =   5
         Top             =   180
         Width           =   8565
         _ExtentX        =   15108
         _ExtentY        =   6800
         _Version        =   393216
         BackColor       =   16777215
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         FocusRect       =   0
         HighLight       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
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
         _Band(0).Cols   =   2
      End
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7875
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   4635
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgExams 
         Height          =   6765
         Left            =   90
         TabIndex        =   3
         Top             =   990
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   11933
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
            Size            =   9
            Charset         =   0
            Weight          =   700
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
         _Band(0).Cols   =   2
      End
      Begin VB.Label Label1 
         Caption         =   "Exams"
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   645
      End
      Begin VB.Label lblInstrumentID 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "InstrumentID"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   120
         TabIndex        =   1
         Top             =   270
         Width           =   1935
      End
   End
End
Attribute VB_Name = "frmExamRanges"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mInstrumentID As String
Private mForms As New ClassForms

Private Sub Form_Load()
    mInstrumentID = mForms.SelectInstrument(True)
    lblInstrumentID.Caption = mInstrumentID
    SetExams
End Sub

Private Sub SetExams()
Dim rstExams As adodb.Recordset
If DBServerType = "MSSQL SERVER" Then
    If lblInstrumentID.Caption = "[NON-INSTRUMENT]" Then
'        Set rstExams = myConnection.Execute("exec qrySelectExams '" & mInstrumentID & "';")
    Else
        Set rstExams = myConnection.Execute("exec qrySelectExams '" & mInstrumentID & "';")
    End If
End If
If rstExams.RecordCount > 0 Then
    Set msfgExams.Recordset = rstExams
    setExamGrid
End If
End Sub

Private Sub setExamGrid()
Dim ctr As Integer
With msfgExams
    For ctr = 0 To .Cols - 1
        If ctr = 0 Then .ColWidth(0) = .Width * 0.25
        If ctr = 1 Then .ColWidth(1) = .Width * 0.75
        If ctr > 1 Then
            .ColWidth(ctr) = 0
        End If
    Next ctr
End With
End Sub

Private Sub FillCBO()
With cboGender
    .Clear
    .AddItem "MALE"
    .AddItem "FEMALE"
    .AddItem "UNKNOWN"
End With

End Sub
