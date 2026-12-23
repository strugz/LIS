VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmPIDsearch 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "PID Search"
   ClientHeight    =   5970
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7590
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5970
   ScaleWidth      =   7590
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   8580
      TabIndex        =   0
      Top             =   1800
      Width           =   1545
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PID Search"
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
         TabIndex        =   1
         Top             =   150
         Width           =   1065
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   2805
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   7485
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   2565
         Left            =   90
         TabIndex        =   4
         Top             =   180
         Width           =   7245
         _ExtentX        =   12779
         _ExtentY        =   4524
         _Version        =   393216
         BackColor       =   16777215
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         BackColorBkg    =   12632256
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
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "No Record Found..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Index           =   1
         Left            =   60
         TabIndex        =   5
         Top             =   1410
         Width           =   7395
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   2265
      Index           =   2
      Left            =   60
      TabIndex        =   2
      Top             =   2910
      Width           =   7485
      Begin VB.TextBox txtResultdate 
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
         Left            =   1110
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   1830
         Width           =   2565
      End
      Begin VB.TextBox txtRequestDate 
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
         Left            =   4770
         Locked          =   -1  'True
         TabIndex        =   33
         Top             =   180
         Width           =   2565
      End
      Begin VB.TextBox txtRoom 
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
         Left            =   6120
         Locked          =   -1  'True
         MaxLength       =   6
         TabIndex        =   30
         Top             =   1830
         Width           =   1215
      End
      Begin VB.TextBox txtWard 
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
         Left            =   4770
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   29
         Top             =   1830
         Width           =   915
      End
      Begin VB.TextBox txtPhysician 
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
         Left            =   1110
         Locked          =   -1  'True
         MaxLength       =   25
         TabIndex        =   28
         Top             =   1500
         Width           =   2565
      End
      Begin VB.TextBox txtLastName 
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
         Left            =   1110
         Locked          =   -1  'True
         MaxLength       =   25
         TabIndex        =   17
         Top             =   510
         Width           =   2565
      End
      Begin VB.TextBox txtFirstName 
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
         Left            =   1110
         Locked          =   -1  'True
         MaxLength       =   25
         TabIndex        =   16
         Top             =   840
         Width           =   2565
      End
      Begin VB.TextBox txtMiddleName 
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
         Left            =   1110
         Locked          =   -1  'True
         MaxLength       =   25
         TabIndex        =   15
         Top             =   1170
         Width           =   2565
      End
      Begin VB.TextBox txtAge 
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
         Left            =   4770
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   14
         Top             =   1170
         Width           =   975
      End
      Begin VB.TextBox txtSex 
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
         Left            =   6120
         Locked          =   -1  'True
         MaxLength       =   6
         TabIndex        =   13
         Top             =   1170
         Width           =   1215
      End
      Begin VB.TextBox txtPatientID 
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
         Left            =   1110
         Locked          =   -1  'True
         MaxLength       =   15
         TabIndex        =   12
         Top             =   180
         Width           =   2565
      End
      Begin VB.TextBox txtCivilStatus 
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
         Left            =   4770
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   11
         Top             =   840
         Width           =   2565
      End
      Begin VB.TextBox txtBirthDate 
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
         Left            =   4770
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   510
         Width           =   2565
      End
      Begin VB.TextBox txtSpecimen 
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
         Left            =   4770
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   9
         Top             =   1500
         Width           =   2565
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Result Date:"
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
         Left            =   90
         TabIndex        =   35
         Top             =   1830
         Width           =   1020
      End
      Begin VB.Label lblRequestDate 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Request Date:"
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
         Left            =   3750
         TabIndex        =   34
         Top             =   210
         Width           =   1020
      End
      Begin VB.Label lblRoom 
         AutoSize        =   -1  'True
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "Room:"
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
         Left            =   5670
         TabIndex        =   32
         Top             =   1860
         Width           =   450
      End
      Begin VB.Label lblward 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ward:"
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
         Left            =   3750
         TabIndex        =   31
         Top             =   1860
         Width           =   975
      End
      Begin VB.Label lblText 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Physician:"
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
         Left            =   -120
         TabIndex        =   27
         Top             =   1530
         Width           =   1215
      End
      Begin VB.Label lblText 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Last Name:"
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
         Left            =   60
         TabIndex        =   26
         Top             =   510
         Width           =   990
      End
      Begin VB.Label lblText 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "First Name:"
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
         Left            =   30
         TabIndex        =   25
         Top             =   840
         Width           =   1020
      End
      Begin VB.Label lblText 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Middle Name:"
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
         Left            =   -150
         TabIndex        =   24
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label lblAge 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Age:"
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
         Left            =   3750
         TabIndex        =   23
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label lblSex 
         AutoSize        =   -1  'True
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "Sex:"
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
         Left            =   5760
         TabIndex        =   22
         Top             =   1200
         Width           =   330
      End
      Begin VB.Label lblPatientID 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Patient ID:"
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
         Left            =   60
         TabIndex        =   21
         Top             =   210
         Width           =   975
      End
      Begin VB.Label lblCivilStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "Civil Status:"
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
         Left            =   3720
         TabIndex        =   20
         Top             =   900
         Width           =   1020
      End
      Begin VB.Label lblBirthDate 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Birth Date:"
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
         Left            =   3750
         TabIndex        =   19
         Top             =   540
         Width           =   990
      End
      Begin VB.Label lblSpecimen 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FCE2C7&
         BackStyle       =   0  'Transparent
         Caption         =   "Specimen:"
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
         Left            =   3510
         TabIndex        =   18
         Top             =   1500
         Width           =   1230
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   705
      Index           =   1
      Left            =   60
      TabIndex        =   6
      Top             =   5220
      Width           =   7485
      Begin VB.CommandButton cmdSelect 
         Caption         =   "Select"
         Default         =   -1  'True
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
         Left            =   4560
         TabIndex        =   8
         Top             =   210
         Width           =   1395
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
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
         Left            =   5970
         TabIndex        =   7
         Top             =   210
         Width           =   1395
      End
   End
End
Attribute VB_Name = "frmPIDsearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstPatient As ADODB.Recordset
Private ySearchID As String
Private yReturnValue As String
Private yExDataBase As Boolean

Public Property Let wSearchString(ByVal vNewValue As String)
    ySearchID = vNewValue
End Property

Public Property Get wReturnValue() As String
    wReturnValue = yReturnValue
End Property

Public Property Let wExDataBase(ByVal vNewValue As Boolean)
    yExDataBase = vNewValue
End Property

Private Sub cmdClose_Click()
    yReturnValue = ""
    Set rstPatient = Nothing
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    yReturnValue = Trim(txtPatientID.text) & "|" & Trim(txtLastName.text) & "|" & _
    Trim(txtFirstName.text) & "|" & _
    Trim(txtMiddleName.text) & "|" & _
    Trim(txtBirthDate.text) & "|" & _
    Trim(txtCivilStatus.text) & "|" & _
    Trim(txtAge.text) & "|" & _
    Trim(txtSex.text) & "|" & _
    Trim(txtSpecimen.text) & "|" & _
    Trim(txtPhysician.text) & "|" & _
    Trim(txtWard.text) & "|" & _
    Trim(txtRoom.text) & "|" & _
    Trim(txtRequestDate.text) & "|" & _
    Trim(txtResultdate.text)
    Unload Me
End Sub

Private Sub Form_Load()
setFormColors Me
yReturnValue = ""
lblPatientID.ForeColor = lblText(0).ForeColor
lblAge.ForeColor = lblText(0).ForeColor
lblSex.ForeColor = lblText(0).ForeColor
lblBirthDate.ForeColor = lblText(0).ForeColor
lblCivilStatus.ForeColor = lblText(0).ForeColor
lblSpecimen.ForeColor = lblText(0).ForeColor
lblward.ForeColor = lblText(0).ForeColor
lblRoom.ForeColor = lblText(0).ForeColor
lblRequestDate.ForeColor = lblText(0).ForeColor
    If yExDataBase Then
            
        If GetSetting("LMS", "OBISettings", "ServerType", "") = "MS SQL Server 2000" Then
            Set rstPatient = myCon.Execute("select distinct " & GetSetting("LMS", "OBISettings", "FLD_1", "''") & " as [Patient ID],rtrim(" & GetSetting("LMS", "OBISettings", "FLD_3", "''") & ") + ', ' + rtrim(" & GetSetting("LMS", "OBISettings", "FLD_4", "''") & ") + ' ' + rtrim(" & GetSetting("LMS", "OBISettings", "FLD_5", "''") & ") as [Patient Name] " & _
            "," & GetSetting("LMS", "OBISettings", "FLD_17", "''") & ", " & GetSetting("LMS", "OBISettings", "FLD_18", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_19", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_6", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_7", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_3", "''") & _
            "," & GetSetting("LMS", "OBISettings", "FLD_4", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_5", "''") & ",''," & GetSetting("LMS", "OBISettings", "FLD_8", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_9", "''") & _
            "," & GetSetting("LMS", "OBISettings", "FLD_2", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_10", "''") & ",''," & GetSetting("LMS", "OBISettings", "FLD_11", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_12", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_13", "''") & _
            "," & GetSetting("LMS", "OBISettings", "FLD_14", "''") & " " & _
            " from " & GetSetting("LMS", "OBISettings", "Table", "") & " where ltrim(rtrim(" & GetSetting("LMS", "OBISettings", "FLD_1", "''") & ")) = '" & _
            Trim(ySearchID) & "' and " & GetSetting("LMS", "OBISettings", "FLD_1", "''") & " <> ''" & " " & GetSetting("LMS", "OBISettings", "Criteria", ""))
        ElseIf GetSetting("LMS", "OBISettings", "ServerType", "") = "MySQL" Then
            Set rstPatient = myCon.Execute("select distinct " & GetSetting("LMS", "OBISettings", "FLD_1", "''") & " as `Patient ID`,trim(" & GetSetting("LMS", "OBISettings", "FLD_3", "''") & ") + ', ' + trim(" & GetSetting("LMS", "OBISettings", "FLD_4", "''") & ") + ' ' + trim(" & GetSetting("LMS", "OBISettings", "FLD_5", "''") & ") as `Patient Name` " & _
            "," & GetSetting("LMS", "OBISettings", "FLD_17", "''") & ", " & GetSetting("LMS", "OBISettings", "FLD_18", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_19", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_6", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_7", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_3", "''") & _
            "," & GetSetting("LMS", "OBISettings", "FLD_4", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_5", "''") & ",''," & GetSetting("LMS", "OBISettings", "FLD_8", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_9", "''") & _
            "," & GetSetting("LMS", "OBISettings", "FLD_2", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_10", "''") & ",''," & GetSetting("LMS", "OBISettings", "FLD_11", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_12", "''") & "," & GetSetting("LMS", "OBISettings", "FLD_13", "''") & _
            "," & GetSetting("LMS", "OBISettings", "FLD_14", "''") & " " & _
            " from " & GetSetting("LMS", "OBISettings", "Table", "") & " where ltrim(trim(" & GetSetting("LMS", "OBISettings", "FLD_1", "''") & ")) = '" & _
            Trim(ySearchID) & "' and " & GetSetting("LMS", "OBISettings", "FLD_1", "''") & " <> ''" & " " & GetSetting("LMS", "OBISettings", "Criteria", ""))
        End If
    Else
        Set rstPatient = myConnection.Execute("select distinct patientID as [Patient ID],Lastname + ', ' + firstname + ' ' + middlename as [Patient Name] " & _
        ",BirthDate, CivilStatus,Specimen,Age,Sex,Lastname,Firstname,Middlename,RefNum,Ward,Room " & _
        " from tbpatientmaster where patientid = '" & _
        ySearchID & "' and patientid <> ''")
    End If
    If rstPatient.RecordCount > 1 Then
        Set msfgResult.DataSource = rstPatient
        setFlexGrid
        ClearValues
        AssignValues 1
    ElseIf rstPatient.RecordCount = 1 Then
        Set msfgResult.DataSource = rstPatient
        setFlexGrid
        ClearValues
        AssignValues 1
        cmdSelect_Click
    Else
        Unload Me
    End If
End Sub

Private Sub setFlexGrid()
With msfgResult
    .ColWidth(0) = .Width * 0.05 - (30 * 3)
    .ColWidth(1) = .Width * 0.3 - (30 * 3)
    .ColWidth(2) = .Width * 0.65 - (40 * 3)
    .ColSel = 2
    .ColWidth(3) = 0
    .ColWidth(4) = 0
    .ColWidth(5) = 0
    .ColWidth(6) = 0
    .ColWidth(7) = 0
    .ColWidth(8) = 0
    .ColWidth(9) = 0
    .ColWidth(10) = 0
    .ColWidth(11) = 0
    .ColWidth(12) = 0
    .ColWidth(13) = 0
    .ColWidth(14) = 0
    .ColWidth(15) = 0
    .ColWidth(16) = 0
    .ColWidth(17) = 0
    .ColWidth(18) = 0
    .ColWidth(19) = 0
    .ColWidth(20) = 0
End With
End Sub

Private Sub AssignValues(myrow As Integer)
With msfgResult
    txtPatientID.text = .TextMatrix(myrow, 1)
    txtLastName.text = .TextMatrix(myrow, 8)
    txtFirstName.text = .TextMatrix(myrow, 9)
    txtMiddleName.text = .TextMatrix(myrow, 10)
    txtBirthDate.text = Format(.TextMatrix(myrow, 3), "mm/dd/yyyy")
    txtCivilStatus.text = .TextMatrix(myrow, 5)
    txtAge.text = .TextMatrix(myrow, 6)
    txtSex.text = .TextMatrix(myrow, 7)
    txtSpecimen.text = .TextMatrix(myrow, 4)
    txtPhysician.text = .TextMatrix(myrow, 20)
    txtWard.text = .TextMatrix(myrow, 12)
    txtRoom.text = .TextMatrix(myrow, 13)
    txtRequestDate.text = Format(.TextMatrix(myrow, 18), "mm/dd/yyyy") & " " & Format(.TextMatrix(myrow, 19), "HH:mm")
    txtResultdate.text = Format(.TextMatrix(myrow, 15), "mm/dd/yyyy") & " " & Format(.TextMatrix(myrow, 17), "HH:mm")
End With
End Sub

Private Sub ClearValues()
    txtPatientID.text = ""
    txtLastName.text = ""
    txtFirstName.text = ""
    txtMiddleName.text = ""
    txtBirthDate.text = ""
    txtCivilStatus.text = ""
    txtAge.text = ""
    txtSex.text = ""
    txtSpecimen.text = ""
End Sub

Private Sub lblTitle_Change()
    Me.Caption = lblTitle.Caption
End Sub

