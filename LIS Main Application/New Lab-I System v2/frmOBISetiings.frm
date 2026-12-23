VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmOBISetiings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Database"
   ClientHeight    =   7530
   ClientLeft      =   -15
   ClientTop       =   315
   ClientWidth     =   10965
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7530
   ScaleWidth      =   10965
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      Caption         =   "SERVER NAME"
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
      Height          =   675
      Index           =   2
      Left            =   90
      TabIndex        =   19
      Top             =   420
      Width           =   3615
      Begin VB.TextBox txtServerName 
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
         Left            =   150
         TabIndex        =   20
         Top             =   270
         Width           =   3255
      End
   End
   Begin VB.ComboBox cboServerType 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1260
      Style           =   2  'Dropdown List
      TabIndex        =   18
      Top             =   90
      Width           =   2415
   End
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      Caption         =   "CONNECTION SETTINGS"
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
      Height          =   3135
      Index           =   3
      Left            =   90
      TabIndex        =   7
      Top             =   1140
      Width           =   3615
      Begin VB.TextBox txtTable 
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
         TabIndex        =   13
         Top             =   1500
         Width           =   2385
      End
      Begin VB.TextBox txtDatabase 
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
         TabIndex        =   12
         Top             =   1110
         Width           =   2385
      End
      Begin VB.TextBox txtPassword 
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
         IMEMode         =   3  'DISABLE
         Left            =   1110
         PasswordChar    =   "*"
         TabIndex        =   11
         Top             =   720
         Width           =   2385
      End
      Begin VB.TextBox txtUsername 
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
         TabIndex        =   10
         Top             =   330
         Width           =   2385
      End
      Begin VB.CommandButton cmdConnect 
         Caption         =   "Connect"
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
         Left            =   1110
         TabIndex        =   9
         Top             =   1950
         Width           =   2385
      End
      Begin VB.CheckBox chkExternal 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Use External Database"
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
         Height          =   195
         Left            =   150
         TabIndex        =   8
         Top             =   2790
         Width           =   3345
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Table:"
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
         Left            =   450
         TabIndex        =   17
         Top             =   1530
         Width           =   435
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "User Name:"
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
         Left            =   270
         TabIndex        =   16
         Top             =   390
         Width           =   840
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Password:"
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
         Left            =   300
         TabIndex        =   15
         Top             =   780
         Width           =   795
      End
      Begin VB.Label lblText 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Database:"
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
         Left            =   360
         TabIndex        =   14
         Top             =   1140
         Width           =   735
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   4185
      Index           =   0
      Left            =   3750
      TabIndex        =   4
      Top             =   90
      Width           =   7185
      Begin VB.ComboBox cboList 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   3300
         Visible         =   0   'False
         Width           =   2595
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   3675
         Left            =   90
         TabIndex        =   6
         Top             =   180
         Width           =   6975
         _ExtentX        =   12303
         _ExtentY        =   6482
         _Version        =   393216
         BackColor       =   16777215
         FixedCols       =   0
         RowHeightMin    =   360
         BackColorFixed  =   10906411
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
         _Band(0).GridLinesBand=   1
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   405
      Left            =   8610
      TabIndex        =   3
      Top             =   6990
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   405
      Left            =   9780
      TabIndex        =   2
      Top             =   6990
      Width           =   1095
   End
   Begin VB.Frame fraBody 
      BackColor       =   &H006B4B01&
      Caption         =   "Criteria"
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
      Height          =   2565
      Index           =   1
      Left            =   90
      TabIndex        =   0
      Top             =   4320
      Width           =   10815
      Begin RichTextLib.RichTextBox rtbCriteria 
         Height          =   2055
         Left            =   150
         TabIndex        =   1
         Top             =   330
         Width           =   10455
         _ExtentX        =   18441
         _ExtentY        =   3625
         _Version        =   393217
         Enabled         =   -1  'True
         Appearance      =   0
         TextRTF         =   $"frmOBISetiings.frx":0000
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
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SERVER TYPE:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   120
      TabIndex        =   21
      Top             =   120
      Width           =   1020
   End
End
Attribute VB_Name = "frmOBISetiings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private myCon As New ADODB.Connection

Private Sub cboList_Click()
With msfgResult
    .TextMatrix(.Row, .Col) = cboList.Text
End With
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdConnect_Click()
On Error GoTo errFound
    If cboServerType.Text = "Informix-CLI 2.5" Then
        myCon.ConnectionString = "Driver={Informix-CLI 2.5 (32 Bit)};Server=" & txtServerName & ";Database=" & txtDatabase & ";Uid=" & txtUsername & ";Pwd=" & txtPassword & ";"
    ElseIf cboServerType.Text = "MySQL" Then
        myCon.ConnectionString = "Driver={MySQL ODBC 3.51 Driver};Port=3306;Server=" & txtServerName & ";Database=" & txtDatabase & ";User=" & txtUsername & ";Password=" & txtPassword & ";Option=3;"
    ElseIf cboServerType.Text = "MS SQL Server 2000" Then
        myCon.ConnectionString = "Provider=sqloledb;Data Source=" & txtServerName & ";Initial Catalog=" & txtDatabase & ";Integrated Security=SSPI;User Id=" & txtUsername & ";Password=" & txtPassword
    End If
    myCon.ConnectionTimeout = 30
    myCon.CursorLocation = adUseClient
    myCon.Open
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                MsgBox "Unable to connect to server" & vbCrLf & vbCrLf & "Please check database settings."
            Case Else
                MsgBox Err.Description & vbCrLf & "Please Contact your Systems Administrator."
        End Select
    Else
        MsgBox "Connection OK."
        FillCboList
    End If
If myCon.State = 1 Then myCon.Close
End Sub

Private Sub cmdSave_Click()
Dim ctr As Integer
    SaveSetting "LMS", "OBISettings", "ServerType", cboServerType.Text
    SaveSetting "LMS", "OBISettings", "ServerTypeIndex", cboServerType.ListIndex
    SaveSetting "LMS", "OBISettings", "ServerName", txtServerName.Text
    SaveSetting "LMS", "OBISettings", "UserName", txtUsername.Text
    SaveSetting "LMS", "OBISettings", "Password", txtPassword.Text
    SaveSetting "LMS", "OBISettings", "Database", txtDatabase.Text
    SaveSetting "LMS", "OBISettings", "Table", txtTable.Text
    SaveSetting "LMS", "OBISettings", "Criteria", rtbCriteria.Text
    SaveSetting "LMS", "OBISettings", "UseExDatabase", chkExternal.Value
    With msfgResult
        For ctr = 1 To .Rows - 1
            SaveSetting "LMS", "OBISettings", "FLD_" & .TextMatrix(ctr, 0), IIf(.TextMatrix(ctr, 2) = "", "''", .TextMatrix(ctr, 2))
        Next ctr
    End With
    MsgBox "Settings successfully saved.", vbInformation + vbOKOnly
End Sub

Private Sub Form_Load()
Dim ctr  As Integer
setFormColors Me
With cboServerType
    .AddItem "MS SQL Server 2000"
    .AddItem "MySQL"
End With
'cboServerType.Text = GetSetting("LMS", "OBISettings", "ServerType", "")
cboServerType.ListIndex = GetSetting("LMS", "OBISettings", "ServerTypeIndex", -1)
txtServerName.Text = GetSetting("LMS", "OBISettings", "ServerName", "")
txtUsername.Text = GetSetting("LMS", "OBISettings", "UserName", "")
txtPassword.Text = GetSetting("LMS", "OBISettings", "Password", "")
txtDatabase.Text = GetSetting("LMS", "OBISettings", "Database", "")
txtTable.Text = GetSetting("LMS", "OBISettings", "Table", "")
rtbCriteria.Text = GetSetting("LMS", "OBISettings", "Criteria", "")
setmsfgResult
With msfgResult
    For ctr = 1 To .Rows - 1
        If GetSetting("LMS", "OBISettings", "FLD_" & ctr, "") <> "''" Then
            .TextMatrix(ctr, 2) = GetSetting("LMS", "OBISettings", "FLD_" & ctr, "")
        End If
    Next ctr
End With
chkExternal.Value = Val(GetSetting("LMS", "OBISettings", "UseExDatabase", "0"))
End Sub

Private Sub FillCboList()
Dim ctr As Integer
Dim rstTemp As ADODB.Recordset
If cboServerType.Text = "MS SQL Server 2000" Then
    Set rstTemp = myCon.Execute("Select top 1 * from " & txtTable.Text)
Else
    Set rstTemp = myCon.Execute("Select * from " & txtTable.Text & " limit 1")
End If
With cboList
    .Clear
    .AddItem ""
    For ctr = 0 To rstTemp.Fields.Count - 1
        .AddItem rstTemp.Fields(ctr).Name
    Next ctr
End With
Set rstTemp = Nothing
End Sub

Private Sub setmsfgResult()
Dim ctr As Integer
With msfgResult
    .Cols = 3
    .Rows = 20
    .ColWidth(0) = .Width * 0.25 - (30 * 3)
    .ColWidth(1) = .Width * 0.3 - (30 * 3)
    .ColWidth(2) = .Width * 0.45 - (50 * 3)
    .TextMatrix(0, 0) = "Lable ID"
    .TextMatrix(0, 1) = "Lable"
    .TextMatrix(0, 2) = "Assigned Field"
    .TextMatrix(1, 1) = GetSetting("HostForms2_SA", "LabelSettings", "PatientID", "Patient ID")
    .TextMatrix(2, 1) = GetSetting("HostForms2_SA", "LabelSettings", "SpecimenID", "Specimen ID")
    .TextMatrix(3, 1) = "Last Name"
    .TextMatrix(4, 1) = "First Name"
    .TextMatrix(5, 1) = "Middle Name"
    .TextMatrix(6, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Age", "Age")
    .TextMatrix(7, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Sex", "Sex")
    .TextMatrix(8, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Ward", "Ward")
    .TextMatrix(9, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Room", "Room")
    
    .TextMatrix(10, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Resultdate", "Result Date")
    .TextMatrix(11, 1) = .TextMatrix(10, 1) & " - Time"
    .TextMatrix(12, 1) = GetSetting("HostForms2_SA", "LabelSettings", "RequestDate", "Request Date")
    .TextMatrix(13, 1) = .TextMatrix(12, 1) & " - Time"
    
    .TextMatrix(14, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Physician", "Physician")
    .TextMatrix(15, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Medtech", "Med. Tech.")
    .TextMatrix(16, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Remarks", "Remarks")
    .TextMatrix(17, 1) = GetSetting("HostForms2_SA", "LabelSettings", "BirthDate", "Birth Date")
    .TextMatrix(18, 1) = GetSetting("HostForms2_SA", "LabelSettings", "CivilStatus", "Civil Status")
    .TextMatrix(19, 1) = GetSetting("HostForms2_SA", "LabelSettings", "Specimen", "Specimen")
    For ctr = 1 To 19
        .TextMatrix(ctr, 0) = ctr
    Next ctr
End With
End Sub

Private Sub msfgResult_Click()
With msfgResult
    .Col = 2
    cboList.Visible = True
    cboList.Width = .CellWidth
    cboList.Top = .CellTop + .Top
    cboList.Left = .CellLeft + .Left
    If cboList.ListCount > 1 Then findcboType .TextMatrix(.Row, .Col)
End With
End Sub

Private Sub findcboType(myvalue As String)
Dim ctr As Integer
Dim mFound As Boolean
Dim tIndex As Integer
mFound = False
With cboList
    For ctr = 0 To .ListCount
        .ListIndex = ctr
        If .Text = myvalue Then
            mFound = True
            tIndex = .ListIndex
            Exit For
        End If
    Next ctr
If mFound Then .ListIndex = tIndex
End With
End Sub

Private Sub msfgResult_Scroll()
    cboList.Visible = False
End Sub
