VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmAddUsers 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   10560
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   14835
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10560
   ScaleWidth      =   14835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtHostLinkID 
      Appearance      =   0  'Flat
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1380
      MaxLength       =   15
      TabIndex        =   8
      Top             =   2580
      Width           =   4575
   End
   Begin VB.CheckBox chkReleasing 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Result Releasing"
      ForeColor       =   &H80000008&
      Height          =   285
      Left            =   3750
      TabIndex        =   51
      Top             =   3690
      Width           =   2205
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear Image"
      Height          =   375
      Left            =   60
      TabIndex        =   30
      Top             =   5490
      Width           =   5805
   End
   Begin VB.CheckBox chkAllowPrint 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Allow Printing"
      ForeColor       =   &H80000008&
      Height          =   285
      Left            =   3750
      TabIndex        =   50
      Top             =   3330
      Width           =   2205
   End
   Begin VB.TextBox txtRegValidity 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   10
      Top             =   3300
      Width           =   2325
   End
   Begin VB.TextBox txtRegNo 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   9
      Top             =   2940
      Width           =   2325
   End
   Begin VB.CheckBox chkAddUser 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Allow to Add/Edit User"
      ForeColor       =   &H80000008&
      Height          =   285
      Left            =   3750
      TabIndex        =   47
      Top             =   2970
      Width           =   2205
   End
   Begin VB.CommandButton cmdLabClear 
      Caption         =   "&Clear"
      Height          =   315
      Left            =   9780
      TabIndex        =   44
      Top             =   4275
      Width           =   1725
   End
   Begin VB.CommandButton cmdDel 
      Caption         =   "- &Delete"
      Height          =   315
      Left            =   7980
      TabIndex        =   41
      Top             =   4275
      Width           =   1725
   End
   Begin VB.ComboBox cboInstrument 
      BackColor       =   &H0080FFFF&
      Height          =   315
      ItemData        =   "frmAddUsers.frx":0000
      Left            =   360
      List            =   "frmAddUsers.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   39
      Top             =   4200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtEdit 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
      Height          =   255
      Left            =   360
      TabIndex        =   38
      Top             =   4800
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.ComboBox cboSection 
      BackColor       =   &H0080FFFF&
      Height          =   315
      ItemData        =   "frmAddUsers.frx":0023
      Left            =   360
      List            =   "frmAddUsers.frx":0030
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Top             =   4440
      Visible         =   0   'False
      Width           =   855
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfEdit 
      Height          =   3900
      Left            =   6180
      TabIndex        =   36
      Top             =   300
      Width           =   5310
      _ExtentX        =   9366
      _ExtentY        =   6879
      _Version        =   393216
      Cols            =   5
      FixedCols       =   0
      GridColor       =   -2147483648
      GridColorFixed  =   8421504
      FocusRect       =   0
      HighLight       =   0
      GridLinesFixed  =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   5
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.CommandButton cmdResetPassword 
      Caption         =   "Reset Password"
      Height          =   465
      Left            =   6060
      TabIndex        =   35
      Top             =   5400
      Width           =   5535
   End
   Begin VB.ComboBox cboRights 
      Height          =   330
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   34
      Top             =   3675
      Width           =   2295
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      Caption         =   "Security Options"
      Height          =   5775
      Index           =   1
      Left            =   11700
      TabIndex        =   26
      Top             =   90
      Width           =   3075
      Begin VB.CommandButton cmdSaveSettings 
         Caption         =   "Save Settings"
         Height          =   375
         Left            =   480
         TabIndex        =   32
         Top             =   2160
         Width           =   2205
      End
      Begin VB.CheckBox chkChangeName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Change Display Name on Login"
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   300
         TabIndex        =   31
         Top             =   1560
         Width           =   2655
      End
      Begin VB.CheckBox chkEnableLogin 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Enable Login"
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   360
         TabIndex        =   29
         Top             =   360
         Width           =   1155
      End
      Begin VB.TextBox txtLockTimer 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1920
         TabIndex        =   27
         Top             =   840
         Width           =   765
      End
      Begin VB.Line Line1 
         X1              =   360
         X2              =   2640
         Y1              =   1320
         Y2              =   1320
      End
      Begin VB.Label lblText 
         BackStyle       =   0  'Transparent
         Caption         =   "Auto Lock (minutes):"
         Height          =   255
         Index           =   9
         Left            =   330
         TabIndex        =   28
         Top             =   840
         Width           =   1665
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   13440
      Top             =   3720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtcPassword 
      Appearance      =   0  'Flat
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   4260
      Locked          =   -1  'True
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   7
      Top             =   2220
      Width           =   1695
   End
   Begin VB.TextBox txtmName 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   3
      Top             =   1140
      Width           =   4575
   End
   Begin VB.TextBox txtfName 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   2
      Top             =   780
      Width           =   4575
   End
   Begin VB.TextBox txtLname 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   1
      Top             =   420
      Width           =   4575
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   465
      Left            =   13260
      TabIndex        =   15
      Top             =   10020
      Width           =   1455
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   465
      Left            =   9045
      TabIndex        =   12
      Top             =   4800
      Width           =   2565
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Add"
      Enabled         =   0   'False
      Height          =   465
      Left            =   6060
      TabIndex        =   13
      Top             =   4800
      Width           =   2805
   End
   Begin VB.TextBox txtDisplayName 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   5
      Top             =   1860
      Width           =   4575
   End
   Begin VB.TextBox txtPassword 
      Appearance      =   0  'Flat
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1380
      Locked          =   -1  'True
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   6
      Top             =   2220
      Width           =   1515
   End
   Begin VB.TextBox txtuserName 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   4
      Top             =   1500
      Width           =   4575
   End
   Begin VB.TextBox txtUserID 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   0
      Top             =   60
      Width           =   4575
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   4005
      Index           =   0
      Left            =   -30
      TabIndex        =   16
      Top             =   5940
      Width           =   14775
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   3645
         Left            =   150
         TabIndex        =   14
         Top             =   240
         Width           =   14415
         _ExtentX        =   25426
         _ExtentY        =   6429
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
         TabIndex        =   17
         Top             =   1410
         Width           =   10545
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSum 
      Height          =   495
      Left            =   6840
      TabIndex        =   42
      Top             =   8070
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   873
      _Version        =   393216
      FixedRows       =   0
      FixedCols       =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton cmdNew 
      Caption         =   "+&New"
      Height          =   315
      Left            =   6150
      TabIndex        =   40
      Top             =   4275
      Width           =   1725
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000002&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   4635
      Left            =   6060
      ScaleHeight     =   4635
      ScaleWidth      =   5565
      TabIndex        =   45
      Top             =   60
      Width           =   5565
      Begin VB.Label Label1 
         BackColor       =   &H80000002&
         Caption         =   "Department"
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
         Left            =   90
         TabIndex        =   46
         Top             =   0
         Width           =   1575
      End
   End
   Begin VB.PictureBox picSignaturex 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   1485
      Left            =   6480
      ScaleHeight     =   1455
      ScaleWidth      =   4905
      TabIndex        =   11
      Top             =   870
      Visible         =   0   'False
      Width           =   4935
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "Host Link ID:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   60
      TabIndex        =   52
      Top             =   2580
      Width           =   1335
   End
   Begin VB.Image picSignature 
      BorderStyle     =   1  'Fixed Single
      Height          =   1335
      Left            =   30
      Stretch         =   -1  'True
      Top             =   4080
      Width           =   5895
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "Registration Validity:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   12
      Left            =   60
      TabIndex        =   49
      Top             =   3300
      Width           =   1485
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "Registration No.:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   11
      Left            =   60
      TabIndex        =   48
      Top             =   2940
      Width           =   1245
   End
   Begin VB.Label lblID 
      Caption         =   "3"
      Height          =   375
      Left            =   990
      TabIndex        =   43
      Top             =   6330
      Width           =   375
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "User Rights:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   10
      Left            =   60
      TabIndex        =   33
      Top             =   3690
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "Confirm Password:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   8
      Left            =   3000
      TabIndex        =   25
      Top             =   2250
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "Middle Name:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   60
      TabIndex        =   24
      Top             =   1170
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "First Name:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   60
      TabIndex        =   23
      Top             =   810
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "Last Name:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   60
      TabIndex        =   22
      Top             =   450
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "User Display:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   60
      TabIndex        =   21
      Top             =   1890
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "User Password:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   60
      TabIndex        =   20
      Top             =   2250
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "User Name:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   60
      TabIndex        =   19
      Top             =   1530
      Width           =   1335
   End
   Begin VB.Label lblText 
      BackStyle       =   0  'Transparent
      Caption         =   "User ID:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   60
      TabIndex        =   18
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmAddUsers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstSettings As ADODB.Recordset
Private ResetPassword As Boolean
Private myPassword As String
Public SumLast As Integer
Private mUserrights As Integer
Private mUserCanAdd As Integer
Private mUserName As String
Private mUserID As String
Private IndexLookup As Boolean
Private BackwardCompat As Boolean

Private Sub cboInstrument_Click()
With msfEdit
 .TextMatrix(.row, 3) = cboInstrument.text
End With
End Sub

Private Sub cboRights_Change()
If Left(cboRights.text, 1) = "2" And mUserrights = 1 Then
    chkAddUser.enabled = True
    chkReleasing.enabled = True
Else
    chkAddUser.enabled = False
    chkReleasing.enabled = True
End If
chkAddUser.Value = 0
If Left(cboRights.text, 1) = "2" Or Left(cboRights.text, 1) = "1" Or cboRights.text = "" Then
    chkAllowPrint.enabled = False
    chkAllowPrint.Value = 1
    chkReleasing.enabled = True
Else
    chkAllowPrint.enabled = True
    chkAllowPrint.Value = False
    chkReleasing.enabled = False
End If
End Sub

Private Sub cboRights_Click()
cboRights_Change
End Sub

Private Sub cboSection_Change()
cboSection_Click
End Sub

Private Sub cboSection_Click()
Dim rs As ADODB.Recordset
Dim rsSectionID As ADODB.Recordset
With msfEdit
    .TextMatrix(.row, 0) = cboSection.text
    Set rsSectionID = myConnection.Execute("select * from tblabsection where SECTIONCODE = '" & cboSection.text & "'")
    If rsSectionID.EOF = False Then
        .TextMatrix(.row, 4) = rsSectionID!SectionID
    End If
    If Not BackwardCompat Then
        .TextMatrix(.row, 3) = cboSection.text
    End If
End With
End Sub


Private Sub cmdAdd_Click()
Dim tempRights As String
Dim SecID As ADODB.Recordset
Dim SecID2 As ADODB.Recordset

Dim delrs As ADODB.Recordset
Dim SaveLabSetting As ADODB.Recordset
Dim UpdateLabSetting As ADODB.Recordset
Dim IntSettings As Integer
Dim IntSetting As Integer
Dim LogDetails As String
Dim ctr As Integer
Dim PasswordChange As Boolean
PasswordChange = False
LogDetails = ""
Select Case Left(cboRights.text, 1)
        Case "1"
            tempRights = "1"
        Case "2"
            tempRights = "2"
        Case "3"
            tempRights = "3"
        Case "4"
            tempRights = "4"
        Case "5"
            tempRights = "5"
        Case Else
            tempRights = "3"
End Select
If cmdAdd.Caption = "Add" Then
    If Len(Trim(picSignature.ToolTipText)) > 0 Then getSignature
    
        If Len(Trim(msfEdit.TextMatrix(1, 0))) = 0 Then
                MsgBox "Please select Department", vbInformation
        Else
                With mycommand
                    .ActiveConnection = myConnection
                    .CommandType = adCmdStoredProc
                    .CommandText = "sp_Users_Insert"
                    If IsNull(myStream) Then .Parameters("@Signature") = myStream.Read
                    .Parameters("@Username") = txtuserName.text
                    .Parameters("@UserPassword") = "5C3093EA5B5F2561BFB09D1A8072C251"
                    .Parameters("@UserRights") = tempRights
                    .Parameters("@UserDisplay") = txtDisplayName.text
                    .Parameters("@UserLName") = txtLname.text
                    .Parameters("@UserFName") = txtfName.text
                    .Parameters("@UserMName") = txtmName.text
                    .Parameters("@UserCanAdd") = GetCanAddValue
                    .Parameters("@UserLicenseNo") = txtRegNo.text
                    .Parameters("@UserLicenseValidity") = txtRegValidity.text
                    .Parameters("@UserAllowPrint") = GetAllowPrint
                    .Parameters("@UserCanRelease") = GetReleasing
                    .Parameters("@HISLinkID") = txtHostLinkID.text
                    .Execute
                    For ctr = 1 To .Parameters.Count - 1
                        If Format(Trim(.Parameters(ctr).name), ">") <> Format(Trim("@SIGNATURE"), ">") And _
                            Format(Trim(.Parameters(ctr).name), ">") <> Format(Trim("@USERPASSWORD"), ">") Then
                            If ctr = 1 Then
                                LogDetails = Replace(.Parameters(ctr).name & "", "@U", "U") & "=" & .Parameters(ctr).Value
                            Else
                                LogDetails = LogDetails & vbCrLf & Replace(.Parameters(ctr).name & "", "@U", "U") & "=" & .Parameters(ctr).Value
                            End If
                        End If
                    Next ctr
                    myConnection.Execute "sp_SaveLog 'USERLOG','" & txtUserID.text & "','" & LogDetails & "','" & mUserID & "'"
                End With
    
        
                For IntSettings = 1 To msfEdit.Rows - 1
                
                    Set SecID = myConnection.Execute("select SECTIONID, SECTIONCODE from tbLabSection where SECTIONCODE = '" & msfEdit.TextMatrix(IntSettings, 0) & "' ")
                    msfEdit.TextMatrix(IntSettings, 0) = SecID!SectionID
                    Set SaveLabSetting = myConnection.Execute("insert into tbLabUserSettings (UserID, SectionID, SortOrder, ViewOnly, InstrumentTemplate) values ('" & lblID.Caption & "', '" & msfEdit.TextMatrix(IntSettings, 0) & "', '" & msfEdit.TextMatrix(IntSettings, 1) & "', '" & IIf(msfEdit.TextMatrix(IntSettings, 2) = "¨", 0, 1) & "', '" & msfEdit.TextMatrix(IntSettings, 3) & "')")
                
                Next IntSettings
                
                IDno
                LoadUsers
                ClearItems
                cmdLabClear_Click
                
        End If
ElseIf cmdAdd.Caption = "Update" Then
    If Len(Trim(picSignature.ToolTipText)) > 0 Then getSignature
    With mycommand
        .ActiveConnection = myConnection
        .CommandType = adCmdStoredProc
        .CommandText = "sp_Users_Update"
        .Parameters("@UserID") = txtUserID.text
        .Parameters("@Username") = txtuserName.text
        If ResetPassword Then
            If MsgBox("Are you sure you want to reset the password?", vbYesNo, "Password Reset") = vbYes Then
                .Parameters("@UserPassword") = "5C3093EA5B5F2561BFB09D1A8072C251"
                PasswordChange = True
            Else
                .Parameters("@UserPassword") = myPassword
            End If
        Else
            .Parameters("@UserPassword") = myPassword
        End If
        .Parameters("@UserRights") = tempRights
        .Parameters("@UserDisplay") = txtDisplayName.text
        .Parameters("@UserLName") = txtLname.text
        .Parameters("@UserFName") = txtfName.text
        .Parameters("@UserMName") = txtmName.text
        .Parameters("@UserCanAdd") = GetCanAddValue
        .Parameters("@UserLicenseNo") = txtRegNo.text
        .Parameters("@UserLicenseValidity") = txtRegValidity.text
        .Parameters("@UserAllowPrint") = GetAllowPrint
        If myStream.State = adStateClosed Then
            .Parameters("@Signature").Size = 0
            .Parameters("@Signature") = Null
        Else
            .Parameters("@Signature").Size = myStream.Size
            .Parameters("@Signature") = myStream.Read
        End If
        .Parameters("@UserCanRelease") = GetReleasing
        .Parameters("@HISLinkID") = txtHostLinkID.text
        .Execute
        For ctr = 1 To .Parameters.Count - 1
            If Format(Trim(.Parameters(ctr).name), ">") <> Format(Trim("@SIGNATURE"), ">") And _
                Format(Trim(.Parameters(ctr).name), ">") <> Format(Trim("@USERPASSWORD"), ">") Then
                If ctr = 1 Then
                    LogDetails = Replace(.Parameters(ctr).name & "", "@U", "U") & "=" & .Parameters(ctr).Value
                Else
                    LogDetails = LogDetails & vbCrLf & Replace(.Parameters(ctr).name & "", "@U", "U") & "=" & .Parameters(ctr).Value
                End If
            End If
        Next ctr
        myConnection.Execute "sp_SaveLog 'USERLOG','" & txtUserID.text & "','" & LogDetails & "','" & mUserID & "'"
        If PasswordChange Then
            myConnection.Execute "sp_SaveLog 'USERLOG','" & txtUserID.text & "','PASSWORD RESET','" & mUserID & "'"
            MsgBox "Password has been reset to default. The Default password is 123", vbInformation + vbOKOnly, "Password Reset Successful"
        End If
    End With
 

        Set delrs = myConnection.Execute("delete from tblabUserSettings where UserID = '" & txtUserID.text & "'")
    
        For IntSetting = 1 To msfEdit.Rows - 1

            Set SecID2 = myConnection.Execute("select SECTIONID, SECTIONCODE from tbLabSection where SECTIONCODE = '" & msfEdit.TextMatrix(IntSetting, 0) & "' ")
                If SecID2.RecordCount > 0 Then msfEdit.TextMatrix(IntSetting, 4) = SecID2!SectionID
            Set UpdateLabSetting = myConnection.Execute("insert into tbLabUserSettings (UserID, SectionID, SortOrder, ViewOnly, InstrumentTemplate) values ('" & txtUserID.text & "', '" & msfEdit.TextMatrix(IntSetting, 4) & "', '" & msfEdit.TextMatrix(IntSetting, 1) & "', '" & IIf(msfEdit.TextMatrix(IntSetting, 2) = "¨", 0, 1) & "', '" & msfEdit.TextMatrix(IntSetting, 3) & "')")

        Next IntSetting

    LoadUsers
    ClearItems
    cmdLabClear_Click
    IDno
    fraBody(0).enabled = True
    cmdAdd.Caption = "Add"
    cmdClear.Visible = False
    cmdCancel.enabled = False
    cmdClose.Cancel = True
End If
    cmdResetPassword.Visible = False
    ResetPassword = False
End Sub

Private Sub cmdCancel_Click()
Dim I As Integer
    ClearItems
    cmdAdd.Caption = "Add"
    cmdCancel.enabled = False
    cmdClear.Visible = False
    cmdClose.Cancel = True
    fraBody(0).enabled = True
    cmdResetPassword.Visible = True
    ResetPassword = False
    cmdLabClear_Click
End Sub

Private Sub cmdClear_Click()
    If myStream.State = adStateOpen Then myStream.Close
    picSignature.Picture = Nothing
    picSignature.ToolTipText = ""
    cmdClear.Visible = False
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDel_Click()
Dim intView As Integer
cboSection.Visible = False
cboInstrument.Visible = False
txtEdit.Visible = False

With msfEdit
    If .Rows = 2 Then
            .Rows = .Rows
            .Clear
            .TextMatrix(0, 0) = "Section"
                For intView = 1 To .Rows - 1
                    .Col = 2
                    .row = intView
                    .CellFontName = "Wingdings"
                    .CellAlignment = 3
                    .CellFontSize = 12
                    .TextMatrix(intView, 2) = "¨"
                Next intView
            .TextMatrix(0, 1) = "Sort"
            .TextMatrix(0, 2) = "View Only"
            .TextMatrix(0, 3) = "Instrument"
            .TextMatrix(0, 4) = "SectionID"
            .ColWidth(0) = 1550
            .ColWidth(1) = 800
            .ColWidth(2) = 800
            .ColWidth(3) = 1580
            .ColWidth(4) = 0
            .RowHeight(-1) = 320
            .ColAlignmentFixed = 3
    Else
            .Rows = .Rows - 1
End If
End With
End Sub

Private Sub cmdLabClear_Click()
Dim intView As Integer
msfEdit.Clear
With msfEdit
    .Rows = 2
    For intView = 1 To .Rows - 1
        .TextMatrix(0, 0) = "Section"
        .TextMatrix(0, 1) = "Sort"
        .TextMatrix(0, 2) = "View Only"
        .TextMatrix(0, 3) = "Instrument"
        .TextMatrix(0, 4) = "SectionID"
        
        .ColWidth(0) = 1550
        .ColWidth(1) = 800
        .ColWidth(2) = 800
        .ColWidth(3) = 1580
        .ColWidth(4) = 0
        .RowHeight(-1) = 320
        .ColAlignmentFixed = 3
        
        .Col = 2
        .row = intView
        .CellFontName = "Wingdings"
        .CellAlignment = 3
        .CellFontSize = 12
        .TextMatrix(intView, 2) = "¨"
    Next intView
End With
End Sub

Private Sub cmdNew_Click()
With msfEdit
    .Rows = .Rows + 1
    section
End With
End Sub

Private Sub cmdResetPassword_Click()
    ResetPassword = True
    cmdResetPassword.enabled = False
End Sub

Private Sub cmdSaveSettings_Click()
    SaveSettings
End Sub

Private Sub Form_Load()
    setFormColors Me
    IndexLookup = False
    BackwardCompat = False
    UserLogin
    If Len(Trim(mUserID)) > 0 Then
        LoadUsers
        ClearItems
        SetGrid
        cmdClear.Visible = False
        OpenSettings
        chkAddUser.enabled = False
        chkAllowPrint.enabled = False
        With cboRights
            .AddItem ""
            Select Case mUserrights
                Case 1
                    .AddItem "1 - LMS Admin"
                    .AddItem "2 - Admin/User"
                    .AddItem "3 - Encoder"
                    .AddItem "4 - Reception"
                    .AddItem "5 - Guest"
                Case 2
                    .AddItem "2 - Admin/User"
                    .AddItem "3 - Encoder"
                    .AddItem "4 - Reception"
                    .AddItem "5 - Guest"
                Case 3
                    .AddItem "3 - Encoder"
                    .AddItem "4 - Reception"
                    .AddItem "5 - Guest"
                Case 4
                    .AddItem "4 - Reception"
                    .AddItem "5 - Guest"
                Case 5
                    .AddItem "5 - Guest"
            End Select
            .ListIndex = 0
        End With
        ResetPassword = False
        section
        IDno
        If mUserrights = 1 Then
            fraBody(1).enabled = True
        Else
            fraBody(1).enabled = False
        End If
        If mUserrights = 2 And mUserCanAdd = 0 Then
            MsgBox "Sorry, you are not allowed to Add or Edit User Accounts.", vbOKOnly + vbInformation, "User Policy Error"
            Unload Me
        End If
    Else
        Unload Me
    End If
End Sub

Private Sub UserLogin()
Dim cForms As New ClassForms
Dim rstTemp As ADODB.Recordset
mUserID = cForms.showLogin(True, , False, False, False, mUserName)
If Len(Trim(mUserID)) > 0 Then
    Set rstTemp = myConnection.Execute("Select UserRights, UserCanAdd from tblabusers where userid = '" & mUserID & "'")
    If rstTemp.RecordCount > 0 Then
        If Val(rstTemp.Fields("UserRights").Value & "") <> 1 Then
            mUserrights = Val(rstTemp.Fields("UserRights").Value & "")
            mUserCanAdd = Val(rstTemp.Fields("UserCanAdd").Value & "")
        End If
    End If
End If
End Sub

Private Sub sectionCode()
Dim rs As ADODB.Recordset
Dim ctr As Integer
Dim hasSection As Boolean
hasSection = False
cboSection.Clear
'Set rs = myConnection.Execute("exec sp_Getsection")
Set rs = myConnection.Execute("exec sp_Getsection")
If rs.RecordCount > 0 Then
Do Until rs.EOF
    For ctr = 1 To msfEdit.Rows - 1
        If msfEdit.TextMatrix(ctr, 0) = rs.Fields("SectionCode").Value Then
            hasSection = True
            Exit For
        End If
    Next ctr
    If Not hasSection Then
        cboSection.AddItem rs.Fields("SectionCode").Value
    Else
        hasSection = False
    End If
rs.MoveNext
Loop
End If
End Sub
Private Sub IDno()
Dim lastrs As ADODB.Recordset
Set lastrs = myConnection.Execute("select max(UserID) from tbLabUsers")
Set flxSum.Recordset = lastrs
lblID.Caption = Val(flxSum) + 1
End Sub
Private Sub section()
Dim intView As Integer
With msfEdit

    For intView = 1 To .Rows - 1
    
     If .TextMatrix(intView, 2) = "False" Then
        .Col = 2
        .row = intView
        .CellFontName = "Wingdings"
        .CellAlignment = 3
        .CellFontSize = 12
        .TextMatrix(intView, 2) = "¨"
        ElseIf .TextMatrix(intView, 2) = "True" Then
        .Col = 2
        .row = intView
        .CellFontName = "Wingdings"
        .CellAlignment = 3
        .CellFontSize = 12
        .TextMatrix(intView, 2) = "þ"
        Else
        .Col = 2
        .row = intView
        .CellFontName = "Wingdings"
        .CellAlignment = 3
        .CellFontSize = 12
        .TextMatrix(intView, 2) = "¨"
        
      End If
        .TextMatrix(0, 0) = "Section"
        .TextMatrix(0, 1) = "Sort"
        .TextMatrix(0, 2) = "View Only"
        .TextMatrix(0, 3) = "Instrument"
        .TextMatrix(0, 4) = "SectionID"
        
        .ColWidth(0) = 1550
        .ColWidth(1) = 800
        .ColWidth(2) = 800
        .ColWidth(3) = 1580
        .ColWidth(4) = 0
        .RowHeight(-1) = 320
        .ColAlignmentFixed = 3
        .CellAlignment = 3
    Next intView
.CellAlignment = 3
End With
End Sub

Private Sub LoadUsers()
Dim rstTemp As ADODB.Recordset
ClearItems
Set rstTemp = myConnection.Execute("Select * from tbLabUsers where userrights >= " & mUserrights & " Order by UserFname")
If rstTemp.RecordCount > 0 Then
    msfgResult.Visible = True
Else
    msfgResult.Visible = False
End If
With msfgResult
    Set .DataSource = rstTemp
End With
End Sub

Private Sub showInstrument()
With msfEdit
    Dim rs As ADODB.Recordset
    Set rs = myConnection.Execute("select * from tblabInstruments where SectionCode = '" & .TextMatrix(.row, 0) & "'")
    cboInstrument.Clear
        Do Until rs.EOF
            cboInstrument.AddItem rs!InstrumentID
            rs.MoveNext
        Loop
End With
End Sub

Private Sub msfEdit_Click()
Dim rs As ADODB.Recordset
With msfEdit
    Set rs = myConnection.Execute("select * from tblabInstruments where SectionCode = '" & .TextMatrix(.row, 0) & "'")
    cboInstrument.Clear
    Do Until rs.EOF
        cboInstrument.AddItem rs!InstrumentID
        rs.MoveNext
    Loop
    Set rs = myConnection.Execute("select * from tblabInstruments where SectionCode = '" & .TextMatrix(.row, 0) & "'")
    Do Until rs.EOF
        cboInstrument.AddItem rs!InstrumentID
        rs.MoveNext
    Loop
    
    If .Col = 0 Then
        .row = .row
            sectionCode
            cboSection.Visible = True
            cboSection.Move .CellLeft + .Left, .CellTop + .Top, .CellWidth
            txtEdit.Visible = False
            cboInstrument.Visible = False
            cboSection.AddItem .TextMatrix(.row, 0)
            cboSection.ListIndex = findCboIndex(cboSection, .TextMatrix(.row, 0))
    ElseIf .Col = 2 Then
        .row = .row
            txtEdit.Visible = False
            cboSection.Visible = False
            cboInstrument.Visible = False
            checkbox
    ElseIf .Col = 1 Then
        .row = .row
            txtEdit.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth - 10, .CellHeight - 10
            cboSection.Visible = False
            txtEdit.Visible = True
            cboInstrument.Visible = False
            txtEdit.text = .TextMatrix(.row, .Col)
    ElseIf .Col = 3 Then
        .row = .row
        If BackwardCompat Then
            cboInstrument.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
            cboSection.Visible = False
            txtEdit.Visible = False
            cboInstrument.Visible = True
            showInstrument
            If Len(Trim(.TextMatrix(.row, 3))) > 0 And cboInstrument.ListCount > 0 Then
                cboInstrument.ListIndex = findCboIndex(cboInstrument, .TextMatrix(.row, 3))
            End If
        Else
            cboSection.Visible = False
            txtEdit.Visible = False
            cboInstrument.Visible = False
        End If
    End If
    
End With
End Sub

Private Sub msfEdit_DblClick()
If BackwardCompat = False Then
    BackwardCompat = True
    MsgBox "Backward Compatibility has been turned ON."
Else
    BackwardCompat = False
    MsgBox "Backward Compatibility has been turned OFF."
End If
End Sub

Private Sub msfEdit_LeaveCell()
cboInstrument.Visible = False
cboSection.Visible = False
txtEdit.Visible = False
End Sub

Private Sub msfgResult_DblClick()
    fraBody(0).enabled = False
    cmdCancel.enabled = True
    cmdCancel.Cancel = True
    cmdAdd.Caption = "Update"
    cmdAdd.enabled = True
    cmdResetPassword.Visible = True
    cmdResetPassword.enabled = True
    OpenItems Trim(msfgResult.TextMatrix(msfgResult.row, 1))
    If Len(picSignature.ToolTipText) > 0 Then cmdClear.Visible = True
    cboInstrument.Visible = False
    cboSection.Visible = False
    txtEdit.Visible = False
    msfEditUpdate
End Sub

Private Sub msfEditUpdate()
Dim rs As ADODB.Recordset
Dim rs2 As ADODB.Recordset
Dim I As Integer
Dim intView As Integer
Set rs = myConnection.Execute("select SectionID, SortOrder,ViewOnly, InstrumentTemplate, UserID from tbLabUserSettings where UserID = '" & txtUserID.text & "' order by sortorder")
With msfEdit

    If rs.EOF = False Then
        Set msfEdit.Recordset = rs
        Set .Recordset = rs
        section
             For I = 1 To rs.RecordCount
                 Set rs2 = myConnection.Execute("select SECTIONID, SECTIONCODE from tbLabSection where SECTIONID = '" & msfEdit.TextMatrix(I, 0) & "'")
                 If rs2.RecordCount > 0 Then
                    If .TextMatrix(I, 0) = rs2!SectionID Then
                        .TextMatrix(I, 0) = rs2!sectionCode
                    End If
                End If
             Next I
    Else
        If .Rows = 2 Then
            .Rows = .Rows
            .Clear
            .TextMatrix(0, 0) = "Section"
                    For intView = 1 To .Rows - 1
                        .Col = 2
                        .row = intView
                        .CellFontName = "Wingdings"
                        .CellAlignment = 3
                        .CellFontSize = 12
                        .TextMatrix(intView, 2) = "¨"
                    Next intView
            
                    .TextMatrix(0, 1) = "Sort"
                    .TextMatrix(0, 2) = "View Only"
                    .TextMatrix(0, 3) = "Instrument"
                    .TextMatrix(0, 4) = "SectionID"
                    
                    .ColWidth(0) = 1550
                    .ColWidth(1) = 800
                    .ColWidth(2) = 800
                    .ColWidth(3) = 1580
                    .ColWidth(4) = 0
                    .RowHeight(-1) = 320
                    .ColAlignmentFixed = 3
        Else
            .Rows = .Rows - 1
        End If
 
    End If
End With

End Sub


Private Sub checkbox()
With msfEdit

If .MouseCol = 2 Then
        If .TextMatrix(.row, 2) = "¨" Then
            .TextMatrix(.row, 2) = "þ"
        Else
            .TextMatrix(.row, 2) = "¨"
        End If
    
End If

End With
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then msfgResult_DblClick
End Sub

Private Sub picSignature_DblClick()
On Error GoTo errFound
    With CommonDialog1
        .DefaultExt = "png"
        .ShowOpen
        picSignature.ToolTipText = .Filename
    End With
    If Len(Trim(picSignature.ToolTipText)) > 0 Then
        picSignature.Picture = LoadPicture(picSignature.ToolTipText, vbLPCustom, , 2205, 4665)
        cmdClear.Visible = True
    End If
errFound:
    If Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & "MODULE: FrmAddUsers(PicSignature_DblClick)"
        Err.Clear
        picSignature.ToolTipText = ""
    End If
End Sub

Private Sub InsertPictureInRichTextBox(RTB As RichTextBox, Picture As StdPicture)
    Clipboard.Clear
    Clipboard.SetData Picture
    SendMessage RTB.hWnd, &H302, 0, 0
'    Clipboard.Clear
    
End Sub

Private Sub txtcPassword_Change()
    ValidateValues
End Sub

Private Sub txtcPassword_GotFocus()
    highLight
End Sub

Private Sub txtcPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtDisplayName_GotFocus()
    highLight
End Sub

Private Sub txtDisplayName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtEdit_Change()
With msfEdit
.TextMatrix(.row, .Col) = txtEdit.text


End With

End Sub

Private Sub txtfName_Change()
txtDisplayName.text = txtfName.text & " " & txtmName.text & " " & txtLname.text
End Sub

Private Sub txtfName_GotFocus()
    highLight
End Sub

Private Sub txtfName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtfName_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtLname_Change()
    txtDisplayName.text = txtfName.text & " " & txtmName.text & " " & txtLname.text
End Sub

Private Sub txtLname_GotFocus()
    highLight
End Sub

Private Sub txtLname_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtLname_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtmName_Change()
txtDisplayName.text = txtfName.text & " " & txtmName.text & " " & txtLname.text
End Sub

Private Sub txtmName_GotFocus()
    highLight
End Sub

Private Sub txtmName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtmName_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub txtPassword_Change()
    txtcPassword.text = ""
    ValidateValues
End Sub

Private Sub ValidateValues()
    If Len(txtuserName.text) >= 3 Then
        cmdAdd.enabled = True
    Else
        cmdAdd.enabled = False
    End If
End Sub

Private Sub txtPassword_GotFocus()
    highLight
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub


Private Sub txtuserName_Change()
    ValidateValues
End Sub

Private Sub txtuserName_GotFocus()
    highLight
End Sub

Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtUserName_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub ClearItems()
    txtUserID.text = "<AUTO>"
    txtfName.text = ""
    txtLname.text = ""
    txtmName.text = ""
    txtuserName.text = ""
    txtDisplayName.text = ""
    txtPassword.text = ""
    txtcPassword.text = ""
    txtRegNo.text = ""
    txtRegValidity.text = ""
    chkAddUser.Value = 0
    chkAddUser.enabled = False
    If cboRights.ListCount > 0 Then cboRights.ListIndex = 0
    cboSection.Visible = False
    cboInstrument.Visible = False
    cmdResetPassword.enabled = False
    txtuserName.enabled = True
    Set picSignature.Picture = Nothing
    picSignature.ToolTipText = ""
    chkReleasing.Value = 0
    chkReleasing.enabled = False
    txtHostLinkID.text = ""
End Sub

Private Sub getSignature()
If myStream.State = adStateOpen Then myStream.Close
With myStream
    .Type = adTypeBinary
    .Open
    .LoadFromFile picSignature.ToolTipText
End With
End Sub

Private Sub loadSignature(myID As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tblabusers where USERID = '" & Trim(myID) & "'")
If rstTemp.RecordCount > 0 Then
    If Len(rstTemp.Fields("Signature").Value) > 0 Then
        If myStream.State = adStateOpen Then myStream.Close
        With myStream
            .Type = adTypeBinary
            .Open
            .Write rstTemp.Fields("Signature").Value
            .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & myID & ".lms", adSaveCreateOverWrite
            picSignature.ToolTipText = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & myID & ".lms"
        End With
        picSignature.Picture = LoadPicture(picSignature.ToolTipText, vbLPCustom, , 2205, 4665)
    End If
    txtUserID.text = myID
    txtfName.text = rstTemp.Fields("UserFname").Value
    txtLname.text = rstTemp.Fields("UserLname").Value
    txtmName.text = rstTemp.Fields("UserMname").Value
    txtuserName.text = rstTemp.Fields("UserName").Value
    txtDisplayName.text = rstTemp.Fields("UserDisplay").Value
    myPassword = rstTemp.Fields("UserPassword").Value
    txtRegNo.text = rstTemp.Fields("UserLicenseNo").Value & ""
    txtRegValidity.text = rstTemp.Fields("UserLicenseValidity").Value & ""
'    txtcPassword.Text = rstTemp.Fields("UserPassword").Value
    cboRights.ListIndex = findCboIndex(cboRights, Trim(rstTemp.Fields("UserRights").Value), , 1)
    If Left(cboRights.text, 1) = "2" Or Left(cboRights.text, 1) = "1" Or cboRights.text = "" Then
        chkAllowPrint.enabled = False
        chkAllowPrint.Value = 1
    Else
        chkAllowPrint.enabled = True
        chkAllowPrint.Value = IIf(Trim(rstTemp.Fields("UserAllowPrint").Value & "") = "1", 1, 0)
    End If
    chkAddUser.Value = IIf(Trim(rstTemp.Fields("UserCanAdd").Value & "") = "1", 1, 0)
    chkReleasing.Value = IIf(Trim(rstTemp.Fields("UserCanRelease").Value & "") = "1", 1, 0)
    txtHostLinkID.text = rstTemp.Fields("HISLinkID").Value & ""
    cmdResetPassword.enabled = True
    If mUserrights <> 1 Then
        txtuserName.enabled = False
    Else
        txtuserName.enabled = True
    End If
End If
End Sub

Private Sub OpenItems(myID As String)
    loadSignature myID
End Sub

Private Sub SetGrid()
With msfgResult
    .ColWidth(0) = 0
    .ColWidth(1) = 1000
    .ColWidth(2) = 2000
    .ColWidth(3) = 0
    .ColWidth(4) = 0
    .ColWidth(5) = 3500
    .ColWidth(6) = 2300
    .ColWidth(7) = 2300
    .ColWidth(8) = 2300
End With
End Sub

Private Sub OpenSettings()
Dim mShowLogin, mLockTime, mChangeName As String
mShowLogin = "0"
mLockTime = "30"
mChangeName = "0"
Set rstSettings = myConnection.Execute("Select * from tblabsettings where SetCategory = 'Default' and Instrumentid = '" & InstrumentID & "'")
With rstSettings
    .Filter = "SetName = 'SHOWLOGIN'"
    If .RecordCount = 0 Then
        myConnection.Execute "Insert into tblabsettings (InstrumentID,SetName, SetValues, SetCategory) values ('" & InstrumentID & "','SHOWLOGIN','" & mShowLogin & "','Default')"
    Else
        .MoveFirst
        mShowLogin = .Fields("setvalues").Value
    End If
    .Filter = "SetName = 'LOCKTIMEOUT'"
    If .RecordCount = 0 Then
        myConnection.Execute "Insert into tblabsettings (InstrumentID,SetName, SetValues, SetCategory) values ('" & InstrumentID & "','LOCKTIMEOUT','" & mLockTime & "','Default')"
    Else
        .MoveFirst
        mLockTime = .Fields("setvalues").Value
    End If
    .Filter = "SetName = 'CHANGEDISPLAY'"
    If .RecordCount = 0 Then
        myConnection.Execute "Insert into tblabsettings (InstrumentID,SetName, SetValues, SetCategory) values ('" & InstrumentID & "','CHANGEDISPLAY','" & mChangeName & "','Default')"
    Else
        .MoveFirst
        mChangeName = .Fields("setvalues").Value
    End If
End With

chkEnableLogin.Value = Val(mShowLogin)
txtLockTimer.text = mLockTime
chkChangeName.Value = Val(mChangeName)
End Sub

Private Sub SaveSettings()
Dim mShowLogin, mLockTime, mChangeName As String
mShowLogin = chkEnableLogin.Value
mLockTime = txtLockTimer.text
mChangeName = chkChangeName.Value
myConnection.Execute "Update tblabsettings set SetValues = '" & mShowLogin & "' where SetCategory = 'Default' and InstrumentID = '" & InstrumentID & "' and SetName = 'SHOWLOGIN'"
myConnection.Execute "Update tblabsettings set SetValues = '" & mLockTime & "' where SetCategory = 'Default' and InstrumentID = '" & InstrumentID & "' and SetName = 'LOCKTIMEOUT'"
myConnection.Execute "Update tblabsettings set SetValues = '" & mChangeName & "' where SetCategory = 'Default' and InstrumentID = '" & InstrumentID & "' and SetName = 'CHANGEDISPLAY'"
MsgBox "Settings has been Successfully saved.", vbOKOnly + vbInformation
End Sub

Public Property Let wUserRights(ByVal vNewValue As Integer)
    mUserrights = vNewValue
End Property

Private Function GetCanAddValue() As String
If chkAddUser.Value = 1 Then
    GetCanAddValue = "1"
Else
    GetCanAddValue = "0"
End If
End Function

Private Function GetAllowPrint() As String
If chkAllowPrint.Value = 1 Then
    GetAllowPrint = "1"
Else
    GetAllowPrint = "0"
End If
End Function

Private Function GetReleasing() As String
If chkReleasing.Value = 1 Then
    GetReleasing = "1"
Else
    GetReleasing = "0"
End If
End Function

Public Property Let wCurrentUser(ByVal vNewValue As String)
    mUserName = vNewValue
End Property

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String, Optional mSetFocus As Boolean = False, Optional StringLen As Integer = 0) As Integer
Dim ctr As Integer
Dim myText As String
IndexLookup = True
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If StringLen > 0 Then
            myText = Mid(.text, 1, StringLen)
        Else
            myText = .text
        End If
        If myText = texttofind Then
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
IndexLookup = False
End Function

