VERSION 5.00
Begin VB.Form frmChangePassword 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Change License Details and Password"
   ClientHeight    =   3840
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   5475
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3840
   ScaleWidth      =   5475
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdUpdateLicense 
      Caption         =   "Update License Details"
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
      Left            =   3300
      TabIndex        =   2
      Top             =   1170
      Width           =   2025
   End
   Begin VB.TextBox txtRegNo 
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
      Left            =   2100
      TabIndex        =   0
      Top             =   360
      Width           =   3255
   End
   Begin VB.TextBox txtRegValidity 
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
      Left            =   2100
      TabIndex        =   1
      Top             =   750
      Width           =   3255
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "Change Password"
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
      Height          =   375
      Left            =   3630
      TabIndex        =   6
      Top             =   3270
      Width           =   1695
   End
   Begin VB.CommandButton cmdCancel 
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
      Left            =   180
      TabIndex        =   7
      Top             =   3270
      Width           =   1215
   End
   Begin VB.TextBox txtCNPassword 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   8.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2070
      PasswordChar    =   "="
      TabIndex        =   5
      Top             =   2760
      Width           =   3285
   End
   Begin VB.TextBox txtNPassword 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   8.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2070
      PasswordChar    =   "="
      TabIndex        =   4
      Top             =   2340
      Width           =   3285
   End
   Begin VB.TextBox txtPassword 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   8.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2070
      PasswordChar    =   "="
      TabIndex        =   3
      Top             =   1920
      Width           =   3285
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHANGE PASSWORD"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   120
      TabIndex        =   14
      Top             =   1620
      Width           =   2535
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CHANGE LICENSE DETAILS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   120
      TabIndex        =   13
      Top             =   60
      Width           =   3270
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
      Left            =   750
      TabIndex        =   12
      Top             =   390
      Width           =   1245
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
      Left            =   750
      TabIndex        =   11
      Top             =   780
      Width           =   1485
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Confirm New Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   270
      TabIndex        =   10
      Top             =   2850
      Width           =   1740
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "New Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   870
      TabIndex        =   9
      Top             =   2460
      Width           =   1140
   End
   Begin VB.Label lblText 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Current Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   690
      TabIndex        =   8
      Top             =   2010
      Width           =   1335
   End
End
Attribute VB_Name = "frmChangePassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CurrLicenseDate As String
Private CurrLicenseNum As String

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Function getPassword() As String
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tbLabUsers where UserID = '" & UserID & "'")
If rstTemp.RecordCount = 1 Then
    rstTemp.MoveFirst
    getPassword = Blowfish.DecryptString(rstTemp.Fields("UserPassword").Value, myKey, True)
Else
    getPassword = ""
End If
End Function

Private Function ValidatePassword() As Boolean
If txtNPassword.Text = txtCNPassword.Text And txtPassword.Text = getPassword And Len(txtNPassword.Text) >= 3 Then
    ValidatePassword = True
Else
    ValidatePassword = False
End If
End Function

Private Sub SaveNewPassword()
    myConnection.Execute "Update tblabusers set UserPassword = '" & Blowfish.EncryptString(txtNPassword.Text, myKey, True) & "' where UserID = '" & UserID & "'"
    myConnection.Execute "sp_SaveLog 'USERLOG','" & UserID & "','CHANGED PASSWORD','" & UserID & "'"
    MsgBox "Password has been successfully saved.", vbOKOnly + vbInformation, "Change Password"
End Sub

Private Sub cmdOK_Click()
    SaveNewPassword
    Unload Me
End Sub

Private Sub cmdUpdateLicense_Click()
If MsgBox("Are you sure you want to update your License details?", vbQuestion + vbYesNo, "Update License") = vbYes Then
    myConnection.Execute "Update tblabusers set UserLicenseNo = '" & txtRegNo.Text & "', UserLicenseValidity = '" & txtRegValidity.Text & "' where UserID = '" & UserID & "'"
    myConnection.Execute "sp_SaveLog 'USERLOG','" & UserID & "','LicenseNum=" & CurrLicenseNum & ", LicenseDate=" & CurrLicenseDate & "','" & UserID & "'"
    MsgBox "License Details has been successfully updated.", vbOKOnly + vbInformation, "License Details"
End If
End Sub

Private Sub Form_Load()
    If Len(Trim(UserID)) = 0 Then Unload Me
    cmdOK.Enabled = False
    LoadLicense
End Sub

Private Sub txtCNPassword_Change()
    cmdOK.Enabled = ValidatePassword
End Sub

Private Sub txtCNPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtNPassword_Change()
    cmdOK.Enabled = ValidatePassword
End Sub

Private Sub txtNPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtPassword_Change()
    cmdOK.Enabled = ValidatePassword
End Sub

Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub LoadLicense()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tbLabUsers where UserID = '" & UserID & "'")
If rstTemp.RecordCount = 1 Then
    rstTemp.MoveFirst
    txtRegNo.Text = rstTemp.Fields("UserLicenseNo").Value & ""
    txtRegValidity.Text = rstTemp.Fields("UserLicenseValidity").Value & ""
    CurrLicenseNum = rstTemp.Fields("UserLicenseNo").Value & ""
    CurrLicenseDate = rstTemp.Fields("UserLicenseValidity").Value & ""
Else
    txtRegNo.Text = ""
    txtRegValidity.Text = ""
    CurrLicenseNum = ""
    CurrLicenseDate = ""
End If
End Sub
