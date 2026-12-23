VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "VITROS 350"
   ClientHeight    =   2265
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   6510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2265
   ScaleWidth      =   6510
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtACKTimeout 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      TabIndex        =   9
      Top             =   1320
      Width           =   1185
   End
   Begin VB.CheckBox chkRecvNAK 
      Appearance      =   0  'Flat
      Caption         =   "Analyzer Download Solicitation (NAK)"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   90
      TabIndex        =   7
      Top             =   990
      Width           =   2955
   End
   Begin MSComDlg.CommonDialog cmdialog 
      Left            =   810
      Top             =   1740
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   5370
      TabIndex        =   3
      Top             =   1770
      Width           =   1005
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save"
      Height          =   375
      Left            =   4290
      TabIndex        =   2
      Top             =   1770
      Width           =   1005
   End
   Begin VB.CheckBox chkSaveToFile 
      Appearance      =   0  'Flat
      Caption         =   "Save Analyzer message to file"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   2685
   End
   Begin VB.Frame fraSaveToFile 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   645
      Left            =   90
      TabIndex        =   1
      Top             =   270
      Width           =   6285
      Begin VB.TextBox txtFileDirectory 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   1110
         TabIndex        =   5
         Top             =   180
         Width           =   5115
      End
      Begin VB.CommandButton cmdWinDir 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5610
         TabIndex        =   6
         Top             =   180
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "File Directory:"
         Height          =   195
         Left            =   90
         TabIndex        =   4
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Label Label2 
      Caption         =   "Acknowledge Timeout:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1350
      Width           =   1875
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub chkSaveToFile_Click()
    If chkSaveToFile.Value = 1 Then
        fraSaveToFile.Enabled = True
    Else
        fraSaveToFile.Enabled = False
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
    If chkSaveToFile.Value = 1 And Len(Trim(txtFileDirectory.Text)) > 0 Then
        If Len(Dir$(Trim(txtFileDirectory.Text), vbDirectory)) > 0 Then
            SaveSetting App.Title, "Settings", "MsgSaveToFile", Trim(CStr(chkSaveToFile.Value))
            SaveSetting App.Title, "Settings", "MsgFileDir", Trim(txtFileDirectory.Text)
        Else
            MsgBox "Invalid direcotry", vbInformation + vbOKOnly, "LMS"
            Exit Sub
        End If
    Else
        SaveSetting App.Title, "Settings", "MsgSaveToFile", Trim(CStr(chkSaveToFile.Value))
        SaveSetting App.Title, "Settings", "MsgFileDir", Trim(txtFileDirectory.Text)
        'MsgBox "Please specify directory of file to be saved", vbOKOnly + vbInformation, "LMS"
        'Exit Sub
    End If
    SaveSetting App.Title, "Settings", "NAKZero", Trim(CStr(chkRecvNAK.Value))
    SaveSetting App.Title, "Settings", "ACKTimeOut", Val(txtACKTimeout.Text)
    
    Unload Me
End Sub

Private Sub cmdWinDir_Click()
    cmdialog.ShowSave
    txtFileDirectory.Text = cmdialog.FileName
End Sub

Private Sub Form_Load()
    cmdialog.Filter = "Folder ()| *."
    cmdialog.FileName = "abcdefg0912341.txt"
    cmdialog.Flags = 2
    
    chkSaveToFile.Value = Val(GetSetting(App.Title, "Settings", "MsgSaveToFile", "0"))
    txtFileDirectory.Text = GetSetting(App.Title, "Settings", "MsgFileDir", "")
    chkRecvNAK.Value = Val(GetSetting(App.Title, "Settings", "NAKZero", "0"))
    txtACKTimeout.Text = Val(GetSetting(App.Title, "Settings", "ACKTimeOut", ""))
    
End Sub

Private Sub txtACKTimeout_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= 49 And KeyAscii <= 57) Or keyascci <> 8 Then
        KeyAscii = 0
    End If
End Sub
