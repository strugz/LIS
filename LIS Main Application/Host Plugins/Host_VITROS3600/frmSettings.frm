VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_VITROS3600"
   ClientHeight    =   2535
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4065
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2535
   ScaleWidth      =   4065
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraDownload 
      Appearance      =   0  'Flat
      Caption         =   "Download Result"
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   15
      TabIndex        =   1
      Top             =   45
      Width           =   4035
      Begin VB.TextBox txtResultTxtLoc 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   1350
         TabIndex        =   10
         Top             =   780
         Width           =   2550
      End
      Begin VB.ComboBox cmbACKInterval 
         Enabled         =   0   'False
         Height          =   315
         ItemData        =   "frmSettings.frx":0000
         Left            =   2880
         List            =   "frmSettings.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   240
         Width           =   645
      End
      Begin VB.CheckBox chkDelayACK 
         Appearance      =   0  'Flat
         Caption         =   "Delay reply ACK"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   135
         TabIndex        =   7
         Top             =   270
         Width           =   1470
      End
      Begin VB.CheckBox chkWriteResultToTxt 
         Appearance      =   0  'Flat
         Caption         =   "Write Result message to text"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   135
         TabIndex        =   6
         Top             =   525
         Width           =   2820
      End
      Begin VB.Label Label3 
         Caption         =   "Text Location:"
         Height          =   195
         Left            =   300
         TabIndex        =   11
         Top             =   810
         Width           =   1020
      End
      Begin VB.Label Label2 
         Caption         =   "Delay Interval:"
         Height          =   240
         Left            =   1830
         TabIndex        =   8
         Top             =   270
         Width           =   1125
      End
   End
   Begin VB.Frame fraUpload 
      Appearance      =   0  'Flat
      Caption         =   "Upload Order"
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   15
      TabIndex        =   0
      Top             =   1290
      Width           =   4035
      Begin VB.TextBox txtWorklistTxtLoc 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   330
         Left            =   1350
         TabIndex        =   5
         Top             =   795
         Width           =   2550
      End
      Begin VB.CheckBox chkWriteOrderToTxt 
         Appearance      =   0  'Flat
         Caption         =   "Write Order Request/Worklist message to text"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   135
         TabIndex        =   3
         Top             =   540
         Width           =   3840
      End
      Begin VB.CheckBox chkProcessRequest 
         Appearance      =   0  'Flat
         Caption         =   "Process Order Request/Worklist in one message"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   135
         TabIndex        =   2
         Top             =   285
         Width           =   3840
      End
      Begin VB.Label Label1 
         Caption         =   "Text Location:"
         Height          =   195
         Left            =   300
         TabIndex        =   4
         Top             =   840
         Width           =   1020
      End
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkDelayACK_Click()
    SaveSetting App.Title, "Settings", "EnableDelayACK", Trim(CStr(chkDelayACK.Value))
    If chkDelayACK.Value = 1 Then
        cmbACKInterval.Enabled = True
    Else
        cmbACKInterval.Enabled = False
    End If
End Sub

Private Sub chkProcessRequest_Click()
    SaveSetting App.Title, "Settings", "CheckProcReq", Trim(CStr(chkProcessRequest.Value))
End Sub

Private Sub chkWriteOrderToTxt_Click()
    SaveSetting App.Title, "Settings", "WriteOrderToTxt", Trim(CStr(chkWriteOrderToTxt.Value))
    If chkWriteOrderToTxt.Value = 1 Then
        txtWorklistTxtLoc.Enabled = True
    Else
        txtWorklistTxtLoc.Enabled = False
    End If
End Sub

Private Sub chkWriteResultToTxt_Click()
    SaveSetting App.Title, "Settings", "WriteResultToTxt", Trim(CStr(Me.chkWriteResultToTxt.Value))
    If chkWriteResultToTxt.Value = 1 Then
        txtResultTxtLoc.Enabled = True
    Else
        txtResultTxtLoc.Enabled = False
    End If
End Sub


Private Sub Form_Load()
    chkDelayACK.Value = Val(GetSetting(App.Title, "Settings", "EnableDelayACK", "0"))
    cmbACKInterval.Text = GetSetting(App.Title, "Settings", "IntervalDelayACK", "2")
    chkWriteResultToTxt.Value = Val(GetSetting(App.Title, "Settings", "WriteResultToTxt", "0"))
    txtResultTxtLoc.Text = GetSetting(App.Title, "Settings", "ResultTxtLoc", "")
    chkProcessRequest.Value = Val(GetSetting(App.Title, "Settings", "CheckProcReq", "0"))
    chkWriteOrderToTxt.Value = Val(GetSetting(App.Title, "Settings", "WriteOrderToTxt", "0"))
    txtWorklistTxtLoc.Text = GetSetting(App.Title, "Settings", "WorklistTxtLoc", "")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If chkDelayACK.Value = 1 Then
        SaveSetting App.Title, "Settings", "IntervalDelayACK", cmbACKInterval.Text
    End If
    If chkWriteResultToTxt.Value = 1 Then
        If Len(Trim(txtResultTxtLoc.Text)) > 0 Then
            If Len(Dir(Trim(txtResultTxtLoc.Text), vbDirectory)) = 0 Then
                MsgBox "Invalid Result Text Location", vbOKOnly + vbInformation, "VITROS3600"
                Cancel = 1
            Else
                SaveSetting App.Title, "Settings", "ResultTxtLoc", txtResultTxtLoc.Text
                Cancel = 0
            End If
        Else
            SaveSetting App.Title, "Settings", "WriteResultToTxt", "0"
        End If
    End If
    
    If chkWriteOrderToTxt.Value = 1 And Cancel = 0 Then
        If Len(Trim(txtWorklistTxtLoc.Text)) > 0 Then
            If Len(Dir(Trim(txtWorklistTxtLoc.Text), vbDirectory)) = 0 Then
                MsgBox "Invalid Worklist Text Location", vbOKOnly + vbInformation, "VITROS3600"
                Cancel = 1
            Else
                SaveSetting App.Title, "Settings", "WorklistTxtLoc", txtWorklistTxtLoc.Text
                Cancel = 0
            End If
        Else
            SaveSetting App.Title, "Settings", "WriteOrderToTxt", "0"
        End If
    End If
End Sub

