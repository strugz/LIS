VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Host_URISED"
   ClientHeight    =   3750
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3750
   ScaleWidth      =   3735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraChemicalRes 
      Appearance      =   0  'Flat
      Caption         =   "Chemical Results"
      ForeColor       =   &H80000008&
      Height          =   1155
      Left            =   60
      TabIndex        =   14
      Top             =   2550
      Width           =   3615
      Begin VB.CheckBox chkCRAllResult 
         Appearance      =   0  'Flat
         Caption         =   "Use all test result"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   300
         Width           =   1575
      End
      Begin VB.CheckBox chkCRResult1 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 1"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   180
         TabIndex        =   10
         Top             =   570
         Width           =   1515
      End
      Begin VB.CheckBox chkCRResult2 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 2"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   180
         TabIndex        =   11
         Top             =   855
         Width           =   1515
      End
      Begin VB.CheckBox chkCRResult3 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 3"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   1890
         TabIndex        =   12
         Top             =   300
         Width           =   1515
      End
   End
   Begin VB.Frame fraSedimentRes 
      Appearance      =   0  'Flat
      Caption         =   "Sediment Results"
      ForeColor       =   &H80000008&
      Height          =   1155
      Left            =   60
      TabIndex        =   13
      Top             =   1365
      Width           =   3615
      Begin VB.CheckBox chkSRResult4 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 4"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   1890
         TabIndex        =   8
         Top             =   570
         Width           =   1515
      End
      Begin VB.CheckBox chkSRResult3 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 3"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   1890
         TabIndex        =   7
         Top             =   300
         Width           =   1515
      End
      Begin VB.CheckBox chkSRResult2 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 2"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   180
         TabIndex        =   6
         Top             =   855
         Width           =   1515
      End
      Begin VB.CheckBox chkSRResult1 
         Appearance      =   0  'Flat
         Caption         =   "Use test result 1"
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   180
         TabIndex        =   5
         Top             =   570
         Width           =   1515
      End
      Begin VB.CheckBox chkSRallResult 
         Appearance      =   0  'Flat
         Caption         =   "Use all test result"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   180
         TabIndex        =   4
         Top             =   300
         Width           =   1575
      End
   End
   Begin VB.CheckBox chkAutoTranslateResult 
      Appearance      =   0  'Flat
      Caption         =   "Auto Translate Result"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   75
      TabIndex        =   2
      Top             =   690
      Width           =   3585
   End
   Begin VB.TextBox txtAnalyzerID 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1005
      TabIndex        =   3
      Top             =   960
      Width           =   2640
   End
   Begin VB.CheckBox chkSendCL 
      Appearance      =   0  'Flat
      Caption         =   "Send Close Connection on Worklist"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   75
      TabIndex        =   1
      Top             =   390
      Width           =   3585
   End
   Begin VB.CheckBox chkSendENQ 
      Appearance      =   0  'Flat
      Caption         =   "Send ENQ on Worklist"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   75
      TabIndex        =   0
      Top             =   105
      Width           =   3585
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Analyzer ID:"
      Height          =   270
      Left            =   75
      TabIndex        =   15
      Top             =   990
      Width           =   915
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkAutoTranslateResult_Click()
    SaveSetting App.Title, "Settings", "AutoTransResult", Trim(CStr(chkAutoTranslateResult.Value))
End Sub

Private Sub chkCRAllResult_Click()
    SaveSetting App.Title, "Settings", "CRAllResult", Trim(CStr(chkCRAllResult.Value))
    If chkCRAllResult.Value = 1 Then
        chkCRResult1.Value = 0
        chkCRResult2.Value = 0
        chkCRResult3.Value = 0
        chkCRResult1.Enabled = False
        chkCRResult2.Enabled = False
        chkCRResult3.Enabled = False
    Else
        chkCRResult1.Enabled = True
        chkCRResult2.Enabled = True
        chkCRResult3.Enabled = True
    End If
End Sub

Private Sub chkCRResult1_Click()
    SaveSetting App.Title, "Settings", "CRResult1", Trim(CStr(chkCRResult1.Value))
End Sub

Private Sub chkCRResult2_Click()
    SaveSetting App.Title, "Settings", "CRResult2", Trim(CStr(chkCRResult2.Value))
End Sub

Private Sub chkCRResult3_Click()
    SaveSetting App.Title, "Settings", "CRResult3", Trim(CStr(chkCRResult3.Value))
End Sub

Private Sub chkSendCL_Click()
    SaveSetting App.Title, "Settings", "SendCL", Trim(CStr(chkSendCL.Value))
End Sub

Private Sub chkSendENQ_Click()
    SaveSetting App.Title, "Settings", "SendENQ", Trim(CStr(chkSendENQ.Value))
End Sub

Private Sub chkSRallResult_Click()
    SaveSetting App.Title, "Settings", "SRAllResult", Trim(CStr(chkSRallResult.Value))
    If chkSRallResult.Value = 1 Then
        chkSRResult1.Value = 0
        chkSRResult2.Value = 0
        chkSRResult3.Value = 0
        chkSRResult4.Value = 0
        chkSRResult1.Enabled = False
        chkSRResult2.Enabled = False
        chkSRResult3.Enabled = False
        chkSRResult4.Enabled = False
    Else
        chkSRResult1.Enabled = True
        chkSRResult2.Enabled = True
        chkSRResult3.Enabled = True
        chkSRResult4.Enabled = True
    End If
End Sub

Private Sub chkSRResult1_Click()
    SaveSetting App.Title, "Settings", "SRResult1", Trim(CStr(chkSRResult1.Value))
End Sub

Private Sub chkSRResult2_Click()
    SaveSetting App.Title, "Settings", "SRResult2", Trim(CStr(chkSRResult2.Value))
End Sub

Private Sub chkSRResult3_Click()
    SaveSetting App.Title, "Settings", "SRResult3", Trim(CStr(chkSRResult3.Value))
End Sub

Private Sub chkSRResult4_Click()
    SaveSetting App.Title, "Settings", "SRResult4", Trim(CStr(chkSRResult4.Value))
End Sub

Private Sub Form_Load()
    chkSendENQ.Value = Val(GetSetting(App.Title, "Settings", "SendENQ", "0"))
    chkSendCL.Value = Val(GetSetting(App.Title, "Settings", "SendCL", "0"))
    chkAutoTranslateResult.Value = Val(GetSetting(App.Title, "Settings", "AutoTransResult", "1"))
    txtAnalyzerID.Text = GetSetting(App.Title, "Settings", "AnalyzerID", "URS")
    
    chkSRallResult.Value = Val(GetSetting(App.Title, "Settings", "SRAllResult", "1"))
    chkSRResult1.Value = Val(GetSetting(App.Title, "Settings", "SRResult1", "0"))
    chkSRResult2.Value = Val(GetSetting(App.Title, "Settings", "SRResult2", "0"))
    chkSRResult3.Value = Val(GetSetting(App.Title, "Settings", "SRResult3", "0"))
    chkSRResult4.Value = Val(GetSetting(App.Title, "Settings", "SRResult4", "0"))


    chkCRAllResult.Value = Val(GetSetting(App.Title, "Settings", "CRAllResult", "1"))
    chkCRResult1.Value = Val(GetSetting(App.Title, "Settings", "CRResult1", "0"))
    chkCRResult2.Value = Val(GetSetting(App.Title, "Settings", "CRResult2", "0"))
    chkCRResult3.Value = Val(GetSetting(App.Title, "Settings", "CRResult3", "0"))
    
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    SaveSetting App.Title, "Settings", "AnalyzerID", txtAnalyzerID.Text
End Sub

