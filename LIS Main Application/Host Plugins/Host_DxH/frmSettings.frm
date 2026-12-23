VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_DxH"
   ClientHeight    =   1650
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1650
   ScaleWidth      =   3735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkDXH500 
      Caption         =   "DXH 500"
      Height          =   210
      Left            =   60
      TabIndex        =   4
      Top             =   1260
      Width           =   3555
   End
   Begin VB.CheckBox chkMiddleName 
      Caption         =   "Enable Middle Name"
      Height          =   210
      Left            =   60
      TabIndex        =   3
      Top             =   420
      Width           =   3585
   End
   Begin VB.TextBox txtWholeBlood 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   30
      TabIndex        =   1
      Top             =   900
      Width           =   3645
   End
   Begin VB.CheckBox chkProcessRequest 
      Caption         =   "Process Request in one message"
      Height          =   195
      Left            =   75
      TabIndex        =   0
      Top             =   165
      Width           =   3585
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "WHOLE BLOOD VALUE: "
      Height          =   210
      Left            =   60
      TabIndex        =   2
      Top             =   690
      Width           =   1800
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkDXH500_Click()
SaveSetting App.Title, "Settings", "DXH500", Trim(CStr(chkDXH500.Value))
End Sub

Private Sub chkMiddleName_Click()
SaveSetting App.Title, "Settings", "EnableMiddleName", Trim(CStr(chkMiddleName.Value))
End Sub

Private Sub chkProcessRequest_Click()
SaveSetting App.Title, "Settings", "CheckProcReq", Trim(CStr(chkProcessRequest.Value))
End Sub

Private Sub Form_Load()
chkProcessRequest.Value = Val(GetSetting(App.Title, "Settings", "CheckProcReq", "1"))
chkMiddleName.Value = Val(GetSetting(App.Title, "Settings", "EnableMiddleName", "1"))
txtWholeBlood.Text = GetSetting(App.Title, "Settings", "WholeBlood", "Whole blood")
txtWholeBlood.ToolTipText = "800/900 Series = Whole blood,500 Series = WB"
chkDXH500.Value = Val(GetSetting(App.Title, "Settings", "DXH500", "0"))
End Sub

Private Sub txtWholeBlood_Change()
    SaveSetting App.Title, "Settings", "WholeBlood", txtWholeBlood.Text
    If Len(Trim(txtWholeBlood.Text)) = 0 Then
        txtWholeBlood.Text = "Whole blood"
    End If
End Sub
