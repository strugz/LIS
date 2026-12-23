VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_STA_Compact"
   ClientHeight    =   1005
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   7470
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1005
   ScaleWidth      =   7470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   6360
      TabIndex        =   2
      Top             =   480
      Width           =   975
   End
   Begin VB.TextBox txtPath 
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   480
      Width           =   6015
   End
   Begin VB.CheckBox chkProcessRequest 
      Caption         =   "Process Request in one message"
      Height          =   195
      Left            =   75
      TabIndex        =   0
      Top             =   165
      Width           =   3585
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnSave_Click()
SaveSetting App.Title, "PathSettings", "FileSave", txtPath.Text
End Sub

Private Sub chkProcessRequest_Click()
SaveSetting App.Title, "Settings", "CheckProcReq", Trim(CStr(chkProcessRequest.Value))
End Sub

Private Sub Form_Load()
chkProcessRequest.Value = Val(GetSetting(App.Title, "Settings", "CheckProcReq", "1"))
txtPath.Text = GetSetting(App.Title, "PathSettings", "FileSave", "")
End Sub
