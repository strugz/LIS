VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_LXSYS"
   ClientHeight    =   720
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   720
   ScaleWidth      =   3735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkCheckGender 
      Caption         =   "Check Gender from Data"
      Height          =   195
      Left            =   60
      TabIndex        =   0
      Top             =   180
      Width           =   3585
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkCheckGender_Click()
If chkCheckGender.Value = 1 Then
    chkCheckGender.Value = 0
Else
    chkCheckGender.Value = 1
End If
SaveSetting App.Title, "Settings", "CheckGender", Trim(CStr(chkCheckGender.Value))
End Sub

Private Sub Form_Load()
    chkCheckGender.Value = Val(GetSetting(App.Title, "Settings", "CheckGender", "1"))
End Sub
