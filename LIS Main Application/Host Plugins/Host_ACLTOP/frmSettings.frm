VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "ACLTOP"
   ClientHeight    =   1530
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1530
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbMsgMode 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmSettings.frx":0000
      Left            =   1260
      List            =   "frmSettings.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   3285
   End
   Begin VB.CheckBox chkReturnMACSID 
      Appearance      =   0  'Flat
      Caption         =   "Section:"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   1080
      Width           =   2655
   End
   Begin VB.ComboBox cmbSection 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmSettings.frx":0021
      Left            =   780
      List            =   "frmSettings.frx":002B
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   570
      Width           =   3765
   End
   Begin VB.Label Label2 
      Caption         =   "Messag Mode:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   1170
   End
   Begin VB.Label Label1 
      Caption         =   "Section:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   1170
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub Form_Load()
    Dim Section As String
    Dim MsgMode As String
    MsgMode = GetSetting(App.Title, "Settings", "MsgMode", "FUTURA")
    Section = GetSetting(App.Title, "Settings", "Section", "COAGULATION")
    If MsgMode = "FUTURA" Then
        cmbMsgMode.ListIndex = 0
    Else
        cmbMsgMode.ListIndex = 1
    End If
    If Section = "COAGULATION" Then
        cmbSection.ListIndex = 1
    Else
        cmbSection.ListIndex = 0
    End If
    chkReturnMACSID.Value = Val(GetSetting(App.Title, "Settings", "ReturnMACSID", "0"))
End Sub

Private Sub Form_Unload(Cancel As Integer)
    SaveSetting App.Title, "Settings", "MsgMode", cmbMsgMode.Text
    SaveSetting App.Title, "Settings", "Section", cmbSection.Text
    SaveSetting App.Title, "Settings", "ReturnMACSID", chkReturnMACSID.Value
End Sub
