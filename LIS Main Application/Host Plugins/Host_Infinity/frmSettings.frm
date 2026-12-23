VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_Infinity"
   ClientHeight    =   720
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4905
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   720
   ScaleWidth      =   4905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbSection 
      Appearance      =   0  'Flat
      Height          =   288
      ItemData        =   "frmSettings.frx":0000
      Left            =   840
      List            =   "frmSettings.frx":0010
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   180
      Width           =   3765
   End
   Begin VB.Label Label1 
      Caption         =   "Section:"
      Height          =   252
      Left            =   180
      TabIndex        =   1
      Top             =   216
      Width           =   1176
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkProcessRequest_Click()
    
End Sub

Private Sub Form_Load()
    Dim Section As String
    Section = GetSetting(App.Title, "Settings", "Section", "CHEMISTRY")
    
    If Section = "HEMATOLOGY" Then
        cmbSection.ListIndex = 0
    ElseIf Section = "CHEMISTRY" Then
        cmbSection.ListIndex = 1
    ElseIf Section = "IMMUNOLOGY" Then
        cmbSection.ListIndex = 2
    ElseIf Section = "MICROSCOPY" Then
        cmbSection.ListIndex = 3
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    SaveSetting App.Title, "Settings", "Section", cmbSection.Text
End Sub
