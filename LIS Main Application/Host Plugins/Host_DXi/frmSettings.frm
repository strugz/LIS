VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select InstrumentID"
   ClientHeight    =   1740
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4185
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1740
   ScaleWidth      =   4185
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton Option2 
      Caption         =   "ACCESS"
      Height          =   285
      Left            =   300
      TabIndex        =   1
      Top             =   870
      Width           =   3675
   End
   Begin VB.OptionButton Option1 
      Caption         =   "DXi"
      Height          =   285
      Left            =   300
      TabIndex        =   0
      Top             =   270
      Width           =   3675
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mStart As Boolean


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then Unload Me
End Sub

Private Sub Form_Load()
mStart = True
If GetSetting("Host_DXi", "Settings", "InstrumentID", "DXi") = "DXi" Then
    Option1.Value = True
ElseIf GetSetting("Host_DXi", "Settings", "InstrumentID", "DXi") = "ACCESS" Then
    Option2.Value = True
Else
    Option1.Value = True
End If
mStart = False
End Sub

Private Sub Option1_Click()
    If Not mStart Then
        SaveSetting "Host_DXi", "Settings", "InstrumentID", "DXi"
        Unload Me
    End If
End Sub

Private Sub Option2_Click()
    If Not mStart Then
        SaveSetting "Host_DXi", "Settings", "InstrumentID", "ACCESS"
        Unload Me
    End If
End Sub
