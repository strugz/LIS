VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_DxC"
   ClientHeight    =   945
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   945
   ScaleWidth      =   3735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboInstrumentID 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   90
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   510
      Width           =   3555
   End
   Begin VB.CheckBox chkCheckGender 
      Caption         =   "Check Gender from Data"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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

Private Sub cboInstrumentID_Click()
    SaveSetting App.Title, "Settings", "InstrumentID", cboInstrumentID.Text
End Sub

Private Sub chkCheckGender_Click()
'If chkCheckGender.Value = 1 Then
'    chkCheckGender.Value = 0
'Else
'    chkCheckGender.Value = 1
'End If
SaveSetting App.Title, "Settings", "CheckGender", Trim(CStr(chkCheckGender.Value))
End Sub

Private Sub Form_Load()
    chkCheckGender.Value = Val(GetSetting(App.Title, "Settings", "CheckGender", "1"))
    With cboInstrumentID
        .AddItem "LXSYS"
        .AddItem "CXSYS"
        .AddItem "DXCSYS"
    End With
    cboInstrumentID.ListIndex = findCboIndex(cboInstrumentID, GetSetting(App.Title, "Settings", "InstrumentID", "DXCSYS"))
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
End With
End Function
