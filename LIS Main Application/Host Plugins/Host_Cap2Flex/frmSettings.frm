VERSION 5.00
Begin VB.Form frmSettings 
   Caption         =   "Settings"
   ClientHeight    =   1635
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5085
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1635
   ScaleWidth      =   5085
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frme1 
      Caption         =   "Result Selection"
      Height          =   735
      Left            =   0
      TabIndex        =   1
      Top             =   120
      Width           =   4935
      Begin VB.OptionButton optSI 
         Caption         =   "mmol/mol"
         Height          =   195
         Left            =   3360
         TabIndex        =   3
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton optCon 
         Caption         =   "Cal. %"
         Height          =   195
         Left            =   960
         TabIndex        =   2
         Top             =   360
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   615
      Left            =   1200
      TabIndex        =   0
      Top             =   960
      Width           =   2415
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdSave_Click()
    SaveSetting "Lab-I", "Host_Cap2Flex", "InstrumentID", "CAP2FLEX"
    SaveSetting "Lab-I", "Host_Cap2Flex", "ResultValueSet", IIf(Me.optCon.Value = True, "1", "0")
        MsgBox "Settings successfully saved.", vbOKOnly, App.Title
End Sub

Private Sub Form_Load()
    If Val(GetSetting("Lab-I", "Host_Cap2Flex", "ResultValueSet", "0")) = "1" Then
    Me.optCon.Value = True
    Else
    Me.optSI.Value = True
    End If
End Sub

