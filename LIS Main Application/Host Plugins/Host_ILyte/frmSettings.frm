VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_ILyte.dll Settings"
   ClientHeight    =   1245
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10065
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1245
   ScaleWidth      =   10065
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtTestCode 
      Height          =   315
      Left            =   1740
      TabIndex        =   3
      Top             =   150
      Width           =   8235
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save && Close"
      Height          =   405
      Left            =   3930
      TabIndex        =   2
      Top             =   780
      Width           =   2145
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Ex.: NA,K,CL,PH"
      Height          =   210
      Left            =   1740
      TabIndex        =   1
      Top             =   510
      Width           =   1170
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "TEST CODES: "
      Height          =   210
      Left            =   510
      TabIndex        =   0
      Top             =   180
      Width           =   1035
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdSave_Click()
SaveSetting App.Title, "Settings", "TESTCODES", txtTestCode.Text
Unload Me
End Sub

Private Sub Form_Load()
FillnSetItems
End Sub

Private Sub FillnSetItems()
txtTestCode.Text = GetSetting(App.Title, "Settings", "TESTCODES", "NA,K,CL")
End Sub
