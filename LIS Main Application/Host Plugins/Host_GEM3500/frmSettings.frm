VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Host_GEM3500.dll Settings"
   ClientHeight    =   1140
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   3930
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1140
   ScaleWidth      =   3930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save && Close"
      Height          =   405
      Left            =   960
      TabIndex        =   2
      Top             =   630
      Width           =   2145
   End
   Begin VB.ComboBox cboSectionCode 
      Height          =   330
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   2205
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Section Code: "
      Height          =   210
      Left            =   510
      TabIndex        =   0
      Top             =   180
      Width           =   1050
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdSave_Click()
SaveSetting App.Title, "Settings", "SectionCode", cboSectionCode.Text
Unload Me
End Sub

Private Sub Form_Load()
FillnSetItems
End Sub

Private Sub FillnSetItems()
With cboSectionCode
    .Clear
    .AddItem "PLMO"
    .AddItem "PULMO"
    .AddItem "CHEM"
End With
cboSectionCode.ListIndex = findCboIndex(cboSectionCode, GetSetting(App.Title, "Settings", "SectionCode", "PLMO"))
End Sub
