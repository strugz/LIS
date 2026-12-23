VERSION 5.00
Begin VB.Form frmSettings 
   Caption         =   "Host_LH750.dll Settings"
   ClientHeight    =   1275
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   1275
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Default         =   -1  'True
      Height          =   435
      Left            =   1350
      TabIndex        =   3
      Top             =   690
      Width           =   1545
   End
   Begin VB.ComboBox cboInstrumentID 
      Height          =   315
      ItemData        =   "frmSettings.frx":0000
      Left            =   1410
      List            =   "frmSettings.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   210
      Width           =   3075
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   435
      Left            =   2940
      TabIndex        =   0
      Top             =   690
      Width           =   1545
   End
   Begin VB.Label Label1 
      Caption         =   "Instrument ID:"
      Height          =   255
      Left            =   330
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
    SaveSetting "Lab-I", "Host_LH750", "InstrumentID", cboInstrumentID.Text
    SaveSetting "Lab-I", "Host_LH750", "InstrumentIDIndex", cboInstrumentID.ListIndex
    MsgBox "Settings successfully saved.", vbOKOnly, App.Title
End Sub

Private Sub Form_Load()
    fillCBO
    cboInstrumentID.ListIndex = Val(GetSetting("Lab-I", "Host_LH750", "InstrumentIDIndex", "0"))
End Sub

Private Sub fillCBO()
With cboInstrumentID
    .Clear
    .AddItem "LH750"
    .AddItem "HMX"
    .AddItem "LH780"
End With
End Sub
