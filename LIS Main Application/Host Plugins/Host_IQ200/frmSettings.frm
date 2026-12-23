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
      TabIndex        =   4
      Top             =   120
      Width           =   2415
      Begin VB.OptionButton optSI 
         Caption         =   "SI"
         Height          =   195
         Left            =   1320
         TabIndex        =   6
         Top             =   360
         Width           =   735
      End
      Begin VB.OptionButton optCon 
         Caption         =   "CON"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   615
      Left            =   1200
      TabIndex        =   3
      Top             =   960
      Width           =   2415
   End
   Begin VB.Frame frme2 
      Caption         =   "Include ""NONE"" Results"
      Height          =   735
      Left            =   2520
      TabIndex        =   0
      Top             =   120
      Width           =   2535
      Begin VB.OptionButton optD 
         Caption         =   "Disable"
         Height          =   255
         Left            =   1320
         TabIndex        =   2
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton optE 
         Caption         =   "Enable"
         Height          =   195
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdSave_Click()
    SaveSetting "Lab-I", "Host_IQ200", "InstrumentID", "IQ200"
    SaveSetting "Lab-I", "Host_IQ200", "ResultValueSet", IIf(Me.optCon.Value = True, "1", "0")
    SaveSetting "Lab-I", "Host_IQ200", "NoneValueSet", IIf(Me.optE.Value = True, "1", "0")
    MsgBox "Settings successfully saved.", vbOKOnly, App.Title
End Sub

Private Sub Form_Load()
    If Val(GetSetting("Lab-I", "Host_IQ200", "NoneValueSet", "0")) = "1" Then
    Me.optE.Value = True
    Else
    Me.optD.Value = True
    End If
    
    If Val(GetSetting("Lab-I", "Host_IQ200", "ResultValueSet", "0")) = "1" Then
    Me.optCon.Value = True
    Else
    Me.optSI.Value = True
    End If
End Sub
