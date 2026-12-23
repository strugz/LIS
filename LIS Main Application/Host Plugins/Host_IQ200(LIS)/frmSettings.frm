VERSION 5.00
Begin VB.Form frmSettings 
   Caption         =   "Settings"
   ClientHeight    =   3315
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5100
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3315
   ScaleWidth      =   5100
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmMode 
      Caption         =   "Mode"
      Height          =   615
      Left            =   0
      TabIndex        =   12
      Top             =   1920
      Width           =   5055
      Begin VB.OptionButton optQuery 
         Caption         =   "Query"
         Height          =   195
         Left            =   2640
         TabIndex        =   14
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optUpload 
         Caption         =   "Upload"
         Height          =   255
         Left            =   600
         TabIndex        =   13
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame frme3 
      Caption         =   "Result Position Pattern"
      Height          =   735
      Left            =   0
      TabIndex        =   7
      Top             =   1080
      Width           =   5055
      Begin VB.OptionButton optAll 
         Caption         =   "All"
         Height          =   435
         Left            =   240
         TabIndex        =   11
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optFirst 
         Caption         =   "First"
         Height          =   435
         Left            =   1560
         TabIndex        =   10
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton OptSec 
         Caption         =   "Second"
         Height          =   375
         Left            =   2760
         TabIndex        =   9
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton OptThird 
         Caption         =   "Third"
         Height          =   375
         Left            =   4080
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
   End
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
      Top             =   2640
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
Dim tmpResultPattern As Integer
    SaveSetting "Lab-I", "Host_SELECTRA", "InstrumentID", "SELECTRA"
    SaveSetting "Lab-I", "Host_SELECTRA", "ResultValueSet", IIf(Me.optCon.Value = True, "1", "0")
    SaveSetting "Lab-I", "Host_SELECTRA", "NoneValueSet", IIf(Me.optE.Value = True, "1", "0")
    
    If Me.optAll.Value = True Then
        tmpResultPattern = 0
    ElseIf Me.optFirst.Value = True Then
        tmpResultPattern = 1
    ElseIf Me.OptSec.Value = True Then
        tmpResultPattern = 2
    ElseIf Me.OptThird.Value = True Then
        tmpResultPattern = 3
    Else
        tmpResultPattern = 0
    End If
    
    SaveSetting "Lab-I", "Host_SELECTRA", "Mode", IIf(optQuery.Value = True, "Q", "U")
    SaveSetting "Lab-I", "Host_SELECTRA", "ResultPattern", tmpResultPattern
    MsgBox "Settings successfully saved.", vbOKOnly, App.Title
End Sub

Private Sub Form_Load()
On Error Resume Next
If Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultPattern", "0")) = "0" Then
        Me.optAll.Value = True
ElseIf Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultPattern", "0")) = "1" Then
        Me.optFirst.Value = True
ElseIf Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultPattern", "0")) = "2" Then
        Me.OptSec.Value = True
ElseIf Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultPattern", "0")) = "3" Then
        Me.OptThird.Value = True
End If


If Val(GetSetting("Lab-I", "Host_SELECTRA", "NoneValueSet", "0")) = "1" Then
    Me.optE.Value = True
Else
    Me.optD.Value = True
End If
    
If Val(GetSetting("Lab-I", "Host_SELECTRA", "ResultValueSet", "0")) = "1" Then
    Me.optCon.Value = True
Else
    Me.optSI.Value = True
End If

If GetSetting("Lab-I", "Host_SELECTRA", "Mode", "Q") = "Q" Then
    Me.optQuery.Value = True
Else
    Me.optUpload.Value = True
End If

End Sub
