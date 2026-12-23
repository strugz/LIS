VERSION 5.00
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Settings"
   ClientHeight    =   1785
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   3195
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   3195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkCondition 
      Caption         =   "Condition Flags"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   3
      Top             =   930
      Width           =   2865
   End
   Begin VB.CheckBox chkSuspect 
      Caption         =   "Suspect Flags"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   2
      Top             =   570
      Width           =   2865
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Save && Close"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   780
      TabIndex        =   1
      Top             =   1320
      Width           =   1575
   End
   Begin VB.CheckBox chkDefinitive 
      Caption         =   "Difinitive Flags"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   150
      TabIndex        =   0
      Top             =   210
      Width           =   2865
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClose_Click()
SaveSetting "Lab-I", "Host_HMX", "GetDefinitive", chkDefinitive.Value
SaveSetting "Lab-I", "Host_HMX", "GetSuspect", chkSuspect.Value
SaveSetting "Lab-I", "Host_HMX", "GetCondition", chkCondition.Value
Unload Me
End Sub

Private Sub Form_Load()
chkDefinitive.Value = Val(GetSetting("Lab-I", "Host_HMX", "GetDefinitive", "0"))
chkSuspect.Value = Val(GetSetting("Lab-I", "Host_HMX", "GetSuspect", "0"))
chkCondition.Value = Val(GetSetting("Lab-I", "Host_HMX", "GetCondition", "0"))
End Sub
