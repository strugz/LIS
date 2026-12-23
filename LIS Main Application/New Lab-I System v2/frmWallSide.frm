VERSION 5.00
Begin VB.Form frmServerRegistration 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   2250
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   6315
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   6315
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDatabase 
      Caption         =   "ê"
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   8.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5970
      TabIndex        =   4
      Top             =   1920
      Width           =   345
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   2025
      Index           =   0
      Left            =   810
      TabIndex        =   3
      Top             =   3510
      Visible         =   0   'False
      Width           =   2955
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   600
      TabIndex        =   1
      Top             =   3000
      Width           =   2685
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Title Bar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   120
         TabIndex        =   2
         Top             =   150
         Width           =   795
      End
   End
   Begin VB.Timer tmrCheckStatus 
      Interval        =   5000
      Left            =   210
      Top             =   180
   End
   Begin VB.Label lblText 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Workstation not yet registered on the Server."
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   21.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1305
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   330
      Width           =   6045
   End
End
Attribute VB_Name = "frmServerRegistration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdDatabase_Click()
If HostSA.showInputBox("Database not set. Enter Password.", , , , , , True) = "spaceenter" Then
    frmDBsettings.Show 1
End If
End Sub

Private Sub Form_Load()
    setFormColors Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If WorkstationStatus = "0" Then
        ForceUnload = True
        frmReceiveData.AutoUnload = True
        mdiMain.tmrRegistration.Enabled = True
    ElseIf WorkstationStatus = "1" Then
        mdiMain.tmrRegistration.Enabled = True
    End If
End Sub

Private Sub tmrCheckStatus_Timer()
Dim rstTemp As ADODB.Recordset
     If Trim(myConnection.Execute("Select WSSTATUS from tbWorkStations where  WSID = '" & WorkStationID & "'").Fields("WSSTATUS").Value) = 1 Then
        WorkstationStatus = "1"
        Unload Me
    End If
End Sub
