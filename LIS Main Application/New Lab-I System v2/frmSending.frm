VERSION 5.00
Begin VB.Form frmSending 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1875
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   4590
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1875
   ScaleWidth      =   4590
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer tmrAutoClose 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   690
      Top             =   30
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   435
      Left            =   2340
      TabIndex        =   3
      Top             =   1380
      Width           =   2205
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   150
      Top             =   30
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   435
      Left            =   60
      TabIndex        =   0
      Top             =   1380
      Width           =   2205
   End
   Begin VB.Label lblMessage 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Message"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   90
      TabIndex        =   2
      Top             =   420
      Width           =   4395
   End
   Begin VB.Label lblStatus 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Sending..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   90
      TabIndex        =   1
      Top             =   90
      Width           =   4425
   End
End
Attribute VB_Name = "frmSending"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim yAcked As Boolean
Dim yMsg As String
Dim yTransData As String
Dim ctr As Integer

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    ctr = 5
    cmdOK.Caption = "Sending...(" & CStr(ctr) & ")"
    cmdOK.Enabled = False
    Timer1.Enabled = True
    SendWSRequest yTransData
    lblStatus.Caption = "Sending. Please wait..."
End Sub

Public Sub ReceivedAck(mReceived As Boolean)
If Not mReceived Then
    
Else
    
End If
End Sub

Public Property Let wStatus(ByVal vNewValue As Boolean)
    yAcked = vNewValue
End Property

Public Property Let wMsg(ByVal vNewValue As String)
    yMsg = vNewValue
End Property

Public Property Let wTransData(ByVal vNewValue As String)
    yTransData = vNewValue
End Property

Public Property Let wResponse(ByVal vNewValue As String)
    ProcessResponse vNewValue
End Property


Private Sub Form_Activate()
    lblStatus.Caption = "Sending. Please wait..."
    cmdOK.Caption = "Sending...(" & CStr(ctr) & ")"
    ctr = ctr - 1
    cmdOK.Enabled = False
    SendWSRequest yTransData
End Sub

Private Sub Form_Load()
    Me.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    lblStatus.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    lblMessage.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    ctr = 5
    lblMessage.Caption = yMsg
    tmrAutoClose.Enabled = False
End Sub

Private Sub Timer1_Timer()
    If Not yAcked And ctr > 0 Then
        cmdOK.Caption = "Sending...(" & CStr(ctr) & ")"
        ctr = ctr - 1
        cmdOK.Enabled = False
        SendWSRequest yTransData
    Else
        cmdOK.Enabled = True
        cmdOK.Caption = "Retry"
        lblStatus.Caption = "Sending Failed."
    End If
End Sub

Private Sub ProcessResponse(mStr As String)
Dim arrCmd() As String
Dim arrTrn() As String
arrCmd = Split(mStr, "|")
arrTrn = Split(yTransData, "|")
If arrCmd(3) = arrTrn(5) Then
    Timer1.Enabled = False
    cmdOK.Enabled = False
    cmdOK.Caption = "Resend"
    lblStatus.Caption = "Sending Succesful."
End If
End Sub

