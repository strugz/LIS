VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5865
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13530
   LinkTopic       =   "Form1"
   ScaleHeight     =   5865
   ScaleWidth      =   13530
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstReceive 
      BeginProperty Font 
         Name            =   "Terminal"
         Size            =   6
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4620
      Left            =   6060
      TabIndex        =   3
      Top             =   90
      Width           =   7425
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   150
      TabIndex        =   2
      Text            =   "3"
      Top             =   4710
      Width           =   825
   End
   Begin MSCommLib.MSComm mscMain 
      Left            =   300
      Top             =   4710
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
      Handshaking     =   1
      RThreshold      =   1
      SThreshold      =   1
   End
   Begin VB.CommandButton Command1 
      Caption         =   "connect"
      Height          =   495
      Left            =   1140
      TabIndex        =   1
      Top             =   4620
      Width           =   1185
   End
   Begin VB.ListBox lstSend 
      BeginProperty Font 
         Name            =   "Terminal"
         Size            =   6
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4260
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   5925
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
If mscMain.PortOpen Then
    LoadToSend
    mscMain.PortOpen = False
    Command1.Caption = "connect"
Else
    mscMain.CommPort = Text1.Text
    mscMain.PortOpen = True
    Command1.Caption = "disconnect"
End If
End Sub

Private Sub Form_Load()
    LoadToSend
End Sub

Private Sub LoadToSend()
    With lstSend
        .Clear
        .AddItem Chr(5)
        .AddItem Chr(2) & "13C004900520049005300500069006E0067002F003E000D000A00" & Chr(3) & "C4" & Chr(13) & Chr(10)
        .AddItem Chr(4)
        .AddItem Chr(6)
        .AddItem Chr(6)
    End With
End Sub

Private Sub lstSend_Click()
If Command1.Caption = "disconnect" Then
    mscMain.Output = lstSend.Text
    lstReceive.AddItem "SIM: " & lstSend.Text
    lstSend.RemoveItem lstSend.ListIndex
End If
End Sub

Private Sub mscMain_OnComm()
    Select Case mscMain.CommEvent
        Case 2
            lstReceive.AddItem "LMS: " & mscMain.Input
    End Select
End Sub
