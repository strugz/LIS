VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   510
      Left            =   240
      TabIndex        =   1
      Top             =   1500
      Width           =   1155
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Show Settings"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   2340
      Width           =   1215
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private objAdvia As Object

Private Sub Command1_Click()
    objAdvia.ShowSettings
End Sub

Private Sub Command2_Click()
    Dim x As String
    x = objAdvia.ProcessRequest("ADV01|14063010001|||CBC|0|3/4/2014 11:55:24 AM|2||A||26|||A|0||APPLICANT|A||||10095174|NAYRE, CANIL ALINSOD|MALE|06/06/1987|NAYRE|CANIL|ALINSOD|BLOOD||1|BLOOD|0||0" & vbCrLf)
'    x = Replace(x, vbCr, "<CR>")
'    x = Replace(x, vbLf, "<LF>")
'    Debug.Print x

    x = objAdvia.msgResultValidate(Chr(2) & "AQ 00014063010001" & vbCr & vbLf & "v" & Chr(3))
    x = Replace(x, vbCr, "<CR>")
    x = Replace(x, vbLf, "<LF>")
    Debug.Print x
End Sub

Private Sub Form_Load()
    Set objAdvia = CreateObject("Host_ADVIA.MessageDef")
End Sub
