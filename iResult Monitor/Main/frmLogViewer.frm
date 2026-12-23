VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Begin VB.Form frmLogViewer 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Log Viewer"
   ClientHeight    =   4500
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11085
   ClipControls    =   0   'False
   Icon            =   "frmLogViewer.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4500
   ScaleWidth      =   11085
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtFind 
      Height          =   285
      Left            =   3960
      TabIndex        =   4
      Top             =   60
      Width           =   3555
   End
   Begin VB.ListBox lstFiles 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1740
      Left            =   4410
      TabIndex        =   2
      Top             =   2280
      Width           =   1575
   End
   Begin RichTextLib.RichTextBox txtLog 
      Height          =   3225
      Left            =   3960
      TabIndex        =   1
      Top             =   480
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   5689
      _Version        =   393217
      HideSelection   =   0   'False
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      Appearance      =   0
      TextRTF         =   $"frmLogViewer.frx":000C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.FileListBox fileList 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   3690
      Left            =   0
      TabIndex        =   0
      Top             =   330
      Visible         =   0   'False
      Width           =   3825
   End
   Begin VB.Label lblInstance 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "....."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   7650
      TabIndex        =   5
      Top             =   90
      Width           =   225
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "LOG FILE LIST"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   1395
   End
End
Attribute VB_Name = "frmLogViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private SearchText As String
Private NextStart As Long


Private Sub Form_Load()
Dim ctr As Integer
Me.Width = Screen.Width
Me.Height = Screen.Height
With fileList
    .Width = Me.ScaleWidth * 0.3
    .Height = Me.ScaleHeight - 400
    .Top = 400
    .Left = 1
    .Path = app.Path & "\log\"
    .Pattern = "*.txt"
    .Visible = False
End With
With lstFiles
    .Width = Me.ScaleWidth * 0.2
    .Height = Me.ScaleHeight - 400
    .Top = 400
    .Left = 1
    .Visible = True
End With
With txtLog
    .Height = lstFiles.Height
    .Width = Me.ScaleWidth * 0.8
    .Top = 400
    .Left = lstFiles.Left + lstFiles.Width + 10
    .BackColor = vbBlack
    txtFind.Left = .Left
    lblInstance.Left = txtFind.Left + txtFind.Width + 100
    lblInstance.Caption = ""
End With

If fileList.ListCount > 0 Then
    ctr = fileList.ListCount
    Do While ctr > 0
        If Len(Trim(fileList.List(ctr))) > 0 Then
            lstFiles.AddItem fileList.List(ctr)
        End If
        ctr = ctr - 1
    Loop
End If
NextStart = 1
End Sub

Private Sub lstFiles_Click()
Me.MousePointer = 11
txtLog.LoadFile app.Path & "\log\" & lstFiles.Text
txtLog.SelStart = 0
txtLog.SelLength = Len(txtLog.Text)
txtLog.SelColor = vbWhite
txtLog.SelLength = 0
SearchText = txtLog.Text
Me.MousePointer = 0
End Sub

Private Sub txtFind_Change()
Dim tSelStart As Long
DoEvents
tSelStart = InStr(1, SearchText, txtFind.Text, vbTextCompare)
NextStart = tSelStart
If Len(txtFind.Text) > 0 And tSelStart > 0 Then
    If tSelStart > 0 Then
        txtLog.SelStart = tSelStart - 1
        txtLog.SelLength = Len(txtFind.Text)
        'lblInstance.Caption = FindInstances(SearchText, txtFind.Text)
    End If
Else
    lblInstance.Caption = ""
    txtLog.SelLength = 0
    txtLog.SelStart = 0
End If
End Sub

Private Function FindInstances(mStr As String, mStr2Find As String) As String
Dim mStart As Long
Dim tempctr As Long
If Len(Trim(mStr2Find)) > 0 Then
    mStart = 1
    tempctr = 0
    Do While mStart < Len(mStr) Or mStart > 0
        mStart = InStr(mStart, mStr, mStr2Find, vbTextCompare)
        If mStart > 0 Then
            tempctr = tempctr + 1
            mStart = mStart + 1
        Else
            Exit Do
        End If
    Loop
    FindInstances = CStr(tempctr) & " match found."
Else
    FindInstances = ""
End If
End Function

Private Sub txtFind_KeyDown(KeyCode As Integer, Shift As Integer)
Dim tSelStart As Long
If KeyCode = vbKeyReturn Then
    If NextStart < Len(SearchText) Then
        tSelStart = InStr(NextStart + 1, SearchText, txtFind.Text, vbTextCompare)
        If tSelStart > 0 Then
            txtLog.SelStart = tSelStart - 1
            txtLog.SelLength = Len(txtFind.Text)
            NextStart = tSelStart
        End If
    End If
End If
End Sub
