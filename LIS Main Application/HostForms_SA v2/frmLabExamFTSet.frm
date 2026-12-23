VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmLabExamFTSet 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Free Text Settings"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11805
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5100
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   465
      Left            =   7620
      TabIndex        =   7
      Top             =   4620
      Width           =   2055
   End
   Begin VB.TextBox txtFontSize 
      Height          =   315
      Left            =   5010
      TabIndex        =   6
      Top             =   900
      Width           =   1485
   End
   Begin VB.ComboBox cboFonts 
      Height          =   330
      Left            =   990
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   870
      Width           =   3105
   End
   Begin VB.CheckBox chkFormatedText 
      Caption         =   "Formated Text"
      Height          =   225
      Left            =   90
      TabIndex        =   2
      Top             =   540
      Width           =   4005
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   465
      Left            =   9690
      TabIndex        =   1
      Top             =   4620
      Width           =   2055
   End
   Begin RichTextLib.RichTextBox rtbTemplate 
      Height          =   3315
      Left            =   60
      TabIndex        =   0
      Top             =   1260
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   5847
      _Version        =   393217
      Appearance      =   0
      TextRTF         =   $"frmLabExamFTSet.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblExamName 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EXAM NAME"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   90
      TabIndex        =   8
      Top             =   120
      Width           =   1890
   End
   Begin VB.Label Label2 
      Caption         =   "Font Size"
      Height          =   225
      Left            =   4200
      TabIndex        =   5
      Top             =   930
      Width           =   885
   End
   Begin VB.Label Label1 
      Caption         =   "Font"
      Height          =   225
      Left            =   120
      TabIndex        =   3
      Top             =   900
      Width           =   885
   End
End
Attribute VB_Name = "frmLabExamFTSet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private yExamID As String
Private yExamName As String
Private yStatus As String

Private Sub cboFonts_Change()
    cboFonts_Click
End Sub

Private Sub cboFonts_Click()
    rtbTemplate.Font.name = cboFonts.Text
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
Dim mFormatted As String
If chkFormatedText.Value = 1 Then
    mFormatted = "1"
Else
    mFormatted = "0"
End If
If yStatus = "UPDATE" Then
    myConnection.Execute "sp_LabExamFT_Update '" & yExamID & "','" & mFormatted & "','" & cboFonts.Text & "','" & txtFontSize.Text & "','" & Replace(rtbTemplate.Text, "'", "''") & "'"
Else
    myConnection.Execute "sp_LabExamFT_Insert '" & yExamID & "','" & mFormatted & "','" & cboFonts.Text & "','" & txtFontSize.Text & "','" & Replace(rtbTemplate.Text, "'", "''") & "'"
End If
Unload Me
End Sub

Private Sub Form_Load()
Dim I As Integer
lblExamName.Caption = yExamName
For I = 0 To Screen.FontCount - 1
    cboFonts.AddItem UCase(Screen.Fonts(I))
Next I
LoadValues
End Sub

Private Sub LoadValues()
Dim rsttemp As ADODB.Recordset
Set rsttemp = myConnection.Execute("sp_LabExamFT_Get '" & yExamID & "'")
If rsttemp.RecordCount > 0 Then
    yStatus = "UPDATE"
    If rsttemp.Fields("FTXFORMATTED").Value & "" = "" Or rsttemp.Fields("FTXFORMATTED").Value & "" = "0" Then
        chkFormatedText.Value = 0
    Else
        chkFormatedText.Value = 1
    End If
    
    If Len(Trim(rsttemp.Fields("FTXFONT").Value & "")) > 0 Then
        findCboIndex cboFonts, Trim(rsttemp.Fields("FTXFONT").Value & "")
    Else
        findCboIndex cboFonts, "TIMES NEW ROMAN"
    End If
    
    If Len(Trim(rsttemp.Fields("FTXFONTSIZE").Value & "")) > 0 Then
        txtFontSize.Text = Val(rsttemp.Fields("FTXFONTSIZE").Value & "")
    Else
        txtFontSize.Text = "12"
    End If
    
    rtbTemplate.Font.name = cboFonts.Text
    rtbTemplate.Font.Size = Val(txtFontSize.Text)
    rtbTemplate.Text = rsttemp.Fields("FTXTEMPLATE").Value & ""
Else
    yStatus = "INSERT"
    chkFormatedText.Value = 0
    findCboIndex cboFonts, "TIMES NEW ROMAN"
    txtFontSize.Text = "12"
    rtbTemplate.Font.name = cboFonts.Text
    rtbTemplate.Font.Size = Val(txtFontSize.Text)
    rtbTemplate.Text = ""
End If
End Sub

Public Property Let wExamID(ByVal vNewValue As String)
    yExamID = vNewValue
End Property

Public Property Let wExamName(ByVal vNewValue As String)
    yExamName = vNewValue
End Property

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Private Sub txtFontSize_Change()
On Error Resume Next
    rtbTemplate.Font.Size = Val(txtFontSize.Text)
End Sub
