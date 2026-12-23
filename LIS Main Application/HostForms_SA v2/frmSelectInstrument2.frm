VERSION 5.00
Begin VB.Form frmSelectInstrument2 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Select Template / Instrument"
   ClientHeight    =   1770
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4560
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1770
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboSectionCode 
      Height          =   330
      Left            =   1170
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   840
      Width           =   3345
   End
   Begin VB.OptionButton optInstrument 
      Caption         =   "Instrument"
      Height          =   225
      Left            =   2310
      TabIndex        =   1
      Top             =   120
      Width           =   2205
   End
   Begin VB.OptionButton optTemplate 
      Caption         =   "Template"
      Height          =   225
      Left            =   60
      TabIndex        =   0
      Top             =   120
      Width           =   2205
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1710
      TabIndex        =   5
      Top             =   1290
      Width           =   1365
   End
   Begin VB.TextBox txtOther 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1170
      TabIndex        =   3
      Top             =   810
      Visible         =   0   'False
      Width           =   3345
   End
   Begin VB.ComboBox cboInstrumentID 
      Height          =   330
      Left            =   1170
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   450
      Width           =   3345
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "Ok"
      Default         =   -1  'True
      Height          =   375
      Left            =   3150
      TabIndex        =   4
      Top             =   1290
      Width           =   1365
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Section Code:"
      Height          =   210
      Left            =   60
      TabIndex        =   7
      Top             =   930
      Width           =   1005
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Instrument ID:"
      Height          =   210
      Left            =   90
      TabIndex        =   6
      Top             =   540
      Width           =   975
   End
End
Attribute VB_Name = "frmSelectInstrument2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private SelectedInstrument As String
Private yShowBlank As Boolean
Private yTemplateOnly As Boolean

Private Sub cboInstrumentID_Change()
    cboInstrumentID_Click
End Sub

Private Sub cboInstrumentID_Click()
txtOther.text = ""
If cboInstrumentID = "*NEW" Then
    txtOther.enabled = True
    cmdOk.enabled = False
Else
    txtOther.enabled = False
    cmdOk.enabled = True
End If
FillCboInstrumentSection cboInstrumentID.text
End Sub

Private Sub cmdCancel_Click()
    ReturnValueStr = ""
    Unload Me
End Sub

Private Sub cmdOK_Click()
    If Len(Trim(txtOther.text)) > 0 And cboInstrumentID.text = "*NEW" Then
        SelectedInstrument = txtOther.text
    Else
        SelectedInstrument = cboInstrumentID.text
    End If
    If Len(Trim(SelectedInstrument)) = 0 Then SelectedInstrument = InstrumentID
    ReturnValueStr = SelectedInstrument
    If optTemplate.Value = True Then
        SaveSetting "HOSTFORMS", "InstrumentSelect", "FileSelect", "Template"
    Else
        SaveSetting "HOSTFORMS", "InstrumentSelect", "FileSelect", "Instrument"
    End If
    SaveSetting "HOSTFORMS", "InstrumentSelect", "InstrumentID", cboInstrumentID.ListIndex
    SaveSetting "HOSTFORMS", "InstrumentSelect", "InstrumentOther", txtOther.text
    Unload Me
End Sub

Private Sub Form_Load()
If yTemplateOnly Then
    optTemplate.Value = True
    optInstrument.enabled = False
    Me.Caption = "Select Template"
Else
    If GetSetting("HOSTFORMS", "InstrumentSelect", "FileSelect", "Template") = "Template" Then
        optTemplate.Value = True
    Else
        optInstrument.Value = True
    End If
    If Val(GetSetting("HOSTFORMS", "InstrumentSelect", "InstrumentID", 0)) < cboInstrumentID.ListCount Then
        cboInstrumentID.ListIndex = GetSetting("HOSTFORMS", "InstrumentSelect", "InstrumentID", 0)
    End If
    txtOther.text = GetSetting("HOSTFORMS", "InstrumentSelect", "InstrumentOther", "")
End If
End Sub

Private Sub FillCboSection()
Dim rsttemp As ADODB.Recordset
Set rsttemp = myConnection.Execute("Select distinct SectionCode from tbLabSection ")
cboInstrumentID.Clear
If yShowBlank Then cboInstrumentID.AddItem "[NON-INSTRUMENT]"
If rsttemp.RecordCount > 0 Then
    With cboInstrumentID
        rsttemp.MoveFirst
        Do While Not rsttemp.EOF
            .AddItem rsttemp.Fields("SectionCode").Value
            rsttemp.MoveNext
        Loop
    End With
End If
cboInstrumentID.ListIndex = 0
End Sub


Private Sub FillCboInstrumentID()
Dim rsttemp As ADODB.Recordset
Set rsttemp = myConnection.Execute("Select distinct InstrumentID from tbLabInstruments ")
cboInstrumentID.Clear
If yShowBlank Then cboInstrumentID.AddItem "[NON-INSTRUMENT]"
If rsttemp.RecordCount > 0 Then
    With cboInstrumentID
        rsttemp.MoveFirst
        Do While Not rsttemp.EOF
            .AddItem rsttemp.Fields("InstrumentID").Value
            rsttemp.MoveNext
        Loop
    End With
End If
cboInstrumentID.AddItem "*NEW"
findCboIndex cboInstrumentID, InstrumentID
End Sub


Private Sub FillCboInstrumentSection(mInstID As String)
Dim rsttemp As ADODB.Recordset
Set rsttemp = myConnection.Execute("Select distinct InstrumentID, SectionCode from tbLabInstruments where InstrumentID = '" & mInstID & "'")
cboSectionCode.Clear
If rsttemp.RecordCount > 0 Then
    With cboSectionCode
        rsttemp.MoveFirst
        Do While Not rsttemp.EOF
            .AddItem rsttemp.Fields("SectionCode").Value
            rsttemp.MoveNext
        Loop
    End With
End If

If rsttemp.RecordCount = 1 Then
    cboSectionCode.enabled = False
    cboSectionCode.ListIndex = 0
ElseIf rsttemp.RecordCount = 0 Then
    cboSectionCode.enabled = False
Else
    cboSectionCode.enabled = True
    cboSectionCode.ListIndex = 0
End If
'findCboIndex cboSectionCode, InstrumentID
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Private Sub optInstrument_Click()
    FillCboInstrumentID
End Sub

Private Sub optTemplate_Click()
    FillCboSection
End Sub

Private Sub txtOther_Change()
    If Len(Trim(txtOther.text)) = 0 And cboInstrumentID.text = "*NEW" Then
        cmdOk.enabled = False
    Else
        cmdOk.enabled = True
    End If
End Sub

Private Sub txtOther_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Public Property Let wShowBlank(ByVal vNewValue As Boolean)
    yShowBlank = vNewValue
End Property

Public Property Let wTemplateOnly(ByVal vNewValue As Boolean)
    yTemplateOnly = vNewValue
End Property

