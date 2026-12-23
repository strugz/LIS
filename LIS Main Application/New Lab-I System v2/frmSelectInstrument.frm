VERSION 5.00
Begin VB.Form frmSelectInstrument 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Select Instrument"
   ClientHeight    =   1530
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4560
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1530
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboHostID 
      Height          =   330
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   540
      Width           =   3345
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "Ok"
      Default         =   -1  'True
      Height          =   375
      Left            =   3060
      TabIndex        =   2
      Top             =   1080
      Width           =   1365
   End
   Begin VB.ComboBox cboInstrumentID 
      Height          =   330
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   3345
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1620
      TabIndex        =   0
      Top             =   1080
      Width           =   1365
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Instrument ID:"
      Height          =   210
      Left            =   60
      TabIndex        =   3
      Top             =   180
      Width           =   975
   End
End
Attribute VB_Name = "frmSelectInstrument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ySectionCode As String
Private ListLoad As Boolean

Private Sub cboInstrumentID_Change()
    cboInstrumentID_Click
End Sub

Private Sub cboInstrumentID_Click()
    If Not ListLoad Then
        FillCboHostID cboInstrumentID.Text
        If cboHostID.ListCount = 1 Then
            cboHostID.ListIndex = 0
        ElseIf cboHostID.ListCount > 1 Then
            cboHostID.ListIndex = findCboIndex(cboHostID, GetSetting("LMS", "InstrumentSelect", cboInstrumentID.Text, ""))
        End If
    End If
End Sub

Private Sub cmdCancel_Click()
    ReturnValue = ""
    Unload Me
End Sub

Private Sub cmdOK_Click()
    ReturnValue = cboInstrumentID.Text & "|" & cboHostID.Text
    SaveSetting "LMS", "InstrumentSelect", ySectionCode, cboInstrumentID.Text
    SaveSetting "LMS", "InstrumentSelect", cboInstrumentID.Text, cboHostID.Text
    Unload Me
End Sub

Private Sub Form_Activate()
    Me.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    Label2.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    ListLoad = False
    FillCboInstrument
    If cboInstrumentID.ListCount > 0 Then
        If cboInstrumentID.ListCount = 1 Then
            ListLoad = True
            cboInstrumentID.ListIndex = 0
            ListLoad = False
        Else
            ListLoad = True
            cboInstrumentID.ListIndex = findCboIndex(cboInstrumentID, GetSetting("LMS", "InstrumentSelect", ySectionCode, ""))
            ListLoad = False
        End If
        cboInstrumentID_Click
        If cmdOK.Visible Then cmdOK.SetFocus
        If cboInstrumentID.ListCount = 1 And cboHostID.ListCount = 1 Then
            cmdOK_Click
        End If
    Else
        Unload Me
    End If
End Sub

Private Sub FillCboInstrument()
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select Distinct InstrumentNumber, InstrumentID from tbLabInstruments where SectionCode='" & ySectionCode & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboInstrumentID.Clear
    Do While Not rstTemp.EOF
        With cboInstrumentID
            .AddItem Trim(rstTemp.Fields("InstrumentID").Value & "")
        End With
        rstTemp.MoveNext
    Loop
End If
End Sub

Private Sub FillCboHostID(mInstrumentId As String)
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select Distinct * from tbLabInstrumentsHosts where InstrumentID='" & mInstrumentId & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    cboHostID.Clear
    Do While Not rstTemp.EOF
        With cboHostID
            .AddItem Trim(rstTemp.Fields("HostID").Value & "")
        End With
        rstTemp.MoveNext
    Loop
End If
End Sub


Public Property Let wSectionCode(ByVal vNewValue As String)
    ySectionCode = vNewValue
End Property
