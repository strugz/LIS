VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmPhysician 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Physicians"
   ClientHeight    =   7350
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12255
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   12255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   12870
      TabIndex        =   10
      Top             =   2460
      Width           =   5115
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Physicians]"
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
         TabIndex        =   11
         Top             =   150
         Width           =   2205
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   6795
      Index           =   0
      Left            =   60
      TabIndex        =   12
      Top             =   30
      Width           =   12105
      Begin VB.ComboBox cboFormat 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   8910
         Style           =   2  'Dropdown List
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   240
         Width           =   3075
      End
      Begin VB.TextBox txtSufix 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   240
         Width           =   2895
      End
      Begin VB.TextBox txtPrefix 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   990
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   240
         Width           =   2895
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   8010
         TabIndex        =   7
         Top             =   1050
         Width           =   1965
      End
      Begin VB.TextBox txtRoom 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         TabIndex        =   5
         Top             =   1320
         Width           =   2895
      End
      Begin VB.TextBox txtLicense 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1200
         TabIndex        =   4
         Top             =   1320
         Width           =   2895
      End
      Begin VB.TextBox txtMiddleName 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8910
         TabIndex        =   2
         Top             =   600
         Width           =   3105
      End
      Begin VB.TextBox txtFirstName 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         TabIndex        =   1
         Top             =   600
         Width           =   2895
      End
      Begin VB.TextBox txtLastName 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   990
         TabIndex        =   0
         Top             =   600
         Width           =   2895
      End
      Begin VB.TextBox txtMedTech 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   960
         Width           =   6615
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   10050
         TabIndex        =   6
         Top             =   1050
         Width           =   1965
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   4755
         Left            =   90
         TabIndex        =   8
         Top             =   1920
         Width           =   11925
         _ExtentX        =   21034
         _ExtentY        =   8387
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         FocusRect       =   0
         GridLinesFixed  =   1
         SelectionMode   =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Format:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   8
         Left            =   8340
         TabIndex        =   25
         Top             =   300
         Width           =   540
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Sufix:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   7
         Left            =   4410
         TabIndex        =   24
         Top             =   300
         Width           =   420
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Prefix:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   6
         Left            =   480
         TabIndex        =   22
         Top             =   300
         Width           =   465
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Suite:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   5
         Left            =   4470
         TabIndex        =   20
         Top             =   1380
         Width           =   405
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "License:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   4
         Left            =   540
         TabIndex        =   19
         Top             =   1380
         Width           =   615
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Middle Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   7920
         TabIndex        =   18
         Top             =   660
         Width           =   945
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "First Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   4080
         TabIndex        =   17
         Top             =   630
         Width           =   810
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Last Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   150
         TabIndex        =   16
         Top             =   660
         Width           =   810
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Display Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   150
         TabIndex        =   13
         Top             =   990
         Width           =   1020
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   615
      Index           =   1
      Left            =   60
      TabIndex        =   14
      Top             =   6750
      Width           =   12105
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   375
         Left            =   60
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   180
         Width           =   1155
      End
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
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
         Left            =   10860
         TabIndex        =   9
         Top             =   180
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmPhysician"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstMedtech As ADODB.Recordset


Private Sub cboFormat_Change()
Select Case cboFormat.Text
    Case "Upper Case"
        txtMedtech.Text = StrConv(txtMedtech.Text, vbUpperCase)
    Case "Proper Case"
        txtMedtech.Text = StrConv(txtMedtech.Text, vbProperCase)
    Case "Lower Case"
        txtMedtech.Text = StrConv(txtMedtech.Text, vbLowerCase)
End Select
End Sub

Private Sub cboFormat_Click()
cboFormat_Change
End Sub

Private Sub cmdAdd_Click()
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
tempStr = Trim(Replace(txtMedtech.Text, "'", "''"))
If cmdAdd.Caption = "Add" Then
    If Len(Trim(txtMedtech)) > 0 Then
        With myCommand
            .ActiveConnection = myConnection
            .CommandType = adCmdStoredProc
            .CommandText = "sp_Physician_IU"
            .Parameters("@drID") = 0
            .Parameters("@drName") = txtMedtech
            .Parameters("@drLastName") = txtLastName.Text
            .Parameters("@drFirstName") = txtFirstName.Text
            .Parameters("@drMiddleName") = txtMiddleName.Text
            .Parameters("@drLicense") = txtLicense.Text
            .Parameters("@drRoom") = txtRoom.Text
            .Execute
        End With
        MsgBox "Record has been successfully saved.", vbOKOnly + vbInformation, "Physician"
        ClearValues
        If txtLastName.Visible Then txtLastName.SetFocus
    End If
ElseIf cmdAdd.Caption = "Update" Then
    If Len(Trim(txtMedtech)) > 0 Then
        With myCommand
            .ActiveConnection = myConnection
            .CommandType = adCmdStoredProc
            .CommandText = "sp_Physician_IU"
            .Parameters("@drID") = msfgResult.TextMatrix(msfgResult.Row, 0)
            .Parameters("@drName") = txtMedtech
            .Parameters("@drLastName") = txtLastName.Text
            .Parameters("@drFirstName") = txtFirstName.Text
            .Parameters("@drMiddleName") = txtMiddleName.Text
            .Parameters("@drLicense") = txtLicense.Text
            .Parameters("@drRoom") = txtRoom.Text
            .Execute
        End With
        MsgBox "Record has been successfully saved.", vbOKOnly + vbInformation, "Physician"
        ClearValues
        msfgResult.Enabled = True
        If txtLastName.Visible Then txtLastName.SetFocus
    End If
End If
rstMedtech.Requery
If rstMedtech.RecordCount > 0 Then
    msfgResult.Visible = True
    Set msfgResult.DataSource = rstMedtech
    setFlexGrid
Else
    msfgResult.Visible = False
End If
SaveSetting "LMS", "PhysicianValues", "Prefix", txtPrefix.Text
SaveSetting "LMS", "PhysicianValues", "Sufix", txtSufix.Text
SaveSetting "LMS", "PhysicianValues", "Format", cboFormat.ListIndex
End Sub

Private Sub cmdCancel_Click()
    ClearValues
    If cmdAdd.Caption = "Update" Then
        cmdAdd.Caption = "Add"
        cmdClose.Cancel = True
        msfgResult.Enabled = True
        If txtLastName.Visible Then txtLastName.SetFocus
    End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
Dim i As Integer
If MsgBox("Are you sure you want to remove this item(s)?", vbYesNo + vbQuestion + vbDefaultButton2, "Delete Item") = vbYes Then
    With msfgResult
        For i = .Row To .RowSel
            myConnection.Execute "Delete from tbPhysician where drName = '" & Replace(.TextMatrix(i, 0), "'", "''") & "'"
        Next i
        rstMedtech.Requery
        If rstMedtech.RecordCount > 0 Then
            msfgResult.Visible = True
            Set msfgResult.DataSource = rstMedtech
            setFlexGrid
        Else
            msfgResult.Visible = False
        End If
    End With
    End If

End Sub


Private Sub Form_Load()
setFormColors Me
fillCboFormat
If DBServerType = "LOCAL DATABASE" Then
    Set rstMedtech = myConnection.Execute("Select drname as [Physician] from tbPhysician order by drname")
ElseIf DBServerType = "MYSQL SERVER" Then
    Set rstMedtech = myConnection.Execute("Select drname ""Physician"" from tbPhysician order by drname")
ElseIf DBServerType = "MSSQL SERVER" Then
    Set rstMedtech = myConnection.Execute("Select drID as [ID], drname as [Physician], drlicense as [License], drRoom as [Room], drlastname as [Last Name], drfirstname as [First Name], drmiddlename as [Middle Name] from tbPhysician order by drid")
End If
If rstMedtech.RecordCount > 0 Then
    msfgResult.Visible = True
    Set msfgResult.DataSource = rstMedtech
    setFlexGrid
    msfgResult.ColSel = 6
Else
    msfgResult.Visible = False
End If
txtPrefix.Text = GetSetting("LMS", "PhysicianValues", "Prefix", "DR.")
txtSufix.Text = GetSetting("LMS", "PhysicianValues", "Sufix", ",MD")
cboFormat.ListIndex = Val(GetSetting("LMS", "PhysicianValues", "Format", "0"))
End Sub

Private Sub setFlexGrid()
With msfgResult
    .Height = .CellHeight * 22
    .ColWidth(0) = (.Width * 0.08) - 8 * 3
    .ColWidth(1) = (.Width * 0.27) - 27 * 3
    .ColWidth(2) = (.Width * 0.13) - 13 * 3
    .ColWidth(3) = (.Width * 0.07) - 7 * 3
    .ColWidth(4) = (.Width * 0.15) - 15 * 3
    .ColWidth(5) = (.Width * 0.15) - 15 * 3
    .ColWidth(6) = (.Width * 0.15) - 10 * 3
End With
End Sub

Private Sub lblTitle_Change()
    Me.Caption = lblTitle.Caption
End Sub

Private Sub msfgResult_DblClick()
With msfgResult
    .Enabled = False
    txtMedtech.Text = .TextMatrix(.Row, 1)
    txtLicense.Text = .TextMatrix(.Row, 2)
    txtRoom.Text = .TextMatrix(.Row, 3)
    txtLastName.Text = .TextMatrix(.Row, 4)
    txtFirstName.Text = .TextMatrix(.Row, 5)
    txtMiddleName.Text = .TextMatrix(.Row, 6)
    txtMedtech.Text = .TextMatrix(.Row, 1)
    cmdCancel.Cancel = True
    cmdAdd.Caption = "Update"
    If txtLastName.Visible Then txtLastName.SetFocus
End With
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
Dim ctr As Integer
With msfgResult
If KeyCode = vbKeyDelete And Shift = 1 Then
    If .Row = .RowSel Then
        If MsgBox("Are you sure you want to remove this item?", vbYesNo + vbQuestion + vbDefaultButton2, "Delete Item") = vbYes Then
            myConnection.Execute "Delete from tbPhysician where drName = '" & Replace(msfgResult.TextMatrix(msfgResult.Row, msfgResult.Col), "'", "''") & "'"
            rstMedtech.Requery
            If rstMedtech.RecordCount > 0 Then
                msfgResult.Visible = True
                Set msfgResult.DataSource = rstMedtech
                setFlexGrid
            Else
                msfgResult.Visible = False
            End If
        End If
    ElseIf .Row <> .RowSel Then
        If MsgBox("Are you sure you want to remove these items?", vbYesNo + vbQuestion + vbDefaultButton2, "Delete Item") = vbYes Then
            If .Row > .RowSel Then
                For ctr = .RowSel To .Row
                    myConnection.Execute "Delete from tbPhysician where drName = '" & Replace(.TextMatrix(ctr, .Col), "'", "''") & "'"
                    rstMedtech.Requery
                Next ctr
            ElseIf .Row < .RowSel Then
                For ctr = .Row To .RowSel
                    myConnection.Execute "Delete from tbPhysician where drName = '" & Replace(.TextMatrix(ctr, .Col), "'", "''") & "'"
                    rstMedtech.Requery
                Next ctr
            End If
            If rstMedtech.RecordCount > 0 Then
                msfgResult.Visible = True
                Set msfgResult.DataSource = rstMedtech
                setFlexGrid
            Else
                msfgResult.Visible = False
            End If
        End If
    End If
End If
End With
End Sub

Private Sub txtFirstName_Change()
    If Len(txtMiddleName.Text) > 0 Then
        txtMedtech.Text = StrConv(Trim(txtPrefix.Text & " " & txtFirstName.Text & " " & Left(txtMiddleName.Text, 1) & ". " & txtLastName.Text), textFormat) & txtSufix.Text
    Else
        txtMedtech.Text = StrConv(Trim(txtPrefix.Text & " " & txtFirstName.Text & " " & txtLastName.Text), textFormat) & txtSufix.Text
    End If
End Sub

Private Sub txtFirstName_GotFocus()
highLight
End Sub

Private Sub txtFirstName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtFirstName_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtLastName_Change()
    If Len(txtMiddleName.Text) > 0 Then
        txtMedtech.Text = StrConv(Trim(txtPrefix.Text & " " & txtFirstName.Text & " " & Left(txtMiddleName.Text, 1) & ". " & txtLastName.Text), textFormat) & txtSufix.Text
    Else
        txtMedtech.Text = StrConv(Trim(txtPrefix.Text & " " & txtFirstName.Text & " " & txtLastName.Text), textFormat) & txtSufix.Text
    End If
End Sub

Private Sub txtLastName_GotFocus()
highLight
End Sub

Private Sub txtLastName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub


Private Sub txtLastName_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtLicense_GotFocus()
highLight
End Sub

Private Sub txtLicense_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtLicense_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtMedTech_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
If KeyCode = vbKeyF5 Then
    
End If
End Sub

Private Sub txtmedtech_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtMiddleName_Change()
    If Len(txtMiddleName.Text) > 0 Then
        txtMedtech.Text = StrConv(Trim(txtPrefix.Text & " " & txtFirstName.Text & " " & Left(txtMiddleName.Text, 1) & ". " & txtLastName.Text), textFormat) & txtSufix.Text
    Else
        txtMedtech.Text = StrConv(Trim(txtPrefix.Text & " " & txtFirstName.Text & " " & txtLastName.Text), textFormat) & txtSufix.Text
    End If
End Sub

Private Sub ClearValues()
    txtLicense.Text = ""
    txtRoom.Text = ""
    txtLastName.Text = ""
    txtFirstName.Text = ""
    txtMiddleName.Text = ""
    txtMedtech.Text = ""
End Sub

Private Sub txtMiddleName_GotFocus()
highLight
End Sub

Private Sub txtMiddleName_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtMiddleName_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtRoom_GotFocus()
highLight
End Sub

Private Sub txtRoom_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn Then keybd_event VK_TAB, 0, 0, 0
End Sub

Private Sub txtRoom_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub fillCboFormat()
With cboFormat
    .AddItem "Upper Case"
    .AddItem "Proper Case"
    .AddItem "Lower Case"
End With
End Sub

Private Function textFormat() As VbStrConv
Select Case cboFormat.Text
    Case "Upper Case"
        textFormat = vbUpperCase
    Case "Proper Case"
        textFormat = vbProperCase
    Case "Lower Case"
        textFormat = vbLowerCase
End Select

End Function
