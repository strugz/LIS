VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmPathologist 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Pathologist"
   ClientHeight    =   6735
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10560
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6735
   ScaleWidth      =   10560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox List2 
      Height          =   2595
      Left            =   1500
      TabIndex        =   17
      Top             =   1170
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5520
      Left            =   30
      TabIndex        =   9
      Top             =   660
      Width           =   3795
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   6255
      Index           =   0
      Left            =   3870
      TabIndex        =   2
      Top             =   -60
      Width           =   6645
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear Image"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   690
         TabIndex        =   23
         Top             =   3390
         Width           =   2235
      End
      Begin VB.TextBox txtLicNoDate 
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
         Left            =   1770
         MaxLength       =   10
         TabIndex        =   22
         Top             =   900
         Width           =   4815
      End
      Begin VB.TextBox txtID 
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
         Left            =   420
         Locked          =   -1  'True
         MaxLength       =   150
         TabIndex        =   21
         Top             =   1290
         Visible         =   0   'False
         Width           =   645
      End
      Begin VB.TextBox txtLink 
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
         Left            =   1740
         MaxLength       =   15
         TabIndex        =   20
         Top             =   1650
         Width           =   4845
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
         Height          =   375
         Left            =   4110
         TabIndex        =   16
         Top             =   3390
         Width           =   1215
      End
      Begin VB.ComboBox cboSection 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1770
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1260
         Width           =   4815
      End
      Begin VB.TextBox txtLicNo 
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
         Left            =   1770
         MaxLength       =   15
         TabIndex        =   13
         Top             =   540
         Width           =   4815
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
         Height          =   375
         Left            =   5370
         TabIndex        =   4
         Top             =   3390
         Width           =   1215
      End
      Begin VB.TextBox txtmedtech 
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
         Left            =   1770
         MaxLength       =   150
         TabIndex        =   3
         Top             =   180
         Width           =   4815
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   2355
         Left            =   120
         TabIndex        =   5
         Top             =   3840
         Width           =   6465
         _ExtentX        =   11404
         _ExtentY        =   4154
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         ScrollBars      =   2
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
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   180
         Top             =   2160
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Image picSignature 
         BorderStyle     =   1  'Fixed Single
         Height          =   1335
         Left            =   690
         Stretch         =   -1  'True
         Top             =   2010
         Width           =   5895
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "HIS LinkID:"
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
         Left            =   960
         TabIndex        =   19
         Top             =   1680
         Width           =   750
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "No Record Found"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   60
         TabIndex        =   18
         Top             =   4860
         Width           =   6495
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Section:"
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
         Left            =   1110
         TabIndex        =   14
         Top             =   1320
         Width           =   585
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "License Validity:"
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
         Left            =   510
         TabIndex        =   12
         Top             =   960
         Width           =   1185
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "License Number:"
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
         Left            =   480
         TabIndex        =   11
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Pathologist Name:"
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
         Left            =   420
         TabIndex        =   6
         Top             =   240
         Width           =   1275
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   615
      Index           =   1
      Left            =   0
      TabIndex        =   7
      Top             =   6120
      Width           =   10515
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
         Left            =   9270
         TabIndex        =   8
         Top             =   150
         Width           =   1155
      End
   End
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   6360
      TabIndex        =   0
      Top             =   1650
      Width           =   2805
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Pathologist]"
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
         TabIndex        =   1
         Top             =   150
         Width           =   2295
      End
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "SECTION"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   60
      TabIndex        =   10
      Top             =   180
      Width           =   1575
   End
End
Attribute VB_Name = "frmPathologist"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstMedtech As ADODB.Recordset
Public myStream As New ADODB.Stream

Private Sub cmdAdd_Click()
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
If Len(Trim(picSignature.ToolTipText)) > 0 Then getSignature
If cmdAdd.Caption = "Add" Then
    tempStr = Trim(Replace(txtmedtech.text, "'", "''"))
    Set rstTemp = myConnection.Execute("Select * from tblabpathologists where pathologist = '" & tempStr & "'")
    If rstTemp.RecordCount > 0 Then
        MsgBox "Name already exists.", vbOKOnly + vbInformation, "Pathologist"
    Else
        If Len(Trim(txtmedtech)) > 0 Then
                With mycommand
                    .ActiveConnection = myConnection
                    .CommandType = adCmdStoredProc
                    .CommandText = "sp_Pathologists_Add"
                    If Len(Trim(picSignature.ToolTipText)) > 0 Then
                        .Parameters("@Signature") = myStream.Read
                    Else
                        .Parameters("@Signature") = Null
                    End If
                    .Parameters("@Pathologist") = txtmedtech.text
                    .Parameters("@Default") = 0
                    .Parameters("@SectionDefault") = cboSection.text
                    .Parameters("@LicenseNo") = txtLicNo.text
                    .Parameters("@LicenseValidity") = txtLicNoDate.text
                    .Parameters("@HISLinkID") = txtLink.text
                    .Execute
                End With
            MsgBox "Record has been successfully saved.", vbOKOnly + vbInformation, "Med.Tech."
        End If
        txtmedtech = ""
        txtLicNo.text = ""
        txtLicNo.text = ""
        txtLink.text = ""
        txtID.text = ""
        Set picSignature.Picture = Nothing
        rstMedtech.Requery
        If rstMedtech.RecordCount > 0 Then
            msfgResult.Visible = True
            Set msfgResult.DataSource = rstMedtech
            setFlexGrid
        Else
            msfgResult.Visible = False
        End If
    End If
Else
    If Len(Trim(txtmedtech)) > 0 Then
        With mycommand
            .ActiveConnection = myConnection
            .CommandType = adCmdStoredProc
            .CommandText = "sp_Pathologists_Update"
            If myStream.State = adStateOpen Then
                If myStream.Size > 0 Then
                    .Parameters("@Signature") = myStream.Read
                Else
                    .Parameters("@Signature") = Null
                End If
            Else
                .Parameters("@Signature") = Null
            End If
            .Parameters("@Pathologist") = txtmedtech.text
            .Parameters("@Default") = 0
            .Parameters("@SectionDefault") = cboSection.text
            .Parameters("@LicenseNo") = txtLicNo.text
            .Parameters("@LicenseValidity") = txtLicNoDate.text
            .Parameters("@HISLinkID") = txtLink.text
            .Parameters("@PathologistID") = txtID.text
            .Execute
        End With
        MsgBox "Record has been successfully updated.", vbOKOnly + vbInformation, "Med.Tech."
        txtmedtech = ""
        txtLicNo.text = ""
        txtLicNoDate.text = ""
        txtLink.text = ""
        txtID.text = ""
        Set picSignature.Picture = Nothing
        rstMedtech.Requery
        If rstMedtech.RecordCount > 0 Then
            msfgResult.Visible = True
            Set msfgResult.DataSource = rstMedtech
            setFlexGrid
        Else
            msfgResult.Visible = False
        End If
    End If
End If
End Sub

Private Sub cmdCancel_Click()
    txtID.text = ""
End Sub

Private Sub cmdClear_Click()
    If myStream.State = adStateOpen Then myStream.Close
    picSignature.Picture = Nothing
    picSignature.ToolTipText = ""
    cmdClear.Visible = False
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub Form_Load()
setFormColors Me
FillSection
List1.ListIndex = 0
txtLicNoDate.text = ""
cmdCancel.Visible = False
cmdClear.Visible = False
End Sub

Private Sub setFlexGrid()
With msfgResult
    .height = .CellHeight * 9
    If .Rows > 11 Then
        .ColWidth(0) = .Width * 1 - (100 * 3)
    Else
        .ColWidth(0) = .Width
    End If
    .ColWidth(1) = 0
End With
End Sub

Private Sub lblTitle_Change()
    Me.Caption = lblTitle.Caption
End Sub

Private Sub List1_Click()
List2.ListIndex = List1.ListIndex
cboSection.ListIndex = List1.ListIndex
FillPathologist List2.text
End Sub

Private Sub msfgResult_DblClick()
If Len(Trim(txtID.text)) = 0 Then
    txtID.text = msfgResult.TextMatrix(msfgResult.row, 1)
End If
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete And Shift = 1 Then
    If MsgBox("Are you sure you want to remove this item?", vbYesNo + vbQuestion + vbDefaultButton2, "Delete Item") = vbYes Then
        myConnection.Execute "Delete from tblabpathologists where PathologistID = '" & msfgResult.TextMatrix(msfgResult.row, 1) & "'"
        rstMedtech.Requery
        If rstMedtech.RecordCount > 0 Then
            msfgResult.Visible = True
            Set msfgResult.DataSource = rstMedtech
            setFlexGrid
        Else
            msfgResult.Visible = False
        End If
    End If
End If
End Sub

Private Sub picSignature_Click()
If txtmedtech.enabled Then
    With CommonDialog1
        .DefaultExt = "png"
        .ShowOpen
        picSignature.ToolTipText = .Filename
    End With
    If Len(Trim(picSignature.ToolTipText)) > 0 Then
        picSignature.Picture = LoadPicture(picSignature.ToolTipText, vbLPCustom, , 2205, 4665)
        cmdClear.Visible = True
        cmdClear.enabled = True
    End If
End If
End Sub

Private Sub txtID_Change()
If Len(Trim(txtID.text)) > 0 Then
    cmdCancel.Visible = True
    cmdAdd.Caption = "Update"
    msfgResult.enabled = False
    List1.enabled = False
    SetValuesEdit txtID.text
Else
    cmdAdd.enabled = True
    'txtmedtech.enabled = True
    txtmedtech.Locked = False
    cmdCancel.Visible = False
    cmdAdd.Caption = "Add"
    msfgResult.enabled = True
    List1.enabled = True
    txtmedtech.text = ""
    txtLicNo.text = ""
    txtLicNoDate.text = ""
    txtLink.text = ""
    cboSection.ListIndex = findCboIndex(cboSection, List1.text)
    Set picSignature = Nothing
    cmdClear.Visible = False
End If
If Len(Trim(picSignature.ToolTipText)) > 0 Then cmdClear.enabled = True
End Sub

Private Sub SetValuesEdit(mPathologistID As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tblabpathologists where PathologistID = '" & mPathologistID & "'")
If rstTemp.RecordCount > 0 Then
    If Len(rstTemp.Fields("Signature").Value) > 0 Then
        If myStream.State = adStateOpen Then myStream.Close
        With myStream
            .Type = adTypeBinary
            .Open
            .Write rstTemp.Fields("Signature").Value
            .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & mPathologistID & ".lms", adSaveCreateOverWrite
            picSignature.ToolTipText = IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & mPathologistID & ".lms"
            cmdClear.Visible = True
        End With
        picSignature.Picture = LoadPicture(picSignature.ToolTipText, vbLPCustom, , 2205, 4665)
    End If
    txtmedtech.text = rstTemp.Fields("Pathologist").Value
    txtLicNo.text = rstTemp.Fields("LicenseNo").Value
    txtLicNoDate.text = rstTemp.Fields("LicenseValidity").Value
    txtLink.text = rstTemp.Fields("HISLinkID").Value & ""
    cboSection.ListIndex = findCboIndex(cboSection, rstTemp.Fields("SectionDefault").Value & "")
Else
    txtID.text = ""
End If
Set rstTemp = myConnection.Execute("Select top 1 pathologist from tbLabRequestLog where pathologist = '" & txtmedtech.text & "'")
If rstTemp.RecordCount > 0 Then
    If Len(Trim(picSignature.ToolTipText)) > 0 Then
        'txtmedtech.enabled = False
        txtmedtech.Locked = True
        cmdClear.enabled = False
    Else
        'txtmedtech.enabled = True
        txtmedtech.Locked = False
        cmdClear.enabled = True
    End If
End If
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String, Optional mSetFocus As Boolean = False) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .text = texttofind Then
            findCboIndex = .ListIndex
            If mSetFocus Then
                If cboTemp.Visible And cboTemp.enabled Then cboTemp.SetFocus
            End If
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
    If mSetFocus Then cboTemp.SetFocus
End With
End Function

Private Sub txtmedtech_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 47 Then KeyAscii = 0
    If KeyAscii = 92 Then KeyAscii = 0
    If KeyAscii = 60 Then KeyAscii = 0
    If KeyAscii = 62 Then KeyAscii = 0
    If KeyAscii = 124 Then KeyAscii = 0
    If KeyAscii = 58 Then KeyAscii = 0
    If KeyAscii = 34 Then KeyAscii = 0
    If KeyAscii = 63 Then KeyAscii = 0
    If KeyAscii = 42 Then KeyAscii = 0
End Sub

Private Sub FillSection()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select Distinct SectionName, SectionCode from tblabsection")
List1.AddItem "ALL"
List2.AddItem "ALL"
cboSection.AddItem "ALL"
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        List1.AddItem rstTemp.Fields("SectionName").Value
        List2.AddItem rstTemp.Fields("SectionCode").Value
        cboSection.AddItem rstTemp.Fields("SectionCode").Value
        rstTemp.MoveNext
    Loop
End If
End Sub

Private Sub FillPathologist(mSection As String)
If sectionCode = "PULMO" Then
    lblTitle.Caption = "Build File - [Pulmonologist]"
    lblText(0).Caption = "Pulmonologist Name:"
    Set rstMedtech = myConnection.Execute("Select Pathologist as [Pulmonologist], PathologistID from tblabpathologists where isnull(SectionDefault,'ALL') = '" & mSection & "'")
Else
    lblTitle.Caption = "Build File - [Pathologist]"
    lblText(0).Caption = "Pathologist Name:"
    Set rstMedtech = myConnection.Execute("Select Pathologist, PathologistID from tblabpathologists where isnull(SectionDefault,'ALL') = '" & mSection & "'")
End If
If rstMedtech.RecordCount > 0 Then
    msfgResult.Visible = True
    Set msfgResult.DataSource = rstMedtech
    setFlexGrid
Else
    msfgResult.Visible = False
End If
End Sub

Private Sub getSignature()
If myStream.State = adStateOpen Then myStream.Close
With myStream
    .Type = adTypeBinary
    .Open
    .LoadFromFile picSignature.ToolTipText
End With
End Sub

