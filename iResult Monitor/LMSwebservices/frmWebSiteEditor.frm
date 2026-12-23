VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmWebSiteEditor 
   BackColor       =   &H00404040&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Page Creator"
   ClientHeight    =   11085
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   20400
   ClipControls    =   0   'False
   ControlBox      =   0   'False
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
   ScaleHeight     =   11085
   ScaleWidth      =   20400
   StartUpPosition =   2  'CenterScreen
   Begin RichTextLib.RichTextBox rtbTemp 
      Height          =   345
      Left            =   3690
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   960
      Visible         =   0   'False
      Width           =   435
      _ExtentX        =   767
      _ExtentY        =   609
      _Version        =   393217
      Enabled         =   -1  'True
      TextRTF         =   $"frmWebSiteEditor.frx":0000
   End
   Begin VB.PictureBox Picture3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   3660
      ScaleHeight     =   375
      ScaleWidth      =   16635
      TabIndex        =   3
      Top             =   30
      Width           =   16695
      Begin VB.CommandButton cmdBrowser 
         Caption         =   "Preview in browser"
         Enabled         =   0   'False
         Height          =   345
         Left            =   1170
         TabIndex        =   8
         Top             =   30
         Width           =   2055
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Save"
         Enabled         =   0   'False
         Height          =   345
         Left            =   30
         TabIndex        =   4
         Top             =   30
         Width           =   1125
      End
   End
   Begin VB.PictureBox Picture2 
      Align           =   2  'Align Bottom
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   20340
      TabIndex        =   2
      Top             =   10620
      Width           =   20400
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   375
         Left            =   18930
         TabIndex        =   7
         Top             =   30
         Width           =   1365
      End
   End
   Begin RichTextLib.RichTextBox rtbEditor 
      Height          =   4875
      Left            =   3660
      TabIndex        =   1
      Top             =   900
      Width           =   11565
      _ExtentX        =   20399
      _ExtentY        =   8599
      _Version        =   393217
      BackColor       =   16777215
      Enabled         =   0   'False
      ScrollBars      =   3
      Appearance      =   0
      RightMargin     =   20000
      AutoVerbMenu    =   -1  'True
      TextRTF         =   $"frmWebSiteEditor.frx":0077
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   10575
      Left            =   0
      ScaleHeight     =   10545
      ScaleWidth      =   3615
      TabIndex        =   0
      Top             =   30
      Width           =   3645
      Begin VB.CommandButton Command1 
         Caption         =   "Open Location"
         Height          =   330
         Left            =   2130
         TabIndex        =   25
         Top             =   390
         Width           =   1425
      End
      Begin VB.CommandButton cmdRemoveFile 
         Caption         =   "Remove File"
         Enabled         =   0   'False
         Height          =   435
         Left            =   1800
         TabIndex        =   24
         Top             =   10080
         Width           =   1725
      End
      Begin VB.VScrollBar VScroll1 
         Enabled         =   0   'False
         Height          =   4215
         Left            =   3240
         TabIndex        =   23
         Top             =   5820
         Width           =   255
      End
      Begin VB.CommandButton cmdAddFile 
         Caption         =   "Add File"
         Enabled         =   0   'False
         Height          =   435
         Left            =   60
         TabIndex        =   21
         Top             =   10080
         Width           =   1725
      End
      Begin MSComDlg.CommonDialog cdOpen 
         Left            =   2550
         Top             =   5190
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   345
         Left            =   1200
         TabIndex        =   15
         Top             =   5040
         Width           =   1125
      End
      Begin VB.CommandButton cmdAddEdit 
         Caption         =   "Add/Edit"
         Height          =   345
         Left            =   60
         TabIndex        =   14
         Top             =   5040
         Width           =   1125
      End
      Begin VB.CommandButton cmdCreate 
         Caption         =   "Create"
         Height          =   315
         Left            =   2640
         TabIndex        =   13
         Top             =   780
         Width           =   915
      End
      Begin VB.TextBox txtSiteProfile 
         Height          =   315
         Left            =   60
         TabIndex        =   12
         Top             =   780
         Width           =   2565
      End
      Begin VB.ListBox lstTemplate 
         Height          =   3840
         Left            =   60
         TabIndex        =   10
         Top             =   1170
         Width           =   3465
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResources 
         Height          =   4275
         Left            =   60
         TabIndex        =   9
         Top             =   5790
         Width           =   3465
         _ExtentX        =   6112
         _ExtentY        =   7541
         _Version        =   393216
         FixedCols       =   0
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.ComboBox cboSiteProfile 
         Height          =   330
         Left            =   60
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   390
         Width           =   2055
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Resources"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   90
         TabIndex        =   11
         Top             =   5520
         Width           =   3435
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Site Profile"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   90
         TabIndex        =   6
         Top             =   30
         Width           =   3435
      End
   End
   Begin RichTextLib.RichTextBox rtbCSS 
      Height          =   4875
      Left            =   15240
      TabIndex        =   16
      Top             =   900
      Width           =   5115
      _ExtentX        =   9022
      _ExtentY        =   8599
      _Version        =   393217
      BackColor       =   16777215
      Enabled         =   0   'False
      ScrollBars      =   3
      Appearance      =   0
      RightMargin     =   10000
      AutoVerbMenu    =   -1  'True
      TextRTF         =   $"frmWebSiteEditor.frx":00F7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin RichTextLib.RichTextBox rtbScript 
      Height          =   4395
      Left            =   9420
      TabIndex        =   17
      Top             =   6210
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   7752
      _Version        =   393217
      BackColor       =   16777215
      Enabled         =   0   'False
      ScrollBars      =   3
      Appearance      =   0
      RightMargin     =   10000
      AutoVerbMenu    =   -1  'True
      TextRTF         =   $"frmWebSiteEditor.frx":0177
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin RichTextLib.RichTextBox rtbPreProcess 
      Height          =   4395
      Left            =   3660
      TabIndex        =   27
      Top             =   6210
      Width           =   5745
      _ExtentX        =   10134
      _ExtentY        =   7752
      _Version        =   393217
      BackColor       =   16777215
      Enabled         =   0   'False
      ScrollBars      =   3
      Appearance      =   0
      RightMargin     =   20000
      AutoVerbMenu    =   -1  'True
      TextRTF         =   $"frmWebSiteEditor.frx":01F7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00C00000&
      Caption         =   "PREPROCESSOR"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   405
      Left            =   3660
      TabIndex        =   26
      Top             =   5790
      Width           =   5715
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00C00000&
      Caption         =   "SCRIPT"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   405
      Left            =   9420
      TabIndex        =   20
      Top             =   5790
      Width           =   10935
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00C00000&
      Caption         =   "CSS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   405
      Left            =   15240
      TabIndex        =   19
      Top             =   480
      Width           =   5115
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00C00000&
      Caption         =   " HTML"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   405
      Left            =   3660
      TabIndex        =   18
      Top             =   480
      Width           =   11535
   End
End
Attribute VB_Name = "frmWebSiteEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboSiteProfile_Change()
If cboSiteProfile.Text = "[NEW PROFILE]" Then
    txtSiteProfile.Enabled = True
    cmdCreate.Enabled = True
    lstTemplate.Clear
    cmdAddEdit.Enabled = False
    cmdDelete.Enabled = False
    
    cmdAddFile.Enabled = False
    cmdRemoveFile.Enabled = False
    msfgResources.Clear
    msfgResources.rows = 2
Else
    txtSiteProfile.Enabled = False
    cmdCreate.Enabled = False
    OpenProfileConnection App.Path & "\PROFILE\" & cboSiteProfile.Text
    LoadTemplate
    DisplayResources
    cmdAddEdit.Enabled = True
    cmdDelete.Enabled = True
    cmdAddFile.Enabled = True
    cmdRemoveFile.Enabled = True
    ExtractResources
End If
End Sub

Private Sub cboSiteProfile_Click()
cboSiteProfile_Change
End Sub

Private Sub cmdAddEdit_Click()
Dim tempStr As String
Dim rstTemp As ADODB.Recordset
tempStr = InputBox("TemplateName")
If cmdAddEdit.Caption = "Add" And Len(Trim(tempStr)) > 0 Then
    myConnection.Execute "Insert Into Template (TEMPLATENAME) values ('" & tempStr & "')"
    cboSiteProfile_Change
Else
    Set rstTemp = myConnection.Execute("Select * from Template where Templatename = '" & Trim(lstTemplate.Text) & "'")
    If rstTemp.RecordCount = 1 Then
        myConnection.Execute "Update Template set TEMPLATENAME = '" & tempStr & "' where Templatename = '" & Trim(lstTemplate.Text) & "'"
    ElseIf rstTemp.RecordCount = 0 Or rstTemp.RecordCount > 1 Then
        MsgBox "Unable to rename template."
    End If
    cboSiteProfile_Change
End If
End Sub

Private Sub cmdAddFile_Click()
If Len(Dir(App.Path & "\RESOURCES", vbDirectory)) = 0 Then
    MkDir App.Path & "\RESOURCES"
End If
With cdOpen
    .DialogTitle = "Select Report"
    .InitDir = App.Path & "\RESOURCES\"
    .ShowOpen
    If Len(cdOpen.FileName) > 0 Then
        LoadResource cdOpen.FileName
        If Len(Trim(Dir(cdOpen.FileName))) > 0 Then
            SaveResource Trim(Dir(cdOpen.FileName))
            DisplayResources
        End If
    End If
    .FileName = ""
End With
End Sub

Private Sub cmdBrowser_Click()
Shell "C:\Program Files (x86)\Mozilla Firefox\firefox.exe " & myTestIP & ":" & myTestPort, vbMaximizedFocus
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdCreate_Click()
If Len(Trim(txtSiteProfile.Text)) > 0 Then
    CreateProfile txtSiteProfile.Text
    LoadProfileList
End If
End Sub

Private Sub cmdDelete_Click()
If Len(Trim(lstTemplate.Text)) > 0 Then
    If MsgBox("Are you sure you want to remove template " & Trim(lstTemplate.Text) & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Remove Template") = vbYes Then
        myConnection.Execute "Delete from TEMPLATE where TEMPLATENAME = '" & Trim(lstTemplate.Text) & "'"
        cboSiteProfile_Change
        MsgBox "Template has been deleted.", vbOKOnly + vbInformation, "Template Delete"
    End If
End If
End Sub

Private Sub cmdRemoveFile_Click()
Dim mFileName As String
mFileName = Trim(msfgResources.TextMatrix(msfgResources.Row, 1))
If Len(Trim(mFileName)) > 0 Then
    If MsgBox("Are you sure you want to remove the file " & mFileName & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Remove File") = vbYes Then
        myConnection.Execute "Delete from Resources where Filename = '" & mFileName & "'"
        DisplayResources
        CompactDatabase
    End If
End If
End Sub

Private Sub cmdSave_Click()
Dim comTemp As New ADODB.Command
Dim tempStr As String
With comTemp
    .ActiveConnection = myConnection
    .CommandType = adCmdText
    .CommandText = "UPDATE TEMPLATE SET TPHVAL = ?, TPCVAL = ?, TPSVAL = ?,  TPPVAL = ? where TEMPLATENAME = ?"
    .Parameters.Append .CreateParameter("@TPHVAL", adLongVarWChar, adParamInput, IIf(Len(rtbEditor.Text) = 0, 1, Len(rtbEditor.Text)))
    .Parameters.Append .CreateParameter("@TPCVAL", adLongVarWChar, adParamInput, IIf(Len(rtbCSS.Text) = 0, 1, Len(rtbCSS.Text)))
    .Parameters.Append .CreateParameter("@TPSVAL", adLongVarWChar, adParamInput, IIf(Len(rtbScript.Text) = 0, 1, Len(rtbScript.Text)))
    .Parameters.Append .CreateParameter("@TPPVAL", adLongVarWChar, adParamInput, IIf(Len(rtbPreProcess.Text) = 0, 1, Len(rtbPreProcess.Text)))
    .Parameters.Append .CreateParameter("@TEMPLATENAME", adWChar, adParamInput, Len(lstTemplate.Text))
    .Parameters("@TPHVAL") = rtbEditor.Text
    .Parameters("@TPCVAL") = rtbCSS.Text
    .Parameters("@TPSVAL") = rtbScript.Text
    .Parameters("@TPPVAL") = rtbPreProcess.Text
    .Parameters("@TEMPLATENAME") = lstTemplate.Text
    .Execute
End With
Set comTemp = Nothing
tempStr = InsertString(rtbEditor.Text, "<header>", rtbScript.Text)
tempStr = InsertString(tempStr, "<header>", rtbCSS.Text)
tempStr = ProcessHTML(tempStr, rtbPreProcess.Text)
rtbTemp.Text = tempStr
rtbTemp.SaveFile App.Path & "\PAGETEST.HTML", 1
End Sub

Private Sub Command1_Click()
    Shell "explorer " & App.Path & "\PROFILE\", vbNormalFocus
End Sub

Private Sub Form_Load()
    Me.Width = Screen.Width
    Me.Height = Screen.Height
    LoadProfileList
    IsDBconnected = False
    Me.Caption = Me.Caption & " v." & App.Major & "." & App.Minor & "." & App.Revision
'    MsgBox GetUDTDateTime
End Sub

Private Sub LoadProfileList()
Dim sFName As String
With cboSiteProfile
    .Clear
    .AddItem "[NEW PROFILE]"
   sFName = Dir$(App.Path & "\PROFILE\*.LWP")
   While Len(sFName)
      .AddItem sFName
      sFName = Dir$()
   Wend
End With
End Sub

Private Sub LoadTemplate()
Dim rstTemp As ADODB.Recordset
With lstTemplate
    .Clear
    .AddItem "[NEW PAGE]"
    Set rstTemp = myConnection.Execute("Select * from TEMPLATE order by templatename")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("TEMPLATENAME").Value & ""
            rstTemp.MoveNext
        Loop
    End If
.ListIndex = 0
End With
End Sub

Private Sub Form_Resize()
Dim WorkAreaWidth As Long
Dim WorkAreaHeight As Long
WorkAreaWidth = Me.ScaleWidth - Picture1.Width
WorkAreaHeight = Picture1.Height - Picture3.Height

rtbEditor.Width = WorkAreaWidth * 0.6
rtbEditor.Height = (WorkAreaHeight - Label3.Height - Label6.Height) * 0.5
Label3.Width = rtbEditor.Width

rtbCSS.Width = WorkAreaWidth * 0.4
rtbCSS.Height = rtbEditor.Height
Label4.Width = rtbCSS.Width
rtbCSS.Left = rtbEditor.Left + rtbEditor.Width
Label4.Left = rtbCSS.Left

Label6.Top = Picture3.Height + Label3.Height + rtbEditor.Height
Label6.Width = WorkAreaWidth * 0.4
rtbPreProcess.Top = Label6.Top + Label6.Height
rtbPreProcess.Height = rtbEditor.Height
rtbPreProcess.Width = Label6.Width

Label5.Left = Label6.Left + Label6.Width
Label5.Width = WorkAreaWidth * 0.6
Label5.Top = Label6.Top
Label5.Height = Label6.Height
rtbScript.Left = Label5.Left
rtbScript.Top = Label5.Top + Label5.Height
rtbScript.Width = Label5.Width
rtbScript.Height = rtbPreProcess.Height
cmdClose.Left = (Picture2.Left + Picture2.Width) - cmdClose.Width - 100
End Sub

Private Sub lstTemplate_Click()
If lstTemplate.Text = "[NEW PAGE]" Then
    cmdAddEdit.Caption = "Add"
    cmdDelete.Enabled = False
    cmdSave.Enabled = False
    cmdBrowser.Enabled = False
    
    rtbEditor.Text = ""
    rtbCSS.Text = ""
    rtbScript.Text = ""
    rtbPreProcess.Text = ""
    rtbEditor.Enabled = False
    rtbCSS.Enabled = False
    rtbScript.Enabled = False
    rtbPreProcess.Enabled = False
Else
    cmdAddEdit.Caption = "Rename"
    cmdDelete.Enabled = True
    cmdSave.Enabled = True
    cmdBrowser.Enabled = True
    
    
    rtbEditor.Enabled = True
    rtbCSS.Enabled = True
    rtbScript.Enabled = True
    rtbPreProcess.Enabled = True
    rtbEditor.Text = LoadTemplateValues(lstTemplate.Text, "TPHVAL")
    rtbCSS.Text = LoadTemplateValues(lstTemplate.Text, "TPCVAL")
    rtbScript.Text = LoadTemplateValues(lstTemplate.Text, "TPSVAL")
    rtbPreProcess.Text = LoadTemplateValues(lstTemplate.Text, "TPPVAL")
End If
End Sub

Private Function LoadResource(mFileLocation As String) As String
If FileStream.State = adStateOpen Then FileStream.Close
With FileStream
    .Type = adTypeBinary
    .Open
    .LoadFromFile mFileLocation
    LoadResource = CStr(CInt((.Size / 1024))) & "KB"
End With
End Function

Private Sub SaveResource(mFileName As String, Optional mLocation As String = "ROOT")
Dim comTemp As New ADODB.Command
Dim rstTemp As New ADODB.Recordset
Dim ContinueSave As Boolean
Dim mTrans As String
Dim yFileName As String
Set rstTemp = myConnection.Execute("Select FileName from Resources where Filename = '" & mFileName & "'")
If rstTemp.RecordCount > 0 Then
    If MsgBox("Do you want to overwrite " & mFileName & "?", vbYesNo + vbQuestion + vbDefaultButton2, "Overwite File") = vbYes Then
        mTrans = "UPDATE"
    Else
        mTrans = ""
    End If
Else
    mTrans = "INSERT"
End If
Select Case mTrans
    Case "INSERT"
        With comTemp
            yFileName = InputBox("FILE NAME", "Change File Name", mFileName)
            If Len(Trim(yFileName)) = 0 Then
                yFileName = mFileName
            End If
            .ActiveConnection = myConnection
            .CommandType = adCmdText
            .CommandText = "Insert Into RESOURCES (LOCATION, FILENAME, FILE, FILEDATE) values (?,?,?,?)"
            .Parameters.Append .CreateParameter("@LOCATION", adWChar, adParamInput, Len(mLocation))
            .Parameters.Append .CreateParameter("@FILENAME", adWChar, adParamInput, Len(yFileName))
            .Parameters.Append .CreateParameter("@FILE", adLongVarBinary, adParamInput, FileStream.Size)
            .Parameters.Append .CreateParameter("@FILEDATE", adWChar, adParamInput, 16)
            .Parameters("@LOCATION") = mLocation
            .Parameters("@FILENAME") = yFileName
            .Parameters("@FILE") = FileStream.Read
            .Parameters("@FILEDATE") = Format(Now, "MM/dd/yyyy HH:mm")
            .Execute
        End With
        MsgBox "Resource file has been saved successfully.", vbOKOnly + vbInformation, "Resource File"
    Case "UPDATE"
        With comTemp
            .ActiveConnection = myConnection
            .CommandType = adCmdText
            .CommandText = "UPDATE RESOURCES SET FILE=? WHERE FILENAME = ?"
            .Parameters.Append .CreateParameter("@FILE", adLongVarBinary, adParamInput, FileStream.Size)
            .Parameters.Append .CreateParameter("@FILENAME", adWChar, adParamInput, Len(mFileName))
            .Parameters("@FILE") = FileStream.Read
            .Parameters("@FILENAME") = mFileName
            .Execute
        End With
        MsgBox "Resource file has been update successfully.", vbOKOnly + vbInformation, "Resource File"
End Select
Set comTemp = Nothing
Set rstTemp = Nothing
End Sub

Private Sub DisplayResources()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select Location, Filename from Resources order by filename")
If rstTemp.RecordCount > 0 Then
    With msfgResources
        Set .Recordset = rstTemp
    End With
    SetMsfgResources
Else
    msfgResources.Clear
    msfgResources.Row = 1
End If
Set rstTemp = Nothing
End Sub

Private Sub SetMsfgResources()
With msfgResources
    .ColWidth(0) = 0
    .ColWidth(1) = .Width - VScroll1.Width - 80
    If .rows > 16 Then
        VScroll1.Visible = False
    Else
        VScroll1.Visible = True
    End If
End With
End Sub

Private Sub CompactDatabase()
    If myConnection.State = 1 Then myConnection.Close
    DAO.DBEngine.CompactDatabase App.Path & "\PROFILE\" & cboSiteProfile.Text, App.Path & "\PROFILE\t" & cboSiteProfile.Text, dbLangGeneral
    FileCopy App.Path & "\PROFILE\t" & cboSiteProfile.Text, App.Path & "\PROFILE\" & cboSiteProfile.Text
    Kill App.Path & "\PROFILE\t" & cboSiteProfile.Text
    OpenProfileConnection App.Path & "\PROFILE\" & cboSiteProfile.Text
End Sub
