VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSettings 
   BackColor       =   &H00400000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   $"frmSettings.frx":0000
   ClientHeight    =   7215
   ClientLeft      =   7305
   ClientTop       =   3540
   ClientWidth     =   13455
   FillColor       =   &H00FFFFFF&
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSettings.frx":009B
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   7215
   ScaleWidth      =   13455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ProgressBar ProgBar 
      Height          =   255
      Left            =   7320
      TabIndex        =   21
      Top             =   3000
      Visible         =   0   'False
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
   End
   Begin MSComctlLib.StatusBar sBar 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   20
      Top             =   6840
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   20108
            MinWidth        =   20108
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox txtpromt 
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   255
      Left            =   7320
      Locked          =   -1  'True
      TabIndex        =   19
      Text            =   "Double click organism to view antibiotics"
      Top             =   2760
      Width           =   3615
   End
   Begin VB.CommandButton cmdRemoveAntibiotics 
      Caption         =   "Remove Antibiotics"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11040
      TabIndex        =   17
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox txtSearch 
      Height          =   375
      Left            =   120
      TabIndex        =   16
      Top             =   360
      Width           =   4695
   End
   Begin VB.CommandButton cmdAntibioticlist 
      Caption         =   "Add/Edit Antibiotics"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   12240
      TabIndex        =   15
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton cmdReset 
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   13
      Top             =   6240
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton cmdCopyAntibiotics 
      Caption         =   "Copy Antibiotics"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1320
      TabIndex        =   12
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox txtAntUnit 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   11
      Top             =   14040
      Width           =   735
   End
   Begin VB.TextBox txtTestValue 
      BackColor       =   &H8000000C&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3720
      TabIndex        =   10
      Top             =   8760
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtAntID 
      Enabled         =   0   'False
      Height          =   375
      Left            =   960
      TabIndex        =   8
      Top             =   9240
      Width           =   735
   End
   Begin VB.CommandButton cmdAddOrganism 
      Caption         =   "Add Organism"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3720
      TabIndex        =   2
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton cmdDeleteOrganismProfile 
      Caption         =   "Delete Profile"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2520
      TabIndex        =   1
      Top             =   6240
      Width           =   1095
   End
   Begin VB.TextBox txtOrganismName 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      ForeColor       =   &H80000005&
      Height          =   375
      Left            =   960
      TabIndex        =   6
      Top             =   8760
      Width           =   2655
   End
   Begin VB.TextBox txtOrgID 
      Enabled         =   0   'False
      Height          =   375
      Left            =   960
      TabIndex        =   7
      Top             =   8280
      Width           =   735
   End
   Begin MSComctlLib.ListView OrganismProfileList 
      Height          =   5295
      Left            =   0
      TabIndex        =   0
      Top             =   840
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   9340
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483641
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   1
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "ORGANISMS"
         Object.Width           =   176387
      EndProperty
   End
   Begin MSComctlLib.ListView AntibioticProfileList 
      Height          =   6135
      Left            =   4920
      TabIndex        =   3
      Top             =   0
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   10821
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      OLEDragMode     =   1
      OLEDropMode     =   1
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      OLEDragMode     =   1
      OLEDropMode     =   1
      NumItems        =   12
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "ID"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Organism"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "ANTIBIOTICS"
         Object.Width           =   5292
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Unit"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "RESULT TYPE"
         Object.Width           =   2293
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   5
         Text            =   "ProfileCode"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   6
         Text            =   "TEST VALUE"
         Object.Width           =   4410
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   7
         Text            =   "GROUP"
         Object.Width           =   2999
      EndProperty
      BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   8
         Text            =   "SORT ORDER"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   9
         Text            =   "AntID"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   10
         Text            =   "OrganismID"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   11
         Text            =   "AntCode"
         Object.Width           =   0
      EndProperty
   End
   Begin VB.Label lblrowCount 
      BackColor       =   &H00400000&
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   5040
      TabIndex        =   18
      Top             =   6240
      Width           =   2655
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "SEARCH"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   2415
   End
   Begin VB.Label lblProfileCode 
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Enabled         =   0   'False
      Height          =   375
      Left            =   1080
      TabIndex        =   9
      Top             =   14040
      Width           =   2655
   End
   Begin VB.Label AntbcSelect 
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   3720
      TabIndex        =   5
      Top             =   8880
      Visible         =   0   'False
      Width           =   1965
   End
   Begin VB.Label lblAntibioticSelected 
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Enabled         =   0   'False
      Height          =   375
      Left            =   960
      TabIndex        =   4
      Top             =   10200
      Width           =   2655
   End
   Begin VB.Menu mnuSettings 
      Caption         =   "&Settings"
      Index           =   1
      Begin VB.Menu mnuSetup 
         Caption         =   "&Setup"
      End
      Begin VB.Menu mnuImport 
         Caption         =   "&Import Excel File"
      End
      Begin VB.Menu mnuDBSettings 
         Caption         =   "&Database Settings"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuTest 
         Caption         =   "Test"
         Shortcut        =   ^T
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tempstrOrgID() As String
Dim tempstrAntID() As String
Dim ProfileID As Double
Dim OrgID As String
Dim antid As String
Public yExamCode As String
Public status As Integer
Public strExamCode As String
Public examcode As String

Private Sub AntibioticProfileList_Click()
On Error GoTo ErrorHandler
lblAntibioticSelected = AntibioticProfileList.SelectedItem.SubItems(2)
loadAntID
ErrorHandler:

End Sub

Private Sub AntibioticProfileList_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)

 AntibioticProfileList.Sorted = True
    AntibioticProfileList.SortKey = ColumnHeader.SubItemIndex
    If AntibioticProfileList.SortOrder = lvwAscending Then
        AntibioticProfileList.SortOrder = lvwDescending
    Else
        AntibioticProfileList.SortOrder = lvwAscending
    End If

End Sub

Private Sub AntibioticProfileList_DragOver(Source As Control, X As Single, Y As Single, State As Integer)
loadAntID
End Sub

Private Sub AntibioticProfileList_LostFocus()
AntibioticProfileList.HideSelection = False
End Sub
Private Sub cmbResultType_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = 13 Then
        
        If cmbResultType.Text = "MV" Then
           cbMVCV.SetFocus
        Else
           txtGroup.SetFocus
        End If
    
        
    End If
End Sub

Private Sub cmdAddOrganism_Click()
MyConect.con.Close
frmSelectBact.Show 1
End Sub
Private Sub cmdClearOrganismList_Click()
MsgBox "Deleted successfuly", vbInformation, "Deleted!"

    OrganismProfileList.ListItems.Clear
    AntibioticProfileList.ListItems.Clear
    loadOrganismList
    frmFormBuilder.OrganismDetected
       
End Sub

Private Sub cmdAntibioticlist_Click()
frmAntibioticList.strevent = "AddAntibiotics"
frmAntibioticList.lvAntibioticlist.Height = 3975
'frmAntibioticList.examcodeused = yExamCode
frmAntibioticList.Show 1
End Sub

Private Sub cmdCopyAntibiotics_Click()

OrganismProfileList.Enabled = False
OrganismProfileList.BackColor = &H8000000F
con.Close
frmCopyAntibiotics.Show 1
End Sub
Private Sub cmdDeleteOrganismProfile_Click()

If OrganismProfileList.ListItems.Count >= 1 Then
    
    If txtOrganismName.Text = "" Then
        MsgBox "No Organism selected!", vbExclamation, "Warning!"
    
    Else
        delete = MsgBox("Do you want to delete the selected organism and its antibiotics from the list?", vbYesNo + vbQuestion + vbDefaultButton2)

            If delete = vbYes Then
                statement = "delete from tbMBioProfiledOrganism where OrganismID=" & txtOrgID.Text & " and examid='" & frmSettings.examcode & "'"
                con.Execute statement, , adCmdText
                
                AntibioticProfileList.ListItems.Clear
                cmdDeleteOrganismProfile.Enabled = False
                OrganismProfileList.Enabled = True
                OrganismProfileList.BackColor = &H80000005
                cmdAddOrganism.Enabled = True
                cmdCopyAntibiotics.Enabled = False
                cmdReset.Visible = False
                frmFormBuilder.OrganismDetected
                loadOrganismList
                txtpromt.Visible = True
                txtOrgID.Text = ""
                txtOrganismName.Text = ""
                cmdRemoveAntibiotics.Enabled = False
                cmdAntibioticlist.Enabled = False
                MsgBox "Deleted successfuly", vbInformation, "Deleted!"
             
             End If
    End If
Else
    Exit Sub
End If
             If OrganismProfileList.ListItems.Count <= 1 Then
             cmdCopyAntibiotics.Enabled = False
    End If

End Sub

Private Sub cmdRemoveAntibiotics_Click()
frmAntibioticList.strevent = "RemoveAntibiotics"
frmAntibioticList.cmdDelete.Visible = True
frmAntibioticList.cmdAdd.Visible = False
frmAntibioticList.lvAntibioticlist.Height = 5775
frmAntibioticList.Show 1
End Sub
Private Sub cmdReset_Click()

If AntibioticProfileList.ListItems.Count = 0 Then

 Cancel = MsgBox("Cancel profile building?", vbYesNo + vbQuestion + vbDefaultButton2)
      If Cancel = vbYes Then
        OrganismProfileList.Enabled = True
        OrganismProfileList.BackColor = &H80000005
        AntibioticProfileList.Enabled = True
        AntibioticProfileList.BackColor = &H80000005
        txtTestValue.Text = ""
        txtTestValue.BackColor = &H8000000C
        cmdReset.Visible = False
        cmdDeleteOrganismProfile.Enabled = False
        cmdAddOrganism.Enabled = True
        cmdCopyAntibiotics.Enabled = True
        loadOrganismList
        txtOrgID.Text = ""
        txtOrganismName.Text = ""
      Else
        OrganismProfileList.Enabled = False
        OrganismProfileList.BackColor = &H8000000F
        AntibioticProfileList.Enabled = True
        AntibioticProfileList.BackColor = &H80000005
        txtTestValue.Text = ""
        txtTestValue.BackColor = &H8000000C
        cmdReset.Visible = True
        txtOrgID.Text = ""
        txtOrganismName.Text = ""
      End If
Else
 If cmdDeleteOrganismProfile.Enabled = True Then
        OrganismProfileList.Enabled = True
        OrganismProfileList.BackColor = &H80000005
        AntibioticProfileList.Enabled = True
        AntibioticProfileList.BackColor = &H80000005
        txtTestValue.Text = ""
        txtTestValue.BackColor = &H8000000C
        cmdReset.Visible = False
        cmdDeleteOrganismProfile.Enabled = False
        cmdAddOrganism.Enabled = True
        cmdCopyAntibiotics.Enabled = False
        txtOrgID.Text = ""
        txtOrganismName.Text = ""

 End If
End If

AntibioticProfileList.ListItems.Clear
txtpromt.Visible = True
cmdRemoveAntibiotics.Enabled = False
cmdAntibioticlist.Enabled = False
txtSearch.Enabled = True
cmdCopyAntibiotics.Enabled = False
OrganismProfileList.Enabled = True
OrganismProfileList.BackColor = &H80000005
cmdReset.Visible = False
cmdDeleteOrganismProfile.Enabled = False
cmdAddOrganism.Enabled = True
loadOrganismList
End Sub

Private Sub Command1_Click()
Dim delete As String
Dim tempstr As String
tempstr = 42

 delete = "delete from tbMBioProfiledOrganism where AntID Is Null and OrganismID= '" & tempstr & "'"
                con.Execute delete, , adCmdText
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
 Dim CTRL_1 As Boolean
Dim CTRL_2 As Boolean

 If KeyCode = vbInsert Then
       MyConect.con.Close
        frmFormBuilder.Show 1

  End If
   
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)

  If KeyAscii = vbKeyEscape Then
      If cmdReset.Visible = True Then
      cmdReset.value = True

      Else
        Unload Me
        
On Error GoTo catch
        frmFormBuilder.OrganismDetected
catch:
        Exit Sub
  End If
  
  ElseIf KeyAscii = 13 Then
       
        cmdDeleteOrganismProfile.Enabled = True
        On Error GoTo ErrorHandler
        txtOrganismName = OrganismProfileList.SelectedItem.Text
        AntibioticProfileList.ListItems.Clear
        loadProfile
ErrorHandler:
        KeyAscii = 0
  End If

End Sub

Private Sub Form_Load()

Me.BackColor = RGB(1, 75, 107)
lblrowcount.BackColor = RGB(1, 75, 107)
MyConect.StrConect
loadOrganismList
     If OrganismProfileList.ListItems.Count > 0 Then
        cmdCopyAntibiotics.Enabled = False
     Else
    End If

End Sub
Private Sub loadOrganismID()
 Set rs = New ADODB.Recordset
     rs.Open "select OrgID,Organism from tbMBioOrganism where Organism = '" & txtOrganismName.Text & "'", con, adOpenStatic, adLockOptimistic
     
     Do Until rs.EOF
            txtOrgID.Text = Trim$(rs!OrgID)
            rs.MoveNext
        Loop
   
    rs.Close
    Set rs = Nothing
 
Exit Sub
 
End Sub
Public Sub loadOrganismList()
Dim list As ListItem
Dim i As Integer
Dim j As Integer

If Len(strExamCode) > 0 Then
examcode = strExamCode
Else
examcode = yExamCode

End If

On Error GoTo catch
   con.Close
catch:
   con.Open

  rs.Open "select distinct Organism from tbMBioProfiledOrganism as a " _
  & "inner join tbMBioOrganism as b on a.OrganismID=b.OrgID " _
  & " where examID in ('" & frmSettings.examcode & "','0')", con, adOpenStatic, adLockOptimistic

     OrganismProfileList.ListItems.Clear
     Do While Not rs.EOF
        Set list = OrganismProfileList.ListItems.Add(, , Trim$(rs(0)))
        rs.MoveNext
       Loop
     sBar.Panels.item(1) = (OrganismProfileList.ListItems.Count & " Organisms") + "   |   " + (AntibioticProfileList.ListItems.Count & " Antibiotics")
End Sub
Private Sub mnuGenerateDB_Click()
frmPassword.Show 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
 ReturnValue = ""
frmFormBuilder.OrganismDetected
strExamCode = ""
End Sub
Private Sub lblAntibioticSelected_Change()
 loadAntID
End Sub
Private Sub loadAntID()
On Error GoTo catch
 Set rs = New ADODB.Recordset
    rs.Open "select AntID,AntName,AntUnit from tbMBioAntibiotics " _
           & "where AntName = '" & lblAntibioticSelected.Caption & "'", con, adOpenStatic, adLockOptimistic
      

     Do Until rs.EOF
            txtAntID.Text = Trim$(rs!antid)
            txtAntUnit.Text = Trim$(rs!AntUnit)
            rs.MoveNext
        Loop
   
    rs.Close
    Set rs = Nothing
 
Exit Sub

catch:
Exit Sub
End Sub

Private Sub mnuDBSettings_Click()
frmDBSettings.Show 1
End Sub
Private Sub mnuImport_Click()
frmImportExcel.Show 1
End Sub
Private Sub mnuSetup_Click()
frmSetup.Show 1
End Sub
Private Sub mnuTest_Click()
MyConect.con.Close
frmFormBuilder.Show 1
End Sub

Public Sub loadProfile()
Set rs = New ADODB.Recordset


  rs.Open "SELECT a.ProfileID, " _
             & "b.AntName, " _
             & "b.AntUnit, " _
             & "a.ResultType, " _
             & "a.ProfileCode, " _
             & "a.TestValue, " _
             & "a.[Group], " _
             & "a.Sort," _
             & "a.AntID," _
             & "a.OrganismID," _
             & "b.antcode" _
& " FROM tbMBioProfiledOrganism  as a " _
& " INNER JOIN tbMBioAntibiotics as b ON b.AntID = a.AntID " _
& " INNER JOIN tbMBioOrganism as c ON c.OrgID = a.OrganismID " _
& " WHERE Organism = '" & txtOrganismName.Text & "' and examid in ('" & examcode & "','0')" _
& " order by Sort asc", con, adOpenForwardOnly, adLockOptimistic

AntibioticProfileList.ListItems.Clear

  Do While Not rs.EOF
             
          Set list = AntibioticProfileList.ListItems.Add(, , Trim$(rs!ProfileID))
          list.SubItems(2) = "" & Trim$(rs!AntName)
          list.SubItems(3) = "" & Trim$(rs!AntUnit)
          list.SubItems(4) = "" & Trim$(rs!ResultType.value & "")
          list.SubItems(5) = "" & Trim$(rs!ProfileCode.value & "")
          list.SubItems(6) = "" & Trim$(rs!TestValue.value & "")
          list.SubItems(7) = "" & Trim$(rs![Group].value & "")
          list.SubItems(8) = "" & Trim$(rs!sort.value & "")
          list.SubItems(9) = "" & Trim$(rs!antid.value & "")
          list.SubItems(10) = "" & Trim$(rs!OrganismID.value & "")
          list.SubItems(11) = "" & Trim$(rs!Antcode.value & "")

         rs.MoveNext
     Loop
 
     sBar.Panels.item(1) = (OrganismProfileList.ListItems.Count & " Organisms") + "   |   " + (AntibioticProfileList.ListItems.Count & " Antibiotics")
End Sub

Private Sub OrganismProfileList_DblClick()
On Error GoTo catch
txtOrganismName = OrganismProfileList.SelectedItem.Text
    txtpromt.Visible = False
    OrganismProfileList.Enabled = False
    OrganismProfileList.BackColor = &H8000000F
    
    cmdDeleteOrganismProfile.Enabled = True
    cmdAddOrganism.Enabled = False
    cmdCopyAntibiotics.Enabled = False
    cmdReset.Visible = True
    cmdRemoveAntibiotics.Enabled = True
    cmdAntibioticlist.Enabled = True
    txtSearch.Enabled = False
    cmdCopyAntibiotics.Enabled = True
    sBar.Panels.item(1) = (OrganismProfileList.ListItems.Count & " Organisms") + "   |   " + (AntibioticProfileList.ListItems.Count & " Antibiotics") + "   |   " + ("Selected:  " & OrganismProfileList.SelectedItem.Text & "  |")
    
catch:
End Sub

Private Sub OrganismProfileList_KeyDown(KeyCode As Integer, Shift As Integer)
 If KeyCode = 13 Then
    OrganismProfileList.SetFocus
 ElseIf KeyCode = 38 Then
    OrganismProfileList.SetFocus
 ElseIf KeyCode = 40 Then
    OrganismProfileList.SetFocus
 Else
    txtSearch.SetFocus
 End If
End Sub
Private Sub OrganismProfileList_LostFocus()
OrganismProfileList.HideSelection = False
End Sub






Private Sub txtOrganismName_Change()

loadProfile
loadOrganismID

 End Sub
Private Sub txtAntID_Change()
    tempstrAntID = Split(txtAntID, "|", , vbTextCompare)
    antid = Trim$(tempstrAntID(0))
    txtAntID.Text = antid
End Sub

Private Sub SearchOrganisms()
 Dim list As ListItem
 Dim i As Integer
 Dim j As Integer
   
        Set rs = con.Execute(" select distinct OrganismID,Organism from tbMBioProfiledOrganism as a " _
                           & " inner join tbMBioOrganism as b on a.OrganismID=b.OrgID where Organism like '" & txtSearch.Text & "%' and examid in ('" & examcode & "','0')", , adCmdText)
    
        OrganismProfileList.ListItems.Clear

        Do While Not rs.EOF
         Set list = OrganismProfileList.ListItems.Add(, , Trim$(rs(1)))
        rs.MoveNext
        Loop
End Sub

Private Sub txtSearch_Change()
    On Error GoTo ErrorHandler
    loadProfile
    SearchOrganisms
    
    If txtSearch.Text = "" Then
       OrganismProfileList.DropHighlight.Selected = False
    Else
        OrganismProfileList.ListItems(1).Selected = True
        OrganismProfileList.ListItems(1).EnsureVisible
        OrganismProfileList.SetFocus
        txtSearch.SetFocus
    Exit Sub
    End If
    
ErrorHandler:

End Sub

Private Sub txtSearch_KeyDown(KeyCode As Integer, Shift As Integer)

If KeyCode = 38 Then
   OrganismProfileList.SetFocus
ElseIf KeyCode = 40 Then
   OrganismProfileList.SetFocus
Else
   txtSearch.SetFocus
   End If

End Sub

Private Sub txtSearch_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

   If txtSearch.Text = "" Then
   Else
     OrganismProfileList.SetFocus
   End If
     KeyAscii = 0
 End If
End Sub

Private Sub txtTestValue_Change()
If txtTestValue.Text <> "" Then
    txtTestValue.BackColor = &H80000005
    txtTestValue.Enabled = True
Else
    txtTestValue.BackColor = &H8000000C
    txtTestValue.Enabled = False
End If
End Sub
Private Sub txtTestValue_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))

End Sub
Public Property Let frmSettingsExamCode(ByVal vNewValue As String)
  yExamCode = vNewValue
End Property
Public Sub GetProfileID()

    Set rs = New ADODB.Recordset
    rs.Open "select ProfileID  from tbMBioProfiledOrganism where OrganismID='" & txtOrgID & "'", con, adOpenStatic, adLockOptimistic

  
     Do Until rs.EOF
            ProfileID = (Trim$(rs!ProfileID))
            
            rs.MoveNext
        Loop
   
    rs.Close
    Set rs = Nothing
 
Exit Sub
End Sub
Private Sub AntibioticProfileList_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)

    Call LVDragDropMulti(AntibioticProfileList, X, Y)
    sort
    
End Sub

Private Sub AntibioticProfileList_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)

    Set AntibioticProfileList.DropHighlight = AntibioticProfileList.HitTest(X, Y)

End Sub
Public Sub sort()



ProgBar.Visible = True
 
Dim strAntID, strOrganismID As String
                
On Error GoTo none

     For A = 1 To frmSettings.AntibioticProfileList.ListItems.Count
      
            strAntID = frmSettings.AntibioticProfileList.ListItems.item(A).ListSubItems.item(9).Text
    
            statement = "Update a set Sort= " & A & " from tbmbioprofiledOrganism as a " _
            & "where OrganismID= " & txtOrgID.Text & " and AntID=" & strAntID & " and examid= '" & examcode & "'"
            con.Execute statement, , adCmdText
            
            ProgBar.value = A
            sBar.Panels.item(2) = "SORTING..."
   
     Next A
     
none:

 ProgBar.Visible = False
 sBar.Panels.item(2) = ""
End Sub
