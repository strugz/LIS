VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmOrganismSelection 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Select Organism"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   5535
   Icon            =   "frmOrganismSelection.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   5535
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkSelectAll 
      Caption         =   "Select All"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   1335
   End
   Begin VB.TextBox txtSearch 
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5295
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "Copy"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4200
      TabIndex        =   1
      Top             =   5760
      Width           =   1215
   End
   Begin MSComctlLib.ListView lvOrganismSelect 
      Height          =   4695
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   8281
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   2
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "ORGANISM"
         Object.Width           =   8819
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "OrganismID"
         Object.Width           =   0
      EndProperty
   End
   Begin VB.Label lblrowcount 
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   5880
      Width           =   1575
   End
End
Attribute VB_Name = "frmOrganismSelection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim AntibioticsToCopy As String
Dim OrgID As Integer

Private Sub chkSelectAll_Click()
 Dim i As Integer
 
If chkSelectAll.value = 1 Then
    For i = 1 To lvOrganismSelect.ListItems.Count
       lvOrganismSelect.ListItems.item(i).Checked = True
    Next
ElseIf chkSelectAll.value = 0 Then
    For i = 1 To lvOrganismSelect.ListItems.Count
       lvOrganismSelect.ListItems.item(i).Checked = False
    Next
    
End If

End Sub

Private Sub cmdOk_Click()
 Dim list As ListItem
 Dim i As Integer
 Dim tempOrgID As String
 
 
 Copy = MsgBox("COPY " & AntibioticsToCopy & "  ANTIBIOTICS to selected item ?", vbYesNo + vbQuestion + vbDefaultButton2, "Copy")

 If Copy = vbYes Then
 
         Set rs = New ADODB.Recordset
          For i = 1 To lvOrganismSelect.ListItems.Count
                    If lvOrganismSelect.ListItems.item(i).Checked = True Then
                    tempOrgID = lvOrganismSelect.ListItems.item(i).ListSubItems.item(1)
                 
                        statement = "INSERT INTO tbMBioProfiledOrganism(OrganismID,AntID,ResultType,ProfileCOde,Testvalue,ExamID,[Group],Sort) " _
                                  & "SELECT  '" & tempOrgID & "',AntID,ResultType, concat('" & tempOrgID & "', '-',AntID),Testvalue,ExamID,[Group],Sort  FROM  tbMBioProfiledOrganism " _
                                  & "WHERE examid='" & frmSettings.examcode & "' and OrganismID='" & OrgID & "' "
                                  con.Execute statement, , adCmdText
                    Else
                    End If
          Next
          
ElseIf Copy = vbNo Then
Exit Sub

End If

frmSettings.loadOrganismList
frmSettings.loadProfile
frmSettings.cmdAddOrganism.Enabled = True
frmSettings.txtSearch.Enabled = True
frmSettings.cmdCopyAntibiotics.Enabled = False
frmSettings.cmdRemoveAntibiotics.Enabled = False
frmSettings.cmdAntibioticlist.Enabled = False
MsgBox "Copy successful!", vbInformation, "Success!"
Unload Me

End Sub

Private Sub Form_Load()
 AntibioticsToCopy = frmCopyAntibiotics.lvProfiledOrganism.SelectedItem.SubItems(1)
 GetOrgID
 OrganismtoCopy
 lblrowcount.Caption = lvOrganismSelect.ListItems.Count & " rows"
 

End Sub
Public Sub OrganismtoCopy()
 Dim list As ListItem
    
  rs.Open " select distinct a.OrgID,a.Organism from tbMBioOrganism as a" _
             & " left join tbMBioProfiledOrganism as b on a.orgid=b.organismid", con, adOpenStatic, adLockOptimistic
              
                Do While Not rs.EOF
                    Set list = lvOrganismSelect.ListItems.Add(, , Trim$(rs!Organism))
                    list.SubItems(1) = "" & Trim$(rs!OrgID)
                    rs.MoveNext
                Loop
   
End Sub

Private Sub GetOrgID()
On Error GoTo catch

 Set rs = New ADODB.Recordset
    rs.Open "select OrgID from tbmbioOrganism " _
           & "where Organism = '" & AntibioticsToCopy & "'", con, adOpenStatic, adLockOptimistic
      

     Do Until rs.EOF
            OrgID = Trim$(rs!OrgID)
        
            rs.MoveNext
        Loop
   
    rs.Close
    Set rs = Nothing
 
Exit Sub

catch:
Exit Sub
End Sub

Private Sub txtSearch_Change()
Dim strMatch As String
Dim i As Long

    strMatch = LCase$(Me.txtSearch.Text)
    With Me.lvOrganismSelect
        If Len(strMatch) <> 0 Then

            For i = 1 To Me.lvOrganismSelect.ListItems.Count

                 If Left$(LCase$(.ListItems.item(i).Text), Len(strMatch)) = strMatch Then
                     .ListItems(i).Bold = True
                     .ListItems.item(i).EnsureVisible
            
                            If .ListItems(i).Bold = True Then
                               .ListItems(i).ForeColor = vbRed
                            End If
                          
                 Else
                     .ListItems(i).ForeColor = vbBlack
                     .ListItems(i).Bold = False
                End If
    
            Next
        Else
            For i = 1 To Me.lvOrganismSelect.ListItems.Count
                 .ListItems(i).ForeColor = vbBlack
                 .ListItems(i).Bold = False
                 .ListItems(i).Selected = False
                 .BackColor = &H80000005
                
            Next
       End If
    End With
End Sub
