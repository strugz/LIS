VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCopyAntibiotics 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   " Copy antibiotics from..."
   ClientHeight    =   3870
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5790
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3870
   ScaleWidth      =   5790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command2 
      Caption         =   "Copy Profile from other Exam"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   5
      Top             =   3240
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Copy to multiple Organism"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2760
      TabIndex        =   4
      Top             =   3240
      Width           =   1695
   End
   Begin VB.CommandButton cmdCopy 
      Caption         =   "Copy"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4560
      TabIndex        =   3
      Top             =   3240
      Width           =   1095
   End
   Begin VB.TextBox txtSearch 
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1680
      TabIndex        =   1
      Top             =   240
      Width           =   3975
   End
   Begin MSComctlLib.ListView lvProfiledOrganism 
      Height          =   2415
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   4260
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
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
      NumItems        =   2
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "OrganismID"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "ORGANISM"
         Object.Width           =   10054
      EndProperty
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Search :"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   2
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "frmCopyAntibiotics"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim OrgToFill As String
Dim OrgID As String
Dim AntibioticsToCopy As String

Private Sub cmdCopy_Click()
CopyAntibiotics
End Sub
Private Sub CopyAntibiotics()
Dim Copy, statement, delete, strOrganismID, strAntiID, strExistProfileCode As String

strOrganismID = frmSettings.txtOrgID.Text

Copy = MsgBox("COPY " & AntibioticsToCopy & "  ANTIBIOTICS " & vbCr & "TO " & OrgToFill & " ?", vbYesNo + vbQuestion + vbDefaultButton2, "Copy")

        If Copy = vbYes Then
                
        statement = "INSERT INTO tbMBioProfiledOrganism(OrganismID,AntID,ResultType,ProfileCOde,Testvalue,ExamID,[Group],Sort) " _
                  & "SELECT  '" & Trim$(frmSettings.txtOrgID.Text) & "',AntID,ResultType, concat('" & strOrganismID & "', '-',AntID),Testvalue,ExamID,[Group],Sort  FROM  tbMBioProfiledOrganism " _
                  & "WHERE examid='" & frmSettings.examcode & "'  and OrganismID='" & OrgID & "' "
                  con.Execute statement, , adCmdText
              
        ElseIf Copy = vbNo Then
        Exit Sub
        
        End If
        delete = "delete from tbMBioProfiledOrganism where AntID Is Null and OrganismID in  ('" & frmSettings.txtOrgID.Text & "','0')"
        con.Execute delete, , adCmdText
              
frmSettings.loadOrganismList
frmSettings.cmdAddOrganism.Enabled = True
frmSettings.cmdReset.Visible = False
frmSettings.txtpromt.Visible = False
frmSettings.txtSearch.Enabled = True
frmSettings.txtOrgID.Text = ""
frmSettings.txtOrganismName.Text = ""
frmSettings.cmdCopyAntibiotics.Enabled = False
frmSettings.cmdRemoveAntibiotics.Enabled = False
frmSettings.cmdAntibioticlist.Enabled = False
MsgBox "Copy successful!", vbInformation, "Success!"
Unload Me

End Sub

Private Sub Command1_Click()
frmOrganismSelection.Show 1
End Sub

Private Sub Command2_Click()

frmSelectLabExam.Show 1
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyEscape Then
  Unload Me

      End If
End Sub

Public Sub loadOrganismList()
Dim list As ListItem
Dim i As Integer
Dim j As Integer
    
      rs.Open "select distinct OrganismID,Organism from tbMBioProfiledOrganism as  a " _
      & "inner join tbmbioOrganism as b on a.OrganismID=b.OrgID " _
      & "left join tbMBioAntibiotics as c on a.AntID=c.AntID " _
      & "where antname<>'""' and OrganismID <>'" & frmSettings.txtOrgID.Text & "' and examid='" & frmSettings.examcode & "' ", con, adOpenStatic, adLockOptimistic
 
Do While Not rs.EOF
        Set list = lvProfiledOrganism.ListItems.Add(, , Trim$(rs!OrganismID))
        list.SubItems(1) = "" & Trim$(rs!Organism)
        rs.MoveNext
       Loop
   
  End Sub

Private Sub Form_Load()
MyConect.StrConect
If frmSettings.OrganismProfileList.ListItems.Count = 0 Then
     Command1.Enabled = False
     cmdCopy.Enabled = False
Exit Sub
Else
    OrgToFill = frmSettings.OrganismProfileList.SelectedItem.Text
    Command2.Enabled = False
 
End If
    loadOrganismList
    
    If lvProfiledOrganism.ListItems.Count = 0 Then
    lvProfiledOrganism.Enabled = False
    cmdCopy.Enabled = False
    Exit Sub
    Else
      lvProfiledOrganism.ListItems(1).Selected = True
      lvProfiledOrganism.Enabled = True
      cmdCopy.Enabled = True
    End If
    
    AntibioticsToCopy = lvProfiledOrganism.SelectedItem.SubItems(1)
    GetOrgID
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
frmSettings.OrganismProfileList.Enabled = True
frmSettings.OrganismProfileList.BackColor = &H80000005
End Sub

Private Sub lvProfiledOrganism_Click()

AntibioticsToCopy = ""
If lvProfiledOrganism.ListItems.Count = 0 Then
Exit Sub
Else
    AntibioticsToCopy = lvProfiledOrganism.SelectedItem.SubItems(1)
    GetOrgID
End If
End Sub
Public Sub GetOrgID()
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

Private Sub lvProfiledOrganism_DblClick()
CopyAntibiotics
End Sub

Private Sub txtSearch_Change()
  SearchOrganisms
End Sub
Private Sub SearchOrganisms()
 
 Dim list As ListItem
        Dim i As Integer
        Dim j As Integer

    Set rs = con.Execute("  select distinct OrganismID,Organism from tbMBioProfiledOrganism as a " _
    & " inner join tbMBioOrganism as b on a.OrganismID=b.OrgID where Organism like '" & txtSearch.Text & "%' and OrganismID <> '" & frmSettings.txtOrgID.Text & "'  ", , adCmdText)
    
    
     lvProfiledOrganism.ListItems.Clear
     Do While Not rs.EOF
     
         Set list = lvProfiledOrganism.ListItems.Add(, , Trim$(rs(0)))
         list.SubItems(1) = Trim$(rs(1))
            
       rs.MoveNext
       Loop

End Sub
