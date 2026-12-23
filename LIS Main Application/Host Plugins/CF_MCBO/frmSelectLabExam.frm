VERSION 5.00
Begin VB.Form frmSelectLabExam 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Laboratory Exam to copy..."
   ClientHeight    =   1095
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4560
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSelectLabExam.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1095
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCopyExam 
      Caption         =   "Copy"
      Height          =   495
      Left            =   3360
      TabIndex        =   1
      Top             =   480
      Width           =   1095
   End
   Begin VB.ComboBox cmbLabExam 
      Height          =   315
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   0
      Width           =   4575
   End
End
Attribute VB_Name = "frmSelectLabExam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strExamID As String
Private Sub cmdCopyExam_Click()
getExamID
CopyExamProfile
              
End Sub

Private Sub Form_Load()
getLabExam
End Sub

Public Sub getLabExam()
 Dim list As ListItem
    
          rs.Open "  select ExamID,DisplayName from tbCoLabExam where InstrumentID='MCB' and Active=1", con, adOpenStatic, adLockOptimistic

  Do While Not rs.EOF
cmbLabExam.AddItem (rs!DisplayName)
        rs.MoveNext
       Loop
       rs.Close
End Sub
Public Sub getExamID()


  rs.Open "select ExamID from tbCoLabExam where Displayname= '" & cmbLabExam.Text & "'", con, adOpenStatic, adLockOptimistic
                
    Do While Not rs.EOF
            strExamID = (rs!examID)
        rs.MoveNext
       Loop

End Sub
Public Sub CopyExamProfile()
Copy = MsgBox("Copying the profile of the selected exam will overight all the profile of the current exam. Continue?", vbYesNo + vbQuestion + vbDefaultButton2, "Copy")

If Copy = vbYes Then
     
     strTemp = "insert into tbMBioProfiledOrganism(OrganismID,AntID,ResultType,ProfileCode,TestValue,ExamID,[Group],Sort)" _
            & "select OrganismID,AntID,ResultType,ProfileCode,TestValue,'" & frmSettings.examcode & "',[Group],Sort from tbMBioProfiledOrganism where ExamID='" & strExamID & "'"
            con.Execute strTemp, , adCmdText
 
ElseIf Copy = vbNo Then
End If
          
 frmSettings.loadOrganismList
frmSettings.loadProfile
MsgBox "Copy successful!", vbInformation, "Success!"
frmSettings.cmdAddOrganism.Enabled = True
frmSettings.cmdReset.Visible = False
frmSettings.txtSearch.Enabled = True
frmSettings.cmdCopyAntibiotics.Enabled = False

Unload Me
Unload frmCopyAntibiotics
End Sub
