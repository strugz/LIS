VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmSetup 
   BackColor       =   &H80000016&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Settings"
   ClientHeight    =   7335
   ClientLeft      =   9210
   ClientTop       =   3180
   ClientWidth     =   6105
   Icon            =   "frmSetup.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7335
   ScaleWidth      =   6105
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.CommandButton cmdClearAntibiotics 
      Height          =   495
      Left            =   9840
      TabIndex        =   18
      Top             =   3000
      Width           =   1095
   End
   Begin TabDlg.SSTab tAntibiotics 
      Height          =   7455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   13150
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Ogranism List"
      TabPicture(0)   =   "frmSetup.frx":000C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label5"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label6"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdClearList"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdAdd"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdDelete"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "txtOrganism"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "txtOrgCode"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "txtOrg"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "LviewOrganisms"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "btnCancel"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
      TabCaption(1)   =   "Antibiotic List"
      TabPicture(1)   =   "frmSetup.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtHISLinkID"
      Tab(1).Control(1)=   "cmdAddAntibiotic"
      Tab(1).Control(2)=   "cmdDeleteAntibiotic"
      Tab(1).Control(3)=   "cmdCancelAntibiotic"
      Tab(1).Control(4)=   "txtAntUnit"
      Tab(1).Control(5)=   "txtAntibiotic"
      Tab(1).Control(6)=   "txtAntCode"
      Tab(1).Control(7)=   "LviewAntibiotics"
      Tab(1).Control(8)=   "Label8"
      Tab(1).Control(9)=   "Label4"
      Tab(1).Control(10)=   "Label3"
      Tab(1).Control(11)=   "Label1(0)"
      Tab(1).Control(12)=   "lblAntName"
      Tab(1).ControlCount=   13
      Begin VB.TextBox txtHISLinkID 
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
         Left            =   -72000
         TabIndex        =   7
         Top             =   6240
         Width           =   2895
      End
      Begin VB.CommandButton cmdAddAntibiotic 
         Caption         =   "Add"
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
         Left            =   -70320
         TabIndex        =   8
         Top             =   6720
         Width           =   1095
      End
      Begin VB.CommandButton cmdDeleteAntibiotic 
         Caption         =   "Delete"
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
         Left            =   -71520
         TabIndex        =   16
         Top             =   6720
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancelAntibiotic 
         Caption         =   "Cancel"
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
         Left            =   -72720
         TabIndex        =   15
         Top             =   6720
         Width           =   1095
      End
      Begin VB.CommandButton btnCancel 
         Caption         =   "Cancel"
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
         Left            =   2280
         TabIndex        =   14
         Top             =   6720
         Width           =   1095
      End
      Begin VB.TextBox txtAntUnit 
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
         Left            =   -73440
         TabIndex        =   6
         Top             =   6240
         Width           =   1335
      End
      Begin VB.TextBox txtAntibiotic 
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
         Left            =   -74880
         TabIndex        =   4
         Top             =   5640
         Width           =   5775
      End
      Begin VB.TextBox txtAntCode 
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
         Left            =   -74880
         TabIndex        =   5
         Top             =   6240
         Width           =   1335
      End
      Begin MSComctlLib.ListView LviewAntibiotics 
         Height          =   4695
         Left            =   -74880
         TabIndex        =   13
         Top             =   600
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   8281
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
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   5
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "ID"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "ANTCODE"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "ANTIBIOTIC"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "DISC POTENCY"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "HIS Link ID"
            Object.Width           =   2540
         EndProperty
      End
      Begin MSComctlLib.ListView LviewOrganisms 
         Height          =   5295
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   9340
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
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   3
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "0rgID"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "ORGCODE"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "ORGANISM"
            Object.Width           =   8819
         EndProperty
      End
      Begin VB.TextBox txtOrg 
         Appearance      =   0  'Flat
         BackColor       =   &H000000FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000004&
         Height          =   855
         Left            =   3960
         TabIndex        =   10
         Top             =   8160
         Width           =   1000
      End
      Begin VB.TextBox txtOrgCode 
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
         Left            =   120
         TabIndex        =   2
         Top             =   6840
         Width           =   1095
      End
      Begin VB.TextBox txtOrganism 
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
         Left            =   120
         TabIndex        =   1
         Top             =   6240
         Width           =   5775
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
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
         Left            =   3480
         TabIndex        =   9
         Top             =   6720
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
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
         Left            =   4680
         TabIndex        =   3
         Top             =   6720
         Width           =   1095
      End
      Begin VB.CommandButton cmdClearList 
         Appearance      =   0  'Flat
         Height          =   195
         Left            =   4080
         TabIndex        =   11
         Top             =   9000
         Width           =   435
      End
      Begin VB.Label Label8 
         Caption         =   "HIS Link ID"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -72000
         TabIndex        =   27
         Top             =   6000
         Width           =   1335
      End
      Begin VB.Label Label6 
         Caption         =   "Organism Code"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   6600
         Width           =   1575
      End
      Begin VB.Label Label5 
         Caption         =   "Search/Add Organism"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   6000
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Unit"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73440
         TabIndex        =   23
         Top             =   6000
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "Antibiotic Code"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74880
         TabIndex        =   22
         Top             =   6000
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Search/Add Antibiotic"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   -74880
         TabIndex        =   19
         Top             =   5400
         Width           =   1935
      End
      Begin VB.Label lblAntName 
         Caption         =   "lblAntName"
         Height          =   375
         Left            =   -63840
         TabIndex        =   17
         Top             =   1800
         Width           =   735
      End
   End
   Begin VB.Label Label7 
      Caption         =   "Unit"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   26
      Top             =   6480
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   255
      Index           =   1
      Left            =   1440
      TabIndex        =   21
      Top             =   6840
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Label1"
      Height          =   255
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmSetup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strAntNo As String
Dim OrgID As Integer
Private Sub loadOrganismList()
    
    Set rs = New ADODB.Recordset
        rs.Open "SELECT * FROM tbMBioOrganism", con, adOpenStatic, adLockOptimistic
        LviewOrganisms.ListItems.Clear
    
    Do While Not rs.EOF
  
        Set list = LviewOrganisms.ListItems.Add(, , Trim$(rs(0)))
           list.SubItems(1) = "" & Trim$(rs(1))
           list.SubItems(2) = "" & Trim$(rs(2))
                   
          rs.MoveNext
       Loop
    rs.Close
End Sub
Private Sub loadAntibioticList()
    
   Set rs = New ADODB.Recordset
        rs.Open "SELECT * FROM tbMBioAntibiotics", con, adOpenStatic, adLockOptimistic
        LviewAntibiotics.ListItems.Clear
        
  Do While Not rs.EOF

      Set list = LviewAntibiotics.ListItems.Add(, , Trim$(rs(0)))
         list.SubItems(1) = "" & Trim$(rs(1).value & "")
         list.SubItems(2) = "" & Trim$(rs(2).value & "")
         list.SubItems(3) = "" & Trim$(rs(3).value & "")
         list.SubItems(4) = "" & Trim$(rs(4).value & "")
      
         
         rs.MoveNext
     Loop
     rs.Close
End Sub

Private Sub btnCancel_Click()
    cmdAdd.Caption = "Add"
    cmdDelete.Enabled = False
    txtOrganism.Text = ""
    txtOrgCode.Text = ""
    cmdAdd.Caption = "Add"
    LviewOrganisms.Enabled = True
    btnCancel.Enabled = False
End Sub
Private Sub cmdAdd_Click()
Dim statement As String
Dim strAntibiotics As String

If cmdAdd.Caption = "Add" Then

        
        If txtOrganism.Text = "" Or txtOrgCode.Text = "" Then
            MsgBox "Fill all fields!", vbExclamation, "Error!"
          
        Else

                 Set v = LviewOrganisms.FindItem(txtOrganism.Text, lvwSubItem)
                 If v Is Nothing Then
                 
                         statement = "INSERT INTO tbMBioOrganism(OrgCode,Organism) VALUES  ( '" & Trim$(txtOrgCode.Text) & "','" & Trim$(txtOrganism.Text) & "')"
                         con.Execute statement, , adCmdText
                         MsgBox "New Organism Added!", vbInformation, "Successfully Added!"
                         
                         txtOrganism.Text = ""
                         txtOrgCode.Text = ""
                         LviewOrganisms.ListItems.Clear
                         loadOrganismList
    
                 Else
                           MsgBox "Duplicate entry!", vbExclamation
                Exit Sub
                End If
         
        End If
                
  ElseIf cmdAdd.Caption = "Update" Then
  
   
  statement = "Update tbMBioOrganism set OrgCode= '" & Trim$(txtOrgCode.Text) & "',Organism='" & Trim$(txtOrganism.Text) & "'  where OrgID=" & CInt(OrgID) & " "
  con.Execute statement, , adCmdText

     MsgBox "Updated Successfully", vbInformation, "Updated!"
  
    cmdAdd.Caption = "Add"
    cmdDelete.Enabled = False
    btnCancel.Enabled = False
    txtOrganism.Text = ""
    txtOrgCode.Text = ""
    LviewOrganisms.Enabled = True
    LviewOrganisms.ListItems.Clear
    loadOrganismList
    frmSettings.OrganismProfileList.ListItems.Clear
    frmSettings.loadOrganismList
    frmFormBuilder.ListOganismDetect.ListItems.Clear
    frmFormBuilder.OrganismDetected
  

  End If
End Sub
Private Sub cmdAddAntibiotic_Click()

If cmdAddAntibiotic.Caption = "Add" Then
Dim str As String
Dim strUpdate As String
Dim strAntibiotics As String
              If txtAntCode.Text = "" Then
              MsgBox "Fill all fields!", vbExclamation
        
              Else
                                Set v = LviewAntibiotics.FindItem(txtAntCode.Text, lvwSubItem)
                                If v Is Nothing Then
                                
                                         str = "INSERT INTO tbMBioAntibiotics(AntCode,AntName,AntUnit,HISLInkID) VALUES  ( '" & Trim$(txtAntCode.Text) & "','" & Trim$(txtAntibiotic.Text) & "','" & Trim$(txtAntUnit.Text) & "','" & Trim$(txtHISLinkID.Text) & "')"
                                          con.Execute str, , adCmdText
                                        
                                          MsgBox "New Antibiotic Added!", vbInformation, "Successfully Added!"
                                          txtAntibiotic.Text = ""
                                          txtAntCode.Text = ""
                                          txtAntUnit.Text = ""
                                          txtHISLinkID.Text = ""
                                          LviewAntibiotics.ListItems.Clear
                                          loadAntibioticList
                                Else
                                          MsgBox "Duplicate entry!", vbExclamation
                               Exit Sub
                               End If
             End If
         
ElseIf cmdAddAntibiotic.Caption = "Update" Then

  
  statement = "Update tbMBioAntibiotics set AntName= '" & Trim$(txtAntibiotic.Text) & "',AntUnit='" & Trim$(txtAntUnit.Text) & "', AntCode='" & txtAntCode.Text & "',HISLinkID='" & txtHISLinkID.Text & "' where AntID=" & CInt(strAntNo) & " "
   con.Execute statement, , adCmdText

     MsgBox "Updated Successfully", vbInformation, "Updated!"
   
     cmdAddAntibiotic.Caption = "Add"
     cmdDeleteAntibiotic.Enabled = False
     LviewAntibiotics.ListItems.Clear
     loadAntibioticList
     lblAntName.Caption = ""
     txtAntibiotic.Text = ""
     txtAntCode.Text = ""
     txtAntUnit.Text = ""
     txtHISLinkID.Text = ""
     cmdCancelAntibiotic.Enabled = False
     frmSettings.loadProfile
     frmFormBuilder.ListOganismDetect.ListItems.Clear
     frmFormBuilder.OrganismDetected
    LviewAntibiotics.Enabled = True
 End If
End Sub

Private Sub cmdCancelAntibiotic_Click()
  cmdAddAntibiotic.Caption = "Add"
  cmdDeleteAntibiotic.Enabled = False
   lblAntName.Caption = ""
   txtAntibiotic.Text = ""
   txtAntCode.Text = ""
   txtAntUnit.Text = ""
   LviewAntibiotics.Enabled = True
   
   cmdCancelAntibiotic.Enabled = False
End Sub

Private Sub cmdClearAntibiotics_Click()
MsgBox "Deleted successfuly", vbInformation, "Deleted!"
LviewAntibiotics.ListItems.Clear
loadAntibioticList
End Sub
Private Sub cmdDelete_Click()
 
   delete = MsgBox("Do you want to delete the selected organism?", vbYesNo + vbQuestion + vbDefaultButton2)

      If delete = vbYes Then
        statement = "delete from tbMBioOrganism where Organism='" & txtOrganism.Text & "'"
        con.Execute statement, , adCmdText
        
        cmdClearList.value = True
        cmdDelete.Enabled = False
        btnCancel.Enabled = False
       cmdAdd.Caption = "Add"
       LviewOrganisms.Enabled = True
       txtOrganism.Text = ""
       txtOrgCode.Text = ""
        
      Exit Sub
    End If
    
   End Sub

Private Sub cmdClearList_Click()
MsgBox "Deleted successfuly", vbInformation
LviewOrganisms.ListItems.Clear
loadOrganismList
End Sub

Private Sub cmdDeleteAntibiotic_Click()

If lblAntName.Caption = "" Then
Else
delete = MsgBox("Do you want to delete the selected antibiotic?", vbYesNo + vbQuestion + vbDefaultButton2)

      If delete = vbYes Then
        strDelete = "delete from tbMBioAntibiotics  where AntID=" & CInt(strAntNo) & ""
        con.Execute strDelete, , adCmdText
        
        cmdClearAntibiotics.value = True
        cmdDeleteAntibiotic.Enabled = False
          txtAntibiotic.Text = ""
          txtAntCode.Text = ""
          txtAntUnit.Text = ""
          txtHISLinkID.Text = ""
          cmdCancelAntibiotic.Enabled = False
          cmdAddAntibiotic.Caption = "Add"
            LviewAntibiotics.Enabled = True
          Exit Sub
        End If
 
  End If
  
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyEscape Then
        If cmdAddAntibiotic.Caption = "Update" Or cmdAdd.Caption = "Update" Then
          cmdAddAntibiotic.Caption = "Add"
          cmdAdd.Caption = "Add"
          btnCancel.Enabled = False
          cmdDelete.Enabled = False
          txtOrganism.Text = ""
          txtOrgCode.Text = ""
          txtAntibiotic.Text = ""
          txtAntCode.Text = ""
          txtAntUnit.Text = ""
          LviewOrganisms.Enabled = True
          LviewAntibiotics.Enabled = True
          cmdDeleteAntibiotic.Enabled = False
          LviewAntibiotics.ListItems.Clear
          loadAntibioticList
          lblAntName.Caption = ""
         cmdCancelAntibiotic.Enabled = False
        Else
          Unload Me
        End If
  End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler


LviewOrganisms.ListItems.Clear
LviewAntibiotics.ListItems.Clear
loadOrganismList
loadAntibioticList
Exit Sub

ErrorHandler:

btnCancel.Enabled = False
cmdDelete.Enabled = False
txtAntCode.Enabled = False
txtAntUnit.Enabled = False
cmdCancelAntibiotic.Enabled = False
cmdDeleteAntibiotic.Enabled = False

Exit Sub
End Sub

Private Sub LviewAntibiotics_Click()
On Error GoTo ErrorHandler
lblAntName.Caption = LviewAntibiotics.SelectedItem.SubItems(2)
ErrorHandler:

End Sub
Private Sub LviewAntibiotics_DblClick()

cmdAddAntibiotic.Caption = "Update"
strAntNo = LviewAntibiotics.SelectedItem.Text
txtAntCode.Text = LviewAntibiotics.SelectedItem.SubItems(1)
txtAntibiotic.Text = LviewAntibiotics.SelectedItem.SubItems(2)
txtAntUnit.Text = LviewAntibiotics.SelectedItem.SubItems(3)
txtHISLinkID.Text = LviewAntibiotics.SelectedItem.SubItems(4)
txtAntCode.ForeColor = black
txtAntibiotic.ForeColor = black
txtAntUnit.ForeColor = black
cmdDeleteAntibiotic.Enabled = True
cmdCancelAntibiotic.Enabled = True
LviewAntibiotics.Enabled = False
txtAntibiotic.SetFocus
End Sub

Private Sub SearchAntibiotic()
      Dim list As ListItem
    
     Set rs = con.Execute("select * from tbMBioAntibiotics where AntName like '" & txtAntibiotic.Text & "%' or AntCode Like '" & txtAntibiotic.Text & "%'  ", , adCmdText)
     LviewAntibiotics.ListItems.Clear
    
     Do While Not rs.EOF
  
      Set list = LviewAntibiotics.ListItems.Add(, , Trim$(rs(0)))
          list.SubItems(1) = "" & Trim$(rs(1))
           list.SubItems(2) = "" & Trim$(rs(2))
          list.SubItems(3) = "" & Trim$(rs(3))
        
           
           rs.MoveNext
       Loop
       
        If LviewAntibiotics.ListItems.Count = 0 Then
        MsgBox "No record found!", vbExclamation
        txtAntibiotic.Text = ""
        LviewAntibiotics.ListItems.Clear
        loadAntibioticList
        End If
    
End Sub

Private Sub LviewOrganisms_DblClick()

On Error GoTo ErrorHandler
OrgID = LviewOrganisms.SelectedItem.Text
txtOrgCode.Text = LviewOrganisms.SelectedItem.SubItems(1)
txtOrganism.Text = LviewOrganisms.SelectedItem.SubItems(2)
ErrorHandler:

LviewOrganisms.Enabled = False
btnCancel.Enabled = True
cmdAdd.Caption = "Update"
cmdDelete.Enabled = True
txtOrganism.SetFocus
End Sub

Private Sub txtAntibiotic_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
           SearchAntibiotic
            KeyAscii = 0
         End If
End Sub
Private Sub SearchOrganism()
    Dim list As ListItem
   

   Set rs = con.Execute("select * from tbMBioOrganism where Organism like '" & txtOrganism.Text & "%' or OrgCode Like '" & txtOrganism.Text & "%'  ", , adCmdText)
   LviewOrganisms.ListItems.Clear
  
   Do While Not rs.EOF

      Set list = LviewOrganisms.ListItems.Add(, , Trim$(rs(0)))
         list.SubItems(1) = "" & Trim$(rs(1))
         list.SubItems(2) = "" & Trim$(rs(2))
      
         
         rs.MoveNext
     Loop
   If LviewOrganisms.ListItems.Count = 0 Then
        MsgBox "No record found!", vbExclamation
        txtOrganism.Text = ""
        LviewOrganisms.ListItems.Clear
        loadOrganismList
        End If
    
End Sub

Private Sub txtOrganism_KeyPress(KeyAscii As Integer)

 If KeyAscii = 13 Then
           SearchOrganism
            KeyAscii = 0
         End If

End Sub

Private Sub txtOrgCode_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
           txtOrganism.SetFocus
            KeyAscii = 0
         End If
End Sub
