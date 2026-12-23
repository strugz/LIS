VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmSelectBact 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Organism List"
   ClientHeight    =   1080
   ClientLeft      =   105
   ClientTop       =   375
   ClientWidth     =   5895
   Icon            =   "frmSelectBact.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1080
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmbOK 
      Caption         =   "OK"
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
      Left            =   4680
      TabIndex        =   1
      Top             =   600
      Width           =   1095
   End
   Begin VB.ComboBox cmbOrganism 
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5655
   End
   Begin MSAdodcLib.Adodc adodc 
      Height          =   330
      Left            =   5040
      Top             =   6480
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
End
Attribute VB_Name = "frmSelectBact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim intOrgID As Integer
Dim yExamCode As String
Private Sub cmbOK_Click()
Dim strOrganism() As String
Dim org As String
Dim i As Integer
Dim x As Integer
Dim j As Integer

Set rs = New ADODB.Recordset
         rs.Open "select Organism from tbMBioOrganism where Organism = '" & cmbOrganism.Text & "'", _
         con, adOpenStatic, adLockOptimistic
 If rs.EOF And rs.BOF Then
    MsgBox "Organism does not exist!", vbExclamation, "Error"


Else

        For i = 1 To frmSettings.OrganismProfileList.ListItems.Count
                  If frmSettings.OrganismProfileList.ListItems(i) Like Trim$(cmbOrganism.Text) Then
                     MsgBox "Organism already Exists!", vbCritical
                     cmbOrganism.SetFocus
                  Exit Sub
                  End If
        Next i
        
               If cmbOrganism.Text = "" Then
                    MsgBox "No organism selected!", vbCritical, "Error"
                Else
                    frmSettings.OrganismProfileList.ListItems.Clear
                    frmSettings.txtpromt.Visible = False
                    frmSettings.OrganismProfileList.Enabled = False
                    frmSettings.OrganismProfileList.BackColor = &H8000000F
                    frmSettings.cmdAddOrganism.Enabled = False
                    frmSettings.cmdCopyAntibiotics.Enabled = False
                    frmSettings.cmdReset.Visible = True
                    frmSettings.cmdRemoveAntibiotics.Enabled = True
                    frmSettings.cmdAntibioticlist.Enabled = True
                    frmSettings.txtSearch.Enabled = False
                    frmSettings.txtOrganismName.Text = Trim$(cmbOrganism.Text)
                    frmSettings.OrganismProfileList.ListItems.Add(1) = Trim$(cmbOrganism.Text)
                    frmSettings.OrganismProfileList.ListItems(1).EnsureVisible
                    frmSettings.OrganismProfileList.Enabled = False
                    frmSettings.OrganismProfileList.BackColor = &H8000000F
                    frmSettings.cmdAddOrganism.Enabled = False
                    Unload Me
                End If
                   
 End If
 Set rs = Nothing
 
If frmSettings.OrganismProfileList.ListItems.Count = 0 Then
    frmSettings.cmdCopyAntibiotics.Enabled = False
Else
    frmSettings.cmdCopyAntibiotics.Enabled = True
End If

 
 frmSettings.GetProfileID

End Sub
Private Sub cmbOrganism_Click()
loadOrganismID
End Sub

Private Sub cmbOrganism_KeyPress(KeyAscii As Integer)
 KeyAscii = AutoMatchCBBox(cmbOrganism, KeyAscii)

If KeyAscii = 13 Then
    cmbOK.SetFocus
    KeyAscii = 0
         End If
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyEscape Then
    Unload Me
  End If
End Sub
Private Sub Form_Load()
Me.Left = frmSettings.Left / 0.48
Me.Top = frmSettings.Top / 0.75


On Error GoTo ErrorHandler
    MyConect.StrConect
    LoadBacteriaSelect
ErrorHandler:
End Sub
Public Sub LoadBacteriaSelect()
 
  cmbOrganism.Clear
      Set rs = New ADODB.Recordset
      rs.Open "select Organism from tbMBioOrganism", con, adOpenStatic, adLockOptimistic
    
        Do Until rs.EOF
         cmbOrganism.AddItem Trim$(rs!Organism)
    
         rs.MoveNext
       Loop

       rs.Close
   Set rs = Nothing
 Exit Sub
 
End Sub
Private Sub loadOrganismID()
 Set rs = New ADODB.Recordset
     rs.Open "select OrgID,Organism from tbMBioOrganism where Organism = '" & cmbOrganism.Text & "'", con, adOpenStatic, adLockOptimistic
     
     Do Until rs.EOF
              intOrgID = Trim$(rs!OrgID)
            rs.MoveNext
        Loop
   
    rs.Close
    Set rs = Nothing
 
Exit Sub
End Sub
