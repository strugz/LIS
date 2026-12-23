VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmDBSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Database Settings"
   ClientHeight    =   1500
   ClientLeft      =   9360
   ClientTop       =   6330
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Segoe UI Black"
      Size            =   8.25
      Charset         =   0
      Weight          =   900
      Underline       =   0   'False
      Italic          =   -1  'True
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDBLocation.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog cdbDB 
      Left            =   720
      Top             =   1920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdDBPath 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3960
      TabIndex        =   5
      Top             =   360
      Width           =   615
   End
   Begin VB.TextBox txtPass 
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
      IMEMode         =   3  'DISABLE
      Left            =   120
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   960
      Width           =   2655
   End
   Begin VB.TextBox txtLocation 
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
      TabIndex        =   1
      Top             =   360
      Width           =   3735
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Save Settings"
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
      Left            =   3120
      TabIndex        =   0
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Confirmation Password"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   2535
   End
   Begin VB.Label Label1 
      Caption         =   "Database Path"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   1695
   End
   Begin VB.Menu mnuMore 
      Caption         =   "&More"
      Begin VB.Menu mnuGenerateDB 
         Caption         =   "&Generate Database"
         Shortcut        =   ^G
      End
   End
End
Attribute VB_Name = "frmDBSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
DatabaseCreate
End Sub
Private Sub cmdDBPath_Click()

cdbDB.Filter = "Database File (*.mdb)|*.mdb|All Files (*.*)|*.*"
cdbDB.FilterIndex = 1
cdbDB.ShowOpen

txtLocation.Text = GetRootDir(cdbDB.FileName)
End Sub
Public Function GetRootDir(ByVal inputString As String) As String
 
    If Len(inputString) < 2 Then
        GetRootDir = ""
    End If
       GetRootDir = inputString
End Function
Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyEscape Then
  Unload Me
      End If
End Sub

Private Sub Form_Load()
txtLocation.Text = GetSetting(App.EXEName, "DBLocation", "Path", "")
End Sub

Private Sub mnuGenerateDB_Click()
DatabaseCreate
End Sub
Private Sub OKButton_Click()
Dim Confirm As String

If txtPass.Text <> "instantiation" Then
    MsgBox "Incorect password!", vbExclamation, "Error"
    txtPass.Text = ""
    txtPass.SetFocus
Exit Sub

Else
      SaveSetting App.EXEName, "DBLocation", "Path", txtLocation.Text
      
      If (MyConect.con.State And adStateOpen) = adStateOpen Then
            
      Else
On Error GoTo ErrorHandler
      MyConect.con.Open
      frmSettings.Show 1
ErrorHandler:
      End If
  MsgBox "Settings saved", vbInformation

Unload Me
Unload frmSettings

     Exit Sub
End If
 
End Sub
Private Sub txtPass_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
OKButton.value = True
End If
End Sub
Sub DatabaseCreate()
        Dim adoCat As ADOX.Catalog, adoTable As ADOX.Table, adoTable2 As ADOX.Table, adoTable3 As ADOX.Table
        Dim tblCollection As Collection
        Dim Filenm As String, strConn As String
        Dim mDirectory As String
        Dim Confirm As String
     
        If Len(Dir("C:\MICROBIOLOGY DATA", vbDirectory)) = 0 Then
             MkDir "C:\MICROBIOLOGY DATA"
            
        Else
            MsgBox "Database already exists!", vbExclamation
        End If
        mDirectory = "C:\MICROBIOLOGY DATA" & "\"
        
       
    
        Filenm = mDirectory & "LABMCBO.mdb"
        
        Set adoCat = New ADOX.Catalog
    
        Set tblCollection = New Collection
        Set adoTable = New ADOX.Table
        Set adoTable2 = New ADOX.Table
        Set adoTable3 = New ADOX.Table
        strConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
              "Data Source=" & Filenm & ";"
    
 
         If Dir(Filenm) <> "" Then
        ''MsgBox "Connected"
        Exit Sub
        Else
     
    adoCat.Create (strConn)

    With adoTable
      
        .Name = "tbMBioOrganism"
        
        .Columns.Append "OrgID", adInteger
        .ParentCatalog = adoCat
        .Columns("OrgID").Properties("AutoIncrement").value = True
  
        .Keys.Append "PrimaryKey", adKeyPrimary, Trim$("OrgID")
        .Columns.Append Trim$("OrgCode"), adWChar
        .Columns.Append Trim$("Organism"), adWChar
    End With
    
    With adoTable2
    
        .Name = "tbMBioAntibiotics"
        .Columns.Append "AntID", adInteger
    
        .ParentCatalog = adoCat
        .Columns("AntID").Properties("AutoIncrement").value = True
  
        .Keys.Append "PrimaryKey", adKeyPrimary, Trim$("AntID")
                
    
         .Columns.Append Trim$("AntCode"), adWChar
         .Columns.Append Trim$("AntName"), adWChar
         .Columns.Append Trim$("AntUnit"), adWChar
         .Columns.Append Trim$("HISLinkID"), adWChar
        .Columns("HISLinkID").Properties("Nullable") = True
    End With
    
      With adoTable3
  
        .Name = "tbMBioProfiledOrganism"
      
        .Columns.Append "ProfileID", adInteger
        .ParentCatalog = adoCat
        .Columns("ProfileID").Properties("AutoIncrement").value = True
        .Keys.Append "PrimaryKey", adKeyPrimary, Trim$("ProfileID")
                
    
         .Columns.Append Trim$("OrganismID"), adInteger
         .Columns.Append Trim$("AntID"), adInteger
         .Columns.Append Trim$("ResultType"), adWChar
         .Columns.Append Trim$("ProfileCode"), adWChar
         .Columns.Append Trim$("TestValue"), adWChar
    End With
 
      adoCat.Tables.Append adoTable
      adoCat.Tables.Append adoTable2
      adoCat.Tables.Append adoTable3

    Set adoTable = Nothing
    Set tblCollection = Nothing
    Set adoCat = Nothing
  
        MsgBox "Database Created - '" & Filenm & "'", vbInformation
        txtLocation.Text = ""
        txtLocation.Text = Filenm
        SaveSetting App.EXEName, "DBLocation", "Path", txtLocation.Text
        
        Unload Me
        Unload frmSettings
    End If
End Sub
