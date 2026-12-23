VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmImportExcel 
   BackColor       =   &H80000004&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   " Export Excel File"
   ClientHeight    =   1500
   ClientLeft      =   9450
   ClientTop       =   6165
   ClientWidth     =   5310
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmImportExcel.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   5310
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtPath 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   3975
   End
   Begin VB.CommandButton btnImportPath 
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
      Left            =   4200
      TabIndex        =   3
      Top             =   360
      Width           =   975
   End
   Begin MSComDlg.CommonDialog dlg 
      Left            =   2400
      Top             =   2040
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtPassword 
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   120
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   960
      Width           =   3975
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   495
      Left            =   4200
      TabIndex        =   2
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "File Path"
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
      TabIndex        =   5
      Top             =   120
      Width           =   2175
   End
   Begin VB.Label Label1 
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
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   2175
   End
End
Attribute VB_Name = "frmImportExcel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strDBLocation As String
Private Sub btnImportPath_Click()

    dlg.Filter = "Excel File (*.xls)|*.xls|All Files (*.*)|*.*"
    dlg.FilterIndex = 1
    dlg.ShowOpen
    txtPath.Text = GetRootDir(dlg.FileName)
    txtPassword.SetFocus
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
    dlg.DialogTitle = "Open File"
    dlg.Filter = "Excel Files (*.xls)|*.xls|All " & "Files (*.*)|*.*"
    strDBLocation = GetSetting(App.EXEName, "DBLocation", "Path", "")
End Sub
Private Sub OKButton_Click()
Dim con As New ADODB.Connection
Dim rs As New ADODB.Recordset
Dim con1 As New ADODB.Connection
Dim CreateStr As String
Dim Sqlstr As String
Dim i As Integer
Dim x As Integer

If con.State = adStateOpen Then con.Close
If con1.State = adStateOpen Then con1.Close
If rs.State = adStateOpen Then rs.Close

If txtPassword.Text = "instantiation" Then

            Const XLS_NAME As String = "Data.xls"
            Const IMPORT_Sheet As String = "Sheet1$A:C"
            Const IMPORT_Sheet2 As String = "Sheet2$A:D"
            Dim RowsAdded As Long
            
con1.Open myConString

con.Open "Driver={Microsoft Excel Driver (*.xls)};" & _
           "DriverId=790;" & _
           "Dbq=" & txtPath.Text & ";" & _
           "DefaultDir=c:\"
           
     rs.Open "select * from [sheet1$]", con, 3, 1
    
        For i = 0 To rs.Fields.Count - 1
          CreateStr = CreateStr & rs.Fields(i).Name & " varchar(" & rs.Fields(i).ActualSize & "),"
        Next
    
        i = 0
        While Not rs.EOF
    
            For i = 1 To rs.Fields.Count - 1
                Sqlstr = Sqlstr & "'" & rs.Fields(i).Value & "',"
            Next
    
            Sqlstr = "Insert into tbMBioOrganism Values(" & Mid(Trim$(Sqlstr), 1, Len(Trim$(Sqlstr)) - 1) & ")"
            con1.Execute Sqlstr
            Sqlstr = ""
          rs.MoveNext
        Wend
     rs.Close
             
     rs.Open "select * from [sheet2$]", con, 3, 1
    
      For x = 0 To rs.Fields.Count - 1
            CreateStr = CreateStr & rs.Fields(x).Name & " varchar(" & rs.Fields(i).ActualSize & "),"
        Next
        x = 0
       While Not rs.EOF
        
            For x = 1 To rs.Fields.Count - 1
             Sqlstr = Sqlstr & "'" & rs.Fields(x).Value & "',"
            Next
    
            Sqlstr = "Insert into tbMBioAntibiotics Values(" & Mid(Trim$(Sqlstr), 1, Len(Trim$(Sqlstr)) - 1) & ")"
            con1.Execute Sqlstr
            Sqlstr = ""
          rs.MoveNext
       Wend
      rs.Close
  

    MsgBox "Excel file imported!", vbInformation, "Import Successful!"
    txtPassword.Text = ""
    Unload Me

Exit Sub
Else
    MsgBox "Invalid Input!", vbCritical
    txtPassword.Text = ""
End If

End Sub
Private Sub txtPassword_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
         OKButton.Value = True
         End If
End Sub
