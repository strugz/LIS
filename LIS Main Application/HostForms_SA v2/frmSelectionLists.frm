VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmSelectionLists 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Field Builder"
   ClientHeight    =   6915
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   9570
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6915
   ScaleWidth      =   9570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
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
      Height          =   495
      Left            =   10200
      TabIndex        =   0
      Top             =   1650
      Width           =   2775
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Selection Lists]"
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
         Width           =   2595
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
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
      Height          =   6075
      Index           =   0
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   9495
      Begin VB.ComboBox cboFieldType 
         Height          =   330
         Left            =   150
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   360
         Width           =   3255
      End
      Begin VB.CommandButton cmdApply 
         Caption         =   "Apply"
         Height          =   405
         Left            =   8190
         TabIndex        =   19
         Top             =   5520
         Width           =   915
      End
      Begin VB.CommandButton cmdGenerate 
         Caption         =   "Generate Sort Order"
         Height          =   405
         Left            =   6420
         TabIndex        =   18
         Top             =   5520
         Visible         =   0   'False
         Width           =   1725
      End
      Begin VB.TextBox txtTag 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   6630
         TabIndex        =   17
         Top             =   5130
         Width           =   2145
      End
      Begin VB.CommandButton cmdDeleteCat 
         Caption         =   "Delete Categories"
         Height          =   405
         Left            =   1770
         TabIndex        =   14
         Top             =   5550
         Width           =   1575
      End
      Begin VB.CommandButton cmdDown 
         Height          =   975
         Left            =   8940
         Picture         =   "frmSelectionLists.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   2280
         Width           =   435
      End
      Begin VB.CommandButton cmdUp 
         Height          =   975
         Left            =   8940
         Picture         =   "frmSelectionLists.frx":0A02
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   1260
         Width           =   435
      End
      Begin VB.CommandButton cmdAddCategories 
         Caption         =   "Add Categories"
         Height          =   405
         Left            =   150
         TabIndex        =   10
         Top             =   5550
         Width           =   1605
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   405
         Left            =   4860
         TabIndex        =   9
         Top             =   5520
         Width           =   1275
      End
      Begin VB.ListBox lstType 
         Appearance      =   0  'Flat
         Height          =   4650
         Left            =   150
         TabIndex        =   7
         Top             =   720
         Width           =   3255
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Default         =   -1  'True
         Height          =   405
         Left            =   3540
         TabIndex        =   6
         Top             =   5520
         Width           =   1275
      End
      Begin VB.TextBox txtValues 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   3810
         TabIndex        =   5
         Top             =   5100
         Width           =   2145
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   4695
         Left            =   3420
         TabIndex        =   8
         Top             =   360
         Width           =   5475
         _ExtentX        =   9657
         _ExtentY        =   8281
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12615680
         ForeColorFixed  =   16777215
         FocusRect       =   0
         GridLinesFixed  =   1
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
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Value:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   6060
         TabIndex        =   16
         Top             =   5160
         Width           =   465
      End
      Begin VB.Label lblText 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Item:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   3480
         TabIndex        =   15
         Top             =   5130
         Width           =   330
      End
      Begin VB.Label lblText 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "No Record Found..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   735
         Index           =   1
         Left            =   3390
         TabIndex        =   11
         Top             =   2730
         Width           =   5385
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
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
      Height          =   705
      Index           =   1
      Left            =   30
      TabIndex        =   3
      Top             =   6150
      Width           =   9495
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         Height          =   375
         Left            =   8010
         TabIndex        =   4
         Top             =   210
         Width           =   1395
      End
   End
End
Attribute VB_Name = "frmSelectionLists"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rstType As ADODB.Recordset
Private rstValues As ADODB.Recordset
Private yClassForms As New ClassForms
Private yCategoryName As String

Private Sub cboFieldType_Change()
    cboFieldType_Click
End Sub

Private Sub cboFieldType_Click()
    filllstType cboFieldType.text
End Sub

Private Sub cmdAdd_Click()
    If Len(txtValues.text) > 0 Then
        myConnection.Execute "Insert into tbSelectionValues (selType, selValues, selTag) Select '" & Replace(lstType.text, "'", "''") & "','" & Replace(txtValues.text, "'", "''") & "','" & Replace(txtTag.text, "'", "''") & "'"
    End If
    findValues lstType.text
    txtValues.text = ""
    If txtValues.Visible Then txtValues.SetFocus
    cmdGenerate_Click
End Sub

Private Sub cmdAddCategories_Click()
Dim tempStr As String
    tempStr = yClassForms.showInputBox("Enter Category", , , , , True)
    If Len(Trim(tempStr)) > 0 Then
        tempStr = GetFieldType(cboFieldType.text) & "_" & tempStr
        myConnection.Execute "Insert into tbSelectionType (seltype,status) select '" & Replace(tempStr, "'", "''") & "','1'"
        Set rstType = myConnection.Execute("select * from tbSelectionType where status = '1'")
        filllstType cboFieldType.text
        msfgResult.ColWidth(0) = msfgResult.Width - (100 * 3)
    End If
End Sub

Private Sub cmdApply_Click()
Dim ctr As Integer
    With msfgResult
        For ctr = 1 To .Rows - 1
            myConnection.Execute "Update tbSelectionValues set selsortorder = '" & .TextMatrix(ctr, 2) & "' where seltype = '" & Replace(lstType.text, "'", "''") & "' and selvalues = '" & Replace(.TextMatrix(ctr, 0), "'", "''") & "'"
        Next ctr
    End With
    MsgBox "List Updated...", vbOKOnly + vbInformation
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
myConnection.Execute "Delete from tbSelectionValues where seltype = '" & Replace(lstType.text, "'", "''") & "' and selvalues = '" & Replace(msfgResult.TextMatrix(msfgResult.row, 0), "'", "''") & "';"
findValues lstType.text
End Sub

Private Sub cmdDeleteCat_Click()
myConnection.Execute "Delete from tbSelectionType where seltype = '" & Replace(lstType.text, "'", "''") & "'"
rstType.Requery
filllstType cboFieldType.text
End Sub

Private Sub cmdDown_Click()
Dim tempStr(3) As String
With msfgResult
    tempStr(0) = .TextMatrix(.row, 0)
    tempStr(1) = .TextMatrix(.row, 1)
    tempStr(2) = .TextMatrix(.row, 2)
    .TextMatrix(.row, 0) = .TextMatrix(.row + 1, 0)
    .TextMatrix(.row, 1) = .TextMatrix(.row + 1, 1)
    .TextMatrix(.row, 2) = .TextMatrix(.row + 1, 2)
    .TextMatrix(.row + 1, 0) = tempStr(0)
    .TextMatrix(.row + 1, 1) = tempStr(1)
    .TextMatrix(.row + 1, 2) = tempStr(2)
    .row = .row + 1
    .RowSel = .row
    .ColSel = 2
    cmdGenerate_Click
    msfgResult_SelChange
End With
End Sub

Private Sub cmdGenerate_Click()
Dim ctr As Integer
    With msfgResult
        If .Cols > 2 Then
            For ctr = 1 To .Rows - 1
                .TextMatrix(ctr, 2) = ctr
            Next ctr
        End If
    End With
End Sub

Private Sub cmdUp_Click()
Dim tempStr(3) As String
With msfgResult
    tempStr(0) = .TextMatrix(.row, 0)
    tempStr(1) = .TextMatrix(.row, 1)
    tempStr(2) = .TextMatrix(.row, 2)
    .TextMatrix(.row, 0) = .TextMatrix(.row - 1, 0)
    .TextMatrix(.row, 1) = .TextMatrix(.row - 1, 1)
    .TextMatrix(.row, 2) = .TextMatrix(.row - 1, 2)
    .TextMatrix(.row - 1, 0) = tempStr(0)
    .TextMatrix(.row - 1, 1) = tempStr(1)
    .TextMatrix(.row - 1, 2) = tempStr(2)
    .row = .row - 1
    .RowSel = .row
    .ColSel = 2
    cmdGenerate_Click
    msfgResult_SelChange
End With
End Sub

Private Sub Form_Load()
On Error Resume Next
    setFormColors Me
    If Len(Trim(yCategoryName)) > 0 Then
        cboFieldType.AddItem "EXAM RESULT LIST"
        cboFieldType.ListIndex = 0
        cboFieldType.enabled = False
        lstType.AddItem yCategoryName
        lstType.ListIndex = 0
        lstType.enabled = False
        cmdAddCategories.enabled = False
        cmdDeleteCat.enabled = False
        lstType_Click
    Else
    
        FillCboFieldType
    End If
End Sub

Private Sub filllstType(mType As String)
Dim ctr As Integer
If Len(Trim(yCategoryName)) = 0 Then
    Set rstType = myConnection.Execute("select * from tbSelectionType where status = '1' and SelType like '" & GetFieldType(mType) & "_%'")
    With lstType
        .Clear
        If rstType.RecordCount > 0 Then
            rstType.MoveFirst
            Do While Not rstType.EOF
                .AddItem rstType.Fields("SelType").Value
                rstType.MoveNext
            Loop
            .ListIndex = 0
        End If
    End With
End If
End Sub

Private Sub findValues(findString As String)
If DBServerType = "LOCAL DATABASE" Then
    Set rstValues = myConnection.Execute("Select selValues as [Values], selTag as [Tag], selsortorder from tbSelectionValues where seltype = '" & Replace(findString, "'", "''") & "'")
ElseIf DBServerType = "MYSQL SERVER" Then
    Set rstValues = myConnection.Execute("Select selValues ""Values"", selTag ""Tag"", selsortorder from tbSelectionValues where seltype = '" & Replace(findString, "'", "''") & "'")
ElseIf DBServerType = "MSSQL SERVER" Then
    Set rstValues = myConnection.Execute("Select selValues ""Values"", selTag ""Tag"", selsortorder from tbSelectionValues where seltype = '" & Replace(findString, "'", "''") & "' order by selsortorder")
End If
    If rstValues.RecordCount = 0 Then
        msfgResult.Visible = False
        cmdDelete.enabled = False
        cmdUp.Visible = False
        cmdDown.Visible = False
    Else
        msfgResult.Visible = True
        msfgResult.RowSel = 1
        msfgResult.row = msfgResult.RowSel
        cmdDelete.enabled = True
        cmdUp.Visible = True
        If rstValues.RecordCount = 1 Then cmdDown.enabled = False Else cmdDown.enabled = True
        cmdDown.Visible = True
        cmdUp.enabled = False
        Set msfgResult.DataSource = rstValues

        msfgResult.ColWidth(0) = (msfgResult.Width * 0.6) - (60 * 3)
        msfgResult.ColWidth(1) = (msfgResult.Width * 0.2) - (20 * 3)
        msfgResult.ColWidth(2) = (msfgResult.Width * 0.2) - (20 * 3)
        'msfgResult.TextMatrix(0, 2) = "Order"
        msfgResult.height = msfgResult.RowHeight(0) * 18

    End If
End Sub

Private Sub lstType_Click()
    findValues lstType.text
    cmdGenerate_Click
End Sub

Private Sub msfgResult_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    With msfgResult
        .row = .MouseRow
        .ColSel = 2
    End With
End Sub

Private Sub msfgResult_SelChange()
    With msfgResult
        .row = .RowSel
        If .RowSel = 1 Then
            If .Rows > 2 Then
                cmdUp.enabled = False
                cmdDown.enabled = True
            Else
                cmdUp.enabled = False
                cmdDown.enabled = False
            End If
        ElseIf .RowSel = .Rows - 1 Then
            cmdUp.enabled = True
            cmdDown.enabled = False
        Else
            cmdUp.enabled = True
            cmdDown.enabled = True
        End If
        If Not .RowIsVisible(.RowSel) Then
            If .row >= 17 Then
                .TopRow = .TopRow + 1
            Else
                .TopRow = .TopRow - 1
            End If
        End If
    End With
End Sub

Private Sub txtValues_KeyPress(KeyAscii As Integer)
'    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub FillCboFieldType()
With cboFieldType
    .Clear
    .AddItem "TEST VALUES"
    .AddItem "ADDITIONAL PATIENT DETAILS"
    .AddItem "EXAM DETAILS"
    .AddItem "REQUEST DETAILS"
    .AddItem "REPORT DETAILS"
    .ListIndex = 0
End With
End Sub

Private Function GetFieldType(mStr As String) As String
Select Case mStr
    Case "TEST VALUES"
        GetFieldType = "TST"
    Case "ADDITIONAL PATIENT DETAILS"
        GetFieldType = "APD"
    Case "EXAM DETAILS"
        GetFieldType = "EXM"
    Case "REQUEST DETAILS"
        GetFieldType = "REQ"
    Case "REPORT DETAILS"
        GetFieldType = "RPT"
End Select
End Function

Public Property Let wCategoryName(ByVal vNewValue As String)
    yCategoryName = vNewValue
End Property
