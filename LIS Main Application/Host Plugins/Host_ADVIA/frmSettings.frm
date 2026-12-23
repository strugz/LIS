VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "ADVIA 120 - 2120 Series"
   ClientHeight    =   2535
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4185
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2535
   ScaleWidth      =   4185
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtmsfgTestCodes 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   285
      Left            =   2025
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1695
      Visible         =   0   'False
      Width           =   1785
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgTestCodes 
      Height          =   1620
      Left            =   90
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   750
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   2858
      _Version        =   393216
      FixedCols       =   0
      AllowBigSelection=   0   'False
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CheckBox chkQueryMode 
      Appearance      =   0  'Flat
      Caption         =   "Query Mode"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   2685
   End
   Begin VB.Label Label1 
      Caption         =   "Test Codes"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   465
      Width           =   1815
   End
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub chkQueryMode_Click()
    SaveSetting App.Title, "Settings", "QueryMode", CStr(Val(chkQueryMode.Value))
End Sub

Private Sub Form_Load()
    Dim TestCodes() As String
    Dim Ctr As Integer
    
    chkQueryMode.Value = Val(GetSetting(App.Title, "Settings", "QueryMode", "1"))
    
    On Error GoTo errFound
    TestCodes = GetAllSettings(App.Title, "Tests")
    
    With msfgTestCodes
        .ScrollBars = flexScrollBarVertical
        .ColWidth(0) = 1150
        .ColWidth(1) = 2500
        
        .RowHeight(1) = 250
        
        .TextMatrix(0, 0) = "LIS Test Code"
        .TextMatrix(0, 1) = "Analyzer Test Codes"
        
        For Ctr = 0 To UBound(TestCodes)
            .TextMatrix(Ctr + 1, 0) = TestCodes(Ctr, 0)
            .TextMatrix(Ctr + 1, 1) = TestCodes(Ctr, 1)
            .Col = 0
            .Row = Ctr + 1
            .CellAlignment = 1
            .Col = 1
            .CellAlignment = 1
            If Ctr < UBound(TestCodes) Then .Rows = .Rows + 1
        Next Ctr
    
        .Row = 0
        .Col = 0
    End With
    
    
    
errFound:
    If Err.Number = 13 Then
        Resume Next
    End If
    
    
End Sub

Private Sub msfgTestCodes_Click()
    msfgTestCodes_EnterCell
End Sub

Private Sub msfgTestCodes_EnterCell()
    With msfgTestCodes
        txtmsfgTestCodes.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
        txtmsfgTestCodes.Visible = True
        txtmsfgTestCodes.Enabled = True
        txtmsfgTestCodes.Text = .TextMatrix(.Row, .Col)
        txtmsfgTestCodes.MaxLength = IIf(.Col = 0, 15, 0)
        txtmsfgTestCodes.SelStart = Len(txtmsfgTestCodes.Text)
        txtmsfgTestCodes.SetFocus
    End With
End Sub

Private Sub msfgTestCodes_LeaveCell()
    If txtmsfgTestCodes.Visible = True Then
        msfgTestCodes.TextMatrix(msfgTestCodes.Row, msfgTestCodes.Col) = txtmsfgTestCodes.Text
    End If
End Sub

Private Sub txtmsfgTestCodes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        msfgTestCodes_LeaveCell
        If msfgTestCodes.Col = 0 Then
            msfgTestCodes.Col = 1
            msfgTestCodes.Row = msfgTestCodes.Row
        Else
            SaveSetting App.Title, "Tests", msfgTestCodes.TextMatrix(msfgTestCodes.Row, 0), _
                msfgTestCodes.TextMatrix(msfgTestCodes.Row, 1)
            msfgTestCodes.Rows = msfgTestCodes.Rows + 1
            msfgTestCodes.Col = 0
            msfgTestCodes.Row = msfgTestCodes.Row + 1
        End If
        msfgTestCodes_EnterCell
        KeyAscii = 0
    End If
End Sub
