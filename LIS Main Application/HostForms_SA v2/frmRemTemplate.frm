VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmRemTemplate 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Remarks Keywords"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6975
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   6975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00A66B2B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   7350
      TabIndex        =   0
      Top             =   2790
      Width           =   5115
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Build File - [Remarks Keywords]"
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
         Width           =   3060
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   5925
      Index           =   0
      Left            =   0
      TabIndex        =   2
      Top             =   -60
      Width           =   6975
      Begin VB.TextBox txtmedtech 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1680
         TabIndex        =   4
         Top             =   5430
         Width           =   3465
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "Add"
         Default         =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5160
         TabIndex        =   3
         Top             =   5430
         Width           =   675
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
         Height          =   5175
         Left            =   90
         TabIndex        =   5
         Top             =   180
         Width           =   6795
         _ExtentX        =   11986
         _ExtentY        =   9128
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
         Caption         =   "Keyword"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   930
         TabIndex        =   6
         Top             =   5490
         Width           =   675
      End
   End
   Begin VB.Frame fraBody 
      Appearance      =   0  'Flat
      BackColor       =   &H006B4B01&
      ForeColor       =   &H80000008&
      Height          =   615
      Index           =   1
      Left            =   0
      TabIndex        =   7
      Top             =   5790
      Width           =   7035
      Begin VB.CommandButton cmdClose 
         Cancel          =   -1  'True
         Caption         =   "Close"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5730
         TabIndex        =   8
         Top             =   150
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmRemTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstMedtech As ADODB.Recordset
Private mInstrumentID As String
Private mForms As New ClassForms

Private Sub cmdAdd_Click()
Dim rsttemp As ADODB.Recordset
Dim tempStr As String
tempStr = Trim(Replace(txtmedtech.Text, "'", "''"))
Set rsttemp = myConnection.Execute("sp_LabRemarksTemplate_Get '" & mInstrumentID & "','" & tempStr & "'")
If rsttemp.RecordCount > 0 Then
    MsgBox "Name already exists.", vbOKOnly + vbInformation, "Remarks Template"
Else
    If Len(Trim(txtmedtech.Text)) > 0 Then
        myConnection.Execute "sp_LabRemarksTemplate_Save '" & mInstrumentID & "','" & Replace(txtmedtech.Text, "'", "''") & "'"
        MsgBox "Record has been successfully saved.", vbOKOnly + vbInformation, "Med.Tech."
    End If
    txtmedtech = ""
    rstMedtech.Requery
    If rstMedtech.RecordCount > 0 Then
        msfgResult.Visible = True
        Set msfgResult.DataSource = rstMedtech
        setFlexGrid
    Else
        msfgResult.Visible = False
    End If
End If
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
If Len(Trim(mInstrumentID)) = 0 Then
    Unload Me
End If
End Sub

Private Sub Form_Load()
setFormColors Me
mInstrumentID = mForms.SelectInstrument(False, True)
Set rstMedtech = myConnection.Execute("sp_LabRemarksTemplate_GetAll '" & mInstrumentID & "'")
If rstMedtech.RecordCount > 0 Then
    msfgResult.Visible = True
    Set msfgResult.DataSource = rstMedtech
    setFlexGrid
Else
    msfgResult.Visible = False
End If
End Sub

Private Sub setFlexGrid()
With msfgResult
    .ColWidth(0) = .Width * 1 - (100 * 3)
    .ColWidth(1) = 0
End With
End Sub

Private Sub lblTitle_Change()
    Me.Caption = lblTitle.Caption
End Sub

Private Sub msfgResult_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDelete And Shift = 1 Then
    If MsgBox("Are you sure you want to remove this item?", vbYesNo + vbQuestion + vbDefaultButton2, "Delete Item") = vbYes Then
        myConnection.Execute "sp_LabRemarksTemplate_Delete '" & mInstrumentID & "','" & Replace(msfgResult.TextMatrix(msfgResult.row, msfgResult.Col), "'", "''") & "'"
        rstMedtech.Requery
        If rstMedtech.RecordCount > 0 Then
            msfgResult.Visible = True
            Set msfgResult.DataSource = rstMedtech
            setFlexGrid
        Else
            msfgResult.Visible = False
        End If
    End If
End If
End Sub
