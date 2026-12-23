VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmTemplateComPrint 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Report Template (Command)"
   ClientHeight    =   5025
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   6855
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelect 
      Caption         =   "Select"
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
      Height          =   495
      Left            =   2070
      TabIndex        =   2
      Top             =   4470
      Width           =   1305
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3450
      TabIndex        =   1
      Top             =   4470
      Width           =   1305
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgResult 
      Height          =   4395
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   6795
      _ExtentX        =   11986
      _ExtentY        =   7752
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
End
Attribute VB_Name = "frmTemplateComPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSelect_Click()
With msfgResult
    If Len(.TextMatrix(.row, 1)) > 0 Then
        ReturnValueStr = .TextMatrix(.row, 0) & " - " & .TextMatrix(.row, 1)
    End If
End With
Unload Me
End Sub

Private Sub Form_Load()
Dim rstPrinters As ADODB.Recordset
Set rstPrinters = myConnection.Execute("Select * from tbLabPrinters where printertype = 'Barcode'")
Set msfgResult.DataSource = rstPrinters
End Sub

Private Sub msfgResult_DblClick()
cmdSelect_Click
End Sub
