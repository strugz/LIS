VERSION 5.00
Begin VB.Form frmSelectBarcode 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Select Barcode"
   ClientHeight    =   4380
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6420
   ClipControls    =   0   'False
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4380
   ScaleWidth      =   6420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   405
      Left            =   3090
      TabIndex        =   2
      Top             =   3930
      Width           =   1605
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "Select"
      Height          =   405
      Left            =   4740
      TabIndex        =   1
      Top             =   3930
      Width           =   1605
   End
   Begin VB.ListBox lstBarcode 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3810
      Left            =   30
      TabIndex        =   0
      Top             =   90
      Width           =   6345
   End
End
Attribute VB_Name = "frmSelectBarcode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    ReturnStr = Mid(lstBarcode.Text, 1, InStr(1, lstBarcode.Text, "-") - 1)
    Unload Me
End Sub

Private Sub Form_Load()
FillPrinters
End Sub

Private Sub FillPrinters()
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tbLabPrinters where printertype = 'Barcode'")
If rstTemp.RecordCount > 0 Then
    With lstBarcode
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("PrinterID").Value & "-" & rstTemp.Fields("PrinterName").Value & "(" & rstTemp.Fields("PrinterShareName").Value & ")"
            rstTemp.MoveNext
        Loop
    End With
End If
End Sub

Private Sub lstBarcode_DblClick()
    cmdSelect_Click
End Sub
