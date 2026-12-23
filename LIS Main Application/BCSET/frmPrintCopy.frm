VERSION 5.00
Begin VB.Form frmPrintCopy 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Barcode Print"
   ClientHeight    =   615
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   5010
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   615
   ScaleWidth      =   5010
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdPrint 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   3900
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.ComboBox cboCopy 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "frmPrintCopy.frx":0000
      Left            =   1200
      List            =   "frmPrintCopy.frx":0022
      Style           =   1  'Simple Combo
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   90
      Width           =   2655
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "COPY[1-10]:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   30
      TabIndex        =   0
      Top             =   150
      Width           =   1110
   End
End
Attribute VB_Name = "frmPrintCopy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mDefault As String

Public Property Let wDefaultValue(ByVal vNewValue As String)
    mDefault = vNewValue
End Property

Private Sub cboCopy_Change()
    If Val(cboCopy.Text) < 0 Or Val(cboCopy.Text) > 10 Then
        cboCopy = mDefault
    End If
End Sub

Private Sub cboCopy_KeyPress(KeyAscii As Integer)
   Dim ValidKeyAscii                        As Boolean
   
   If (KeyAscii >= Asc("0")) And (KeyAscii <= Asc("9")) Then
      ValidKeyAscii = True
   ElseIf (KeyAscii < 32) Then
      ValidKeyAscii = True
   Else
      ValidKeyAscii = False
   End If
   
   If Not ValidKeyAscii Then
      KeyAscii = 0
   End If
End Sub

Private Sub cmdPrint_Click()
    mDefault = cboCopy
    Unload Me
End Sub

Private Sub Form_Load()
cboCopy = mDefault
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Cancel Then
    ReturnCopy = "0"
Else
    ReturnCopy = mDefault
End If
End Sub
