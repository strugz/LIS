VERSION 5.00
Begin VB.Form frmSpecimenTracking 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Specimen Properties"
   ClientHeight    =   4695
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10230
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4695
   ScaleWidth      =   10230
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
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
      Height          =   405
      Left            =   4080
      TabIndex        =   1
      Top             =   4230
      Width           =   2055
   End
   Begin VB.ListBox lstSpecimenLoc 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4140
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   10215
   End
End
Attribute VB_Name = "frmSpecimenTracking"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim yLists As String

Private Sub cmdClose_Click()
    Unload Me
End Sub

Public Property Let Lists(ByVal vNewValue As String)
    yLists = vNewValue
End Property

Private Sub Form_Load()
Dim mArr() As String
Dim ctr As Integer
If InStr(1, yLists, vbCr) > 0 Then
    mArr = Split(yLists, vbCr)
    For ctr = 0 To UBound(mArr)
        lstSpecimenLoc.AddItem mArr(ctr)
    Next ctr
End If
End Sub
