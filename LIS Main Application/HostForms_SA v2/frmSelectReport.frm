VERSION 5.00
Begin VB.Form frmSelectReport 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Select Report"
   ClientHeight    =   3315
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6285
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3315
   ScaleWidth      =   6285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstForms 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2490
      Left            =   60
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   90
      Width           =   6105
   End
   Begin VB.CommandButton CancelButton 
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
      Height          =   375
      Left            =   3660
      TabIndex        =   1
      Top             =   2880
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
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
      Left            =   4920
      TabIndex        =   0
      Top             =   2880
      Width           =   1215
   End
End
Attribute VB_Name = "frmSelectReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mRefNum As String
Private mReportID As String

Private Sub CancelButton_Click()
    ReturnValueStr = ""
    Unload Me
End Sub

Private Sub Form_Load()
    mReportID = ""
    FillReport
End Sub

Private Sub FillReport()
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("sp_GetDefaultResultForm '" & mRefNum & "'")
With lstForms
    If rstTemp.RecordCount > 0 Then
        .Clear
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("ReportDescription").Value & ""
            .Selected(.ListCount - 1) = True
            If .ListCount = 1 Then
                mReportID = rstTemp.Fields("ReportID").Value & ""
            Else
                mReportID = mReportID & "|" & rstTemp.Fields("ReportID").Value & ""
            End If
            rstTemp.MoveNext
        Loop
    End If
End With
If InStr(1, mReportID, "|") = 0 And Len(mReportID) > 0 Then OKButton_Click
End Sub

Private Function getReportToPrint() As String
Dim ctr As Integer
Dim tempStr As String
Dim arrReportID() As String
tempStr = ""
arrReportID = Split(mReportID, "|")
With lstForms
    For ctr = 0 To .ListCount - 1
        If .Selected(ctr) Then
            If Len(tempStr) = 0 Then
                tempStr = arrReportID(ctr)
            Else
                tempStr = tempStr & "|" & arrReportID(ctr)
            End If
        End If
    Next ctr
End With
getReportToPrint = tempStr
End Function

Public Property Let wRefNum(ByVal vNewValue As String)
    mRefNum = vNewValue
End Property

Private Sub OKButton_Click()
    ReturnValueStr = getReportToPrint
    Unload Me
End Sub
