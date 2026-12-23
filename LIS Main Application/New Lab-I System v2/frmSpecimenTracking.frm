VERSION 5.00
Begin VB.Form frmSpecimenTracking 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Specimen Properties"
   ClientHeight    =   4905
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10230
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4905
   ScaleWidth      =   10230
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Ê"
      BeginProperty Font 
         Name            =   "Webdings"
         Size            =   20.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   30
      TabIndex        =   2
      Top             =   4440
      Width           =   495
   End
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
      Left            =   4050
      TabIndex        =   1
      Top             =   4440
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
      Height          =   4380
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
Const FormParam As String = "<REFCODE>"
Dim FormValue As String
Dim yLists As String
Dim mValue As String

Private Sub SetFormValue()
Dim tempStr As String
tempStr = FormParam
tempStr = Replace(tempStr, "<REFCODE>", mValue)
FormValue = tempStr
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Public Property Let Lists(ByVal vNewValue As String)
    yLists = vNewValue
End Property

Private Sub cmdPrint_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Shift = 3 Then
        HostSA.ShowMiscReportSettings Me.Name, Me.cmdPrint.Name, UserID, FormParam
    ElseIf Shift = 0 Then
        HostSA.ShowMiscReport Me.Name, Me.cmdPrint.Name, FormParam, FormValue
    End If
End Sub

Private Sub Form_Load()
Dim mArr() As String
Dim ctr As Integer
Dim tempStr As String
tempStr = ""
tempStr = myConnection.Execute("Select NEWID() as MYID").Fields("MYID").Value & ""
tempStr = Replace(Trim(tempStr), "{", "")
tempStr = Replace(tempStr, "}", "")
tempStr = Replace(tempStr, "-", "")
'myConnection.Execute "Delete From tbTransientValues where WorkStationName = HOST_NAME() "
'myConnection.Execute "Insert INTO tbTransientValues (WorkStationName,RefCode,Value) VALUES(HOST_NAME(),'" & tempStr & "','" & yLists & "')"
If InStr(1, yLists, vbCr) > 0 Then
    mArr = Split(yLists, vbCr)
    For ctr = 0 To UBound(mArr)
        lstSpecimenLoc.AddItem mArr(ctr)
    Next ctr
End If
mValue = tempStr
SetFormValue
End Sub
