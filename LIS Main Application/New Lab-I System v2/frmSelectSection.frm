VERSION 5.00
Begin VB.Form frmSelectSection 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Select Section"
   ClientHeight    =   5160
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6090
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   6090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdOK 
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
      Height          =   345
      Left            =   4740
      TabIndex        =   1
      Top             =   4740
      Width           =   1245
   End
   Begin VB.ListBox lstPersonel 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4530
      Left            =   60
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   120
      Width           =   5925
   End
   Begin VB.Label lblSelected 
      BackStyle       =   0  'Transparent
      Caption         =   "Selected: NONE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   225
      Left            =   60
      TabIndex        =   2
      Top             =   4800
      Width           =   4515
   End
End
Attribute VB_Name = "frmSelectSection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mSectionCode As String
Dim stopClick As Boolean

Private Sub LoadSection()
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select distinct SectionCode, SectionName from tbLabSection ")
lstPersonel.Clear
If rstTemp.RecordCount > 0 Then
    With lstPersonel
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            .AddItem rstTemp.Fields("SectionCode").Value & "-" & rstTemp.Fields("SectionName").Value
            rstTemp.MoveNext
        Loop
    End With
End If
lstPersonel.ListIndex = 0
End Sub

Private Sub cmdOK_Click()
    ReturnStr = Replace(lblSelected.Caption, "Selected: ", "")
    Unload Me
End Sub

Private Sub Form_Load()
    stopClick = False
    LoadSection
    CheckSections mSectionCode
End Sub

Public Property Let wSectionCode(ByVal vNewValue As String)
    mSectionCode = vNewValue
End Property

Private Function GetSelected() As String
Dim ctr As Integer
Dim tempStr As String
With lstPersonel
    tempStr = ""
    For ctr = 0 To .ListCount - 1
        If .Selected(ctr) Then
            If Len(tempStr) = 0 Then
                tempStr = Mid(.List(ctr), 1, InStr(1, .List(ctr), "-") - 1)
            Else
                tempStr = tempStr & ", " & Mid(.List(ctr), 1, InStr(1, .List(ctr), "-") - 1)
            End If
        End If
    Next ctr
End With
If Len(tempStr) = 0 Then tempStr = "NONE"
GetSelected = "Selected: " & tempStr
End Function

Private Sub Form_Unload(Cancel As Integer)
    If ReturnStr = mSectionCode Then
        ReturnStr = mSectionCode
    End If
End Sub

Private Sub lstPersonel_Click()
If stopClick = False Then lblSelected.Caption = GetSelected
End Sub

Private Sub CheckSections(mSection As String)
Dim arrTemp() As String
Dim ctr As Integer
Dim ctr2 As Integer
stopClick = True
arrTemp = Split(mSection, ",")
With lstPersonel
    For ctr = 0 To .ListCount
        For ctr2 = 0 To UBound(arrTemp)
            If InStr(1, lstPersonel.List(ctr), Trim(arrTemp(ctr2)) & "-") > 0 Then
                lstPersonel.Selected(ctr) = True
                Exit For
            End If
        Next ctr2
    Next ctr
End With
lblSelected.Caption = GetSelected
stopClick = False
End Sub
