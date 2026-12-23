VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmFormBuilder 
   BackColor       =   &H00400000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4440
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9975
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmOrganismSelector.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4440
   ScaleWidth      =   9975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbSelection 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   405
      ItemData        =   "frmOrganismSelector.frx":000C
      Left            =   0
      List            =   "frmOrganismSelector.frx":0013
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   0
      Width           =   8835
   End
   Begin VB.CommandButton cmdSettings 
      BackColor       =   &H8000000C&
      Caption         =   "Settings"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7560
      MaskColor       =   &H00000000&
      TabIndex        =   7
      Top             =   3840
      Width           =   1095
   End
   Begin VB.TextBox txtSendData 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4335
      Left            =   15480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   5
      Top             =   -240
      Visible         =   0   'False
      Width           =   5655
   End
   Begin VB.TextBox txtSearch 
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Width           =   4935
   End
   Begin VB.ComboBox cmbOrganismDetected 
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   3
      Top             =   9120
      Width           =   4575
   End
   Begin VB.CommandButton cmbOK 
      BackColor       =   &H8000000C&
      Caption         =   "Ok"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8760
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   1
      Top             =   3840
      Width           =   1095
   End
   Begin VB.ListBox ListOrganismDetected 
      Height          =   2865
      Left            =   5040
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   840
      Width           =   4940
   End
   Begin MSComctlLib.ListView ListOganismDetect 
      Height          =   2400
      Left            =   0
      TabIndex        =   0
      Top             =   1320
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   4233
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   1
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "ORGANISM LIST"
         Object.Width           =   8555
      EndProperty
   End
   Begin VB.CommandButton cmbNoPatIso 
      Caption         =   "Ok"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   8880
      TabIndex        =   10
      Top             =   0
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "SEARCH"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   600
      Width           =   2295
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "ORGANISM SEEN"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   5160
      TabIndex        =   6
      Top             =   600
      Width           =   2295
   End
   Begin VB.Menu mnuSettings 
      Caption         =   "&Settings"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "frmFormBuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function GetSystemMenu Lib "user32" ( _
    ByVal hwnd As Long, ByVal bRevert As Long) As Long
 
Private Declare Function GetMenuItemInfo Lib "user32" Alias _
    "GetMenuItemInfoA" (ByVal hMenu As Long, ByVal un As Long, _
    ByVal b As Boolean, lpMenuItemInfo As MENUITEMINFO) As Long
 
Private Declare Function SetMenuItemInfo Lib "user32" Alias _
    "SetMenuItemInfoA" (ByVal hMenu As Long, ByVal un As Long, _
    ByVal bool As Boolean, lpcMenuItemInfo As MENUITEMINFO) As Long
 
Private Declare Function SendMessage Lib "user32" Alias _
    "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, _
    ByVal wParam As Long, lParam As Any) As Long
 
Private Declare Function IsWindow Lib "user32" _
    (ByVal hwnd As Long) As Long
       
Private Const SC_CLOSE As Long = &HF060&
Private Const MIIM_STATE As Long = &H1&
Private Const MIIM_ID As Long = &H2&
Private Const MFS_GRAYED As Long = &H3&
Private Const WM_NCACTIVATE As Long = &H86
 
Private Type MENUITEMINFO
    cbSize As Long
    fMask As Long
    fType As Long
    fState As Long
    wID As Long
    hSubMenu As Long
    hbmpChecked As Long
    hbmpUnchecked As Long
    dwItemData As Long
    dwTypeData As String
    cch As Long
End Type
    
Public itemcode  As String
Public sQuantity As Double
Public sThreshold As Integer

Private Type ControlPositionType
    Left As Single
    Top As Single
    Width As Single
    Height As Single
    FontSize As Single
End Type

Private m_ControlPositions() As ControlPositionType
Private m_FormWid As Single
Private m_FormHgt As Single

Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Public yExamCode As String
Dim yData, LISProfileCODE As String
Dim strInitial, strFinal As String

Private Sub cmbNoPatIso_Click()
Dim x As Integer
Dim i As Long
Dim str As String
 
If ListOrganismDetected.ListCount = 0 Then
   MsgBox "No organism selected!", vbExclamation
Else
   ReturnValue = GenerateValue
   Unload Me
 
End If
End Sub

Private Sub cmbOK_Click()
Dim x As Integer
Dim i As Long
Dim str As String
 
If ListOrganismDetected.ListCount = 0 Then
   MsgBox "No organism selected!", vbExclamation, "Error!"
Else
   ReturnValue = GenerateValue
   Unload Me
 
End If

End Sub
Private Sub cmbOrganismDetected_Click()

Dim i As Integer
For i = 0 To ListOrganismDetected.ListCount - 1
         If ListOrganismDetected.list(i) Like Trim$(cmbOrganismDetected.Text) Then
           MsgBox "Organism already exist!", vbExclamation, "Error!"
           
         Exit Sub
         End If
Next i
       Set rs = New ADODB.Recordset
       rs.Open "select Distinct Organism from tbMBioProfiledOrganism where Organism = '" & cmbOrganismDetected.Text & "'", _
       con, adOpenStatic, adLockOptimistic
            
            If rs.RecordCount > 0 Then
               addOrganismtoList
            Else
               MsgBox "Record not found!", vbCritical, "Error!"
            End If
End Sub
Private Sub cmbOrganismDetected_KeyDown(KeyCode As Integer, Shift As Integer)

If KeyCode = vbKeyDelete Or KeyCode = vbKeyBack Then
   cmbOrganismDetected.Text = ""
End If

End Sub

Public Sub addOrganismtoList()
ListOrganismDetected.AddItem ListOganismDetect.SelectedItem

For intIndex = 0 To ListOrganismDetected.ListCount - 1
  ListOrganismDetected.Selected(intIndex) = True
   Next
End Sub
Private Sub cmbSelection_Click()

Dim strSelectionResult As String
strSelectionResult = Trim$(cmbSelection.Text)

'If (strSelectionResult) <> UCase(strSelectionResult) Then

    If UCase(strSelectionResult) = "INITIAL RESULT" Then
        ListOrganismDetected.Clear
        Me.Height = 890
        cmbSelection.Width = 8835
        ListOrganismDetected.AddItem "INITIAL RESULT"
        
        For intIndex = 0 To ListOrganismDetected.ListCount - 1
            ListOrganismDetected.Selected(intIndex) = True
        Next
        
     ElseIf UCase(strSelectionResult) = "FINAL RESULT" Then
        ListOrganismDetected.Clear
        Me.Height = 890
        cmbSelection.Width = 8835
        ListOrganismDetected.AddItem "FINAL RESULT"
        
        For intIndex = 0 To ListOrganismDetected.ListCount - 1
            ListOrganismDetected.Selected(intIndex) = True
        Next
    
    ElseIf UCase(strSelectionResult) = "ORGANISM SEEN" Then
        ListOrganismDetected.Clear
        cmbSelection.Width = 10035
        Me.Height = 5040
        
    End If
    
'End If

End Sub

Private Sub cmdSettings_Click()

frmAntibioticList.examcodeused = yExamCode
frmSettings.strExamCode = yExamCode
frmSettings.cmdDeleteOrganismProfile.Visible = False
frmSettings.cmdAddOrganism.Left = 2520
Me.Hide
frmSettings.Show 1
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

   If KeyCode = 38 Then
      ListOganismDetect.SetFocus
   ElseIf KeyCode = 40 Then
      ListOganismDetect.SetFocus
   ElseIf KeyCode = 116 Then
      cmbOK.value = True
   Else
   txtSearch.SetFocus
End If
    
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyEscape Then
      Unload Me
    
  End If
End Sub

Private Sub Form_Load()

 cmbSelection.ListIndex = 0
 EnableCloseButton Me.hwnd, True
 Me.BackColor = RGB(1, 75, 107)

 MyConect.StrConect
 OrganismDetected

If GetReturnValue = "" Then
Else
 ListOrganismDetected.AddItem GetReturnValue
End If

End Sub
Public Sub hideitem()
 Dim i As Integer
      
On Error GoTo Handler

 For i = 1 To ListOganismDetect.ListItems.Count
 
          With ListOganismDetect.ListItems.item(i)
            If ListOganismDetect.ListItems.item(i) Like "%" + "RESULT" Then
                ListOganismDetect.ListItems.Remove (i)
            End If
       End With
  Next i
  
Handler:
End Sub
   
Private Function GetReturnValue() As String
Dim ctr As Integer
Dim arrTemp1() As String
Dim arrtemp2() As String
Dim prevOrg As String
Dim tempstr As String
Dim str As String
Dim i As Integer
Dim sTextboxLines() As String

prevOrg = ""
tempstr = ""
arrTemp1 = Split(yData, vbCr)
For ctr = 0 To UBound(arrTemp1)
    arrtemp2 = Split(arrTemp1(ctr), "|")
    If Trim(arrtemp2(27)) <> Trim(prevOrg) Then
        If Len(Trim(tempstr)) = 0 Then
            tempstr = arrtemp2(27)
            prevOrg = arrtemp2(27)
        Else
            tempstr = tempstr & vbCrLf & arrtemp2(27)
            prevOrg = arrtemp2(27)
        
        End If
    End If
Next ctr

txtSendData = tempstr
sTextboxLines = Split(txtSendData, vbNewLine)

For i = LBound(sTextboxLines) To UBound(sTextboxLines)
        ListOrganismDetected.AddItem sTextboxLines(i)
        
    For intIndex = 0 To ListOrganismDetected.ListCount - 1
        ListOrganismDetected.Selected(intIndex) = True
   Next


Next

End Function
   
Private Sub focusListview()
Dim i As Integer

For i = 1 To ListOganismDetect.ListItems.Count
    If ListOganismDetect.ListItems.Count > 0 Then
        ListOganismDetect.SetFocus
        ListOganismDetect.SelectedItem.EnsureVisible
    End If
Next

   End Sub
Public Sub OrganismDetected()

 Dim list As ListItem
        Dim i As Integer
        Dim j As Integer
   
        Set rs = New ADODB.Recordset
        
        rs.Open "select distinct OrganismID,Organism from tbMBioProfiledOrganism as a " _
        & " inner join tbMBioOrganism as b on a.OrganismID=b.OrgID where examID = '" & yExamCode & "'  and  Organism not  like 'Final%' and  Organism not  like 'Initial%'", con, adOpenStatic, adLockOptimistic
    
        ListOganismDetect.ListItems.Clear

        Do While Not rs.EOF
        Set list = ListOganismDetect.ListItems.Add(, , Trim$(rs(1)))
        rs.MoveNext

        Loop
End Sub
Private Function GenerateValue() As String
Dim temStr As String
Dim strOrganismFound As String
Dim intIndex As Integer
Dim str As String
Dim ctr As Integer
Dim i As Long
Dim stringArray As Variant

For intIndex = 0 To ListOrganismDetected.ListCount - 1
      
      If ListOrganismDetected.Selected(intIndex) = True Then
           strOrganismFound = ListOrganismDetected.list(intIndex)
     
            Set rs = New ADODB.Recordset
               rs.Open " select ProfileID,Organism,AntName,AntUnit,ResultType,ProfileCode,TestValue,[Group],Sort " _
                & " from tbMBioProfiledOrganism as a " _
                & " inner join tbMBioAntibiotics as c on c.AntID = a.AntID " _
                & " inner join tbMBioOrganism    as b on b.OrgID = a.OrganismID " _
                & " where Organism ='" & strOrganismFound & "' and examid='" & yExamCode & "' Order by Sort", con, adOpenStatic, adLockOptimistic
    
          If rs.RecordCount > 0 Then
           rs.MoveFirst
           tempstr = ""
                Do While Not rs.EOF
                  If Len(Trim(tempstr)) = 0 Then
                      tempstr = Trim$(rs.Fields(2).value) & "|||" & Trim$(rs.Fields(3).value) & "|||0||" & Trim$(yExamCode & "-" & rs.Fields(5).value) & "|1|0||||||1|" & Trim$(rs.Fields(1).value) & "||||" & Trim$(rs.Fields(4).value) & "|" & Trim$(rs.Fields(6).value) & "|" & LISProfileCODE & "||||" & Trim$(rs.Fields(1).value) & "|" & Trim$(rs.Fields(8).value) & "|" & xRecords & vbCr
                  Else
     tempstr = Trim$(tempstr) & Trim$(rs.Fields(2).value) & "|||" & Trim$(rs.Fields(3).value) & "|||0||" & Trim$(yExamCode & "-" & rs.Fields(5).value) & "|1|0||||||1|" & Trim$(rs.Fields(1).value) & "||||" & Trim$(rs.Fields(4).value) & "|" & Trim$(rs.Fields(6).value) & "|" & LISProfileCODE & "||||" & Trim$(rs.Fields(1).value) & "|" & Trim$(rs.Fields(8).value) & "|" & xRecords & vbCr
                  
           
                   End If
                rs.MoveNext
                Loop
       End If
                    
                  stringArray = Array(tempstr)
                                   
                  For i = 0 To UBound(stringArray)
                  str = str & (stringArray(i))
                  Next i
    
      ElseIf ListOrganismDetected.Selected(intIndex) = False Then
      End If
Next intIndex

GenerateValue = Left(str, Len(str) - 1)
Debug.Print Left(str, Len(str) - 1)
End Function
Public Property Let wExamCode(ByVal vNewValue As String)
  yExamCode = vNewValue
End Property
Public Property Let wData(ByVal vNewValue As String)
yData = vNewValue
End Property
Public Property Let wLISProfileID(ByVal vNewValue As String)
LISProfileCODE = vNewValue
End Property


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo catch
MyConect.con.Close
catch:
Exit Sub
End Sub
Private Sub ListOganismDetect_DblClick()

If ListOganismDetect.ListItems.Count = 0 Then
Exit Sub
Else


Dim i As Integer

For i = 0 To ListOrganismDetected.ListCount - 1
         If ListOrganismDetected.list(i) Like ListOganismDetect.SelectedItem.Text Then
           MsgBox "Organism already exist!", vbExclamation, "Error!"
           
         Exit Sub
         End If
Next i
        addOrganismtoList
        
End If
End Sub
Private Sub ListOganismDetect_KeyPress(KeyAscii As Integer)
Dim i As Integer

If KeyAscii = 13 Then

For i = 0 To ListOrganismDetected.ListCount - 1
         If ListOrganismDetected.list(i) Like ListOganismDetect.SelectedItem.Text Then
           MsgBox "Organism already exist!", vbExclamation, "Error!"
           
         Exit Sub
         End If
Next i
        addOrganismtoList
            KeyAscii = 0
         End If
         
End Sub

Private Sub ListOrganismDetected_Click()
 Dim ctr As Integer
 Dim ctr2 As Integer

For ctr = 0 To ListOrganismDetected.ListCount - 1
     If ListOrganismDetected.Selected(ctr) = False Then
     
      delete = MsgBox("Remove selected antibiotic?", vbYesNo + vbQuestion + vbDefaultButton2)
  
           If delete = vbYes Then
                   ListOrganismDetected.RemoveItem (ctr)
           Exit Sub
           Else
               For ctr2 = 0 To ListOrganismDetected.ListCount - 1
                  If ListOrganismDetected.Selected(ctr2) = False Then
                     ListOrganismDetected.Selected(ctr2) = True
                  End If
              Next ctr2
           End If
     End If
Next ctr
End Sub
Private Sub ListOrganismProfile_DblClick()
Dim i As Integer

For i = 0 To ListOrganismDetected.ListCount - 1
        If ListOrganismDetected.list(i) Like Trim$(ListOrganismProfile.Text) Then
           MsgBox "Organism already exist!", vbExclamation, "Error!"
           
         Exit Sub
         End If
Next i
        addOrganismtoList
        
End Sub
Private Sub mnuSettings_Click()
frmSettings.strExamCode = yExamCode
frmSettings.Show 1

End Sub

Private Sub txtSearch_Change()
 
 On Error GoTo ErrHandler
     SearchOrganismDetected
     
  If txtSearch.Text = "" Then
     ListOganismDetect.DropHighlight.Selected = False
  Else
    ListOganismDetect.ListItems(1).Selected = True
    ListOganismDetect.ListItems(1).EnsureVisible
    ListOganismDetect.SetFocus
  txtSearch.SetFocus
  Exit Sub
  End If
ErrHandler:

End Sub

Private Sub txtSearch_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
   If txtSearch.Text = "" Then
   Else
   ListOganismDetect.SetFocus
   End If
    KeyAscii = 0
 End If
End Sub
Private Sub SearchOrganismDetected()

  Dim list As ListItem
  Dim i As Integer
  Dim j As Integer

  Set rs = con.Execute("  select distinct OrganismID,Organism from tbMBioProfiledOrganism as a " _
  & " inner join tbMBioOrganism as b on a.OrganismID=b.OrgID where examID = '" & yExamCode & "' and Organism like '" & txtSearch.Text & "%'", , adCmdText)

  ListOganismDetect.ListItems.Clear

  Do While Not rs.EOF
  Set list = ListOganismDetect.ListItems.Add(, , Trim$(rs(1)))
  rs.MoveNext

  Loop

End Sub
Public Function EnableCloseButton(ByVal hwnd As Long, Enable As Boolean) As Integer
    Const xSC_CLOSE As Long = -10
    EnableCloseButton = -1
    If IsWindow(hwnd) = 0 Then Exit Function
    Dim hMenu As Long
    hMenu = GetSystemMenu(hwnd, 0)
    Dim MII As MENUITEMINFO
    MII.cbSize = Len(MII)
    MII.dwTypeData = String(80, 0)
    MII.cch = Len(MII.dwTypeData)
    MII.fMask = MIIM_STATE
    
    If Enable Then
        MII.wID = xSC_CLOSE
    Else
        MII.wID = SC_CLOSE
    End If
        EnableCloseButton = -0
    If GetMenuItemInfo(hMenu, MII.wID, False, MII) = 0 Then Exit Function
    Dim lngMenuID As Long
    lngMenuID = MII.wID
    
    If Enable Then
        MII.wID = SC_CLOSE
    Else
        MII.wID = xSC_CLOSE
    End If
        MII.fMask = MIIM_ID
    EnableCloseButton = -2
    If SetMenuItemInfo(hMenu, lngMenuID, False, MII) = 0 Then Exit Function
         If Enable Then
        MII.fState = (MII.fState Or MFS_GRAYED)
        MII.fState = MII.fState - MFS_GRAYED
    Else
        MII.fState = (MII.fState Or MFS_GRAYED)
    End If
    MII.fMask = MIIM_STATE
    EnableCloseButton = -3
    If SetMenuItemInfo(hMenu, MII.wID, False, MII) = 0 Then Exit Function
    SendMessage hwnd, WM_NCACTIVATE, True, 0
    EnableCloseButton = 0
End Function

