VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form frmReportMiscSettings 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Misc Form Settings"
   ClientHeight    =   5895
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9720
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5895
   ScaleWidth      =   9720
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtValue 
      Height          =   315
      Left            =   60
      TabIndex        =   12
      Top             =   2640
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboLocalVar 
      Height          =   330
      Left            =   60
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   2310
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboVisible 
      Height          =   330
      Left            =   60
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1980
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboLock 
      Height          =   330
      Left            =   60
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1650
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.ComboBox cboParameterType 
      Height          =   330
      Left            =   60
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1320
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.TextBox txtLabel 
      Height          =   315
      Left            =   60
      TabIndex        =   7
      Top             =   990
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.TextBox txtReportID 
      Height          =   315
      Left            =   9150
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   450
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   3240
      TabIndex        =   5
      Top             =   5460
      Width           =   1785
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save Settings"
      Height          =   390
      Left            =   5070
      TabIndex        =   4
      Top             =   5460
      Width           =   1785
   End
   Begin VB.CommandButton cmdBrowseReport 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   9240
      TabIndex        =   2
      Top             =   30
      Width           =   405
   End
   Begin VB.TextBox txtReportName 
      Height          =   330
      Left            =   660
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   30
      Width           =   8535
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid msfgReports 
      Height          =   4995
      Left            =   30
      TabIndex        =   3
      Top             =   420
      Visible         =   0   'False
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   8811
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   12615680
      ForeColorFixed  =   16777215
      BackColorBkg    =   12632256
      GridColor       =   -2147483632
      FocusRect       =   0
      GridLinesFixed  =   1
      SelectionMode   =   1
      AllowUserResizing=   1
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
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label lblFormValues 
      Alignment       =   2  'Center
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   60
      TabIndex        =   13
      Top             =   540
      Width           =   9525
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "REPORT"
      Height          =   210
      Left            =   30
      TabIndex        =   0
      Top             =   90
      Width           =   600
   End
End
Attribute VB_Name = "frmReportMiscSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private yClassForms As New ClassForms
Private yFormName As String
Private yControlName As String
Private yLocalVariables As String
Private LoadingList As Boolean

Private Sub cboLocalVar_Change()
    cboLocalVar_Click
End Sub

Private Sub cboLocalVar_Click()
If Not LoadingList Then
    msfgReports.TextMatrix(msfgReports.row, 3) = cboLocalVar.text
End If
End Sub

Private Sub cboLock_Change()
    cboLock_Click
End Sub

Private Sub cboLock_Click()
If Not LoadingList Then
    msfgReports.TextMatrix(msfgReports.row, 5) = cboLock.text
End If
End Sub

Private Sub cboParameterType_Change()
cboParameterType_Click
End Sub

Private Sub cboParameterType_Click()
If Not LoadingList Then
    SetLocalVar cboParameterType.text
    Select Case cboParameterType.text
        Case "Form Values"
            cboLocalVar.Visible = True
            txtValue.Visible = False
            cboLocalVar.ListIndex = findCboIndex(cboLocalVar, msfgReports.TextMatrix(msfgReports.row, msfgReports.Col))
        Case "Selection"
        Case "Text"
            cboLocalVar.Visible = False
            txtValue.Visible = True
            txtValue.text = msfgReports.TextMatrix(msfgReports.row, 3)
        Case "Date Time"
        Case "Date"
    End Select
    msfgReports.TextMatrix(msfgReports.row, 2) = cboParameterType.text
End If
End Sub

Private Sub cboVisible_Change()
cboVisible_Click
End Sub

Private Sub cboVisible_Click()
If Not LoadingList Then
    msfgReports.TextMatrix(msfgReports.row, 4) = cboVisible.text
End If
End Sub

Private Sub cmdBrowseReport_Click()
Dim rstTemp As ADODB.Recordset
    txtReportName.text = yClassForms.ShowReportTemplate("MISC")
    If Len(Trim(txtReportName.text)) > 0 Then
        Set rstTemp = myConnection.Execute("Select ReportID from tbLabReports where ReportName = '" & txtReportName.text & "'")
        If rstTemp.RecordCount > 0 Then
            txtReportID.text = rstTemp.Fields("ReportID").Value
            SetNewReport txtReportID.text
        Else
            txtReportID.text = ""
        End If
    Else
        txtReportID.text = ""
    End If
Set rstTemp = Nothing
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub LoadReportHolder(Optional isNew As Boolean = False)
Dim crxApplication As New CRAXDRT.Application
'If Not isNew Then
'    FileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", adSaveCreateOverWrite
'    Set ReportHolder = crxApplication.OpenReport(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", 1)
'Else
'    Set ReportHolder = crxApplication.OpenReport(txtReportFile.text, 1)
'End If
End Sub

Public Property Let wFormName(ByVal vNewValue As String)
    yFormName = vNewValue
End Property

Public Property Let wControlName(ByVal vNewValue As String)
    yControlName = vNewValue
End Property

Public Property Let wLocalVariables(ByVal vNewValue As String)
    yLocalVariables = vNewValue
End Property

Private Sub UpdateSettings(mSectionCode As String, mSetCategory As String, mSetName As String, mSetValue As String)
Dim rstTemp As ADODB.Recordset
    Set rstTemp = myConnection.Execute("Select * from tblabsettings  WHERE InstrumentID = '" & mSectionCode & "' AND SetName = '" & mSetName & "' AND SetCategory = '" & mSetCategory & "'")
    With rstTemp
        If .RecordCount = 0 Then
            myConnection.Execute "Insert into tblabsettings (InstrumentID,SetName, SetValues, SetCategory) values ('" & mSectionCode & "','" & mSetName & "','" & mSetValue & "', '" & mSetCategory & "')"
        Else
            myConnection.Execute "Update tblabsettings SET SetValues = '" & mSetValue & "'" & _
                                    " WHERE InstrumentID = '" & mSectionCode & "' AND SetName = '" & mSetName & "' AND SetCategory = '" & mSetCategory & "'"
        End If
        rstTemp.Requery
    End With
End Sub

Private Function FindSetting(WSNAME As String, SetName As String, SetCategory As String, mDefault As String) As String
Dim rstSettings As ADODB.Recordset
Dim tempStr As String
On Error GoTo errFound
tempStr = mDefault
Set rstSettings = myConnection.Execute("Select * from tblabsettings where SetCategory = '" & SetCategory & "' and InstrumentID = '" & WSNAME & "'")
If rstSettings.RecordCount > 0 Then
    rstSettings.MoveFirst
    tempStr = rstSettings.Fields("Setvalues").Value & ""
End If
Set rstSettings = Nothing
errFound:
    FindSetting = tempStr
End Function

Private Sub UpdateSetting(WSNAME As String, SetName As String, SetCategory As String, SetValues As String)
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("Select * from tblabsettings where InstrumentId = '" & WSNAME & "' and setname = '" & SetName & "' and setcategory = '" & SetCategory & "'")
If rstTemp.RecordCount > 0 Then
    myConnection.Execute "Update tblabsettings set SetValues = '" & SetValues & "' where SetCategory = '" & SetCategory & "' and InstrumentID = '" & WSNAME & "' and SetName = '" & SetName & "'"
Else
    myConnection.Execute "Insert Into tblabsettings (InstrumentID, SetName, SetCategory, Setvalues) values('" & WSNAME & "','" & SetName & "','" & SetCategory & "','" & SetValues & "')"
End If
Set rstTemp = Nothing
End Sub

Private Sub cmdSave_Click()
    myConnection.Execute "Update tbLabReportMiscSettings set ReportID = '" & txtReportID.text & "'" & _
            ", ReportParameters = '" & GenerateParam & "' where FormName = '" & yFormName & "' and ControlName = '" & yControlName & "'"
    SetReport
    FillCboValues
    If Len(Trim(txtReportName.text)) > 0 Then msfgReports_EnterCell
    MsgBox "Settings has been saved successfully.", vbOKOnly + vbInformation, "Miscellaneous Report"
End Sub

Private Sub SetReport()
Dim rstTemp As ADODB.Recordset
Dim rstReport As ADODB.Recordset
Dim crxApplication As New CRAXDRT.Application
Dim mFileStream As New ADODB.Stream
Dim ReportHolder As New CRAXDRT.Report
Dim ctr As Integer
Set rstTemp = myConnection.Execute("Select * from tbLabReportMiscSettings where FormName = '" & yFormName & "' and ControlName = '" & yControlName & "'")
If rstTemp.RecordCount = 0 Then
    myConnection.Execute "Insert Into tbLabReportMiscSettings(FormName, ControlName) Values('" & yFormName & "','" & yControlName & "')"
    rstTemp.Requery
End If
If rstTemp.RecordCount > 0 Then
    If Len(Trim(rstTemp.Fields("ReportID").Value & "")) > 0 Then
        Set rstReport = myConnection.Execute("Select ReportId,ReportName,ReportFile from tbLabReports where ReportID = '" & rstTemp.Fields("ReportID").Value & "'")
        If rstReport.RecordCount > 0 Then
        If mFileStream.State = adStateOpen Then mFileStream.Close
        With mFileStream
            .Type = adTypeBinary
            .Open
            .Write rstReport.Fields("ReportFile").Value
        End With
        txtReportName.text = rstReport.Fields("ReportName").Value & ""
        txtReportID.text = rstReport.Fields("ReportID").Value & ""
        mFileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", adSaveCreateOverWrite
        Set ReportHolder = crxApplication.OpenReport(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", 1)
        If ReportHolder.ParameterFields.Count > 0 Then
            msfgReports.Visible = True
            With msfgReports
                .Rows = ReportHolder.ParameterFields.Count + 1
                .Cols = 6
                For ctr = 1 To ReportHolder.ParameterFields.Count
                    .TextMatrix(ctr, 0) = ReportHolder.ParameterFields(ctr).name
                Next ctr
            End With
            LoadSavedParam rstTemp.Fields("ReportParameters").Value & ""
            SetGrid
        Else
            msfgReports.Visible = False
        End If
        End If
    End If
End If
Set rstTemp = Nothing
Set rstReport = Nothing
End Sub

Private Sub SetNewReport(mReportID As String)
Dim rstTemp As ADODB.Recordset
Dim rstReport As ADODB.Recordset
Dim crxApplication As New CRAXDRT.Application
Dim mFileStream As New ADODB.Stream
Dim ReportHolder As New CRAXDRT.Report
Dim ctr As Integer
        
Set rstReport = myConnection.Execute("Select ReportId,ReportName,ReportFile from tbLabReports where ReportID = '" & mReportID & "'")
If mFileStream.State = adStateOpen Then mFileStream.Close
With mFileStream
    .Type = adTypeBinary
    .Open
    .Write rstReport.Fields("ReportFile").Value
End With
txtReportName.text = rstReport.Fields("ReportName").Value & ""
txtReportID.text = rstReport.Fields("ReportID").Value & ""
mFileStream.SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", adSaveCreateOverWrite
Set ReportHolder = crxApplication.OpenReport(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\" & "~reportholder", 1)
If ReportHolder.ParameterFields.Count > 0 Then
    msfgReports.Visible = True
    With msfgReports
        .Rows = ReportHolder.ParameterFields.Count + 1
        .Cols = 6
        For ctr = 1 To ReportHolder.ParameterFields.Count
            .TextMatrix(ctr, 0) = ReportHolder.ParameterFields(ctr).name
        Next ctr
    End With
    SetGrid
Else
    msfgReports.Visible = False
End If
Set rstTemp = Nothing
Set rstReport = Nothing
End Sub

Private Sub SetGrid()
With msfgReports
    .ColWidth(0) = (.Width * 0.2) - 100
    .ColWidth(1) = (.Width * 0.2) - 100
    .ColWidth(2) = (.Width * 0.2) - 100
    .ColWidth(3) = (.Width * 0.2) - 100
    .ColWidth(4) = .Width * 0.1
    .ColWidth(5) = .Width * 0.1
    
    .TextMatrix(0, 0) = "Parameter Name"
    .TextMatrix(0, 1) = "Label"
    .TextMatrix(0, 2) = "Parameter Type"
    .TextMatrix(0, 3) = "Value"
    .TextMatrix(0, 4) = "Visible"
    .TextMatrix(0, 5) = "Locked"

End With
End Sub

Private Sub Form_Activate()
    If Len(Trim(txtReportName.text)) > 0 Then msfgReports_EnterCell
End Sub

Private Sub Form_Load()
    LoadingList = False
    SetReport
    FillCboValues
    lblFormValues.Caption = "FORM VARIABLES" & vbCrLf & vbCrLf & Replace(yLocalVariables, "|", vbCrLf)
End Sub

Private Sub msfgReports_EnterCell()
If msfgReports.Visible Then
    With msfgReports
        LoadingList = True
        .RowHeightMin = cboParameterType.height
        .Col = 1
        txtLabel.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        txtLabel.Visible = True
        txtLabel.text = .TextMatrix(.row, .Col)
        .Col = 2
        cboParameterType.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        cboParameterType.Visible = True
        cboParameterType.ListIndex = findCboIndex(cboParameterType, .TextMatrix(.row, .Col))
        SetLocalVar cboParameterType.text
        .Col = 3
        cboLocalVar.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        txtValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        cboLocalVar.ListIndex = findCboIndex(cboLocalVar, .TextMatrix(.row, .Col))
        txtValue.text = .TextMatrix(.row, .Col)
        .Col = 4
        cboVisible.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        cboVisible.Visible = True
        cboVisible.ListIndex = findCboIndex(cboVisible, .TextMatrix(.row, .Col))
        .Col = 5
        cboLock.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
        cboLock.Visible = True
        cboLock.ListIndex = findCboIndex(cboLock, .TextMatrix(.row, .Col))
        LoadingList = False
    End With
End If
End Sub

Private Sub FillCboValues()
    cboVisible.Clear
    cboVisible.AddItem ""
    cboVisible.AddItem "TRUE"
    cboLock.Clear
    cboLock.AddItem ""
    cboLock.AddItem "TRUE"
    With cboParameterType
        .Clear
        .AddItem "Text"
        .AddItem "Selection"
        .AddItem "Date Time"
        .AddItem "Date"
        .AddItem "Form Values"
    End With
    SetLocalVar cboParameterType.text
End Sub

Private Sub SetLocalVar(mVarValue As String)
Dim tempStr As String
Dim arrTemp() As String
Dim ctr As Integer
Dim rstTemp As ADODB.Recordset
With cboLocalVar
    .Clear
Select Case mVarValue
    Case "Selection"
        .Visible = True
        txtValue.Visible = False
        Set rstTemp = myConnection.Execute("Select SelType from tbSelectionType where Status = '1' and  (Seltype Like 'TST_%' OR SelType Like 'APD_%')")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            .AddItem ""
            Do While Not rstTemp.EOF
                .AddItem rstTemp.Fields("SelType").Value & ""
                rstTemp.MoveNext
            Loop
        End If
    Case "Form Values"
        .Visible = True
        txtValue.Visible = False
        .AddItem ""
        If InStr(1, yLocalVariables, "|") Then
            arrTemp = Split(yLocalVariables, "|")
            For ctr = 0 To UBound(arrTemp) - 1
                .AddItem arrTemp(ctr)
            Next ctr
        ElseIf Len(yLocalVariables) > 0 Then
            .AddItem yLocalVariables
        End If
    Case "Date Time"
        .Visible = True
        txtValue.Visible = False
        .AddItem "Now"
        .AddItem "Now @ 0hr"
        .AddItem "Now @ 23:59"
        .AddItem "1st Day of the month"
        .AddItem "Last Day of the month"
    Case "Date"
        .Visible = False
        txtValue.Visible = False
    Case "Text"
        .Visible = False
        txtValue.Visible = True
End Select
End With
Set rstTemp = Nothing
End Sub

Private Function findCboIndex(cboTemp As ComboBox, texttofind As String, Optional mSetFocus As Boolean = False) As Integer
Dim ctr As Integer
With cboTemp
    If cboTemp.ListCount > 0 Then
        For ctr = 0 To .ListCount - 1
            .ListIndex = ctr
            If .text = texttofind Then
                findCboIndex = .ListIndex
                If mSetFocus Then
                    If cboTemp.Visible And cboTemp.enabled Then cboTemp.SetFocus
                End If
                Exit Function
            End If
        Next ctr
        .ListIndex = -1
        If mSetFocus Then cboTemp.SetFocus
    Else
        findCboIndex = -1
    End If
End With
End Function

Private Sub txtLabel_Change()
    msfgReports.TextMatrix(msfgReports.row, 1) = txtLabel.text
End Sub

Private Function GenerateParam() As String
Dim tempStr As String
Dim ctr As Integer
tempStr = ""
With msfgReports
    If .Visible And .Cols >= 5 Then
        For ctr = 1 To .Rows - 1
            If Len(Trim(tempStr)) = 0 Then
                tempStr = .TextMatrix(ctr, 0) & "|" & .TextMatrix(ctr, 1) & "|" & .TextMatrix(ctr, 2) & "|" & .TextMatrix(ctr, 3) & "|" & .TextMatrix(ctr, 4) & "|" & .TextMatrix(ctr, 5)
            Else
                tempStr = tempStr & vbCr & .TextMatrix(ctr, 0) & "|" & .TextMatrix(ctr, 1) & "|" & .TextMatrix(ctr, 2) & "|" & .TextMatrix(ctr, 3) & "|" & .TextMatrix(ctr, 4) & "|" & .TextMatrix(ctr, 5)
            End If
        Next ctr
    End If
End With
GenerateParam = tempStr
End Function

Private Sub LoadSavedParam(mParam As String)
Dim arrTemp1() As String
Dim arrTemp2() As String
Dim ctr1 As Integer
Dim ctr2 As Integer
Dim mRow As Integer
With msfgReports
    If Len(Trim(mParam)) > 0 Then
        arrTemp1 = Split(mParam, vbCr)
        For ctr1 = 0 To UBound(arrTemp1)
            arrTemp2 = Split(arrTemp1(ctr1), "|")
            mRow = 1
            Do While mRow < .Rows
                If Trim(.TextMatrix(mRow, 0)) = Trim(arrTemp2(0)) Then
                    For ctr2 = 1 To .Cols - 1
                        .TextMatrix(mRow, ctr2) = Trim(arrTemp2(ctr2))
                    Next ctr2
                    Exit Do
                End If
                mRow = mRow + 1
            Loop
        Next ctr1
    End If
End With
End Sub

Private Sub txtValue_Change()
    msfgReports.TextMatrix(msfgReports.row, 3) = txtValue.text
End Sub
