Attribute VB_Name = "modFunctions"
Option Explicit
Public myConnection As New adodb.Connection
Public myCommand As New adodb.Command
Public myStream As New adodb.Stream
Public Report As New CRAXDRT.Report
Public Const myKey = "3BlindMice"

Public DBServerType As String
Public DBUserName As String
Public DBPassword As String
Public DBDatabase As String
Public DBSchema As String
Public DBServer As String
Public DBConnectionString As String

Public yRPTName As String

Public InstrumentID As String
Public SectionCode As String

Public rstMedtech As adodb.Recordset
Public rstPhysician As adodb.Recordset
Public rstHospital As adodb.Recordset

Public ObjVSP As Object
Public EnableVSP As Integer

Public HostRE As Object

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Integer, ByVal wParam As Integer, lParam As Any) As Long
    Public Const LB_FINDSTRING = &H18F
    
Public ReturnValueStr As String
Public ReturnValueStr2 As String
Public ReturnValueInt As String
Public TotalDiff As String
Public EnableSearchID As Integer

Public frmSearchVal As String
Public TemplateValue As String

Public myCon As New adodb.Connection

'Sendkeys replacement
Public Const VK_TAB = 9
Public Const KEYEVENTF_EXTENDEDKEY = &H1
Public Const KEYEVENTF_KEYUP = &H2
Public Declare Sub keybd_event Lib "user32.dll" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)

'Wheel Scroll
Private Declare Function GetProp Lib "user32.dll" Alias "GetPropA" (ByVal hwnd As Long, ByVal lpString As String) As Long
Private Declare Function SetProp Lib "user32.dll" Alias "SetPropA" (ByVal hwnd As Long, ByVal lpString As String, ByVal hData As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function RemoveProp Lib "user32.dll" Alias "RemovePropA" (ByVal hwnd As Long, ByVal lpString As String) As Long
Private Declare Function CallWindowProc Lib "user32.dll" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function GetParent Lib "user32" (ByVal hwnd As Long) As Long

Private Const GWL_WNDPROC = -4
Private Const WM_MOUSEWHEEL = &H20A
Private Const CB_GETDROPPEDSTATE = &H157

Private Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Public GblSampleDetails As String

Public Declare Function ShowWindow Lib "user32" _
      (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
      
Public Const SW_HIDE = 0
Public Const SW_SHOW = 1

Public WorkStationID As String
Public ApproveSent As Boolean

Public Function OpenMainReport(ByVal strReportFileName As String, ParamArray strParameters()) As String

   Dim crxParameterField As CRAXDRT.ParameterFieldDefinition

   Dim intCtr As Integer
   Dim intTotalParam As Integer
   Dim crxtable As CRAXDRT.DatabaseTable
   Dim crxApplication As New CRAXDRT.Application
   On Error GoTo errFound
   If DBServerType = "LOCAL DATABASE" Then
        If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
            ModifyDSN ODBC_USER_DNS, MICROSOFT_ACCESS, "Laboratory", "Microsoft Access Database", DBDatabase
        Else
            CreateDSN ODBC_USER_DNS, MICROSOFT_ACCESS, "Laboratory", "Microsoft Access Database", DBDatabase
        End If
   Else
        If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
            ModifyDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer
        Else
            CreateDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer
        End If
   End If
   
   intTotalParam = UBound(strParameters)
   
   Set Report = crxApplication.OpenReport(strReportFileName, 1)
   For Each crxtable In Report.Database.Tables
      crxtable.SetLogOnInfo "Laboratory", DBDatabase, DBUserName, DBPassword
   Next

   If intTotalParam >= 0 Then
      For Each crxParameterField In Report.ParameterFields
         If intTotalParam >= intCtr Then
            crxParameterField.AddCurrentValue strParameters(intCtr)
         Else
            Exit For
         End If
         intCtr = intCtr + 1
      Next
   End If
errFound:
    If Err.Number = -2147206460 Then
        MsgBox "Result format not found. Please setup a Result format first.", vbOKOnly + vbExclamation, "Result Form"
        OpenMainReport = "Error"
    ElseIf Err.Number = -2147206461 Then
        MsgBox "Report File Not Found." & vbCrLf & vbCrLf & strReportFileName, vbExclamation + vbOKOnly, "Report"
        OpenMainReport = "Error"
    ElseIf Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbExclamation, "Result Form"
        OpenMainReport = "Error"
    Else
        OpenMainReport = ""
    End If
    Set crxParameterField = Nothing
    Set crxtable = Nothing
    Set crxApplication = Nothing
End Function

Public Function OpenMainReport2(ByVal strReportFileName As String, strParameters() As String) As String

   Dim crxParameterField As CRAXDRT.ParameterFieldDefinition

   Dim intCtr As Integer
   Dim intTotalParam As Integer
   Dim crxtable As CRAXDRT.DatabaseTable
   Dim crxApplication As New CRAXDRT.Application
   On Error GoTo errFound
   If DBServerType = "LOCAL DATABASE" Then
        If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
            ModifyDSN ODBC_USER_DNS, MICROSOFT_ACCESS, "Laboratory", "Microsoft Access Database", DBDatabase
        Else
            CreateDSN ODBC_USER_DNS, MICROSOFT_ACCESS, "Laboratory", "Microsoft Access Database", DBDatabase
        End If
   Else
        If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
            ModifyDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer
        Else
            CreateDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer
        End If
   End If
   
   intTotalParam = UBound(strParameters)
   
   Set Report = crxApplication.OpenReport(strReportFileName, 1)
   For Each crxtable In Report.Database.Tables
      crxtable.SetLogOnInfo "Laboratory", DBDatabase, DBUserName, DBPassword
   Next
'    MsgBox Report.ParameterFields.Count
   If intTotalParam >= 0 Then
      For Each crxParameterField In Report.ParameterFields
         If intTotalParam >= intCtr Then
            crxParameterField.AddCurrentValue strParameters(intCtr)
         Else
            Exit For
         End If
         intCtr = intCtr + 1
      Next
   End If
errFound:
    If Err.Number = -2147206460 Then
        MsgBox "Result format not found. Please setup a Result format first.", vbOKOnly + vbExclamation, "Result Form"
        OpenMainReport2 = "Error"
    ElseIf Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description, vbOKOnly + vbExclamation, "Result Form"
        OpenMainReport2 = "Error"
    Else
        OpenMainReport2 = ""
    End If
    Set crxParameterField = Nothing
    Set crxtable = Nothing
    Set crxApplication = Nothing
End Function

Public Sub OpenSubReport(ByVal strSubReport As String, ParamArray strParameters())
  Dim crxParameterField As CRAXDRT.ParameterFieldDefinition
   Dim intCtr As Integer
   Dim intTotalParam As Integer
   Dim crxtable As CRAXDRT.DatabaseTable
   Dim crxSubreport As CRAXDRT.Report

   intTotalParam = UBound(strParameters)
   Set crxSubreport = Report.OpenSubReport(strSubReport)

   For Each crxtable In crxSubreport.Database.Tables
      crxtable.SetLogOnInfo "Laboratory", DBDatabase, DBUserName, DBPassword
'     crxtable.Location = DBDatabase
 '    crxtable.SetLogOnInfo crxtable.LogOnServerName, DBDatabase, crxtable.LogOnUserID, DBPassword
   '   crxtable.Location = user.Database + Mid(crxtable.Location, InStr(1, crxtable.Location, "."))
'      crxtable.SetLogOnInfo User.ServerName, User.Database, "sa", User.ServerPassword
   Next

   If intTotalParam >= 0 Then
      For Each crxParameterField In crxSubreport.ParameterFields
         If intTotalParam >= intCtr Then
            crxParameterField.AddCurrentValue strParameters(intCtr)
         Else
            Exit For
         End If
         intCtr = intCtr + 1
      Next
   End If
   Set crxParameterField = Nothing
   Set crxtable = Nothing
   Set crxSubreport = Nothing
End Sub

Public Function ShowReportViewer(Optional blnShowGroupTree As Boolean = False, Optional strCaption As String = "", Optional blnDirectToPrinter As Boolean = False, Optional mRefNum As String = "", Optional myCopies As Integer = 1, Optional myTag As String = "", Optional mShowPrintButton As Boolean = True, Optional mShowApprove As Boolean = False) As Boolean
Dim frmView1 As New frmRptViewer
Dim strFormat As Integer
Dim FileExt As String
ApproveSent = False
If myCopies = 0 Then
 Set Report = Nothing
 Exit Function
End If
If blnDirectToPrinter Then
 'Report.Database.Verify
 Report.DisplayProgressDialog = True
 Report.PrintOut False, myCopies
    If strCaption = "Result Print Preview" Then
        If DBServerType = "LOCAL DATABASE" Then
            myConnection.Execute "Update tbLabInstrumentResults set Printed = TRUE where refnum ='" & mRefNum & "'"
            myConnection.Execute "Update tbPatientMaster set Printed = TRUE, PrintDate = #" & Format(Now, "mm/dd/yyyy HH:mm") & "# where refnum ='" & mRefNum & "'"
        Else
            'myConnection.Execute "Update tbLabInstrumentResults set Printed = 1 where refnum ='" & mRefNum & "'"
            myConnection.Execute "Update tbLabRequestLog set PrintDate = '" & Format(Now, "mm/dd/yyyy HH:mm") & "' where sampleid ='" & mRefNum & "'"
        End If
    End If

If Val(GetSetting("LMS", "VerSa", "EnableExport", "0")) = 1 Then
    Select Case GetSetting("LMS", "VerSa", "ExportType", "")
        Case "Comma Separated Values (CSV)"
            strFormat = 5
            FileExt = ".csv"
        Case "Excel (XLS)"
            strFormat = 29
            FileExt = ".xls"
        Case "Rich Text Format (RTF)"
            strFormat = 4
            FileExt = ".rtf"
        Case "HTML"
            strFormat = 32
            FileExt = ".html"
        Case "Word for Windows (DOC)"
            strFormat = 14
            FileExt = ".doc"
        Case "Text File"
            strFormat = 8
            FileExt = ".txt"
    End Select
    Report.ExportOptions.DestinationType = crEDTDiskFile
    Report.ExportOptions.FormatType = strFormat
    Report.ExportOptions.ApplicationFileName = "Result Format"
    Report.ExportOptions.DiskFileName = GetSetting("LMS", "VerSa", "ExportLocation", "") & myTag & FileExt
    Report.Export False
End If
 Set Report = Nothing
Else
   With frmRptViewer
      .Caption = strCaption
      .directPrint = blnDirectToPrinter
      .wRefNum = mRefNum
      .wShowPrintButton = mShowPrintButton
      .wShowApprove = mShowApprove
      .Show 1
   End With
End If
ShowReportViewer = ApproveSent
ApproveSent = False
End Function

Public Sub highLight()
On Error Resume Next
    With Screen.ActiveForm
        If (TypeOf .ActiveControl Is TextBox) Then
            .ActiveControl.SelStart = 0
            .ActiveControl.SelLength = Len(.ActiveControl)
        End If
    End With
End Sub

Public Sub highLight_bg()
On Error Resume Next
    With Screen.ActiveForm
        If (TypeOf .ActiveControl Is TextBox) Or (TypeOf .ActiveControl Is RichTextBox) Then
            If .ActiveControl.Locked Then
                .ActiveControl.BackColor = &H80FF80
            Else
                .ActiveControl.BackColor = &HC0E0FF
            End If
        End If
    End With
End Sub

Public Sub setFormColors(myForm As Form)
Dim ctr As Integer
On Error Resume Next
    myForm.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    myForm.fraTitle.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    myForm.lblTitle.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    For ctr = 0 To myForm.fraBody.UBound
        myForm.fraBody(ctr).BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    Next ctr
    myForm.lblStatus.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    For ctr = 0 To myForm.lblText.UBound
        myForm.lblText(ctr).ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    Next ctr
    myForm.msfgResult.BackColorFixed = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    myForm.msfgResult.ForeColorFixed = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
End Sub

Public Function getDefaultTemplate(myRefNum As String) As String
Dim rstData As adodb.Recordset
Dim rstProfile As adodb.Recordset
On Error GoTo errFound
Set rstProfile = myConnection.Execute("Select ProfileID from tbPatientMaster where InstrumentID = '" & InstrumentID & "' and RefNum = '" & myRefNum & "'")
Set rstData = myConnection.Execute("Select template from tblabprofiles where instrumentid = '" & InstrumentID & "' and profileid = '" & rstProfile.Fields("ProfileID").Value & "'")
yRPTName = GetSetting("HostForms_SA", "Settings", "ReportForm", "")
If rstData.RecordCount > 0 Then
    If Len(Trim(rstData.Fields("Template").Value & "")) > 0 Then
        getDefaultTemplate = rstData.Fields("Template").Value & ""
    Else
        getDefaultTemplate = yRPTName
    End If
Else
    getDefaultTemplate = yRPTName
End If
errFound:
    If Err.Number <> 0 Then
        getDefaultTemplate = yRPTName
        Exit Function
    End If
End Function

Public Function GetNumDay(testYear As Integer, testMonth As Integer) As Integer
    GetNumDay = Day(DateSerial(testYear, testMonth + 1, 0))
End Function

Public Function GenerateResultID(myStringValue As String) As String
Dim strLen As Integer
Dim ctr As Integer
Dim strtemp As String
strLen = Len(myStringValue)
strtemp = ""
For ctr = 1 To strLen
    strtemp = strtemp & Hex$(Asc(Mid(myStringValue, ctr, 1)))
Next ctr
GenerateResultID = strtemp
End Function


Private Function WindowProc(ByVal Lwnd As Long, ByVal Lmsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim MouseKeys As Long
  Dim Rotation As Long
  Dim Xpos As Long
  Dim Ypos As Long
  Dim fFrm As Form

  Select Case Lmsg
  
    Case WM_MOUSEWHEEL
    
      MouseKeys = wParam And 65535
      Rotation = wParam / 65536
      Xpos = lParam And 65535
      Ypos = lParam / 65536
      
      Set fFrm = GetForm(Lwnd)
      If fFrm Is Nothing Then
        ' it's not a form
        If Not IsOver(Lwnd, Xpos, Ypos) And IsOver(GetParent(Lwnd), Xpos, Ypos) Then
          ' it's not over the control and is over the form,
          ' so fire mousewheel on form (if it's not a dropped down combo)
          If SendMessage(Lwnd, CB_GETDROPPEDSTATE, 0&, 0&) <> 1 Then
            GetForm(GetParent(Lwnd)).MouseWheel MouseKeys, Rotation, Xpos, Ypos
            Exit Function ' Discard scroll message to control
          End If
        End If
      Else
        ' it's a form so fire mousewheel
        If IsOver(fFrm.hwnd, Xpos, Ypos) Then fFrm.MouseWheel MouseKeys, Rotation, Xpos, Ypos
      End If
  End Select
  
  WindowProc = CallWindowProc(GetProp(Lwnd, "PrevWndProc"), Lwnd, Lmsg, wParam, lParam)
End Function

Public Sub WheelHook(ByVal hwnd As Long)
  On Error Resume Next
  SetProp hwnd, "PrevWndProc", SetWindowLong(hwnd, GWL_WNDPROC, AddressOf WindowProc)
End Sub

Public Sub WheelUnHook(ByVal hwnd As Long)
  On Error Resume Next
  SetWindowLong hwnd, GWL_WNDPROC, GetProp(hwnd, "PrevWndProc")
  RemoveProp hwnd, "PrevWndProc"
End Sub

Public Sub FlexGridScroll(ByRef FG As MSHFlexGrid, ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
  Dim NewValue As Long
  Dim Lstep As Single

  On Error Resume Next
  With FG
    Lstep = 1
    Lstep = Int(Lstep)
    If .Rows < Lstep Then Exit Sub
    Do While Not (.RowIsVisible(.TopRow + Lstep))
      Lstep = Lstep - 1
    Loop
    If Rotation > 0 Then
        NewValue = .TopRow - Lstep
        If NewValue < 1 Then
            NewValue = 1
        End If
    Else
        NewValue = .TopRow + Lstep
        If NewValue > .Rows - 1 Then
            NewValue = .Rows - 1
        End If
    End If
    .TopRow = NewValue
  End With
End Sub

Public Function IsOver(ByVal hwnd As Long, ByVal lX As Long, ByVal lY As Long) As Boolean
  Dim rectCtl As RECT
  GetWindowRect hwnd, rectCtl
  With rectCtl
    If lX >= .Left And lX <= .Right And lY >= .Top And lY <= .Bottom Then IsOver = True
  End With
End Function

Private Function GetForm(ByVal hwnd As Long) As Form
  For Each GetForm In Forms
    If GetForm.hwnd = hwnd Then Exit Function
  Next GetForm
  Set GetForm = Nothing
End Function


