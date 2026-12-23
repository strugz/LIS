Attribute VB_Name = "modFunctions"
Option Explicit
Public myConnection As New ADODB.Connection
Public mycommand As New ADODB.Command
Public myStream As New ADODB.Stream
Public Report As New CRAXDRT.Report
Public ReportResult() As New CRAXDRT.Report
Public Const myKey = "3BlindMice"

Public DBServerType As String
Public DBUserName As String
Public DBPassword As String
Public DBDatabase As String
Public DBSchema As String
Public DBServer As String
Public DBSSPI As String
Public DBProvider As String
Public DBConnectionString As String

Public yRPTName As String

Public InstrumentID As String
Public HasComputationSettings As Boolean
Public sectionCode As String

Public rstMedtech As ADODB.Recordset
Public rstPhysician As ADODB.Recordset
Public rstHospital As ADODB.Recordset

Public ObjVSP As Object
Public EnableVSP As Integer

Public HostRE As Object

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Integer, ByVal wParam As Integer, lParam As Any) As Long
Public Const LB_FINDSTRING = &H18F
    
Public ReturnValueStr As String
Public ReturnValueStr2 As String
Public ReturnValueInt As String
Public TotalDiff As String
Public EnableSearchID As Integer

Public frmSearchVal As String
Public TemplateValue As String

Public myCon As New ADODB.Connection

'Sendkeys replacement
Public Const VK_TAB = 9
Public Const KEYEVENTF_EXTENDEDKEY = &H1
Public Const KEYEVENTF_KEYUP = &H2
Public Declare Sub keybd_event Lib "user32.dll" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)

'Wheel Scroll
Private Declare Function GetProp Lib "user32.dll" Alias "GetPropA" (ByVal hWnd As Long, ByVal lpString As String) As Long
Private Declare Function SetProp Lib "user32.dll" Alias "SetPropA" (ByVal hWnd As Long, ByVal lpString As String, ByVal hData As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function RemoveProp Lib "user32.dll" Alias "RemovePropA" (ByVal hWnd As Long, ByVal lpString As String) As Long
Private Declare Function CallWindowProc Lib "user32.dll" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
Private Declare Function GetParent Lib "user32" (ByVal hWnd As Long) As Long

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
      (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
      
Public Const SW_HIDE = 0
Public Const SW_SHOW = 1

Private Type PRINTER_DEFAULTS
   pDatatype As Long
   pDevmode As Long
   DesiredAccess As Long
End Type

Private Type PRINTER_INFO_2
   pServerName As Long
   pPrinterName As Long
   pShareName As Long
   pPortName As Long
   pDriverName As Long
   pComment As Long
   pLocation As Long
   pDevmode As Long               ' Pointer to DEVMODE
   pSepFile As Long
   pPrintProcessor As Long
   pDatatype As Long
   pParameters As Long
   pSecurityDescriptor As Long    ' Pointer to SECURITY_DESCRIPTOR
   Attributes As Long
   Priority As Long
   DefaultPriority As Long
   StartTime As Long
   UntilTime As Long
   Status As Long
   cJobs As Long
   AveragePPM As Long
End Type

Private Type DevMode
   dmDeviceName As String * 32
   dmSpecVersion As Integer
   dmDriverVersion As Integer
   dmSize As Integer
   dmDriverExtra As Integer
   dmFields As Long
   dmOrientation As Integer
   dmPaperSize As Integer
   dmPaperLength As Integer
   dmPaperWidth As Integer
   dmScale As Integer
   dmCopies As Integer
   dmDefaultSource As Integer
   dmPrintQuality As Integer
   dmColor As Integer
   dmDuplex As Integer
   dmYResolution As Integer
   dmTTOption As Integer
   dmCollate As Integer
   dmFormName As String * 32
   dmUnusedPadding As Integer
   dmBitsPerPel As Integer
   dmPelsWidth As Long
   dmPelsHeight As Long
   dmDisplayFlags As Long
   dmDisplayFrequency As Long
   dmICMMethod As Long
   dmICMIntent As Long
   dmMediaType As Long
   dmDitherType As Long
   dmReserved1 As Long
   dmReserved2 As Long
End Type

Private Const DM_ORIENTATION = &H1
Private Const DM_PAPERSIZE = &H2
Private Const DM_PAPERLENGTH = &H4
Private Const DM_PAPERWIDTH = &H8
Private Const DM_DEFAULTSOURCE = &H200
Private Const DM_PRINTQUALITY = &H400
Private Const DM_COLOR = &H800
Private Const DM_DUPLEX = &H1000

Private Const DM_IN_BUFFER = 8
Private Const DM_OUT_BUFFER = 2

Private Const DELETE = &H10000
Private Const READ_CONTROL = &H20000          ' Allowed to read device information
Private Const WRITE_DAC = &H40000             ' Allowed to write device access control info
Private Const WRITE_OWNER = &H80000           ' Allowed to change the object owner
' Combining these for full access to a device  (DELETE + READ_CONTROL + WRITE_DAC + WRITE_OWNER):
Private Const STANDARD_RIGHTS_REQUIRED = &HF0000

Private Const SERVER_ACCESS_ADMINISTER = &H1  ' Access rights to administer print servers.
Private Const SERVER_ACCESS_ENUMERATE = &H2   ' Access rights to enumerate print servers.
Private Const PRINTER_ACCESS_ADMINISTER = &H4 ' Access rights for printers to perform administrative tasks.
Private Const PRINTER_ACCESS_USE = &H8        ' Access rights for printers for general use (printing, querying).

' Access which allows you to set duplex on or off
Private Const PRINTER_NORMAL_ACCESS = (READ_CONTROL Or PRINTER_ACCESS_USE)

Private Const PRINTER_ENUM_CONNECTIONS = &H4
Private Const PRINTER_ENUM_LOCAL = &H2

Private Declare Function ClosePrinter Lib "winspool.drv" _
      (ByVal hPrinter As Long) As Long
Private Declare Function DocumentProperties Lib "winspool.drv" _
      Alias "DocumentPropertiesA" (ByVal hWnd As Long, _
      ByVal hPrinter As Long, ByVal pDeviceName As String, _
      ByVal pDevModeOutput As Long, ByVal pDevModeInput As Long, _
      ByVal fMode As Long) As Long
Private Declare Function GetPrinter Lib "winspool.drv" Alias _
      "GetPrinterA" (ByVal hPrinter As Long, ByVal level As Long, _
      pPrinter As Byte, ByVal cbBuf As Long, pcbNeeded As Long) As Long
Private Declare Function OpenPrinter Lib "winspool.drv" Alias _
      "OpenPrinterA" (ByVal pPrinterName As String, phPrinter As Long, _
      pDefault As PRINTER_DEFAULTS) As Long
Private Declare Function SetPrinter Lib "winspool.drv" Alias _
      "SetPrinterA" (ByVal hPrinter As Long, ByVal level As Long, _
      pPrinter As Byte, ByVal Command As Long) As Long
Private Declare Function EnumPrinters Lib "winspool.drv" _
      Alias "EnumPrintersA" _
      (ByVal flags As Long, ByVal name As String, ByVal level As Long, _
      pPrinterEnum As Long, ByVal cdBuf As Long, pcbNeeded As Long, _
      pcReturned As Long) As Long

Private Declare Function PtrToStr Lib "kernel32" Alias "lstrcpyA" _
      (ByVal RetVal As String, ByVal Ptr As Long) As Long

Private Declare Function StrLen Lib "kernel32" Alias "lstrlenA" _
      (ByVal Ptr As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
      (pDest As Any, pSource As Any, ByVal cbLength As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Declare Function DeviceCapabilities Lib "winspool.drv" _
      Alias "DeviceCapabilitiesA" (ByVal lpDeviceName As String, _
      ByVal lpPort As String, ByVal iIndex As Long, lpOutput As Any, _
      ByVal dev As Long) As Long


Private Declare Function SetParent Lib "user32.dll" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Public Const BS_LEFT    As Long = &H100&
Public Const BS_RIGHT   As Long = &H200&
Public Const BS_CENTER  As Long = &H300&
Public Const BS_TOP     As Long = &H400&
Public Const BS_BOTTOM  As Long = &H800&
Public Const BS_vCENTER As Long = &HC00

Private Const GWL_STYLE  As Long = (-16)

Private Declare Function GetWindowLong Lib "user32.dll" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long

Public WorkStationID As String
Public ApproveSent As Boolean
Public PrintSent As Boolean
Public ReportSectionSignature1() As Integer
Public ReportSectionObjIndex1() As Integer
Public ReportSectionSignature2() As Integer
Public ReportSectionObjIndex2() As Integer
Public ReportCurrentIndex As Integer
Public ReportSection1() As CRAXDRT.section
Public ReportSection2() As CRAXDRT.section
Private tempForms As New ClassForms

Public Function PtrObj(ByVal Pointer As Long) As Object
Dim objObject   As Object
    CopyMemory objObject, Pointer, 4&
    Set PtrObj = objObject
    CopyMemory objObject, 0&, 4&
End Function


Public Function OpenReportResult(ByVal strReportFileName As String, ParamArray strParameters()) As String
   Dim crxParameterField As CRAXDRT.ParameterFieldDefinition
   Dim ctr As Integer, ctr2 As Integer
   Dim arrTemp1() As String
   Dim arrTemp2() As String
   Dim intCtr As Integer
   Dim intTotalParam As Integer
   Dim crxtable As CRAXDRT.DatabaseTable
   Dim crxApplication As New CRAXDRT.Application
   Dim DefaultPaper As Long
   Dim secIdx As Integer
   On Error GoTo errFound
   If strReportFileName = "COMMAND" Then
        OpenReportResult = "COMMAND"
        Exit Function
   End If
    DefaultPaper = 1
    If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
        ModifyDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI), DBProvider
    Else
        CreateDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI), DBProvider
    End If
   arrTemp1 = Split(strReportFileName, vbCr)
   If UBound(arrTemp1) >= 0 Then
    ReDim ReportResult(UBound(arrTemp1))
    For ctr = 0 To UBound(arrTemp1)
        arrTemp2 = Split(arrTemp1(ctr), "^")
        intCtr = 0
       intTotalParam = UBound(strParameters)
       
        DefaultPaper = GetPrinterProperty(Printer.DeviceName, 2)
        SetPrinterProperty Printer.DeviceName, 2, GetSetting("LMS", "PrinterPaperSize", IIf(Len(arrTemp2(2)) > 0, arrTemp2(2), "8.50 x 11.00"), "1")

       Set ReportResult(ctr) = crxApplication.OpenReport(arrTemp2(1), 1)
       ReportResult(ctr).SelectPrinter Printer.driverName, Printer.DeviceName, RealPrinterPort(Printer.DeviceName, Printer.Port)
       ReportResult(ctr).EnableParameterPrompting = False
       For Each crxtable In ReportResult(ctr).Database.Tables
          crxtable.SetLogOnInfo "Laboratory", DBDatabase, DBUserName, DBPassword
       Next
       If intTotalParam >= 0 Then
          For Each crxParameterField In ReportResult(ctr).ParameterFields
             If intTotalParam >= intCtr Then
                crxParameterField.AddCurrentValue strParameters(intCtr)
             Else
                Exit For
             End If
             intCtr = intCtr + 1
          Next
       End If
    If ctr = 0 Then
        ReDim ReportSectionObjIndex1(UBound(arrTemp1)) As Integer
        ReDim ReportSectionSignature1(UBound(arrTemp1)) As Integer
        ReDim ReportSectionObjIndex2(UBound(arrTemp1)) As Integer
        ReDim ReportSectionSignature2(UBound(arrTemp1)) As Integer
    End If
    secIdx = SigSectionIndex(ReportResult(ctr), SigDetail(arrTemp2, 9), SigDetail(arrTemp2, 3))
    If secIdx > 0 Then
        ReportSectionObjIndex1(ctr) = SigObjectIndex(ReportResult(ctr), secIdx, SigDetail(arrTemp2, 11), SigDetail(arrTemp2, 5))
        ReportSectionSignature1(ctr) = SigObjectIndex(ReportResult(ctr), secIdx, SigDetail(arrTemp2, 13), SigDetail(arrTemp2, 7))
    End If
    secIdx = SigSectionIndex(ReportResult(ctr), SigDetail(arrTemp2, 10), SigDetail(arrTemp2, 4))
    If secIdx > 0 Then
        ReportSectionObjIndex2(ctr) = SigObjectIndex(ReportResult(ctr), secIdx, SigDetail(arrTemp2, 12), SigDetail(arrTemp2, 6))
        ReportSectionSignature2(ctr) = SigObjectIndex(ReportResult(ctr), secIdx, SigDetail(arrTemp2, 14), SigDetail(arrTemp2, 8))
    End If
    Set crxParameterField = Nothing
    Set crxtable = Nothing
    Set crxApplication = Nothing
    SetPrinterProperty Printer.DeviceName, 2, DefaultPaper
    Next ctr
   Else
    OpenReportResult = "No Record"
   End If
errFound:
    If Err.Number = -2147206460 Then
        MsgBox "Result format not found. Please setup a Result format first.", vbOKOnly + vbExclamation, "Result Form"
        OpenReportResult = "Error"
    ElseIf Err.Number = -2147206461 Then
        MsgBox "Report File Not Found." & vbCrLf & vbCrLf & strReportFileName, vbExclamation + vbOKOnly, "Report"
        OpenReportResult = "Error"
    ElseIf Err.Number <> 0 Then
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & "MODULE: MODFUNCTIONS(OpenReportResult)", vbOKOnly + vbExclamation, "Result Form"
        OpenReportResult = "Error"
    Else
        If OpenReportResult <> "No Record" Then OpenReportResult = ""
    End If
End Function

Public Function OpenMainReport(ByVal strReportFileName As String, ParamArray strParameters()) As String

   Dim crxParameterField As CRAXDRT.ParameterFieldDefinition
'   Dim crxSections As CRAXDRT.section
   Dim ctr As Integer
   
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
            ModifyDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI), DBProvider
        Else
            CreateDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI), DBProvider
        End If
   End If
   
   intTotalParam = UBound(strParameters)
   
   Set Report = crxApplication.OpenReport(strReportFileName, 1)
   Report.EnableParameterPrompting = False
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
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & "MODULE: MODFUNCTIONS(OpenMainReport)", vbOKOnly + vbExclamation, "Result Form"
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
    If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
        ModifyDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI), DBProvider
    Else
        CreateDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI), DBProvider
    End If
   Set Report = Nothing
   intTotalParam = UBound(strParameters)
   Set Report = crxApplication.OpenReport(strReportFileName, 1)
   Report.EnableParameterPrompting = False
   For Each crxtable In Report.Database.Tables
      crxtable.SetLogOnInfo "Laboratory", DBDatabase, DBUserName, DBPassword
   Next
   If Report.Application.GetVersion <> 2304 Then Report.Database.Verify
   intCtr = 0
'    MsgBox Report.ParameterFields.Count
   If intTotalParam >= 0 Then
      For Each crxParameterField In Report.ParameterFields
         If intTotalParam >= intCtr Then
            crxParameterField.AddCurrentValue Trim(strParameters(intCtr))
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
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & "MODULE: MODFUNCTIONS(OpenMainReport2)", vbOKOnly + vbExclamation, "Result Form"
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

Public Function ShowReportResultViewer(Optional blnShowGroupTree As Boolean = False, _
            Optional strCaption As String = "", Optional blnDirectToPrinter As Boolean = False, _
            Optional mRefNum As String = "", Optional myCopies As Integer = 1, _
            Optional myStatusTag As String = "", Optional mShowPrintButton As Boolean = True, _
            Optional mShowApprove As Boolean = False, Optional mFolder As String = "", _
            Optional mFileName As String = "", Optional mUserID As String = "", _
            Optional mSupplementary As String = "", Optional mReportDetails As String = "", _
            Optional mShowRelease As Boolean = False, Optional mBypassPrinter As Boolean = False) As Boolean
Dim strFormat As Integer
Dim FileExt As String
Dim ctr As Integer
Dim arrTemp() As String

Dim arrTemp1() As String
Dim arrTemp2() As String
Dim rptSectionID As String
Dim rptSectionID2 As String
Dim hasDetails As Boolean
Dim Printcount As Integer
ApproveSent = False
PrintSent = False
If UBound(ReportResult) >= 0 Then
    If myCopies = 0 Then
        For ctr = 0 To UBound(ReportResult)
            Set ReportResult(ctr) = Nothing
        Next ctr
        Exit Function
    End If
    If blnDirectToPrinter Then
     For ctr = 0 To UBound(ReportResult)
        ' Resolve signature sections per report: index first, name as fallback
        ' (see SigSectionIndex), same as frmRptViewer2.LoadReport and OpenReportResult.
        rptSectionID = ""
        rptSectionID2 = ""
        hasDetails = False
        If InStr(1, mReportDetails, vbCr) > 0 Then
            arrTemp1 = Split(mReportDetails, vbCr)
            If ctr <= UBound(arrTemp1) Then
                If InStr(1, arrTemp1(ctr), "^") > 0 Then
                    arrTemp2 = Split(arrTemp1(ctr), "^")
                    hasDetails = True
                End If
            End If
        ElseIf InStr(1, mReportDetails, "^") > 0 Then
            arrTemp2 = Split(mReportDetails, "^")
            hasDetails = True
        End If
        If hasDetails Then
            If UBound(arrTemp2) >= 7 Then
                rptSectionID = SigSectionName(ReportResult(ctr), arrTemp2, 9, 3)
                rptSectionID2 = SigSectionName(ReportResult(ctr), arrTemp2, 10, 4)
            End If
        End If
         Set tempForms.cReportSection = SafeSection(ReportResult(ctr), rptSectionID)
         Set tempForms.cReportSection2 = SafeSection(ReportResult(ctr), rptSectionID2)
         If ReportResult(ctr).Application.GetVersion <> 2304 Then ReportResult(ctr).Database.Verify
         ReportResult(ctr).DisplayProgressDialog = True
         ReportCurrentIndex = ctr
         If Not mBypassPrinter Then
            ReportResult(ctr).PrintOut False, myCopies
        End If
         If strCaption = "Result Print Preview" Then
             myConnection.Execute "Update tbLabRequestLog set PrintDate = '" & Format(Now, "mm/dd/yyyy HH:mm") & "' where sampleid ='" & mRefNum & "'"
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
                    Case "PDF File"
                        strFormat = 31
                        FileExt = ".pdf"
                End Select
                If Len(Trim(mFileName)) > 0 Then
                    ReportResult(ctr).ExportOptions.DestinationType = crEDTDiskFile
                    ReportResult(ctr).ExportOptions.formatType = strFormat
                    ReportResult(ctr).ExportOptions.ApplicationFileName = "Result Format"
                    ReportResult(ctr).ExportOptions.DiskFileName = CheckFolder(GetSetting("LMS", "VerSa", "ExportLocation", ""), mFolder, mFileName, mRefNum) & mFileName & FileExt
                    'ReportResult(ctr).ExportOptions.PDFExportAllPages = True
                    ReportResult(ctr).Export False
                End If
            End If
            If Len(Trim(rptSectionID)) > 0 Then Set tempForms.cReportSection = Nothing
            If Len(Trim(rptSectionID2)) > 0 Then Set tempForms.cReportSection2 = Nothing
            Set ReportResult(ctr) = Nothing
        Next ctr
    Else
       With frmRptViewer2
          .wShowRelease = mShowRelease
          .wCaption = strCaption
          .directPrint = blnDirectToPrinter
          .wRefNum = mRefNum
          .wShowPrintButton = mShowPrintButton
          .wShowApprove = mShowApprove
          .wTag = myStatusTag
          .wUserID = mUserID
          .wSupplementary = mSupplementary
          .Show 1
       End With
    End If
    ShowReportResultViewer = ApproveSent
'    ApproveSent = False
End If
If UBound(ReportResult) >= 0 Then
    For ctr = 0 To UBound(ReportResult)
        Set ReportResult(ctr) = Nothing
    Next ctr
Else
    MsgBox "Report not set or no data to display", vbInformation + vbOKOnly, "Report Error"
End If
End Function

Public Function ShowReportViewer(Optional blnShowGroupTree As Boolean = False, Optional strCaption As String = "", Optional blnDirectToPrinter As Boolean = False, Optional mRefNum As String = "", Optional myCopies As Integer = 1, Optional myTag As String = "", Optional mShowPrintButton As Boolean = True, Optional mShowApprove As Boolean = False, Optional mFolder As String = "", Optional mFileName As String = "") As Boolean
Dim frmView1 As New frmRptViewer
Dim strFormat As Integer
Dim FileExt As String
ApproveSent = False
PrintSent = False
If myCopies = 0 Then
 Set Report = Nothing
 Exit Function
End If
If blnDirectToPrinter Then
 If Report.Application.GetVersion <> 2304 Then Report.Database.Verify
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
        If Len(Trim(mFileName)) > 0 Then
            Report.ExportOptions.DestinationType = crEDTDiskFile
            Report.ExportOptions.formatType = strFormat
            Report.ExportOptions.ApplicationFileName = "Result Format"
            Report.ExportOptions.DiskFileName = CheckFolder(GetSetting("LMS", "VerSa", "ExportLocation", ""), mFolder, mFileName, mRefNum) & mFileName & FileExt
            Report.Export False
        End If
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
Set Report = Nothing
End Function


Private Function CheckFolder(mDir As String, mFolder As String, mFileName As String, mRefNum As String) As String
Dim tempFolder As String
Dim tempFileName As String
tempFolder = ""
If Len(Trim(Dir(mDir & mFolder, vbDirectory))) = 0 Then
    MkDir mDir & mFolder
End If
tempFolder = mDir & mFolder & "\"

tempFileName = Dir(mDir & mFolder & "\" & "*-" & mRefNum & ".*")
If Len(Trim(tempFileName)) > 0 Then
    Kill mDir & mFolder & "\" & tempFileName
End If
CheckFolder = tempFolder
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
    myForm.mAccent.BackColor = GetSetting("LMS", "FormColors", "Accent", &H271A01)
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
Dim rstData As ADODB.Recordset
Dim rstProfile As ADODB.Recordset
On Error GoTo errFound
Set rstProfile = myConnection.Execute("Select ProfileID from tbPatientMaster where InstrumentID = '" & InstrumentID & "' and RefNum = '" & myRefNum & "'")
Set rstData = myConnection.Execute("Select template from tblabprofiles where instrumentid = '" & InstrumentID & "' and profileid = '" & rstProfile.Fields("ProfileID").Value & "'")
yRPTName = GetSetting("HostForms2_SA", "Settings", "ReportForm", "")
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
Dim StrLen As Integer
Dim ctr As Integer
Dim strTemp As String
StrLen = Len(myStringValue)
strTemp = ""
For ctr = 1 To StrLen
    strTemp = strTemp & Hex$(Asc(Mid(myStringValue, ctr, 1)))
Next ctr
GenerateResultID = strTemp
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
        If IsOver(fFrm.hWnd, Xpos, Ypos) Then fFrm.MouseWheel MouseKeys, Rotation, Xpos, Ypos
      End If
  End Select
  
  WindowProc = CallWindowProc(GetProp(Lwnd, "PrevWndProc"), Lwnd, Lmsg, wParam, lParam)
End Function

Public Sub WheelHook(ByVal hWnd As Long)
  On Error Resume Next
  SetProp hWnd, "PrevWndProc", SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc)
End Sub

Public Sub WheelUnHook(ByVal hWnd As Long)
  On Error Resume Next
  SetWindowLong hWnd, GWL_WNDPROC, GetProp(hWnd, "PrevWndProc")
  RemoveProp hWnd, "PrevWndProc"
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

Public Function IsOver(ByVal hWnd As Long, ByVal lX As Long, ByVal lY As Long) As Boolean
  Dim rectCtl As RECT
  GetWindowRect hWnd, rectCtl
  With rectCtl
    If lX >= .Left And lX <= .Right And lY >= .Top And lY <= .Bottom Then IsOver = True
  End With
End Function

Private Function GetForm(ByVal hWnd As Long) As Form
  For Each GetForm In Forms
    If GetForm.hWnd = hWnd Then Exit Function
  Next GetForm
  Set GetForm = Nothing
End Function

Public Function Parse(ByVal Exp As String) As Double
Exp = RemSpaces(Exp)    'Remove Spaces
Exp = RemPlusMinus(Exp) 'Change +- to - and -- to +
IsValid (Exp)           'Invalid equations trapping
'The If's are to make sure the code is run only if neccessary
If InStr(1, Exp, "[") > 0 Then Exp = CSTA(Exp)          'Eliminate Cos/Sin/Tan/Atn from equation.
If InStr(1, Exp, "|") > 0 Then Exp = Abso(Exp)          'Eliminate Absolute signs from equation.
If InStr(1, Exp, "(") > 0 Then Exp = Parentheses(Exp)   'Eliminate Parentheses from equation.
If InStr(1, Exp, "^") > 0 Then Exp = Power(Exp)         'Eliminate Exponentials from equation.
If InStr(1, Exp, "*") > 0 Then Exp = Mul(Exp)           'Eliminate Multiplications from equation.
If InStr(1, Exp, "/") > 0 Then Exp = Div(Exp)           'Eliminate Divisions from equation.
If Exp = "Impossible" Then                              'If Division by Zero
    Err.Raise 11                                        'let the calling procedure know what happened
    Exit Function
End If
If InStr(1, Exp, "+") > 0 Then Exp = Add(Exp)           'Eliminate Addition from equation.
If InStr(2, Exp, "-") > 0 Then Exp = Subt(Exp)          'Eliminate Subtraction from equation.
Parse = CDbl(Exp)
End Function
Public Function Mul(ByVal Exp As String) As String
Dim Place As Integer    'Where the sign is found
Dim X As Integer        'Travel backward and forward on the string
Dim Y As Integer        'Counter
Dim Before As String    'What number goes before the sign
Dim After As String     'What number goes after the sign
Dim NewExp As String
Dim BeforeStr As String 'Used to save the text that goes before our calculation
Exp = RemPlusMinus(Exp) 'Make sure previous calculation didn't leave +- or --
Mul = Exp               'Incase there's nothing to do, make sure the function returns correct information
Place = InStr(1, Exp, "*")
If Place > 0 Then
    Y = 0
    X = Place
    Do 'loop backwards on the string to find out the number before the sign
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-" Or Y = 1) And (Mid(Exp, X, 1) <> "/") Then
            Before = Mid(Exp, X, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-" And Y <> 1) Or (Mid(Exp, X, 1) = "/") 'As Long as we didn't get to the start or to another sign - continue traveling backwards.
    BeforeStr = Mid(Exp, 1, X)
    Y = 0
    X = Place
    Do
        Y = Y + 1
        X = X + 1
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-" Or Y = 1) And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            After = Mid(Exp, Place + 1, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-" And Y <> 1) Or (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "/") Or (X > Len(Exp)) 'As long as we didn't get to the end or to another sign - continue traveling forward.
    NewExp = BeforeStr & CDbl(Before) * CDbl(After) & Mid(Exp, X)
    If InStr(1, NewExp, "*") > 0 Then
        NewExp = Mul(NewExp) 'Recourse incase there are *'s left
    End If
    Mul = NewExp
End If
End Function

Public Function Add(ByVal Exp As String) As String
Dim Place As Integer
Dim X As Integer
Dim Y As Integer
Dim Before As String
Dim After As String
Dim NewExp As String
Dim BeforeStr As String
Exp = RemPlusMinus(Exp)
Add = Exp
Place = InStr(1, Exp, "+")
If Place > 0 Then
    Y = 0
    X = Place
    Do 'loop backwards on the string to find out the number before the sign
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If (Mid(Exp, X, 1) <> "-" Or X = 1) And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            Before = Mid(Exp, X, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "-" And X <> 1) Or (Mid(Exp, X, 1) = "/")
    BeforeStr = Mid(Exp, 1, X)
    Y = 0
    X = Place
    Do
        Y = Y + 1
        X = X + 1
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-") And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            After = Mid(Exp, Place + 1, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-") Or (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "/") Or (X > Len(Exp))
    NewExp = BeforeStr & CDbl(Before) + CDbl(After) & Mid(Exp, X)
    If InStr(1, NewExp, "+") > 0 Then
        NewExp = Add(NewExp) 'Recourse incase there are +'s left
    End If
    Add = NewExp
End If
End Function

Public Function Subt(ByVal Exp As String) As String
Dim Place As Integer
Dim X As Integer
Dim Y As Integer
Dim Before As String
Dim After As String
Dim NewExp As String
Dim BeforeStr As String
Exp = RemPlusMinus(Exp)
Subt = Exp
Place = InStr(1, Exp, "-")
If Place = 1 Then Place = InStr(2, Exp, "-")
If Place > 1 Then
    Y = 0
    X = Place
    Do 'loop backwards on the string to find out the number before the sign
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            Before = Mid(Exp, X, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "/")
    BeforeStr = Mid(Exp, 1, X)
    Y = 0
    X = Place
    Do
        Y = Y + 1
        X = X + 1
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-") And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            After = Mid(Exp, Place + 1, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-") Or (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "/") Or (X > Len(Exp))
    NewExp = BeforeStr & CDbl(Before) - CDbl(After) & Mid(Exp, X)
    If InStr(1, NewExp, "-") > 0 Then
        NewExp = Subt(NewExp) 'Recourse incase there are -'s left
    End If
    Subt = NewExp
End If
End Function
Public Function Parentheses(ByVal Exp As String) As String
Dim Place As Integer
Dim Y As Integer
Dim X As Integer
Dim BeforeStr As String
Dim MiddleStr As String
Dim NewExp As String
Exp = RemPlusMinus(Exp)
Parentheses = Exp
Place = InStr(1, Exp, ")")
If Place > 0 Then
    Y = 0
    X = Place
    Do 'loop to find the inside of the parentheses
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If Mid(Exp, X, 1) <> "(" Then
            MiddleStr = Mid(Exp, X, Y)
        End If
    Loop Until Mid(Exp, X, 1) = "("
    BeforeStr = "" 'if it's the beginning of the string - there is nothing before.
    If X > 0 Then BeforeStr = Mid(Exp, 1, X - 1)
    NewExp = BeforeStr & Parse(MiddleStr) & Mid(Exp, Place + 1)
    If InStr(1, Exp, ")") > 0 Then
        NewExp = Parentheses(NewExp) 'Recourse incase there are more parentheses
    End If
    Parentheses = NewExp
End If
End Function

Public Function Div(ByVal Exp As String) As String
On Error Resume Next
Dim Place As Integer
Dim X As Integer
Dim Y As Integer
Dim Before As String
Dim After As String
Dim NewExp As String
Dim BeforeStr As String
Exp = RemPlusMinus(Exp)
Div = Exp
Place = InStr(1, Exp, "/")
If Place > 0 Then
    Y = 0
    X = Place
    Do 'loop backwards on the string to find out the number before the sign
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-" Or Y = 1) And (Mid(Exp, X, 1) <> "*") Then
            Before = Mid(Exp, X, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-" And Y <> 1) Or (Mid(Exp, X, 1) = "*")
    BeforeStr = Mid(Exp, 1, X)
    Y = 0
    X = Place
    Do
        Y = Y + 1
        X = X + 1
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-" Or Y = 1) And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            After = Mid(Exp, Place + 1, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-" And Y <> 1) Or (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "/") Or (X > Len(Exp))
    NewExp = BeforeStr & CDbl(Before) / CDbl(After) & Mid(Exp, X)
    If Err.Number = 11 Then
        Div = "Impossible"
        Exit Function
    End If
    If InStr(1, NewExp, "/") > 0 Then
        NewExp = Div(NewExp) 'Recourse incase there are /'s left
    End If
    If InStr(1, NewExp, "E") > 0 Then NewExp = Round(NewExp, 10)
    Div = NewExp
End If
End Function
Public Function Power(ByVal Exp As String) As String
Dim Place As Integer
Dim X As Integer
Dim Y As Integer
Dim Before As String
Dim After As String
Dim NewExp As String
Dim BeforeStr As String
Exp = RemPlusMinus(Exp)
Power = Exp
Place = InStr(1, Exp, "^")
If Place > 0 Then
    Y = 0
    X = Place
    Do 'loop backwards on the string to find out the number before the sign
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-" Or X = 1) And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            Before = Mid(Exp, X, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-" And X <> 1) Or (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "/")
    BeforeStr = Mid(Exp, 1, X)
    Y = 0
    X = Place
    Do
        Y = Y + 1
        X = X + 1
        If (Mid(Exp, X, 1) <> "+") And (Mid(Exp, X, 1) <> "-") And (Mid(Exp, X, 1) <> "*") And (Mid(Exp, X, 1) <> "/") Then
            After = Mid(Exp, Place + 1, Y)
        End If
    Loop Until (Mid(Exp, X, 1) = "+") Or (Mid(Exp, X, 1) = "-") Or (Mid(Exp, X, 1) = "*") Or (Mid(Exp, X, 1) = "/") Or (X > Len(Exp))
    NewExp = BeforeStr & CDbl(Before) ^ CDbl(After) & Mid(Exp, X)
    If InStr(1, NewExp, "^") > 0 Then
        NewExp = Power(NewExp) 'Recourse incase there are ^'s left
    End If
    Power = NewExp
End If
End Function
Public Function RemPlusMinus(ByVal Exp As String) As String
Dim Place As Integer
Dim NewExp As String
RemPlusMinus = Exp
Place = InStr(1, Exp, "+-")
If Place > 0 Then
    NewExp = Left(Exp, Place - 1) & "-" & Right(Exp, Len(Exp) - Place - 1)
    If InStr(1, NewExp, "+-") > 0 Then
        NewExp = RemPlusMinus(NewExp)
    End If
RemPlusMinus = NewExp
End If
Place = InStr(1, NewExp, "--")
If Place > 0 Then
    NewExp = Left(NewExp, Place - 1) & "+" & Right(NewExp, Len(NewExp) - Place - 1)
    If InStr(1, NewExp, "--") > 0 Then
        NewExp = RemPlusMinus(NewExp)
    End If
RemPlusMinus = NewExp
End If
End Function

Public Function Abso(ByVal Exp As String) As String
Dim first As Integer
Dim second As Integer
Dim NewExp As String
Abso = Exp
first = InStr(1, Exp, "|")
If first = 0 Then Exit Function
second = InStr(first + 1, Exp, "|")
NewExp = Mid(Exp, first + 1, second - first - 1)
NewExp = CStr(Parse(NewExp))
Abso = Mid(Exp, 1, first - 1) & Abs(CDbl(NewExp)) & Mid(Exp, second + 1)
End Function

Public Function CSTA(ByVal Exp As String) As String
Dim Place As Integer
Dim Y As Integer
Dim X As Integer 'CSTA = Cos Sin Tan Atn
Dim BeforeStr As String
Dim MiddleStr As String
Dim NewExp As String
Dim XType As String
Exp = RemPlusMinus(Exp)
CSTA = Exp
Place = InStr(1, Exp, "]")
If Place > 0 Then
    Y = 0
    X = Place
    Do 'loop to find the inside of the brackets
        Y = Y + 1
        X = X - 1
        If X = 0 Then Exit Do 'incase we got to the start of the string
        If Mid(Exp, X, 1) <> "[" Then
            MiddleStr = Mid(Exp, X, Y)
        End If
    Loop Until Mid(Exp, X, 1) = "["
    BeforeStr = "" 'if it's the beginning of the string - there is nothing before.
    If X > 0 Then BeforeStr = Mid(Exp, 1, X - 4)
    If X > 0 Then XType = Mid(Exp, X - 3, 3)
    Select Case XType
    Case "cos"
        NewExp = BeforeStr & Cos(CDbl(Parse(MiddleStr))) & Mid(Exp, Place + 1)
    Case "sin"
        NewExp = BeforeStr & Sin(CDbl(Parse(MiddleStr))) & Mid(Exp, Place + 1)
    Case "tan"
        NewExp = BeforeStr & Tan(CDbl(Parse(MiddleStr))) & Mid(Exp, Place + 1)
    Case "atn"
        NewExp = BeforeStr & Atn(CDbl(Parse(MiddleStr))) & Mid(Exp, Place + 1)
    End Select
    If InStr(1, Exp, "]") > 0 Then
        NewExp = CSTA(NewExp) 'Recourse incase there are more brackets
    End If
    CSTA = NewExp
End If
End Function

Public Function RemSpaces(ByVal Exp As String) As String
Dim X As Integer
Dim NewExp As String
If Exp = "" Then Exit Function
X = 0
Do
X = X + 1
If Mid(Exp, X, 1) <> " " Then NewExp = NewExp & Mid(Exp, X, 1)
Loop Until X = Len(Exp)
RemSpaces = NewExp
End Function

Public Sub IsValid(Exp As String)
Dim Temp As String
Dim X As Integer
X = 0
Do
    X = X + 1
    Select Case Mid(Exp, X, 1)
    Case "[", "]", "(", ")", "*", "/", "+", "-", "^", "."
        GoTo Ok
    Case "|"
        If Mid(Exp, X, 2) = "||" Then
            Err.Raise Number:=vbObjectError + 555, Source:="mdlParse", Description:="Specified Text Sequence Not Allowed"
            Exit Sub
        End If
    Case Else
        Select Case IsNumeric(Mid(Exp, X, 1))
        Case False
            Select Case X
            Case 1
                Temp = Mid(Exp, X, 3)
                If (Temp <> "tan") And (Temp <> "cos") And (Temp <> "sin") And (Temp <> "atn") Then
                    Err.Raise Number:=vbObjectError + 555, Source:="mdlParse", Description:="Specified Text Sequence Not Allowed"
                    Exit Sub
                End If
            Case 2
                Temp = Mid(Exp, X - 1, 3)
                If (Temp <> "tan") And (Temp <> "cos") And (Temp <> "sin") And (Temp <> "atn") Then
                    Err.Raise Number:=vbObjectError + 555, Source:="mdlParse", Description:="Specified Text Sequence Not Allowed"
                    Exit Sub
                End If
            Case Is > 2
                Temp = Mid(Exp, X - 2, 6)
                If (InStr(1, Temp, "cos[") = 0) And (InStr(1, Temp, "sin[") = 0) And (InStr(1, Temp, "tan[") = 0) And (InStr(1, Temp, "atn[") = 0) Then
                    Err.Raise Number:=vbObjectError + 555, Source:="mdlParse", Description:="Specified Text Sequence Not Allowed"
                    Exit Sub
                End If
            End Select
        Case True
            Temp = Mid(Exp, X, 2)
            If (InStr(1, Temp, "[") > 0) Or (InStr(1, Temp, "(") > 0) Or (InStr(1, Temp, "s") > 0) Or (InStr(1, Temp, "c") > 0) Or (InStr(1, Temp, "t") > 0) Or (InStr(1, Temp, "a") > 0) Then
                Err.Raise Number:=vbObjectError + 555, Source:="mdlParse", Description:="Specified Text Sequence Not Allowed"
                Exit Sub
            End If
        End Select
Ok:
    End Select
Loop Until X = Len(Exp)
End Sub

Public Function GetSectionName(mSectionID) As String
Dim rs As ADODB.Recordset
Dim tempStr As String
Set rs = myConnection.Execute("select * from tbLabSection where sectionid = '" & mSectionID & "'")
    If rs.RecordCount > 0 Then
        tempStr = rs.Fields("sectionname").Value
    Else
        tempStr = ""
    End If
    GetSectionName = tempStr
End Function

Public Function GetUserRights(mUserID As String) As String
Dim rstTemp As ADODB.Recordset
    Set rstTemp = myConnection.Execute("sp_GetUserDetails '" & mUserID & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        GetUserRights = rstTemp.Fields("USERRIGHTS").Value & ""
    Else
        GetUserRights = ""
    End If
Set rstTemp = Nothing
End Function


Public Sub SetColorMode(ByVal sPrinterName As String, iColorMode As Long)
   SetPrinterProperty sPrinterName, DM_COLOR, iColorMode
End Sub

Public Function GetColorMode(ByVal sPrinterName As String) As Long
  GetColorMode = GetPrinterProperty(sPrinterName, DM_COLOR)
End Function

Public Sub SetDuplex(ByVal sPrinterName As String, iDuplex As Long)
   SetPrinterProperty sPrinterName, DM_DUPLEX, iDuplex
End Sub

Public Function GetDuplex(ByVal sPrinterName As String) As Long
   GetDuplex = GetPrinterProperty(sPrinterName, DM_DUPLEX)
End Function

Public Sub SetPrintQuality(ByVal sPrinterName As String, iQuality As Long)
   SetPrinterProperty sPrinterName, DM_PRINTQUALITY, iQuality
End Sub

Public Function GetPrintQuality(ByVal sPrinterName As String) As Long
   GetPrintQuality = GetPrinterProperty(sPrinterName, DM_PRINTQUALITY)
End Function

Public Function SetPrinterProperty(ByVal sPrinterName As String, ByVal iPropertyType As Long, _
      ByVal iPropertyValue As Long) As Boolean

   'Code adapted from Microsoft KB article Q230743

    Dim hPrinter As Long          'handle for the current printer
    Dim pd As PRINTER_DEFAULTS
    Dim pinfo As PRINTER_INFO_2
    Dim dm As DevMode

    Dim yDevModeData() As Byte        'Byte array to hold contents
                                      'of DEVMODE structure
    Dim yPInfoMemory() As Byte        'Byte array to hold contents
                                      'of PRINTER_INFO_2 structure
    Dim iBytesNeeded As Long
    Dim iRet As Long
    Dim iJunk As Long
    Dim iCount As Long
      
    On Error GoTo cleanup

    pd.DesiredAccess = PRINTER_NORMAL_ACCESS
    iRet = OpenPrinter(sPrinterName, hPrinter, pd)
    If (iRet = 0) Or (hPrinter = 0) Then
       'Can't access current printer. Bail out doing nothing
       Exit Function
    End If

    'Get the size of the DEVMODE structure to be loaded
    iRet = DocumentProperties(0, hPrinter, sPrinterName, 0, 0, 0)
    If (iRet < 0) Then
       'Can't access printer properties.
       GoTo cleanup
    End If

    'Make sure the byte array is large enough
    'Some printer drivers lie about the size of the DEVMODE structure they
    'return, so an extra 100 bytes is provided just in case!
    ReDim yDevModeData(0 To iRet + 100) As Byte
      
    'Load the byte array
    iRet = DocumentProperties(0, hPrinter, sPrinterName, _
                VarPtr(yDevModeData(0)), 0, DM_OUT_BUFFER)
    If (iRet < 0) Then
       GoTo cleanup
    End If

    'Copy the byte array into a structure so it can be manipulated
    Call CopyMemory(dm, yDevModeData(0), Len(dm))

    If dm.dmFields And iPropertyType = 0 Then
       'Wanted property not available. Bail out.
       GoTo cleanup
    End If

    'Set the property to the appropriate value
    Select Case iPropertyType
    Case DM_ORIENTATION
       dm.dmOrientation = iPropertyValue
    Case DM_PAPERSIZE
       dm.dmPaperSize = iPropertyValue
    Case DM_PAPERLENGTH
       dm.dmPaperLength = iPropertyValue
    Case DM_PAPERWIDTH
       dm.dmPaperWidth = iPropertyValue
    Case DM_DEFAULTSOURCE
       dm.dmDefaultSource = iPropertyValue
    Case DM_PRINTQUALITY
       dm.dmPrintQuality = iPropertyValue
    Case DM_COLOR
       dm.dmColor = iPropertyValue
    Case DM_DUPLEX
       dm.dmDuplex = iPropertyValue
    End Select
      
    'Load the structure back into the byte array
    Call CopyMemory(yDevModeData(0), dm, Len(dm))

    'Tell the printer about the new property
    iRet = DocumentProperties(0, hPrinter, sPrinterName, _
          VarPtr(yDevModeData(0)), VarPtr(yDevModeData(0)), _
          DM_IN_BUFFER Or DM_OUT_BUFFER)

    If (iRet < 0) Then
       GoTo cleanup
    End If

    'The code above *ought* to be sufficient to set the property
    'correctly. Unfortunately some brands of Postscript printer don't
    'seem to respond correctly. The following code is used to make
    'sure they also respond correctly.
    Call GetPrinter(hPrinter, 2, 0, 0, iBytesNeeded)
    If (iBytesNeeded = 0) Then
       'Couldn't access shared printer settings
       GoTo cleanup
    End If
      
    'Set byte array large enough for PRINTER_INFO_2 structure
    ReDim yPInfoMemory(0 To iBytesNeeded + 100) As Byte

    'Load the PRINTER_INFO_2 structure into byte array
    iRet = GetPrinter(hPrinter, 2, yPInfoMemory(0), iBytesNeeded, iJunk)
    If (iRet = 0) Then
       'Couldn't access shared printer settings
       GoTo cleanup
    End If

    'Copy byte array into the structured type
    Call CopyMemory(pinfo, yPInfoMemory(0), Len(pinfo))

    'Load the DEVMODE structure with byte array containing
    'the new property value
    pinfo.pDevmode = VarPtr(yDevModeData(0))
      
    'Set security descriptor to null
    pinfo.pSecurityDescriptor = 0
     
    'Copy the PRINTER_INFO_2 structure back into byte array
    Call CopyMemory(yPInfoMemory(0), pinfo, Len(pinfo))

    'Send the new details to the printer
    iRet = SetPrinter(hPrinter, 2, yPInfoMemory(0), 0)

    'Indicate whether it all worked or not!
    SetPrinterProperty = CBool(iRet)

cleanup:
   'Release the printer handle
   If (hPrinter <> 0) Then Call ClosePrinter(hPrinter)
      
   'Flush the message queue. If you don't do this,
   'you can get page fault errors when you try to
   'print a document immediately after setting a printer property.
   For iCount = 1 To 20
      DoEvents
   Next iCount
   End Function

Public Function GetPrinterProperty(ByVal sPrinterName As String, ByVal iPropertyType As Long) As Long

  'Code adapted from Microsoft KB article Q230743

  Dim hPrinter As Long
  Dim pd As PRINTER_DEFAULTS
  Dim dm As DevMode

  Dim yDevModeData() As Byte
  Dim iRet As Long
      
  On Error GoTo cleanup
      
  pd.DesiredAccess = PRINTER_NORMAL_ACCESS
      
  'Get the printer handle
  iRet = OpenPrinter(sPrinterName, hPrinter, pd)
  If (iRet = 0) Or (hPrinter = 0) Then
     'Couldn't access the printer
      Exit Function
  End If

  'Find out how many bytes needed for the printer properties
  iRet = DocumentProperties(0, hPrinter, sPrinterName, 0, 0, 0)
  If (iRet < 0) Then
     'Couldn't access printer properties
      GoTo cleanup
  End If

  'Make sure the byte array is large enough, including the
  '100 bytes extra in case the printer driver is lying.
  ReDim yDevModeData(0 To iRet + 100) As Byte
      
  'Load the printer properties into the byte array
  iRet = DocumentProperties(0, hPrinter, sPrinterName, _
              VarPtr(yDevModeData(0)), 0, DM_OUT_BUFFER)
  If (iRet < 0) Then
     'Couldn't access printer properties
     GoTo cleanup
  End If



  'Copy the byte array to the DEVMODE structure
  Call CopyMemory(dm, yDevModeData(0), Len(dm))

  If Not dm.dmFields And iPropertyType = 0 Then
     'Requested property not available on this printer.
     GoTo cleanup
  End If

  'Get the value of the requested property
  Select Case iPropertyType
  Case DM_ORIENTATION
     GetPrinterProperty = dm.dmOrientation
  Case DM_PAPERSIZE
     GetPrinterProperty = dm.dmPaperSize
  Case DM_PAPERLENGTH
     GetPrinterProperty = dm.dmPaperLength
  Case DM_PAPERWIDTH
     GetPrinterProperty = dm.dmPaperWidth
  Case DM_DEFAULTSOURCE
     GetPrinterProperty = dm.dmDefaultSource
  Case DM_PRINTQUALITY
     GetPrinterProperty = dm.dmPrintQuality
  Case DM_COLOR
     GetPrinterProperty = dm.dmColor
  Case DM_DUPLEX
     GetPrinterProperty = dm.dmDuplex
  End Select
      
cleanup:
   'Release the printer handle
   If (hPrinter <> 0) Then Call ClosePrinter(hPrinter)

End Function


Public Function getWSLocation(mWSID As String) As String
Dim rstTemp As ADODB.Recordset
Set rstTemp = myConnection.Execute("select distinct WSLOCATION from tbWorkStations where WSID = '" & mWSID & "'")
If rstTemp.RecordCount > 0 Then
    getWSLocation = rstTemp.Fields("WSLOCATION").Value & ""
Else
    getWSLocation = ""
End If
End Function

Public Sub SaveSignature(SaveTemp As Boolean)
Dim rstTemp As ADODB.Recordset
Dim tempStream As New ADODB.Stream
Dim tempFile As String
If Not Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP", vbDirectory) = "LMSTEMP" Then
    MkDir IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP"
End If
If SaveTemp Then
    Set rstTemp = myConnection.Execute("Select UserID, Signature  from tblabusers where Signature is not NULL")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If Len(rstTemp.Fields("Signature").Value) > 0 Then
                If tempStream.State = adStateOpen Then tempStream.Close
                With tempStream
                    .Type = adTypeBinary
                    .Open
                    .Write rstTemp.Fields("Signature").Value
                    .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & rstTemp.Fields("UserID").Value & "" & ".gif", adSaveCreateOverWrite
                End With
            End If
            rstTemp.MoveNext
        Loop
    End If
    Set rstTemp = myConnection.Execute("Select Pathologist, Signature  from tblabpathologists where Signature is not NULL")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        Do While Not rstTemp.EOF
            If Len(rstTemp.Fields("Signature").Value) > 0 Then
                If tempStream.State = adStateOpen Then tempStream.Close
                With tempStream
                    .Type = adTypeBinary
                    .Open
                    .Write rstTemp.Fields("Signature").Value
                    .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & rstTemp.Fields("Pathologist").Value & "" & ".gif", adSaveCreateOverWrite
                End With
            End If
            rstTemp.MoveNext
        Loop
    End If

Else
    Do While Len(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\*.gif")) > 0
        Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\*.gif")
    Loop
End If
End Sub

Public Function SaveSignatureID(Optional mUserID As String = "", Optional IsUser As Boolean = True) As Boolean
Dim rstTemp As ADODB.Recordset
Dim tempStream As New ADODB.Stream
Dim tempFile As String
SaveSignatureID = False
If Not Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP", vbDirectory) = "LMSTEMP" Then
    MkDir IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP"
End If
If Len(Trim(mUserID)) > 0 Then
    If IsUser Then
        Set rstTemp = myConnection.Execute("Select UserID, Signature  from tblabusers where UserID = '" & mUserID & "' and Signature is not NULL")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            If tempStream.State = adStateOpen Then tempStream.Close
            With tempStream
                .Type = adTypeBinary
                .Open
                .Write rstTemp.Fields("Signature").Value
                .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & rstTemp.Fields("UserID").Value & "" & ".gif", adSaveCreateOverWrite
                SaveSignatureID = True
            End With
        End If
    Else
        Set rstTemp = myConnection.Execute("Select Pathologist, Signature  from tblabpathologists where Pathologist = '" & mUserID & "' and Signature is not NULL")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            If tempStream.State = adStateOpen Then tempStream.Close
            With tempStream
                .Type = adTypeBinary
                .Open
                .Write rstTemp.Fields("Signature").Value
                .SaveToFile IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & rstTemp.Fields("Pathologist").Value & "" & ".gif", adSaveCreateOverWrite
                SaveSignatureID = True
            End With
        End If
    End If
Else
    Do While Len(Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\*.gif")) > 0
        Kill IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\" & Dir(IIf(Environ$("tmp") <> "", Environ$("tmp"), Environ$("temp")) & "\LMSTEMP\*.gif")
    Loop
End If
End Function

Public Function SetElapseTime(tHour As String, tMin As String, tSec As String) As String
Dim mHour As String, mMinute As String, mSecond As String
On Error Resume Next
If Val(tHour) = 0 Then
    mHour = "00"
Else
    mHour = tHour
End If

If Val(tMin) = 0 Then
    mMinute = "00"
Else
    If Val(tMin) >= 60 Then
        mMinute = Trim(CStr(Val(tMin) - (Val(tHour) * 60)))
    Else
        If Val(mHour) > 0 Then mHour = mHour - 1
        If Val(tHour) <= 0 Then mHour = "00"
        mMinute = tMin
    End If
End If

If Val(tSec) = 0 Then
        mSecond = "00"
Else
    If Val(tSec) >= 60 Then
        mSecond = Trim(CStr(Val(tSec) - (Val(tMin) * 60)))
    Else
        If Val(mMinute) > 0 Then mMinute = mMinute - 1
        mSecond = tSec
    End If
End If
mSecond = Replace(mSecond, "-", "")
mSecond = Left(mSecond, 2)
mMinute = Replace(mMinute, "-", "")
mMinute = Left(mMinute, 2)
SetElapseTime = mHour & ":" & String(2 - Len(mMinute), "0") & mMinute & ":" & String(2 - Len(mSecond), "0") & mSecond
End Function

Public Sub ShowSpecimenTrack(msg As String)
    With frmSpecimenTracking
        .Lists = msg
        .Show 1
    End With
End Sub

Public Function AlignButtonText(ByRef oCmdBtn As CommandButton, ByVal lStyle As Long)
'<10/21/2004 ROBDOG888 VB/OUTLOOK GURU>
'Note: Align text to make room for the image. Depends on type of alignment passed
    Dim lRet As Long
    If lStyle = BS_RIGHT Then
        lRet = GetWindowLong(oCmdBtn.hWnd, GWL_STYLE) And Not lStyle
        oCmdBtn.Caption = oCmdBtn.Caption & Chr(32)
    ElseIf lStyle = BS_LEFT Then
        lRet = GetWindowLong(oCmdBtn.hWnd, GWL_STYLE) And Not lStyle
        oCmdBtn.Caption = Chr(32) & oCmdBtn.Caption
    ElseIf lStyle = BS_CENTER Then
        lRet = GetWindowLong(oCmdBtn.hWnd, GWL_STYLE) And Not BS_RIGHT Or BS_LEFT
    End If
    lRet = SetWindowLong(oCmdBtn.hWnd, GWL_STYLE, lRet Or lStyle)
    oCmdBtn.Refresh
End Function

Public Function MakeGraphicalOutOfStandardButton(ByRef oCmdBtn As CommandButton, ByRef oPic As PictureBox, ByVal lStyle As Long)
'<10/21/2004 ROBDOG888 VB/OUTLOOK GURU>
'Note: If running XP+ then dont need to adjust pic left and down when the button is clicked
'      In the Button_Click, Button_MouseDown, and the Button_MouseUp events place a refresh method for the pic
    SetParent oPic.hWnd, oCmdBtn.hWnd
    If lStyle = BS_RIGHT Then
        '95 IS THE BUFFER SPACING WHEN RIGHT ALIGNED
        'oPic.Move (oCmdBtn.Width - oPic.Width) - 95, (oCmdBtn.Height / 2) - (oPic.Height / 2)
        oPic.Move (oCmdBtn.Width - oPic.Width) - 50, (oCmdBtn.height / 2) - (oPic.height / 2)
    ElseIf lStyle = BS_LEFT Then
        '95 IS THE BUFFER SPACING WHEN LEFT ALIGNED
        oPic.Move 50, (oCmdBtn.height / 2) - (oPic.height / 2)
    ElseIf lStyle = BS_CENTER Then
        oPic.Move (oCmdBtn.Width / 2) - (oPic.Width / 2), (oCmdBtn.height / 2) - (oPic.height / 2)
    End If
    oPic.Refresh
End Function

Public Function CFSettings(mTrans As String, mExamID As String, Optional mValue As String = "") As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
Select Case mTrans
    Case "GET"
        Set rstTemp = myConnection.Execute("Select CFSettings from tbLabCFSettings where CFExamID = '" & mExamID & "'")
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            tempStr = rstTemp.Fields("CFSettings").Value & ""
        Else
            tempStr = ""
        End If
        Set rstTemp = Nothing
    Case "SET"
        Set rstTemp = myConnection.Execute("Select * from tbLabCFSettings where CFExamID = '" & mExamID & "'")
        If rstTemp.RecordCount > 0 Then
            myConnection.Execute "Update tbLabCFSettings set CFSettings = '" & mValue & "' where CFExamID = '" & mExamID & "'"
            tempStr = "UPDATED"
        Else
            myConnection.Execute "Insert Into tbLabCFSettings(CFExamID, CFSettings) value('" & mExamID & "', '" & mValue & "')"
            tempStr = "NEW"
        End If
        Set rstTemp = Nothing
End Select
CFSettings = tempStr
End Function

'Private Sub GetReportExportDLL(mReport As CRAXDRT.Report)
'Dim ctr As Integer
'Dim tempStr As String
'On Error GoTo errFound
'tempStr = ""
'For ctr = 0 To 50
'    If Len(Trim(tempStr)) = 0 Then
'        tempStr = mReport.ExportOptions.FormatDllName
'    Else
'        tempStr = tempStr & vbCrLf & mReport.ExportOptions.FormatDllName
'    End If
'Next ctr
'MsgBox tempStr
'errFound:
'End Sub

' Returns the named report section, or Nothing if it does not exist
' (avoids run-time error 9 when the saved section name is not in the .rpt).
Private Function SafeSection(rpt As CRAXDRT.Report, ByVal secName As String) As CRAXDRT.Section
    If Len(Trim$(secName)) = 0 Then Exit Function
    On Error Resume Next
    Set SafeSection = rpt.Sections(secName)
    On Error GoTo 0
End Function

' Returns the name of the section at the given index, or "" if out of range.
Private Function SectionNameByIndex(rpt As CRAXDRT.Report, ByVal idx As Integer) As String
    On Error Resume Next
    SectionNameByIndex = rpt.Sections(idx).name
    On Error GoTo 0
End Function

' Signature positions are kept two ways in tbLabReports: by index (RSS/RSO/RSF idx, report
' detail fields 9-14) and by name (ReportSig*, fields 3-8). Crystal 8 and Crystal 10 name the
' same sections and objects differently (Section8/Field24 vs PageFooterSection1/MedTech1), but
' the indexes match in both, so the index is used when present and the name is only a fallback
' for rows saved before indexes were kept.
Public Function SigDetail(arr() As String, ByVal pos As Integer) As String
    If pos <= UBound(arr) Then SigDetail = Trim$(arr(pos))
End Function

Public Function SigSectionIndex(rpt As CRAXDRT.Report, ByVal idxText As String, ByVal secName As String) As Integer
    Dim ctr As Integer
    On Error GoTo done
    If Val(idxText) > 0 And Val(idxText) <= rpt.Sections.Count Then
        SigSectionIndex = CInt(Val(idxText))
    ElseIf Len(secName) > 0 Then
        For ctr = 1 To rpt.Sections.Count
            If rpt.Sections(ctr).name = secName Then
                SigSectionIndex = ctr
                Exit For
            End If
        Next ctr
    End If
done:
End Function

Public Function SigObjectIndex(rpt As CRAXDRT.Report, ByVal secIdx As Integer, ByVal idxText As String, ByVal objName As String) As Integer
    Dim ctr As Integer
    If secIdx = 0 Then Exit Function
    On Error GoTo done
    With rpt.Sections(secIdx).ReportObjects
        If Val(idxText) > 0 And Val(idxText) <= .Count Then
            SigObjectIndex = CInt(Val(idxText))
        ElseIf Len(objName) > 0 Then
            For ctr = 1 To .Count
                If .Item(ctr).name = objName Then
                    SigObjectIndex = ctr
                    Exit For
                End If
            Next ctr
        End If
    End With
done:
End Function

Public Function SigSectionName(rpt As CRAXDRT.Report, arr() As String, ByVal idxPos As Integer, ByVal namePos As Integer) As String
    Dim secIdx As Integer
    secIdx = SigSectionIndex(rpt, SigDetail(arr, idxPos), SigDetail(arr, namePos))
    If secIdx > 0 Then SigSectionName = SectionNameByIndex(rpt, secIdx)
End Function

'Crystal 10 fails with 80047D51 when given the legacy "NeXX:" port that VB's Printer.Port returns.
'Return the printer's real port (PRINTER_INFO_2.pPortName); fall back to the given port on any failure.
Public Function RealPrinterPort(ByVal sPrinterName As String, ByVal sFallback As String) As String
    Dim hPrinter As Long
    Dim pd As PRINTER_DEFAULTS
    Dim pinfo As PRINTER_INFO_2
    Dim yPInfoMemory() As Byte
    Dim iBytesNeeded As Long
    Dim iJunk As Long
    Dim sPort As String

    RealPrinterPort = sFallback
    On Error GoTo cleanup
    pd.DesiredAccess = PRINTER_ACCESS_USE
    If OpenPrinter(sPrinterName, hPrinter, pd) = 0 Or hPrinter = 0 Then Exit Function
    Call GetPrinter(hPrinter, 2, 0, 0, iBytesNeeded)
    If iBytesNeeded = 0 Then GoTo cleanup
    ReDim yPInfoMemory(0 To iBytesNeeded + 100) As Byte
    If GetPrinter(hPrinter, 2, yPInfoMemory(0), iBytesNeeded, iJunk) = 0 Then GoTo cleanup
    Call CopyMemory(pinfo, yPInfoMemory(0), Len(pinfo))
    If pinfo.pPortName <> 0 Then
        sPort = String$(512, vbNullChar)
        Call PtrToStr(sPort, pinfo.pPortName)
        sPort = Left$(sPort, InStr(sPort, vbNullChar) - 1)
        'A printer can list several ports ("A,B"); Crystal wants one
        If InStr(sPort, ",") > 0 Then sPort = Left$(sPort, InStr(sPort, ",") - 1)
        If Len(Trim$(sPort)) > 0 Then RealPrinterPort = Trim$(sPort)
    End If
cleanup:
    If hPrinter <> 0 Then Call ClosePrinter(hPrinter)
End Function
