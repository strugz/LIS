Attribute VB_Name = "modFunction"
Option Explicit
Public myConnection As New ADODB.Connection
Public DBServerType As String
Public DBUserName As String
Public DBPassword As String
Public DBDatabase As String
Public DBSchema As String
Public DBServer As String
Public DBSSPI As String

Public ReportResult() As New CRAXDRT.Report
Public ReportCurrentIndex As Integer
Public ReportSection1() As CRAXDRT.Section
Public ReportSection2() As CRAXDRT.Section

Public Report As New CRAXDRT.Report

Public tempForms As New clsFunction
Public ReportSectionSignature1() As Integer
Public ReportSectionObjIndex1() As Integer
Public ReportSectionSignature2() As Integer
Public ReportSectionObjIndex2() As Integer
' Resolved signature section index per report (0 = no signature section).
Public ReportSectionIdx1() As Integer
Public ReportSectionIdx2() As Integer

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
      Alias "DocumentPropertiesA" (ByVal hwnd As Long, _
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

Public HasDBset  As Boolean

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Integer, ByVal wParam As Integer, lParam As Any) As Long
Public Const WM_SETTEXT = &HC

Public fsoFiles As Object
Public HwndSource As Long
Public ConnectedToDirector As Boolean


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
   Dim ctr3 As Integer
   Dim mReportSection As String
   Dim tempStr As String
   Dim tempIDX As Long
   On Error GoTo errFound
   If strReportFileName = "COMMAND" Then
        OpenReportResult = "COMMAND"
        Exit Function
   End If
    DefaultPaper = 1
    If DetectDSN(ODBC_USER_DNS, "Laboratory") Then
        ModifyDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI)
    Else
        CreateDSN ODBC_USER_DNS, MICROSOFT_SQL_SERVER, "Laboratory", "Microsoft SQL SERVER", DBDatabase, DBServer, Val(DBSSPI)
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
       ReportResult(ctr).SelectPrinter Printer.DriverName, Printer.DeviceName, Printer.Port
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
    ' Signature mapping: use the saved indexes (RSS/RSO/RSF idx) first - they are the same
    ' in Crystal 8.0, 8.5 and 10. Fall back to the saved names for older reports.
    If ctr = 0 Then
        ReDim ReportSectionIdx1(UBound(arrTemp1)) As Integer
        ReDim ReportSectionObjIndex1(UBound(arrTemp1)) As Integer
        ReDim ReportSectionSignature1(UBound(arrTemp1)) As Integer
        ReDim ReportSectionIdx2(UBound(arrTemp1)) As Integer
        ReDim ReportSectionObjIndex2(UBound(arrTemp1)) As Integer
        ReDim ReportSectionSignature2(UBound(arrTemp1)) As Integer
    End If
    ResolveSignature ReportResult(ctr), arrTemp2, 1, ReportSectionIdx1(ctr), ReportSectionObjIndex1(ctr), ReportSectionSignature1(ctr)
    ResolveSignature ReportResult(ctr), arrTemp2, 2, ReportSectionIdx2(ctr), ReportSectionObjIndex2(ctr), ReportSectionSignature2(ctr)
    If Val(GetSetting(App.CompanyName, App.Title, "VerifyDB", "0")) Then
        ReportResult(ctr).Database.Verify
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
        DisplayLog "Result format not found. Please setup a Result format first."
        OpenReportResult = "Error"
    ElseIf Err.Number = -2147206461 Then
        DisplayLog "Report File Not Found." & vbCrLf & vbCrLf & strReportFileName
        OpenReportResult = "Error"
    ElseIf Err.Number <> 0 Then
        DisplayLog Err.Number & ": " & Err.Description & vbCrLf & "MODULE: MODFUNCTIONS(OpenReportResult)"
        OpenReportResult = "Error"
    Else
        If OpenReportResult <> "No Record" Then OpenReportResult = "" Else OpenReportResult = "Done"
    End If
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

Public Function ExportReport(mRefNum As String, Optional myReturn As String = "PDF", _
            Optional mUserID As String = "", Optional mReportDetails As String = "", Optional mProcType As String = "L", Optional myIndex As String = "") As String
Dim strFormat As Integer
Dim FileExt As String
Dim ctr As Integer
Dim arrTemp() As String
Dim arrCtr As Integer
Dim arrTemp1() As String
Dim arrTemp2() As String
Dim rptSectionID As String
Dim rptSectionID2 As String
Dim Printcount As Integer
Dim ctrSection As Integer
Dim mRFolder1 As String
Dim mRFolder2 As String
Dim mSFolder1 As String
Dim mSFolder2 As String
Dim mExportFilename As String
Dim rstRequestDetails As ADODB.Recordset
Dim rstFileTable As ADODB.Recordset
Dim tempFilename As String
Dim CanExportToHIS As Boolean
Dim arrExportLocation() As String
Dim mReportDesc As String
mRFolder1 = ""
mRFolder2 = ""
mSFolder1 = ""
mSFolder2 = ""
mReportDesc = ""
CanExportToHIS = True
Set rstRequestDetails = myConnection.Execute("sp_ResultExportData '" & mRefNum & "'")
If rstRequestDetails.RecordCount > 0 Then
    rstRequestDetails.MoveFirst
    If Val(GetSetting(App.CompanyName, App.Title, "EnableExportCondition", "0")) = 1 And Len(Trim(GetSetting(App.CompanyName, App.Title, "PrimaryField", ""))) > 0 Then
        If Len(Trim(rstRequestDetails.Fields(Trim(GetSetting(App.CompanyName, App.Title, "PrimaryField", ""))).Value & "")) = 0 Then
            CanExportToHIS = False
        End If
    End If
    If Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportFileName", ""))) > 0 Then
        mExportFilename = Trim(GetSetting(App.CompanyName, App.Title, "ExportFileName", ""))
        For ctr = 1 To rstRequestDetails.Fields.Count - 1
            If InStr(1, Format(rstRequestDetails.Fields(ctr).name, ">"), "DATE") > 0 Then
                mExportFilename = Replace(mExportFilename, "<" & rstRequestDetails.Fields(ctr).name & "#YEAR>", Year(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1)))
                mExportFilename = Replace(mExportFilename, "<" & rstRequestDetails.Fields(ctr).name & "#MONTH>", Month(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1)))
                mExportFilename = Replace(mExportFilename, "<" & rstRequestDetails.Fields(ctr).name & "#DAY>", Day(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1)))
                mExportFilename = Replace(mExportFilename, "<" & rstRequestDetails.Fields(ctr).name & ">", rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "")
            Else
                mExportFilename = Replace(mExportFilename, "<" & rstRequestDetails.Fields(ctr).name & ">", rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "")
            End If
        Next ctr
        mExportFilename = RemoveReserveChar(mExportFilename)
    End If
    If Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder1", "0")) = 1 And Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportFolder1", ""))) > 0 Then
        mRFolder1 = Trim(GetSetting(App.CompanyName, App.Title, "ExportFolder1", ""))
    End If
    If Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder2", "0")) = 1 And Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportFolder2", ""))) > 0 Then
        mRFolder2 = Trim(GetSetting(App.CompanyName, App.Title, "ExportFolder2", ""))
    End If
    
    If Val(GetSetting(App.CompanyName, App.Title, "ExportSubFolder1", "0")) = 1 And Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportSubFolder11", ""))) > 0 Then
        mSFolder1 = "<" & GetSetting(App.CompanyName, App.Title, "ExportSubFolder11", "") & ">\"
        If Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportSubFolder12", ""))) > 0 Then
            mSFolder1 = mSFolder1 & "<" & GetSetting(App.CompanyName, App.Title, "ExportSubFolder12", "") & ">\"
            If Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportSubFolder13", ""))) > 0 Then
                mSFolder1 = mSFolder1 & "<" & GetSetting(App.CompanyName, App.Title, "ExportSubFolder13", "") & ">\"
            End If
        End If
    End If
    If Len(Trim(mSFolder1)) > 0 Then
        For ctr = 1 To rstRequestDetails.Fields.Count - 1
            If InStr(1, Format(rstRequestDetails.Fields(ctr).name, ">"), "DATE") > 0 Then
                mSFolder1 = Replace(mSFolder1, "<" & rstRequestDetails.Fields(ctr).name & "#YEAR>", RemoveReserveChar(Year(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1))) & "")
                mSFolder1 = Replace(mSFolder1, "<" & rstRequestDetails.Fields(ctr).name & "#MONTH>", RemoveReserveChar(Month(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1))) & "")
                mSFolder1 = Replace(mSFolder1, "<" & rstRequestDetails.Fields(ctr).name & "#DAY>", RemoveReserveChar(Day(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1))) & "")
                mSFolder1 = Replace(mSFolder1, "<" & rstRequestDetails.Fields(ctr).name & ">", RemoveReserveChar(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "") & "")
            Else
                mSFolder1 = Replace(mSFolder1, "<" & rstRequestDetails.Fields(ctr).name & ">", RemoveReserveChar(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "") & "")
            End If
        Next ctr
        mRFolder1 = mRFolder1 & mSFolder1
        MkDirs mRFolder1
    End If
    
    If Val(GetSetting(App.CompanyName, App.Title, "ExportSubFolder2", "0")) = 1 And Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportSubFolder21", ""))) > 0 Then
        mSFolder2 = "<" & GetSetting(App.CompanyName, App.Title, "ExportSubFolder21", "") & ">\"
        If Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportSubFolder22", ""))) > 0 Then
            mSFolder2 = mSFolder2 & "<" & GetSetting(App.CompanyName, App.Title, "ExportSubFolder22", "") & ">\"
            If Len(Trim(GetSetting(App.CompanyName, App.Title, "ExportSubFolder23", ""))) > 0 Then
                mSFolder2 = mSFolder2 & "<" & GetSetting(App.CompanyName, App.Title, "ExportSubFolder23", "") & ">\"
            End If
        End If
    End If
    If Len(Trim(mSFolder2)) > 0 Then
        For ctr = 1 To rstRequestDetails.Fields.Count - 1
            If InStr(1, Format(rstRequestDetails.Fields(ctr).name, ">"), "DATE") > 0 Then
                mSFolder2 = Replace(mSFolder2, "<" & rstRequestDetails.Fields(ctr).name & "#YEAR>", RemoveReserveChar(Year(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1))) & "")
                mSFolder2 = Replace(mSFolder2, "<" & rstRequestDetails.Fields(ctr).name & "#MONTH>", RemoveReserveChar(Month(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1))) & "")
                mSFolder2 = Replace(mSFolder2, "<" & rstRequestDetails.Fields(ctr).name & "#DAY>", RemoveReserveChar(Day(formatDT(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "", 1))) & "")
                mSFolder2 = Replace(mSFolder2, "<" & rstRequestDetails.Fields(ctr).name & ">", RemoveReserveChar(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "") & "")
            Else
                mSFolder2 = Replace(mSFolder2, "<" & rstRequestDetails.Fields(ctr).name & ">", RemoveReserveChar(rstRequestDetails.Fields(rstRequestDetails.Fields(ctr).name).Value & "") & "")
            End If
        Next ctr
        mRFolder2 = mRFolder2 & mSFolder2
        MkDirs mRFolder2
    End If

    If UBound(ReportResult) >= 0 Then
        For ctr = 0 To UBound(ReportResult)
            If InStr(1, mReportDetails, vbCr) > 0 Then
                arrTemp1 = Split(mReportDetails, vbCr)
                If InStr(1, arrTemp1(ctr), "^") > 0 Then
                    arrTemp2 = Split(arrTemp1(ctr), "^")
                    If UBound(arrTemp2) >= 7 Then
                        rptSectionID = arrTemp2(3)
                        rptSectionID2 = arrTemp2(4)
                    End If
                End If
            Else
                If InStr(1, mReportDetails, "^") > 0 Then
                    arrTemp1 = Split(mReportDetails, "^")
                    arrTemp2 = Split(mReportDetails, "^")
                    If UBound(arrTemp1) >= 7 Then
                        rptSectionID = arrTemp1(3)
                        rptSectionID2 = arrTemp1(4)
                    End If
                End If
            End If
            Set tempForms.cReportSection = Nothing
            Set tempForms.cReportSection2 = Nothing
            ' Hook the signature sections resolved in OpenReportResult (index first, then name).
            ctrSection = SigSectionIdx(ReportSectionIdx1, ctr)
            If ctrSection > 0 Then Set tempForms.cReportSection = ReportResult(ctr).Sections(ReportResult(ctr).Sections(ctrSection).name)
            ctrSection = SigSectionIdx(ReportSectionIdx2, ctr)
            If ctrSection > 0 Then Set tempForms.cReportSection2 = ReportResult(ctr).Sections(ReportResult(ctr).Sections(ctrSection).name)
            If Val(GetSetting(App.CompanyName, App.Title, "VerifyDB", "0")) Then
                ReportResult(ctr).Database.Verify
            End If
            ReportResult(ctr).DisplayProgressDialog = False
            ReportCurrentIndex = ctr
            strFormat = 31
            FileExt = ".pdf"
             
            ReportResult(ctr).ExportOptions.DestinationType = crEDTDiskFile
            ReportResult(ctr).ExportOptions.FormatType = strFormat
            ReportResult(ctr).ExportOptions.ApplicationFileName = "Result Format"
            
            If Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder1", "0")) = 1 And mProcType = "L" And Len(Trim(mExportFilename)) Then
                ReportResult(ctr).ExportOptions.DiskFileName = mRFolder1 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                ReportResult(ctr).ExportOptions.PDFExportAllPages = True
                ReportResult(ctr).Export False
                Set rstFileTable = myConnection.Execute("Select ExportLocation from ftbResultExport where SampleID = '" & mRefNum & "'")
                If rstFileTable.RecordCount > 0 Then
                    If Len(Trim(rstFileTable.Fields("ExportLocation").Value & "")) > 0 And Len(Trim(tempFilename)) > 0 Then
                        tempFilename = Trim(rstFileTable.Fields("ExportLocation").Value & "") & "|" & mRFolder1 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                    Else
                        tempFilename = mRFolder1 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                    End If
                    If Len(Trim(mReportDesc)) = 0 Then
                        mReportDesc = arrTemp2(0)
                    Else
                        mReportDesc = mReportDesc & "|" & arrTemp2(0)
                    End If
                    myConnection.Execute "Update ftbResultExport set EXPORTDATE = convert(varchar, getdate(), 101) + ' ' + convert(varchar, getdate(), 24) , EXPORTLOCATION = '" & Replace(tempFilename, "'", "''") & "'," & _
                    " EXPORTCOMMAND = '0', EXPORTREPORTNAME = '" & mReportDesc & "'  where SAMPLEID = '" & mRefNum & "'"
'                    SendStatus "EXPORTDONE|" & mRefNum
                Else
                    tempFilename = mRFolder1 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                    mReportDesc = arrTemp2(0)
                    myConnection.Execute "Insert into ftbResultExport(SampleID,ExportDate,ExportLocation,ExportStatus,ExportCommand, ExportReportName) " & _
                                        "Select '" & mRefNum & "',convert(varchar, getdate(), 101) + ' ' + convert(varchar, getdate(), 24),'" & tempFilename & "','" & rstRequestDetails.Fields("RESULTSTATUS").Value & "" & "','0','" & mReportDesc & "'"
'                    SendStatus "EXPORTDONE|" & mRefNum
                End If
                DisplayLog "     Export Folder 1: " & mRFolder1 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
            End If
           
            If Val(GetSetting(App.CompanyName, App.Title, "EnableExportFolder2", "0")) = 1 And mProcType = "H" And Len(Trim(mExportFilename)) Then
                If CanExportToHIS Then
                    If rstRequestDetails.Fields("RESULTSTATUS").Value = "5" Then
                        ReportResult(ctr).ExportOptions.DiskFileName = mRFolder2 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                        ReportResult(ctr).ExportOptions.PDFExportAllPages = True
                        ReportResult(ctr).Export False
                        DisplayLog "     Export Folder 2: " & mRFolder2 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                    ElseIf rstRequestDetails.Fields("RESULTSTATUS").Value = "6" Then
                        fsoFiles.CopyFile App.Path & "\" & "Unapproved.pdf", mRFolder2 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                        DisplayLog "     Export Folder 2(Unapproved): " & mRFolder2 & mExportFilename & "(" & Trim(CStr(ctr + 1)) & ").pdf"
                    End If
                Else
                    DisplayLog "     " & mRefNum & ": Unable to export report due system restriction..."
                End If
            End If
           Set tempForms.cReportSection = Nothing
           Set tempForms.cReportSection2 = Nothing
           Set ReportResult(ctr) = Nothing
           Next ctr
    End If
Else
    DisplayLog "     " & mRefNum & ": No Data to export..."
    frmMain.LDSend "PROCESS|" & mRefNum & "|NOFOUND|" & myIndex
    'SendStatus "NODATA|" & mRefNum
End If
If UBound(ReportResult) >= 0 Then
    For ctr = 0 To UBound(ReportResult)
        Set ReportResult(ctr) = Nothing
    Next ctr
Else
    DisplayLog mRefNum & ": Report not set or no data to display"
End If
End Function

' Resolves one signature mapping from the report details (fields split on "^").
'   which = 1 (MT):    names in 3/5/7,  indexes in 9/11/13
'   which = 2 (Patho): names in 4/6/8,  indexes in 10/12/14
' Indexes are tried first because Crystal 8.0/8.5 and 10 name sections and fields
' differently (Section13 vs PageFooterSection1, Field26 vs UserID1) but keep the same order.
' Returns 0 in secIdx when the signature cannot be fully resolved.
Private Sub ResolveSignature(rpt As CRAXDRT.Report, arrDet() As String, ByVal which As Integer, _
                             secIdx As Integer, objIdx As Integer, fldIdx As Integer)
Dim nS As Integer, nO As Integer, nF As Integer
Dim idxS As Integer, idxO As Integer, idxF As Integer
Dim i As Integer
Dim objName As String
secIdx = 0: objIdx = 0: fldIdx = 0
On Error GoTo resolveFailed
nS = 2 + which: nO = 4 + which: nF = 6 + which
idxS = 8 + which: idxO = 10 + which: idxF = 12 + which
' 1. Saved indexes (written by Forms Manager on Crystal 10)
If UBound(arrDet) >= idxF Then
    If Val(arrDet(idxS)) > 0 And Val(arrDet(idxO)) > 0 And Val(arrDet(idxF)) > 0 Then
        If Val(arrDet(idxS)) <= rpt.Sections.Count Then
            With rpt.Sections(CInt(Val(arrDet(idxS)))).ReportObjects
                If Val(arrDet(idxO)) <= .Count And Val(arrDet(idxF)) <= .Count Then
                    secIdx = CInt(Val(arrDet(idxS)))
                    objIdx = CInt(Val(arrDet(idxO)))
                    fldIdx = CInt(Val(arrDet(idxF)))
                    Exit Sub
                End If
            End With
        End If
    End If
End If
' 2. Saved names (written by Forms Manager on Crystal 8.0/8.5)
If UBound(arrDet) < nF Then Exit Sub
If Len(Trim(arrDet(nS))) = 0 Or Len(Trim(arrDet(nO))) = 0 Then Exit Sub
For i = 1 To rpt.Sections.Count
    If Format(rpt.Sections(i).name, ">") = Format(Trim(arrDet(nS)), ">") Or _
       "SECTION" & CStr(i) = Format(Trim(arrDet(nS)), ">") Then
        secIdx = i
        Exit For
    End If
Next i
If secIdx = 0 Then Exit Sub
With rpt.Sections(secIdx).ReportObjects
    For i = 1 To .Count
        objName = Format(Trim(.Item(i).name), ">")
        If objName = Format(Trim(arrDet(nO)), ">") Then objIdx = i
        If Len(Trim(arrDet(nF))) > 0 And objName = Format(Trim(arrDet(nF)), ">") Then fldIdx = i
    Next i
    ' 3. Field-name conventions the PDFPrint code already relied on
    If fldIdx = 0 Then
        For i = 1 To .Count
            objName = Format(Trim(.Item(i).name), ">")
            If which = 1 And objName = "USERID1" Then fldIdx = i: Exit For
            If which = 2 And Left(objName, 11) = "PATHOLOGIST" Then fldIdx = i: Exit For
        Next i
    End If
End With
If objIdx = 0 Or fldIdx = 0 Then secIdx = 0: objIdx = 0: fldIdx = 0
Exit Sub
resolveFailed:
secIdx = 0: objIdx = 0: fldIdx = 0
End Sub

' Returns the resolved signature section index for report ctr, or 0 if none.
Private Function SigSectionIdx(arrIdx() As Integer, ByVal ctr As Integer) As Integer
On Error Resume Next
SigSectionIdx = arrIdx(ctr)
If Err.Number <> 0 Then SigSectionIdx = 0
On Error GoTo 0
End Function

Private Function StringRemoveNumber(mStr As String) As String
Dim mystr As String
Dim ctr As String
Dim isNumber As Boolean
mystr = mStr
isNumber = True
Do While isNumber
    If IsNumeric(Right(mystr, 1)) Then
       mystr = Left(mystr, Len(mystr) - 1)
    Else
        isNumber = False
    End If
Loop
StringRemoveNumber = mystr
End Function

Public Sub DisplayLog(mess As String)
With frmMain.lstStatus
    .AddItem mess
    SaveLog mess
    If .ListCount > 250 Then
        .RemoveItem 0
    End If
    .ListIndex = .ListCount - 1
End With
End Sub

Public Sub SaveLog(LogMsg As String, Optional mFileName As String = "")
    Dim LogFileName As String
    Dim mComLogFile As Object
    
    If mFileName = "" Then
        LogFileName = Format(Now, "YYYYmmdd") & "_PDFPRINT" & ".txt"
    Else
        LogFileName = mFileName
    End If
    If Len(Dir(App.Path & "\LOG", vbDirectory)) = 0 Then
        fsoFiles.CreateFolder App.Path & "\LOG"
    End If
    Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\LOG\" & LogFileName, 8, True)
    mComLogFile.Write LogMsg & vbCrLf
    mComLogFile.Close
    'fsoFiles.Close
End Sub

Public Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
Dim Match As Boolean
Match = False
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = texttofind Then
            Match = True
            findCboIndex = ctr
            Exit For
        End If
    Next ctr
    If Not Match Then
        findCboIndex = -1
    End If
End With
End Function

Public Function RemoveReserveChar(mStr As String) As String
Dim tempStr As String
tempStr = mStr
tempStr = Replace(tempStr, "<", "")
tempStr = Replace(tempStr, ">", "")
tempStr = Replace(tempStr, "/", "")
tempStr = Replace(tempStr, "\", "")
tempStr = Replace(tempStr, "?", "")
tempStr = Replace(tempStr, """", "")
tempStr = Replace(tempStr, ":", "")
tempStr = Replace(tempStr, "*", "")
tempStr = Replace(tempStr, "|", "")
RemoveReserveChar = tempStr
End Function

Public Function MkDirs(ByVal PathIn As String) _
   As Boolean
   Dim nPos As Long
   MkDirs = True  'assume success
   If Right$(PathIn, 1) <> "\" Then PathIn = PathIn + "\"
   nPos = InStr(1, PathIn, "\")

   Do While nPos > 0
       If Dir$(Left$(PathIn, nPos), vbDirectory) = "" Then
           On Error GoTo Failed
               MkDir Left$(PathIn, nPos)
           On Error GoTo 0
       End If
       nPos = InStr(nPos + 1, PathIn, "\")
   Loop

   Exit Function
Failed:
   MkDirs = False
End Function

Public Sub SendStatus(mMessage As String)
If Val(GetSetting(App.CompanyName, App.Title, "HwndSource", "0")) <> 0 Then
    SendMessage Val(GetSetting(App.CompanyName, App.Title, "HwndSource", "0")), WM_SETTEXT, 0, ByVal mMessage
End If
End Sub

Public Function formatDT(DTstr As Variant, myDTdef As Integer) As String
Dim Temp(1 To 6) As String
Dim tempDate As String
Dim tempTime As String
Dim tempStr As String
Temp(1) = Mid(DTstr, 13, 2)
Temp(2) = Mid(DTstr, 11, 2)
Temp(3) = Mid(DTstr, 9, 2)
Temp(4) = Mid(DTstr, 7, 2)
Temp(5) = Mid(DTstr, 5, 2)
Temp(6) = Mid(DTstr, 1, 4)
tempDate = Temp(5) & "/" & Temp(4) & "/" & Temp(6)
tempTime = Temp(3) & ":" & Temp(2) & ":" & Temp(1)
If Len(DTstr) > 0 Then
    Select Case myDTdef
        Case 1
            formatDT = Format$(tempDate, "mmmm dd, yyyy")
        Case 2
            formatDT = Format(tempTime, "h:mm:ss AMPM")
        Case 3
            formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
    End Select
Else
    formatDT = "01/01/1900"
End If
End Function
