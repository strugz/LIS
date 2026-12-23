Attribute VB_Name = "modMain"
Option Explicit

Public Const COMPAT_DB_MAJOR = 4
Public Const COMPAT_DB_MINOR = 5
Public Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, y, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Const HWND_TOPMOST = -1
Private Const HWND_NOTOPMOST = -2
Private Const SWP_NOMOVE = &H2
Private Const SWP_NOSIZE = &H1
Private Const TOPMOST_FLAGS = SWP_NOMOVE Or SWP_NOSIZE
Public Const myKey = "3BlindMice"
Public InstrumentID As String
Public MessageFormat As String
Public SectionCode As String
Public DefaultProfileID As String
Public ShowActivation As Boolean
Public MsgDef As Object
Public ObjDTP As Object
Public ProcData As Object
Public EnableDTP As Integer
Public MessDef(0 To 3) As Object

Public Declare Function GetComputerNameA Lib "kernel32" _
    (ByVal lpBuffer As String, nSize As Long) As Long

Public Declare Function FindWindow Lib "user32" Alias _
"FindWindowA" (ByVal lpClassName As String, ByVal _
lpWindowName As String) As Long

Public Const SWP_HIDEWINDOW = &H80
Public Const SWP_SHOWWINDOW = &H40

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Integer, ByVal wParam As Integer, lParam As Any) As Long
    Public Const LB_FINDSTRING = &H18F
    Public byKey As Boolean ' is list1_click Event activated by a key press ?
    Public byCode As Boolean ' is text1_change Event activated by code ?

Public Const frmRcvWidth = 4820
Public Const frmRcvHeight = 3885
Public Blowfish As New clsBlowfish
Public HostSA As Object
Public mComSet As Object
Public HostRE As Object
Public BarCode As Object
Public QLab As Object
Public HostInventory As Object

Public DBServerType As String
Public DBUserName As String
Public DBPassword As String
Public DBDatabase As String
Public DBSchema As String
Public DBServer As String
Public DBSSPI As String
Public DBProvider As String
Public DBConnectionString As String
Public initScreenSize As Integer

Public RPTName As String
Public DetectCon As Integer
Public ProcessDateOnly As Integer

Public isConnected As Boolean
Public isResultVisible As Boolean
Public isResultNumeric As Boolean
Public saveStringResult As Boolean
Public Autoprocess As Boolean
Public Autoprint As Boolean

Public myConnection As New adodb.Connection
Public myLocalConnection As New adodb.Connection
Public isDBconnected As Boolean
Public rstResult As New adodb.Recordset
Public TimeOut As Boolean

Public ReturnValue As String
Public ExitProgram As Boolean

Public ActivationDate As String
Public ExpirationDate As String

Private Declare Function GetDesktopWindow Lib "user32.dll" () As Long
Private Declare Function GetDC Lib "user32.dll" (ByVal hwnd As Long) As Long
Private Declare Function DeleteDC Lib "gdi32.dll" (ByVal hdc As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function ReleaseDC Lib "user32.dll" _
    (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function SelectObject Lib "gdi32" _
    (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function SetStretchBltMode Lib "gdi32" _
    (ByVal hdc As Long, ByVal nStretchMode As Long) As Long
Private Declare Function StretchBlt Lib "gdi32.dll" _
    (ByVal hdc As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, _
    ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal hSrcWidth As Long, _
    ByVal nSrcHeight As Long, ByVal dwRop As Long) As Long
Private Const COLORONCOLOR = 3
      
'Private Type tagInitCommonControlsEx
'   lngSize As Long
'   lngICC As Long
'End Type
'Private Declare Function InitCommonControlsEx Lib "mscomctl.dll" _
'   (iccex As tagInitCommonControlsEx) As Boolean
Private Const ICC_USEREX_CLASSES = &H200

Public frmSearchVal As String
'Public Const Exams As String = "HGB,HCT,RBC,WBC,MCV,MCH,MCHC,PLT,RDW,LY%,MO%,NE%,EO%,BA%"
Public arrExams As Variant


Public Enum CommStatus
    cs_ReceiveOnly = 1
    cs_SendReceive = 2
    cs_SendID = 3
End Enum

Public myCommStat As CommStatus

Private Declare Function GetShortPathName Lib "kernel32" Alias "GetShortPathNameA" (ByVal lpszLongPath As String, ByVal lpszShortPath As String, ByVal cchBuffer As Long) As Long

Public Declare Function GetVersionExA Lib "kernel32" _
               (lpVersionInformation As OSVERSIONINFO) As Integer
               
Public Type OSVERSIONINFO
  dwOSVersionInfoSize As Long
  dwMajorVersion As Long
  dwMinorVersion As Long
  dwBuildNumber As Long
  dwPlatformId As Long
  szCSDVersion As String * 128
End Type

Public Const VER_PLATFORM_WIN32s = 0        ' Win32s on Windows 3.1
Public Const VER_PLATFORM_WIN32_WINDOWS = 1 ' Windows 95, Windows 98, or Windows Me
Public Const VER_PLATFORM_WIN32_NT = 2      ' Windows NT, Windows 2000, Windows XP, or Windows Server

Public Declare Function SHGetSpecialFolderPath Lib "shell32.dll" Alias "SHGetSpecialFolderPathA" (ByVal hwnd As Long, ByVal pszPath As String, ByVal csidl As Long, ByVal fCreate As Long) As Long
Public Const MAX_PATH = 260

Public Const charSet As String = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ-. $/+%"

Public fsoFiles As Object
Public strBackupPath As String
Public iSockets As Integer
Public LoopBack As Boolean
Public SearchReset As Boolean

Public dFilename As String

Private Declare Function SetLayeredWindowAttributes Lib "user32" (ByVal hwnd As Long, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Private Declare Function UpdateLayeredWindow Lib "user32" (ByVal hwnd As Long, ByVal hdcDst As Long, pptDst As Any, psize As Any, ByVal hdcSrc As Long, pptSrc As Any, crKey As Long, ByVal pblend As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Private Const GWL_EXSTYLE = (-20)
Private Const LWA_COLORKEY = &H1
Private Const LWA_ALPHA = &H2
Private Const ULW_COLORKEY = &H1
Private Const ULW_ALPHA = &H2
Private Const ULW_OPAQUE = &H4
Private Const WS_EX_LAYERED = &H80000

'Sendkeys replacement
Public Const VK_TAB = 9
Public Const KEYEVENTF_EXTENDEDKEY = &H1
Public Const KEYEVENTF_KEYUP = &H2
Public Declare Sub keybd_event Lib "user32.dll" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)

'Wheel Scroll
Private Declare Function GetProp Lib "user32.dll" Alias "GetPropA" (ByVal hwnd As Long, ByVal lpString As String) As Long
Private Declare Function SetProp Lib "user32.dll" Alias "SetPropA" (ByVal hwnd As Long, ByVal lpString As String, ByVal hData As Long) As Long
Private Declare Function RemoveProp Lib "user32.dll" Alias "RemovePropA" (ByVal hwnd As Long, ByVal lpString As String) As Long
Private Declare Function CallWindowProc Lib "user32.dll" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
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

Public WorkStationID As String
Public WorkstationStatus As String
Public WorkstationHostID As String
Public WorkStationName As String
Public WorkStationLocation As String
Public WorkStationReceptOverride As String
Public WorkStationSearchCriteria As String
Public ForceUnload As Boolean
Public UserID As String
Public UserRights As String
Public UserAllowPrint As String

Public rstSettings As New adodb.Recordset

Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWnd1 As Long, ByVal hWnd2 As Long, ByVal lpsz1 As String, ByVal lpsz2 As String) As Long
Private Declare Function ShowWindow Lib "user32.dll" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long

Public SearchRequest As String
Public ProcessStatus As String

Public Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Public Notification As String
Public DBVersion As String
Public DBVersionCheck As Boolean

Public ConnTest As New ClassForms
Private arrInstID() As String

Public Declare Function MessageBeep Lib "user32" (ByVal wType As Long) As Long

Public Const MB_DEFAULTBEEP As Long = -1   ' the default beep sound
Public Const MB_ERROR As Long = 16        ' for critical errors/problems
Public Const MB_WARNING As Long = 48      ' for conditions that might cause problems in the future
Public Const MB_INFORMATION As Long = 64  ' for informative messages only
Public Const MB_QUESTION As Long = 32     ' (no longer recommended to be used)

Private Declare Function GetVolumeInformation _
    Lib "kernel32" Alias "GetVolumeInformationA" _
    (ByVal lpRootPathName As String, _
    ByVal pVolumeNameBuffer As String, _
    ByVal nVolumeNameSize As Long, _
    lpVolumeSerialNumber As Long, _
    lpMaximumComponentLength As Long, _
    lpFileSystemFlags As Long, _
    ByVal lpFileSystemNameBuffer As String, _
    ByVal nFileSystemNameSize As Long) As Long
    
Private Declare Sub GlobalMemoryStatusEx Lib "kernel32" (lpBuffer As MEMORYSTATUSEX)

Private Type INT64
   LoPart As Long
   HiPart As Long
End Type

Private Type MEMORYSTATUSEX
   dwLength As Long
   dwMemoryLoad As Long
   ulTotalPhys As INT64
   ulAvailPhys As INT64
   ulTotalPageFile As INT64
   ulAvailPageFile As INT64
   ulTotalVirtual As INT64
   ulAvailVirtual As INT64
   ulAvailExtendedVirtual As INT64
End Type

Public RegisterOK As Boolean
Public BackupSched As String
Public ReturnStr As String
Public Const LMserverIP As String = "mdmpi.com.ph"
Public Const LMserverPort As Integer = 80
Public Const LMserverIP2 As String = "mdmpi.com.ph"
Public Const LMserverPort2 As Integer = 9998

Private Sub Main()
Dim rstData As New adodb.Recordset
Dim Count As Integer
Dim saveCount As Integer
Dim computedCount As Integer
Dim tHwnd As Long
'DoEvents
'Thwnd = FindWindow("Shell_traywnd", "")
'Call SetWindowPos(Thwnd, 0, 0, 0, 0, 0, SWP_SHOWWINDOW)
DBVersionCheck = True
frmSplash.Show
frmSplash.ProgressBar.Max = 271
frmSplash.ProgressBar.Value = 0
DoEvents
SearchRequest = ""
ProcessStatus = "IDLE"
ForceUnload = False
DefaultProfileID = GetSetting("LMS", "Settings", "ProfileID", "1")
Autoprocess = Val(GetSetting("LMS", "Settings", "Autoprocess", "0"))
Autoprint = Val(GetSetting("LMS", "Settings", "Autoprint", "0"))
InitPlugin
iSockets = 0
LoopBack = False
ExitProgram = False
    isDBconnected = False
    isConnected = False
    isResultVisible = False
    TimeOut = False
    initScreenSize = Screen.Width
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Connecting to Database..."
    frmSplash.lblStatus2.Caption = "Please wait. This may take some time."
    DoEvents
    OpenConnection
'    OpenLocalConnection
    If Val(GetSetting("HostForms2_SA", "Settings", "SaveStringResult", "0")) = 1 Then saveStringResult = True Else saveStringResult = False
    If DBServerType = "LOCAL DATABASE" Then
        If isDBconnected Then
            FixLink DBDatabase
            setResultReport
            isResultNumeric = checkResultString
        End If
    End If
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing..."
    DoEvents
    
    If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
        If IsRegistered Then
            If DateDiff("d", Now, Format(GetSetting("LMS", "Registration", "Expiration", ""), "mm/dd/yyyy")) = 30 Or _
                DateDiff("d", Now, Format(GetSetting("LMS", "Registration", "Expiration", ""), "mm/dd/yyyy")) = 15 Or _
                (DateDiff("d", Now, Format(GetSetting("LMS", "Registration", "Expiration", ""), "mm/dd/yyyy")) <= 7 And _
                DateDiff("d", Now, Format(GetSetting("LMS", "Registration", "Expiration", ""), "mm/dd/yyyy")) > 0) Then
    '                If frmSplash.Visible Then frmSplash.Hide
                    MsgBox "The LABORATORY MANAGEMENT SYSTEM | ONE will expire on " & Format(GetSetting("LMS", "Registration", "Expiration", ""), "dddd, MMMM dd, yyyy") & vbCrLf & vbCrLf & _
                        "Please contact Marsman Drysdale Medical Products, Inc. as soon as possible." & vbCrLf & vbCrLf & "Internet connection is required to retrieve the license.", vbOKOnly + vbInformation, App.ProductName
    '                frmSplash.Visible
                ElseIf DateDiff("d", Now, Format(GetSetting("LMS", "Registration", "Expiration", ""), "mm/dd/yyyy")) = 0 Then
    '                If frmSplash.Visible Then frmSplash.Hide
                    MsgBox "The LABORATORY MANAGEMENT SYSTEM | ONE has expired." & vbCrLf & vbCrLf & _
                        "Please contact Marsman Drysdale Medical Products, Inc. as soon as possible." & vbCrLf & vbCrLf & "Internet connection is required to retrieve the license.", vbOKOnly + vbInformation, App.ProductName
                    frmLicenseManager.Show 1
                    If Not IsRegistered Then Exit Sub
            End If
        Else
            If frmSplash.Visible Then Unload frmSplash
            frmLicenseManager.Show 1
            If Not IsRegistered Then Exit Sub
        End If
    End If
    
    If App.PrevInstance = False Then
        If isDBconnected Then
            setHostForms
            If DBServerType = "MSSQL SERVER" Then
                getWSID
                setHostFormsRE
                getWSID
                If WorkStationID <> "<NONE>" Then
                    myConnection.Execute "sp_LockRequest_Delete '" & WorkStationID & "'"
'                    myConnection.Execute "sp_ProcessBufferUnLock '" & WorkStationID & "','" & InstrumentID & "'"
                    SaveRequestToSpooler
                End If
            End If
        End If

        If isDBconnected And (HostRE Is Nothing Or HostSA Is Nothing) Then
            frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
            frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
            frmSplash.lblStatus.Caption = "Some components are not registered properly.   :("
            frmSplash.ShowWait "Program will now close."
            Unload mdiMain
            Unload frmSplash
            ShowTaskbar False
            Exit Sub
            DoEvents
        End If
        If isDBconnected Then SetPaperSizeID
        If DBServerType = "MSSQL SERVER" Then
            If WorkstationStatus = "0" Then
                frmServerRegistration.Show 1, mdiMain
            ElseIf WorkstationStatus = "1" Then
                If isDBCompatible Then
                    mdiMain.InactiveTimer1.Enabled = False
                    UserID = HostSA.showLogin(True, "USER LOGIN", , True)
                    If Len(UserID) = 0 Then
                        ForceUnload = True
                        frmReceiveData.AutoUnload = True
                        mdiMain.tmrRegistration.Enabled = True
                    Else
                        mdiMain.sbrStatus.Panels(2).Text = " " & getUserDisplayName & " "
                        mdiMain.InactiveTimer1.Enabled = True
                        If WorkStationReceptOverride = "1" Then
                            UserRights = "4"
                            setUserRights UserRights
                            mdiMain.Caption = mdiMain.Caption & " - [RECEPTION MODE]"
                        Else
                            UserRights = GetUserRights(UserID)
                            setUserRights UserRights
                        End If
                        SendWSRequest "LOGINCHKIN" & "|" & WorkStationName & "|ALL|" & UserID & "|" & getUserDisplayName
                        If mdiMain.mnuSearch.Checked Then frmSearch.FillFilter
                        mdiMain.LoadOtherReports
                        If Len(Trim(Dir(App.Path & "\DBLogger.txt"))) > 0 Then
                            Kill App.Path & "\DBLogger.txt"
                        End If
                        mdiMain.SetDBLogger
                    End If
                Else
                    'MsgBox "Application is not compatible with the Installed Database.", vbOKOnly + vbInformation, "Compatibility Check"
                    frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
                    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
                    frmSplash.lblStatus.Caption = "Checking Compatibility..."
                    frmSplash.ShowWait "Application is not compatible with the Installed Database." & vbCrLf & _
                            "Current DB Version:" & DBVersion & " / Required DB Version:" & COMPAT_DB_MAJOR & "." & COMPAT_DB_MINOR
                    DoEvents
                    Unload frmSplash
                    If HostSA.showInputBox("Database not set. Enter Password.", , , , , , True) = "spaceenter" Then frmDBsettings.Show 1
                    ShowTaskbar False
                    End
                End If
            ElseIf WorkstationStatus = "2" Then
                ForceUnload = False
            Else
                ForceUnload = True
                mdiMain.tmrRegistration.Enabled = True
            End If
        End If
        mdiMain.Show
        mdiMain.mnuConnServ.Visible = Not isDBconnected
        mdiMain.sbrStatus.Panels(3).Text = "HostForms(SA/RE): " & HostSA.Version & " / " & HostRE.Version
    Else
        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
        frmSplash.lblStatus.Caption = "An Instance of LMS is already running."
        frmSplash.ShowWait "Program will now close."
        Unload frmSplash
        Exit Sub
    End If
End Sub

Public Sub InitPlugin()
Dim EnablePlugin As Integer
Dim PluginName As String
Dim PluginDTP As String
Dim PluginVSP As String
Dim InitPlugin As String
Dim ctr As Integer
Dim tempStr As String, tempStr2 As String

EnablePlugin = Val(GetSetting("LMS", "Settings", "EnablePlugin", "0"))
EnableDTP = Val(GetSetting("LMS", "DaTran", "EnablePlugin", "0"))
DetectCon = Val(GetSetting("LMS", "Settings", "DetectConnection", "1"))
ProcessDateOnly = Val(GetSetting("LMS", "Settings", "DateOnly", "0"))
Autoprocess = Val(GetSetting("LMS", "Settings", "Autoprocess", "0"))
Autoprint = Val(GetSetting("LMS", "Settings", "Autoprint", "0"))
On Error GoTo errINST
Set fsoFiles = CreateObject("Scripting.FileSystemObject")
If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" Then
    frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing PROC_iResult.dll..."
    InitPlugin = "PROC_iResult.dll"
    Set ProcData = CreateObject("PROC_iResult.ClassProcess")
End If

frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
frmSplash.lblStatus.Caption = "Initializing Instrument Plugin..."
DoEvents
If EnablePlugin = 1 Then
    PluginName = Format(GetSetting("LMS", "Settings", "PlugIN", ""), ">")
    Set MsgDef = CreateObject(Replace(PluginName, ".DLL", ".MessageDef"))
    InstrumentID = MsgDef.InstrumentID
    MessageFormat = MsgDef.MessageFormat
    SectionCode = MsgDef.SectionCode
    InitPlugin = PluginName
Else
    InstrumentID = "HMX"
    MessageFormat = "STKS"
    SectionCode = "HEMA"
    InitPlugin = "Default"
End If

For ctr = 1 To 4
    tempStr2 = "Control " & ctr
    If GetSetting("ComSet", "Control " & ctr, "TransMode", "SERIAL") <> "DISABLED" And Len(Trim(GetSetting("ComSet", tempStr2, "Plug-Ins", ""))) > 0 Then
        tempStr = Format(Trim(GetSetting("ComSet", tempStr2, "Plug-Ins", "")), ">")
        tempStr = Replace(tempStr, ".DLL", "")
        Set MessDef(ctr - 1) = CreateObject(tempStr & ".MessageDef")
'        PluginVersion(ctr - 1) = MessDef(ctr - 1).Version
    End If
Next ctr

frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
frmSplash.lblStatus.Caption = "Initializing DTP..."
DoEvents
If EnableDTP Then
    PluginDTP = Format(GetSetting("LMS", "DaTran", "PlugIN", ""), ">")
    Set ObjDTP = CreateObject(Replace(PluginDTP, ".DLL", ".MessageDef"))
    InitPlugin = PluginDTP
End If

errINST:
    If Err.Number <> 0 Then
        If Err.Number = 429 Then
            frmSplash.ShowWait "Unable to Initialize " & InitPlugin
            DoEvents
            EnablePlugin = False
            EnableDTP = False
            Err.Clear
            Resume Next
        End If
    End If
End Sub

Public Sub GetDBSettings2()
Dim ProfileNames As String
Dim arrProfile() As String
Dim arrProfileVal() As String
Dim ctr As Integer
Dim mDefaultProfile As String
If Len(Trim(GetSetting("LMS", "DBSettings", "Profiles", ""))) > 0 Then
    ProfileNames = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "Profiles", ""), myKey, True)
Else
    ProfileNames = ""
End If
If Len(Trim(GetSetting("LMS", "DBSettings", "DefaultProfile", ""))) > 0 Then
    mDefaultProfile = Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", ""), myKey, True)
End If

If mDefaultProfile = "[STANDALONE]" Then
    DBServer = "(LOCALDB)\MSSQLLOCALDB"
    DBUserName = ""
    DBPassword = ""
    DBDatabase = "LABORATORY"
    DBServerType = "MSSQL SERVER"
    DBSSPI = "1"
    DBProvider = "SQLNCLI11.1"
    DBConnectionString = "Provider=" & DBProvider & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;"
    
    SaveSetting "LMS", "DBSettings", "ServerType", Blowfish.EncryptString("MSSQL SERVER", myKey, True)
    If Len(Trim(DBUserName)) > 0 Then SaveSetting "LMS", "MSSQL", "UserName", Blowfish.EncryptString(DBUserName, myKey, True) Else SaveSetting "LMS", "MSSQL", "UserName", ""
    If Len(Trim(DBPassword)) > 0 Then SaveSetting "LMS", "MSSQL", "Password", Blowfish.EncryptString(DBPassword, myKey, True) Else SaveSetting "LMS", "MSSQL", "Password", ""
    If Len(Trim(DBDatabase)) > 0 Then SaveSetting "LMS", "MSSQL", "Database", Blowfish.EncryptString(DBDatabase, myKey, True) Else SaveSetting "LMS", "MSSQL", "Database", ""
    If Len(Trim(DBServer)) > 0 Then SaveSetting "LMS", "MSSQL", "Server", Blowfish.EncryptString(DBServer, myKey, True) Else SaveSetting "LMS", "MSSQL", "Server", ""
    If Len(Trim(DBSSPI)) > 0 Then SaveSetting "LMS", "MSSQL", "SSPI", Blowfish.EncryptString(DBSSPI, myKey, True) Else SaveSetting "LMS", "MSSQL", "SSPI", "0"
Else
    If Len(Trim(ProfileNames)) > 0 Then
        arrProfile = Split(ProfileNames, "|")
        For ctr = 0 To UBound(arrProfile)
            If InStr(1, arrProfile(ctr), "^") > 0 Then
                arrProfileVal = Split(arrProfile(ctr), "^")
                If Trim(arrProfileVal(0)) = Trim(mDefaultProfile) Then
                    DBServer = arrProfileVal(1)
                    DBUserName = arrProfileVal(2)
                    DBPassword = arrProfileVal(3)
                    DBDatabase = arrProfileVal(4)
                    DBServerType = "MSSQL SERVER"
                    DBSSPI = arrProfileVal(6)
                    If Val(arrProfileVal(6)) = 1 Then
                        Select Case arrProfileVal(8)
                            Case "SQLNCLI11.1"
                                DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;"
                                DBProvider = arrProfileVal(8)
                            Case "SQLOLEDB"
                                DBConnectionString = "Provider=" & arrProfileVal(8) & ";Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                                DBProvider = arrProfileVal(8)
                            Case Else
                                DBConnectionString = "Provider=SQLOLEDB;Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
                                DBProvider = "SQLOLEDB"
                        End Select
                    Else
                        DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
                        DBProvider = "SQLOLEDB"
                    End If
    
                    SaveSetting "LMS", "DBSettings", "ServerType", Blowfish.EncryptString("MSSQL SERVER", myKey, True)
                    If Len(Trim(DBUserName)) > 0 Then SaveSetting "LMS", "MSSQL", "UserName", Blowfish.EncryptString(DBUserName, myKey, True) Else SaveSetting "LMS", "MSSQL", "UserName", ""
                    If Len(Trim(DBPassword)) > 0 Then SaveSetting "LMS", "MSSQL", "Password", Blowfish.EncryptString(DBPassword, myKey, True) Else SaveSetting "LMS", "MSSQL", "Password", ""
                    If Len(Trim(DBDatabase)) > 0 Then SaveSetting "LMS", "MSSQL", "Database", Blowfish.EncryptString(DBDatabase, myKey, True) Else SaveSetting "LMS", "MSSQL", "Database", ""
                    If Len(Trim(DBServer)) > 0 Then SaveSetting "LMS", "MSSQL", "Server", Blowfish.EncryptString(DBServer, myKey, True) Else SaveSetting "LMS", "MSSQL", "Server", ""
                    If Len(Trim(DBSSPI)) > 0 Then SaveSetting "LMS", "MSSQL", "SSPI", Blowfish.EncryptString(DBSSPI, myKey, True) Else SaveSetting "LMS", "MSSQL", "SSPI", "0"
                    
                    Exit For
                End If
            End If
        Next ctr
    End If
End If
End Sub

Public Sub GetDBSettings()
Dim tempStr As String
tempStr = GetSetting("LMS", "DBSettings", "ServerType", Blowfish.EncryptString("LOCAL DATABASE", myKey, True))
If Len(Trim(tempStr)) > 0 Then
    DBServerType = Blowfish.DecryptString(tempStr, myKey, True)
Else
    DBServerType = "LOCAL DATABASE"
End If
Select Case DBServerType
    Case "LOCAL DATABASE"
        tempStr = GetSetting("LMS", "LOCAL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then '
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        '~~~~~~~~~~~~~~~~~~
        tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
        If Len(Trim(tempStr)) < 1 Then
            SaveSetting "LMS", "LOCAL", "DATABASE", Blowfish.EncryptString(App.Path & "\Data\Laboratory.mdb", myKey, True)
            SaveSetting "LMS", "LOCAL", "DATABASEPASSWORD", Blowfish.EncryptString("msg", myKey, True)
        End If
        '~~~~~~~~~~~~~~~~~~
        tempStr = GetSetting("LMS", "LOCAL", "DATABASEPASSWORD", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        DBServer = "MS Access Database"
        DBConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DBDatabase & ";User Id=" & DBUserName & ";Password=;" & "Jet OLEDB:Database Password=" & DBPassword & ";"
    Case "MSSQL SERVER"
        tempStr = GetSetting("LMS", "MSSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MSSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If
        'DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";Integrated Security=SSPI;User Id=" & DBUserName & ";Password=" & DBPassword
        If Val(Blowfish.DecryptString(GetSetting("LMS", "MSSQL", "SSPI", Blowfish.EncryptString("0", myKey, True)), myKey, True)) = 1 Then
            'DBConnectionString = "Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";Integrated Security=SSPI;"
            DBConnectionString = "Provider=sqloledb;Server=" & DBServer & ";Database=" & DBDatabase & ";Integrated Security=SSPI;;"
        Else
            DBConnectionString = "Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
        End If
    Case "MYSQL SERVER"
        tempStr = GetSetting("LMS", "MYSQL", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "MYSQL", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If
        DBConnectionString = "Driver={MySQL ODBC 3.51 Driver};Port=3306;Server=" & DBServer & ";Database=" & DBDatabase & ";User=" & DBUserName & ";Password=" & DBPassword & ";Option=3;"
        '"Provider=sqloledb;Data Source=" & DBServer & ";Initial Catalog=" & DBDatabase & ";Integrated Security=SSPI;User Id=" & DBUserName & ";Password=" & DBPassword
    Case "ORACLE"
        tempStr = GetSetting("LMS", "ORACLE", "UserName", "")
        If Len(Trim(tempStr)) > 0 Then
            DBUserName = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBUserName = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Password", "")
        If Len(Trim(tempStr)) > 0 Then
            DBPassword = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBPassword = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Database", "")
        If Len(Trim(tempStr)) > 0 Then
            DBDatabase = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBDatabase = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Schema", "")
        If Len(Trim(tempStr)) > 0 Then
            DBSchema = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBSchema = ""
        End If
        tempStr = GetSetting("LMS", "ORACLE", "Server", Blowfish.EncryptString("(LOCAL)", myKey, True))
        If Len(Trim(tempStr)) > 0 Then
            DBServer = Blowfish.DecryptString(tempStr, myKey, True)
        Else
            DBServer = ""
        End If
        DBConnectionString = "Provider=MSDAORA;Data Source=" & DBServer & ";Data Source=" & DBDatabase & ";User Id=" & DBUserName & ";Password=" & DBPassword
End Select
End Sub

Private Function GetLocalDBSettings() As String
Dim tempStr As String
Dim mUserName As String
Dim mDBPassword As String
Dim mDatabase As String
    tempStr = GetSetting("LMS", "LOCAL", "UserName", "")
    If Len(Trim(tempStr)) > 0 Then
        mUserName = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mUserName = ""
    End If
    '~~~~~~~~~~~~~~~~~~
    tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
    If Len(Trim(tempStr)) < 1 Then
        SaveSetting "LMS", "LOCAL", "DATABASE", Blowfish.EncryptString(App.Path & "\Data\LabBuffer.mdb", myKey, True)
        SaveSetting "LMS", "LOCAL", "DATABASEPASSWORD", Blowfish.EncryptString("instantiation", myKey, True)
    End If
    '~~~~~~~~~~~~~~~~~~
    tempStr = GetSetting("LMS", "LOCAL", "DATABASEPASSWORD", "")
    If Len(Trim(tempStr)) > 0 Then
        mDBPassword = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mDBPassword = ""
    End If
    tempStr = GetSetting("LMS", "LOCAL", "DATABASE", "")
    If Len(Trim(tempStr)) > 0 Then
        mDatabase = Blowfish.DecryptString(tempStr, myKey, True)
    Else
        mDatabase = ""
    End If
    GetLocalDBSettings = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & mDatabase & ";User Id=" & mUserName & ";Password=;" & "Jet OLEDB:Database Password=" & mDBPassword & ";"
End Function

Public Sub OpenLocalConnection()
On Error GoTo errFound
    myLocalConnection.ConnectionString = GetLocalDBSettings
    myLocalConnection.ConnectionTimeout = 30
    myLocalConnection.CursorLocation = adUseClient
    myLocalConnection.Open
'    myConnection.Properties("Jet OLEDB:Max Locks Per File") = 500000
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                MsgBox "Unable to connect to local database." & vbCrLf & vbCrLf & "Please check database settings." & vbCrLf & Blowfish.DecryptString(GetSetting("LMS", "LOCAL", "DATABASE", ""), myKey, True), vbExclamation + vbOKOnly, App.ProductName
            Case Else
                MsgBox Err.Description & vbCrLf & "Please Contact your Systems Administrator.", vbExclamation + vbOKOnly, App.ProductName
        End Select
    End If
End Sub


Public Sub OpenConnection()
On Error GoTo errFound
    GetDBSettings2
    myConnection.ConnectionString = DBConnectionString
    myConnection.ConnectionTimeout = 30
    myConnection.CursorLocation = adUseClient
    myConnection.Open
errFound:
    If Err.Number <> 0 Then
        Select Case Err.Number
            Case -2147467259
                frmSplash.ShowWait "Unable to connect to server." & vbCrLf & "Please check database settings."
                DoEvents
            Case Else
                frmSplash.ShowWait Err.Description & vbCrLf & "Please Contact your Systems Administrator."
                DoEvents
        End Select
        Err.Clear
        isDBconnected = False
    Else
        isDBconnected = True
    End If
End Sub

Public Sub CloseConnection()
If isDBconnected = True Then
    myConnection.Close
    isDBconnected = False
End If
End Sub

Public Sub Highlight()
    With Screen.ActiveForm
        If Not .ActiveControl Is Nothing Then
            If (TypeOf .ActiveControl Is TextBox) Then
                .ActiveControl.SelStart = 0
                .ActiveControl.SelLength = Len(.ActiveControl)
            End If
        End If
    End With
End Sub

Public Function get_OtherResultInfo(mess As String, Optional asOBI As Integer = 0) As Variant
Dim SampleNum As String
Dim tmpVar As String
Dim tmpName As String
Dim tmpID As String
Dim tmpSequence As String
Dim ID1 As String
Dim ID2 As String
Dim tmpVar2(1 To 4) As String
Dim varSuspect(1 To 11) As String
Dim ctr As Integer
Dim startpoint As Integer
Dim strTemp As String
Dim cassPoss As String
    SampleNum = Trim(Str(Val(Mid(mess, 22, 12))))
    If Len(SampleNum) < 3 Then SampleNum = String(3 - Len(SampleNum), "0") & SampleNum
    strTemp = "ORI|" & InstrumentID & "|" 'Instrument ID
    ctr = 1
    tmpVar = ""
    cassPoss = ""
    If Len(Trim(Format(getMessageValues(mess, "PID "), ">"))) > 0 Or Len(Trim(Format(getMessageValues(mess, "PLN"), ">"))) > 0 Or Len(Trim(Format(getMessageValues(mess, "PFN"), ">"))) > 0 Then
        tmpID = Format(getMessageValues(mess, "PID "), ">")
        If InStr(1, tmpID, "-") > 0 Then
            tmpSequence = Mid(tmpID, InStr(1, tmpID, "-") + 1)
            tmpID = Mid(tmpID, 1, InStr(1, tmpID, "-") - 1)
            ID1 = tmpSequence
        Else
            ID1 = Format(getMessageValues(mess, "PID "), ">")
        End If
        ID2 = Format(getMessageValues(mess, "PLN"), ">") & ", " & Format(getMessageValues(mess, "PFN"), ">")
    Else
        ID1 = Format(getMessageValues(mess, "ID1"), ">")
        ID2 = Format(getMessageValues(mess, "ID2"), ">")
    End If
    cassPoss = Replace(getSTKsData(mess, "CASSPOS", "S", 1), "P", "")
    cassPoss = Replace(cassPoss, Chr(13), "")
    If cassPoss = "S" And InStr(ID1, "--") = 0 And Len(Trim(ID1)) = 0 Then
        tmpVar = ID1
    ElseIf cassPoss = "S" And InStr(ID1, "--") > 0 Then
        tmpVar = ID2
    ElseIf cassPoss = "S" And InStr(ID1, "--") = 0 And Len(Trim(ID1)) > 0 And Len(Trim(ID2)) > 0 Then
        tmpVar = ID2
    ElseIf cassPoss = "S" And InStr(ID1, "--") = 0 And Len(Trim(ID1)) > 0 And Len(Trim(ID2)) = 0 Then
        tmpVar = ID1
    ElseIf cassPoss <> "S" And Len(Trim(ID2)) < 1 And InStr(ID1, "--") > 0 Then
        tmpVar = cassPoss
    ElseIf cassPoss <> "S" And Len(Trim(ID2)) > 0 Then
        tmpVar = ID2
    End If
    
    If cassPoss <> "S" And Len(Trim(Format(getMessageValues(mess, "PID"), ">"))) > 0 Then
        tmpVar = Format(getMessageValues(mess, "ID1"), ">")
    End If
'    ID1 = getSTKsData(mess, "ID1", getSTKsData(mess, "NAME", ""))
'    ID2 = getSTKsData(mess, "ID2", getSTKsData(mess, "SEQUENCE", ""))
'    If Len(ID2) > 0 Then tmpVar = ID2 Else tmpVar = ID1
    If Len(Trim(ID2)) > 0 Then
        strTemp = strTemp & Trim(ID2) & "|" 'Patient Name / ID
    Else
        strTemp = strTemp & Trim(tmpVar) & "|" 'Patient Name / ID
    End If
    'tmpName = Trim(tmpVar)
    If IsNumeric(ID1) Then
        tmpVar = ID1
    ElseIf IsNumeric(ID2) Then
        tmpVar = ID2
    Else
        tmpVar = ""
    End If
'    If getMessageValues(mess, "CASSPOS") = "S" Then tmpVar = ID2
    If Len(Trim(ID2)) > 0 Then
        strTemp = strTemp & Trim(getSTKsData(mess, "ID2", getSTKsData(mess, "SEQUENCE", ""))) & "|" 'Sample ID Number
    Else
        strTemp = strTemp & Trim(tmpVar) & "|" 'Sample ID Number
    End If
    strTemp = strTemp & "" & "|" 'Rack Number
    strTemp = strTemp & "" & "|" 'Tube Position
    If InStr(1, mess, "SEQUENCE") > 0 Then
        strTemp = strTemp & getMessageValues(mess, "SEQUENCE") & "|" 'Sequence Number
    Else
        strTemp = strTemp & tmpVar & "|" 'Sequence Number
    End If
    strTemp = strTemp & getMessageValues(mess, "PID ") & "|" 'ID Information
    strTemp = strTemp & getMessageValues(mess, "BIRTH") & "|"  'Reserve 1 - Birthdate
    strTemp = strTemp & "" & "|" 'Reserve 2 - Room
    strTemp = strTemp & "" & "|" 'Reserve 3 - Age
    strTemp = strTemp & getMessageValues(mess, "SEX") & "|"  'Reserve 4 - Sex
    strTemp = strTemp & "" & "|" 'Reserve 5 - Specimen
    strTemp = strTemp & getDefinitive(mess) & "|" 'Reserve 6 - definitive
    strTemp = strTemp & "" & "|" 'Reserve 7 - Doctor
    strTemp = strTemp & "" & "|" 'Reserve 8
    If InStr(1, mess, "CONDITION") > 0 Then
        startpoint = InStr(1, mess, "CONDITION")
        tmpVar2(1) = 0: tmpVar2(2) = 0: tmpVar2(3) = 0: tmpVar2(4) = 0
        Do While startpoint > 0
            tmpVar = ""
            ctr = 1
            Do While Mid(mess, InStr(startpoint, mess, "CONDITION") + 9 + ctr, 1) <> Chr(13) And ctr <= Len(mess)
                tmpVar = tmpVar + Mid(mess, InStr(startpoint, mess, "CONDITION") + 9 + ctr, 1)
                ctr = ctr + 1
            Loop
            Select Case Trim(Format(tmpVar, ">"))
                Case "ABNORMAL WBC POP": tmpVar2(1) = "0"
                Case "ABNORMAL RBC POP": tmpVar2(2) = "0"
                Case "ABNORMAL PLT POP": tmpVar2(3) = "0"
                Case "VERIFY RETIC": tmpVar2(4) = "0"
            End Select
            startpoint = InStr(startpoint + 1, mess, "CONDITION")
        Loop
    End If
    tmpVar = tmpVar2(1) & tmpVar2(2) & tmpVar2(3) & tmpVar2(4)
    strTemp = strTemp & tmpVar & "|" 'Reserve 9
    strTemp = strTemp & "|" 'Reserve 10

    If InStr(1, mess, "SUSPECT") > 0 Then
        startpoint = InStr(1, mess, "SUSPECT")
        For ctr = 1 To 11
        varSuspect(ctr) = 0
    Next ctr
        Do While startpoint > 0
            tmpVar = ""
            ctr = 1
            Do While Mid(mess, InStr(startpoint, mess, "SUSPECT") + 7 + ctr, 1) <> Chr(13)
                tmpVar = tmpVar + Mid(mess, InStr(startpoint, mess, "SUSPECT") + 7 + ctr, 1)
                ctr = ctr + 1
            Loop
            Select Case Trim(Format(tmpVar, ">"))
                Case "BLASTS": varSuspect(1) = "1"
                Case "IMM GRANS/BANDS (1 OR 2)": varSuspect(2) = "1"
                Case "VARIANT LYMPHS": varSuspect(3) = "1"
                Case "REVIEW SLIDE": varSuspect(4) = "1"
                Case "NRBCS": varSuspect(5) = "1"
                Case "DIMORPHIC RBC POP": varSuspect(6) = "1"
                Case "MICRO RBCS/": varSuspect(7) = "1"
                Case "RBC FRAGMENTS": varSuspect(8) = "1"
                Case "RBC AGGLUTINATION": varSuspect(9) = "1"
                Case "PLATELET CLUMPS": varSuspect(10) = "1"
                Case "GIANT PLATELETS": varSuspect(11) = "1"
            End Select
            startpoint = InStr(startpoint + 1, mess, "SUSPECT")
        Loop
        tmpVar = ""
        For ctr = 1 To 11
            tmpVar = tmpVar & varSuspect(ctr)
        Next ctr
    End If
    tmpVar = ""
    If asOBI = 0 Then
        strTemp = strTemp & tmpVar 'Reserve 11
        get_OtherResultInfo = Split(strTemp, "|")
    ElseIf asOBI = 1 Then
        strTemp = strTemp & tmpVar 'Reserve 11
        get_OtherResultInfo = strTemp
    Else
        strTemp = strTemp & tmpVar 'Reserve 11
        get_OtherResultInfo = Split(strTemp, "|")
    End If
End Function

Public Function segment_OBX2(mess As String, rstExams As adodb.Recordset) As String
Dim strTemp As String
Dim strDate As String
Dim tempResult As String
Dim ctr As Integer
Dim strEndString As String
Dim rstFormat As adodb.Recordset
    If InStr(1, mess, "DATE") > 0 Then
        strDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
        If Not IsDate(strDate) Then strDate = CStr(Now)
    Else
        strDate = CStr(Now)
    End If
    strDate = Format(strDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & strDate & "|" & InstrumentID & vbCr
    strTemp = ""
    If rstExams.State = 1 Then
        If rstExams.RecordCount > 0 Then
            rstExams.MoveFirst
            For ctr = 0 To rstExams.RecordCount - 1
                Set rstFormat = myConnection.Execute("Select * from tbLabProfileExams where ProfileID = '" & DefaultProfileID & "' and InstrumentID = '" & InstrumentID & "' and ExamID = '" & rstExams.Fields("ExamID") & "'")
                If rstFormat.RecordCount > 0 Then
                    tempResult = getStrResult(1, mess, rstExams.Fields("InstExamName").Value)
                    If IsNumeric(tempResult) Then
                        strTemp = strTemp & "OBX|" & ctr & "|ST|" & rstExams.Fields("InstExamName").Value & "||" & Format(CDbl(tempResult) * rstFormat.Fields("Dilution").Value, rstFormat.Fields("DataFormat").Value) & "|" & rstExams.Fields("Unit").Value & "||" & getStrResult(2, mess, rstExams.Fields("InstExamName").Value) & strEndString
                    End If
                Else
                    tempResult = getStrResult(1, mess, rstExams.Fields("InstExamName").Value)
                    If IsNumeric(tempResult) Then
                        strTemp = strTemp & "OBX|" & ctr & "|ST|" & rstExams.Fields("InstExamName").Value & "||" & getStrResult(1, mess, rstExams.Fields("InstExamName").Value) & "|" & rstExams.Fields("Unit").Value & "||" & getStrResult(2, mess, rstExams.Fields("InstExamName").Value) & strEndString
                    End If
                End If
                If Not rstExams.EOF Then rstExams.MoveNext
            Next ctr
        End If
    End If
    Set rstFormat = Nothing
    segment_OBX2 = strTemp
End Function

Public Function segment_OBX(mess As String, rstExams As adodb.Recordset) As String
Dim strTemp As String
Dim strDate As String
Dim ctr As Integer
Dim strEndString As String
    If InStr(1, mess, "DATE") > 0 Then
        strDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
        If Not IsDate(strDate) Then strDate = CStr(Now)
    Else
        strDate = CStr(Now)
    End If
    If Year(strDate) = "1899" Then strDate = Format(Now, "mm/dd/yyyy") & " " & Format(strDate, "HH:mm:ss")
    strDate = Format(strDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & strDate & "|" & InstrumentID & vbCr
    strTemp = ""
    If rstExams.State = 1 Then
        If rstExams.RecordCount > 0 Then
            rstExams.MoveFirst
            For ctr = 0 To rstExams.RecordCount - 1
                strTemp = strTemp & "OBX|" & ctr & "|ST|" & rstExams.Fields("InstExamName").Value & "||" & getStrResult(1, mess, rstExams.Fields("InstExamName").Value) & "|" & rstExams.Fields("Unit").Value & "||" & getStrResult(2, mess, rstExams.Fields("InstExamName").Value) & strEndString
                If Not rstExams.EOF Then rstExams.MoveNext
            Next ctr
        End If
    End If
    segment_OBX = strTemp
End Function

Public Function segment_OBX_UC(mess As String, rstExams As adodb.Recordset) As String
Dim strTemp As String
Dim strDate As String
Dim ctr As Integer
Dim strEndString As String
    If InStr(1, mess, "DATE") > 0 Then
        strDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
    Else
        strDate = CStr(Now)
    End If
    strDate = Format(strDate, "YYYYMMddHHmmss")
    strEndString = "||||||" & strDate & "|" & InstrumentID & vbCr
    strTemp = ""
    If rstExams.State = 1 Then
        If rstExams.RecordCount > 0 Then
            rstExams.MoveFirst
            For ctr = 0 To rstExams.RecordCount - 1
                strTemp = strTemp & "OBX|" & ctr & "|ST|" & rstExams.Fields("InstExamName").Value & "||" & getStrResult(1, mess, rstExams.Fields("InstExamName").Value) & "|" & rstExams.Fields("Unit").Value & "||" & getStrResult(2, mess, rstExams.Fields("InstExamName").Value) & strEndString
                If Not rstExams.EOF Then rstExams.MoveNext
            Next ctr
        End If
    End If
    segment_OBX_UC = strTemp
End Function


Private Function getStrResult(mArg As Byte, mess As String, searchString As String)
Dim myValues(1 To 2) As String
Dim partString As String
Dim startpoint As Integer
Dim ctr As Integer
myValues(1) = ""
myValues(2) = ""
partString = ""
ctr = 0
startpoint = InStr(1, mess, searchString)
    If startpoint > 0 Then
        Do While (Mid(mess, startpoint + ctr, 1) <> Chr(13) And startpoint + ctr <= Len(mess))
            partString = partString + Mid(mess, startpoint + ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Trim(Replace(partString, searchString, ""))
        ctr = 1
        Do While Mid(partString, ctr, 1) <> " " And ctr <= Len(partString)
            myValues(1) = myValues(1) & Mid(partString, ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Trim(Replace(partString, myValues(1), ""))
        ctr = 1
        If Mid(partString, ctr, 1) <> " " And ctr <= Len(partString) Then
            Do While Mid(partString, ctr + 1, 1) <> " " And ctr <= Len(partString)
                myValues(2) = myValues(2) & Mid(partString, ctr, 1)
                ctr = ctr + 1
            Loop
        End If
    End If
    getStrResult = myValues(mArg)
End Function

Public Function getMessageValues(mess As String, searchString As String, Optional asInt As Boolean = False) As String
Dim partString As String
Dim startpoint As Integer
Dim ctr As Integer
partString = ""
ctr = 0
startpoint = InStr(1, mess, searchString)
    If startpoint > 0 Then
        Do While Mid(mess, startpoint + ctr, 1) <> Chr(13)
            partString = partString + Mid(mess, startpoint + ctr, 1)
            ctr = ctr + 1
        Loop
        partString = Replace(partString, searchString, "")
        partString = Trim$(Replace(partString, Chr(13), ""))
    End If
    getMessageValues = partString
    If asInt Then
        If IsNumeric(getMessageValues) Then getMessageValues = Val(getMessageValues)
    End If
End Function

Private Function getDefinitive(myMess As String) As String
Dim mFlags(1 To 38) As String
Dim tempStr As String
Dim ctr As Integer
Dim startpoint As Integer
For ctr = 1 To 38
    mFlags(ctr) = 0
Next ctr
    If InStr(1, myMess, "DEFINIT") > 0 Then
        startpoint = InStr(1, myMess, "DEFINIT")
        Do While startpoint > 0
            tempStr = ""
            ctr = 1
            Do While Mid(myMess, InStr(startpoint, myMess, "DEFINIT") + 7 + ctr, 1) <> Chr(13)
                tempStr = tempStr + Mid(myMess, InStr(startpoint, myMess, "DEFINIT") + 7 + ctr, 1)
                ctr = ctr + 1
            Loop
            Select Case Trim(Format(tempStr, ">"))
                Case "LEUKOPENIA": mFlags(1) = "1"
                Case "LEUKOCYTOSIS": mFlags(2) = "1"
                Case "NEUTROPENIA %": mFlags(3) = "1"
                Case "NEUTROPENIA #": mFlags(4) = "1"
                Case "NEUTROPHILIA %": mFlags(5) = "1"
                Case "NEUTROPHILIA #": mFlags(6) = "1"
                Case "LYMPHOPENIA %": mFlags(7) = "1"
                Case "LYMPHOPENIA #": mFlags(8) = "1"
                Case "LYMPHOCYTOSIS %": mFlags(9) = "1"
                Case "LYMPHOCYTOSIS #": mFlags(10) = "1"
                Case "MONOCYTOSIS %": mFlags(11) = "1"
                Case "MONOCYTOSIS #": mFlags(12) = "1"
                Case "EOSINOPHILIA %": mFlags(13) = "1"
                Case "EOSINOPHILIA #": mFlags(14) = "1"
                Case "BASOPHILIA %": mFlags(15) = "1"
                Case "BASOPHILIA #": mFlags(16) = "1"
                Case "ANEMIA": mFlags(17) = "1"
                Case "1+ ANISOCYTOSIS": mFlags(18) = "1"
                Case "2+ ANISOCYTOSIS ": mFlags(19) = "1"
                Case "3+ ANISOCYTOSIS": mFlags(20) = "1"
                Case "1+ MICROCYTOSIS": mFlags(21) = "1"
                Case "2+ MICROCYTOSIS": mFlags(22) = "1"
                Case "3+ MICROCYTOSIS": mFlags(23) = "1"
                Case "1+ MACROCYTOSIS": mFlags(24) = "1"
                Case "2+ MACROCYTOSIS": mFlags(25) = "1"
                Case "3+ MACROCYTOSIS": mFlags(26) = "1"
                Case "1+ HYPOCHROMIA": mFlags(27) = "1"
                Case "2+ HYPOCHROMIA": mFlags(28) = "1"
                Case "3+ HYPOCHROMIA": mFlags(29) = "1"
                Case "1+ POIKILOCYTOSIS": mFlags(30) = "1"
                Case "2+ POIKILOCYTOSIS": mFlags(31) = "1"
                Case "3+ POIKILOCYTOSIS": mFlags(32) = "1"
                Case "ERYTHROCYTOSIS": mFlags(33) = "1"
                Case "PANCYTOPENIA": mFlags(34) = "1"
                Case "THROMBOCYTOPENIA": mFlags(35) = "1"
                Case "THROMBOCYTOSIS": mFlags(36) = "1"
                Case "SMALL PLATELETS": mFlags(37) = "1"
                Case "LARGE PLATELETS": mFlags(38) = "1"
            End Select
            startpoint = InStr(startpoint + 1, myMess, "DEFINIT")
        Loop
        tempStr = ""
    End If
    For ctr = 1 To 38
        tempStr = tempStr & mFlags(ctr)
    Next ctr
    getDefinitive = tempStr
End Function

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
Select Case myDTdef
    Case 1
        formatDT = Format$(tempDate, "mmmm dd, yyyy")
    Case 2
        formatDT = Format(tempTime, "h:mm:ss AMPM")
    Case 3
        formatDT = Format(tempDate, "mmmm dd, yyyy") & " " & Format(tempTime, "h:mm:ss AMPM")
End Select
End Function

Public Function getStringData(mess As String, searchTag As String, DefaultValue As String, Optional colCount As Byte = 1) As String
Dim tempStr As String
Dim tempColCount As Integer
Dim StartCount As Long
Dim foundData As Boolean
Dim dataEnd As Boolean
foundData = False
dataEnd = False
tempStr = ""
tempColCount = 0
If IsNumeric(colCount) = False Then colCount = 1
StartCount = InStr(1, mess, searchTag)
If StartCount > 0 Then
    StartCount = StartCount + Len(searchTag)
    Do While tempColCount <> colCount And StartCount <= Len(mess)
        Do While (foundData = False Or dataEnd = False)
            If dataEnd = False Then tempStr = tempStr & Mid(mess, StartCount, 1)
            If foundData = True Then
                If Mid(mess, StartCount, 1) = " " Or Mid(mess, StartCount, 1) = vbCrLf Or Mid(mess, StartCount, 1) = vbCr Or StartCount >= Len(mess) Then dataEnd = True
            Else
                If Len(Trim(Mid(mess, StartCount, 1))) > 0 Then
                    foundData = True
                Else
                    If StartCount = Len(mess) Then
                        foundData = True
                        dataEnd = True
                    End If
                End If
            End If
            StartCount = StartCount + 1
        Loop
        tempColCount = tempColCount + 1
        If tempColCount <> colCount Then
            tempStr = ""
            foundData = False
            dataEnd = False
        Else
            tempStr = Trim(tempStr)
        End If
    Loop
Else
    tempStr = DefaultValue
End If
If Len(Trim(tempStr)) = 0 Then tempStr = DefaultValue
getStringData = tempStr
End Function

Public Function DisplayResult2Text(msgHL7format As String, OtherInfo As Variant) As String
Dim ctr1 As Integer
Dim counter As Integer
Dim myResults As Variant
Dim myResults2 As Variant
Dim tempStr As String
Dim strSql As String
On Error GoTo errFound
myResults = Split(msgHL7format, vbCr)
counter = UBound(myResults) - 1
DisplayResult2Text = DisplayResult2Text & "Exam          Result        Unit         " & vbCrLf
DisplayResult2Text = DisplayResult2Text & "------------- ------------- -------------" & vbCrLf
For ctr1 = 0 To counter
    myResults2 = Split(myResults(ctr1), "|")
    DisplayResult2Text = DisplayResult2Text _
            & myResults2(3) & String(14 - Len(myResults2(3)), " ") _
            & myResults2(5) & String(14 - Len(myResults2(5)), " ") _
            & myResults2(6) & String(14 - Len(myResults2(6)), " ") & vbCrLf
            '& myResults2(8) & vbCrLf
            '& myMsgDef.get_Abnormalflags(Val(myResults2(8))) & vbCrLf
Next ctr1
tempStr = "Sample Number: " & OtherInfo(3) & vbCrLf & _
            "Resultdate:" & formatDT(myResults2(14), 1) & vbCrLf
DisplayResult2Text = tempStr & DisplayResult2Text & String(41, "-") & vbCrLf
errFound:
    If Err.Number <> 0 Then DisplayResult2Text = "Conversion Error..."
End Function

Public Function getSTKsData(mess As String, searchTag As String, DefaultValue As String, Optional colCount As Byte = 1) As String
Dim tempStr As String
Dim tempColCount As Integer
Dim StartCount As Long
Dim foundData As Boolean
Dim dataEnd As Boolean
foundData = False
dataEnd = False
tempStr = ""
tempColCount = 0
If IsNumeric(colCount) = False Then colCount = 1
StartCount = InStr(1, mess, searchTag)
If StartCount > 0 Then
    StartCount = StartCount + Len(searchTag)
    Do While tempColCount <> colCount And StartCount <= Len(mess)
        Do While (foundData = False Or dataEnd = False)
            If dataEnd = False Then tempStr = tempStr & Mid(mess, StartCount, 1)
            If foundData = True Then
                If Mid(mess, StartCount, 1) = " " Or Mid(mess, StartCount, 1) = vbCrLf Or Mid(mess, StartCount, 1) = vbCr Or StartCount >= Len(mess) Then dataEnd = True
            Else
                If Len(Trim(Mid(mess, StartCount, 1))) > 0 Then
                    foundData = True
                Else
                    If StartCount = Len(mess) Then
                        foundData = True
                        dataEnd = True
                    End If
                End If
            End If
            StartCount = StartCount + 1
        Loop
        tempColCount = tempColCount + 1
        If tempColCount <> colCount Then
            tempStr = ""
            foundData = False
            dataEnd = False
        Else
            tempStr = Trim(tempStr)
        End If
    Loop
Else
    tempStr = DefaultValue
End If
If Len(Trim(tempStr)) = 0 Then tempStr = DefaultValue
getSTKsData = tempStr
End Function

Public Function ScalePictureBoxImage(oSrcPic As MDIForm) As Boolean
Dim lDesktopHwnd As Long
Dim lDesktopDC As Long
Dim lTempDC As Long
Dim lPrevDIB As Long
Dim bIsAutoDraw As Boolean
Dim lPrevStretchBltMode As Long
Dim SrcX As Long
Dim SrcY As Long
Dim destX As Long
Dim destY As Long

If (oSrcPic.Picture = 0) Then Exit Function 'No picture to stretch!
'Get a handle to the desktop's DC and create a temporary DC
lDesktopHwnd = GetDesktopWindow()
lDesktopDC = GetDC(lDesktopHwnd)
lTempDC = CreateCompatibleDC(lDesktopDC)
ReleaseDC lDesktopHwnd, lDesktopDC
    If lTempDC Then
    ' Copy the PictureBox's Picture to the DC we created
        lPrevDIB = SelectObject(lTempDC, oSrcPic.Picture.handle)
        If lPrevDIB Then
            With oSrcPic
            ' Calculate the source and destination sizes
                SrcX = .ScaleX(.Picture.Width, vbHimetric, vbPixels)
                SrcY = .ScaleY(.Picture.Height, vbHimetric, vbPixels)
                destX = .ScaleX(.ScaleWidth, .ScaleMode, vbPixels)
                destY = .ScaleY(.ScaleHeight, .ScaleMode, vbPixels)
                ' Store the current AutoRedraw setting and change it to true
                bIsAutoDraw = .AutoRedraw
                .AutoRedraw = True
                ' This helps avoid destruction of the image
                lPrevStretchBltMode = SetStretchBltMode(.hdc, COLORONCOLOR)
                ' Copy the image from the temporary DC to the PictureBox using the
                ' new size
                StretchBlt .hdc, 0, 0, destX, destY, lTempDC, 0, 0, SrcX, SrcY, vbSrcCopy
                ' Reset the StretchBlt mode
                SetStretchBltMode .hdc, lPrevStretchBltMode
                ' Dump the DC we created by replacing it with the original
                SelectObject lTempDC, lPrevDIB
                ' Refresh the picture box
                .Refresh
                ' Reset the AutoRedraw
                .AutoRedraw = bIsAutoDraw
            End With
            ' Clean up
            DeleteDC lTempDC
            ' Pass back a value indicating everything is ok
            ScalePictureBoxImage = True
            ' Jump out so we don't pass back the False value at
            ' the end of the function
            Exit Function
        Else
        ' We got a DC but no DIB so clean it up
        DeleteDC lTempDC
        End If
    End If
    ' If either of the If..Then evaluate to False, we'll end up here
    ScalePictureBoxImage = False
End Function

'Public Function InitCommonControlsVB() As Boolean
'   On Error Resume Next
'   Dim iccex As tagInitCommonControlsEx
'   ' Ensure CC available:
'   With iccex
'       .lngSize = LenB(iccex)
'       .lngICC = ICC_USEREX_CLASSES
'   End With
'   InitCommonControlsEx iccex
'   InitCommonControlsVB = (Err.Number = 0)
'   On Error GoTo 0
'End Function

Public Sub setButtons(mConnect As Boolean, mDisconnect As Boolean, _
    mLabexam As Boolean, mCommunication As Boolean, mConnection As Boolean)
With mdiMain
    .mnuConnect.Enabled = mConnect
    .mnuSendReceive.Enabled = mConnect
    .mnuSendID.Enabled = mConnect
    .tbrMain.Buttons("Connect").Enabled = mConnect
    .mnuDisconnect.Enabled = mDisconnect
    .tbrMain.Buttons("Disconnect").Enabled = mDisconnect
    .mnuComSet.Enabled = mCommunication
    .tbrMain.Buttons("Communication").Enabled = mCommunication
    .mnuConSet.Enabled = mConnection
    .mnuLabExam.Enabled = mLabexam
    .tbrMain.Buttons("Lab Exams").Enabled = mLabexam
End With
If Len(Trim(UserRights)) > 0 Then
    setUserRights UserRights
End If
End Sub

Public Sub LinkTable(psTable As String, psFromPath As String, _
  psToPath As String, Optional newName As String = "", Optional mPassword As String = "")
Dim cat As ADOX.Catalog
Dim tbl As ADOX.Table
Dim sShortPath As String
Dim ctr As Integer
Dim tbFound As Boolean
On Error GoTo errFound
    'get short path name of the source database
    sShortPath = Space(255)
    Call GetShortPathName(psFromPath, sShortPath, 255)
    sShortPath = Trim$(sShortPath)
    sShortPath = Left$(sShortPath, Len(sShortPath) - 1)
    tbFound = False
    
    Set cat = New ADOX.Catalog
    Set cat.ActiveConnection = myConnection
    
    'link table
    Set tbl = New ADOX.Table
    With tbl
         If Len(Trim(newName)) > 0 Then
            .Name = newName
         Else
            .Name = psTable
         End If
         Set .ParentCatalog = cat
         .Properties("Jet OLEDB:Create Link") = True
         .Properties("Jet OLEDB:Link Datasource") = sShortPath
         .Properties("Jet OLEDB:Remote Table Name") = psTable
         If Len(Trim(mPassword)) > 0 Then
            .Properties("Jet OLEDB:Link Provider String") = ";Pwd=" & mPassword
         Else
            If Len(Trim(DBPassword)) > 0 Then .Properties("Jet OLEDB:Link Provider String") = ";Pwd=" & DBPassword
         End If
         For ctr = 0 To cat.Tables.Count - 1
            If Format(cat.Tables(ctr).Name, ">") = Format(.Name, ">") Then
                tbFound = True
                Exit For
            Else
                tbFound = False
            End If
         Next ctr
         If tbFound Then cat.Tables.Delete .Name
         cat.Tables.Append tbl
    End With
    Set tbl = Nothing
    Set cat = Nothing
errFound:
    If Err.Number = -2147217860 Then
        MsgBox "Table: " & psTable & " not found. Press OK to continue", vbOKOnly, "Error"
        Resume Next
    ElseIf Err.Number <> 0 Then
        MsgBox "Error: " & Err.Description, vbOKOnly + vbExclamation, "Error"
    End If
End Sub

Public Sub FixLink(mDataLocation As String, Optional Check As Boolean = True)
Dim TempLocation As String
TempLocation = Replace(Format(mDataLocation, ">"), "LABORATORY.MDB", "")
If Check Then
    If GetSetting("LMS", "DataLocation", "LastPath", "") <> TempLocation Then
        LinkTable "tbPatientMaster", TempLocation & "LabPatientData.mdb", mDataLocation
        LinkTable "tbPatientValues", TempLocation & "LabPatientValues.mdb", mDataLocation
        LinkTable "tbLabInstrumentResults", TempLocation & "InstrumentResults.mdb", mDataLocation
        LinkTable "tbLabInstrumentQC", TempLocation & "InstrumentResults.mdb", mDataLocation
        LinkTable "LabUnprocessed", TempLocation & "LabBuffer.mdb", mDataLocation
        LinkTable "LabTempPrint", TempLocation & "LabBuffer.mdb", mDataLocation
        LinkTable "tbLabInstrumentRValues", TempLocation & "InstrumentRValues.mdb", mDataLocation
        LinkTable "tbLabRequest", TempLocation & "LabRequestBuffer.mdb", mDataLocation
        LinkTable "tbLabRequestForm", TempLocation & "LabRequestForm.mdb", mDataLocation
        SaveSetting "LMS", "DataLocation", "LastPath", TempLocation
    End If
Else
    LinkTable "tbPatientMaster", TempLocation & "LabPatientData.mdb", mDataLocation
    LinkTable "tbPatientValues", TempLocation & "LabPatientValues.mdb", mDataLocation
    LinkTable "tbLabInstrumentQC", TempLocation & "InstrumentResults.mdb", mDataLocation
    LinkTable "LabUnprocessed", TempLocation & "LabBuffer.mdb", mDataLocation
    LinkTable "LabTempPrint", TempLocation & "LabBuffer.mdb", mDataLocation
    LinkTable "tbLabInstrumentRValues", TempLocation & "InstrumentRValues.mdb", mDataLocation
    LinkTable "tbLabInstrumentResults", TempLocation & "InstrumentResults.mdb", mDataLocation
    LinkTable "tbLabRequest", TempLocation & "LabRequestBuffer.mdb", mDataLocation
    LinkTable "tbLabRequestForm", TempLocation & "LabRequestForm.mdb", mDataLocation
    SaveSetting "LMS", "DataLocation", "LastPath", TempLocation
End If
End Sub

Public Sub setResultReport()
    RPTName = GetSetting("HostForms2_SA", "Settings", "ReportForm", "")
End Sub

Public Sub setHostForms()
On Error GoTo errFound
Dim initform As String
    frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
    frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
    frmSplash.lblStatus.Caption = "Initializing HostForms2_SA..."
    DoEvents
    initform = "HostForms2_SA.dll"
    Set HostSA = CreateObject("HostForms2_SA.ClassForms")
    If Len(HostSA.wInitError) > 0 Then
        frmSplash.ShowWait HostSA.wInitError
    End If
    HostSA.wDBServerType = DBServerType
    HostSA.wDBUserName = DBUserName
    HostSA.wDBPassword = DBPassword
    HostSA.wDBDatabase = DBDatabase
    HostSA.wDBSchema = DBSchema
    HostSA.wDBServer = DBServer
    HostSA.wDBProvider = DBProvider
    HostSA.wDBSSPI = DBSSPI
    HostSA.wDBConnectionString = DBConnectionString
    HostSA.wConnection = myConnection
    HostSA.wInstrumentID = InstrumentID
    HostSA.wRPTname = RPTName
    HostSA.wSectionCode = SectionCode
    enableComputationSettings
errFound:
    If Err.Number = 429 Then
        frmSplash.ShowWait "Unable to Initialize " & initform & "...."
        DoEvents
    Else
        Resume Next
    End If
End Sub

Private Sub enableComputationSettings()
On Error Resume Next    'an older HostForms2_SA.dll does not have it
    HostSA.wComputationSettings = True
End Sub

Public Sub setHostFormsRE()
Dim tempObj As Object
On Error GoTo errFound
Dim initform As String
    If WorkStationID <> "<NONE>" Then
        frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
        frmSplash.lblStatus.Caption = "Checking Search Codes..."
        DoEvents
        initform = "SearchCodes.dll"
        Set tempObj = CreateObject("SearchCodes.ClassSearch")
        Set tempObj = Nothing
        frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
        frmSplash.lblStatus.Caption = "Initializing BCSET..."
        DoEvents
        initform = "BCSET.dll"
        Set BarCode = CreateObject("BCSET.Barcode")
        frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + 1
        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
        frmSplash.lblStatus.Caption = "Initializing HostForms_RE..."
        DoEvents
        If Not HostSA Is Nothing Then HostSA.wWorkStationID = Val(WorkStationID)
        initform = "HostForms_RE.dll"
        Set HostRE = CreateObject("HostForms_RE.ClassForms")
        If Not HostRE Is Nothing Then
            HostRE.wInstrumentID = InstrumentID
            HostRE.wConnection = myConnection
            HostRE.setWorkStationID = Val(WorkStationID)
            HostRE.wSectionName = SectionCode
            If Not HostSA Is Nothing Then HostSA.wHostRE = HostRE
        End If
        
    End If
errFound:
    If Err.Number = 429 Then
        'MsgBox "Unable to Initialize " & initform & "....", vbOKOnly + vbInformation, "Host Forms RE"
        frmSplash.ShowWait "Unable to Initialize " & initform & "...."
        Err.Clear
        Resume Next
    ElseIf Err.Number <> 0 Then
        'MsgBox Err.Number & ": " & Err.Description
        frmSplash.ShowWait Err.Number & ": " & Err.Description
        Err.Clear
        Resume Next
    End If
End Sub

'Public Function showBackupList() As String
'    strBackupPath = ""
'    frmBackupList.Show 1
'    showBackupList = strBackupPath
'End Function

Private Function checkResultString() As Boolean
Dim rstTemp As adodb.Recordset
On Error GoTo errFound
Set rstTemp = myConnection.Execute("select top 1 * from tbLabInstrumentResults")
If rstTemp.Fields("Result").Type = 202 Then
    checkResultString = True
Else
    checkResultString = False
End If
errFound:
If Err.Number = -2147467259 Then
    FixLink DBDatabase, False
    Resume
End If
End Function

Public Sub setFormColors(MyForm As Form)
Dim ctr As Integer
On Error Resume Next
    MyForm.BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    MyForm.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    MyForm.fraTitle.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    MyForm.lblTitle.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    MyForm.mAccent.BackColor = GetSetting("LMS", "FormColors", "Accent", &H271A01)
    For ctr = 0 To MyForm.fraBody.UBound
        MyForm.fraBody(ctr).BackColor = GetSetting("LMS", "FormColors", "BodyFrame", &H6B4B01)
    Next ctr
'    MyForm.lblStatus.ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    MyForm.lblStatus.BackColor = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    MyForm.lblStatus.ForeColor = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
    For ctr = 0 To MyForm.lblText.UBound
        MyForm.lblText(ctr).ForeColor = GetSetting("LMS", "FormColors", "BodyText", &HFFFFFF)
    Next ctr
    MyForm.msfgResult.BackColorFixed = GetSetting("LMS", "FormColors", "TitleBar", &HA66B2B)
    MyForm.msfgResult.ForeColorFixed = GetSetting("LMS", "FormColors", "TitleText", &HFFFFFF)
End Sub

Public Function GenerateResultID(myStringValue As String) As String
Dim strTemp As String
Dim rstNewID As adodb.Recordset
strTemp = ""
Set rstNewID = myConnection.Execute("select newid() as NewResultID")
If rstNewID.RecordCount > 0 Then
    rstNewID.MoveFirst
    strTemp = rstNewID.Fields("NewResultID").Value
    MsgBox Len(strTemp)
Else
    strTemp = Blowfish.EncryptString(myStringValue, myKey, True)
    strTemp = Left(strTemp, 50)
End If
GenerateResultID = strTemp
End Function


Public Function WinVersion() As String
Dim OSInfo As OSVERSIONINFO
Dim retvalue As Integer
  
OSInfo.dwOSVersionInfoSize = 148
OSInfo.szCSDVersion = Space$(128)
retvalue = GetVersionExA(OSInfo)
  
With OSInfo
     Select Case .dwPlatformId
         Case VER_PLATFORM_WIN32s           ' Win32s on Windows 3.1
              WinVersion = "Windows 3.1"
               
         Case VER_PLATFORM_WIN32_WINDOWS    ' Windows 95, Windows 98,
              Select Case .dwMinorVersion   ' or Windows Me
                  Case 0
                      WinVersion = "Windows 95"
                  Case 10
                      If (OSInfo.dwBuildNumber And &HFFFF&) = 2222 Then
                          WinVersion = "Windows 98SE"
                      Else
                          WinVersion = "Windows 98"
                      End If
                  Case 90
                      WinVersion = "Windows Me"
              End Select
     
         Case VER_PLATFORM_WIN32_NT         ' Windows NT, Windows 2000, Windows XP,
              Select Case .dwMajorVersion   ' or Windows Server 2003 family.
                  Case 3
                      WinVersion = "Windows NT 3.51"
                  Case 4
                      WinVersion = "Windows NT 4.0"
                  Case 5
                      Select Case .dwMinorVersion
                          Case 0
                              WinVersion = "Windows 2000"
                          Case 1
                              WinVersion = "Windows XP"
                          Case 2
                              WinVersion = "Windows Server 2003"
                      End Select
                    Case 6
                      Select Case .dwMinorVersion
                          Case 0
                              WinVersion = "Windows Vista"
                          Case 1
                              WinVersion = "Windows 7"
                          Case 2
                              WinVersion = "Windows 8"
                          Case 3
                              WinVersion = "Windows 8.1"
                      End Select
                    Case 10
                        WinVersion = "Windows 10"
              End Select
         Case Else
              WinVersion = "Failed"
     End Select
             
End With
End Function

Public Function WorkstationOS() As String
'Windows 11 also reports version 10.0, and compatibility mode hides the real version, so ask WMI for the build
Dim mOS As Object
WorkstationOS = WinVersion
On Error Resume Next
For Each mOS In GetObject("winmgmts:\\.\root\cimv2").ExecQuery("Select BuildNumber, ProductType from Win32_OperatingSystem")
    If mOS.ProductType = 1 Then
        If Val(mOS.BuildNumber) >= 22000 Then
            WorkstationOS = "Windows 11"
        ElseIf Val(mOS.BuildNumber) >= 10240 Then
            WorkstationOS = "Windows 10"
        End If
    End If
Next mOS
End Function

Public Function GetSpecialFolderPath(ByVal folder_number As Long) As String
Dim Path As String

    Path = Space$(MAX_PATH)
    If SHGetSpecialFolderPath(721092, Path, _
        folder_number, False) _
    Then
        GetSpecialFolderPath = Left$(Path, InStr(Path, Chr$(0)))
    Else
        GetSpecialFolderPath = "???"
    End If
End Function

Function Mod43(C39 As String) As String
Dim I, total As Integer
  For I = 1 To Len(C39)
    total = InStr(charSet, Mid(C39, I, 1)) - 1 + total
  Next I
  Mod43 = C39 & Mid$(charSet, (total Mod 43 + 1), 1)
End Function

'--------------------------------------------
'HL7 Segments
'--------------------------------------------

Public Function HL7_MSH(mess As String) As String
Dim strTemp As String
Dim strDate As String
If InStr(1, mess, "DATE") > 0 Then
    strDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
    If Not IsDate(strDate) Then strDate = CStr(Now)
Else
    strDate = CStr(Now)
End If
strDate = (DateDiff("d", Format(strDate, "mm/dd/yyyy"), "1/1/" & Format(strDate, "yyyy")) * -1) + 1 & "-" & Format(strDate, "YYHHNNss")
strTemp = ""
strTemp = "MSH" & "|" & GetSetting("LMS", "HL7 Settings", "Encoding Characters", "^~\&") & "|" & GetSetting("LMS", "HL7 Settings", "Receiving Application", "MDMPI") & _
    "||" & GetSetting("LMS", "HL7 Settings", "Sending Application", "LMSv" & App.Major) & "||" & Format(Now, "YYYYMMDDHHnnss") & "||ORU^R01|" & strDate & "|P|" & GetSetting("LMS", "HL7 Settings", "HL7 Version", "2.5.1")
    HL7_MSH = strTemp
End Function

Public Function HL7_PID(mess As String, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim tempPatientName, LastName, FirstName, bDate As String
Dim Temp() As String
strTemp = ""
tempPatientName = Trim(Format(getMessageValues(mess, "ID2"), ">"))
If InStr(1, tempPatientName, ",") > 0 Then
    Temp = Split(tempPatientName, ",")
    LastName = Trim(Temp(0))
    FirstName = Trim(Temp(1))
ElseIf InStr(1, tempPatientName, " ") > 0 Then
    Temp = Split(tempPatientName, " ")
    LastName = Trim(Temp(1))
    FirstName = Trim(Temp(0))
Else
    LastName = tempPatientName
    FirstName = ""
End If
bDate = Trim(Format(getMessageValues(mess, "BIRTH"), ">"))
If IsDate(bDate) Then bDate = Format(bDate, "YYYYMMDD") Else bDate = ""
strTemp = "PID|||" & Trim(Format(getMessageValues(mess, "ID1"), ">")) & "^^^^PIN||" & LastName & "^" & FirstName & "^^^^^^^^^^^" & _
"||" & bDate & "|" & Trim(Format(getMessageValues(mess, "SEX"), ">"))
If Len(Trim(HL7Request)) = 0 Then HL7_PID = strTemp Else HL7_PID = HL7Request
End Function

Public Function HL7_ORC(mess As String, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
If Len(Trim(HL7Request)) > 0 Then
    If InStr(1, HL7Request, vbCrLf) > 0 Then
        arrTemp2 = Split(HL7Request, vbCrLf)
        strTemp = ""
        For ctr = 0 To UBound(arrTemp2)
            arrTemp = Split(arrTemp2(ctr), "|")
            If ctr = 0 Then
                strTemp = "ORC|RE||" & arrTemp(3) & "|" & arrTemp(4) & "|" & "CM" & "||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||" & arrTemp(15)
            ElseIf ctr > 0 Then
                strTemp = strTemp & vbCrLf & "ORC|RE||" & arrTemp(3) & "|" & arrTemp(4) & "|" & "CM" & "||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||" & arrTemp(15)
            End If
        Next ctr
    Else
        arrTemp = Split(HL7Request, "|")
        strTemp = ""
        strTemp = "ORC|RE||" & arrTemp(3) & "|" & arrTemp(4) & "|" & "CM" & "||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||" & arrTemp(15)
    End If
Else
    strTemp = ""
    strTemp = "ORC|RE||" & Trim(Format(getMessageValues(mess, "SEQUENCE"), ">")) & "||CM||||" & Format(Now, "YYYYMMDDHHnnss") & "|" & "" & "|||||"
End If
HL7_ORC = strTemp
End Function

Public Function HL7_OBR(mess As String, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim StartDate, EndDate As String
Dim strDate As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim ctr As Integer
If InStr(1, mess, "DATE") > 0 Then
    strDate = Mid(mess, InStr(1, mess, "DATE") + 5, 8) & " " & Mid(mess, InStr(1, mess, "TIME") + 5, 8)
    If Not IsDate(strDate) Then strDate = CStr(Now)
Else
    strDate = CStr(Now)
End If
strDate = (DateDiff("d", Format(strDate, "mm/dd/yyyy"), "1/1/" & Format(strDate, "yyyy")) * -1) + 1 & "-" & Format(strDate, "YYHHNNss")
If Len(Trim(HL7Request)) > 0 Then
    If InStr(1, HL7Request, vbCrLf) > 0 Then
        arrTemp2 = Split(HL7Request, vbCrLf)
        strTemp = ""
        For ctr = 0 To UBound(arrTemp2)
            arrTemp = Split(arrTemp2(ctr), "|")
            StartDate = Trim(Format(getMessageValues(mess, "ED"), ">")) & " " & Trim(Format(getMessageValues(mess, "ET"), ">"))
            EndDate = Trim(Format(getMessageValues(mess, "DATE"), ">")) & " " & Trim(Format(getMessageValues(mess, "TIME"), ">"))
            If IsDate(StartDate) Then StartDate = Format(StartDate, "YYYYMMDDHHnnss") Else StartDate = ""
            If IsDate(EndDate) Then EndDate = Format(EndDate, "YYYYMMDDHHnnss") Else EndDate = ""
            If ctr = 0 Then
                strTemp = "OBR|1|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|||" & StartDate & "|" & EndDate & "||||||" & arrTemp(14) & "|||||||||||||" & arrTemp(27)
            Else
                strTemp = strTemp & vbCrLf & "OBR|" & ctr + 1 & "|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|||" & StartDate & "|" & EndDate & "||||||" & arrTemp(14) & "|||||||||||||" & arrTemp(27)
            End If
        Next ctr
    Else
        arrTemp = Split(HL7Request, "|")
        strTemp = ""
        StartDate = Trim(Format(getMessageValues(mess, "ED"), ">")) & " " & Trim(Format(getMessageValues(mess, "ET"), ">"))
        EndDate = Trim(Format(getMessageValues(mess, "DATE"), ">")) & " " & Trim(Format(getMessageValues(mess, "TIME"), ">"))
        If IsDate(StartDate) Then StartDate = Format(StartDate, "YYYYMMDDHHnnss") Else StartDate = ""
        If IsDate(EndDate) Then EndDate = Format(EndDate, "YYYYMMDDHHnnss") Else EndDate = ""
        strTemp = "OBR|1|" & arrTemp(2) & "|" & arrTemp(3) & "|" & arrTemp(4) & "|||" & StartDate & "|" & EndDate & "||||||" & arrTemp(14) & "|||||||||||||" & arrTemp(27)
    End If
Else
    strTemp = ""
    StartDate = Trim(Format(getMessageValues(mess, "ED"), ">")) & " " & Trim(Format(getMessageValues(mess, "ET"), ">"))
    EndDate = Trim(Format(getMessageValues(mess, "DATE"), ">")) & " " & Trim(Format(getMessageValues(mess, "TIME"), ">"))
    If IsDate(StartDate) Then StartDate = Format(StartDate, "YYYYMMDDHHnnss") Else StartDate = ""
    If IsDate(EndDate) Then EndDate = Format(EndDate, "YYYYMMDDHHnnss") Else EndDate = ""
    strTemp = "OBR|1||" & strDate & "||||" & StartDate & "|" & EndDate & "||||||" & StartDate & "|||||||||||||^^^^^R"
End If
HL7_OBR = strTemp
End Function

Public Function HL7_OBX(mess As String, rstExams As adodb.Recordset, Optional HL7Request As String = "") As String
Dim strTemp As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim strEndString As String
Dim arrTemp() As String
Dim arrTemp2() As String
Dim arrTemp3() As String
Dim arrNValues() As String
Dim mValues As String
mValues = ""
Dim rstTemp As adodb.Recordset
    strEndString = "|||F" & vbCrLf
    strTemp = ""
    If InStr(1, HL7Request, vbCrLf) > 0 Then
        arrTemp3 = Split(HL7Request, vbCrLf)
        For ctr2 = 0 To UBound(arrTemp3)
            If Len(Trim(arrTemp3(ctr2))) > 0 Then
                arrTemp = Split(arrTemp3(ctr2), "|")
                arrTemp2 = Split(arrTemp(4), "^")
                Set rstTemp = myConnection.Execute("select a.InstrumentID, a.ProfileName, b.ExamID, b.SortNum, c.InstExamName, c.DisplayName, c.Unit, c.HisExamCode, c.ExamNotes from tbLabProfiles a , tbLabProfileExams b, tbCoLabExam c where a.ProfileID = b.ProfileID " & _
                                "and a.InstrumentID = '" & InstrumentID & "' and a.InstrumentID = b.InstrumentID and c.InstrumentID = a.InstrumentID and c.ExamID = b.ExamID and a.ProfileName = '" & arrTemp2(0) & "' order by b.SortNum")
            End If
            If rstTemp.RecordCount > 0 Then
                rstTemp.MoveFirst
                For ctr = 0 To rstTemp.RecordCount - 1
                    If Len(Trim(rstTemp.Fields("ExamNotes").Value) & "") > 0 Then
                        If InStr(1, Trim(rstTemp.Fields("ExamNotes").Value), "|") Then
                            arrNValues = Split(Trim(rstTemp.Fields("ExamNotes").Value), "|")
                            If Trim(getStrResult(1, mess, "SEX")) = "M" Then
                                mValues = arrNValues(0)
                            ElseIf Trim(getStrResult(1, mess, "SEX")) = "F" Then
                                mValues = arrNValues(1)
                            Else
                                mValues = ""
                            End If
                        Else
                            mValues = Trim(rstTemp.Fields("ExamNotes").Value)
                        End If
                    Else
                        mValues = ""
                    End If
                    strTemp = strTemp & "OBX|" & ctr + 1 & "|ST|" & rstTemp.Fields("HisExamCode").Value & "^" & rstTemp.Fields("DisplayName").Value & "||" & getStrResult(1, mess, rstTemp.Fields("InstExamName").Value) & "|" & rstTemp.Fields("Unit").Value & "|" & mValues & "|" & Replace(getStrResult(2, mess, rstTemp.Fields("InstExamName").Value), Chr(160), "") & strEndString
                    If Not rstTemp.EOF Then rstTemp.MoveNext
                Next ctr
                strTemp = strTemp & "<SP>"
            Else
                If rstExams.State = 1 Then
                    If rstExams.RecordCount > 0 Then
                        rstExams.MoveFirst
                        For ctr = 0 To rstExams.RecordCount - 1
                            strTemp = strTemp & "OBX|" & ctr + 1 & "|ST|" & rstExams.Fields("HisExamCode").Value & "^" & rstExams.Fields("DisplayName").Value & "||" & getStrResult(1, mess, rstExams.Fields("InstExamName").Value) & "|" & rstExams.Fields("Unit").Value & "|" & mValues & "|" & Replace(getStrResult(2, mess, rstExams.Fields("InstExamName").Value), Chr(160), "") & strEndString
                            If Not rstExams.EOF Then rstExams.MoveNext
                        Next ctr
                        strTemp = strTemp & "<SP>"
                    End If
                End If
            End If
        Next ctr2
    Else
        If Len(Trim(HL7Request)) > 0 Then
            arrTemp = Split(HL7Request, "|")
            arrTemp2 = Split(arrTemp(4), "^")
            Set rstTemp = myConnection.Execute("select a.InstrumentID, a.ProfileName, b.ExamID, b.SortNum, c.InstExamName, c.DisplayName, c.Unit, c.HisExamCode, c.ExamNotes from tbLabProfiles a , tbLabProfileExams b, tbCoLabExam c where a.ProfileID = b.ProfileID " & _
                            "and a.InstrumentID = '" & InstrumentID & "' and a.InstrumentID = b.InstrumentID and c.InstrumentID = a.InstrumentID and c.ExamID = b.ExamID and a.ProfileName = '" & arrTemp2(0) & "' order by b.SortNum")
        End If
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            For ctr = 0 To rstTemp.RecordCount - 1
                If Len(Trim(rstTemp.Fields("ExamNotes").Value) & "") > 0 Then
                    If InStr(1, Trim(rstTemp.Fields("ExamNotes").Value), "|") Then
                        arrNValues = Split(Trim(rstTemp.Fields("ExamNotes").Value), "|")
                        If Trim(getStrResult(1, mess, "SEX")) = "M" Then
                            mValues = arrNValues(0)
                        ElseIf Trim(getStrResult(1, mess, "SEX")) = "F" Then
                            mValues = arrNValues(1)
                        Else
                            mValues = ""
                        End If
                    Else
                        mValues = Trim(rstTemp.Fields("ExamNotes").Value)
                    End If
                Else
                    mValues = ""
                End If
                strTemp = strTemp & "OBX|" & ctr + 1 & "|ST|" & rstTemp.Fields("HisExamCode").Value & "^" & rstTemp.Fields("DisplayName").Value & "||" & getStrResult(1, mess, rstTemp.Fields("InstExamName").Value) & "|" & rstTemp.Fields("Unit").Value & "|" & mValues & "|" & Replace(getStrResult(2, mess, rstTemp.Fields("InstExamName").Value), Chr(160), "") & strEndString
                If Not rstTemp.EOF Then rstTemp.MoveNext
            Next ctr
        Else
            If rstExams.State = 1 Then
                If rstExams.RecordCount > 0 Then
                    rstExams.MoveFirst
                    For ctr = 0 To rstExams.RecordCount - 1
                        strTemp = strTemp & "OBX|" & ctr + 1 & "|ST|" & rstExams.Fields("HisExamCode").Value & "^" & rstExams.Fields("DisplayName").Value & "||" & getStrResult(1, mess, rstExams.Fields("InstExamName").Value) & "|" & rstExams.Fields("Unit").Value & "|" & mValues & "|" & Replace(getStrResult(2, mess, rstExams.Fields("InstExamName").Value), Chr(160), "") & strEndString
                        If Not rstExams.EOF Then rstExams.MoveNext
                    Next ctr
                End If
            End If
        End If
    End If
    HL7_OBX = strTemp
End Function

Public Function HL7_ORU(mess As String, Optional rstExams As adodb.Recordset) As String
Dim strTemp As String
Dim arrTemp() As String
Dim myPID As String
Dim myORC As String
Dim myOBR As String
Dim arrORC() As String
Dim arrOBR() As String
Dim arrOBX() As String
Dim rstRequest As adodb.Recordset
Dim rstTemp As adodb.Recordset
Dim ctr As Integer
Dim mySampleID As String
Dim myCount As Integer
Dim tempArr() As String
    strTemp = ""
    myCount = 0
    If MessageFormat = "STKS" Then
        mySampleID = Trim(Format(getMessageValues(mess, "PID1"), ">"))
        If Len(Trim(mySampleID)) = 0 Then
            mySampleID = Trim(Format(getMessageValues(mess, "ID1"), ">"))
        End If
    Else
        tempArr = Split(MsgDef.segment_oBI(mess), "|")
        mySampleID = tempArr(6)
    End If
    Set rstRequest = myConnection.Execute("Select top 1 * from tblabrequest where messageAccNum ='" & mySampleID & "' and messagestatus = '2'")
    If rstRequest.RecordCount = 1 Then
        arrTemp = Split(rstRequest.Fields("MessageData").Value, vbCr)
        myConnection.Execute "Update tbLabRequest set messageStatus = '3' where messageid = " & rstRequest.Fields("messageID").Value
        myCount = UBound(arrTemp)
    End If
    myPID = ""
    myORC = ""
    myOBR = ""
    For ctr = 0 To myCount - 1
        If Left(arrTemp(ctr), 3) = "PID" Then
            myPID = arrTemp(ctr)
        ElseIf Left(arrTemp(ctr), 3) = "ORC" Then
            If Len(Trim(myORC)) > 0 Then
                myORC = myORC & vbCrLf & arrTemp(ctr)
            Else
                myORC = arrTemp(ctr)
            End If
        ElseIf Left(arrTemp(ctr), 3) = "OBR" Then
            If Len(Trim(myOBR)) > 0 Then
                myOBR = myOBR & vbCrLf & arrTemp(ctr)
            Else
                myOBR = arrTemp(ctr)
            End If
        End If
    Next ctr
    If MessageFormat = "STKS" Then
        If InStr(1, myORC, vbCrLf) > 0 Then
            arrORC = Split(HL7_ORC(mess, myORC), vbCrLf)
            arrOBR = Split(HL7_OBR(mess, myOBR), vbCrLf)
            arrOBX = Split(HL7_OBX(mess, rstExams, myOBR), "<SP>")
            strTemp = ""
            For ctr = 0 To UBound(arrORC)
                strTemp = strTemp & arrOBR(ctr) & vbCrLf & arrOBX(ctr)
            Next ctr
            strTemp = HL7_MSH(mess) & vbCrLf & HL7_PID(mess, myPID) & vbCrLf & arrORC(0) & vbCrLf & strTemp
        Else
            strTemp = HL7_MSH(mess) & vbCrLf & HL7_PID(mess, myPID) & vbCrLf & HL7_ORC(mess, myORC) & vbCrLf & HL7_OBR(mess, myOBR) & vbCrLf & HL7_OBX(mess, rstExams, myOBR)
        End If
    ElseIf MessageFormat = "ASTM" Then
        If InStr(1, myORC, vbCrLf) > 0 Then
            arrORC = Split(MsgDef.HL7_ORC(mess, myORC), vbCrLf)
            arrOBR = Split(MsgDef.HL7_OBR(mess, myOBR), vbCrLf)
            arrOBX = Split(MsgDef.HL7_OBX(mess, myOBR, myConnection), "<SP>")
            strTemp = ""
            For ctr = 0 To UBound(arrORC)
                strTemp = strTemp & arrOBR(ctr) & vbCrLf & arrOBX(ctr) & vbCrLf
            Next ctr
            strTemp = MsgDef.HL7_MSH(mess) & vbCrLf & MsgDef.HL7_PID(mess, myPID) & vbCrLf & arrORC(0) & vbCrLf & strTemp
        Else
            strTemp = MsgDef.HL7_MSH(mess) & vbCrLf & MsgDef.HL7_PID(mess, myPID) & vbCrLf & MsgDef.HL7_ORC(mess, myORC) & vbCrLf & MsgDef.HL7_OBR(mess, myOBR) & vbCrLf & MsgDef.HL7_OBX(mess, myOBR, myConnection)
        End If
    End If
    HL7_ORU = strTemp
End Function

Public Sub WriteToFile(mText As String, mDirectory As String)
Dim strLocation As String
Dim mFilename As String
Dim mFile
If Len(Trim(GetSetting("LMS", "HL7 Settings", "FWEXT", "txt"))) > 0 Then
    mFilename = Format(Now, "yyyyMMddHHnnss") & Right(Format(Timer, "#0.00"), 2) & "." & GetSetting("LMS", "HL7 Settings", "FWEXT", "txt")
Else
    mFilename = Format(Now, "yyyyMMddHHnnss") & Right(Format(Timer, "#0.00"), 2)
End If
strLocation = mDirectory & "\"
Set mFile = fsoFiles.CreateTextFile(strLocation & mFilename, False)
mFile.Write mText
mFile.Close
End Sub

Public Sub WriteToFile2(mText As String, mDirectory As String, mFilename As String, Optional mSubDirectory As String = "")
Dim strLocation As String
Dim strTgtDir As String
Dim mFile

strTgtDir = Left(GetSpecialFolderPath(&H5), Len(GetSpecialFolderPath(&H5)) - 1) & "\" & mDirectory
If Len(Trim(Dir(strTgtDir, vbDirectory))) = 0 Then
    MkDir strTgtDir
End If
strTgtDir = strTgtDir & "\"
If Len(Trim(mSubDirectory)) > 0 Then
    If Len(Trim(Dir(strTgtDir & mSubDirectory, vbDirectory))) = 0 Then
        MkDir strTgtDir & mSubDirectory
    End If
    strTgtDir = strTgtDir & mSubDirectory & "\"
End If
strLocation = strTgtDir
If Len(Trim(Dir(strLocation & mFilename))) > 0 Then
    Set mFile = fsoFiles.CreateTextFile(strLocation & CStr(Int((Rnd() * 100))) & "-" & mFilename, False)
Else
    Set mFile = fsoFiles.CreateTextFile(strLocation & mFilename, False)
End If
mFile.Write mText
mFile.Close
End Sub

Public Function SaveHL7toDB(mDirectory As String, mFileExt As String) As String
Dim mFilename As String
Dim intFileNumber As Integer
Dim myString As String
Dim myArray1() As String
Dim myArray2() As String
Dim myArray3() As String
Dim tempStr As String
Dim ctr As Integer
Dim myDate, myPIN, myName, myLName, myFname, myMName, mySampleID, myDOB, mySex As String
Dim mySampleIDOrg As String
Dim rstTemp As adodb.Recordset
On Error GoTo ErrTrap
If Len(Trim(mFileExt)) = 0 Then
    mFilename = Dir(mDirectory & "\*")
Else
    mFilename = Dir(mDirectory & "\*." & mFileExt)
End If
SaveHL7toDB = mFilename
If Len(Trim(mFilename)) > 0 Then
    mFilename = mDirectory & "\" & mFilename
    intFileNumber = FreeFile
    Open mFilename For Input As #intFileNumber
    myString = Input(LOF(intFileNumber), #intFileNumber)
'-----------------------------
    myArray1 = Split(myString, vbLf)
    For ctr = 0 To UBound(myArray1) - 1
        myArray2 = Split(myArray1(ctr), "|")
        If Trim(myArray2(0)) = "MSH" Then
            myDate = myArray2(6)
        ElseIf Trim(myArray2(0)) = "PID" Then
            myArray3 = Split(myArray2(3), "^")
            myPIN = myArray3(0)
            myArray3 = Split(myArray2(5), "^")
            myLName = myArray3(0)
            myFname = myArray3(1)
            myMName = myArray3(2)
            myName = Trim(myLName & ", " & myFname & " " & myMName)
            myDOB = myArray2(7)
            mySex = myArray2(8)
        ElseIf Trim(myArray2(0)) = "ORC" Then
            mySampleID = myArray2(4)
            mySampleID = Right(mySampleID, 14)
            mySampleIDOrg = myArray2(4)
        End If
    Next ctr
    Set rstTemp = myConnection.Execute("Select * from tblabrequest where MessageAccNum = '" & mySampleID & "'")
    If rstTemp.RecordCount = 0 Then
        If Val(GetSetting("LMS", "HL7 Settings", "AutoSendRequest", 0)) = 1 Then
            myConnection.Execute "Insert into tblabrequest (messagename, messagelname, messagefname, messagemname, messagedate, messagepin, messageaccnum, messageaccnumorg, messagedata, messageDOB, messageSex, messagestatus) " & _
            "Select '" & Replace(myName, "'", "''") & "','" & Replace(myLName, "'", "''") & "','" & Replace(myFname, "'", "''") & "','" & Replace(myMName, "'", "''") & "','" & myDate & "','" & myPIN & "','" & mySampleID & "','" & mySampleIDOrg & "','" & Replace(myString, "'", "''") & "','" & myDOB & "','" & mySex & "','1'"
        Else
            myConnection.Execute "Insert into tblabrequest (messagename, messagelname, messagefname, messagemname, messagedate, messagepin, messageaccnum, messageaccnumorg, messagedata, messageDOB, messageSex, messagestatus) " & _
            "Select '" & Replace(myName, "'", "''") & "','" & Replace(myLName, "'", "''") & "','" & Replace(myFname, "'", "''") & "','" & Replace(myMName, "'", "''") & "','" & myDate & "','" & myPIN & "','" & mySampleID & "','" & mySampleIDOrg & "','" & Replace(myString, "'", "''") & "','" & myDOB & "','" & mySex & "','0'"
        End If
    End If
'-----------------------------
    Close #intFileNumber
    Kill mFilename
End If
ErrTrap:
    If Err.Number <> 0 Then
        SaveHL7toDB = Err.Description
        Close #intFileNumber
        Kill mFilename
    End If
End Function

Public Function ProcessHL7Request(myMessage As String, Optional myRack As String, Optional myCass As String, Optional myTrans As String = "N") As String
Dim myArray1() As String
Dim myArray2() As String
Dim myArray3() As String
Dim tempStr As String
Dim tempStr2 As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim ctr3 As Integer
Dim myDate, myPIN, myName, myLName, myFname, myMName, mySampleID, myDOB, mySex As String
Dim rstTemp As adodb.Recordset
Dim myTests As String
Dim arrTests() As String
Dim arrTests2() As String
Dim multiTest As String
multiTest = ""
ctr2 = 1
myTests = ""
myMessage = Replace(myMessage, vbLf, "")
myArray1 = Split(myMessage, vbCr)
For ctr = 0 To UBound(myArray1)
    If Len(Trim(myArray1(ctr))) > 0 Then
        myArray2 = Split(myArray1(ctr), "|")
        If Trim(myArray2(0)) = "MSH" Then
            myDate = myArray2(6)
        ElseIf Trim(myArray2(0)) = "PID" Then
            myArray3 = Split(myArray2(3), "^")
            myPIN = myArray3(0)
            myArray3 = Split(myArray2(5), "^")
            myLName = myArray3(0)
            myFname = myArray3(1)
            myMName = myArray3(2)
            myName = Trim(myLName & ", " & myFname & " " & myMName)
            myDOB = myArray2(7)
            mySex = myArray2(8)
        ElseIf Trim(myArray2(0)) = "ORC" Then
            mySampleID = myArray2(4)
        ElseIf Trim(myArray2(0)) = "OBR" Then
            If Len(Trim(myTests)) > 0 Then
                myTests = myTests & vbCrLf & myArray2(4)
            Else
                myTests = myArray2(4)
            End If
        End If
    End If
Next ctr
If MessageFormat = "STKS" Then
    tempStr = Chr(1) & "07" & vbCrLf _
              & "WLAD" & vbCrLf _
              & "ID " & myPIN & vbCrLf _
              & "PL " & myLName & vbCrLf _
              & "PF " & myFname & vbCrLf _
              & "BD " & Mid(myDOB, 5, 2) & "/" & Mid(myDOB, 7, 2) & "/" & Mid(myDOB, 1, 4) & vbCrLf _
              & "SX " & mySex & vbCrLf _
              & "TS DIFF," & mySampleID & "," & vbCrLf & vbCrLf _
              & "-------------" & vbCrLf
    tempStr = tempStr & String(256 - Len(tempStr), " ")
    tempStr = "01" & Chr(2) & "01" & tempStr & CRC16_CCITT_M(tempStr) & Chr(3)
ElseIf MessageFormat = "ASTM" Then
    tempStr2 = ctr2 & "H|\^&"
    ctr2 = ctr2 + 1
    tempStr = Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
    tempStr2 = ctr2 & "P|1||" & myPIN & "||" & myLName & "^" & myFname & "^" & myMName & "||" & myDOB & "^^|" & mySex & "|||||||||||||||||"
    ctr2 = ctr2 + 1
    tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
'    If InStr(1, myTests, vbCrLf) Then
        arrTests = Split(myTests, vbCrLf)
        ctr3 = 1
        For ctr = 0 To UBound(arrTests)
            arrTests2 = Split(arrTests(ctr), "^")
            Set rstTemp = myConnection.Execute("select a.profilename, b.examid, b.group, c.InstExamName from " & _
                "tblabprofiles a, tblabprofileexams b, tbcolabexam c where " & _
                "a.Instrumentid = '" & InstrumentID & "' and a.instrumentid = b.Instrumentid " & _
                "and a.Instrumentid = c.InstrumentID and a.profileid= b.profileid and b.ExamID = c.ExamID " & _
                "and a.ProfileName ='" & arrTests2(0) & "'")
            If rstTemp.RecordCount > 1 Then
                rstTemp.MoveFirst
                Do While Not rstTemp.EOF
                    If Len(Trim(multiTest)) = 0 Then
                        multiTest = "^^^" & rstTemp("InstExamName").Value & "^^N"
                    Else
                        multiTest = multiTest & "\" & "^^^" & rstTemp("InstExamName").Value & "^^N"
                    End If

'                    tempStr2 = ctr2 & "O|" & ctr3 & "|" & Right(mySampleID, Len(mySampleID) - 2) & "^^^^||^^^" & rstTemp("InstExamName").Value & "^^N|R||" & myDate & "||||N||||S|||1^1.00"
'                    tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
'                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
'                    ctr3 = ctr3 + 1
                    rstTemp.MoveNext
                Loop
'                tempStr2 = ctr2 & "O|" & ctr3 & "|" & Right(mySampleID, Len(mySampleID) - 2) & "^^^^||" & multiTest & "|R||" & myDate & "||||N||||S|||1^1.00"
'                tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
'                If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
'                ctr3 = ctr3 + 1
            ElseIf rstTemp.RecordCount = 1 Then
                    If Len(Trim(multiTest)) = 0 Then
                        multiTest = "^^^" & rstTemp("InstExamName").Value & "^^N"
                    Else
                        multiTest = multiTest & "\" & "^^^" & rstTemp("InstExamName").Value & "^^N"
                    End If
'                    tempStr2 = ctr2 & "O|" & ctr3 & "|" & Right(mySampleID, Len(mySampleID) - 2) & "^^^^||^^^" & rstTemp("InstExamName").Value & "^^N|R||" & myDate & "||||N||||S|||1^1.00"
'                    tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
'                    If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
'                    ctr3 = ctr3 + 1
            End If
        Next ctr
        tempStr2 = ctr2 & "O|" & ctr3 & "|" & mySampleID & "^" & myRack & "^" & myCass & "^^||" & multiTest & "|R||" & myDate & "||||" & myTrans & "||||S|||1^1.00"
        tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf
        If ctr2 = 7 Then ctr2 = 0 Else ctr2 = ctr2 + 1
        ctr3 = ctr3 + 1

        ' rstTemp.Close
    tempStr2 = ctr2 & "L|1|N"
    tempStr = tempStr & Chr(2) & tempStr2 & vbCr & Chr(3) & ASTMChecksum(tempStr2) & vbCrLf & Chr(4)
End If
ProcessHL7Request = tempStr
End Function

Public Function IsTransparent(ByVal hwnd As Long) As Boolean
On Error Resume Next
Dim msg As Long
msg = GetWindowLong(hwnd, GWL_EXSTYLE)
If (msg And WS_EX_LAYERED) = WS_EX_LAYERED Then
  IsTransparent = True
Else
  IsTransparent = False
End If
If Err Then
  IsTransparent = False
End If
End Function

Public Function MakeTransparent(ByVal hwnd As Long, Perc As Integer) As Long
Dim msg As Long
On Error Resume Next
If Perc < 0 Or Perc > 255 Then
  MakeTransparent = 1
Else
  msg = GetWindowLong(hwnd, GWL_EXSTYLE)
  msg = msg Or WS_EX_LAYERED
  SetWindowLong hwnd, GWL_EXSTYLE, msg
  SetLayeredWindowAttributes hwnd, 0, Perc, LWA_ALPHA
  MakeTransparent = 0
End If
If Err Then
  MakeTransparent = 2
End If
End Function

Public Function MakeOpaque(ByVal hwnd As Long) As Long
Dim msg As Long
On Error Resume Next
msg = GetWindowLong(hwnd, GWL_EXSTYLE)
msg = msg And Not WS_EX_LAYERED
SetWindowLong hwnd, GWL_EXSTYLE, msg
SetLayeredWindowAttributes hwnd, 0, 0, LWA_ALPHA
MakeOpaque = 0
If Err Then
  MakeOpaque = 2
End If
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
    'Lstep = .Height / .RowHeight(0)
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

Private Sub getWSID()
Dim rstTemp As adodb.Recordset
Dim mVersions As String
Dim mOS As String
On Error Resume Next
mVersions = App.Major & "." & App.Minor & "." & App.Revision & "-" & Replace(HostSA.Version, "v", "") & "-" & HostRE.Version
mOS = WorkstationOS
If DBServerType = "MSSQL SERVER" Then
    Set rstTemp = myConnection.Execute("Select * from tbWorkstations where WSNAME = '" & GetComputerName() & "'")
    If rstTemp.RecordCount = 0 Then
        If Blowfish.DecryptString(GetSetting("LMS", "DBSettings", "DefaultProfile", Blowfish.EncryptString("AUTOSERVER", myKey, True)), myKey, True) = "[STANDALONE]" And UserRights = 1 Then
            myConnection.Execute "sp_WSREG_Insert '" & GetComputerName() & "','" & GetComputerIP & "','1','" & mVersions & "','" & mOS & "'"
        Else
            myConnection.Execute "sp_WSREG_Insert '" & GetComputerName() & "','" & GetComputerIP & "','0','" & mVersions & "','" & mOS & "'"
        End If
        rstTemp.Requery
    Else
        myConnection.Execute "sp_WSREG_Update '" & rstTemp("WSID").Value & "','" & GetComputerIP & "','" & mVersions & "','" & mOS & "'"
    End If
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        WorkStationID = rstTemp.Fields("WSID").Value
        WorkstationStatus = rstTemp.Fields("WSSTATUS").Value
        WorkstationHostID = rstTemp.Fields("WSMACID").Value & ""
        WorkStationLocation = rstTemp.Fields("WSLocation").Value & ""
        WorkStationReceptOverride = IIf(Len(rstTemp.Fields("WSReceptOverride").Value & "") > 0, rstTemp.Fields("WSReceptOverride").Value & "", rstTemp.Fields("WSReceptOverride").Value & "0")
        WorkStationSearchCriteria = rstTemp.Fields("WSCriteria").Value & ""
    End If
ElseIf DBServerType = "LOCAL DATABASE" Then
    WorkStationID = "<NONE>"
    WorkstationStatus = "LOCAL"
    WorkstationHostID = ""
End If
End Sub

Public Function getGlobalSettings(mSetName As String, Optional mDefaultValue As String = "", Optional mRequery As Boolean = False, Optional section As String = "default") As String
    If mRequery Then rstSettings.Requery
    With rstSettings
        .Filter = "SetName = '" & mSetName & "'"
        If .RecordCount = 0 Then
            myConnection.Execute "Insert into tblabsettings (InstrumentID,SetName, SetValues, setCategory) values ('" & InstrumentID & "','" & mSetName & "','" & mDefaultValue & "','" & section & "')"
            rstSettings.Requery
        End If
        .MoveFirst
        getGlobalSettings = .Fields("SetValues").Value
    End With
End Function

Public Function getUserDisplayName(Optional ReturnUserName As Boolean = False) As String
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select UserDisplay, Username from tblabusers where userid = '" & UserID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    If ReturnUserName Then
        getUserDisplayName = rstTemp.Fields("Username").Value & ""
    Else
        getUserDisplayName = rstTemp.Fields("UserDisplay").Value & " (" & rstTemp.Fields("Username").Value & ")"
    End If
Else
    getUserDisplayName = ""
End If
    End Function

Public Function GetUserRights(mUserid As String) As String
Dim cForms As New ClassForms
Dim TempRights As String
Dim CurrentRights As String
Dim rstTemp As adodb.Recordset
    Set rstTemp = myConnection.Execute("sp_GetUserDetails '" & UserID & "'")
    If rstTemp.RecordCount > 0 Then
        rstTemp.MoveFirst
        TempRights = rstTemp.Fields("USERRIGHTS").Value & ""
        CurrentRights = TempRights
        If Trim(TempRights) = "1" Then TempRights = cForms.SelectUserRights
        If Len(Trim(TempRights)) = 0 Then TempRights = CurrentRights
    Else
        TempRights = ""
    End If
    GetUserRights = TempRights
Set rstTemp = Nothing
End Function

Public Function GetUserAllowPrint(mUserid As String) As String
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("sp_GetUserDetails '" & UserID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    If rstTemp.Fields("USERALLOWPRINT").Value & "" = "1" Then
        GetUserAllowPrint = "1"
    Else
        GetUserAllowPrint = "0"
    End If
Else
    GetUserAllowPrint = "0"
End If
Set rstTemp = Nothing
End Function

Public Sub setUserRights(mUserRights As String)
    Select Case Trim(mUserRights)
        Case "1"
            mdiMain.mnuSettings.Visible = True
            mdiMain.mnuConnection.Visible = True
            mdiMain.mnuReports.Visible = True
            mdiMain.mnuConSet.Enabled = True
            mdiMain.mnuCheckIn.Enabled = True
            mdiMain.mnuCheckout.Enabled = True
            mdiMain.tbrMain.Buttons("Connect").Visible = True
            mdiMain.tbrMain.Buttons("Disconnect").Visible = True
            mdiMain.tbrMain.Buttons(3).Visible = True
            If Not mdiMain.tbrMain.Buttons("Connect").Enabled Then frmReceiveData.Visible = True
            mdiMain.mnuRequest.Enabled = True
        Case "2"
            mdiMain.mnuSettings.Visible = True
            mdiMain.mnuConnection.Visible = True
            mdiMain.mnuReports.Visible = True
            mdiMain.mnuCheckIn.Enabled = True
            mdiMain.mnuCheckout.Enabled = True
            mdiMain.mnuConSet.Enabled = False
            mdiMain.tbrMain.Buttons("Connect").Visible = True
            mdiMain.tbrMain.Buttons("Disconnect").Visible = True
            mdiMain.tbrMain.Buttons(3).Visible = True
            If Not mdiMain.tbrMain.Buttons("Connect").Enabled Then frmReceiveData.Visible = True
            mdiMain.mnuRequest.Enabled = True
        Case "3"
            mdiMain.mnuSettings.Visible = False
            mdiMain.mnuConnection.Visible = True
            mdiMain.mnuReports.Visible = False
            mdiMain.mnuCheckIn.Enabled = True
            mdiMain.mnuCheckout.Enabled = True
            mdiMain.tbrMain.Buttons("Connect").Visible = True
            mdiMain.tbrMain.Buttons("Disconnect").Visible = True
            mdiMain.tbrMain.Buttons(3).Visible = True
            mdiMain.mnuRequest.Enabled = True
            If Not mdiMain.tbrMain.Buttons("Connect").Enabled Then frmReceiveData.Visible = True
        Case "4"
            mdiMain.mnuSettings.Visible = False
            mdiMain.mnuConnection.Visible = False
            mdiMain.mnuReports.Visible = True
            mdiMain.mnuRequest.Enabled = True
            mdiMain.mnuCheckIn.Enabled = True
            mdiMain.mnuCheckout.Enabled = True
            mdiMain.tbrMain.Buttons("Connect").Visible = False
            mdiMain.tbrMain.Buttons("Disconnect").Visible = False
            mdiMain.tbrMain.Buttons(3).Visible = False
            If isFormVisible("frmReceiveData") Then frmReceiveData.Visible = False
        Case "5"
            mdiMain.mnuSettings.Visible = False
            mdiMain.mnuConnection.Visible = False
            mdiMain.mnuReports.Visible = False
            mdiMain.tbrMain.Buttons("Connect").Visible = False
            mdiMain.tbrMain.Buttons("Disconnect").Visible = False
            mdiMain.tbrMain.Buttons(3).Visible = False
            mdiMain.mnuRequest.Enabled = False
            mdiMain.mnuCheckIn.Enabled = False
            mdiMain.mnuCheckout.Enabled = False
            If isFormVisible("frmReceiveData") Then frmReceiveData.Visible = False
        Case ""
            mdiMain.mnuSettings.Visible = False
            mdiMain.mnuConnection.Visible = False
            mdiMain.mnuReports.Visible = False
            mdiMain.mnuFile.Visible = False
            mdiMain.tbrMain.Buttons("Connect").Visible = False
            mdiMain.tbrMain.Buttons("Disconnect").Visible = False
            mdiMain.tbrMain.Buttons("Search").Visible = False
            mdiMain.tbrMain.Buttons(3).Visible = False
            frmSearch.Visible = False
            mdiMain.mnuCheckIn.Enabled = False
            mdiMain.mnuCheckout.Enabled = False
            If isFormVisible("frmReceiveData") Then frmReceiveData.Visible = False
    End Select
End Sub

Public Function getSectionID(mSectionCode As String, Optional UseSectionName As Boolean = False) As String
Dim rstTemp As adodb.Recordset
If UseSectionName Then
    Set rstTemp = myConnection.Execute("Select * from tbLabSection where SECTIONNAME = '" & mSectionCode & "'")
Else
    Set rstTemp = myConnection.Execute("Select * from tbLabSection where SECTIONCODE = '" & mSectionCode & "'")
End If
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    getSectionID = rstTemp.Fields("SECTIONID").Value
Else
    getSectionID = ""
End If
Set rstTemp = Nothing
End Function

Public Function getSectionName(mSectionID As String) As String
Dim rstTemp As adodb.Recordset
    Set rstTemp = myConnection.Execute("Select * from tbLabSection where SECTIONID = '" & mSectionID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    getSectionName = rstTemp.Fields("SECTIONNAME").Value
Else
    getSectionName = ""
End If
Set rstTemp = Nothing
End Function

Public Function ShowTaskbar(ByVal IsLock As Boolean)
    If IsLock = False Then
        ShowWindow FindWindow("shell_traywnd", vbNullString), 1
        If WinVersion = "Windows Vista" Or WinVersion = "Windows 7" Then
            ShowWindow FindWindowEx(FindWindow("Desktop", ""), 0, "Button", vbNullString), 1
        Else
            ShowWindow FindWindowEx(FindWindow("shell_traywnd", ""), 0, "Button", vbNullString), 1
        End If
    Else
        ShowWindow FindWindow("shell_traywnd", vbNullString), 0
        If WinVersion = "Windows Vista" Or WinVersion = "Windows 7" Then
            ShowWindow FindWindowEx(FindWindow("Desktop", ""), 0, "Button", vbNullString), 0
        Else
            ShowWindow FindWindowEx(FindWindow("shell_traywnd", ""), 0, "Button", vbNullString), 0
        End If
    End If
End Function

Public Function isFormVisible(formName As String) As Boolean
Dim frm As Form
Dim tempBool As Boolean
tempBool = False
For Each frm In Forms
    If frm.Name = formName Then
        tempBool = frm.Visible
        Exit For
    End If
Next frm
isFormVisible = tempBool
End Function

Public Sub SaveRequestToSpooler(Optional mSampleNumber As String = "")
Dim rstTemp As adodb.Recordset
Dim rstSnum As adodb.Recordset
Dim rstPeriodRun As adodb.Recordset
Dim tempExams As String
Dim counter As Integer
Dim ctr As Integer
Dim mPeriodRun As String
Dim arrPeriodRun() As String
On Error GoTo errFound
For counter = 1 To 4
    If Len(GetSetting("ComSet", "Control " & counter, "ReqSpoolerPath", "")) > 0 And GetSetting("ComSet", "Control " & counter, "TransMode", "SERIAL") <> "DISABLED" Then
        tempExams = ""
        If Len(Trim(mSampleNumber)) = 0 Then
            Set rstSnum = myConnection.Execute("select distinct SampleNumber from tbLabInstrumentRequest2 where HostID = '" & GetSetting("ComSet", "Control " & counter, "HostID", "") & "' and Status = 0")
        Else
            Set rstSnum = myConnection.Execute("select distinct SampleNumber from tbLabInstrumentRequest2 where HostID = '" & GetSetting("ComSet", "Control " & counter, "HostID", "") & "' and Status = 2 and SampleNumber = '" & mSampleNumber & "'")
        End If
        If rstSnum.RecordCount > 0 Then
            rstSnum.MoveFirst
            Do While rstSnum.RecordCount > 0
                tempExams = ""
                Set rstTemp = myConnection.Execute("sp_GetInstRequestInfo2 '" & GetSetting("ComSet", "Control " & counter, "HostID", "") & "','" & rstSnum.Fields("SampleNumber").Value & "','" & InstrumentID & "'")
                If rstTemp.RecordCount > 0 Then
                    rstTemp.MoveFirst
                    mPeriodRun = ""
                    Do While Not rstTemp.EOF
                        If InStr(1, mPeriodRun, "@" & rstTemp.Fields("PeriodRun").Value & "") = 0 Then
                            mPeriodRun = mPeriodRun & "@" & rstTemp.Fields("PeriodRun").Value & ""
                        End If
                        rstTemp.MoveNext
                    Loop
                    arrPeriodRun = Split(mPeriodRun, "@")
                    rstTemp.MoveFirst
                    For ctr = 1 To UBound(arrPeriodRun)
                        tempExams = ""
                        Do While Not rstTemp.EOF
                            If rstTemp.Fields("PeriodRun").Value & "" = arrPeriodRun(ctr) Then
                                If Len(Trim(tempExams)) = 0 Then
                                    tempExams = rstTemp.Fields("TestReq").Value & ""
                                Else
                                    tempExams = tempExams & "," & rstTemp.Fields("TestReq").Value & ""
                                End If
                            End If
                            rstTemp.MoveNext
                        Loop
                        If arrPeriodRun(ctr) = "0" Then
                            SaveTextFile GetSetting("ComSet", "Control " & counter, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & GetSetting("ComSet", "Control " & counter, "HostID", "") & "_" & rstSnum.Fields("SampleNumber").Value & "_" & Format(Now, "yyyyMMddHHmmss") & GetSetting("ComSet", "Control " & counter, "ReqSpoolerExt", ".txt"), MessDef(counter - 1).ProcessRequest(GetSampleRequest(rstSnum.Fields("SampleNumber").Value & "", GetSetting("ComSet", "Control " & counter, "HostID", ""), MessDef(counter - 1).InstrumentID, tempExams))
                        Else
                            SaveTextFile GetSetting("ComSet", "Control " & counter, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & GetSetting("ComSet", "Control " & counter, "HostID", "") & "_" & rstSnum.Fields("SampleNumber").Value & "-" & arrPeriodRun(ctr) & "_" & Format(Now, "yyyyMMddHHmmss") & GetSetting("ComSet", "Control " & counter, "ReqSpoolerExt", ".txt"), MessDef(counter - 1).ProcessRequest(GetSampleRequest(rstSnum.Fields("SampleNumber").Value & "-" & arrPeriodRun(ctr), GetSetting("ComSet", "Control " & counter, "HostID", ""), MessDef(counter - 1).InstrumentID, tempExams))
                        End If
                    Next ctr
'                    rstTemp.MoveFirst
'                    Do While Not rstTemp.EOF
'                        If Len(Trim(tempExams)) = 0 Then
'                            tempExams = rstTemp.Fields("TestReq").Value & ""
'                        Else
'                            tempExams = tempExams & "," & rstTemp.Fields("TestReq").Value & ""
'                        End If
'                        rstTemp.MoveNext
'                    Loop
'                    If Len(Trim(tempExams)) > 0 Then
'                        tempExams = Left(tempExams, Len(tempExams) - 1)
'                    End If
                End If
                'SaveTextFile GetSetting("ComSet", "Control " & counter, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & rstTemp.Fields("HostID").Value & "_" & rstTemp.Fields("SampleNumber").Value & GetSetting("ComSet", "Control " & counter, "ReqSpoolerExt", ".txt"), MessDef(counter - 1).ProcessRequest(tempStr, GetSetting("ComSet", "Control " & counter, "HostID", ""), MessDef(counter - 1).InstrumentID)
'                SaveTextFile GetSetting("ComSet", "Control " & counter, "ReqSpoolerPath", App.Path & "\REQSPOOLER\") & GetSetting("ComSet", "Control " & counter, "HostID", "") & "_" & rstSnum.Fields("SampleNumber").Value & "_" & Format(Now, "yyyyMMddHHmmss") & GetSetting("ComSet", "Control " & counter, "ReqSpoolerExt", ".txt"), MessDef(counter - 1).ProcessRequest(GetSampleRequest(rstSnum.Fields("SampleNumber").Value & "", GetSetting("ComSet", "Control " & counter, "HostID", ""), MessDef(counter - 1).InstrumentID, tempExams))
                myConnection.Execute "sp_SetInstRequestInfo '" & GetSetting("ComSet", "Control " & counter, "HostID", "") & "','" & rstSnum.Fields("SampleNumber").Value & "','1'"
                rstSnum.Requery
            Loop
        End If
    End If
Next counter
errFound:
End Sub

Public Sub SaveTextFile(mFilename As String, mStr As String)
'Dim sFileText As String
'Dim iFileNo As Integer
'  iFileNo = FreeFile
'
'  Open mFilename For Output As #iFileNo
'
'  Print #iFileNo, mStr
'
'  Close #iFileNo
Dim mFile As Object
On Error GoTo errFound
Set mFile = fsoFiles.CreateTextFile(mFilename, True)
mFile.Write mStr
mFile.Close
errFound:
End Sub

Public Function GetSampleRequest(mSampleNumber As String, mHostId As String, mInstID As String, Optional mConcatExam As String, Optional ShowNorecord As Boolean = False) As String
Dim rstTemp As adodb.Recordset
Dim ctr As Integer
Dim tempStr As String
Dim tempExams As String
Dim arrSampleNum() As String
Dim SampleNumCtr As Integer
Dim mPeriodRun As String
Dim mSampleNum As String
tempStr = ""
tempExams = ""
mPeriodRun = ""
mSampleNum = ""
If InStr(1, mSampleNumber, "|") > 0 Then
    arrSampleNum = Split(mSampleNumber, "|")
    For SampleNumCtr = 0 To UBound(arrSampleNum)
        If Len(arrSampleNum(SampleNumCtr)) > 0 Then
            If InStr(1, arrSampleNum(SampleNumCtr), "-") > 0 Then
               mSampleNum = Mid(arrSampleNum(SampleNumCtr), 1, InStr(1, arrSampleNum(SampleNumCtr), "-") - 1)
               mPeriodRun = Mid(arrSampleNum(SampleNumCtr), InStr(1, arrSampleNum(SampleNumCtr), "-") + 1)
            Else
                mSampleNum = arrSampleNum(SampleNumCtr)
                mPeriodRun = "0"
            End If
            Set rstTemp = myConnection.Execute("sp_GetInstRequestInfo2 '" & mHostId & "','" & mSampleNum & "','" & mInstID & "'")
            If rstTemp.RecordCount > 0 Then
                If Len(Trim(tempStr)) > 0 Then tempStr = tempStr & "<SP>"
                rstTemp.MoveFirst
                Do While Not rstTemp.EOF
                    If Trim(rstTemp.Fields("PeriodRun").Value) & "" = mPeriodRun Then
                        For ctr = 1 To rstTemp.Fields.Count - 1
                            If ctr = 1 Then
                                tempStr = tempStr & Trim(rstTemp.Fields(ctr).Value) & IIf(Format(rstTemp.Fields(ctr).Name, ">") = "SAMPLENUMBER" And Trim(mPeriodRun) <> "0", "-" & mPeriodRun, "")
                            Else
                                tempStr = tempStr & "|" & Trim(rstTemp.Fields(ctr).Value) & IIf(Format(rstTemp.Fields(ctr).Name, ">") = "SAMPLENUMBER" And Trim(mPeriodRun) <> "0", "-" & mPeriodRun, "")
                            End If
                        Next ctr
                        tempStr = tempStr & "|" & mConcatExam & vbCrLf
                    End If
                    rstTemp.MoveNext
                Loop
            Else
                If ShowNorecord Then
                    If Len(Trim(tempStr)) > 0 Then
                        tempStr = tempStr & "<SP>" & "NORECORD" & "|" & mSampleNum
                    Else
                        tempStr = "NORECORD" & "|" & mSampleNum
                    End If
                End If
            End If
        End If
    Next SampleNumCtr
Else
    If InStr(1, mSampleNumber, "-") > 0 Then
       mSampleNum = Mid(mSampleNumber, 1, InStr(1, mSampleNumber, "-") - 1)
       mPeriodRun = Mid(mSampleNumber, InStr(1, mSampleNumber, "-") + 1)
    Else
        mSampleNum = mSampleNumber
        mPeriodRun = "0"
    End If
    Set rstTemp = myConnection.Execute("sp_GetInstRequestInfo2 '" & mHostId & "','" & mSampleNum & "','" & mInstID & "'")
        If rstTemp.RecordCount > 0 Then
            If Len(Trim(tempStr)) > 0 Then tempStr = tempStr & "<SP>"
            rstTemp.MoveFirst
            Do While Not rstTemp.EOF
                If Trim(rstTemp.Fields("PeriodRun").Value) & "" = mPeriodRun Then
                    For ctr = 1 To rstTemp.Fields.Count - 1
                        If ctr = 1 And Len(tempStr) = 0 Then
                            tempStr = Trim(rstTemp.Fields(ctr).Value)
                        ElseIf ctr = 1 And Len(tempStr) > 0 Then
                            tempStr = tempStr & Trim(rstTemp.Fields(ctr).Value) & IIf(Format(rstTemp.Fields(ctr).Name, ">") = "SAMPLENUMBER" And Trim(mPeriodRun) <> "0", "-" & mPeriodRun, "")
                        Else
                            tempStr = tempStr & "|" & Trim(rstTemp.Fields(ctr).Value) & IIf(Format(rstTemp.Fields(ctr).Name, ">") = "SAMPLENUMBER" And Trim(mPeriodRun) <> "0", "-" & mPeriodRun, "")
                        End If
                    Next ctr
                    tempStr = tempStr & "|" & mConcatExam & vbCrLf
                End If
                rstTemp.MoveNext
            Loop
        Else
            If ShowNorecord Then
                If Len(Trim(tempStr)) > 0 Then
                    tempStr = tempStr & "<SP>" & "NORECORD" & "|" & mSampleNum
                Else
                    tempStr = "NORECORD" & "|" & mSampleNum
                End If
            End If
        End If
End If
GetSampleRequest = tempStr
End Function

Public Function GetRerun(mHostId As String) As String
Dim rstTemp As adodb.Recordset
Dim ctr As Integer
Dim tempStr As String
tempStr = ""
Set rstTemp = myConnection.Execute("sp_GetInstRequestRerun '" & InstrumentID & "','" & mHostId & "'")
    If rstTemp.RecordCount > 0 Then
    With rstTemp
        .MoveFirst
        ctr = 1
        Do While Not .EOF
            If ctr = 1 Then
                tempStr = rstTemp.Fields("samplenumber").Value & ""
            Else
                tempStr = tempStr & "|" & rstTemp.Fields("samplenumber").Value & ""
            End If
            ctr = ctr + 1
            .MoveNext
        Loop
    End With
    End If
GetRerun = tempStr
End Function

Public Function GetSingleSampleNum(mSID2 As String, mInstrumentId As String) As String
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select distinct top 1 SampleNumber from tbLabInstrumentRequest2 where SID2 = '" & mSID2 & "' and InstrumentID = '" & mInstrumentId & "'")
If rstTemp.RecordCount > 0 Then
    GetSingleSampleNum = rstTemp.Fields("SampleNumber").Value
Else
    GetSingleSampleNum = mSID2
End If
End Function

Public Sub SendWSRequest(myData As String)
Dim mComLogFile As Object
Dim TempLogFile As String
On Error GoTo errFound
    If Len(Trim(Dir(App.Path & "\MsgLog", vbDirectory))) = 0 Then
        If Len(Trim(Dir(App.Title & "\MsgLog", vbDirectory))) = 0 Then
            fsoFiles.Createfolder (App.Path & "\MsgLog")
        End If
    End If
    mdiMain.wsBroadcast.RemotePort = 1007
    mdiMain.wsBroadcast.RemoteHost = "255.255.255.255"
    mdiMain.wsBroadcast.SendData Blowfish.EncryptString(myData, myKey, True)
errFound:
    If Err.Number = 0 Then
        TempLogFile = Format(Now, "YYYYmmddHHmmss") & " " & myData & vbCrLf
        Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\MsgLog\" & Format(Now, "YYYYmmdd") & ".txt", 8, True)
        mComLogFile.Write TempLogFile
        mComLogFile.Close
    Else
        Set mComLogFile = fsoFiles.OpenTextFile(App.Path & "\MsgLog\" & Format(Now, "YYYYmmdd") & ".txt", 8, True)
        mComLogFile.Write Err.Number & ":" & Err.Description & vbCrLf
        mComLogFile.Close
        Err.Clear
    End If
End Sub

Public Function SetSampleNumber(mTrans As String, mSampleNum As String) As String
Dim tempStr As String
Dim arrTemp() As String
tempStr = ""
'mSampleNum = Replace(mSampleNum, "o", "0")
If InStr(1, mSampleNum, "-") > 0 Then
    arrTemp = Split(mSampleNum, "-")
    If mTrans = "1" Then
        If Len(arrTemp(1)) <= 3 Then
            tempStr = arrTemp(0)
        Else
            tempStr = mSampleNum
        End If
    ElseIf mTrans = "2" Then
        If Len(arrTemp(1)) <= 3 Then
            tempStr = arrTemp(1)
        Else
            tempStr = "0"
        End If
    End If
Else
    If mTrans = "1" Then
        tempStr = mSampleNum
    ElseIf mTrans = "2" Then
        tempStr = "0"
    End If
End If
SetSampleNumber = tempStr
End Function

Public Sub SaveProgramLocation()
    SaveSetting "LMS", "APP", "Location", App.Path
End Sub

Public Function GetStringMessage(mStr As String) As String
Dim cnt1 As Integer
Dim cnt2 As Integer
If InStr(1, mStr, """") > 0 Then
    cnt1 = InStr(1, mStr, """") + 1
    If InStr(cnt1, mStr, """") > 0 Then
        cnt2 = InStr(cnt1, mStr, """")
        GetStringMessage = Mid(mStr, cnt1, cnt2 - cnt1)
    End If
End If
End Function

Public Sub DrawGradient(ByRef dstObject As Form, ByVal Color1 As Long, ByVal Color2 As Long, ByVal Direction As Long)
    
    'R, G, B variables for each end of the gradient
    Dim R As Long, G As Long, B As Long
    Dim R2 As Long, G2 As Long, B2 As Long
    Dim y As Long, x As Long
    'Fill our RGB values from the longs supplied by the calling routine
    R = Color1 Mod 256
    G = (Color1 \ 256) And 255
    B = (Color1 \ 65536) And 255
    R2 = Color2 Mod 256
    G2 = (Color2 \ 256) And 255
    B2 = (Color2 \ 65536) And 255
    
    'Always use variables for storing object values - it's loads faster
    Dim TempWidth As Long, TempHeight As Long
    TempWidth = dstObject.ScaleWidth
    TempHeight = dstObject.ScaleHeight
    
    'Several calculation variables for generating the gradient
    Dim VR As Single, VG As Single, VB As Single
    
    'Vertical gradient
    If Direction = 1 Then
        
        'First, create a calculation variable for determining the step
        'between each level of the gradient (large if the destination form
        'is small, small if the destination form is large); for example, this
        'value will be exactly 1 for each variable if the form is 255 pixels
        'tall and the gradient is going from pure black to pure white
        VR = Abs(R - R2) / TempHeight
        VG = Abs(G - G2) / TempHeight
        VB = Abs(B - B2) / TempHeight
        
        'If the second value is lower then the first value, make the step
        'negative (so that we subtract as we go along, not add)
        If R2 < R Then VR = -VR
        If G2 < G Then VG = -VG
        If B2 < B Then VB = -VB
        
        'Lastly, run a loop through the height of the form, incrementing (or if
        'negative, decrementing) the gradient color according to the y-coordinate
        'of the current line of the form
        For y = 0 To TempHeight
            R2 = R + VR * y
            G2 = G + VG * y
            B2 = B + VB * y
            dstObject.Line (0, y)-(TempWidth, y), RGB(R2, G2, B2)
        Next y

    'Horizontal gradients work exactly the same, except that they (obviously)
    'run from left-to-right instead of up-and-down
    Else

        VR = Abs(R - R2) / TempWidth
        VG = Abs(G - G2) / TempWidth
        VB = Abs(B - B2) / TempWidth
        
        If R2 < R Then VR = -VR
        If G2 < G Then VG = -VG
        If B2 < B Then VB = -VB
        
        For x = 0 To TempWidth
            R2 = R + VR * x
            G2 = G + VG * x
            B2 = B + VB * x
            dstObject.Line (x, 0)-(x, TempHeight), RGB(R2, G2, B2)
        Next x
    
    End If

End Sub

Public Function isDBCompatible() As Boolean
Dim rstTemp As adodb.Recordset
Set rstTemp = myConnection.Execute("Select * from tbVersion")
If rstTemp.RecordCount > 0 Then
    DBVersion = rstTemp.Fields("Major").Value & "." & rstTemp.Fields("Minor").Value & ""
    If Val(rstTemp.Fields("Major").Value & "") >= COMPAT_DB_MAJOR And Val(rstTemp.Fields("Minor").Value & "") >= COMPAT_DB_MINOR Then
        isDBCompatible = True
    Else
        If DBVersionCheck = True Then
            isDBCompatible = False
        Else
            isDBCompatible = True
        End If
    End If
Else
    If DBVersionCheck = True Then
        isDBCompatible = False
    Else
        isDBCompatible = True
    End If
    DBVersion = "1.0"
End If
End Function

Public Function ProcessSampleID(mySampleNumber As String, mTrans As String, Optional mPeriodRun As String = "0") As String
Dim rstTemp As adodb.Recordset
Dim rstTemp2 As adodb.Recordset
Dim tempStr As String
Dim myStatus As String
Dim ReqStatus As String
'Dim mPeriodRun As String
Dim arrTemp() As String
Dim newSampleNumber As String
newSampleNumber = mySampleNumber
'mPeriodRun = mPeriodRun
Select Case mTrans
    Case "CHECKIN"
        myStatus = "Checked In"
    Case "CHECKOUT"
        myStatus = "Checked Out"
End Select
tempStr = ""

Set rstTemp2 = myConnection.Execute("sp_SpecimenStatus_Select '" & Replace(newSampleNumber, "'", "''") & "'")
If rstTemp2.RecordCount = 1 Then
    Select Case rstTemp2.Fields("RVSTATUS").Value & ""
        Case "0", "1"
            ReqStatus = "OK"
        Case ""
            ReqStatus = "Invalid Sample Number: " & mySampleNumber
        Case "2", "3"
            ReqStatus = "On Going Process: " & mySampleNumber
        Case "4", "6"
            ReqStatus = "Post Processing: " & mySampleNumber
        Case "5"
            ReqStatus = "Already Done: " & mySampleNumber
        Case "7"
            ReqStatus = "Check Specimen: " & mySampleNumber
        Case Else
            ReqStatus = "Invalid Sample Number: " & mySampleNumber
    End Select
ElseIf rstTemp2.RecordCount > 1 Then
    If Trim(rstTemp2.Fields("RequestHospReqID").Value & "") = Trim(mySampleNumber) Then
        ReqStatus = "HIS Request Number (" & mySampleNumber & ") returned too many SID's."
    Else
        ReqStatus = "Invalid Sample Number: " & mySampleNumber
    End If
Else
    ReqStatus = "Invalid Sample Number: " & mySampleNumber
End If

If ReqStatus = "OK" Then
    Set rstTemp = myConnection.Execute("sp_SpecimenCheckIn_Select '" & Replace(newSampleNumber, "'", "''") & "','" & _
        Replace(mTrans, "'", "''") & "','" & Replace(mPeriodRun, "'", "''") & "','" & WorkStationLocation & "'")
    If rstTemp.RecordCount > 0 Then
        If mPeriodRun = "0" Then
            tempStr = "Specimen " & newSampleNumber & " already " & myStatus & vbCrLf & _
            " at " & rstTemp.Fields("location").Value & "" & vbCrLf & _
            " on " & Format(rstTemp.Fields("transdate").Value & "", "MM/dd/yyyy H:mm AMPM") & _
                    vbCrLf & "by " & rstTemp.Fields("Username").Value & ""
        Else
            tempStr = "Specimen " & newSampleNumber & "-" & mPeriodRun & " already " & myStatus & vbCrLf & _
            " at " & rstTemp.Fields("location").Value & "" & vbCrLf & _
            " on " & Format(rstTemp.Fields("transdate").Value & "", "MM/dd/yyyy H:mm AMPM") & _
                    vbCrLf & "by " & rstTemp.Fields("Username").Value & ""
        End If
    Else
        myConnection.Execute "sp_SpecimenCheckIn_Insert '" & newSampleNumber & "','" & mTrans & "','" & _
                    WorkStationLocation & "','" & UserID & "','" & mPeriodRun & "'"
        myConnection.Execute "sp_InstrumentRequestRun '" & InstrumentID & "','" & WorkstationHostID & "','" & newSampleNumber & "'"
        SaveRequestToSpooler newSampleNumber
        SendWSRequest "NEWREQ|" & WorkStationName & "|ALL"
        tempStr = "Sample Number " & newSampleNumber & ", " & myStatus & " succesfully."
    End If
    ProcessSampleID = tempStr
Else
    ProcessSampleID = "STATUS: " & ReqStatus
End If
End Function

Public Function GetComputerName() As String
Dim sResult As String * 255
    GetComputerNameA sResult, 255
    GetComputerName = Left$(sResult, InStr(sResult, Chr$(0)) - 1)
End Function

Public Function GetComputerIP() As String
Dim wmi     As Object
Dim qryWMI  As Object
Dim Item    As Variant
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set qryWMI = wmi.ExecQuery("SELECT * FROM Win32_NetworkAdapterConfiguration " & _
                               "WHERE IPEnabled = True")

    For Each Item In qryWMI
      GetComputerIP = Item.IPAddress(0)
    Next

    Set wmi = Nothing
    Set qryWMI = Nothing
End Function

Public Sub SetPaperSizeID()
Dim ctr As Integer
Dim totalCtr As Integer
On Error Resume Next
DeleteSetting "LMS", "PrinterPaperSize"
If Val(GetSetting("LMS", "Settings", "UseDefaultPaperSize", "1")) = 0 Then
    frmSplash.lblStatus2.Caption = ""
    frmSplash.ProgressBar.Max = frmSplash.ProgressBar.Max + Val(GetSetting("LMS", "Settings", "ExtendedPaperID", "0"))
    totalCtr = 256 + Val(GetSetting("LMS", "Settings", "ExtendedPaperID", "0"))
    For ctr = 0 To totalCtr
        frmSplash.ProgressBar.Value = frmSplash.ProgressBar.Value + 1
        Printer.PaperSize = ctr
        If Err.Number = 0 Then
            frmSplash.lblStatus.Caption = "Setting Up Printer Paper: " & Format(Printer.Width / 1440, "0.00") & " x " & Format(Printer.Height / 1440, "0.00")
            frmSplash.lblStatus2.Caption = Printer.DeviceName
            DoEvents
            SaveSetting "LMS", "PrinterPaperSize", Format(Printer.Width / 1440, "0.00") & " x " & Format(Printer.Height / 1440, "0.00"), ctr
        Else
            Err.Clear
        End If
    Next ctr
    frmSplash.lblStatus2.Caption = ""
End If
End Sub

Public Sub RefreshSearchResultMain(mStringVal As String)
Dim myCommand As String
Dim rstTemp As adodb.Recordset
Dim rstTemp2 As adodb.Recordset
Dim myString As String
    myString = ""
    If Len(mStringVal) > 0 Then
        myCommand = "select distinct a.RVRequestID as RequestID,b.Specimen, b.SectionID " & _
        "from tbLabRequestValues as a left outer join " & _
        "tbCoLabRequestExam as b on a.RVTestID  = b.ExamRequestID and a.RVSectionID = b.SectionID " & _
        "where RVSampleID in ('" & Replace(Replace(mStringVal, "'", "''"), "^", "','") & "')"
        Set rstTemp = myConnection.Execute(myCommand)
        If rstTemp.RecordCount > 0 Then
            rstTemp.MoveFirst
            Do While Not rstTemp.EOF
                Set rstTemp2 = myConnection.Execute("sp_ReqExamStatus_Select '" & rstTemp.Fields("RequestID").Value & "','" & rstTemp.Fields("Specimen").Value & "','" & rstTemp.Fields("SectionID").Value & "'")
                If rstTemp2.RecordCount > 0 Then
                    If Len(Trim(myString)) = 0 Then
                        myString = rstTemp2.Fields("SampleDetails").Value & ""
                    Else
                        myString = myString & "|" & rstTemp2.Fields("SampleDetails").Value
                    End If
                End If
                rstTemp.MoveNext
            Loop
            If isResultVisible And Len(Trim(myString)) > 0 Then
                frmSearchResult2.RefreshSearchResult Blowfish.EncryptString(myString, myKey, True)
                myString = ""
            End If
        End If
    End If
End Sub

Public Sub QueueDone(Optional requestID As String = "", Optional Keyword As String = "")
    If mdiMain.cmdOK.Visible Then
        QLab.ServeNumberDone mdiMain.lblNowServing.Caption, requestID, Mid(getUserDisplayName, 1, 150), Keyword
        mdiMain.SetQDisplay 1, 1, 0, 1, 1, 0, 0, 1, 1, 1, 0
    End If
End Sub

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

Public Function ComputeAge(mBirthDate As String) As String
Dim xIsDateMonths As String
Dim xYears As String
Dim xDays As String
Dim xMonths As String
    If IsDate(mBirthDate) Then
        xYears = DateDiff("yyyy", mBirthDate, Date)
        xMonths = DateDiff("m", mBirthDate, Date)
        xDays = DateDiff("d", mBirthDate, Date)
        If xDays = 0 And xMonths = 0 And xYears = 0 Then
            ComputeAge = "NEWBORN"
        Else
            If xYears = 1 Then
                If Month(Now) = Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    ComputeAge = xYears
                ElseIf Month(Now) = Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = xMonths - 1 & IIf(xMonths = 1, " MONTH", " MONTHS")
                ElseIf Month(Now) < Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    ComputeAge = xMonths & IIf(xMonths = 1, " MONTH", " MONTHS")
                ElseIf Month(Now) < Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = (xMonths - 1) & IIf(xMonths = 1, " MONTH", " MONTHS")
                ElseIf Month(Now) > Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    ComputeAge = xYears
                ElseIf Month(Now) > Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = xYears
                End If
            ElseIf xYears > 1 Then
                If Month(Now) = Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    ComputeAge = xYears
                ElseIf Month(Now) = Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = xYears - 1
                ElseIf Month(Now) < Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    ComputeAge = xYears - 1
                ElseIf Month(Now) < Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = xYears - 1
                ElseIf Month(Now) > Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    ComputeAge = xYears
                ElseIf Month(Now) > Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = xYears
                End If
            ElseIf xYears < 1 Then
                If Month(Now) = Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    If xDays < 1 Then
                        ComputeAge = ""
                    Else
                        ComputeAge = xDays & IIf(xDays = 1, " DAY", " DAYS")
                    End If
                ElseIf Month(Now) = Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    ComputeAge = ""
                ElseIf Month(Now) < Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    If xDays < 1 Then
                        ComputeAge = ""
                    Else
                        ComputeAge = xDays & IIf(xDays = 1, " DAY", " DAYS")
                    End If
                ElseIf Month(Now) < Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    If xDays < 1 Then
                        ComputeAge = ""
                    Else
                        ComputeAge = xDays & IIf(xDays = 1, " DAY", " DAYS")
                    End If
                ElseIf Month(Now) > Month(mBirthDate) And Day(Now) >= Day(mBirthDate) Then
                    If xMonths < 1 Then
                        ComputeAge = ""
                    Else
                        ComputeAge = xMonths & IIf(xMonths = 1, " MONTH", " MONTHS")
                    End If
                ElseIf Month(Now) > Month(mBirthDate) And Day(Now) < Day(mBirthDate) Then
                    If xDays < 1 Then
                        ComputeAge = ""
                    Else
                        ComputeAge = xMonths & IIf(xMonths = 1, " MONTH", " MONTHS")
                    End If
                End If
            End If
        End If
    Else
        ComputeAge = ""
    End If
End Function

Public Function GetNotification() As String
Dim rstTemp As adodb.Recordset
Dim tempStr As String
tempStr = ""
Set rstTemp = myConnection.Execute("sp_Notification_Get '1'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    Do While Not rstTemp.EOF
        tempStr = tempStr & "-- " & rstTemp.Fields("NotificationSubject").Value & ": " & rstTemp.Fields("Notificationmessage").Value & " --" & String(50, " ")
        rstTemp.MoveNext
    Loop
Else
    tempStr = ""
End If
GetNotification = Trim(tempStr)
Set rstTemp = Nothing
End Function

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

Public Function FindSetting(WSNAME As String, SetName As String, SetCategory As String, mDefault As String) As String
Dim rstSettings As adodb.Recordset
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

Public Function getIP(Optional getIPonly As Boolean = False) As String
Dim tempStr As String
Dim wmi     As Object
Dim qryWMI  As Object
Dim Item    As Variant
    tempStr = ""
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")

    Set qryWMI = wmi.ExecQuery("SELECT * FROM Win32_NetworkAdapterConfiguration " & _
                               "WHERE IPEnabled = True")

    For Each Item In qryWMI
        If Len(tempStr) = 0 Then
            If getIPonly Then
                tempStr = Item.IPAddress(0)
                Exit For
            Else
                tempStr = Item.IPAddress(0) & vbCrLf
            End If
        Else
            tempStr = tempStr & Item.IPAddress(0) & vbCrLf
        End If
    Next
    If Not getIPonly Then
        If Len(Trim(tempStr)) = 0 Then tempStr = "No IP detected or disconected from the network."
    End If
    Set wmi = Nothing
    Set qryWMI = Nothing
    getIP = tempStr
End Function

Public Function MaskImage(myImg As StdPicture, mMask As Long, mNewColor As Long) As StdPicture
    SavePicture myImg, Environ$("temp") & "\myImg.bmp"
End Function

Public Function RemoveQueryDuplicate(mQuery As String) As String
Dim mArray1() As String
Dim mArray2() As String
Dim ctr1 As Integer
Dim ctr2 As Integer
Dim tempStr As String
If InStr(1, mQuery, "|") > 0 Then
    mArray1 = Split(mQuery, "|")
    mArray2 = Split(mQuery, "|")
    For ctr1 = 0 To UBound(mArray1)
        For ctr2 = 0 To UBound(mArray2)
            If ctr1 <> ctr2 And Len(mArray1(ctr1)) > 0 And mArray1(ctr1) = mArray2(ctr2) Then
                mArray1(ctr2) = ""
            End If
        Next ctr2
    Next ctr1

    For ctr1 = 0 To UBound(mArray1)
        If Len(Trim(mArray1(ctr1))) > 0 Then
            If Len(Trim(tempStr)) = 0 Then
                tempStr = mArray1(ctr1)
            Else
                tempStr = tempStr & "|" & mArray1(ctr1)
            End If
        End If
    Next ctr1
Else
    tempStr = mQuery
End If
RemoveQueryDuplicate = tempStr
End Function

Public Function HasMultipleID(mPlugins As Object) As Boolean
Dim tempBool As Boolean
Dim arrTemp() As String
tempBool = False
On Error GoTo errFound
    arrTemp = mPlugins.InstrumentID_Array
    If UBound(arrTemp) > 0 Then
        tempBool = True
    End If
errFound:
    If Err.Number <> 0 Then
        tempBool = False
    End If
HasMultipleID = tempBool
End Function

Public Function getSectionCode(mSectionID As String) As String
Dim tempStr As String
Dim rstTemp As adodb.Recordset
tempStr = ""
Set rstTemp = myConnection.Execute("Select SectionCode from tbLabSection where sectionID = '" & mSectionID & "'")
If rstTemp.RecordCount > 0 Then
    rstTemp.MoveFirst
    tempStr = rstTemp.Fields("SectionCode").Value & ""
End If
Set rstTemp = Nothing
getSectionCode = tempStr
End Function

Public Function SystemSerialNumber() As String
Dim mother_boards As Variant
Dim board As Variant
Dim wmi As Variant
Dim serial_numbers As String

    ' Get the Windows Management Instrumentation object.
    Set wmi = GetObject("WinMgmts:")

    ' Get the "base boards" (mother boards).
    Set mother_boards = wmi.InstancesOf("Win32_BaseBoard")
    For Each board In mother_boards
        serial_numbers = serial_numbers & ", " & _
            board.SerialNumber
    Next board
    If Len(serial_numbers) > 0 Then serial_numbers = _
        Mid$(serial_numbers, 3)

    SystemSerialNumber = serial_numbers
'    SystemSerialNumber = "8AR011"
End Function

Public Function GetSerialNumber( _
    ByVal sDrive As String) As Long

    If Len(sDrive) Then
        If InStr(sDrive, "\\") = 1 Then
            ' Make sure we end in backslash for UNC
            If Right$(sDrive, 1) <> "\" Then
                sDrive = sDrive & "\"
            End If
        Else
            ' If not UNC, take first letter as drive
            sDrive = Left$(sDrive, 1) & ":\"
        End If
    Else
        ' Else just use current drive
        sDrive = vbNullString
    End If

    ' Grab S/N -- Most params can be NULL
    Call GetVolumeInformation( _
        sDrive, vbNullString, 0, GetSerialNumber, _
        ByVal 0&, ByVal 0&, vbNullString, 0)
'    GetSerialNumber = "1629277180"
End Function

Public Function GetCpuID() As String
  Dim wmi, cpu, cpuid
  Set wmi = GetObject("winmgmts:")
  For Each cpu In wmi.InstancesOf("Win32_Processor")
   cpuid = cpuid + cpu.ProcessorID
  Next
  GetCpuID = cpuid
End Function

Public Function IsRegistered() As Boolean
Dim mDirectory As String
Dim mFile As String
Dim tempBool As Boolean
Dim iFileNo As Integer
Dim tempStr As String
Dim newStr As String
Dim arrTemp() As String
Dim ArrLicense() As String
Dim arrExpireDate() As String
Dim arrRegCode() As String
Dim HWID1 As String
Dim HWID2 As String
Dim HWID3 As String
Dim ctr As Integer
Dim ActiveExpireDate As String
Dim LicenseElapse As Integer
On Error GoTo errFound
iFileNo = FreeFile
tempBool = False
mDirectory = App.Path
mDirectory = mDirectory & "\" & Environ("USERNAME") & "@" & Environ("USERDOMAIN")
If Len(Dir(mDirectory & "\Laboratory.dat")) > 0 Then
    Open mDirectory & "\Laboratory.dat" For Input As #iFileNo
    Do While Not EOF(iFileNo)
      Input #iFileNo, tempStr
    Loop
    Close #iFileNo
    newStr = tempStr
    newStr = Blowfish.DecryptString(newStr, myKey, True)
    newStr = Mid(newStr, 101)
    If InStr(1, newStr, "|") > 0 Then
        arrTemp = Split(newStr, "|")
        If arrTemp(0) = "HOSTLICENSE" Then
            SaveSetting "LMS", "Registration", "HOSTUID", Replace(Replace(arrTemp(1), "{", ""), "}", "")
            SaveSetting "LMS", "Registration", "HOSTWID1", arrTemp(2)
            SaveSetting "LMS", "Registration", "HOSTWID2", arrTemp(3)
            SaveSetting "LMS", "Registration", "HOSTWID3", arrTemp(4)
            HWID1 = Replace(GetCpuID, "-", "")
            HWID2 = Replace(GetSerialNumber(Left(App.Path, 3)), "-", "")
            HWID3 = Replace(SystemSerialNumber, "-", "")
            ActiveExpireDate = ""
            LicenseElapse = -1
            If HWID1 = arrTemp(2) And HWID2 = arrTemp(3) And HWID3 = arrTemp(4) Then
                ArrLicense = Split(arrTemp(7), "<SP>")
                For ctr = 0 To UBound(ArrLicense)
                    arrExpireDate = Split(ArrLicense(ctr), "^")
                    If DateDiff("d", Now, arrExpireDate(1)) > 0 Then
                        LicenseElapse = DateDiff("d", Now, arrExpireDate(1))
                        If ActiveExpireDate = "" Then
                            ActiveExpireDate = arrExpireDate(1)
                        Else
                            If LicenseElapse < DateDiff("d", Now, ActiveExpireDate) Then
                                ActiveExpireDate = arrExpireDate(1)
                            End If
                        End If
                    End If
                Next ctr
            End If
        End If
    End If
End If
If LicenseElapse <= 0 Then
    MsgBox "The LABORATORY MANAGEMENT SYSTEM | ONE has expired." & vbCrLf & vbCrLf & _
        "Please contact Marsman Drysdale Medical Products, Inc. as soon as possible." & vbCrLf & vbCrLf & "Internet connection is required to retrieve the license.", vbOKOnly + vbInformation, App.ProductName
End If
If IsDate(ActiveExpireDate) And LicenseElapse > 0 Then
    tempBool = True
    SaveSetting "LMS", "Registration", "Expiration", ActiveExpireDate
End If
errFound:
    If Err.Number <> 0 Then
        IsRegistered = False
    Else
        IsRegistered = tempBool
    End If
End Function

Public Sub DailyBackup()
Dim myStream() As Byte
Dim f As Long
Dim Location As String
Dim mDBLocation As String
Dim strCommand As String
Dim oShell As Object
Dim strOutput As String
Dim TempFolder As String
Dim lngFileCount As Long
Dim StrFileName As String
Dim FilesToDelete As Long
Dim ctr As Long
Dim FileNameToDelete As String
mDBLocation = Replace(Format(DBDatabase, ">"), "LABORATORY.MDB", "")
If Right(mDBLocation, 1) = "\" Then
    Location = Left(mDBLocation, Len(mDBLocation) - 1)
    mDBLocation = Left(mDBLocation, Len(mDBLocation) - 1)
Else
    Location = mDBLocation
End If
If Dir$(Location & "\DailyBackUp", vbDirectory) = "" Then
    fsoFiles.Createfolder Location & "\DailyBackUp"
End If
Location = Location & "\DailyBackUp"
If Dir$(Location & "\~Temp", vbDirectory) = "" Then
    fsoFiles.Createfolder Location & "\~Temp"
End If
TempFolder = Location & "\~Temp"
fsoFiles.CopyFile mDBLocation & "\Laboratory.mdb", TempFolder & "\Laboratory.mdb"

If Len(Dir$(Location & "\7Z.EXE")) = 0 Then
    myStream = LoadResData("7Z.EXE", "CUSTOM")
    f = FreeFile()
    Open Location & "\7z.exe" For Binary As #f
    Put #f, , myStream
    Close #f
End If
If Len(Dir$(Location & "\7Z.DLL")) = 0 Then
    myStream = LoadResData("7Z.DLL", "CUSTOM")
    f = FreeFile()
    Open Location & "\7z.dll" For Binary As #f
    Put #f, , myStream
    Close #f
End If
If Len(Trim(Dir$(Location & "\" & Format(Now, "yyyymmdd") & ".zip"))) > 0 Then
    fsoFiles.DeleteFile Location & "\" & Format(Now, "yyyymmdd") & ".zip"
End If
strCommand = """" & Location & "\7z.exe"" a -tzip """ & Location & "\" & Format(Now, "yyyymmdd") & ".zip"" """ & TempFolder & "\Laboratory.mdb"" """ & mDBLocation & "\*.mdb"" -x!""" & mDBLocation & "\Laboratory.mdb"""
Set oShell = CreateObject("WSCript.shell")
oShell.run strCommand, 0, True
fsoFiles.DeleteFile Location & "\7z.exe"
fsoFiles.DeleteFile Location & "\7z.dll"
fsoFiles.DeleteFile TempFolder & "\*.*"
fsoFiles.DeleteFolder TempFolder
StrFileName = Dir$(Location & "\*.zip")
lngFileCount = 0
Do While Len(StrFileName) <> 0
    lngFileCount = lngFileCount + 1
    StrFileName = Dir$
Loop
If lngFileCount > 15 Then
    FilesToDelete = lngFileCount - 15
    StrFileName = Dir$(Location & "\*.zip")
    For ctr = 1 To FilesToDelete
        Do While Len(StrFileName) <> 0
            If Len(FilenameToDate(StrFileName)) = 0 Then
                FileNameToDelete = StrFileName
                Exit Do
            Else
                If Len(FileNameToDelete) = 0 Then
                    FileNameToDelete = StrFileName
                Else
                    If DateDiff("d", FilenameToDate(FileNameToDelete), Now) < DateDiff("d", FilenameToDate(StrFileName), Now) Then
                        FileNameToDelete = StrFileName
                    End If
                End If
            End If
            StrFileName = Dir$
        Loop
        fsoFiles.DeleteFile Location & "\" & FileNameToDelete
        FileNameToDelete = ""
        StrFileName = Dir$(Location & "\*.zip")
    Next ctr
End If
End Sub

Private Function FilenameToDate(mFilename As String) As String
Dim tempStr As String
tempStr = Mid(mFilename, 1, InStr(1, mFilename, ".") - 1)
If Len(Trim(tempStr)) = 8 Then
    tempStr = Mid(tempStr, 5, 2) & "/" & Mid(tempStr, 7, 2) & "/" & Mid(tempStr, 1, 4)
End If
If IsDate(tempStr) Then
    FilenameToDate = tempStr
Else
    FilenameToDate = ""
End If
End Function

Private Function NumberInKB(ByVal vNumber As Currency) As String
   Dim strReturn As String
   Select Case vNumber
      Case Is < 1024 ^ 1
         strReturn = CStr(vNumber) & " bytes"
      Case Is < 1024 ^ 2
         strReturn = CStr(Round(vNumber / 1024, 1)) & " KB"
      Case Is < 1024 ^ 3
         strReturn = CStr(Round(vNumber / 1024 ^ 2, 2)) & " MB"
      Case Is < 1024 ^ 4
         strReturn = CStr(Round(vNumber / 1024 ^ 3, 2)) & " GB"
   End Select
   NumberInKB = strReturn
End Function

Public Function GetTotalRAM() As String
Dim udtMemStatEx As MEMORYSTATUSEX
       udtMemStatEx.dwLength = Len(udtMemStatEx)
       Call GlobalMemoryStatusEx(udtMemStatEx)
'USAGE:
'Total Physical Memory
  GetTotalRAM = NumberInKB(CLargeInt(udtMemStatEx.ulTotalPhys.LoPart, udtMemStatEx.ulTotalPhys.HiPart)) '& " (" & Round(CLargeInt(udtMemStatEx.ulAvailPhys.LoPart, udtMemStatEx.ulAvailPhys.HiPart) / (CLargeInt(udtMemStatEx.ulTotalPhys.LoPart, udtMemStatEx.ulTotalPhys.HiPart)) * 100) & "% Free)"
''Available Physical Memory
'   GetTotalRAM = NumberInKB(CLargeInt(udtMemStatEx.ulAvailPhys.LoPart, udtMemStatEx.ulAvailPhys.HiPart))
''Total Virtual Memory
'   GetTotalRAM = NumberInKB(CLargeInt(udtMemStatEx.ulTotalVirtual.LoPart, udtMemStatEx.ulTotalVirtual.HiPart))
''Available Virtual Memory
'   GetTotalRAM = vbTab + NumberInKB(CLargeInt(udtMemStatEx.ulAvailVirtual.LoPart, udtMemStatEx.ulAvailVirtual.HiPart))
''Memory Load
'   GetTotalRAM = CStr(udtMemStatEx.dwMemoryLoad) + "%"
End Function

Private Function CLargeInt(Lo As Long, hi As Long) As Double
   Dim dblLo As Double
   Dim dblHi As Double
   If Lo < 0 Then
      dblLo = 2 ^ 32 + Lo
   Else
      dblLo = Lo
   End If
   If hi < 0 Then
      dblHi = 2 ^ 32 + hi
   Else
      dblHi = hi
   End If
   CLargeInt = dblLo + dblHi * 2 ^ 32

End Function

Public Function SelectSection(mSections As String) As String
ReturnStr = ""
With frmSelectSection
    .wSectionCode = mSections
    .Show 1
End With
SelectSection = ReturnStr
End Function

Public Function SelectBarcode() As String
ReturnStr = ""
With frmSelectBarcode
    .Show 1
End With
SelectBarcode = ReturnStr
End Function
