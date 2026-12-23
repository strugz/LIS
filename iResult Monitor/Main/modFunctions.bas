Attribute VB_Name = "modFunctions"
Option Explicit
Option Compare Text
Private Const ICMP_SUCCESS As Long = 0
Private Const ICMP_STATUS_BUFFER_TO_SMALL = 11001                   'Buffer Too Small
Private Const ICMP_STATUS_DESTINATION_NET_UNREACH = 11002           'Destination Net Unreachable
Private Const ICMP_STATUS_DESTINATION_HOST_UNREACH = 11003          'Destination Host Unreachable
Private Const ICMP_STATUS_DESTINATION_PROTOCOL_UNREACH = 11004      'Destination Protocol Unreachable
Private Const ICMP_STATUS_DESTINATION_PORT_UNREACH = 11005          'Destination Port Unreachable
Private Const ICMP_STATUS_NO_RESOURCE = 11006                       'No Resources
Private Const ICMP_STATUS_BAD_OPTION = 11007                        'Bad Option
Private Const ICMP_STATUS_HARDWARE_ERROR = 11008                    'Hardware Error
Private Const ICMP_STATUS_LARGE_PACKET = 11009                      'Packet Too Big
Private Const ICMP_STATUS_REQUEST_TIMED_OUT = 11010                 'Request Timed Out
Private Const ICMP_STATUS_BAD_REQUEST = 11011                       'Bad Request
Private Const ICMP_STATUS_BAD_ROUTE = 11012                         'Bad Route
Private Const ICMP_STATUS_TTL_EXPIRED_TRANSIT = 11013               'TimeToLive Expired Transit
Private Const ICMP_STATUS_TTL_EXPIRED_REASSEMBLY = 11014            'TimeToLive Expired Reassembly
Private Const ICMP_STATUS_PARAMETER = 11015                         'Parameter Problem
Private Const ICMP_STATUS_SOURCE_QUENCH = 11016                     'Source Quench
Private Const ICMP_STATUS_OPTION_TOO_BIG = 11017                    'Option Too Big
Private Const ICMP_STATUS_BAD_DESTINATION = 11018                   'Bad Destination
Private Const ICMP_STATUS_NEGOTIATING_IPSEC = 11032                 'Negotiating IPSEC
Private Const ICMP_STATUS_GENERAL_FAILURE = 11050                   'General Failure

Public Const WINSOCK_ERROR = "Windows Sockets not responding correctly."
Public Const INADDR_NONE As Long = &HFFFFFFFF
Public Const WSA_SUCCESS = 0
Public Const WS_VERSION_REQD As Long = &H101

'Clean up sockets.
'http://support.microsoft.com/default.aspx?scid=kb;EN-US;q154512

Private Declare Function WSACleanup Lib "WSOCK32.DLL" () As Long

'Open the socket connection.
'http://support.microsoft.com/default.aspx?scid=kb;EN-US;q154512
Private Declare Function WSAStartup Lib "WSOCK32.DLL" (ByVal wVersionRequired As Long, lpWSADATA As WSADATA) As Long

'Create a handle on which Internet Control Message Protocol (ICMP) requests can be issued.
'http://msdn.microsoft.com/library/default.asp?url=/library/en-us/wcesdkr/htm/_wcesdk_icmpcreatefile.asp
Private Declare Function IcmpCreateFile Lib "icmp.dll" () As Long

'Convert a string that contains an (Ipv4) Internet Protocol dotted address into a correct address.
'http://msdn.microsoft.com/library/default.asp?url=/library/en-us/winsock/wsapiref_4esy.asp
Private Declare Function inet_addr Lib "WSOCK32.DLL" (ByVal cp As String) As Long

'Close an Internet Control Message Protocol (ICMP) handle that IcmpCreateFile opens.
'http://msdn.microsoft.com/library/default.asp?url=/library/en-us/wcesdkr/htm/_wcesdk_icmpclosehandle.asp

Private Declare Function IcmpCloseHandle Lib "icmp.dll" (ByVal IcmpHandle As Long) As Long

'Information about the Windows Sockets implementation
'http://support.microsoft.com/default.aspx?scid=kb;EN-US;q154512
Private Type WSADATA
   wversion As Integer
   wHighVersion As Integer
   szDescription(0 To 256) As Byte
   szSystemStatus(0 To 128) As Byte
   iMaxSockets As Long
   iMaxUdpDg As Long
   lpVendorInfo As Long
End Type

'Send an Internet Control Message Protocol (ICMP) echo request, and then return one or more replies.
'http://msdn.microsoft.com/library/default.asp?url=/library/en-us/wcetcpip/htm/cerefIcmpSendEcho.asp
Private Declare Function IcmpSendEcho Lib "icmp.dll" _
   (ByVal IcmpHandle As Long, _
    ByVal DestinationAddress As Long, _
    ByVal RequestData As String, _
    ByVal RequestSize As Long, _
    ByVal RequestOptions As Long, _
    ReplyBuffer As ICMP_ECHO_REPLY, _
    ByVal ReplySize As Long, _
    ByVal Timeout As Long) As Long
 
'This structure describes the options that will be included in the header of an IP packet.
'http://msdn.microsoft.com/library/default.asp?url=/library/en-us/wcetcpip/htm/cerefIP_OPTION_INFORMATION.asp
Private Type IP_OPTION_INFORMATION
   Ttl             As Byte
   Tos             As Byte
   flags           As Byte
   OptionsSize     As Byte
   OptionsData     As Long
End Type

'This structure describes the data that is returned in response to an echo request.
'http://msdn.microsoft.com/library/default.asp?url=/library/en-us/wcesdkr/htm/_wcesdk_icmp_echo_reply.asp
Public Type ICMP_ECHO_REPLY
   address         As Long
   Status          As Long
   RoundTripTime   As Long
   DataSize        As Long
   Reserved        As Integer
   ptrData                 As Long
   options        As IP_OPTION_INFORMATION
   data            As String * 250
End Type


Private Declare Function GetSystemMenu Lib "user32" _
    (ByVal hWnd As Long, _
     ByVal bRevert As Long) As Long

Private Declare Function RemoveMenu Lib "user32" _
    (ByVal hMenu As Long, _
     ByVal nPosition As Long, _
     ByVal wFlags As Long) As Long
     
Private Const MF_BYPOSITION = &H400&

Private Const MAX_COMPUTERNAME As Long = 16
Private Const REG_BINARY As Long = &H3
Private Const HKEY_LOCAL_MACHINE = &H80000002
Private Const ERROR_SUCCESS As Long = 0
Private Const STANDARD_RIGHTS_READ As Long = &H20000
Private Const KEY_QUERY_VALUE As Long = &H1
Private Const KEY_ENUMERATE_SUB_KEYS As Long = &H8
Private Const KEY_NOTIFY As Long = &H10
Private Const SYNCHRONIZE As Long = &H100000
Private Const KEY_READ As Long = ((STANDARD_RIGHTS_READ Or _
                                   KEY_QUERY_VALUE Or _
                                   KEY_ENUMERATE_SUB_KEYS Or _
                                   KEY_NOTIFY) And _
                                   (Not SYNCHRONIZE))
Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type

Private Type FILETIME
   dwLowDateTime As Long
   dwHighDateTime As Long
End Type

Private Type TIME_ZONE_INFORMATION
   Bias As Long
   StandardName(0 To 63) As Byte
   StandardDate As SYSTEMTIME
   StandardBias As Long
   DaylightName(0 To 63) As Byte
   DaylightDate As SYSTEMTIME
   DaylightBias As Long
End Type


Private Declare Function GetTimeZoneInformation Lib "kernel32" _
   (lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long

Private Declare Function SystemTimeToTzSpecificLocalTime Lib "kernel32" _
   (lpTimeZone As TIME_ZONE_INFORMATION, _
   lpUniversalTime As SYSTEMTIME, _
   lpLocalTime As SYSTEMTIME) As Long

Private Declare Function FileTimeToSystemTime Lib "kernel32" _
  (lpFileTime As FILETIME, _
   lpSystemTime As SYSTEMTIME) As Long
   
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" _
   Alias "RegOpenKeyExA" _
  (ByVal hKey As Long, _
   ByVal lpSubKey As String, _
   ByVal ulOptions As Long, _
   ByVal samDesired As Long, _
   phkResult As Long) As Long
   
Private Declare Function RegQueryValueEx Lib "advapi32.dll" _
   Alias "RegQueryValueExA" _
  (ByVal hKey As Long, _
   ByVal lpValueName As String, _
   ByVal lpReserved As Long, _
   lpType As Long, _
   lpData As Any, _
   lpcbData As Long) As Long
   
Private Declare Function RegCloseKey Lib "advapi32.dll" _
  (ByVal hKey As Long) As Long

Private Declare Function GetComputerName Lib "kernel32" _
   Alias "GetComputerNameA" _
  (ByVal lpBuffer As String, _
   nsize As Long) As Long
   
Private Declare Function lstrlenW Lib "kernel32" _
  (ByVal lpString As Long) As Long

Public myConnection As New ADODB.Connection
Public ReturnStr As String

Public DBServerType As String
Public DBUserName As String
Public DBPassword As String
Public DBDatabase As String
Public DBSchema As String
Public DBServer As String
Public DBSSPI As String
Public DBPROVIDER As String
Public DBConnectionString As String
Public isDBconnected As Boolean

'Private Declare Function NetServerEnum Lib "netapi32" (ByVal ServerName As Long, ByVal level As Long, buf As Any, ByVal prefmaxlen As Long, entriesread As Long, totalentries As Long, ByVal ServerType As Long, ByVal domain As Long, resume_handle As Long) As Long
'Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (pTo As Any, uFrom As Any, ByVal lSize As Long)
'Private Declare Function NetApiBufferFree Lib "netapi32" (ByVal Buffer As Long) As Long
'Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpBuffer As String, nsize As Long) As Long
'Private Declare Function SQLConfigDataSource Lib "ODBCCP32.DLL" (ByVal hwndParent As Long, ByVal fRequest As Long, ByVal lpszDriver As String, ByVal lpszAttributes As String) As Long
'Private Declare Function SQLAllocEnv Lib "odbc32.dll" (phenv As Long) As Integer
'Private Declare Function SQLDataSources Lib "odbc32.dll" (ByVal hEnv As Long, ByVal fDirection As Integer, ByVal szDSN$, ByVal cbDSNMax%, pcbDSN As Integer, ByVal szDescription As String, ByVal cbDescriptionMax As Integer, pcbDescription As Integer) As Integer
'Private Declare Function SQLDrivers Lib "odbc32.dll" (ByVal hEnv As Long, ByVal fDirection As Integer, ByVal szDesc$, ByVal cbDescMax%, pcbDesc As Integer, ByVal szAttr$, ByVal cbAttrMax%, pcbAttr As Integer) As Integer
'Private Declare Function SQLFreeEnv Lib "odbc32.dll" (ByVal hEnv As Long) As Integer
'    Private Const MAX_PREFERRED_LENGTH As Long = -1
'    Private Const NERR_SUCCESS As Long = 0&
'    Private Const ERROR_MORE_DATA As Long = 234&
'Public Enum SV_TYPE
'    SV_TYPE_WORKSTATION = 1
'    SV_TYPE_SERVER = 2
'    SV_TYPE_SQLSERVER = 4
'    SV_TYPE_DOMAIN_CTRL = 8
'    SV_TYPE_DOMAIN_BAKCTRL = 16
'    SV_TYPE_TIME_SOURCE = 32
'    SV_TYPE_AFP = &H40
'    SV_TYPE_NOVELL = &H80
'    SV_TYPE_DOMAIN_MEMBER = &H100
'    SV_TYPE_PRINTQ_SERVER = &H200
'    SV_TYPE_DIALIN_SERVER = &H400
'    SV_TYPE_XENIX_SERVER = &H800
'    SV_TYPE_SERVER_UNIX = SV_TYPE_XENIX_SERVER
'    SV_TYPE_NT = &H1000
'    SV_TYPE_WFW = &H2000
'    SV_TYPE_SERVER_MFPN = &H4000
'    SV_TYPE_SERVER_NT = &H8000
'    SV_TYPE_POTENTIAL_BROWSER = &H10000
'    SV_TYPE_BACKUP_BROWSER = &H20000
'    SV_TYPE_MASTER_BROWSER = &H40000
'    SV_TYPE_DOMAIN_MASTER = &H80000
'    SV_TYPE_SERVER_OSF = &H100000
'    SV_TYPE_SERVER_VMS = &H200000
'    SV_TYPE_WINDOWS = &H400000 'Windows95 and above
'    SV_TYPE_DFS = &H800000 'Root of a DFS tree
'    SV_TYPE_CLUSTER_NT = &H1000000 'NT Cluster
'    SV_TYPE_TERMINALSERVER = &H2000000 'Terminal Server
'    SV_TYPE_DCE = &H10000000 'IBM DSS
'    SV_TYPE_ALTERNATE_XPORT = &H20000000 'rtn alternate transport
'    SV_TYPE_LOCAL_LIST_ONLY = &H40000000 'rtn local only
'    SV_TYPE_DOMAIN_ENUM = &H80000000
'    SV_TYPE_ALL = &HFFFFFFFF
'End Enum
'
'Private Type SERVER_INFO_100
'    sv100_platform_id As Long
'    sv100_name As Long
'    End Type
'
'Public Enum ODBC_TYPE
'    ODBC_USER_DNS = 1
'    ODBC_SYSTEM_DNS = 2
'End Enum
'
'
'Public Enum DSN_DATABASE_TYPE
'    MICROSOFT_ACCESS = 1
'    MICROSOFT_SQL_SERVER = 2
'    MYSQL_SERVER = 3
'End Enum
'
''Constants for SQLConfigDataSource.
'Private Const ODBC_ADD_DSN = 1 ' Add user data source
'Private Const ODBC_CONFIG_DSN = 2 ' Configure (edit) user data Source
'Private Const ODBC_REMOVE_DSN = 3 ' Remove user data source
'Private Const ODBC_ADD_SYS_DSN = 4 ' Add system data source
'Private Const ODBC_CONFIG_SYS_DSN = 5 ' Configure (edit) system data Source
'Private Const ODBC_REMOVE_SYS_DSN = 6 ' Remove system data source
'Private Const vbAPINull As Long = 0& ' NULL Pointer
''Constants for SQLDataSources.
'Private Const SQL_SUCCESS As Long = 0
'Private Const SQL_FETCH_NEXT = 1
'Private Const SQL_FETCH_FIRST_USER = 2
'Private Const SQL_FETCH_FIRST_SYSTEM = 32
'
Public LMSWS As Object
Public Declare Function GetTickCount Lib "kernel32" () As Long

Public fsoFiles As Object
Public PostWait() As Boolean
Public AsyncRequest() As String
Public AsyncWait() As Boolean

'-- Ping a string representation of an IP address.
' -- Return a reply.
' -- Return long code.
Public Function Ping(sAddress As String, Reply As ICMP_ECHO_REPLY) As Long

Dim hIcmp As Long
Dim lAddress As Long
Dim lTimeOut As Long
Dim StringToSend As String

'Short string of data to send
StringToSend = "hello"

'ICMP (ping) timeout
lTimeOut = 300 'ms

'Convert string address to a long representation.
lAddress = inet_addr(sAddress)

If (lAddress <> -1) And (lAddress <> 0) Then
        
    'Create the handle for ICMP requests.
    hIcmp = IcmpCreateFile()
    
    If hIcmp Then
        'Ping the destination IP address.
        Call IcmpSendEcho(hIcmp, lAddress, StringToSend, Len(StringToSend), 0, Reply, Len(Reply), lTimeOut)

        'Reply status
        Ping = Reply.Status
        
        'Close the Icmp handle.
        IcmpCloseHandle hIcmp
    Else
        Ping = -1
    End If
Else
    Ping = -1
End If

End Function

'Clean up the sockets.
'http://support.microsoft.com/default.aspx?scid=kb;EN-US;q154512
Public Sub SocketsCleanup()
   
   WSACleanup
    
End Sub

'Get the sockets ready.
'http://support.microsoft.com/default.aspx?scid=kb;EN-US;q154512
Public Function SocketsInitialize() As Boolean

   Dim WSAD As WSADATA

   SocketsInitialize = WSAStartup(WS_VERSION_REQD, WSAD) = ICMP_SUCCESS

End Function

Public Function EvaluatePingResponse(PingResponse As Long) As String

  Select Case PingResponse
    
  'Success
  Case ICMP_SUCCESS: EvaluatePingResponse = "Success!"
            
  'Some error occurred
  Case ICMP_STATUS_BUFFER_TO_SMALL:    EvaluatePingResponse = "Buffer Too Small"
  Case ICMP_STATUS_DESTINATION_NET_UNREACH: EvaluatePingResponse = "Destination Net Unreachable"
  Case ICMP_STATUS_DESTINATION_HOST_UNREACH: EvaluatePingResponse = "Destination Host Unreachable"
  Case ICMP_STATUS_DESTINATION_PROTOCOL_UNREACH: EvaluatePingResponse = "Destination Protocol Unreachable"
  Case ICMP_STATUS_DESTINATION_PORT_UNREACH: EvaluatePingResponse = "Destination Port Unreachable"
  Case ICMP_STATUS_NO_RESOURCE: EvaluatePingResponse = "No Resources"
  Case ICMP_STATUS_BAD_OPTION: EvaluatePingResponse = "Bad Option"
  Case ICMP_STATUS_HARDWARE_ERROR: EvaluatePingResponse = "Hardware Error"
  Case ICMP_STATUS_LARGE_PACKET: EvaluatePingResponse = "Packet Too Big"
  Case ICMP_STATUS_REQUEST_TIMED_OUT: EvaluatePingResponse = "Request Timed Out"
  Case ICMP_STATUS_BAD_REQUEST: EvaluatePingResponse = "Bad Request"
  Case ICMP_STATUS_BAD_ROUTE: EvaluatePingResponse = "Bad Route"
  Case ICMP_STATUS_TTL_EXPIRED_TRANSIT: EvaluatePingResponse = "TimeToLive Expired Transit"
  Case ICMP_STATUS_TTL_EXPIRED_REASSEMBLY: EvaluatePingResponse = "TimeToLive Expired Reassembly"
  Case ICMP_STATUS_PARAMETER: EvaluatePingResponse = "Parameter Problem"
  Case ICMP_STATUS_SOURCE_QUENCH: EvaluatePingResponse = "Source Quench"
  Case ICMP_STATUS_OPTION_TOO_BIG: EvaluatePingResponse = "Option Too Big"
  Case ICMP_STATUS_BAD_DESTINATION: EvaluatePingResponse = "Bad Destination"
  Case ICMP_STATUS_NEGOTIATING_IPSEC: EvaluatePingResponse = "Negotiating IPSEC"
  Case ICMP_STATUS_GENERAL_FAILURE: EvaluatePingResponse = "General Failure"
            
  'Unknown error occurred
  Case Else: EvaluatePingResponse = "Unknown Response"
        
  End Select

End Function


Public Function WSPing(strIPAddress As String) As String
   Dim Reply As ICMP_ECHO_REPLY
   Dim lngSuccess As Long
   Dim tempStr As String
   If SocketsInitialize() Then
      
    tempStr = ""
    lngSuccess = Ping(strIPAddress, Reply)
    
    tempStr = EvaluatePingResponse(lngSuccess)
    
'    tempStr = tempStr & "Address to Ping: " & strIPAddress & vbCrLf
'    tempStr = tempStr & "Raw ICMP code: " & lngSuccess & vbCrLf
'    tempStr = tempStr & "Ping Response Message : " & EvaluatePingResponse(lngSuccess) & vbCrLf
'    tempStr = tempStr & "Time : " & Reply.RoundTripTime & " ms" & vbCrLf
      
    SocketsCleanup
      
   Else
   
   tempStr = WINSOCK_ERROR
   
   End If
   WSPing = tempStr
End Function

Public Function ShowProperties(mWSID As String)
With frmWSProperties
    .WSID = mWSID
    .Show 1
End With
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

Public Function DisableCloseButton(frm As Form) As Boolean

    Dim lHndSysMenu As Long
    Dim lAns1 As Long, lAns2 As Long
        
    lHndSysMenu = GetSystemMenu(frm.hWnd, 0)

    lAns1 = RemoveMenu(lHndSysMenu, 6, MF_BYPOSITION)

    lAns2 = RemoveMenu(lHndSysMenu, 5, MF_BYPOSITION)
    DisableCloseButton = (lAns1 <> 0 And lAns2 <> 0)

End Function

Public Function SetElapseTime(tHour As String, tMin As String, tSec As String) As String
Dim mHour As String, mMinute As String, mSecond As String
On Error Resume Next
'If Val(tHour) = 0 Then
'    mHour = "00"
'Else
'    mHour = tHour
'End If
mHour = (((tSec - (tSec Mod 60)) / 60) - ((tSec - (tSec Mod 60)) / 60) Mod 60) / 60
mMinute = ((tSec - (tSec Mod 60)) / 60) Mod 60
mSecond = tSec Mod 60
'
'If Val(tMin) = 0 Then
'    mMinute = "00"
'Else
'    mMinute = tMin Mod 60
''    If Val(tMin) >= 60 Then
''        'mMinute = Trim(CStr(Val(tMin) - (Val(tHour) * 60)))
''        mMinute = tMin Mod 60
''    Else
''        If Val(mHour) > 0 Then mHour = mHour - 1
''        If Val(tHour) <= 0 Then mHour = "00"
''        mMinute = tMin
''    End If
'End If
'If Val(tSec) = 0 Then
'        mSecond = "00"
'Else
'    If Val(tSec) >= 60 Then
'        'mSecond = Trim(CStr(Val(tSec) - (Val(tMin) * 60)))
'        mSecond = tSec Mod 60
'    Else
'        If Val(mMinute) > 0 Then mMinute = mMinute - 1
'        mSecond = tSec
'    End If
'End If
mSecond = Replace(mSecond, "-", "")
mSecond = Left(mSecond, 2)
mMinute = Replace(mMinute, "-", "")
mMinute = Left(mMinute, 2)
SetElapseTime = mHour & ":" & String(2 - Len(mMinute), "0") & mMinute & ":" & String(2 - Len(mSecond), "0") & mSecond
End Function

Public Function SetLapTime(tSec As String) As String
Dim mHour As String, mMinute As String, mSecond As String
Dim mDays As String
On Error Resume Next

mDays = (((((tSec - (tSec Mod 60)) / 60) - ((tSec - (tSec Mod 60)) / 60) Mod 60) / 60) - (((((tSec - (tSec Mod 60)) / 60) - ((tSec - (tSec Mod 60)) / 60) Mod 60) / 60) Mod 24)) / 24
mHour = ((((tSec - (tSec Mod 60)) / 60) - ((tSec - (tSec Mod 60)) / 60) Mod 60) / 60) Mod 24
mMinute = ((tSec - (tSec Mod 60)) / 60) Mod 60
mSecond = tSec Mod 60

mSecond = Replace(mSecond, "-", "")
mSecond = Left(mSecond, 2)
mMinute = Replace(mMinute, "-", "")
mMinute = Left(mMinute, 2)
SetLapTime = mDays & " Day(s) " & String(2 - Len(mHour), "0") & mHour & ":" & String(2 - Len(mMinute), "0") & mMinute & ":" & String(2 - Len(mSecond), "0") & mSecond
End Function


Private Function GetLastSystemShutdown(bIncludeTime As Boolean) As String

   Dim hKey As Long
   Dim sKey As String
   Dim sValueName As String
   Dim ft As FILETIME   'value to retrieve
   Dim cbData As Long   'size of data
   
   sKey = "System\CurrentControlSet\Control\Windows"
   sValueName = "ShutdownTime"
   
   If RegOpenKeyEx(HKEY_LOCAL_MACHINE, _
                   sKey, _
                   0&, _
                   KEY_READ, _
                   hKey) = ERROR_SUCCESS Then
                  
      If hKey <> 0 Then

        'retrieve the passed value if present
         cbData = Len(ft)
         If RegQueryValueEx(hKey, _
                            sValueName, _
                            0&, _
                            REG_BINARY, _
                            ft, _
                            cbData) = ERROR_SUCCESS Then
                              
            GetLastSystemShutdown = GetFileToSystemDate(ft, bIncludeTime)
         
         End If  'RegQueryValueEx

     'clean-up
      RegCloseKey hKey
      
      End If  'hKey
  End If  'RegOpenKeyEx
  
End Function


Private Function GetFileToSystemDate(ft As FILETIME, _
                                     Optional bIncludeTime As Boolean = False) As String

   Dim buff As String
   Dim st As SYSTEMTIME 'system (UNC) time
   Dim lt As SYSTEMTIME 'local time
   Dim tz As TIME_ZONE_INFORMATION
  
   If FileTimeToSystemTime(ft, st) Then
       
     'retrieve the local time zone info
      GetTimeZoneInformation tz
      
     'convert the system time returned above
     'to a local time taking the time zone
     'info into account
      SystemTimeToTzSpecificLocalTime tz, st, lt
         
     'now just write it out
      buff = Format$(DateSerial(lt.wYear, lt.wMonth, lt.wDay), "Short Date")
      
      If bIncludeTime Then
         
         buff = buff & " " & Format$(TimeSerial(lt.wHour, _
                                                  lt.wMinute, _
                                                  lt.wSecond), _
                                                  "Long Time")
      End If
      
      GetFileToSystemDate = buff
      
   Else
      GetFileToSystemDate = ""
   End If

End Function


Private Function GetLocalComputerName() As String

   Dim tmp As String

  'return the name of the computer
   tmp = Space$(MAX_COMPUTERNAME)

   If GetComputerName(tmp, Len(tmp)) <> 0 Then
      GetLocalComputerName = TrimNull(tmp)
   End If

End Function

Private Function TrimNull(startstr As String) As String

   TrimNull = Left$(startstr, lstrlenW(StrPtr(startstr)))
   
End Function

Public Function GetLastShutDown() As String

   Dim buff As String
   Dim bIncludeTime As Boolean
   
   bIncludeTime = 1
   buff = GetLastSystemShutdown(bIncludeTime)
   GetLastShutDown = buff
   
End Function

Public Function findCboIndex(cboTemp As ComboBox, texttofind As String) As Integer
Dim ctr As Integer
With cboTemp
    For ctr = 0 To .ListCount - 1
        .ListIndex = ctr
        If .Text = texttofind Then
            findCboIndex = .ListIndex
            Exit Function
        End If
    Next ctr
    .ListIndex = -1
End With
End Function

Public Sub CreateLogDir()
If Len(Dir(app.Path & "\LOG", vbDirectory)) = 0 Then
    MkDir app.Path & "\LOG"
End If
End Sub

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

Public Sub WriteToFile(mText As String, mdirectory As String, mFileName As String, Optional mSubDirectory As String = "")
Dim strLocation As String
Dim strTgtDir As String
Dim mFile
Dim fsoFiles As Object
Set fsoFiles = CreateObject("Scripting.FileSystemObject")
On Error GoTo errFound
strTgtDir = mdirectory
If Len(Trim(Dir(strTgtDir, vbDirectory))) = 0 Then
    MkDir strTgtDir
End If
strTgtDir = strTgtDir
If Len(Trim(mSubDirectory)) > 0 Then
    If Len(Trim(Dir(strTgtDir & mSubDirectory, vbDirectory))) = 0 Then
        MkDir strTgtDir & mSubDirectory
    End If
    strTgtDir = strTgtDir & mSubDirectory & "\"
End If
strLocation = strTgtDir
If Len(Trim(Dir(strLocation & mFileName))) > 0 Then
    Set mFile = fsoFiles.CreateTextFile(strLocation & mFileName, True)
Else
    Set mFile = fsoFiles.CreateTextFile(strLocation & mSubDirectory & "\" & mFileName, True)
End If
mFile.Write mText
mFile.Close
errFound:
Set fsoFiles = Nothing
End Sub

Public Function dec2bin(mynum As Long) As String
Dim myDump As Long
Dim myCtr1 As Long
Dim tempStr As String
myCtr1 = mynum
tempStr = ""
Do While myCtr1 > 0
     myDump = myCtr1 Mod 2
      If myDump = 1 Then
        myCtr1 = (myCtr1 - 1) / 2
    Else
        myCtr1 = myCtr1 / 2
     End If
    tempStr = Trim(Str(myDump)) & Trim(tempStr)
Loop
If Len(tempStr) Mod 4 <> 0 Then
    tempStr = String(4 - Len(tempStr) Mod 4, "0") & tempStr
    If Len(Trim(tempStr)) = 4 Then
        tempStr = "0000" & tempStr
    End If
ElseIf Trim(tempStr) = "0" Then
    tempStr = "00000000"
Else
    If Len(Trim(tempStr)) = 4 Then
        tempStr = "0000" & tempStr
    ElseIf Len(Trim(tempStr)) = 0 Then
        tempStr = "00000000"
    End If
End If
dec2bin = tempStr
End Function

Public Function bin2dec(myBinString As String) As Long
Dim ctr As Long
Dim myArray As Long
Dim myDump As Long
bin2dec = 0
For ctr = Len(myBinString) To 1 Step -1
    myDump = Mid(myBinString, ctr, 1)
    If myDump = "1" Then myArray = 2 ^ (Len(myBinString) - ctr) Else myArray = 0
    bin2dec = bin2dec + myArray
Next ctr
End Function

Public Function Str2Bin(mStr As String) As String
Dim ctr As Integer
Dim tempDec As String
Dim tempStr As String
For ctr = 1 To Len(mStr)
    tempDec = dec2bin(Asc(Mid(mStr, ctr, 1)))
    tempStr = tempStr & tempDec
Next ctr
Str2Bin = tempStr
End Function

Public Function Str2Hex(mStr As String) As String
Dim ctr As Integer
Dim tempHex As String
Dim tempStr As String
For ctr = 1 To Len(mStr)
    tempHex = Hex$(Asc(Mid(mStr, ctr, 1)))
    tempHex = String(2 - Len(tempHex), "0") & tempHex
    tempStr = tempStr & tempHex
Next ctr
Str2Hex = tempStr
End Function

Public Function HasTrailer(mStr As String) As Boolean
Dim ctr As Integer
Dim tempStr As String
Dim tempBool As Boolean
tempStr = Str2Hex(mStr)
If Len(Trim(tempStr)) >= 8 Then
    If Right(tempStr, 8) = "0D0A0D0A" Then
        tempBool = True
    Else
        tempBool = False
    End If
Else
    tempBool = False
End If
HasTrailer = tempBool
End Function

Public Function InsertString(mStr As String, mFindStr As String, mInsertString As String, Optional InsertBefore As Boolean = True) As String
Dim mLstr As String
Dim mRstr As String
Dim tempStr As String
If InStr(1, mStr, mFindStr, vbTextCompare) > 0 Then
    If InsertBefore Then
        mLstr = Mid(mStr, 1, InStr(1, mStr, mFindStr, vbTextCompare) - 1)
        mRstr = Mid(mStr, InStr(1, mStr, mFindStr, vbTextCompare) - 1)
        tempStr = mLstr & vbCrLf & mInsertString & vbCrLf & mRstr
    Else
        mLstr = Mid(mStr, 1, InStr(1, mStr, mFindStr, vbTextCompare) + Len(mFindStr))
        mRstr = Mid(mStr, InStr(1, mStr, mFindStr, vbTextCompare) + Len(mFindStr))
        tempStr = mLstr & vbCrLf & mInsertString & vbCrLf & mRstr
    End If
Else
    tempStr = mStr
End If
InsertString = tempStr
End Function

Public Function HTMLheaderValues(mHeader As String, mFieldName As String) As String
Dim tempStr As String
Dim arrHeader() As String
Dim ctr As Integer
arrHeader = Split(mHeader, vbCrLf)
tempStr = ""
For ctr = 0 To UBound(arrHeader)
    If UCase(Left(arrHeader(ctr), Len(mFieldName))) = mFieldName Then
        If InStr(1, arrHeader(ctr), ":") > 0 Then
            tempStr = Trim(Mid(arrHeader(ctr), InStr(1, arrHeader(ctr), mFieldName, vbTextCompare) + Len(mFieldName) + 1))
        End If
        Exit For
    End If
Next ctr
If InStr(1, tempStr, ",") > 0 Then
    HTMLheaderValues = Mid(tempStr, 1, InStr(1, tempStr, ",") - 1)
Else
    HTMLheaderValues = tempStr
End If
End Function

Public Sub SaveLog(LogMsg As String, Optional mFileName As String = "")
    Dim LogFileName As String
    Dim mComLogFile As Object
    
    If mFileName = "" Then
        LogFileName = Format(Now, "YYYYmmdd") & ".txt"
    Else
        LogFileName = mFileName
    End If
    If Len(Dir(app.Path & "\LOG", vbDirectory)) = 0 Then
        fsoFiles.CreateFolder app.Path & "\LOG"
    End If
    Set mComLogFile = fsoFiles.OpenTextFile(app.Path & "\LOG\" & LogFileName, 8, True)
    mComLogFile.Write LogMsg
    mComLogFile.Close
'    fsoFiles.Close
End Sub

Public Sub ErrorLog(ErrMsg As String)
    Dim mComLogFile As Object
    Dim TempLogFile As String
    If Len(Trim(Dir(app.Path & "\MsgLog", vbDirectory))) = 0 Then
        If Len(Trim(Dir(app.Title & "\MsgLog", vbDirectory))) = 0 Then
            fsoFiles.CreateFolder (app.Path & "\MsgLog")
        End If
    End If
    TempLogFile = Format(Now, "YYYYmmddHHmmss") & " " & ErrMsg & vbCrLf
    Set mComLogFile = fsoFiles.OpenTextFile(app.Path & "\MsgLog\" & Format(Now, "YYYYmmdd") & ".txt", 8, True)
    mComLogFile.Write TempLogFile
    mComLogFile.Close
End Sub

Public Function GetResultFileLocation(mSampleID As String) As String
Dim rstTemp As ADODB.Recordset
Dim tempStr As String
Dim arrLocation() As String
Dim arrLocation2() As String
Dim ctr As Integer
Dim ctr2 As Integer
Dim newLocation As String
tempStr = ""
newLocation = ""
If myConnection.State = 1 Then
    myConnection.Close
    myConnection.Open
End If
Set rstTemp = myConnection.Execute("Select ExportLocation from ftbResultExport where SampleID = '" & mSampleID & "' and ExportStatus = '5' and ExportCommand = '0'")
If rstTemp.RecordCount > 0 Then
    tempStr = rstTemp.Fields("ExportLocation").Value & ""
    arrLocation = Split(tempStr, "|")
    arrLocation2 = Split(tempStr, "|")
    For ctr = 0 To UBound(arrLocation)
        For ctr2 = 0 To UBound(arrLocation2)
            If ctr <> ctr2 Then
                If arrLocation(ctr) = arrLocation2(ctr2) Then
                    arrLocation2(ctr) = ""
                End If
            End If
        Next ctr2
    Next ctr
    For ctr = 0 To UBound(arrLocation)
        If Len(Dir(arrLocation(ctr))) > 0 And Len(Trim(arrLocation2(ctr))) > 0 Then
            If Len(Trim(newLocation)) = 0 Then
                newLocation = arrLocation(ctr)
            Else
                newLocation = newLocation & "|" & arrLocation(ctr)
            End If
        End If
    Next ctr
    myConnection.Execute "Update ftbResultExport set ExportLocation = '" & newLocation & "' where SampleID = '" & mSampleID & "' "
End If
Set rstTemp = Nothing
GetResultFileLocation = newLocation
End Function

Public Function PortScan() As String
Dim ctr As Long
Dim tempStr
tempStr = ""
For ctr = 1 To 65535
If PortInUse(ctr) Then
    If tempStr = "" Then
        tempStr = CStr(ctr)
    Else
        tempStr = CStr(ctr) & vbCrLf & CStr(ctr)
    End If
End If
Next ctr
PortScan = tempStr
End Function

Private Function PortInUse(ByVal PortNumber As Long) As _
   Boolean
'*********************************************
'PURPOSE: Determine if a TCP/IP port is in use
'EXAMPLE:
    'If PortInUse(21) Then
    'MsgBox "The standard FTP port is in use on this machine"
    'end if
'**********************************************
Dim oSocket As Object
Dim bAns As Boolean

On Error Resume Next
Set oSocket = CreateObject("MSWinsock.Winsock.1")
    
    If Err.Number > 0 Then
        Err.Raise 30000, , "Could not create winsock object"
        Exit Function
    End If
    
Err.Clear
oSocket.LocalPort = PortNumber
oSocket.Listen

'if we get this error, it means
'port is busy
bAns = Err.Number = 10048
oSocket.Close
Set oSocket = Nothing
PortInUse = bAns

End Function

